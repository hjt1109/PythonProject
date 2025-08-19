import os
import tempfile
import shutil
from docx import Document
from docx.table import Table
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# --- MODIFIED: Import the centralized LLM service ---
from llm_tools_py.app.services.llm_service import LLMUtilsService


# --- DELETED: The hardcoded OpenAI client and model_name are no longer needed ---
# client = OpenAI(...)
# model_name = "..."


async def generate_response(text: str, model_service) -> str:
    """
    Generates a response using the provided LLM service instance.

    Args:
        text (str): The text from the table to be processed.
        model_service: An instance of a LLM service (e.g., VLLMOpenAIService).

    Returns:
        str: The processed text from the language model.
    """
    try:
        # The prompt remains the same, but it will be sent via the new service.
        prompt_content = f'''
            #请你判断我给定的文本内容是横向表头还是丛向表头,判断完表头是横向还是竖向之后，请你重新基于我的文本内容进行整理，将我给定的文本内容进行结构化输出，将无关的符号内容去除，保留文本内容，同时规则是按照表头方向进行拼接
            #请你按照表头名字和对应的内容进行拼接，最后形成完成的文本内容的结构化输出,判断的内容不要输出，只输出有内容的表头和有内容的单元格内容
            #如果发现拼接的内容是空的，请不要输出，只输出有内容的表头和有内容的单元格内容,每个表每一行进行换行,每个完整内容之间换行隔开
            #输出格式要求：请不要输出"#、*、-等特殊符号，只输出表头名字和对应的内容，表头之间用空格隔开，内容之间用空格隔开，表头和内容之间用":"隔开,请不要输出其他无关内容，直接输出表头和内容即可
            #文本内容是：{text}
        '''

        # --- MODIFIED: Use the ainvoke method from the passed model_service ---
        # The service's invoke/ainvoke methods are designed to handle different message formats.
        # We pass kwargs like temperature and max_tokens directly here.
        response = await model_service.ainvoke(
            prompt_content,
            max_tokens=5000,
            temperature=0.6
        )

        # The service returns a ModelAnswer or Langchain AIMessage object with a .content attribute.
        return response.content.strip()
    except Exception as e:
        print(f"API 调用失败: {e}")
        return text  # Fallback to original text on failure


def get_heading_level(paragraph) -> int:
    if paragraph.style.name.startswith("Heading"):
        try:
            return int(paragraph.style.name.replace("Heading", "").strip())
        except ValueError:
            return 0
    return 0


def generate_heading_number(paragraphs):
    heading_numbers = []
    result = []
    for para in paragraphs:
        level = get_heading_level(para)
        if level > 0:
            while len(heading_numbers) < level:
                heading_numbers.append(0)
            heading_numbers = heading_numbers[:level]
            heading_numbers[level - 1] += 1
            for i in range(level, len(heading_numbers)):
                heading_numbers[i] = 0
            number_str = '.'.join(str(n) for n in heading_numbers[:level])
            result.append((para, number_str))
        else:
            result.append((para, None))
    return result


def table_to_text(table: Table) -> str:
    lines = []
    for row in table.rows:
        cells = [cell.text.strip() for cell in row.cells]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def replace_table_with_text(table: Table, text: str):
    tbl_element = table._element
    parent = tbl_element.getparent()
    insert_idx = parent.index(tbl_element)

    def create_paragraph(text_line: str = ""):
        p = OxmlElement('w:p')
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.set(qn('xml:space'), 'preserve')
        t.text = text_line
        r.append(t)
        p.append(r)
        return p

    parent.insert(insert_idx, create_paragraph("^^^^^^^^"))
    insert_idx += 1
    parent.insert(insert_idx, create_paragraph())
    insert_idx += 1

    for line in text.strip().splitlines():
        parent.insert(insert_idx, create_paragraph(line))
        insert_idx += 1

    parent.insert(insert_idx, create_paragraph())
    insert_idx += 1
    parent.insert(insert_idx, create_paragraph("^^^^^^^^"))
    parent.remove(tbl_element)


def is_subsection(current: str, targets: list[str]) -> bool:
    for target in targets:
        if current == target or current.startswith(f"{target}."):
            return True
    return False


# --- MODIFIED: Added 'modelParameter' to accept the model name dynamically ---
async def process_docx_and_return_path(input_docx_path: str, headings: list = None, output_docx_path: str = None,
                                       modelParameter: str = "default") -> str:
    """
    Processes a DOCX file by replacing tables within specified heading sections with LLM-generated text.

    Args:
        input_docx_path (str): The path to the input DOCX file.
        headings (list, optional): A list of heading numbers (e.g., ['1', '2.1']) to process. Defaults to all.
        output_docx_path (str, optional): The path to save the output DOCX file. Defaults to a temp file.
        modelParameter (str, optional): The key for the model to use, as defined in app_config.py. Defaults to "default".

    Returns:
        str: The path to the processed DOCX file.
    """
    headings = headings or []
    temp_dir = tempfile.mkdtemp()

    # --- MODIFIED: Get the LLM service instance from the factory ---
    try:
        llm_service_factory = LLMUtilsService()
        model_service = llm_service_factory.get_llm_model(modelParameter)
        if not model_service:
            raise ValueError(f"无法根据名称 '{modelParameter}' 找到对应的模型配置，请检查app_config.py")
    except Exception as e:
        print(f"加载模型服务失败: {e}")
        shutil.rmtree(temp_dir)
        raise

    if output_docx_path:
        os.makedirs(os.path.dirname(output_docx_path), exist_ok=True)
    else:
        temp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir="/tmp")
        output_docx_path = temp_out.name
        temp_out.close()

    try:
        temp_docx_path = os.path.join(temp_dir, "temp.docx")
        shutil.copy(input_docx_path, temp_docx_path)

        doc = Document(temp_docx_path)
        para_numbering = generate_heading_number(doc.paragraphs)

        in_target_section = not headings  # If headings is empty, process everything
        paragraph_iter = iter(para_numbering)

        for para, number in paragraph_iter:
            if headings:  # Only check for sections if headings are specified
                level = get_heading_level(para)
                if number and is_subsection(number, headings):
                    in_target_section = True
                elif number and in_target_section and not is_subsection(number, headings):
                    in_target_section = False

            # Find the next element, which might be a table
            if in_target_section and para._element.getnext() is not None:
                next_elem = para._element.getnext()
                if next_elem.tag.endswith('tbl'):
                    try:
                        tbl = Table(next_elem, para._parent)
                        raw_text = table_to_text(tbl)
                        # --- MODIFIED: Await the async function and pass the model service ---
                        processed_text = await generate_response(raw_text, model_service)
                        replace_table_with_text(tbl, processed_text)
                    except Exception as e:
                        print(f"表格处理异常: {e}")
                        continue

        doc.save(output_docx_path)
        return output_docx_path

    except Exception as e:
        print(f"处理失败: {e}")
        raise

    finally:
        shutil.rmtree(temp_dir)