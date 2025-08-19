import os
import tempfile
import shutil
from pyexpat.errors import messages

from docx import Document
from docx.table import Table
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openai import OpenAI
import logging


logging.basicConfig(
    level=logging.DEBUG,  # 👈 至少设置成 DEBUG
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
client = OpenAI(
    api_key='YOUR_API_KEY',
    base_url='http://192.168.242.193:8100/v1'
)
model_name = "DeepSeek-R1-Distill-Qwen-32B"


def generate_response(text: str) -> str:
    try:
        response = client.chat.completions.create(
            model=model_name,
            messages=[
                {
                    "role": "user",
                    "content": f'''
                   # 你的任务是：将我给定的非结构化文本内容，转换为结构化的“表头: 内容”格式。请严格遵循以下所有规则进行处理。

                    # 核心处理流程与规则：
                    1.  **判断表头方向**：首先，在内部判断文本的表头是横向（第一行是标题）还是纵向（第一列是标题）。这个判断过程不要输出。
                    
                    2.  **逐行处理**：根据判断的表头方向，逐行或逐列进行内容提取和拼接。
                    
                    3.  **核心例外规则：识别“分组标题行”**：
                        * **在处理任何一行之前，必须先进行此项检查**：检查当前行是否由**同一个词语或短语连续重复出现3次或以上**组成。
                        * **示例**：`| 产品选择组 | 产品选择组 | 产品选择组 |` 或 `| 提前还款 | 提前还款 | 提前还款 | 提前还款 |` 就是典型的“分组标题行”。
                        * **处理方式**：如果确认为“分组标题行”，则**绝对不能**将其视为数据行。你需要：
                            a. 提取这个重复的文本（如“产品选择组”或“提前还款”）。
                            b. 将其作为新的分组标题输出，格式为 `标题文本:`，并且后面紧跟一个换行。
                            c. 这个分组标题将作用于它之后的所有数据行，(适用范围（重要）：在分组标题之前的内容不可以加，必须在它之后出现的内容)直到遇到下一个新的“分组标题行”。
                            d. （最重要）之后的每一行都要以这个新的标题作为前缀，直到遇到下一个新的“分组标题行”为止，注意是每一行都要带上。
                    
                    4.  **常规数据行处理**：
                        * 如果一行不是“分组标题行”，则按照“表头: 内容”的格式进行拼接。
                        * 使用识别出的表头和当前行对应单元格的内容进行组合。
                        * 如果一个单元格内容为空，则省略该表头和内容的输出。只输出有内容的键值对。
                        * 完整处理完一行（即一个完整记录）的所有键值对后，用一个空行隔开，再开始处理下一条记录。
                    
                    5.  **格式化要求**：
                        * **保留换行**：单元格内原有的换行符 `\n` 必须保留。
                        * **无多余符号**：最终输出中不要包含 `#`, `*`, `-`, `|` 等任何markdown或特殊符号。
                        * **输出格式**：`表头1: 内容1`，然后换行，`表头2: 内容2`...。每个完整的记录之间用一个空行分隔。
                    
                    # 请仔细学习并严格执行上述规则，特别是对于“分组标题行”的识别和处理逻辑，整体检查常规数据行处理不能遗漏。
                    
                        #示例1：
                        文本内容：
                        | 栏位名 | 是否必输 | 列表属性 | 说明 |
                        | 字段a | 是 | 选项a | 说明a |
                        | 字段b | 否 | 选项b | 说明b |
                        | 测试组 | 测试组 | 测试组 | 测试组 |
                        | 字段1 | 是 | 选项1 | 说明1 |
                        | 字段2 | 否 | 选项2 | 说明2 |
                        | 生产组 | 生产组 | 生产组 | 生产组 |
                        | 字段3 | 是 | 选项3 | 说明3 |
                        | 字段4 | 否 | 选项4 | 说明4 |
                        
                        输出格式：
                        
                        栏位名：字段a
                        是否必输：是
                        列表属性：选项a
                        说明：说明a
                        
                        栏位名：字段b
                        是否必输：否
                        列表属性：选项b
                        说明：说明b
                        
                        测试组：
                        栏位名：字段1
                        是否必输：是
                        列表属性：选项1
                        说明：说明1
                        
                        测试组：
                        栏位名：字段2
                        是否必输：否
                        列表属性：选项2
                        说明：说明2
                        
                        生产组：
                        栏位名：字段3
                        是否必输：是
                        列表属性：选项3
                        说明：说明3
                        
                        生产组：
                        栏位名：字段4
                        是否必输：否
                        列表属性：选项4
                        说明：说明4
                        
                        #示例2：
                        文本内容：
                        | 数据元素 | 描述 | 组成方式或数据类型 | 长度 | 说明 |
                        | 账户业务种类 | 01--贴现 | 字符型 | 2 | 回显 |
                        | 账户业务种类 | 02--投资-买卖债券 | 字符型 | 2 | 回显 |
                        | 账户业务种类 | 03--投资-回购债券 | 字符型 | 2 | 回显 |
                        | 账户业务种类 | 04--同业拆借 | 字符型 | 2 | 回显 |
                        | 账户业务种类 | 05--系统内上存下拆 | 字符型 | 2 | 回显 |
                        输出：
                        数据元素：账户业务种类
                        描述：01--贴现
                             02--投资-买卖债券
                             03--投资-回购债券
                             04--同业拆借
                             05--系统内上存下拆
                        组成方式或数据类型：字符型
                        长度：2
                        说明：回显 
                    
                    #文本内容：{text} 
    
                    '''
                                    }
            ],

            temperature=0.6

        )

        logging.debug(f"正在处理中......")
        return response.choices[0].message.content.strip()
    except Exception as e:
        print(f"API 调用失败: {e}")
        return text


def get_heading_level(paragraph) -> int:
    if paragraph.style.name.startswith("Heading") and paragraph.text.strip():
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

    # 插入：^^^^^^^^
    parent.insert(insert_idx, create_paragraph("^^^^^^^^"))
    insert_idx += 1

    # 插入空行
    parent.insert(insert_idx, create_paragraph())
    insert_idx += 1

    # 插入模型生成的内容（每行一段）
    for line in text.strip().splitlines():
        parent.insert(insert_idx, create_paragraph(line))
        insert_idx += 1

    # 再插入空行
    parent.insert(insert_idx, create_paragraph())
    insert_idx += 1

    # 插入结尾：^^^^^^^^
    parent.insert(insert_idx, create_paragraph("^^^^^^^^"))

    # 删除原表格
    parent.remove(tbl_element)




def is_subsection(current: str, targets: list[str]) -> bool:
    for target in targets:
        if current == target or current.startswith(f"{target}."):
            return True
    return False


async def process_docx_and_return_path(input_docx_path: str, headings: list = None, output_docx_path: str = None) -> str:
    headings = headings or []
    temp_dir = tempfile.mkdtemp()

    if output_docx_path:
        os.makedirs(os.path.dirname(output_docx_path), exist_ok=True)
    else:
        temp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir="/tmp")
        output_docx_path = temp_out.name
        temp_out.close()

    try:
        # 拷贝到临时 docx 路径进行处理
        temp_docx_path = os.path.join(temp_dir, "temp.docx")
        shutil.copy(input_docx_path, temp_docx_path)

        doc = Document(temp_docx_path)
        para_numbering = generate_heading_number(doc.paragraphs)

        in_target_section = False
        paragraph_iter = iter(para_numbering)

        for para, number in paragraph_iter:
            level = get_heading_level(para)
            if number and is_subsection(number, headings):
                in_target_section = True
            elif number and in_target_section and not is_subsection(number, headings):
                in_target_section = False

            if in_target_section and para._element.getnext() is not None:
                next_elem = para._element.getnext()
                if next_elem.tag.endswith('tbl'):
                    try:
                        tbl = Table(next_elem, para._parent)
                        logging.debug(f"原始text正在处理中......")
                        raw_text = table_to_text(tbl)
                        logging.debug(f"原始text处理完成......")
                        logging.debug(f"原始text正在调用大模型中......")
                        processed = generate_response(raw_text)
                        logging.debug(f"模型处理完成一个表格......")
                        logging.debug(f"替换内容正在处理中......")
                        replace_table_with_text(tbl, processed)
                        logging.debug(f"替换内容处理完成......")

                    except Exception as e:
                        print(f"表格处理异常: {e}")
                        continue

        doc.save(output_docx_path)
        return output_docx_path

    except Exception as e:
        print(f"处理失败: {e}")
        raise e

    finally:
        shutil.rmtree(temp_dir)

