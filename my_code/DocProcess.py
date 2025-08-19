import os
import tempfile
import shutil
from docx import Document
from docx.table import Table
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openai import OpenAI
from typing import Optional

class DocxProcessor:
    def __init__(self, app_config):
        self.config = app_config

    def _get_openai_client(self) -> OpenAI:
        """Create OpenAI client with configuration settings"""
        model_config = self.config.model_dic[self.config.DOCX_PROCESS_MODEL]
        return OpenAI(
            api_key=model_config.get("api_key", "EMPTY"),
            base_url=model_config["api_url"]
        )

    def _get_model_name(self) -> str:
        """Get model name from configuration"""
        return self.config.model_dic[self.config.DOCX_PROCESS_MODEL]["model"]

    def generate_response(self, text: str) -> str:
        """Generate response using configured model"""
        try:
            client = self._get_openai_client()
            model_config = self.config.model_dic[self.config.DOCX_PROCESS_MODEL]

            response = client.chat.completions.create(
                model=self._get_model_name(),
                messages=[
                    {
                        "role": "user",
                        "content": f'''
                        #请你判断我给定的文本内容是横向表头还是丛向表头,判断完表头是横向还是竖向之后，请你重新基于我的文本内容进行整理，将我给定的文本内容进行结构化输出，将无关的符号内容去除，保留文本内容，同时规则是按照表头方向进行拼接
                    #请你按照表头名字和对应的内容进行拼接，最后形成完成的文本内容的结构化输出,判断的内容不要输出，只输出有内容的表头和有内容的单元格内容
                    #如果发现拼接的内容是空的，请不要输出，只输出有内容的表头和有内容的单元格内容,每个表每一行进行换行,每个完整内容之间换行隔开
                    #单元格的内容保留原来的换行格式
                    #如果某一行出现了连续3个或者3个以上的相同的内容，那就需要把这一单元格的内容作为标题头，每一行都带上标题头输出，不需要找寻它所属的表格表头，之后换行处理，示例：输入的是：| 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 |，输出格式应该是：产品选择组：
                    #请你保留每个单元格的换行符，比如输入中有 |个人\n特殊性\n工商| 那转换的格式就按照 表格头：个人\n特殊性\n工商 进行输出 
                    #输出格式要求：请不要输出"#、*、-等特殊符号，只输出表头名字和对应的内容，表头之间用空格隔开，内容之间用空格隔开，表头和内容之间用":"隔开,请不要输出其他无关内容，直接输出表头和内容即可
                    #文本内容：{text}
                    
                    ##示例：
                    文本内容：
                    |  | 显示名 | 栏位类型 | 栏位数据选项/来源 | 是否必输
                    1-必输；2-非必输；3-因情况定；4-禁输；5-回显 | 输入/出控制 |
                    | 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 | 产品选择组 |
                    |  | 产品代码 | 下拉框 | 101-个人结算Ⅰ类户
                    102-个人储蓄账户
                    113-个人一天通知
                    118-个人七天通知
                    114-定活两便
                    104-个人结算Ⅱ类户
                    105-个人结算Ⅲ类户
                    110-整存整取
                    111-零存整取
                    112-存本取息
                    115-教育储蓄
                    119-大额存单
                    121-整存零取（时光尊享）
                    SBC-社保存
                    122-成长金喜
                    203-委托存款
                    212-保证金存款 | 4-禁输；5-回显 | 根据产品选择节点反显 |
                    ##输出格式：
                    产品选择组:
                    显示名:产品代码 
                    栏位类型:下拉框 
                    栏位数据选项/来源:
                        101-个人结算Ⅰ类户 
                        102-个人储蓄账户 
                        113-个人一天通知 
                        118-个人七天通知 
                        114-定活两便 
                        104-个人结算Ⅱ类户 
                        105-个人结算Ⅲ类户 
                        110-整存整取
                        111-零存整取 
                        112-存本取息 
                        115-教育储蓄 
                        119-大额存单 
                        121-整存零取（时光尊享） SBC-社保存 
                        122-成长金喜 
                        203-委托存款 
                        212-保证金存款 
                        是否必输:4-禁输；5-回显 
                        输入/出控制:根据产品选择节点反显        
                           
                                        '''
                    }
                ],
                max_tokens=model_config.get("max_tokens", 5000),
                temperature=self.config.DOCX_PROCESS_MODEL_TEMPERATURE,
                request_timeout=model_config.get("request_timeout", 180)
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            print(f"API 调用失败: {e}")
            return text

    @staticmethod
    def get_heading_level(paragraph) -> int:
        """Get heading level from paragraph"""
        if paragraph.style.name.startswith("Heading"):
            try:
                return int(paragraph.style.name.replace("Heading", "").strip())
            except ValueError:
                return 0
        return 0

    @staticmethod
    def generate_heading_number(paragraphs):
        """Generate heading numbers for paragraphs"""
        heading_numbers = []
        result = []
        for para in paragraphs:
            level = DocxProcessor.get_heading_level(para)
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

    @staticmethod
    def table_to_text(table: Table) -> str:
        """Convert table to text format"""
        lines = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            lines.append("| " + " | ".join(cells) + " |")
        return "\n".join(lines)

    @staticmethod
    def replace_table_with_text(table: Table, text: str):
        """Replace table with processed text"""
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

        # Insert delimiter and processed content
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

        # Remove original table
        parent.remove(tbl_element)

    @staticmethod
    def is_subsection(current: str, targets: list[str]) -> bool:
        """Check if current section is subsection of targets"""
        for target in targets:
            if current == target or current.startswith(f"{target}."):
                return True
        return False

    async def process_docx_and_return_path(
            self,
            input_docx_path: str,
            headings: Optional[list] = None,
            output_docx_path: Optional[str] = None
    ) -> str:
        """Process DOCX file and return output path"""
        headings = headings or []
        temp_dir = tempfile.mkdtemp()

        if output_docx_path:
            os.makedirs(os.path.dirname(output_docx_path), exist_ok=True)
        else:
            temp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir="/tmp")
            output_docx_path = temp_out.name
            temp_out.close()

        try:
            # Copy to temporary path for processing
            temp_docx_path = os.path.join(temp_dir, "temp.docx")
            shutil.copy(input_docx_path, temp_docx_path)

            doc = Document(temp_docx_path)
            para_numbering = self.generate_heading_number(doc.paragraphs)

            in_target_section = False
            paragraph_iter = iter(para_numbering)

            for para, number in paragraph_iter:
                level = self.get_heading_level(para)
                if number and self.is_subsection(number, headings):
                    in_target_section = True
                elif number and in_target_section and not self.is_subsection(number, headings):
                    in_target_section = False

                if in_target_section and para._element.getnext() is not None:
                    next_elem = para._element.getnext()
                    if next_elem.tag.endswith('tbl'):
                        try:
                            tbl = Table(next_elem, para._parent)
                            raw_text = self.table_to_text(tbl)
                            processed = self.generate_response(raw_text)
                            self.replace_table_with_text(tbl, processed)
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


# # Usage example:
# def create_processor(app_config):
#     """Create DocxProcessor instance with configuration"""
#     return DocxProcessor(app_config)


# # 示例用法 1：使用异步函数
# async def process_document_async():
#     from app_config import app_config
#
#     processor = DocxProcessor(app_config)
#     output_path = await processor.process_docx_and_return_path(
#         input_docx_path="input.docx",
#         headings=["1", "1.1"],
#         output_docx_path="output.docx"
#     )
#     return output_path
