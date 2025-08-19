import os
import zipfile
import tempfile
import shutil
import re
from lxml import etree
from openai import OpenAI
import asyncio

# OpenAI client 配置
client = OpenAI(
    api_key='YOUR_API_KEY',
    base_url='http://192.168.242.193:8100/v1'
)
model_name = "DeepSeek-R1-Distill-Qwen-32B"

# DOCX 命名空间
NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
}


def table_xml_to_text(tbl_element):
    """将 DOCX 表格转换为文本格式"""
    table_text = []
    for tr in tbl_element.findall('.//w:tr', namespaces=NS):
        row_text = []
        for tc in tr.findall('.//w:tc', namespaces=NS):
            cell_content = "".join(t.text for t in tc.findall('.//w:t', namespaces=NS) if t.text)
            row_text.append(cell_content.strip())
        table_text.append("| " + " | ".join(row_text) + " |")
    return "\n".join(table_text)


def generate_response(text: str) -> str:
    """调用模型接口结构化表格文本"""
    try:
        response = client.chat.completions.create(
            model=model_name,
            messages=[
                {
                    "role": "user",
                    "content": f'''
                    #请你判断我给定的文本内容是横向表头还是丛向表头,判断完表头是横向还是竖向之后，请你重新基于我的文本内容进行整理，将我给定的文本内容进行结构化输出，将无关的符号内容去除，保留文本内容，同时规则是按照表头方向进行拼接
                    #请你按照表头名字和对应的内容进行拼接，最后形成完成的文本内容的结构化输出,判断的内容不要输出，只输出有内容的表头和有内容的单元格内容
                    #如果发现拼接的内容是空的，请不要输出，只输出有内容的表头和有内容的单元格内容,每个表每一行进行换行,每个完整内容之间换行隔开
                    #输出格式要求：请不要输出"#、*、-等特殊符号，只输出表头名字和对应的内容，表头之间用空格隔开，内容之间用空格隔开，表头和内容之间用":"隔开,请不要输出其他无关内容，直接输出表头和内容即可
                    #文本内容是：{text}
                    '''
                }
            ],
            max_tokens=5000,
            temperature=0.6
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        print(f"API 调用失败: {e}")
        return text


def find_closest_heading_to_table(body_element, headings: list):
    """查找表格最近的标题章节号"""
    chapter_headings = []
    for p_element in body_element.findall('.//w:p', namespaces=NS):
        # 判断是否为标题
        style = p_element.attrib.get('style', '')
        if 'Heading' in style:
            # 提取章节号（假设章节号在标题文本中）
            text = "".join(t.text for t in p_element.findall('.//w:t', namespaces=NS) if t.text)
            print(f"原始标题文本: {text}")  # 调试输出标题文本

            # 使用正则提取带空格的章节号
            match = re.match(r'(\d+(\s+\d+)*)(.*)', text)  # 匹配章节号 (例如：1.2, 2.1 等)
            if match:
                chapter_number = match.group(1).strip()  # 提取章节号部分
                chapter_headings.append(chapter_number)
                print(f"提取的章节号: {chapter_number}")  # 调试输出提取的章节号
            else:
                print("未提取到有效的章节号")
    return chapter_headings


async def process_docx_and_return_path(input_docx_path: str, headings: list = None,
                                       output_docx_path: str = None) -> str:
    """
    主函数：接收一个本地 docx 文件路径，处理所有表格，
    输出到 /tmp 目录下的新文件，并返回其路径。
    """

    temp_dir = tempfile.mkdtemp()

    if output_docx_path:
        os.makedirs(os.path.dirname(output_docx_path), exist_ok=True)
    else:
        temp_out = tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir="/tmp")
        output_docx_path = temp_out.name
        temp_out.close()

    try:
        # 解压原始 docx 文件
        with zipfile.ZipFile(input_docx_path, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)

        doc_xml_path = os.path.join(temp_dir, 'word', 'document.xml')
        if not os.path.exists(doc_xml_path):
            raise FileNotFoundError("未找到 document.xml")

        # 打印原始 XML 内容（调试）
        with open(doc_xml_path, 'r', encoding='utf-8') as f:
            print(f"原始 XML 内容:\n{f.read()}")

        tree = etree.parse(doc_xml_path)
        root = tree.getroot()
        body = root.find('w:body', namespaces=NS)
        if body is None:
            raise ValueError("无法找到 <w:body> 节点")

        # 获取所有章节标题
        doc_headings = find_closest_heading_to_table(body, headings)
        print(f"提取的章节标题: {doc_headings}")  # 调试输出提取的章节号

        # 处理所有表格
        for table_element in body.findall('.//w:tbl', namespaces=NS):
            # 查找表格所在的最近章节标题
            closest_heading = None
            for heading in doc_headings:
                if heading in headings:
                    closest_heading = heading
                    break

            # 如果表格所在的章节标题在headings中，处理表格
            if closest_heading and closest_heading in headings:
                raw_text = table_xml_to_text(table_element)
                processed_text = generate_response(raw_text)

                # 新建段落 <w:p>
                new_p = etree.Element(f"{{{NS['w']}}}p")
                lines = processed_text.split('\n')
                for idx, line in enumerate(lines):
                    new_r = etree.Element(f"{{{NS['w']}}}r")
                    new_t = etree.Element(f"{{{NS['w']}}}t")
                    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    new_t.text = line
                    new_r.append(new_t)
                    new_p.append(new_r)
                    if idx != len(lines) - 1:
                        br_r = etree.Element(f"{{{NS['w']}}}r")
                        br = etree.Element(f"{{{NS['w']}}}br")
                        br_r.append(br)
                        new_p.append(br_r)

                parent = table_element.getparent()
                parent.replace(table_element, new_p)

        # 保存修改后的 XML
        tree.write(doc_xml_path, encoding='utf-8', xml_declaration=True, standalone=True)

        # 重新打包为 docx
        with zipfile.ZipFile(output_docx_path, 'w', zipfile.ZIP_DEFLATED) as new_zip:
            for dir_root, _, files in os.walk(temp_dir):
                for file in files:
                    file_full_path = os.path.join(dir_root, file)
                    archive_name = os.path.relpath(file_full_path, temp_dir)
                    new_zip.write(file_full_path, archive_name)

        return output_docx_path

    except Exception as e:
        print(f"处理失败: {e}")
        raise e
    finally:
        shutil.rmtree(temp_dir)