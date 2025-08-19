from docx import Document
import re

def extract_main_heading_numbers(docx_path):
    document = Document(docx_path)
    headings = []
    in_toc = False  # 是否处于目录区域的标志

    # 判断是否是目录中的段落
    def is_toc_paragraph(paragraph):
        # 常见目录段落样式名可能包含 'TOC'，也可能内容中有“目录”
        return ('toc' in (paragraph.style.name or '').lower()) or '目录' in paragraph.text.strip()

    heading_pattern = re.compile(r'^\d+(\.\d+)*')

    for para in document.paragraphs:
        text = para.text.strip()

        # 切换状态：进入或离开目录部分
        if is_toc_paragraph(para):
            in_toc = True
            continue
        elif in_toc and text == '':
            continue
        elif in_toc and not is_toc_paragraph(para) and not heading_pattern.match(text):
            # 目录后第一个不匹配目录样式的正文段落
            in_toc = False

        # 如果已经离开目录了，检查是否是标题号
        if not in_toc and heading_pattern.match(text):
            heading_num = heading_pattern.match(text).group()
            headings.append(heading_num)

    # 去重保序输出
    seen = set()
    unique_headings = []
    for h in headings:
        if h not in seen:
            seen.add(h)
            unique_headings.append(h)

    return unique_headings

# 示例调用
if __name__ == "__main__":
    path = "/Users/hanjiateng/PycharmProjects/PythonProject/test11.docx"  # 替换为你的 docx 文件路径
    result = extract_main_heading_numbers(path)
    print("正文中的大标题号：")
    for r in result:
        print(r)
