from docx import Document
from typing import Optional

def generate_section_number(title_level: int, section_numbers: list[int], section_levels: list[int]) -> str:
    """
    生成规范化的章节编号（如 1.2.3）
    """
    while len(section_numbers) < title_level:
        section_numbers.append(0)
        section_levels.append(0)
    while len(section_numbers) > title_level:
        section_numbers.pop()
        section_levels.pop()

    section_numbers[title_level - 1] += 1
    for i in range(title_level, len(section_numbers)):
        section_numbers[i] = 0
        section_levels[i] = 0

    section_levels[title_level - 1] = title_level
    return ".".join(str(num) for num in section_numbers[:title_level])


def is_title(paragraph, heading_styles: dict[str, int]) -> Optional[int]:
    """
    判断段落是否为标题，并返回标题层级
    """
    style_name = paragraph.style.name if paragraph.style else ""
    if style_name in heading_styles and paragraph.text.strip():
        return heading_styles[style_name]
    return None


def get_titles_with_numbers(doc, heading_styles):
    """
    获取文档中所有标题及其对应的编号
    """
    section_numbers = []
    section_levels = []
    titles_with_numbers = []

    for paragraph in doc.paragraphs:
        title_level = is_title(paragraph, heading_styles)
        if title_level:
            section_number = generate_section_number(title_level, section_numbers, section_levels)
            titles_with_numbers.append((section_number, paragraph.text))

    return titles_with_numbers


# 标题样式的映射表，将样式名映射到对应的层级数字
heading_styles = {
    'Heading 1': 1,
    'Heading 2': 2,
    'Heading 3': 3,
    # 添加更多的标题样式和对应的层级
}

# 加载文档
doc = Document('/Users/hanjiateng/PycharmProjects/PythonProject/test11.docx')

# 获取所有标题及其编号
titles_with_numbers = get_titles_with_numbers(doc, heading_styles)

# 打印结果
for number, title in titles_with_numbers:
    print(f"{number} {title}")