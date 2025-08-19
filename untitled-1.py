import pytest
import asyncio
from unittest.mock import patch, MagicMock
from llm_tools_py.app.utils.excel_chuli import (
    OpenAIClientConfig,
    generate_response,
    get_heading_level,
    generate_heading_number,
    table_to_text,
    replace_table_with_text,
    is_subsection,
    process_docx_and_return_path
)
from docx import Document
import tempfile


# Test OpenAIClientConfig
def test_openai_client_config_default():
    mock_file_request = MagicMock()
    mock_file_request.modelParameter = "default"
    mock_app_config = MagicMock()
    mock_app_config.model_dic = {
        "default": {
            "api_key": "test_key",
            "api_url": "http://1921",
            "model": "DeepSeek--32B",
            "temperature": 0.5,
            "max_tokens": 1000
        }
    }

    config = OpenAIClientConfig(mock_file_request, mock_app_config)
    print(f"[test_openai_client_config_default] config = {config.__dict__}")
    assert config.api_key == "test_key"
    assert config.base_url == "http://1921"
    assert config.model_name == "DeepSeek--32B"
    assert config.temperature == 0.5
    assert config.max_tokens == 1000


# Test generate_response
@patch('llm_tools_py.app.utils.excel_chuli.OpenAI')
def test_generate_response_success(mock_openai):
    mock_client = MagicMock()
    mock_openai.return_value = mock_client

    mock_response = MagicMock()
    mock_response.choices[0].message.content = "processed text"
    mock_client.chat.completions.create.return_value = mock_response

    config = MagicMock()
    config.api_key = "test_key"
    config.base_url = "http://1921"
    config.model_name = "DeepSeek--32B"
    config.temperature = 0.5
    config.max_tokens = 1000

    prompt_request = MagicMock()
    prompt_request.tableProcessPrompt = None

    result = generate_response("input text", prompt_request, config)
    print(f"[test_generate_response_success] result = {result}")
    assert result == "processed text"


# Test get_heading_level
def test_get_heading_level():
    mock_para = MagicMock()

    mock_para.style.name = "Heading1"
    level1 = get_heading_level(mock_para)
    print(f"[test_get_heading_level] style='Heading1' => {level1}")
    assert level1 == 1

    mock_para.style.name = "Normal"
    level0 = get_heading_level(mock_para)
    print(f"[test_get_heading_level] style='Normal' => {level0}")
    assert level0 == 0


# Test generate_heading_number
def test_generate_heading_number():
    doc = Document()
    doc.add_heading("Heading 1", level=1)
    doc.add_paragraph("Normal text")
    doc.add_heading("Heading 2", level=2)

    paragraphs = list(doc.paragraphs)
    result = generate_heading_number(paragraphs)

    print("[test_generate_heading_number] result = ", result)
    assert len(result) == 3
    assert result[0][1] == "1"
    assert result[1][1] is None
    assert result[2][1] == "1.1"


# Test table_to_text
def test_table_to_text():
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "A1"
    table.cell(0, 1).text = "B1"
    table.cell(1, 0).text = "A2"
    table.cell(1, 1).text = "B2"

    result = table_to_text(table)
    expected = "| A1 | B1 |\n| A2 | B2 |"
    print(f"[test_table_to_text] result:\n{result}")
    assert result == expected


# Test is_subsection
def test_is_subsection():
    test_cases = [
        ("1.2", ["1"], True),
        ("2.1", ["1"], False),
        ("1", ["1"], True),
        ("1.2.3", ["1.2"], True)
    ]
    for current, prefix_list, expected in test_cases:
        result = is_subsection(current, prefix_list)
        print(f"[test_is_subsection] is_subsection({current}, {prefix_list}) = {result}")
        assert result == expected


# Test process_docx_and_return_path
@patch('llm_tools_py.app.utils.excel_chuli.generate_response')
@patch('llm_tools_py.app.utils.excel_chuli.Document')
def test_process_docx_and_return_path(mock_doc, mock_generate):
    mock_doc_instance = MagicMock()
    mock_doc.return_value = mock_doc_instance

    mock_para = MagicMock()
    mock_para.style.name = "Heading1"
    mock_para._element.getnext.return_value = MagicMock(tag="w:tbl")

    mock_doc_instance.paragraphs = [mock_para]
    mock_doc_instance.save.return_value = None
    mock_generate.return_value = "processed text"

    mock_file_request = MagicMock()
    mock_file_request.promptRequest = MagicMock()
    mock_app_config = MagicMock()

    with tempfile.NamedTemporaryFile(suffix=".docx") as temp_file:
        result_path = asyncio.run(process_docx_and_return_path(
            "/Users/hanjiateng/PycharmProjects/PythonProject/合并单元格.docx",
            ["1"],
            mock_file_request,
            mock_app_config,
            temp_file.name
        ))
        print(f"[test_process_docx_and_return_path] output path: {result_path}")
        assert result_path == temp_file.name
