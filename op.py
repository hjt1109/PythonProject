import asyncio
import tempfile
import os
from llm_tools_py.app.entities.outline_entities import FileRequest, PromptRequest
from llm_tools_py.app.utils.excel_chuli import process_docx_and_return_path, OpenAIClientConfig, generate_response
from llm_tools_py.app.core.app_config import APPConfig

def test_process_docx_and_return_path_real_call():
    # 真实的 PromptRequest，写你实际需要的提示词
    prompt_request = PromptRequest(
        preliminarySplitPrompt="预处理提示词示例",
        splitRequirementsPrompt="需求切片提示词示例",
        processRequirementPrompt="需求后处理提示词示例",
        tableProcessPrompt= None
    )
    print(f"[Step] Created PromptRequest: {prompt_request}")

    # 真实的 FileRequest，url 必须是本地文件路径或者你能访问到的路径
    file_request = FileRequest(
        url="/Users/hanjiateng/PycharmProjects/PythonProject/合并单元格.docx",
        headings=[["1"]],
        modelParameter="default",
        promptRequest=prompt_request
    )

    print(f"[Step] Created FileRequest: {file_request}")

    # APPConfig 实例，包含模型配置字典
    app_config = APPConfig()
    # 你可以临时覆盖配置，或者改APPConfig类内部配置
    app_config.model_dic = {
        "default": {
            "api_key": "your_real_api_key",  # 替换成你的真实API key
            "api_url": "http://192.168.242.193:8100/v1",  # 你的OpenAI接口地址
            "model": "DeepSeek-R1-Distill-Qwen-32B",
            "temperature": 0.3,
            "max_tokens": 10240
        }
    }
    print(f"[Step] Using app_config.model_dic: {app_config.model_dic}")

    input_docx_path = file_request.url
    assert os.path.exists(input_docx_path), f"输入文件不存在: {input_docx_path}"

    # 指定输出路径，确保目录存在
    output_docx_path = "/PythonProject/hebin.docx"
    os.makedirs(os.path.dirname(output_docx_path), exist_ok=True)
    print(f"[Step] Output file will be saved to: {output_docx_path}")

    # 运行异步主函数
    result_path = asyncio.run(process_docx_and_return_path(
        input_docx_path,
        ['1'],
        file_request,
        app_config,
        output_docx_path
    ))
    print(f"[Step] process_docx_and_return_path 返回路径: {result_path}")
    assert result_path == output_docx_path

if __name__ == "__main__":
    test_process_docx_and_return_path_real_call()
