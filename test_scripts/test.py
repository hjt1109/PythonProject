import asyncio
from my_code.DocProcess import DocxProcessor
import app_config

async def main():
    processor = DocxProcessor(app_config)
    output_path = await processor.process_docx_and_return_path(
        input_docx_path="/Users/hanjiateng/PycharmProjects/PythonProject/合并单元格.docx",
        headings=["1"],
        output_docx_path="/Users/hanjiateng/PycharmProjects/PythonProject/processed_result/Biaoge_test2.docx"
    )
    print(f"生成路径: {output_path}")

asyncio.run(main())
