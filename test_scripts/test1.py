import asyncio
from my_code.excel import process_docx_and_return_path

async def main():
    output_path = await process_docx_and_return_path(
        "/Users/hanjiateng/PycharmProjects/PythonProject/副本四川表格汇总(1).docx",
        headings=["1", "1.1","1.1.1","1.1.1.1","1.1.1.1.1"],
        output_docx_path = "/Users/hanjiateng/PycharmProjects/PythonProject/processed_result/高性能处理.docx"

    )
    print(f"生成路径: {output_path}")

asyncio.run(main())
