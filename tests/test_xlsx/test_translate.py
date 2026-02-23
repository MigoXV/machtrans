from openpyxl import load_workbook
import os
import asyncio
import openai
from tqdm import tqdm

client = openai.AsyncOpenAI()


async def translate(text: str) -> str:
    # 替换为你的翻译逻辑
    return text + "\n\n" + text + "_translated"


def auto_fit_row_heights(ws, line_height: float = 15.0) -> None:
    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            if isinstance(cell.value, str):
                lines = cell.value.count("\n") + 1
                max_lines = max(max_lines, lines)
        ws.row_dimensions[row[0].row].height = max_lines * line_height


async def translate_xlsx(input_file: str, sheet_name: str, output_file: str = "output.xlsx") -> None:
    wb = load_workbook(input_file, data_only=False)
    ws = wb[sheet_name]

    rows = list(ws.iter_rows())
    for row in tqdm(rows, desc="翻译中"):
        for cell in row:
            value = cell.value

            # 跳过空值
            if value is None:
                continue

            # 只处理字符串
            if not isinstance(value, str):
                continue

            # 跳过公式
            if value.startswith("="):
                continue

            # 只翻译合并单元格左上角（安全做法）
            if cell.coordinate in ws.merged_cells:
                # 只在左上角才有值，其它本身是None
                pass

            cell.value = await translate(value)

    auto_fit_row_heights(ws)
    wb.save(output_file)


async def main() -> None:
    input_file = os.getenv("INPUT_FILE")
    sheet_name = os.getenv("SHEET_NAME")
    print("input file:", input_file)
    print("sheet name:", sheet_name)
    await translate_xlsx(input_file, sheet_name)


if __name__ == "__main__":
    asyncio.run(main())
