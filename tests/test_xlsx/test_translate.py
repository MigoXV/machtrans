import asyncio
import math
import os
import unicodedata

import openai
from openpyxl import load_workbook
from tqdm import tqdm

client = openai.AsyncOpenAI()


async def translate(text: str) -> str:
    response = await client.responses.create(
        model="gpt-5-nano",
        instructions=(
            "你是专业翻译。将用户提供的法语文本翻译成简体中文。"
            "只输出中文译文，不要解释，不要加引号，不要重复原文。"
            "尽量保留原有语气、格式、换行。"
        ),
        input=text,
        text={"format": {"type": "text"}},
    )

    translated = (response.output_text or "").strip()
    if not translated:
        raise RuntimeError("翻译失败：模型未返回可用文本")

    return f"{text}\n\n{translated}"


def _estimate_lines(text: str, cell_width: float, font_size: float) -> int:
    """
    估算文本在给定单元格像素宽度和字体大小下实际渲染的行数。
    cell_width: 单元格有效宽度（Excel 列宽单位）
    font_size: 字体大小 pt
    """

    if not text:
        return 1

    scale = font_size / 11.0
    total_lines = 0

    for segment in text.split("\n"):
        if not segment:
            total_lines += 1
            continue
        # 估算该段宽度（Excel 列宽单位）
        # Latin 字符约 0.7 单位，CJK 全角约 1.6 单位（11pt 基准）
        seg_width = 0.0
        for c in segment:
            ea = unicodedata.east_asian_width(c)
            if ea in ("W", "F"):  # 全角 / Wide
                seg_width += 1.6 * scale
            else:
                seg_width += 0.7 * scale
        wrapped = math.ceil(seg_width / cell_width) if cell_width > 0 else 1
        total_lines += max(wrapped, 1)

    return max(total_lines, 1)


def _get_merged_col_span(ws, cell):
    """获取单元格所属合并区域的列跨度（列字母列表）"""
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            return merged_range.min_col, merged_range.max_col
    return cell.column, cell.column


def auto_fit_row_heights(ws) -> None:
    from openpyxl.utils import get_column_letter

    for row in ws.iter_rows():
        max_lines = 1
        row_font_size = 11.0

        for cell in row:
            if not isinstance(cell.value, str):
                continue

            # 字体大小
            font_size = 11.0
            if cell.font and cell.font.size:
                font_size = float(cell.font.size)
            row_font_size = font_size

            # 计算有效列宽（考虑合并单元格）
            min_col, max_col = _get_merged_col_span(ws, cell)
            total_width = 0.0
            for col_idx in range(min_col, max_col + 1):
                col_letter = get_column_letter(col_idx)
                col_dim = ws.column_dimensions.get(col_letter)
                total_width += col_dim.width if (col_dim and col_dim.width) else 8.0

            lines = _estimate_lines(cell.value, total_width, font_size)
            max_lines = max(max_lines, lines)

        # 行高 = 行数 × 字体大小 × 行距系数
        ws.row_dimensions[row[0].row].height = max_lines * row_font_size * 1.2


async def translate_xlsx(
    input_file: str, sheet_name: str, output_file: str = "output.xlsx"
) -> None:
    wb = load_workbook(input_file, data_only=False)
    ws = wb[sheet_name]

    semaphore = asyncio.Semaphore(40)
    cells_to_translate = []

    for row in ws.iter_rows():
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

            cells_to_translate.append(cell)

    async def _translate_cell(cell) -> None:
        async with semaphore:
            translated_value = await translate(cell.value)
            cell.value = translated_value
            tqdm.write(f"[{cell.coordinate}] {translated_value}")

    tasks = [asyncio.create_task(_translate_cell(cell)) for cell in cells_to_translate]
    for task in tqdm(asyncio.as_completed(tasks), total=len(tasks), desc="翻译中"):
        await task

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
