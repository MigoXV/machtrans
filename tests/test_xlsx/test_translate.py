import asyncio
import math
import os
import unicodedata
from collections.abc import AsyncIterable
from pathlib import Path

from openpyxl import load_workbook
from tqdm import tqdm

from machtrans.translate.translators.engineering import EngineeringTranslator

# 将 xlsx 文件指定 sheet 中的文本翻译为中文并保存


# 估算字符在 Excel 列宽单位中的显示宽度（经验值，偏保守）
def _char_width_units(char: str) -> float:
    if char == "\t":
        return 4.0
    if char == " ":
        return 0.6

    ea = unicodedata.east_asian_width(char)
    if ea in ("W", "F"):
        return 2.0
    if ea == "A":
        return 1.4

    cat = unicodedata.category(char)
    if cat.startswith("P"):
        return 0.8 if ord(char) < 128 else 1.2

    if ord(char) < 128:
        if char.isupper() or char.isdigit():
            return 1.0
        return 0.9

    return 1.2


# 估算文本在单元格中的行数（考虑中英文宽度差异与自动换行）
def _estimate_lines(text: str, cell_width: float, font_size: float) -> int:
    if not text:
        return 1

    scale = font_size / 11.0
    total_lines = 0
    # Excel 单元格有左右内边距；直接用列宽会偏乐观，导致行高偏小
    effective_width = max(cell_width - 1.2, 1.0)

    for segment in text.split("\n"):
        if not segment:
            total_lines += 1
            continue

        seg_width = 0.0
        for char in segment:
            seg_width += _char_width_units(char) * scale

        wrapped = math.ceil(seg_width / effective_width) if effective_width > 0 else 1
        total_lines += max(wrapped, 1)

    return max(total_lines, 1)


# 获取单元格所在合并区域，未合并则返回自身位置
def _get_merged_span(ws, cell):
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            return (
                merged_range.min_row,
                merged_range.max_row,
                merged_range.min_col,
                merged_range.max_col,
            )
    return cell.row, cell.row, cell.column, cell.column


# 根据单元格内容和列宽自动调整所有行高
def auto_fit_row_heights(ws) -> None:
    from openpyxl.utils import get_column_letter

    row_height_requirements: dict[int, float] = {}
    default_col_width = (
        float(ws.sheet_format.defaultColWidth)
        if ws.sheet_format and ws.sheet_format.defaultColWidth
        else 8.43
    )

    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            font_size = 11.0
            if cell.font and cell.font.size:
                font_size = float(cell.font.size)

            min_row, max_row, min_col, max_col = _get_merged_span(ws, cell)
            total_width = 0.0
            for col_idx in range(min_col, max_col + 1):
                col_letter = get_column_letter(col_idx)
                col_dim = ws.column_dimensions.get(col_letter)
                total_width += (
                    float(col_dim.width)
                    if (col_dim and col_dim.width is not None)
                    else default_col_width
                )

            lines = _estimate_lines(cell.value, total_width, font_size)
            # 行高单位是 point，给一点额外余量避免“刚好卡住”
            required_height = lines * font_size * 1.35 + 2.0
            row_span = max_row - min_row + 1
            per_row_height = required_height / row_span

            for row_idx in range(min_row, max_row + 1):
                row_height_requirements[row_idx] = max(
                    row_height_requirements.get(row_idx, 0.0), per_row_height
                )

    for row_idx, required_height in row_height_requirements.items():
        ws.row_dimensions[row_idx].height = required_height


# 读取 xlsx → 翻译指定 sheet 的文本单元格 → 调整行高 → 保存输出文件
async def translate_xlsx(
    input_file: str,
    sheet_name: str | None,
    output_file: str = "output2.xlsx",
    *,
    source_lang: str | None = None,
    target_lang: str | None = None,
) -> None:
    wb = load_workbook(input_file, data_only=False)
    if len(wb.sheetnames) == 1:
        selected_sheet_name = wb.sheetnames[0]
        if sheet_name and sheet_name != selected_sheet_name:
            print(
                f"Only one sheet found, ignore SHEET_NAME={sheet_name!r}, "
                f"use {selected_sheet_name!r}"
            )
    else:
        if not sheet_name:
            raise ValueError(
                f"Workbook has multiple sheets {wb.sheetnames}, SHEET_NAME is required."
            )
        selected_sheet_name = sheet_name

    ws = wb[selected_sheet_name]

    # 收集所有需要翻译的字符串单元格（跳过空值、非字符串、公式）
    cells_to_translate = []
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if value is None:
                continue
            if not isinstance(value, str):
                continue
            if value.startswith("="):
                continue
            if cell.coordinate in ws.merged_cells:
                pass
            cells_to_translate.append(cell)

    translator = EngineeringTranslator(
        api_key=os.getenv("OPENAI_API_KEY"),
        base_url=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1/"),
        model=os.getenv("OPENAI_MODEL", "gpt-5-nano"),
        source_lang=source_lang or os.getenv("OPENAI_SOURCE_LANG", "法语"),
        target_lang=target_lang or os.getenv("OPENAI_TARGET_LANG", "简体中文"),
    )

    # 待翻译文本的异步迭代器
    async def _cell_values() -> AsyncIterable[str]:
        for cell in cells_to_translate:
            yield cell.value

    # 带坐标前缀的上下文文本，帮助模型理解位置语义
    async def _context_values() -> AsyncIterable[str]:
        for cell in cells_to_translate:
            if isinstance(cell.value, str) and cell.value.strip():
                yield f"[{cell.coordinate}] {cell.value.strip()}"

    translations = await translator.translate(
        _cell_values(),
        context_text_itr=_context_values(),
        source_name=Path(input_file).name if input_file else "",
        section_name=selected_sheet_name,
    )

    # 将翻译结果写回单元格并打印日志
    for cell, translated in zip(cells_to_translate, translations, strict=False):
        cell.value = translated
        tqdm.write(f"[{cell.coordinate}] {translated}")

    # 根据新内容调整行高后保存
    auto_fit_row_heights(ws)
    wb.save(output_file)


# 入口：从环境变量读取输入文件和 sheet 名称
async def main() -> None:
    input_file = os.getenv("INPUT_FILE")
    sheet_name = os.getenv("SHEET_NAME")
    openai_model = os.getenv("OPENAI_MODEL", "gpt-5-nano")
    source_lang = os.getenv("OPENAI_SOURCE_LANG", "法语")
    target_lang = os.getenv("OPENAI_TARGET_LANG", "简体中文")
    print("input file:", input_file)
    print("sheet name:", sheet_name)
    print("openai model:", openai_model)
    print("source lang:", source_lang)
    print("target lang:", target_lang)
    await translate_xlsx(
        input_file,
        sheet_name,
        source_lang=source_lang,
        target_lang=target_lang,
    )


if __name__ == "__main__":
    asyncio.run(main())
