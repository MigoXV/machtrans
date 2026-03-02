import asyncio
import math
import os
import unicodedata
from collections.abc import AsyncIterable
from pathlib import Path

from openpyxl import load_workbook
from tqdm import tqdm

from machtrans.translate.translators.engineering import EngineeringTranslator

# 将 xlsx 文件所有 sheet（或指定 sheet 列表）中的文本翻译为目标语言并保存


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
            required_height = lines * font_size * 1.35 + 2.0
            row_span = max_row - min_row + 1
            per_row_height = required_height / row_span

            for row_idx in range(min_row, max_row + 1):
                row_height_requirements[row_idx] = max(
                    row_height_requirements.get(row_idx, 0.0), per_row_height
                )

    for row_idx, required_height in row_height_requirements.items():
        ws.row_dimensions[row_idx].height = required_height


# 翻译单个 sheet
async def translate_sheet(
    ws,
    translator: EngineeringTranslator,
    source_name: str = "",
) -> None:
    sheet_name = ws.title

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
            cells_to_translate.append(cell)

    if not cells_to_translate:
        print(f"  [skip] sheet '{sheet_name}' has no translatable cells")
        return

    print(f"  [sheet] '{sheet_name}': {len(cells_to_translate)} cells to translate")

    async def _cell_values() -> AsyncIterable[str]:
        for cell in cells_to_translate:
            yield cell.value

    async def _context_values() -> AsyncIterable[str]:
        for cell in cells_to_translate:
            if isinstance(cell.value, str) and cell.value.strip():
                yield f"[{cell.coordinate}] {cell.value.strip()}"

    translations = await translator.translate(
        _cell_values(),
        context_text_itr=_context_values(),
        source_name=source_name,
        section_name=sheet_name,
    )

    for cell, translated in zip(cells_to_translate, translations, strict=False):
        cell.value = translated
        tqdm.write(f"  [{sheet_name}][{cell.coordinate}] {translated}")

    auto_fit_row_heights(ws)


# 读取 xlsx → 遍历所有 sheet 逐一翻译 → 保存输出文件
async def translate_xlsx_sheets(
    input_file: str,
    output_file: str | None = None,
    sheet_names: list[str] | None = None,
    *,
    source_lang: str | None = None,
    target_lang: str | None = None,
) -> None:
    input_path = Path(input_file)
    if output_file is None:
        output_file = str(input_path.with_stem(input_path.stem + "_translated"))

    wb = load_workbook(input_file, data_only=False)

    # 确定要翻译的 sheet 列表
    if sheet_names:
        missing = [s for s in sheet_names if s not in wb.sheetnames]
        if missing:
            raise ValueError(f"Sheet(s) not found: {missing}. Available: {wb.sheetnames}")
        selected = sheet_names
    else:
        selected = wb.sheetnames

    print(f"Input:  {input_file}")
    print(f"Output: {output_file}")
    print(f"Sheets to translate ({len(selected)}): {selected}")

    translator = EngineeringTranslator(
        api_key=os.getenv("OPENAI_API_KEY"),
        base_url=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1/"),
        model=os.getenv("OPENAI_MODEL", "gpt-5-nano"),
        source_lang=source_lang or os.getenv("OPENAI_SOURCE_LANG", "法语"),
        target_lang=target_lang or os.getenv("OPENAI_TARGET_LANG", "简体中文"),
    )

    for name in selected:
        ws = wb[name]
        await translate_sheet(ws, translator, source_name=input_path.name)

    wb.save(output_file)
    print(f"Saved: {output_file}")


# 入口：从环境变量读取参数
async def main() -> None:
    input_file = os.getenv("INPUT_FILE")
    if not input_file:
        raise ValueError("INPUT_FILE environment variable is required")

    output_file = os.getenv("OUTPUT_FILE")  # 可选，默认在同目录生成 _translated 后缀文件

    # SHEET_NAMES 支持逗号分隔多个 sheet，留空则翻译全部
    sheet_names_env = os.getenv("SHEET_NAMES", "").strip()
    sheet_names = [s.strip() for s in sheet_names_env.split(",") if s.strip()] or None

    openai_model = os.getenv("OPENAI_MODEL", "gpt-5-nano")
    source_lang = os.getenv("OPENAI_SOURCE_LANG", "法语")
    target_lang = os.getenv("OPENAI_TARGET_LANG", "简体中文")

    print("input file:", input_file)
    print("output file:", output_file or "(auto)")
    print("sheet names:", sheet_names or "(all)")
    print("openai model:", openai_model)
    print("source lang:", source_lang)
    print("target lang:", target_lang)

    await translate_xlsx_sheets(
        input_file,
        output_file=output_file,
        sheet_names=sheet_names,
        source_lang=source_lang,
        target_lang=target_lang,
    )


if __name__ == "__main__":
    asyncio.run(main())
