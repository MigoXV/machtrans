import asyncio
import json
import math
import os
import re
import unicodedata
from pathlib import Path

import openai
from openpyxl import load_workbook
from tqdm import tqdm

client = openai.AsyncOpenAI()

FORCED_TRANSLATION_RULES = {
    "ml": "延米",
    "unite": "单位",
    "forfait": "包干价",
}
DYNAMIC_RULES: dict[str, str] = {}

NO_TRANSLATE_UNIT_CACHE = {
    "m2",
    "m3",
    "ml",
    "m3/km",
    "m3.km",
}
NO_TRANSLATE_CODE_PATTERN = re.compile(r"^\d+[A-Z]\d+$")


def _build_translate_instructions(context_prompt: str) -> str:
    base = (
        "你是专业翻译。将用户提供的法语文本翻译成简体中文。"
        "只输出中文译文，不要解释，不要加引号，不要重复原文。"
        "尽量保留原有语气、格式、换行。"
        "如果单元格只有一个词、缩写或短语，请结合提供的文档上下文选择最贴切译法，"
        "并在全文中保持术语一致。"
        "如果你认为没有必要翻译（例如已经是常用术语、单位、代码等），可以直接返回原文。"
    )
    if not context_prompt:
        return base
    return f"{base}\n\n以下是基于文件名与全文提炼的翻译上下文（优先参考）：\n{context_prompt}"


def _normalize_for_compare(text: str) -> str:
    return " ".join(text.strip().split())


def _format_bilingual_output(source_text: str, translated_text: str) -> str:
    # 保证原文与译文之间恰好一个换行符分隔
    return f"{source_text.rstrip('\r\n')}\n{translated_text}"


def _match_forced_translation(text: str) -> str | None:
    normalized = text.strip().lower()
    if not normalized:
        return None
    return FORCED_TRANSLATION_RULES.get(normalized)


def _match_dynamic_translation(text: str) -> str | None:
    normalized = text.strip().lower()
    if not normalized:
        return None
    return DYNAMIC_RULES.get(normalized)


def _match_translation_rule(text: str) -> str | None:
    # 固定规则优先于动态规则
    return _match_forced_translation(text) or _match_dynamic_translation(text)


def _parse_context_and_dynamic_rules_strict(payload_text: str) -> tuple[str, dict[str, str]]:
    data = json.loads(payload_text)
    if not isinstance(data, dict):
        raise ValueError("上下文合并输出必须是 JSON object")

    if "context_prompt" not in data or "dynamic_rules" not in data:
        raise ValueError("JSON 必须包含 context_prompt 和 dynamic_rules 字段")

    context_prompt = data["context_prompt"]
    raw_rules = data["dynamic_rules"]

    if not isinstance(context_prompt, str) or not context_prompt.strip():
        raise ValueError("context_prompt 必须是非空字符串")
    if not isinstance(raw_rules, list):
        raise ValueError("dynamic_rules 必须是数组")

    dynamic_rules: dict[str, str] = {}
    for i, item in enumerate(raw_rules, start=1):
        if not isinstance(item, dict):
            raise ValueError(f"dynamic_rules[{i}] 必须是对象")
        if "source" not in item or "target" not in item:
            raise ValueError(f"dynamic_rules[{i}] 必须包含 source/target")
        src = item["source"]
        dst = item["target"]
        if not isinstance(src, str) or not isinstance(dst, str):
            raise ValueError(f"dynamic_rules[{i}] 的 source/target 必须是字符串")
        key = src.strip().lower()
        val = dst.strip()
        if not key or not val:
            raise ValueError(f"dynamic_rules[{i}] 的 source/target 不能为空")
        dynamic_rules[key] = val

    return context_prompt.strip(), dynamic_rules


def _is_common_unit_text(text: str) -> bool:
    s = text.strip()
    if not s:
        return False

    if s.lower() in NO_TRANSLATE_UNIT_CACHE:
        return True

    return bool(NO_TRANSLATE_CODE_PATTERN.fullmatch(s))


async def _response_text_or_raise(response, err_msg: str) -> str:
    text = (response.output_text or "").strip()
    if not text:
        raise RuntimeError(err_msg)
    return text


async def _stream_response_text_or_raise(
    *, header: str, err_msg: str, **response_kwargs
) -> str:
    # 新版 SDK 下 `stream=True` 会返回流对象；这里兼容 awaitable / 非 awaitable 两种返回形式。
    stream = client.responses.create(stream=True, **response_kwargs)
    if hasattr(stream, "__await__"):
        stream = await stream

    print(header, flush=True)
    parts: list[str] = []
    final_text: str | None = None
    async for event in stream:
        event_type = getattr(event, "type", None)
        if event_type == "response.output_text.delta":
            delta = getattr(event, "delta", "")
            if delta:
                parts.append(delta)
                print(delta, end="", flush=True)
        elif event_type == "response.output_text.done":
            final_text = getattr(event, "text", None) or final_text

    print("", flush=True)

    text = (final_text if final_text is not None else "".join(parts)).strip()
    if not text:
        raise RuntimeError(err_msg)
    return text


async def translate(text: str, context_prompt: str) -> str:
    rule_translation = _match_translation_rule(text)
    if rule_translation is not None:
        return _format_bilingual_output(text, rule_translation)

    if _is_common_unit_text(text):
        return text

    response = await client.responses.create(
        model="gpt-5-nano",
        instructions=_build_translate_instructions(context_prompt),
        input=text,
        text={"format": {"type": "text"}},
    )

    translated = await _response_text_or_raise(response, "翻译失败：模型未返回可用文本")
    if _normalize_for_compare(translated) == _normalize_for_compare(text):
        return text

    return _format_bilingual_output(text, translated)


def _chunk_lines(lines: list[str], max_chars: int = 12000) -> list[str]:
    chunks: list[str] = []
    current: list[str] = []
    current_len = 0

    for line in lines:
        line_len = len(line) + 1
        if current and current_len + line_len > max_chars:
            chunks.append("\n".join(current))
            current = []
            current_len = 0
        current.append(line)
        current_len += line_len

    if current:
        chunks.append("\n".join(current))

    return chunks


async def build_translation_context(
    input_file: str, sheet_name: str, cells_to_translate: list
) -> tuple[str, dict[str, str]]:
    file_name = Path(input_file).name if input_file else ""
    lines = []
    for cell in cells_to_translate:
        text = str(cell.value).strip()
        if not text:
            continue
        lines.append(f"[{cell.coordinate}] {text}")

    if not lines:
        return "", {}

    chunks = _chunk_lines(lines, max_chars=12000)
    tqdm.write(
        f"开始生成翻译上下文：文件={file_name or '(unknown)'}，sheet={sheet_name}，"
        f"文本单元格={len(lines)}，摘要分块={len(chunks)}"
    )

    chunk_summaries: list[str] = []
    for idx, chunk in enumerate(chunks, start=1):
        chunk_summary = await _stream_response_text_or_raise(
            header=f"\n[上下文摘要 {idx}/{len(chunks)}]",
            err_msg=f"上下文总结失败：第 {idx} 块未返回文本",
            model="gpt-5-nano",
            instructions=(
                "你在为Excel法语->中文批量翻译构建上下文。"
                "请根据给定文件名、工作表名和文本片段，输出简洁中文总结，帮助后续翻译单词/短语。"
                "重点输出：1) 文档主题/场景 2) 常见术语及推荐译法（法语->中文）"
                "3) 缩写/专有名词处理建议 4) 翻译风格（正式/技术/营销等）。"
                "不要复述全部原文，控制在400字以内。"
            ),
            input=(
                f"文件名: {file_name}\n"
                f"工作表: {sheet_name}\n"
                f"片段进度: {idx}/{len(chunks)}\n\n"
                "以下是该Excel中的法语单元格文本片段：\n"
                f"{chunk}"
            ),
            text={"format": {"type": "text"}},
        )
        chunk_summaries.append(chunk_summary)

    merge_input = (
        f"文件名: {file_name}\n"
        f"工作表: {sheet_name}\n\n"
        "以下是分块摘要，请合并去重：\n\n"
        + "\n\n".join(
            f"## 摘要{i}\n{summary}" for i, summary in enumerate(chunk_summaries, start=1)
        )
    )
    merge_instructions = (
        "你在合并多个（或单个）Excel翻译上下文摘要，用于指导后续法语->中文逐单元格翻译。"
        "必须只输出合法 JSON，不能输出 markdown、代码块、解释、前后缀文本。"
        "输出必须能被 Python json.loads 直接解析。"
        '固定结构：{"context_prompt":"...","dynamic_rules":[{"source":"法语","target":"中文"}]}。'
        "其中 context_prompt 为简洁可执行的翻译指导（主题/风格/判定原则）；"
        "dynamic_rules 为常见术语/缩写/短语的推荐译法（优先 10-30 项）。"
        "如果术语不足，也必须返回空数组。"
    )

    final_context = ""
    dynamic_rules: dict[str, str] = {}
    for attempt in range(1, 4):
        final_payload = await _stream_response_text_or_raise(
            header=f"\n[上下文摘要合并 尝试 {attempt}/3]",
            err_msg="上下文合并失败：未返回文本",
            model="gpt-5-nano",
            instructions=merge_instructions,
            input=merge_input,
            text={"format": {"type": "text"}},
        )
        try:
            final_context, dynamic_rules = _parse_context_and_dynamic_rules_strict(
                final_payload
            )
            break
        except Exception as e:
            tqdm.write(f"上下文合并 JSON 解析失败（第 {attempt}/3 次）: {e}")
            if attempt == 3:
                raise RuntimeError(
                    "上下文合并失败：模型未按要求输出可 json.loads 的严格 JSON"
                ) from e

    tqdm.write("翻译上下文总结完成")
    if dynamic_rules:
        preview = ", ".join(
            f"{k}->{v}" for k, v in list(dynamic_rules.items())[:10]
        )
        tqdm.write(f"动态术语规则 {len(dynamic_rules)} 条: {preview}")
    else:
        tqdm.write("动态术语规则 0 条")
    return final_context, dynamic_rules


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
    input_file: str, sheet_name: str, output_file: str = "output2.xlsx"
) -> None:
    wb = load_workbook(input_file, data_only=False)
    ws = wb[sheet_name]

    semaphore = asyncio.Semaphore(20)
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

    context_prompt, dynamic_rules = await build_translation_context(
        input_file, sheet_name, cells_to_translate
    )
    DYNAMIC_RULES.clear()
    DYNAMIC_RULES.update(dynamic_rules)
    translation_cache: dict[str, str] = {}
    inflight_translations: dict[str, asyncio.Task[str]] = {}
    cache_lock = asyncio.Lock()

    async def _translate_cached(text: str) -> tuple[str, bool]:
        async with cache_lock:
            cached = translation_cache.get(text)
            if cached is not None:
                return cached, True

            inflight = inflight_translations.get(text)
            if inflight is None:
                inflight = asyncio.create_task(translate(text, context_prompt))
                inflight_translations[text] = inflight
                created = True
            else:
                created = False

        try:
            result = await inflight
        except Exception:
            async with cache_lock:
                if inflight_translations.get(text) is inflight:
                    inflight_translations.pop(text, None)
            raise

        async with cache_lock:
            translation_cache[text] = result
            if inflight_translations.get(text) is inflight:
                inflight_translations.pop(text, None)

        return result, (not created)

    async def _translate_cell(cell) -> None:
        async with semaphore:
            translated_value, from_cache = await _translate_cached(cell.value)
            cell.value = translated_value
            cache_tag = "[cache] " if from_cache else ""
            tqdm.write(f"[{cell.coordinate}] {cache_tag}{translated_value}")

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
