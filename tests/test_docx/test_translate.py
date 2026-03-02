import asyncio
import os
from collections.abc import AsyncIterable, Iterator
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from tqdm import tqdm

from machtrans.translate.translators.engineering import EngineeringTranslator

# 将 docx 文件中的文本翻译为目标语言并保存


def iter_block_items(parent: DocumentObject | _Cell) -> Iterator[Paragraph | Table]:
    if isinstance(parent, DocumentObject):
        parent_elm = parent.element.body
    else:
        parent_elm = parent._tc

    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield Table(child, parent)


def iter_table_paragraphs(table: Table) -> Iterator[tuple[str, Paragraph]]:
    seen_cells: set[int] = set()

    for row_idx, row in enumerate(table.rows, start=1):
        for col_idx, cell in enumerate(row.cells, start=1):
            cell_id = id(cell._tc)
            if cell_id in seen_cells:
                continue
            seen_cells.add(cell_id)

            for block_idx, block in enumerate(iter_block_items(cell), start=1):
                if isinstance(block, Paragraph):
                    yield f"R{row_idx}C{col_idx}P{block_idx}", block
                else:
                    for nested_label, nested_paragraph in iter_table_paragraphs(block):
                        yield f"R{row_idx}C{col_idx}T{block_idx}:{nested_label}", nested_paragraph


def _is_translatable_text(text: str | None) -> bool:
    return isinstance(text, str) and bool(text.strip())


def _set_paragraph_text_preserve_format(paragraph: Paragraph, translated: str) -> None:
    text_runs = [run for run in paragraph.runs if run.text]
    if not text_runs:
        if translated:
            paragraph.add_run(translated)
        return

    text_runs[0].text = translated
    for run in text_runs[1:]:
        run.text = ""


# 读取 docx → 收集段落与表格单元格段落 → 翻译文本 → 保存输出文件
async def translate_docx(
    input_file: str,
    output_file: str = "output2.docx",
    *,
    source_lang: str | None = None,
    target_lang: str | None = None,
) -> None:
    document = Document(input_file)

    paragraphs_to_translate: list[tuple[str, Paragraph]] = []
    for block_idx, block in enumerate(iter_block_items(document), start=1):
        if isinstance(block, Paragraph):
            if _is_translatable_text(block.text):
                paragraphs_to_translate.append((f"P{block_idx}", block))
            continue

        for nested_label, paragraph in iter_table_paragraphs(block):
            if _is_translatable_text(paragraph.text):
                paragraphs_to_translate.append((f"T{block_idx}:{nested_label}", paragraph))

    translator = EngineeringTranslator(
        api_key=os.getenv("OPENAI_API_KEY"),
        base_url=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1/"),
        model=os.getenv("OPENAI_MODEL", "gpt-5-nano"),
        source_lang=source_lang or os.getenv("OPENAI_SOURCE_LANG", "法语"),
        target_lang=target_lang or os.getenv("OPENAI_TARGET_LANG", "简体中文"),
    )

    # 待翻译文本的异步迭代器
    async def _paragraph_values() -> AsyncIterable[str]:
        for _, paragraph in paragraphs_to_translate:
            yield paragraph.text

    # 带位置前缀的上下文文本，帮助模型理解段落语义
    async def _context_values() -> AsyncIterable[str]:
        for label, paragraph in paragraphs_to_translate:
            if _is_translatable_text(paragraph.text):
                yield f"[{label}] {paragraph.text.strip()}"

    translations = await translator.translate(
        _paragraph_values(),
        context_text_itr=_context_values(),
        source_name=Path(input_file).name if input_file else "",
        section_name="document",
    )

    # 将翻译结果写回段落并打印日志
    for (label, paragraph), translated in zip(
        paragraphs_to_translate, translations, strict=False
    ):
        _set_paragraph_text_preserve_format(paragraph, translated)
        tqdm.write(f"[{label}] {translated}")

    document.save(output_file)


# 入口：从环境变量读取输入文件
async def main() -> None:
    input_file = os.getenv("INPUT_FILE")
    openai_model = os.getenv("OPENAI_MODEL", "gpt-5-nano")
    source_lang = os.getenv("OPENAI_SOURCE_LANG", "法语")
    target_lang = os.getenv("OPENAI_TARGET_LANG", "简体中文")
    print("input file:", input_file)
    print("openai model:", openai_model)
    print("source lang:", source_lang)
    print("target lang:", target_lang)
    await translate_docx(
        input_file,
        source_lang=source_lang,
        target_lang=target_lang,
    )


if __name__ == "__main__":
    asyncio.run(main())
