from __future__ import annotations

import json
from collections.abc import Iterator
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph


DOCX_PATH = (
    Path(__file__).resolve().parents[2]
    / "data-bin/2026-03-02/02/滑坡工程地质勘查报告1.docx"
)


def _truncate_text(text: str, limit: int = 20) -> str:
    normalized = " ".join(text.split())
    if len(normalized) <= limit:
        return normalized
    return normalized[:limit] + "..."


def iter_block_items(document: DocumentObject) -> Iterator[Paragraph | Table]:
    for child in document.element.body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, document)
        elif isinstance(child, CT_Tbl):
            yield Table(child, document)


def paragraph_metadata(index: int, paragraph: Paragraph) -> dict[str, object]:
    return {
        "index": index,
        "type": "paragraph",
        "style": paragraph.style.name if paragraph.style is not None else None,
        "alignment": paragraph.alignment,
        "runs": len(paragraph.runs),
        "chars": len(paragraph.text),
        "content": _truncate_text(paragraph.text),
    }


def table_metadata(index: int, table: Table) -> dict[str, object]:
    rows = len(table.rows)
    cols = max((len(row.cells) for row in table.rows), default=0)
    cell_texts = [
        cell.text.strip()
        for row in table.rows
        for cell in row.cells
        if cell.text.strip()
    ]
    combined = " | ".join(cell_texts)
    return {
        "index": index,
        "type": "table",
        "style": table.style.name if table.style is not None else None,
        "rows": rows,
        "cols": cols,
        "non_empty_cells": len(cell_texts),
        "content": _truncate_text(combined),
    }


def main() -> None:
    document = Document(DOCX_PATH)

    for index, block in enumerate(iter_block_items(document), start=1):
        if isinstance(block, Paragraph):
            metadata = paragraph_metadata(index, block)
        else:
            metadata = table_metadata(index, block)
        print(json.dumps(metadata, ensure_ascii=False))


if __name__ == "__main__":
    main()
