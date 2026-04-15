from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from machtrans.docx.model import ParagraphFragment, ParagraphUnit
from machtrans.docx.segment import split_translation_units


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NSMAP = {"w": W_NS}

DOCUMENT_XML_PATH = "word/document.xml"
FOOTER_GLOB_PREFIX = "word/footer"
FOOTNOTES_XML_PATH = "word/footnotes.xml"
ENDNOTES_XML_PATH = "word/endnotes.xml"


def w_tag(local_name: str) -> str:
    return f"{{{W_NS}}}{local_name}"


def qn_attr(local_name: str) -> str:
    return f"{{{XML_NS}}}{local_name}"


def local_name(node: etree._Element) -> str:
    return etree.QName(node).localname


@dataclass
class ParagraphContext:
    unit: ParagraphUnit
    paragraph: etree._Element
    fragments: list[ParagraphFragment]
    run_lookup: list[etree._Element]
    node_lookup: list[etree._Element]


def read_document_tree(docx_path: Path) -> tuple[etree._ElementTree, etree._Element]:
    with ZipFile(docx_path) as archive:
        root = etree.fromstring(archive.read(DOCUMENT_XML_PATH))
    return etree.ElementTree(root), root


def extract_paragraph_contexts(docx_path: Path) -> list[ParagraphContext]:
    _, root = read_document_tree(docx_path)
    return extract_paragraph_contexts_from_root(root)


def extract_units(docx_path: Path) -> list[ParagraphUnit]:
    return [context.unit for context in extract_paragraph_contexts(docx_path)]


def extract_paragraph_contexts_from_root(root: etree._Element) -> list[ParagraphContext]:
    body = root.find("w:body", namespaces=NSMAP)
    if body is None:
        return []

    contexts: list[ParagraphContext] = []
    sequence = 1

    for block_index, child in enumerate(body):
        tag = local_name(child)
        if tag == "p":
            context = _build_context(
                child,
                location=f"body/p[{block_index}]",
                is_table_cell=False,
                sequence=sequence,
            )
            if context is not None:
                contexts.append(context)
                sequence += 1
            continue

        if tag == "tbl":
            for context in _iter_table_contexts(child, block_index, sequence):
                contexts.append(context)
                sequence += 1

    return contexts


def collect_package_report(docx_path: Path) -> dict[str, object]:
    with ZipFile(docx_path) as archive:
        names = set(archive.namelist())
        footer_names = sorted(name for name in names if name.startswith(FOOTER_GLOB_PREFIX))
        return {
            "document_xml": DOCUMENT_XML_PATH in names,
            "footnotes_xml": FOOTNOTES_XML_PATH in names,
            "endnotes_xml": ENDNOTES_XML_PATH in names,
            "footer_xml_files": footer_names,
            "unit_count": len(extract_units(docx_path)),
        }


def _iter_table_contexts(
    table: etree._Element,
    block_index: int,
    sequence: int,
) -> list[ParagraphContext]:
    contexts: list[ParagraphContext] = []
    running_sequence = sequence

    rows = table.findall("w:tr", namespaces=NSMAP)
    for row_index, row in enumerate(rows):
        cells = row.findall("w:tc", namespaces=NSMAP)
        for cell_index, cell in enumerate(cells):
            paragraphs = cell.findall("w:p", namespaces=NSMAP)
            for paragraph_index, paragraph in enumerate(paragraphs):
                context = _build_context(
                    paragraph,
                    location=(
                        f"body/tbl[{block_index}]/tr[{row_index}]"
                        f"/tc[{cell_index}]/p[{paragraph_index}]"
                    ),
                    is_table_cell=True,
                    sequence=running_sequence,
                )
                if context is None:
                    continue
                contexts.append(context)
                running_sequence += 1
    return contexts


def _build_context(
    paragraph: etree._Element,
    location: str,
    is_table_cell: bool,
    sequence: int,
) -> ParagraphContext | None:
    fragments, run_lookup, node_lookup = _collect_paragraph_fragments(paragraph)
    raw_text = "".join(fragment.text for fragment in fragments)
    if not raw_text.strip():
        return None

    sentences = split_translation_units(raw_text)
    if not sentences:
        return None

    unit = ParagraphUnit(
        unit_id=f"unit-{sequence:04d}",
        location=location,
        raw_text=raw_text,
        sentences=sentences,
        is_table_cell=is_table_cell,
    )
    return ParagraphContext(
        unit=unit,
        paragraph=paragraph,
        fragments=fragments,
        run_lookup=run_lookup,
        node_lookup=node_lookup,
    )


def _collect_paragraph_fragments(
    paragraph: etree._Element,
) -> tuple[list[ParagraphFragment], list[etree._Element], list[etree._Element]]:
    fragments: list[ParagraphFragment] = []
    run_lookup: list[etree._Element] = []
    node_lookup: list[etree._Element] = []
    cursor = 0

    runs = paragraph.xpath("./w:r | ./w:hyperlink/w:r", namespaces=NSMAP)
    for run_index, run in enumerate(runs):
        run_lookup.append(run)
        for child in run:
            tag = local_name(child)
            if tag == "rPr":
                continue
            if tag == "t":
                text = child.text or ""
                if not text:
                    continue
                node_lookup.append(child)
                fragments.append(
                    ParagraphFragment(
                        kind="text",
                        start=cursor,
                        end=cursor + len(text),
                        text=text,
                        run_index=run_index,
                        text_index=len(node_lookup) - 1,
                    )
                )
                cursor += len(text)
                continue
            if tag == "tab":
                node_lookup.append(child)
                fragments.append(
                    ParagraphFragment(
                        kind="tab",
                        start=cursor,
                        end=cursor + 1,
                        text="\t",
                        run_index=run_index,
                        text_index=len(node_lookup) - 1,
                    )
                )
                cursor += 1
                continue
            if tag in {"br", "cr"} and child.get(w_tag("type")) != "page":
                node_lookup.append(child)
                fragments.append(
                    ParagraphFragment(
                        kind="br",
                        start=cursor,
                        end=cursor + 1,
                        text="\n",
                        run_index=run_index,
                        text_index=len(node_lookup) - 1,
                    )
                )
                cursor += 1

    return fragments, run_lookup, node_lookup

