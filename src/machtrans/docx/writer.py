from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from machtrans.docx.extractor import (
    DOCUMENT_XML_PATH,
    NSMAP,
    ParagraphContext,
    extract_paragraph_contexts,
    qn_attr,
    w_tag,
)
from machtrans.docx.model import ParagraphFragment, TranslationRecord


def load_translation_records(jsonl_path: Path) -> dict[str, TranslationRecord]:
    records: dict[str, TranslationRecord] = {}
    with jsonl_path.open("r", encoding="utf-8") as handle:
        for line_number, line in enumerate(handle, start=1):
            stripped = line.strip()
            if not stripped:
                continue
            payload = json.loads(stripped)
            unit_id = payload["unit_id"]
            fr_sentences = payload.get("fr_sentences") or []
            if not isinstance(fr_sentences, list):
                raise ValueError(f"Line {line_number}: fr_sentences must be a list.")
            records[unit_id] = TranslationRecord(
                unit_id=unit_id,
                fr_sentences=[str(item) for item in fr_sentences],
            )
    return records


def apply_bilingual_translations(
    input_docx: Path,
    output_docx: Path,
    translation_records: dict[str, TranslationRecord],
) -> dict[str, int]:
    contexts = extract_paragraph_contexts(input_docx)
    expected_ids = [context.unit.unit_id for context in contexts]

    missing = [unit_id for unit_id in expected_ids if unit_id not in translation_records]
    if missing:
        raise ValueError(f"Missing translation records for unit ids: {missing[:5]}")

    with ZipFile(input_docx) as source_archive:
        document_root = etree.fromstring(source_archive.read(DOCUMENT_XML_PATH))
        source_entries = {
            info.filename: source_archive.read(info.filename)
            for info in source_archive.infolist()
        }

    fresh_contexts = extract_paragraph_contexts_from_document_root(document_root)
    for context in fresh_contexts:
        record = translation_records[context.unit.unit_id]
        if len(record.fr_sentences) != len(context.unit.sentences):
            raise ValueError(
                f"Translation count mismatch for {context.unit.unit_id}: "
                f"expected {len(context.unit.sentences)}, got {len(record.fr_sentences)}"
            )
        _rewrite_paragraph(context, record.fr_sentences)

    source_entries[DOCUMENT_XML_PATH] = etree.tostring(
        document_root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone="yes",
    )

    with ZipFile(output_docx, "w", compression=ZIP_DEFLATED) as output_archive:
        for name, data in source_entries.items():
            output_archive.writestr(name, data)

    return {"unit_count": len(fresh_contexts)}


def extract_paragraph_contexts_from_document_root(
    document_root: etree._Element,
) -> list[ParagraphContext]:
    from machtrans.docx.extractor import extract_paragraph_contexts_from_root

    return extract_paragraph_contexts_from_root(document_root)


def _rewrite_paragraph(context: ParagraphContext, fr_sentences: list[str]) -> None:
    rebuilt_children: list[etree._Element] = []

    for index, (sentence, fr_text) in enumerate(zip(context.unit.sentences, fr_sentences)):
        source_pieces = _slice_sentence_fragments(context, sentence.start, sentence.end)
        if not source_pieces:
            continue

        style_run = context.run_lookup[source_pieces[0].run_index]
        rebuilt_children.append(_build_text_run(style_run, fr_text.strip()))
        rebuilt_children.append(_build_break_run(style_run))

        for piece in source_pieces:
            rebuilt_children.append(_build_piece_run(context, piece))

        if index < len(context.unit.sentences) - 1:
            rebuilt_children.append(_build_break_run(style_run))

    if not rebuilt_children:
        return

    new_children: list[etree._Element] = []
    inserted = False
    for child in context.paragraph:
        if child.tag in {w_tag("r"), w_tag("hyperlink")}:
            if not inserted:
                new_children.extend(rebuilt_children)
                inserted = True
            continue
        new_children.append(child)

    if not inserted:
        new_children.extend(rebuilt_children)

    context.paragraph[:] = new_children


def _slice_sentence_fragments(
    context: ParagraphContext,
    start: int,
    end: int,
) -> list[ParagraphFragment]:
    pieces: list[ParagraphFragment] = []
    for fragment in context.fragments:
        overlap_start = max(start, fragment.start)
        overlap_end = min(end, fragment.end)
        if overlap_start >= overlap_end:
            continue

        if fragment.kind == "text":
            relative_start = overlap_start - fragment.start
            relative_end = overlap_end - fragment.start
            text = fragment.text[relative_start:relative_end]
        else:
            text = fragment.text

        pieces.append(
            ParagraphFragment(
                kind=fragment.kind,
                start=overlap_start,
                end=overlap_end,
                text=text,
                run_index=fragment.run_index,
                text_index=fragment.text_index,
            )
        )

    return pieces


def _build_piece_run(
    context: ParagraphContext,
    fragment: ParagraphFragment,
) -> etree._Element:
    source_run = context.run_lookup[fragment.run_index]
    source_node = context.node_lookup[fragment.text_index]
    run = _clone_run_style(source_run)

    if fragment.kind == "text":
        text_node = deepcopy(source_node)
        text_node.text = fragment.text
        if fragment.text[:1].isspace() or fragment.text[-1:].isspace():
            text_node.set(qn_attr("space"), "preserve")
        elif qn_attr("space") in text_node.attrib:
            del text_node.attrib[qn_attr("space")]
        run.append(text_node)
        return run

    run.append(deepcopy(source_node))
    return run


def _build_text_run(source_run: etree._Element, text: str) -> etree._Element:
    run = _clone_run_style(source_run)
    text_node = etree.Element(w_tag("t"))
    text_node.text = text
    if text[:1].isspace() or text[-1:].isspace():
        text_node.set(qn_attr("space"), "preserve")
    run.append(text_node)
    return run


def _build_break_run(source_run: etree._Element) -> etree._Element:
    run = _clone_run_style(source_run)
    run.append(etree.Element(w_tag("br")))
    return run


def _clone_run_style(source_run: etree._Element) -> etree._Element:
    run = etree.Element(w_tag("r"))
    run_properties = source_run.find("w:rPr", namespaces=NSMAP)
    if run_properties is not None:
        run.append(deepcopy(run_properties))
    return run
