from __future__ import annotations

import json
from pathlib import Path

from machtrans.docx.extractor import collect_package_report, extract_units
from machtrans.docx.writer import apply_bilingual_translations, load_translation_records


def export_translation_units(input_docx: Path, output_jsonl: Path) -> int:
    units = extract_units(input_docx)
    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    with output_jsonl.open("w", encoding="utf-8") as handle:
        for unit in units:
            payload = unit.to_record()
            payload["fr_sentences"] = []
            handle.write(json.dumps(payload, ensure_ascii=False) + "\n")
    return len(units)


def apply_translation_jsonl(
    input_docx: Path,
    translations_jsonl: Path,
    output_docx: Path,
) -> dict[str, int]:
    records = load_translation_records(translations_jsonl)
    return apply_bilingual_translations(input_docx, output_docx, records)


def verify_translation_jsonl(input_docx: Path, translations_jsonl: Path) -> dict[str, object]:
    units = extract_units(input_docx)
    records = load_translation_records(translations_jsonl)

    missing = [unit.unit_id for unit in units if unit.unit_id not in records]
    mismatched = [
        unit.unit_id
        for unit in units
        if unit.unit_id in records
        and len(records[unit.unit_id].fr_sentences) != len(unit.sentences)
    ]

    return {
        "docx": collect_package_report(input_docx),
        "translation_records": len(records),
        "expected_records": len(units),
        "missing_unit_ids": missing,
        "mismatched_unit_ids": mismatched,
    }


def make_default_output_path(input_docx: Path) -> Path:
    return input_docx.with_name(f"{input_docx.stem}_fr-zh-bilingual{input_docx.suffix}")


def merge_translation_chunks(chunks_dir: Path, output_jsonl: Path) -> dict[str, int]:
    chunk_paths = sorted(chunks_dir.glob("chunk_*.jsonl"))
    if not chunk_paths:
        raise FileNotFoundError(f"No chunk_*.jsonl files found in {chunks_dir}")

    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    merged_line_count = 0
    with output_jsonl.open("w", encoding="utf-8") as output_handle:
        for path in chunk_paths:
            for line in path.read_text(encoding="utf-8").splitlines():
                if not line.strip():
                    continue
                output_handle.write(line + "\n")
                merged_line_count += 1

    return {
        "chunk_count": len(chunk_paths),
        "line_count": merged_line_count,
    }
