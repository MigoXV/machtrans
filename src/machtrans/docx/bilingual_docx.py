from __future__ import annotations

import json
from pathlib import Path

import typer

from machtrans.docx.extractor import collect_package_report, extract_units
from machtrans.docx.writer import apply_bilingual_translations, load_translation_records

app = typer.Typer(help="Export, verify, and apply bilingual French-over-Chinese DOCX translations.")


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


@app.command("export")
def export_command(input: Path, output: Path) -> None:
    count = export_translation_units(input, output)
    typer.echo(f"Exported {count} translation units to {output}")


@app.command("apply")
def apply_command(input: Path, translations: Path, output: Path) -> None:
    result = apply_translation_jsonl(input, translations, output)
    typer.echo(f"Wrote bilingual DOCX to {output} ({result['unit_count']} units)")


@app.command("verify")
def verify_command(input: Path, translations: Path) -> None:
    result = verify_translation_jsonl(input, translations)
    typer.echo(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    app()
