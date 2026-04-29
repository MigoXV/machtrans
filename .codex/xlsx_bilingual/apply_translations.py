from __future__ import annotations

import json
import sys
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment


def load_records(jsonl_path: Path) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []
    with jsonl_path.open("r", encoding="utf-8") as handle:
        for line_number, line in enumerate(handle, start=1):
            stripped = line.strip()
            if not stripped:
                continue
            payload = json.loads(stripped)
            target_text = payload.get("target_text")
            if not isinstance(target_text, str) or not target_text.strip():
                raise ValueError(f"Line {line_number}: target_text must be a non-empty string")
            records.append(
                {
                    "unit_id": str(payload["unit_id"]),
                    "sheet": str(payload["sheet"]),
                    "coordinate": str(payload["coordinate"]),
                    "raw_text": str(payload["raw_text"]),
                    "target_text": target_text.strip(),
                }
            )
    return records


def make_default_output_path(input_xlsx: Path) -> Path:
    return input_xlsx.with_name(f"{input_xlsx.stem}_zh-fr-bilingual{input_xlsx.suffix}")


def apply_translations(input_xlsx: Path, translations_jsonl: Path, output_xlsx: Path) -> int:
    records = load_records(translations_jsonl)
    wb = load_workbook(input_xlsx, data_only=False)
    for record in records:
        ws = wb[record["sheet"]]
        cell = ws[record["coordinate"]]
        if cell.value != record["raw_text"]:
            raise ValueError(
                f"{record['unit_id']} source mismatch at {record['sheet']}!{record['coordinate']}: "
                f"expected {record['raw_text']!r}, got {cell.value!r}"
            )
        cell.value = f"{record['target_text']}\n{record['raw_text']}"
        alignment = copy(cell.alignment) if cell.alignment else Alignment()
        alignment.wrap_text = True
        cell.alignment = alignment
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)
    wb.close()
    return len(records)


def main() -> int:
    if len(sys.argv) not in {3, 4}:
        print(
            "Usage: poetry run python .codex/xlsx_bilingual/apply_translations.py "
            "<input.xlsx> <translations.jsonl> [output.xlsx]"
        )
        return 1
    input_xlsx = Path(sys.argv[1])
    translations_jsonl = Path(sys.argv[2])
    output_xlsx = Path(sys.argv[3]) if len(sys.argv) == 4 else make_default_output_path(input_xlsx)
    count = apply_translations(input_xlsx, translations_jsonl, output_xlsx)
    print(f"Wrote bilingual XLSX to {output_xlsx} ({count} units)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
