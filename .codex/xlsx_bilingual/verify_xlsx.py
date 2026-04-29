from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def load_records(jsonl_path: Path) -> list[dict[str, object]]:
    records: list[dict[str, object]] = []
    with jsonl_path.open("r", encoding="utf-8") as handle:
        for line_number, line in enumerate(handle, start=1):
            stripped = line.strip()
            if not stripped:
                continue
            payload = json.loads(stripped)
            for key in ("unit_id", "sheet", "coordinate", "raw_text", "target_text"):
                if key not in payload:
                    raise ValueError(f"Line {line_number}: missing {key}")
            if not isinstance(payload["target_text"], str) or not payload["target_text"].strip():
                raise ValueError(f"Line {line_number}: target_text must be a non-empty string")
            records.append(payload)
    return records


def verify(input_xlsx: Path, translations_jsonl: Path) -> dict[str, object]:
    from export_units import export_units

    records = load_records(translations_jsonl)
    expected_path = translations_jsonl.with_suffix(".expected.tmp.jsonl")
    try:
        expected_count = export_units(input_xlsx, expected_path)
        expected_records = load_expected_records(expected_path)
    finally:
        if expected_path.exists():
            expected_path.unlink()

    expected_by_id = {record["unit_id"]: record for record in expected_records}
    records_by_id = {record["unit_id"]: record for record in records}
    missing = [unit_id for unit_id in expected_by_id if unit_id not in records_by_id]
    extra = [unit_id for unit_id in records_by_id if unit_id not in expected_by_id]
    mismatched: list[str] = []
    for unit_id, expected in expected_by_id.items():
        actual = records_by_id.get(unit_id)
        if actual is None:
            continue
        for key in ("sheet", "coordinate", "raw_text"):
            if actual[key] != expected[key]:
                mismatched.append(unit_id)
                break

    wb = load_workbook(input_xlsx, data_only=False)
    sheet_names = wb.sheetnames
    wb.close()
    return {
        "workbook_readable": True,
        "sheet_names": sheet_names,
        "translation_records": len(records),
        "expected_records": expected_count,
        "missing_unit_ids": missing,
        "extra_unit_ids": extra,
        "mismatched_unit_ids": mismatched,
    }


def load_expected_records(jsonl_path: Path) -> list[dict[str, object]]:
    records: list[dict[str, object]] = []
    with jsonl_path.open("r", encoding="utf-8") as handle:
        for line in handle:
            if line.strip():
                payload = json.loads(line)
                payload["target_text"] = "__expected__"
                records.append(payload)
    return records


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: poetry run python .codex/xlsx_bilingual/verify_xlsx.py <input.xlsx> <translations.jsonl>")
        return 1
    report = verify(Path(sys.argv[1]), Path(sys.argv[2]))
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if report["missing_unit_ids"] or report["extra_unit_ids"] or report["mismatched_unit_ids"]:
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
