from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell


CODE_ONLY_PATTERN = re.compile(r"^[A-Z]{1,6}[- ]?\d+[A-Z0-9-]*$", re.IGNORECASE)
NUMBER_UNIT_PATTERN = re.compile(r"^[\d\s.,xX×+\-=/()%²㎡mMcC]+$")


def is_translatable_text(text: str) -> bool:
    stripped = " ".join(text.strip().split())
    if not stripped:
        return False
    if stripped.startswith("="):
        return False
    if NUMBER_UNIT_PATTERN.fullmatch(stripped):
        return False
    if CODE_ONLY_PATTERN.fullmatch(stripped):
        return False
    return any(ch.isalpha() for ch in stripped)


def export_units(input_xlsx: Path, output_jsonl: Path) -> int:
    wb = load_workbook(input_xlsx, data_only=False)
    count = 0
    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    with output_jsonl.open("w", encoding="utf-8") as handle:
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell, MergedCell):
                        continue
                    if ws.row_dimensions[cell.row].hidden:
                        continue
                    if ws.column_dimensions[cell.column_letter].hidden:
                        continue
                    if not isinstance(cell.value, str):
                        continue
                    raw_text = cell.value
                    if not is_translatable_text(raw_text):
                        continue
                    count += 1
                    payload = {
                        "unit_id": f"unit-{count:04d}",
                        "sheet": ws.title,
                        "coordinate": cell.coordinate,
                        "raw_text": raw_text,
                        "target_text": "",
                    }
                    handle.write(json.dumps(payload, ensure_ascii=False) + "\n")
    wb.close()
    return count


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: poetry run python .codex/xlsx_bilingual/export_units.py <input.xlsx> <output.jsonl>")
        return 1
    count = export_units(Path(sys.argv[1]), Path(sys.argv[2]))
    print(f"Exported {count} translation units to {sys.argv[2]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
