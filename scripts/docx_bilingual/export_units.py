from __future__ import annotations

import sys
from pathlib import Path

from machtrans.docx.bilingual_docx import export_translation_units


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: poetry run python scripts/docx_bilingual/export_units.py <input.docx> <output.jsonl>")
        return 1

    input_docx = Path(sys.argv[1])
    output_jsonl = Path(sys.argv[2])
    count = export_translation_units(input_docx, output_jsonl)
    print(f"Exported {count} translation units to {output_jsonl}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
