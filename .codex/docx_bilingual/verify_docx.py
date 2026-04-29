from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from machtrans.docx.bilingual_docx import verify_translation_jsonl
def main() -> int:
    if len(sys.argv) != 3:
        print(
            "Usage: poetry run python scripts/docx_bilingual/verify_docx.py "
            "<input.docx> <translations.jsonl>"
        )
        return 1

    input_docx = Path(sys.argv[1])
    translations_jsonl = Path(sys.argv[2])
    report = verify_translation_jsonl(input_docx, translations_jsonl)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
