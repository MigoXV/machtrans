from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from machtrans.docx.bilingual_docx import apply_translation_jsonl, make_default_output_path
def main() -> int:
    if len(sys.argv) not in {3, 4}:
        print(
            "Usage: poetry run python scripts/docx_bilingual/apply_translations.py "
            "<input.docx> <translations.jsonl> [output.docx]"
        )
        return 1

    input_docx = Path(sys.argv[1])
    translations_jsonl = Path(sys.argv[2])
    output_docx = Path(sys.argv[3]) if len(sys.argv) == 4 else make_default_output_path(input_docx)
    result = apply_translation_jsonl(input_docx, translations_jsonl, output_docx)
    print(f"Wrote bilingual DOCX to {output_docx} ({result['unit_count']} units)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
