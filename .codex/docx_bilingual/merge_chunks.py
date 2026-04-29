from __future__ import annotations

import sys
from pathlib import Path


def main() -> int:
    if len(sys.argv) != 3:
        print(
            "Usage: poetry run python scripts/docx_bilingual/merge_chunks.py "
            "<chunks_dir> <output.jsonl>"
        )
        return 1

    chunks_dir = Path(sys.argv[1])
    output_jsonl = Path(sys.argv[2])
    chunk_paths = sorted(chunks_dir.glob("chunk_*.jsonl"))
    if not chunk_paths:
        print(f"No chunk_*.jsonl files found in {chunks_dir}")
        return 1

    merged_lines: list[str] = []
    for path in chunk_paths:
        merged_lines.extend(
            line for line in path.read_text(encoding="utf-8").splitlines() if line.strip()
        )

    output_jsonl.write_text("\n".join(merged_lines) + "\n", encoding="utf-8")
    print(f"Merged {len(chunk_paths)} chunks into {output_jsonl}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
