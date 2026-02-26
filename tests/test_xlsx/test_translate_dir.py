import asyncio
import os
from pathlib import Path

from tqdm import tqdm

from test_translate import translate_xlsx


async def translate_xlsx_dir(
    input_dir: str | Path,
    output_dir: str | Path,
    sheet_name: str | None = None,
    *,
    source_lang: str | None = None,
    target_lang: str | None = None,
) -> None:
    input_path = Path(input_dir)
    output_path = Path(output_dir)

    if not input_path.exists():
        raise FileNotFoundError(f"Input dir not found: {input_path}")
    if not input_path.is_dir():
        raise NotADirectoryError(f"Input path is not a directory: {input_path}")

    output_path.mkdir(parents=True, exist_ok=True)

    xlsx_files = sorted(
        [p for p in input_path.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"]
    )
    if not xlsx_files:
        raise ValueError(f"No .xlsx files found in {input_path}")

    for src_file in tqdm(xlsx_files, desc="Translating xlsx files", unit="file"):
        dst_file = output_path / src_file.name
        tqdm.write(f"Translating: {src_file} -> {dst_file}")
        await translate_xlsx(
            str(src_file),
            sheet_name,
            str(dst_file),
            source_lang=source_lang,
            target_lang=target_lang,
        )


async def main() -> None:
    input_dir = os.getenv("INPUT_DIR")
    output_dir = os.getenv("OUTPUT_DIR")
    sheet_name = os.getenv("SHEET_NAME")
    openai_model = os.getenv("OPENAI_MODEL", "gpt-5-nano")
    source_lang = os.getenv("OPENAI_SOURCE_LANG", "法语")
    target_lang = os.getenv("OPENAI_TARGET_LANG", "简体中文")

    print("input dir:", input_dir)
    print("output dir:", output_dir)
    print("sheet name:", sheet_name)
    print("openai model:", openai_model)
    print("source lang:", source_lang)
    print("target lang:", target_lang)

    if not input_dir or not output_dir:
        raise ValueError("INPUT_DIR and OUTPUT_DIR are required")

    await translate_xlsx_dir(
        input_dir,
        output_dir,
        sheet_name,
        source_lang=source_lang,
        target_lang=target_lang,
    )


if __name__ == "__main__":
    asyncio.run(main())
