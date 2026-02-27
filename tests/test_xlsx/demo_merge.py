import os
from pathlib import Path

from machtrans.xlsx import XlsxSheetMerger


def run_demo() -> None:
    """
    使用环境变量:
    - XLSX_DEMO_INPUT_FILE: 原始 xlsx（用于生成输出文件名）
    - XLSX_DEMO_OUTPUT_DIR: 拆分后的 xlsx 所在目录（输入目录）
    """

    original_input_file = os.getenv("XLSX_DEMO_INPUT_FILE")
    split_dir = os.getenv("XLSX_DEMO_OUTPUT_DIR")

    if not original_input_file or not split_dir:
        raise ValueError(
            "Please set XLSX_DEMO_INPUT_FILE and XLSX_DEMO_OUTPUT_DIR before running."
        )

    original_input_path = Path(original_input_file)
    split_dir_path = Path(split_dir)

    if not split_dir_path.exists() or not split_dir_path.is_dir():
        raise NotADirectoryError(f"XLSX_DEMO_OUTPUT_DIR is not a directory: {split_dir_path}")

    split_files = sorted(
        p for p in split_dir_path.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"
    )
    if not split_files:
        raise ValueError(f"No .xlsx files found in {split_dir_path}")

    merged_output_file = split_dir_path / f"{original_input_path.stem}_merged.xlsx"

    print("original input file:", original_input_path)
    print("split dir:", split_dir_path)
    print(f"found {len(split_files)} split files")
    for path in split_files:
        print(" -", path)

    merger = XlsxSheetMerger(split_files)
    merged_path = merger.merge(merged_output_file, overwrite=True)

    print("merged output:", merged_path)


if __name__ == "__main__":
    run_demo()
