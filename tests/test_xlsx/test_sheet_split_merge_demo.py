import os
from pathlib import Path

from openpyxl import load_workbook

from machtrans.xlsx import XlsxSheetMerger, XlsxSheetSplitter


def run_demo() -> None:
    """
    Demo env vars:
    - XLSX_DEMO_INPUT_FILE: source xlsx path
    - XLSX_DEMO_OUTPUT_DIR: output directory
    """

    input_file = os.getenv("XLSX_DEMO_INPUT_FILE")
    output_dir = os.getenv("XLSX_DEMO_OUTPUT_DIR")

    if not input_file or not output_dir:
        raise ValueError(
            "Please set XLSX_DEMO_INPUT_FILE and XLSX_DEMO_OUTPUT_DIR before running."
        )

    input_path = Path(input_file)
    base_output_dir = Path(output_dir)
    split_output_dir = base_output_dir / "split_sheets"
    merged_output_file = base_output_dir / "merged_from_split.xlsx"

    splitter = XlsxSheetSplitter(input_path)
    split_files = splitter.split(split_output_dir, overwrite=True)
    print(f"Split {len(split_files)} sheets into: {split_output_dir}")
    for path in split_files:
        print(f"  - {path}")

    merger = XlsxSheetMerger(split_files)
    merged_path = merger.merge(merged_output_file, overwrite=True)
    print(f"Merged output: {merged_path}")

    src_wb = load_workbook(input_path)
    merged_wb = load_workbook(merged_path)
    try:
        print(f"Source sheets: {len(src_wb.sheetnames)} -> {src_wb.sheetnames}")
        print(f"Merged sheets: {len(merged_wb.sheetnames)} -> {merged_wb.sheetnames}")
    finally:
        src_wb.close()
        merged_wb.close()


if __name__ == "__main__":
    run_demo()
