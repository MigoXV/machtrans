import os
from pathlib import Path

import pytest
from openpyxl import load_workbook

from machtrans.xlsx import XlsxSheetMerger, XlsxSheetSplitter


def test_sheet_split_and_merge_demo() -> None:
    """
    Demo env vars:
    - XLSX_DEMO_INPUT_FILE: source xlsx path
    - XLSX_DEMO_OUTPUT_DIR: output directory
    """

    input_file = os.getenv("XLSX_DEMO_INPUT_FILE")
    output_dir = os.getenv("XLSX_DEMO_OUTPUT_DIR")

    if not input_file or not output_dir:
        pytest.skip(
            "Set XLSX_DEMO_INPUT_FILE and XLSX_DEMO_OUTPUT_DIR to run this demo."
        )

    input_path = Path(input_file)
    base_output_dir = Path(output_dir)
    split_output_dir = base_output_dir / "split_sheets"
    merged_output_file = base_output_dir / "merged_from_split.xlsx"

    splitter = XlsxSheetSplitter(input_path)
    split_files = splitter.split(split_output_dir, overwrite=True)

    assert split_files, "Splitter did not produce any sheet files"
    for path in split_files:
        assert path.exists(), f"Split file missing: {path}"

    merger = XlsxSheetMerger(split_files)
    merged_path = merger.merge(merged_output_file, overwrite=True)

    assert merged_path.exists(), f"Merged file missing: {merged_path}"

    src_wb = load_workbook(input_path)
    merged_wb = load_workbook(merged_path)
    try:
        assert len(src_wb.sheetnames) == len(split_files)
        assert len(merged_wb.sheetnames) == len(split_files)
    finally:
        src_wb.close()
        merged_wb.close()
