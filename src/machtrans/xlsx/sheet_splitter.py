from __future__ import annotations

import re
from pathlib import Path

from openpyxl import load_workbook


class XlsxSheetSplitter:
    """Split one xlsx workbook into multiple single-sheet xlsx files."""

    def __init__(self, input_file: str | Path) -> None:
        self.input_file = Path(input_file)

    def split(
        self,
        output_dir: str | Path,
        *,
        overwrite: bool = True,
        filename_template: str = "{index:02d}_{sheet_name}.xlsx",
    ) -> list[Path]:
        if not self.input_file.exists():
            raise FileNotFoundError(f"Input xlsx not found: {self.input_file}")

        output_path = Path(output_dir)
        output_path.mkdir(parents=True, exist_ok=True)

        wb = load_workbook(self.input_file)
        sheet_names = list(wb.sheetnames)
        wb.close()

        results: list[Path] = []
        for index, sheet_name in enumerate(sheet_names, start=1):
            safe_sheet_name = self._sanitize_filename(sheet_name) or f"sheet_{index}"
            file_name = filename_template.format(
                index=index,
                sheet_name=safe_sheet_name,
                original_sheet_name=sheet_name,
            )
            target_file = output_path / file_name

            if target_file.exists() and not overwrite:
                raise FileExistsError(f"Output file already exists: {target_file}")

            # Re-open for each sheet and delete the others to preserve styles/formulas.
            single_wb = load_workbook(self.input_file)
            for existing_name in list(single_wb.sheetnames):
                if existing_name != sheet_name:
                    del single_wb[existing_name]

            single_wb.save(target_file)
            single_wb.close()
            results.append(target_file)

        return results

    @staticmethod
    def _sanitize_filename(name: str) -> str:
        sanitized = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
        sanitized = re.sub(r"\s+", "_", sanitized)
        return sanitized[:120]
