from __future__ import annotations

from copy import copy
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet


class XlsxSheetMerger:
    """Merge sheets from multiple xlsx files into one workbook."""

    def __init__(self, input_files: Iterable[str | Path]) -> None:
        self.input_files = [Path(p) for p in input_files]

    def merge(self, output_file: str | Path, *, overwrite: bool = True) -> Path:
        if not self.input_files:
            raise ValueError("input_files is empty")

        for input_file in self.input_files:
            if not input_file.exists():
                raise FileNotFoundError(f"Input xlsx not found: {input_file}")

        output_path = Path(output_file)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        if output_path.exists() and not overwrite:
            raise FileExistsError(f"Output file already exists: {output_path}")

        target_wb = Workbook()
        # Remove the default sheet and only keep imported sheets.
        target_wb.remove(target_wb.active)

        used_sheet_names: set[str] = set()
        imported_count = 0

        for input_file in self.input_files:
            src_wb = load_workbook(input_file)
            for src_ws in src_wb.worksheets:
                sheet_title = self._dedupe_sheet_name(src_ws.title, used_sheet_names)
                dst_ws = target_wb.create_sheet(title=sheet_title)
                self._copy_sheet(src_ws, dst_ws)
                imported_count += 1
            src_wb.close()

        if imported_count == 0:
            raise ValueError("No sheets found in input_files")

        target_wb.save(output_path)
        target_wb.close()
        return output_path

    @staticmethod
    def _dedupe_sheet_name(name: str, used: set[str]) -> str:
        base = name[:31] or "Sheet"
        if base not in used:
            used.add(base)
            return base

        idx = 1
        while True:
            suffix = f"_{idx}"
            candidate = f"{base[: 31 - len(suffix)]}{suffix}"
            if candidate not in used:
                used.add(candidate)
                return candidate
            idx += 1

    @staticmethod
    def _copy_sheet(src_ws: Worksheet, dst_ws: Worksheet) -> None:
        dst_ws.sheet_format = copy(src_ws.sheet_format)
        dst_ws.sheet_properties = copy(src_ws.sheet_properties)
        dst_ws.page_margins = copy(src_ws.page_margins)
        dst_ws.page_setup = copy(src_ws.page_setup)
        dst_ws.print_options = copy(src_ws.print_options)
        dst_ws.freeze_panes = src_ws.freeze_panes

        if src_ws.auto_filter and src_ws.auto_filter.ref:
            dst_ws.auto_filter.ref = src_ws.auto_filter.ref

        for col_letter, src_dim in src_ws.column_dimensions.items():
            dst_dim = dst_ws.column_dimensions[col_letter]
            dst_dim.width = src_dim.width
            dst_dim.hidden = src_dim.hidden
            dst_dim.bestFit = src_dim.bestFit
            dst_dim.outlineLevel = src_dim.outlineLevel
            dst_dim.collapsed = src_dim.collapsed

        for row_idx, src_dim in src_ws.row_dimensions.items():
            dst_dim = dst_ws.row_dimensions[row_idx]
            dst_dim.height = src_dim.height
            dst_dim.hidden = src_dim.hidden
            dst_dim.outlineLevel = src_dim.outlineLevel
            dst_dim.collapsed = src_dim.collapsed

        for row in src_ws.iter_rows():
            for src_cell in row:
                dst_cell = dst_ws.cell(
                    row=src_cell.row,
                    column=src_cell.column,
                    value=src_cell.value,
                )
                if src_cell.has_style:
                    dst_cell._style = copy(src_cell._style)
                if src_cell.number_format:
                    dst_cell.number_format = src_cell.number_format
                if src_cell.font:
                    dst_cell.font = copy(src_cell.font)
                if src_cell.fill:
                    dst_cell.fill = copy(src_cell.fill)
                if src_cell.border:
                    dst_cell.border = copy(src_cell.border)
                if src_cell.alignment:
                    dst_cell.alignment = copy(src_cell.alignment)
                if src_cell.protection:
                    dst_cell.protection = copy(src_cell.protection)
                if src_cell.comment:
                    dst_cell.comment = copy(src_cell.comment)
                if src_cell.hyperlink:
                    dst_cell._hyperlink = copy(src_cell.hyperlink)

        for merged_range in src_ws.merged_cells.ranges:
            dst_ws.merge_cells(str(merged_range))
