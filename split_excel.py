"""Split an Excel workbook into one file per sheet."""

from __future__ import annotations

import argparse
import re
import sys
from copy import copy
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet


INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def safe_filename(name: str) -> str:
    cleaned = INVALID_FILENAME_CHARS.sub("_", name).strip().rstrip(".")
    return cleaned or "sheet"


def copy_sheet(source: Worksheet, target: Worksheet) -> None:
    target.title = source.title

    for row in source.iter_rows():
        for cell in row:
            new_cell = target.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.fill = copy(cell.fill)
                new_cell.border = copy(cell.border)
                new_cell.alignment = copy(cell.alignment)
                new_cell.number_format = cell.number_format
                new_cell.protection = copy(cell.protection)

    for merged_range in source.merged_cells.ranges:
        target.merge_cells(str(merged_range))

    for col_letter, dim in source.column_dimensions.items():
        target.column_dimensions[col_letter].width = dim.width
        target.column_dimensions[col_letter].hidden = dim.hidden

    for row_idx, dim in source.row_dimensions.items():
        target.row_dimensions[row_idx].height = dim.height
        target.row_dimensions[row_idx].hidden = dim.hidden

    if source.freeze_panes:
        target.freeze_panes = source.freeze_panes

    target.sheet_format = copy(source.sheet_format)
    target.print_options = copy(source.print_options)
    target.page_margins = copy(source.page_margins)
    target.page_setup = copy(source.page_setup)


def split_workbook(source_path: Path, output_dir: Path) -> list[Path]:
    if not source_path.exists():
        raise FileNotFoundError(f"Input file not found: {source_path}")

    output_dir.mkdir(parents=True, exist_ok=True)

    source_wb = load_workbook(source_path, data_only=False)
    base_name = source_path.stem
    written: list[Path] = []

    for sheet_name in source_wb.sheetnames:
        source_sheet = source_wb[sheet_name]
        new_wb = Workbook()
        new_wb.remove(new_wb.active)
        new_sheet = new_wb.create_sheet(title=sheet_name)
        copy_sheet(source_sheet, new_sheet)

        out_name = f"{base_name} - {safe_filename(sheet_name)}.xlsx"
        out_path = output_dir / out_name
        new_wb.save(out_path)
        written.append(out_path)

    return written


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Path to the source .xlsx workbook")
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="Directory to write per-sheet files (default: alongside input)",
    )
    args = parser.parse_args(argv)

    output_dir = args.output_dir or args.input.parent / f"{args.input.stem}_split"

    try:
        written = split_workbook(args.input, output_dir)
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1

    print(f"Wrote {len(written)} file(s) to {output_dir}")
    for path in written:
        print(f"  - {path.name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
