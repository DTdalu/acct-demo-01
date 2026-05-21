# acct-demo-01

Split an Excel workbook into one `.xlsx` file per sheet, preserving cell values,
styles, merged cells, column/row dimensions, and freeze panes.

## Requirements

- Python 3.9+
- `openpyxl` (see `requirements.txt`)

## Install

```bash
pip install -r requirements.txt
```

## Usage

```bash
python split_excel.py path/to/workbook.xlsx
python split_excel.py path/to/workbook.xlsx -o path/to/output
```

- Output filenames follow `<workbook stem> - <sheet name>.xlsx`.
- Default output directory is `<workbook stem>_split/` next to the input.
- Sheet names are sanitized for filesystem use (`<>:"/\|?*` → `_`).

## Notes

- `data_only=False` is used so formulas are preserved. Switch to `True` in
  `split_workbook` if you'd rather export computed values.
- Excel data files (`*.xlsx`, `*.xlsm`, `*.xls`) are gitignored because this
  repo is public — keep workbooks local.
