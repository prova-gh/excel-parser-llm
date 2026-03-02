"""
excel_to_csv.py
Converts an Excel (.xlsx) file to a CSV with columns:
  cell_reference, value, formula, format
"""

import csv
import argparse
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency: run  pip install openpyxl")


def cell_has_content(value_cell, formula_cell) -> bool:
    """Return True if the cell has a value or a formula."""
    return value_cell.value is not None or (
        isinstance(formula_cell.value, str) and formula_cell.value.startswith("=")
    )


def convert(xlsx_path: Path, csv_path: Path, sheet_name: str | None = None) -> None:
    # Open three times:
    #   - data_only=True  for cached values
    #   - data_only=False for formulas
    #   - read_only=False for number_format (styles are unreliable in read_only mode)
    wb_values = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
    wb_styles = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=False)

    sheet_names = wb_values.sheetnames

    # Determine which sheets to process
    if sheet_name:
        if sheet_name not in sheet_names:
            sys.exit(f"Sheet '{sheet_name}' not found. Available: {sheet_names}")
        sheets_to_process = [sheet_name]
    else:
        sheets_to_process = sheet_names

    rows_written = 0

    with csv_path.open("w", newline="", encoding="utf-8") as fout:
        writer = csv.writer(fout)

        # Header
        header = ["sheet", "cell_reference", "value", "formula", "format"]
        if len(sheets_to_process) == 1:
            header = ["cell_reference", "value", "formula", "format"]
        writer.writerow(header)

        for sname in sheets_to_process:
            ws_values = wb_values[sname]
            ws_formulas = wb_formulas[sname]
            ws_styles = wb_styles[sname]

            for row_v, row_f, row_s in zip(
                ws_values.iter_rows(),
                ws_formulas.iter_rows(),
                ws_styles.iter_rows(),
            ):
                for cell_v, cell_f, cell_s in zip(row_v, row_f, row_s):
                    if not cell_has_content(cell_v, cell_f):
                        continue

                    ref = cell_v.coordinate  # e.g. "B32"
                    value = cell_v.value     # cached/calculated value
                    formula = (
                        cell_f.value
                        if isinstance(cell_f.value, str) and cell_f.value.startswith("=")
                        else ""
                    )
                    # "General" is the default Excel format — treat it as no format
                    fmt = cell_s.number_format
                    number_format = "" if fmt in (None, "General") else fmt

                    if len(sheets_to_process) == 1:
                        writer.writerow([ref, value, formula, number_format])
                    else:
                        writer.writerow([sname, ref, value, formula, number_format])

                    rows_written += 1

    wb_values.close()
    wb_formulas.close()
    wb_styles.close()

    print(f"Done. {rows_written} cells written to '{csv_path}'.")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert an Excel file to CSV with cell references, values, and formulas."
    )
    parser.add_argument("input", help="Path to the input .xlsx file")
    parser.add_argument(
        "-o", "--output",
        help="Path for the output .csv file (default: <input>.csv)",
    )
    parser.add_argument(
        "-s", "--sheet",
        help="Name of the sheet to convert (default: all sheets)",
        default=None,
    )
    args = parser.parse_args()

    xlsx_path = Path(args.input)
    if not xlsx_path.is_file():
        sys.exit(f"File not found: {xlsx_path}")
    if xlsx_path.suffix.lower() != ".xlsx":
        sys.exit("Input must be a .xlsx file.")

    csv_path = Path(args.output) if args.output else xlsx_path.with_suffix(".csv")

    convert(xlsx_path, csv_path, sheet_name=args.sheet)


if __name__ == "__main__":
    main()
