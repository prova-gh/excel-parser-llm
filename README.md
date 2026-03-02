# Excel to CSV Parser

Converts an Excel (`.xlsx`) file into a `.csv` with four columns per cell:
- **cell_reference** — e.g. `B32`
- **value** — the computed/cached value, e.g. `321.0`
- **formula** — the raw formula if present, e.g. `=SUM(A1:A4)`
- **format** — the Excel number format string applied to the cell, e.g. `$#,##0.00` or `0.00%`

Empty cells are skipped. Cells with the default `General` format show an empty `format` field. If the workbook has multiple sheets, a **sheet** column is prepended.

---

## Requirements

- Python 3.10+
- [openpyxl](https://openpyxl.readthedocs.io/)

Install the dependency:

```bash
pip install openpyxl
```

---

## Usage

```bash
python excel_to_csv.py <input.xlsx> [options]
```

### Options

| Flag | Description |
|---|---|
| `-o`, `--output` | Path for the output `.csv` file. Defaults to `<input>.csv` in the same directory. |
| `-s`, `--sheet` | Name of a specific sheet to convert. Defaults to all sheets. |

### Examples

```bash
# Convert all sheets — output saved as myfile.csv
python excel_to_csv.py myfile.xlsx

# Specify a custom output path
python excel_to_csv.py myfile.xlsx -o results/output.csv

# Convert a single sheet
python excel_to_csv.py myfile.xlsx --sheet "Sheet1"

# Combine both options
python excel_to_csv.py myfile.xlsx --sheet "Summary" -o summary.csv
```

---

## Output format

### Single sheet

```
cell_reference,value,formula,format
A1,Hello,,
B2,321.0,=SUM(A1:A4),$#,##0.00
C3,0.75,,0.00%
D4,42,,
```

### Multiple sheets

```
sheet,cell_reference,value,formula,format
Sheet1,A1,Hello,,
Sheet1,B2,321.0,=SUM(A1:A4),$#,##0.00
Sheet2,A1,0.75,,0.00%
```

### Common format strings

| Format string | Meaning |
|---|---|
| `$#,##0.00` | Currency (e.g. `$1,234.56`) |
| `0.00%` | Percentage (e.g. `75.00%`) |
| `0.00` | Decimal number |
| `#,##0` | Integer with thousands separator |
| `DD/MM/YYYY` | Date |
| `HH:MM:SS` | Time |
| *(empty)* | Default / General — no specific format |

---

## Note on formula values

Excel caches formula results when a file is saved. This script reads those cached values — it does **not** recalculate them. If a formula cell shows no value in the output, open the file in Excel, let it recalculate, and save before running the script.
