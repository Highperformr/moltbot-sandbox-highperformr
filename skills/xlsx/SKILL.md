---
name: xlsx
description: >
  Use this skill any time a spreadsheet file is the primary input or output.
  This includes: opening, reading, editing, or fixing an existing .xlsx, .xlsm,
  .csv, or .tsv file (adding columns, computing formulas, formatting, charting,
  cleaning messy data); creating a new spreadsheet from scratch or from other
  data sources; or converting between tabular file formats.
  Trigger when the user references a spreadsheet file by name or path and wants
  something done to it or produced from it. Also trigger for cleaning or
  restructuring messy tabular data files (malformed rows, misplaced headers,
  junk data) into proper spreadsheets. The deliverable must be a spreadsheet file.
  Do NOT trigger when the primary deliverable is a Word document, HTML report,
  standalone Python script, database pipeline, or Google Sheets API integration.
metadata:
  openclaw:
    requires:
      bins:
        - python3
      env: []
    install:
      - id: pip-pandas
        kind: pip
        packages:
          - pandas
          - openpyxl
        label: "Install pandas + openpyxl"
---

# XLSX Skill

## When to Use
Use this skill whenever the user wants to:
- Create a new `.xlsx`, `.xlsm`, `.csv`, or `.tsv` file
- Read, analyze, or summarize data from an existing spreadsheet
- Edit, clean, or restructure a spreadsheet
- Add formulas, formatting, or charts to a spreadsheet
- Convert between tabular formats (CSV ↔ XLSX, etc.)

---

## Workflow

1. **Choose the right tool**:
   - Use `pandas` for data analysis, bulk operations, and simple data export
   - Use `openpyxl` for formulas, formatting, and Excel-specific features

2. **Create or load the file**

3. **Apply changes** — always use Excel formulas instead of hardcoded Python values

4. **Save the file**

5. **Verify** — check for formula errors (#REF!, #DIV/0!, #VALUE!, #N/A, #NAME?)

---

## Reading & Analyzing Data (pandas)

```python
import pandas as pd

# Read Excel
df = pd.read_excel('file.xlsx')                        # First sheet
all_sheets = pd.read_excel('file.xlsx', sheet_name=None)  # All sheets as dict

# Read specific columns only (faster for large files)
df = pd.read_excel('file.xlsx', usecols=['A', 'C', 'E'])

# Preview
df.head()
df.info()
df.describe()

# Write back to Excel
df.to_excel('output.xlsx', index=False)
```

---

## Creating New Excel Files (openpyxl)

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()
ws = wb.active
ws.title = "Sheet1"

# Add headers
headers = ["Name", "Q1", "Q2", "Q3", "Q4", "Total"]
for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = Font(bold=True, name="Arial")
    cell.fill = PatternFill("solid", start_color="4472C4")
    cell.font = Font(bold=True, color="FFFFFF", name="Arial")
    cell.alignment = Alignment(horizontal="center")

# Add data rows
data = [
    ["Alice", 1200, 1500, 1800, 2100],
    ["Bob",   900,  1100, 1300, 1600],
    ["Carol", 1400, 1600, 1900, 2200],
]
for row_data in data:
    ws.append(row_data)

# Add Total column using Excel formulas (NOT Python calculations)
for row in range(2, len(data) + 2):
    ws.cell(row=row, column=6).value = f"=SUM(B{row}:E{row})"

# Add a summary row
summary_row = len(data) + 2
ws.cell(row=summary_row, column=1, value="Total")
for col in range(2, 7):
    col_letter = get_column_letter(col)
    ws.cell(row=summary_row, column=col).value = f"=SUM({col_letter}2:{col_letter}{summary_row - 1})"
    ws.cell(row=summary_row, column=col).font = Font(bold=True)

# Column widths
ws.column_dimensions["A"].width = 15
for col in ["B", "C", "D", "E", "F"]:
    ws.column_dimensions[col].width = 12

wb.save("output.xlsx")
```

---

## Editing Existing Excel Files (openpyxl)

```python
from openpyxl import load_workbook

wb = load_workbook("existing.xlsx")
ws = wb.active  # or wb["SheetName"]

# List all sheets
print(wb.sheetnames)

# Modify a cell
ws["A1"] = "Updated Value"

# Insert / delete rows and columns
ws.insert_rows(2)     # Insert a blank row at row 2
ws.delete_cols(3)     # Delete column C

# Add a new sheet
new_ws = wb.create_sheet("Summary")
new_ws["A1"] = "Summary Data"

wb.save("modified.xlsx")
```

---

## Formulas: Always Use Excel Formulas, Never Hardcode

### ❌ WRONG — Hardcoded Python values
```python
total = df["Sales"].sum()
ws["B10"] = total  # Static — won't update when data changes
```

### ✅ CORRECT — Excel formulas
```python
ws["B10"] = "=SUM(B2:B9)"         # Sum
ws["C5"]  = "=(C4-C2)/C2"         # Growth rate
ws["D20"] = "=AVERAGE(D2:D19)"    # Average
ws["E3"]  = "=IF(D3>0,D3*0.1,0)"  # Conditional
```

This ensures the spreadsheet recalculates when source data changes.

---

## Formatting Reference

```python
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers

# Font
cell.font = Font(bold=True, italic=False, name="Arial", size=11, color="000000")

# Background fill
cell.fill = PatternFill("solid", start_color="FFFF00")  # Yellow background

# Alignment
cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Border
thin = Side(style="thin")
cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

# Number formats
cell.number_format = "#,##0"          # Integer with commas
cell.number_format = "#,##0.00"       # 2 decimal places
cell.number_format = "0.0%"           # Percentage
cell.number_format = "$#,##0;($#,##0);-"  # Currency, negatives in parens, zeros as -
cell.number_format = "0.0x"           # Multiples (e.g. EV/EBITDA)
```

---

## Color Coding Convention (Financial Models)

| Color        | RGB         | Use |
|---|---|---|
| Blue text    | 0,0,255     | Hardcoded inputs (numbers the user changes) |
| Black text   | 0,0,0       | All formulas and calculations |
| Green text   | 0,128,0     | Links from other worksheets in same workbook |
| Red text     | 255,0,0     | External links to other files |
| Yellow bg    | 255,255,0   | Key assumptions / cells that need updating |

```python
from openpyxl.styles import Font

# Hardcoded input → blue
cell.font = Font(color="0000FF")

# Formula → black
cell.font = Font(color="000000")

# Cross-sheet link → green
cell.font = Font(color="008000")
```

---

## Number Formatting Standards

- **Years**: Format as text strings — `"2024"` not `2,024`
- **Currency**: Use `$#,##0` and always specify units in headers: `Revenue ($mm)`
- **Zeros**: Show as `-` using format `"$#,##0;($#,##0);-"`
- **Percentages**: Default to `0.0%` (one decimal)
- **Multiples**: Format as `0.0x` for EV/EBITDA, P/E, etc.
- **Negatives**: Use parentheses `(123)` not minus `-123`

---

## CSV / TSV Handling

```python
import pandas as pd

# Read CSV
df = pd.read_csv("data.csv")

# Read TSV
df = pd.read_csv("data.tsv", sep="\t")

# Convert CSV → XLSX
df = pd.read_csv("data.csv")
df.to_excel("output.xlsx", index=False)

# Convert XLSX → CSV
df = pd.read_excel("input.xlsx")
df.to_csv("output.csv", index=False)
```

---

## Multi-Sheet Workbooks

```python
import pandas as pd

# Write multiple sheets
with pd.ExcelWriter("multi_sheet.xlsx", engine="openpyxl") as writer:
    df1.to_excel(writer, sheet_name="Sales", index=False)
    df2.to_excel(writer, sheet_name="Expenses", index=False)
    df3.to_excel(writer, sheet_name="Summary", index=False)

# Read all sheets
all_sheets = pd.read_excel("multi_sheet.xlsx", sheet_name=None)
for sheet_name, df in all_sheets.items():
    print(sheet_name, df.shape)
```

---

## Formula Error Checklist

After saving any file with formulas, verify:

- [ ] No `#REF!` — invalid cell references
- [ ] No `#DIV/0!` — division by zero (add `IF` guard: `=IF(B2=0,0,A2/B2)`)
- [ ] No `#VALUE!` — wrong data type in formula
- [ ] No `#NAME?` — unrecognized formula name (check spelling)
- [ ] No `#N/A` — lookup returned no match (use `IFERROR` or `IFNA`)
- [ ] Row offset is correct — Excel rows are 1-indexed (DataFrame row 5 = Excel row 6)
- [ ] Cross-sheet references use correct format: `=Sheet1!A1`

---

## Best Practices

- **Assumptions in separate cells** — use cell references, not hardcoded values in formulas
  - ✅ `=B5*(1+$B$6)` — growth rate in $B$6
  - ❌ `=B5*1.05` — hardcoded
- **Document hardcoded values** with a comment: `Source: Company 10-K, FY2024, Page 45`
- **Use `data_only=True`** only for reading calculated values — never save after this or formulas are lost
- **Test formulas on 2–3 cells** before applying broadly across a full model
- **Handle NaN** with `pd.notna()` before writing to avoid `#VALUE!` errors

---

## Testing the Skill

```bash
openclaw agent --message "create an xlsx sales report for Q1 to Q4 with totals"
openclaw agent --message "read my data.csv and convert it to a formatted xlsx"
openclaw agent --message "add a Total column to my existing spreadsheet"
```