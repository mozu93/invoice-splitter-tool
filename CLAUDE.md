# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

This is a Japanese invoice splitting tool that reads HTML-based `.xls` invoice files and generates separate Excel (`.xlsx`) or PDF invoices based on selected usage dates. The tool has a tkinter-based GUI and supports both individual date invoices and multi-date consolidated invoices.

## Running the Application

### Launch GUI
```bash
python separateinvoice.py
```

Or double-click:
```
請求書分割ツール.bat
```

The batch file launches the GUI in the background using `pythonw`.

### Direct Module Execution
```bash
# Run format-preserving invoice split
python format_preserving_excel.py

# Run multi-month invoice creation
python multi_month_invoice.py
```

## Dependencies

Install required libraries:
```bash
pip install pandas openpyxl lxml
```

Optional for PDF export (Windows):
- `pywin32` for native Excel-to-PDF conversion
- `reportlab` as fallback for PDF generation

## Architecture

### Core Modules

**`invoice_splitter_gui_v3.py`** (GUI v3.0)
- Main tkinter GUI application
- File selection, date loading, output format selection (Excel/PDF)
- Threading for background processing to keep UI responsive
- Automatically routes to individual or consolidated invoice creation based on selected date count

**`format_preserving_excel.py`**
- Creates individual date invoices with full Excel format preservation
- Uses `openpyxl` to maintain cell formatting, borders, fonts, merged cells
- Dynamic row insertion when detail lines exceed template capacity
- Handles invoice structure: header (rows 1-28), detail lines (rows 29+), subtotal/tax/total, footer

**`multi_month_invoice.py`**
- Creates consolidated invoices from multiple selected dates
- Aggregates all selected date details into single invoice
- Same format preservation approach as individual invoices
- Date range filename generation for multi-date invoices

**`separateinvoice.py`**
- Legacy module with basic pandas-based invoice splitting
- Contains GUI launcher code that imports `invoice_splitter_gui_v3`
- Falls back to CLI mode if GUI unavailable
- Uses simpler DataFrame operations without format preservation

### Invoice Processing Flow

1. **Load invoice**: Read HTML-based `.xls` file using `pd.read_html()` with multiple encoding attempts (utf-8, shift_jis, cp932, euc-jp)
2. **Extract dates**: Parse detail section (rows 29+) for Japanese date format "YYYY年MM月DD日"
3. **Filter details**: Based on user-selected dates, extract matching rows
4. **Recalculate amounts**: Sum filtered amounts, calculate 10% tax, update subtotal/tax/total
5. **Template merge**: Load Excel template with `openpyxl`, preserve formatting, insert filtered data
6. **Dynamic layout**: Insert rows if detail count exceeds template capacity (base 6 rows)
7. **Output**: Save as Excel or convert to PDF

### Data Structure Constants

Invoice layout (0-indexed internally, 1-indexed in comments):
- Header section: rows 0-27 (rows 1-28 in Excel)
- Detail start: row 28 (row 29 in Excel)
- Date column: column 1 (B column)
- Amount column: column 7 (H column)
- Template detail capacity: 6 rows (rows 29-34)
- Subtotal row: dynamic based on detail count
- Footer offset: +4 rows after total

Important cells (1-indexed):
- H2: Invoice number (appends `_dd` suffix with date day)
- C24/D24/E24: Request text and amount
- D24: Total amount (tax included)
- C41+: Payment information footer

### Format Preservation Strategy

Uses `openpyxl` instead of pandas for writing to preserve:
- Cell borders, fonts, fill colors
- Merged cells (checked via `__class__.__name__ != 'MergedCell'`)
- Number formatting, alignment
- Row height, column width

When inserting rows for overflow details:
- Reference row 34 formatting
- Deep copy all style attributes using `copy.copy()`
- Apply to newly inserted rows

### PDF Export

Attempts native Excel conversion via `win32com.client` (30-second timeout), falls back to `reportlab` if:
- win32com unavailable
- Conversion timeout
- Any exception during conversion

### Filename Generation

Format: `YYYYMMDD_タイトル_事業所名_合計金額.xlsx`

Extracted from:
- Date: Current date for single, start-end range for multi (`YYYYMMDDtoYYYYMMDD`)
- Title: Cells C5-E5 (deduped)
- Business name: Cell B7
- Total: Cell D24 after calculation

Special characters removed: `<>:"/\|?*` and whitespace

## Template Requirements

Expected template file: `請求書テンプレート_修正版.xlsx`

Template must match expected structure:
- Same column layout as input invoice
- Merged cells in header preserved
- Detail section rows 29-34 (expandable)
- Subtotal/tax/total rows 35-37 (shift down with detail overflow)
- Footer section starting around row 41

## Common Tasks

### Adjust invoice structure positions

If invoice format changes, update constants in all three modules:
- `detail_start_index` (currently 28)
- `date_column` (currently 1 for column B)
- `amount_column` (currently 7 for column H)
- Template row references (e.g., subtotal at row 34+detail_count)

### Add new encoding support

Modify `encodings` list in each module's file loading section:
```python
encodings = ['utf-8', 'shift_jis', 'cp932', 'euc-jp', 'new-encoding']
```

### Change tax rate

Currently hardcoded at 10%:
```python
tax = int(subtotal * 0.1)
```

Modify this line in all invoice generation functions.

### Extend detail row capacity

Increase `base_detail_rows` variable (currently 6) if template changes:
```python
base_detail_rows = 6  # Update if template has more/fewer rows
```

## Platform Notes

- Primarily designed for Windows (uses win32com for PDF)
- File paths use Windows backslashes in batch file
- Cross-platform compatible for Excel output only
- PDF fallback (reportlab) works on all platforms

## File Naming Conventions

- Main files use Japanese names (e.g., `請求書.xls`, `請求書テンプレート_修正版.xlsx`)
- Output files auto-generated with structured naming
- Temporary Excel files created during PDF conversion are cleaned up
- Timestamp suffix added to output if file already exists (permission error handling)
