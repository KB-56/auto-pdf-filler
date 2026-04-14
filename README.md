# fill_pdf — Batch PDF Form Filler

A production-ready Python CLI tool that fills editable PDF forms in bulk using data from a spreadsheet (CSV or Excel). One filled PDF is generated per row, with dynamic file naming, field mapping, graceful error handling, and a structured log file.

---

## Features

- **Batch processing** — fill hundreds of PDFs from a single spreadsheet run
- **CSV & Excel support** — `.csv`, `.xlsx`, `.xls`, `.xlsm`, `.ods`
- **Field mapping layer** — map spreadsheet column names to PDF field names via a JSON config; falls back to fuzzy/normalised auto-matching when no config is provided
- **Missing value handling** — blank or null cells leave the corresponding PDF field empty without crashing
- **Dynamic file naming** — output filenames derived from any column you choose (e.g. `Alice_Johnson.pdf`)
- **PDF flattening** — optionally lock filled PDFs so fields are non-editable
- **Field inspector** — list all field names and types in a PDF template before running
- **Dual-sink logging** — INFO to console, DEBUG to `fill_pdf.log` in the output directory
- **Per-row error reporting** — failures are caught, logged, and summarised without stopping the batch

---

## File Overview

| File | Purpose |
|---|---|
| `fill_pdf.py` | Main script — load, map, fill, log |
| `create_sample_template.py` | Generates a sample fillable PDF for testing |
| `mapping.json` | Example field mapping config |
| `sample_data.csv` | Example spreadsheet with 5 employee rows |

---

## Requirements

Python 3.10+

```bash
pip install pypdf pandas openpyxl reportlab
```

| Package | Purpose |
|---|---|
| `pypdf` | Read and write PDF AcroForm fields |
| `pandas` | Load CSV and Excel spreadsheets |
| `openpyxl` | Excel file backend for pandas |
| `reportlab` | Draw the visual layer of the sample template |

---

## Quick Start

```bash
# 1. Inspect your PDF — see all field names and types
python fill_pdf.py --template template.pdf --list-fields

# 2. Fill from a CSV, naming each output file by the "Full Name" column
python fill_pdf.py \
  --input sample_data.csv \
  --template template.pdf \
  --output ./generated/ \
  --name-col "Full Name"

# 3. Fill from Excel with an explicit field mapping config
python fill_pdf.py \
  --input employees.xlsx \
  --template form.pdf \
  --output ./generated/ \
  --mapping mapping.json \
  --name-col "Employee ID"

# 4. Flatten output PDFs (make them read-only after filling)
python fill_pdf.py \
  --input data.csv \
  --template form.pdf \
  --output ./out/ \
  --flatten

# 5. Enable verbose (DEBUG-level) console output
python fill_pdf.py \
  --input data.csv \
  --template form.pdf \
  --output ./out/ \
  --verbose
```

---

## CLI Reference

```
python fill_pdf.py [OPTIONS]

Options:
  --input,    -i  FILE    Spreadsheet file (.csv, .xlsx, .xls)         [required for filling]
  --template, -t  PDF     Fillable PDF template                         [always required]
  --output,   -o  DIR     Output directory (default: ./generated/)
  --mapping,  -m  JSON    JSON file mapping spreadsheet columns → PDF field names
  --name-col, -n  COLUMN  Spreadsheet column to use as the output filename
  --flatten               Make output PDFs non-editable after filling
  --list-fields           Print all field names in the template and exit
  --verbose,  -v          Enable DEBUG-level logging to console
```

---

## Field Mapping

When your spreadsheet column names don't match the PDF field names exactly, provide a JSON mapping file:

```json
{
  "mappings": {
    "Full Name":       "employee_name",
    "Employee ID":     "emp_id",
    "Department":      "dept",
    "Start Date":      "start_date",
    "Job Title":       "position_title",
    "Salary":          "annual_salary",
    "Manager":         "reporting_manager",
    "Office Location": "work_location",
    "Email":           "contact_email",
    "Phone":           "contact_phone",
    "Signature Date":  "date_signed",
    "Approved":        "approval_status"
  }
}
```

**Left side** = spreadsheet column header. **Right side** = exact PDF field name (use `--list-fields` to get these).

### Auto-matching (no mapping file needed)

If you don't provide a mapping file, the tool tries to match columns automatically in this order:

1. **Identity** — column name exactly equals PDF field name
2. **Normalised fuzzy match** — both sides are lowercased and non-alphanumeric characters collapsed, so `"Full Name"` matches `full_name`, `FULL_NAME`, `full name`, etc.

---

## Spreadsheet Format

Each row becomes one PDF. Column names should correspond to PDF field names (or be covered by your mapping config).

| Full Name | Employee ID | Department | Start Date | Job Title |
|---|---|---|---|---|
| Alice Johnson | EMP-001 | Engineering | 2024-03-01 | Senior Engineer |
| Bob Martinez | EMP-002 | Marketing | 2024-03-15 | Marketing Lead |

- Blank cells are skipped — the corresponding PDF field is left empty
- All values are treated as strings (safe for IDs, dates, formatted numbers)
- Column headers are whitespace-trimmed automatically

---

## Output

```
generated/
├── Alice_Johnson.pdf
├── Bob_Martinez.pdf
├── Carol_Lee.pdf
├── David_Kim.pdf
├── Eve_Patel.pdf
└── fill_pdf.log
```

The log file captures the full DEBUG trace for every run, including which fields were mapped for each row and any errors encountered.

**Sample log output:**
```
2026-04-14 15:28:00 [INFO] Loading spreadsheet: sample_data.csv
2026-04-14 15:28:00 [INFO]   → 5 rows loaded
2026-04-14 15:28:00 [INFO] Starting batch: 5 PDFs → generated
2026-04-14 15:28:00 [INFO] [1/5] Filling → Alice_Johnson.pdf
2026-04-14 15:28:00 [INFO]   ✓ Saved: generated/Alice_Johnson.pdf
...
2026-04-14 15:28:00 [INFO] BATCH COMPLETE in 0.1s
2026-04-14 15:28:00 [INFO]   Total rows : 5
2026-04-14 15:28:00 [INFO]   ✓ Success  : 5
2026-04-14 15:28:00 [INFO]   ✗ Failed   : 0
```

---

## Testing with the Sample Template

If you don't have a fillable PDF handy, generate one:

```bash
python create_sample_template.py
# → template.pdf (12 AcroForm text fields)

python fill_pdf.py \
  --input sample_data.csv \
  --template template.pdf \
  --output ./generated/ \
  --mapping mapping.json \
  --name-col "Full Name"
```

---

## Architecture

The script is structured as four single-responsibility classes:

```
SpreadsheetLoader   →   loads CSV/Excel into row dicts
      ↓
FieldMapper         →   resolves column names to PDF field names
      ↓
PDFFiller           →   clones template, writes field values, optionally flattens
      ↓
BatchProcessor      →   orchestrates all of the above; manages logging & stats
```

`PDFInspector` is a separate utility class used by `--list-fields` and internally by `BatchProcessor` to discover available PDF fields before mapping.

---

## Extending the Tool

**Add checkbox support** — in `PDFFiller.fill()`, detect boolean values and write the field's `/AS` key accordingly (checked value is typically `/Yes` or `/On`).

**Add a dry-run mode** — pass `--dry-run` to print the resolved field mappings per row without writing any files.

**Add Ghostscript flattening** — for a true visual flatten (baking text into page content), pipe the output PDF through `gs -dBATCH -dNOPAUSE -sDEVICE=pdfwrite`.

**Support multi-page forms** — `writer.update_page_form_field_values` targets the AcroForm dict globally, so multi-page templates already work. If you need per-page control, iterate `writer.pages` explicitly.

---

## License

MIT — use freely, attribution appreciated.