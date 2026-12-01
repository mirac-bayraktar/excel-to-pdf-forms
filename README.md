# Excel → PDF Form Automation

Fill a PDF form from every row of a spreadsheet: one finished PDF per row, a merged PDF for printing, and an Excel index with clickable links. Each form gets a sequential folio number, and bad rows are caught before they reach the paperwork.

![Before and after](docs/preview.png)

**Sample run:** 100 rows → 97 forms in under 1 second. 3 rows were skipped and reported: a missing customer, a missing date and a duplicate Job ID.

## What it does

- Works with **flat PDFs** (scanned or printed forms with no fields) and **fillable PDFs** (AcroForm fields)
- Long text **shrinks to fit** the box. Paragraphs wrap, and anything still too long is shortened and flagged
- Checkboxes, dates, numbers, signatures, and fields built from several columns (`{City}, {State} {ZIP}`)
- **Sequential folio stamp** (red circle, top-right). Use `--start` to continue an existing sequence
- **Validation:** required columns, duplicate keys and empty rows are listed in the index, never silently dropped
- `--group-by` keeps rows that share a value (customer, project ID) together, so each group gets a continuous folio block
- Reads `.xlsx` or `.csv`

## Output

```
output/
├── forms/1001_WO-24019.pdf …   one PDF per row (file name pattern is configurable)
├── all_forms.pdf               every form in one file, ready to print
└── index.xlsx                  Index (with links) · Skipped rows · Run info
```

Sample results are in [`output_example/`](output_example).

## Quick start

```bash
pip install -r requirements.txt
python fill_forms.py                                        # flat sample form
python fill_forms.py --map config/field_map_fillable.json   # fillable sample form
```

On Windows you can double-click `run_demo.bat`.

## Use it with your own form

1. Put your PDF in `templates/` and your spreadsheet in `data/`.
2. **Fillable PDF:** list each field as `{"pdf_field": "<field name>", "column": "<Excel column>"}`. If a name is wrong, the tool prints the field names your PDF actually has.
   **Flat PDF:** give each value a `box` (`[x0, y0, x1, y1]` in PDF points, origin bottom-left).
3. Check the positions: `python fill_forms.py --map config/your_map.json --calibrate` draws every box on the template (`output/calibration.pdf`).
4. Run: `python fill_forms.py --data data/your.xlsx --map config/your_map.json --start 1`

### Field types

| type | what it does |
|---|---|
| `text` | one line, shrinks down to `min_size`, then shortens with "..." |
| `multiline` | wraps words, shrinks to fit the box height |
| `date` | Excel date or text date → any `format` (e.g. `%b %d, %Y`) |
| `number` | Python format string, e.g. `{:.1f}` |
| `checkbox` | ticked when the column equals `checked_if` |
| `signature` | name in italic |
| `template` | combine columns: `"{City}, {State} {ZIP}"` |

### Options

| option | default | |
|---|---|---|
| `--data` | `data/work_orders.xlsx` | Excel or CSV file |
| `--sheet` | first sheet | worksheet name |
| `--map` | `config/field_map.json` | field map |
| `--out` | `output` | output folder (regenerated each run) |
| `--start` | `1001` | first folio number |
| `--group-by` | – | keep rows with the same value together |
| `--no-stamp` | – | no folio numbers |
| `--calibrate` | – | draw field boxes only |

## Tech

Python · openpyxl · pypdf · ReportLab. Runs locally, and no data leaves the machine.

All sample data (company, people, addresses, equipment) is fictional.

---

Need this for your own forms, or connected to Google Sheets or your CRM? I build custom versions: **[Upwork profile](https://www.upwork.com/freelancers/miracautomation)**
