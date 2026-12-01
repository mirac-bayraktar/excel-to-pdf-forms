"""Fill a PDF form template from every row of an Excel/CSV sheet.

Works with flat PDFs (text is placed at positions from the field map) and
with fillable PDFs (values go into the form fields, then get flattened).
For each valid row it stamps a sequential folio number and saves one PDF,
plus a merged PDF and an Excel index with clickable links. Invalid rows are
skipped and listed with the reason.

    python fill_forms.py                                   # flat sample form, folios from 1001
    python fill_forms.py --map config/field_map_fillable.json   # fillable sample form
    python fill_forms.py --start 2433                      # continue a folio sequence
    python fill_forms.py --group-by Customer               # keep each customer's rows together
    python fill_forms.py --calibrate                       # draw field boxes to check positions
"""
import argparse
import csv
import io
import json
import logging
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject, NameObject
from reportlab.lib.colors import Color
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
DATE_INPUTS = ["%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%d.%m.%Y", "%b %d, %Y", "%d %b %Y", "%Y/%m/%d"]
BAD_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
TOKEN = re.compile(r"\{([^{}]+)\}")


def rgb(values):
    return Color(*(v / 255 for v in values))


def load_rows(path, header_row=1, sheet=None):
    """Return (headers, [(source_row_number, {header: value}), ...])."""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            all_rows = list(reader)
        headers = [h.strip() for h in all_rows[header_row - 1]]
        body = [(i + header_row + 1, r) for i, r in enumerate(all_rows[header_row:])]
    else:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        headers = [str(h).strip() if h is not None else "" for h in rows[header_row - 1]]
        body = [(i + header_row + 1, r) for i, r in enumerate(rows[header_row:])]
    records = []
    for line_no, values in body:
        values = list(values) + [None] * (len(headers) - len(values))
        rec = {h: (v.strip() if isinstance(v, str) else v) for h, v in zip(headers, values) if h}
        if all(v in (None, "") for v in rec.values()):
            continue
        records.append((line_no, rec))
    return headers, records


def is_blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for fmt in DATE_INPUTS:
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def text_of(v, field=None):
    if is_blank(v):
        return ""
    kind = (field or {}).get("type")
    if kind == "date" or isinstance(v, (date, datetime)):
        d = as_date(v)
        if d:
            return d.strftime((field or {}).get("format", "%Y-%m-%d"))
    if kind == "number" and isinstance(v, (int, float)):
        return (field or {}).get("format", "{}").format(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def render_template(tpl, rec):
    return TOKEN.sub(lambda m: text_of(rec.get(m.group(1).strip())), tpl).strip(" ,")


def fit_line(text, font, size, min_size, width):
    s = size
    while s > min_size and stringWidth(text, font, s) > width:
        s -= 0.5
    if stringWidth(text, font, s) <= width:
        return text, s, False
    while text and stringWidth(text + "...", font, s) > width:
        text = text[:-1]
    return text.rstrip() + "...", s, True


def wrap(text, font, size, width):
    lines = []
    for para in str(text).splitlines() or [""]:
        words, line = para.split(), ""
        for w in words:
            trial = f"{line} {w}".strip()
            if stringWidth(trial, font, size) <= width:
                line = trial
            else:
                if line:
                    lines.append(line)
                line = w
        lines.append(line)
    return lines


def fit_block(text, font, size, min_size, width, height, leading):
    s = size
    while True:
        lines = wrap(text, font, s, width)
        if len(lines) * s * leading <= height or s <= min_size:
            break
        s -= 0.5
    max_lines = max(1, int(height // (s * leading)))
    truncated = len(lines) > max_lines
    if truncated:
        lines = lines[:max_lines]
        last = lines[-1]
        while last and stringWidth(last + "...", font, s) > width:
            last = last[:-1]
        lines[-1] = last.rstrip() + "..."
    return lines, s, truncated


def draw_check(c, box):
    x0, y0, x1, y1 = box
    w, h = x1 - x0, y1 - y0
    c.setLineWidth(1.6)
    p = c.beginPath()
    p.moveTo(x0 + w * 0.18, y0 + h * 0.52)
    p.lineTo(x0 + w * 0.42, y0 + h * 0.22)
    p.lineTo(x0 + w * 0.86, y0 + h * 0.86)
    c.drawPath(p, stroke=1, fill=0)


def draw_stamp(c, cfg, folio):
    cx, cy = cfg["center"]
    r = cfg.get("radius", 21)
    c.setStrokeColor(rgb(cfg.get("color", [217, 13, 13])))
    c.setFillColor(rgb(cfg.get("color", [217, 13, 13])))
    c.setLineWidth(cfg.get("stroke", 1.5))
    c.circle(cx, cy, r, stroke=1, fill=0)
    font, size = cfg.get("font", "Helvetica"), cfg.get("size", 13)
    label = str(folio)
    while size > 6 and stringWidth(label, font, size) > 2 * r - 8:
        size -= 0.5
    c.setFont(font, size)
    c.drawCentredString(cx, cy - size * 0.35, label)


def build_overlay(rec, fmap, folio):
    """Draw one record onto a transparent page. Returns (pdf_bytes, warnings)."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=tuple(fmap["page_size"]))
    ink = rgb(fmap.get("color", [17, 24, 39]))
    base_font = fmap.get("font", "Helvetica")
    warnings = []
    for f in fmap["fields"]:
        kind = f.get("type", "text")
        x0, y0, x1, y1 = f["box"]
        width, height = x1 - x0, y1 - y0
        name = f.get("column") or f.get("template")
        c.setFillColor(ink)
        c.setStrokeColor(ink)
        if kind == "checkbox":
            value = text_of(rec.get(f["column"])).strip().lower()
            if value and value == str(f["checked_if"]).strip().lower():
                draw_check(c, f["box"])
            continue
        raw = render_template(f["template"], rec) if "template" in f else text_of(rec.get(f["column"]), f)
        if not raw:
            continue
        if kind == "multiline":
            lines, size, cut = fit_block(raw, base_font, f.get("size", 10), f.get("min_size", 7),
                                         width, height, f.get("leading", 1.2))
            c.setFont(base_font, size)
            y = y1 - size
            for line in lines:
                c.drawString(x0, y, line)
                y -= size * f.get("leading", 1.2)
        else:
            font = "Helvetica-Oblique" if kind == "signature" else base_font
            line, size, cut = fit_line(raw, font, f.get("size", 11), f.get("min_size", 7), width)
            c.setFont(font, size)
            baseline = y0 + (height - size * 0.7) / 2
            if f.get("align") == "center":
                c.drawCentredString(x0 + width / 2, baseline, line)
            elif f.get("align") == "right":
                c.drawRightString(x1, baseline, line)
            else:
                c.drawString(x0, baseline, line)
        if cut:
            warnings.append(f"text shortened: {name}")
    stamp = fmap.get("stamp", {})
    if stamp.get("enabled", True) and folio is not None:
        draw_stamp(c, stamp, folio)
    c.showPage()
    c.save()
    return buf.getvalue(), warnings


def widget_rects(page):
    """Map fillable field names to their rectangles on a page."""
    rects = {}
    for annot in page.get("/Annots") or []:
        a = annot.get_object()
        if a.get("/Subtype") != "/Widget":
            continue
        name = a.get("/T")
        if name is None and a.get("/Parent") is not None:
            name = a["/Parent"].get_object().get("/T")
        if name is not None:
            rects[str(name)] = [float(v) for v in a["/Rect"]]
    return rects


def stamp_page(fmap, folio):
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=tuple(fmap["page_size"]))
    draw_stamp(c, fmap["stamp"], folio)
    c.showPage()
    c.save()
    return PdfReader(io.BytesIO(buf.getvalue())).pages[0]


def fill_acroform(template_bytes, rec, fmap, folio, rects):
    """Fill a fillable PDF, burn the values in (flatten) and stamp the folio."""
    writer = PdfWriter(clone_from=PdfReader(io.BytesIO(template_bytes)))
    values, warnings = {}, []
    for f in fmap["fields"]:
        name = f["pdf_field"]
        kind = f.get("type", "text")
        if kind == "checkbox":
            v = text_of(rec.get(f["column"])).strip().lower()
            on = v and v == str(f["checked_if"]).strip().lower()
            values[name] = f.get("on_value", "/Yes") if on else "/Off"
            continue
        raw = render_template(f["template"], rec) if "template" in f else text_of(rec.get(f["column"]), f)
        if not raw:
            continue
        x0, y0, x1, y1 = rects.get(name, [0, 0, 400, 20])
        width, height = x1 - x0 - 4, y1 - y0 - 2
        font = "Helvetica-Oblique" if kind == "signature" else fmap.get("font", "Helvetica")
        if kind == "multiline":
            lines, size, cut = fit_block(raw, font, f.get("size", 10), f.get("min_size", 7),
                                         width, height, f.get("leading", 1.2))
            values[name] = ("\n".join(lines), "", size)
        else:
            line, size, cut = fit_line(raw, font, f.get("size", 11), f.get("min_size", 7), width)
            values[name] = (line, "", size)
        if cut:
            warnings.append(f"text shortened: {f.get('column') or f.get('template')}")
    page = writer.pages[0]
    writer.update_page_form_field_values(page, values, auto_regenerate=False, flatten=True)
    if "/Annots" in page:
        keep = [a for a in page["/Annots"] if a.get_object().get("/Subtype") != "/Widget"]
        if keep:
            page[NameObject("/Annots")] = ArrayObject(keep)
        else:
            del page["/Annots"]
    root = getattr(writer, "root_object", None) or writer._root_object
    if "/AcroForm" in root:
        del root["/AcroForm"]
    if fmap.get("stamp", {}).get("enabled", True) and folio is not None:
        page.merge_page(stamp_page(fmap, folio))
    writer.compress_identical_objects()
    return writer, warnings


def calibration_pdf(fmap, template_path, out_path):
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=tuple(fmap["page_size"]))
    red = Color(0.85, 0.1, 0.1)
    if fmap.get("mode") == "acroform":
        rects = widget_rects(PdfReader(str(template_path)).pages[0])
        fmap = {**fmap, "fields": [{**f, "box": rects.get(f["pdf_field"], [0, 0, 0, 0])} for f in fmap["fields"]]}
    for f in fmap["fields"]:
        x0, y0, x1, y1 = f["box"]
        c.setStrokeColor(red)
        c.setFillColor(Color(0.85, 0.1, 0.1, alpha=0.08))
        c.setLineWidth(0.6)
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=1, fill=1)
        c.setFillColor(red)
        c.setFont("Helvetica", 6)
        label = f.get("column") or f.get("template")
        if f.get("type") == "checkbox":
            c.drawString(x0, y1 + 1.5, f"={f['checked_if']}"[:30])
        else:
            c.drawString(x0 + 1, y0 + 1, label[:60])
    stamp = fmap.get("stamp", {})
    if stamp.get("enabled", True):
        draw_stamp(c, stamp, "0000")
    c.showPage()
    c.save()
    overlay = PdfReader(io.BytesIO(buf.getvalue())).pages[0]
    writer = PdfWriter()
    writer.add_page(PdfReader(template_path).pages[0])
    writer.pages[0].merge_page(overlay)
    with open(out_path, "wb") as fh:
        writer.write(fh)


def group_records(records, column):
    order, groups = [], {}
    for item in records:
        key = text_of(item[1].get(column)) or f"__row{item[0]}"
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(item)
    return [item for key in order for item in groups[key]]


def safe_name(pattern, rec, folio):
    name = TOKEN.sub(lambda m: str(folio) if m.group(1) == "folio" else text_of(rec.get(m.group(1))), pattern)
    name = BAD_CHARS.sub("_", name).strip(" .")
    return name if name.lower().endswith(".pdf") else f"{name}.pdf"


def write_index(path, fmap, made, skipped, info):
    wb = Workbook()
    ws = wb.active
    ws.title = "Index"
    cols = ["Folio"] + fmap.get("index_columns", []) + ["Warnings", "File"]
    ws.append(cols)
    for row in made:
        rec = row["record"]
        values = [row["folio"]]
        for col in fmap.get("index_columns", []):
            v = rec.get(col)
            values.append(as_date(v) if isinstance(v, (date, datetime)) else v)
        values += ["; ".join(row["warnings"]), row["file"]]
        ws.append(values)
        link = ws.cell(row=ws.max_row, column=len(cols))
        link.hyperlink = f"forms/{row['file']}"
        link.font = Font(name="Arial", color="1D4ED8", underline="single")
    style_sheet(ws, date_cols=[i + 1 for i, c in enumerate(cols) if c == "Date"])

    sk = wb.create_sheet("Skipped rows")
    sk.append(["Excel row", fmap.get("unique_key", "Key"), "Reason"])
    for s in skipped:
        sk.append([s["line"], s["key"], s["reason"]])
    style_sheet(sk)

    meta = wb.create_sheet("Run info")
    for k, v in info.items():
        meta.append([k, v])
    for r in meta.iter_rows():
        r[0].font = Font(name="Arial", bold=True)
        r[1].font = Font(name="Arial")
    meta.column_dimensions["A"].width = 22
    meta.column_dimensions["B"].width = 60
    wb.save(path)


def style_sheet(ws, date_cols=()):
    head = PatternFill("solid", start_color="1F2A37")
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = head
        cell.alignment = Alignment(vertical="center")
    warn_fill = PatternFill("solid", start_color="FEF3C7")
    headers = [c.value for c in ws[1]]
    warn_idx = headers.index("Warnings") if "Warnings" in headers else None
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if cell.font is None or not cell.hyperlink:
                cell.font = Font(name="Arial")
        for idx in date_cols:
            row[idx - 1].number_format = "yyyy-mm-dd"
        if warn_idx is not None and row[warn_idx].value:
            for cell in row:
                cell.fill = warn_fill
    for i, h in enumerate(headers, start=1):
        longest = max([len(str(h))] + [len(str(c.value or "")) for c in ws[get_column_letter(i)][1:200]])
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, longest + 2), 55)
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def main():
    ap = argparse.ArgumentParser(description="Fill a PDF form from each spreadsheet row.")
    ap.add_argument("--data", default=str(ROOT / "data" / "work_orders.xlsx"), help="Excel (.xlsx) or CSV file")
    ap.add_argument("--sheet", default=None, help="Worksheet name (default: first sheet)")
    ap.add_argument("--map", default=str(ROOT / "config" / "field_map.json"), help="Field map JSON")
    ap.add_argument("--out", default=str(ROOT / "output"), help="Output folder")
    ap.add_argument("--start", type=int, default=1001, help="First folio number")
    ap.add_argument("--group-by", default=None, help="Keep rows with the same value in this column together")
    ap.add_argument("--no-stamp", action="store_true", help="Do not stamp folio numbers")
    ap.add_argument("--calibrate", action="store_true", help="Only draw the field boxes on the template")
    args = ap.parse_args()
    logging.getLogger("pypdf").setLevel(logging.ERROR)

    fmap = json.loads(Path(args.map).read_text(encoding="utf-8"))
    template_path = (Path(args.map).resolve().parent.parent / fmap["template"]).resolve()
    if not template_path.exists():
        template_path = (ROOT / fmap["template"]).resolve()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    if args.no_stamp:
        fmap.setdefault("stamp", {})["enabled"] = False

    if args.calibrate:
        target = out / "calibration.pdf"
        calibration_pdf(fmap, template_path, target)
        print(f"Calibration sheet -> {target}")
        return

    t0 = time.perf_counter()
    headers, records = load_rows(args.data, fmap.get("header_row", 1), args.sheet)
    needed = {f["column"] for f in fmap["fields"] if "column" in f}
    needed |= {t.strip() for f in fmap["fields"] if "template" in f for t in TOKEN.findall(f["template"])}
    needed |= set(fmap.get("required", []))
    missing_cols = sorted(c for c in needed if c not in headers)
    if missing_cols:
        print("These columns are used in the field map but not found in the sheet:")
        for c in missing_cols:
            print(f"  - {c}")
        print("Columns in the sheet:", ", ".join(h for h in headers if h))
        sys.exit(1)

    key_col = fmap.get("unique_key")
    seen, valid, skipped = set(), [], []
    for line_no, rec in records:
        key = text_of(rec.get(key_col)) if key_col else ""
        empty = [c for c in fmap.get("required", []) if is_blank(rec.get(c))]
        if empty:
            skipped.append({"line": line_no, "key": key, "reason": "missing: " + ", ".join(empty)})
            continue
        if key_col and key in seen:
            skipped.append({"line": line_no, "key": key, "reason": f"duplicate {key_col}"})
            continue
        seen.add(key)
        valid.append((line_no, rec))

    if args.group_by:
        if args.group_by not in headers:
            print(f"--group-by column not found: {args.group_by}")
            sys.exit(1)
        valid = group_records(valid, args.group_by)

    forms_dir = out / "forms"
    forms_dir.mkdir(exist_ok=True)
    for old in forms_dir.glob("*.pdf"):
        old.unlink()
    acroform = fmap.get("mode") == "acroform"
    template_bytes = template_path.read_bytes()
    template_page = PdfReader(io.BytesIO(template_bytes)).pages[0]
    rects = widget_rects(template_page) if acroform else {}
    if acroform:
        unknown = [f["pdf_field"] for f in fmap["fields"] if f["pdf_field"] not in rects]
        if unknown:
            print("These pdf_field names are not in the template:", ", ".join(unknown))
            print("Fields in the template:", ", ".join(sorted(rects)))
            sys.exit(1)
    merged = PdfWriter()
    made = []
    folio = args.start
    for line_no, rec in valid:
        if acroform:
            single, warnings = fill_acroform(template_bytes, rec, fmap, folio, rects)
        else:
            overlay_bytes, warnings = build_overlay(rec, fmap, folio)
            single = PdfWriter()
            single.add_page(template_page)
            single.pages[0].merge_page(PdfReader(io.BytesIO(overlay_bytes)).pages[0])
        fname = safe_name(fmap.get("file_name", "{folio}.pdf"), rec, folio)
        with open(forms_dir / fname, "wb") as fh:
            single.write(fh)
        merged.add_page(single.pages[0])
        made.append({"folio": folio, "record": rec, "warnings": warnings, "file": fname, "line": line_no})
        folio += 1

    merged_path = out / "all_forms.pdf"
    if made:
        merged.compress_identical_objects()
        with open(merged_path, "wb") as fh:
            merged.write(fh)
    elapsed = time.perf_counter() - t0
    info = {
        "Source file": str(Path(args.data).name),
        "Template": template_path.name,
        "Generated at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Rows read": len(records),
        "Forms created": len(made),
        "Rows skipped": len(skipped),
        "Folio range": f"{made[0]['folio']} - {made[-1]['folio']}" if made else "-",
        "Grouped by": args.group_by or "-",
        "Duration (s)": round(elapsed, 2),
    }
    index_path = out / "index.xlsx"
    write_index(index_path, fmap, made, skipped, info)

    warned = sum(1 for m in made if m["warnings"])
    print(f"Rows read       : {len(records)}")
    print(f"Forms created   : {len(made)}  ->  {forms_dir}")
    print(f"Merged PDF      : {merged_path}")
    print(f"Index (Excel)   : {index_path}")
    print(f"Folio range     : {info['Folio range']}")
    print(f"Rows skipped    : {len(skipped)}")
    for s in skipped:
        print(f"   row {s['line']:>4}  {s['key'] or '-':<10}  {s['reason']}")
    if warned:
        print(f"Forms with notes: {warned} (see Warnings column in index.xlsx)")
    print(f"Done in {elapsed:.1f} s")


if __name__ == "__main__":
    main()
