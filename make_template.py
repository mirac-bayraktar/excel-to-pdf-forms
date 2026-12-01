"""Build the two sample form templates and their field maps.

templates/service_report_template.pdf   flat PDF (no form fields), like a scanned/printed form
templates/service_report_fillable.pdf   same layout with real fillable (AcroForm) fields

config/field_map.json            positions for the flat template (overlay mode)
config/field_map_fillable.json   field names for the fillable template (acroform mode)

Only needed to rebuild the samples:  python make_template.py --force
"""
import json
import re
import sys
from pathlib import Path

from reportlab.lib.colors import Color, HexColor, white
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent
OUTPUTS = {
    False: (ROOT / "templates" / "service_report_template.pdf", ROOT / "config" / "field_map.json"),
    True: (ROOT / "templates" / "service_report_fillable.pdf", ROOT / "config" / "field_map_fillable.json"),
}

W, H = letter
M = 36
INK = HexColor("#1F2A37")
MUTED = HexColor("#6B7280")
LINE = HexColor("#9CA3AF")
ACCENT = HexColor("#1D4ED8")
BAND = HexColor("#EEF2FF")
LABEL_SIZE = 6.8
PAD = 5


def slug(text):
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


class Form:
    def __init__(self, path, fillable):
        self.c = canvas.Canvas(str(path), pagesize=letter)
        self.fillable = fillable
        self.fields = []

    def box(self, x, y, w, h, label):
        c = self.c
        c.setStrokeColor(LINE)
        c.setLineWidth(0.75)
        c.rect(x, y, w, h, stroke=1, fill=0)
        c.setFillColor(MUTED)
        c.setFont("Helvetica-Bold", LABEL_SIZE)
        c.drawString(x + PAD, y + h - PAD - LABEL_SIZE + 1, label.upper())
        top = y + h - PAD - LABEL_SIZE - 3
        return [round(x + PAD, 2), round(y + 3, 2), round(x + w - PAD, 2), round(top, 2)]

    def value(self, rect, name, spec):
        """Register a value area: a fillable field and/or an overlay position."""
        entry = dict(spec)
        if self.fillable:
            x0, y0, x1, y1 = rect
            kind = spec.get("type", "text")
            font = "Helvetica-Oblique" if kind == "signature" else "Helvetica"
            self.c.acroForm.textfield(
                name=name, x=x0, y=y0, width=x1 - x0, height=y1 - y0, borderWidth=0,
                fillColor=white, textColor=INK, fontName=font, fontSize=spec.get("size", 11),
                fieldFlags="multiline" if kind == "multiline" else "", forceBorder=False,
            )
            entry = {"pdf_field": name, **spec}
        else:
            entry["box"] = rect
        self.fields.append(entry)

    def checkbox(self, x, y, label, column, option, size=9):
        c = self.c
        name = f"{slug(column)}_{slug(option)}"
        if self.fillable:
            c.acroForm.checkbox(name=name, x=x, y=y, size=size, buttonStyle="check",
                                borderColor=INK, fillColor=white, textColor=INK, borderWidth=0.9,
                                forceBorder=True)
            self.fields.append({"pdf_field": name, "type": "checkbox", "column": column,
                                "checked_if": option, "on_value": "/Yes"})
        else:
            c.setStrokeColor(INK)
            c.setLineWidth(0.9)
            c.rect(x, y, size, size, stroke=1, fill=0)
            self.fields.append({"column": column, "type": "checkbox", "checked_if": option,
                                "box": [round(x, 2), round(y, 2), round(x + size, 2), round(y + size, 2)]})
        c.setFillColor(INK)
        c.setFont("Helvetica", 8.5)
        c.drawString(x + size + 4, y + 1.5, label)


def section(c, y, title):
    c.setFillColor(ACCENT)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawString(M, y, title.upper())
    c.setStrokeColor(ACCENT)
    c.setLineWidth(1)
    c.line(M + c.stringWidth(title.upper(), "Helvetica-Bold", 8.5) + 6, y + 3, W - M, y + 3)


def row(form, y, cols, height=38, gap=8):
    """Draw a row of labelled boxes. Returns the x position of every box."""
    inner = W - 2 * M
    x, starts = M, []
    for label, frac, column, spec in cols:
        w = inner * frac - gap * (len(cols) - 1) / len(cols)
        starts.append(x)
        rect = form.box(x, y, w, height, label)
        if column or spec.get("template"):
            spec = {"type": "text", "size": 11, "min_size": 7, **spec}
            if column:
                spec = {"column": column, **spec}
            form.value(rect, spec.pop("name", slug(column or label)), spec)
        x += w + gap
    return starts


def build(fillable):
    pdf_path, map_path = OUTPUTS[fillable]
    form = Form(pdf_path, fillable)
    c = form.c
    c.setTitle("Service Report Template (sample)")
    c.setAuthor("Sample template - fictional company")

    c.setFillColor(BAND)
    c.rect(0, H - 92, W, 92, stroke=0, fill=1)
    c.setFillColor(ACCENT)
    c.roundRect(M, H - 70, 30, 30, 6, stroke=0, fill=1)
    c.setFillColor(Color(1, 1, 1))
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(M + 15, H - 60, "B")
    c.setFillColor(INK)
    c.setFont("Helvetica-Bold", 13)
    c.drawString(M + 40, H - 52, "BRIGHTLINE FACILITY SERVICES")
    c.setFont("Helvetica", 8)
    c.setFillColor(MUTED)
    c.drawString(M + 40, H - 64, "1200 Example Blvd, Springfield  |  (555) 010-0000  |  service@example.com")
    c.setFillColor(INK)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(M, H - 118, "Service Report / Work Order Completion")
    c.setFont("Helvetica", 8)
    c.setFillColor(MUTED)
    c.drawString(M, H - 131, "Form SR-01  |  Rev. 2  |  Folio number is assigned automatically (top-right).")

    y = H - 152
    section(c, y, "Job information")
    y -= 46
    row(form, y, [
        ("Job ID", 0.22, "Job ID", {}),
        ("Date", 0.22, "Date", {"type": "date", "format": "%b %d, %Y"}),
        ("Work Type", 0.34, "Work Type", {}),
        ("Priority", 0.22, "Priority", {}),
    ])

    y -= 18
    section(c, y, "Customer and site")
    y -= 46
    row(form, y, [
        ("Customer", 0.46, "Customer", {}),
        ("Contact", 0.30, "Contact", {}),
        ("Phone", 0.24, "Phone", {}),
    ])
    y -= 46
    row(form, y, [
        ("Site address", 0.60, "Site Address", {"min_size": 6.5}),
        ("City / State / ZIP", 0.40, None, {"template": "{City}, {State} {ZIP}", "name": "city_state_zip"}),
    ])

    y -= 18
    section(c, y, "Equipment")
    y -= 46
    row(form, y, [
        ("Equipment", 0.40, "Equipment", {}),
        ("Make / Model", 0.34, "Make Model", {}),
        ("Serial No", 0.26, "Serial No", {}),
    ])

    y -= 18
    section(c, y, "Work performed")
    y -= 128
    row(form, y, [("Description of work", 1.0, "Work Description",
                   {"type": "multiline", "size": 10, "min_size": 7, "leading": 1.25})], height=118)

    y -= 18
    section(c, y, "Materials used")
    y -= 72
    row(form, y, [("Parts and consumables", 1.0, "Materials",
                   {"type": "multiline", "size": 10, "min_size": 7, "leading": 1.25})], height=62)

    y -= 18
    section(c, y, "Labor and status")
    y -= 46
    starts = row(form, y, [
        ("Technician", 0.36, "Technician", {}),
        ("Hours", 0.14, "Hours", {"type": "number", "format": "{:.1f}"}),
        ("Status", 0.50, None, {}),
    ])
    ox = starts[2] + 8
    for opt in ["Completed", "Follow-up Required", "Parts on Order"]:
        form.checkbox(ox, y + 8, opt, "Status", opt)
        ox += 22 + c.stringWidth(opt, "Helvetica", 8.5) + 10

    y -= 18
    section(c, y, "Sign-off")
    y -= 52
    row(form, y, [
        ("Technician signature", 0.38, "Technician",
         {"type": "signature", "size": 13, "min_size": 8, "name": "tech_signature"}),
        ("Customer signature", 0.38, None, {}),
        ("Sign-off date", 0.24, "Date", {"type": "date", "format": "%m/%d/%Y", "name": "signoff_date"}),
    ], height=44)

    c.setStrokeColor(LINE)
    c.setLineWidth(0.5)
    c.line(M, 46, W - M, 46)
    c.setFillColor(MUTED)
    c.setFont("Helvetica", 7)
    c.drawString(M, 34, "Sample template for demonstration. Company, people and addresses are fictional.")
    c.drawRightString(W - M, 34, "SR-01 Rev. 2")
    c.showPage()
    c.save()

    field_map = {
        "mode": "acroform" if fillable else "overlay",
        "template": f"templates/{pdf_path.name}",
        "page_size": [W, H],
        "header_row": 1,
        "required": ["Job ID", "Date", "Customer", "Site Address"],
        "unique_key": "Job ID",
        "file_name": "{folio}_{Job ID}.pdf",
        "font": "Helvetica",
        "color": [17, 24, 39],
        "stamp": {
            "enabled": True,
            "center": [W - M - 22, H - 46],
            "radius": 21,
            "stroke": 1.5,
            "color": [217, 13, 13],
            "font": "Helvetica",
            "size": 13,
        },
        "index_columns": ["Job ID", "Date", "Customer", "City", "Technician", "Work Type", "Status"],
        "fields": form.fields,
    }
    map_path.write_text(json.dumps(field_map, indent=2), encoding="utf-8")
    print(f"{'Fillable' if fillable else 'Flat'} template -> {pdf_path.relative_to(ROOT)}  |  "
          f"field map -> {map_path.relative_to(ROOT)} ({len(form.fields)} fields)")


if __name__ == "__main__":
    exists = any(p.exists() for pair in OUTPUTS.values() for p in pair)
    if exists and "--force" not in sys.argv:
        print("Templates/field maps already exist. Run with --force to rebuild them.")
        sys.exit(0)
    for p, m in OUTPUTS.values():
        p.parent.mkdir(parents=True, exist_ok=True)
        m.parent.mkdir(parents=True, exist_ok=True)
    build(fillable=False)
    build(fillable=True)
