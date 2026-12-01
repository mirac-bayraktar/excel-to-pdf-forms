"""Create a fictional work-order spreadsheet (100 rows) for the demo.

A few rows are intentionally broken (missing values, a duplicate Job ID,
very long text) so the validation and auto-fit features are visible.
"""
import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "data" / "work_orders.xlsx"

random.seed(42)

CUSTOMERS = [
    "Maple Grove Dental", "Riverside Auto Body", "Summit Ridge Apartments", "Lakeside Bakery",
    "Cedar Point Logistics", "Harborview Medical Clinic", "Pinecrest Elementary School",
    "Oakwood Senior Living", "Bluewater Fitness Center", "Granite Peak Brewing Co.",
    "Sunset Plaza Shopping Center", "Northgate Self Storage", "Willow Creek Veterinary Hospital",
    "Silverline Data Center", "Copperfield Hotel & Suites", "Meadowbrook Public Library",
]
FIRST = ["James", "Maria", "Robert", "Linda", "Michael", "Sarah", "David", "Jennifer", "Daniel",
         "Emily", "Kevin", "Laura", "Brian", "Nicole", "Jason", "Rachel", "Eric", "Megan"]
LAST = ["Carter", "Nguyen", "Patel", "Brooks", "Rivera", "Hughes", "Foster", "Coleman", "Price",
        "Bennett", "Sanders", "Ward", "Perry", "Long", "Powell", "Jenkins", "Barnes", "Ross"]
STREETS = ["Oak St", "Maple Ave", "Industrial Pkwy", "Lakeview Dr", "Commerce Blvd", "Mill Rd",
           "Elm St", "Harbor Way", "Pioneer Ln", "Ridge Rd", "Market St", "Station Ave"]
CITIES = [("Springfield", "IL", "62701"), ("Madison", "WI", "53703"), ("Columbus", "OH", "43215"),
          ("Boise", "ID", "83702"), ("Raleigh", "NC", "27601"), ("Tucson", "AZ", "85701"),
          ("Omaha", "NE", "68102"), ("Richmond", "VA", "23219")]
EQUIPMENT = [
    ("Rooftop HVAC Unit", "Polarix RTU-480"), ("Electrical Panel 200A", "Voltaris EP-200"),
    ("Standby Generator 22kW", "Genera G22-LP"), ("Water Heater 50 gal", "AquaCore WH-50"),
    ("Air Compressor 10 HP", "AeroFlow AC-10"), ("Exhaust Fan", "Ventra EF-36"),
    ("Fire Alarm Control Panel", "SafeGuard FA-8"), ("Walk-in Cooler", "FrostLine WC-812"),
    ("Sump Pump", "Hydrus SP-75"), ("UPS 10 kVA", "Voltaris UPS-10K"),
]
WORK_TYPES = ["Preventive Maintenance", "Corrective Repair", "Inspection", "Installation", "Emergency Call"]
PRIORITY = ["Low", "Normal", "Normal", "High", "Urgent"]
TECHS = ["Alex Morgan", "Chris Taylor", "Jordan Lee", "Sam Bailey", "Taylor Reed", "Casey Kim"]
STATUS = ["Completed"] * 7 + ["Follow-up Required"] * 2 + ["Parts on Order"]

WORK = {
    "Preventive Maintenance": [
        "Performed scheduled maintenance. Replaced filters, cleaned coils and checked belts.",
        "Quarterly service: tightened terminals, checked load balance, verified operating temperatures.",
        "Inspected and lubricated bearings. Tested safety controls. Unit operating within spec.",
    ],
    "Corrective Repair": [
        "Diagnosed failed contactor. Replaced contactor and tested unit under load for 30 minutes.",
        "Found loose neutral connection causing intermittent trips. Re-terminated and torqued to spec.",
        "Replaced leaking valve and gasket. Pressure-tested the line, no further leaks observed.",
    ],
    "Inspection": [
        "Annual inspection completed. All readings recorded on the attached checklist.",
        "Visual and thermal inspection. One hot spot found on breaker 14, recommended replacement.",
    ],
    "Installation": [
        "Installed new unit, connected power and controls, commissioned and trained site staff.",
        "Mounted and wired new equipment. Labelled circuits and updated the panel schedule.",
    ],
    "Emergency Call": [
        "After-hours call. Restored operation and made the area safe. Permanent fix scheduled.",
        "Responded to alarm. Reset system, identified faulty sensor and isolated it temporarily.",
    ],
}
MATERIALS = [
    "2x air filter 20x25x2, 1x V-belt A42", "1x 40A contactor, wire nuts, heat-shrink",
    "1x 3/4 in. ball valve, PTFE tape, 2x gaskets", "Cleaning solution, rags",
    "1x 20A breaker, 6 ft THHN 12 AWG", "No materials used",
    "1x pressure switch, 1x relief valve", "Coil cleaner, 1x condensate pump",
]


def phone():
    return f"(555) {random.randint(200, 989)}-{random.randint(1000, 9999)}"


def build():
    headers = ["Job ID", "Date", "Customer", "Contact", "Phone", "Site Address", "City", "State",
               "ZIP", "Equipment", "Make Model", "Serial No", "Work Type", "Priority",
               "Work Description", "Materials", "Technician", "Hours", "Status"]
    rows = []
    start = date(2026, 11, 2)
    for i in range(100):
        cust = random.choice(CUSTOMERS)
        city, state, zip_code = random.choice(CITIES)
        equip, model = random.choice(EQUIPMENT)
        wtype = random.choice(WORK_TYPES)
        day = start + timedelta(days=random.randint(0, 25))
        rows.append([
            f"WO-{24001 + i}", day, cust, f"{random.choice(FIRST)} {random.choice(LAST)}", phone(),
            f"{random.randint(10, 9800)} {random.choice(STREETS)}", city, state, zip_code,
            equip, model, f"SN{random.randint(10000000, 99999999)}", wtype, random.choice(PRIORITY),
            random.choice(WORK[wtype]), random.choice(MATERIALS), random.choice(TECHS),
            round(random.choice([0.5, 1, 1.5, 2, 2.5, 3, 4, 5.5, 6, 8]), 1), random.choice(STATUS),
        ])
    rows.sort(key=lambda r: r[1])

    rows[6][2] = None
    rows[41][1] = None
    rows[57][0] = rows[12][0]
    rows[20][5] = "Building C, Loading Dock 4, 4410 Industrial Parkway North (rear entrance, call on arrival)"
    rows[33][12] = "Corrective Repair"
    rows[33][15] = "1x 20A breaker, 2x lug kit, thermal scan report"
    rows[33][17] = 3.5
    rows[33][14] = (
        "Customer reported repeated nuisance tripping on the main feeder during peak hours. "
        "Measured load on all three phases, found phase B at 92% of rating. Rebalanced two "
        "branch circuits to phase A, replaced a heat-damaged 20A breaker, torqued all lugs, "
        "and performed a thermal scan after one hour of operation. No hot spots remain. "
        "Recommended a load study before adding the new kitchen equipment next month."
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Work Orders"
    ws.append(headers)
    for r in rows:
        ws.append(r)
    head_fill = PatternFill("solid", start_color="1D4ED8")
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = head_fill
        cell.alignment = Alignment(vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial")
        row[1].number_format = "yyyy-mm-dd"
        row[17].number_format = "0.0"
    widths = [11, 12, 30, 18, 15, 34, 13, 7, 8, 26, 18, 13, 22, 10, 60, 36, 15, 7, 19]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Sample data -> {OUT.relative_to(ROOT)} ({len(rows)} rows, fictional)")


if __name__ == "__main__":
    if OUT.exists() and "--force" not in sys.argv:
        print("data/work_orders.xlsx already exists. Run with --force to recreate it.")
        sys.exit(0)
    build()
