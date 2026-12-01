"""Build ATS_Demo_Template.xlsx: blank templates + expected answers for the demo images.
Run from scan2excel/:  python samples/make_template.py"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from app import TEMPLATES, build_workbook

EXPECTED = {
    "inspection": ("demo1_inspection_gujarati_digits.jpg", {
        "title": "Coating Thickness Inspection",
        "fields": {"Date": "12/11/2026", "Job No": "ATS/J-2417", "Customer": "Shree Steel Ltd - Pellet Plant",
                   "Component": "MG Cylinder Roll #3", "Process": "HVOF WC-CoCr", "Spec": "200 - 250 micron",
                   "Gauge": "Elcometer 456", "Checked By": "R. Patel", "Average Thickness (micron)": "233",
                   "Roll OD (mm)": "450", "Length (mm)": "1800", "Ra after grinding": "0.4"},
        "rows": [["1", "DE end", "228", "62", "ok"], ["2", "DE mid", "241", "63", "ok"],
                 ["3", "Centre", "236", "62", "ok"], ["4", "NDE mid", "198", "61", "low - recheck"],
                 ["5", "NDE end", "245", "63", "ok"], ["6", "Centre-2", "252", "64", "slightly high"]]}),
    "site_visit": ("demo2_site_visit_hindi_mix.jpg", {
        "title": "Site Visit - Sales",
        "fields": {"Date": "28/11/2026", "Customer": "Narmada Paper Mills", "Location": "Vapi",
                   "Contact Person": "Mr. Mehta (Maint. HOD)", "Phone": "98250 12345",
                   "Delivery / Timeline": "Material delivery by 15 Jan; shutdown planned Jan 2nd week",
                   "Next Action": "Send formal quote + visit with Tocalo sample", "Follow-up Date": "5 Dec"},
        "rows": [["1", "Dryer cylinder coating", "4", "Nos", "Ø1500 x 4200", "385000", "per no"],
                 ["2", "Press roll re-coat", "2", "Nos", "Ø800 x 3600", "210000", "per no"],
                 ["3", "Doctor blade holder repair", "6", "Nos", "", "18500", "per no"],
                 ["4", "Boiler tube shield coating", "120", "Mtr", "", "4200", "per mtr"]]}),
    "receipt": ("demo3_material_inward.jpg", {
        "title": "Material Inward Slip",
        "fields": {"Date": "30-11-2026", "Party": "Gujarat Thermal Power - Unit 3", "Challan No": "GTP/DC/1189",
                   "Vehicle No": "GJ-01-AT-4471", "Received By": "Kiran (Stores)"},
        "rows": [["1", "ID fan shaft", "BHEL", "BH-77812", "1", "No", "worn bearing area", ""],
                 ["2", "Pump impeller", "KSB", "KS-3301", "2", "Nos", "erosion", "only 1 tagged - check"],
                 ["3", "Boiler tube", "-", "-", "36", "Mtr", "for coating", ""],
                 ["4", "Valve spindle", "L&T", "LT-5520", "4", "Nos", "pitting", ""],
                 ["5", "Screen roll", "ATS", "SR-109", "1", "No", "re-coat", ""]]}),
}

wb = Workbook()
guide = wb.active
guide.title = "How to Demo"
guide.column_dimensions["A"].width = 32
guide.column_dimensions["B"].width = 90
guide["A1"] = "Scan2Excel - Demo Template"
guide["A1"].font = Font(bold=True, size=16, color="1E3A5F")
lines = [("Step 1", "Open the app on a phone, tap Camera, photograph one of the demo images in samples/ "
                    "(or upload it from the gallery)."),
         ("Step 2", "Pick the matching paper type, tap Convert to Excel."),
         ("Step 3", "Compare the app's table with the 'Expected' sheet below. Yellow cells = AI unsure."),
         ("Step 4", "Download Excel. Columns match the 'Blank' template sheets exactly."), ("", "")]
lines += [(f"{TEMPLATES[k][0]}", f"Image: samples/{img}  ->  sheet 'Expected - {k}'") for k, (img, _) in EXPECTED.items()]
lines += [("", ""), ("Extra (real web images)", "web_*.jpg/png: real handwriting from Wikimedia Commons "
          "(see CREDITS.txt). Use paper type 'Not sure (Auto)'.")]
for i, (a, b) in enumerate(lines, 3):
    guide.cell(i, 1, a).font = Font(bold=True)
    guide.cell(i, 2, b).alignment = Alignment(wrap_text=True)

for key, (img, exp) in EXPECTED.items():
    title, fields, cols = TEMPLATES[key]
    build_workbook({"title": f"{title} (expected for {img})", "fields": exp["fields"],
                    "table": {"columns": cols, "rows": exp["rows"]}}, wb, f"Expected - {key}")
for key, (title, fields, cols) in TEMPLATES.items():
    build_workbook({"title": title, "fields": {f: "" for f in fields},
                    "table": {"columns": cols, "rows": [[""] * len(cols) for _ in range(10)]}}, wb, f"Blank - {key}")

out = Path(__file__).parent / "ATS_Demo_Template.xlsx"
wb.save(out)
print("saved", out)
