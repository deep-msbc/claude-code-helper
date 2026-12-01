"""Run: python test_excel.py — checks normalize() + build_workbook() without calling any AI."""
import io

from openpyxl import load_workbook

from app import _parse_json, build_workbook

raw = '''```json
{"title": "Roll Coating Check", "language_detected": "Gujarati",
 "fields": {"Date": "01-12-2026", "Customer": "ABC Steel"},
 "table": {"columns": ["Sr", "Point", "Thickness", "Unit"],
           "rows": [["1", "A", "250", "micron"], ["2", "B", "1,240.5"], ["3", "C", "", "micron", "extra"]]},
 "raw_text": "રોલ ૨૫૦", "uncertain_cells": [[2, 2], [9, 9]]}
```'''

buf = io.BytesIO()
build_workbook(_parse_json(raw)).save(buf)
wb = load_workbook(io.BytesIO(buf.getvalue()))
ws = wb["Data"]

assert ws["A1"].value == "Roll Coating Check"
assert ws["A4"].value == "Date" and ws["B5"].value == "ABC Steel"
header = [c.value for c in ws[7]]
assert header == ["Sr", "Point", "Thickness", "Unit"], header
assert ws["C8"].value == 250 and isinstance(ws["C8"].value, int)
assert ws["C9"].value == 1240.5                      # comma stripped, float
assert ws["D9"].value is None                         # short row padded
assert ws.max_column == 4                             # long row trimmed
assert ws["C10"].fill.fgColor.rgb.endswith("FFF59D")  # uncertain cell yellow
assert ws["C8"].fill.fgColor.rgb != ws["C10"].fill.fgColor.rgb
assert ws.auto_filter.ref == "A7:D10"
assert wb["Original Text"]["A2"].value == "રોલ ૨૫૦"
print("OK")
