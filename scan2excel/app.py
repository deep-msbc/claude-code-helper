"""Photo -> Excel POC. Run: uvicorn app:app --host 0.0.0.0 --port 8000"""
import base64
import io
import json
import os
import re
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

load_dotenv()
HERE = Path(__file__).parent
MAX_BYTES = 10 * 1024 * 1024

# Preset templates: title, header fields, table columns. Same lists drive the prompt and samples/make_template.py.
TEMPLATES = {
    "inspection": ("Inspection / Measurement Report",
                   ["Date", "Job No", "Customer", "Component", "Process", "Spec", "Gauge", "Checked By"],
                   ["Sr", "Location", "Coating Thickness (micron)", "Hardness (HRC)", "Remarks"]),
    "site_visit": ("Site Visit / Sales Notes",
                   ["Date", "Customer", "Location", "Contact Person", "Phone", "Delivery / Timeline",
                    "Next Action", "Follow-up Date"],
                   ["Sr", "Requirement", "Qty", "Unit", "Size (mm)", "Rate (Rs)", "Remarks"]),
    "receipt": ("Material / Machine Receipt",
                ["Date", "Party", "Challan No", "Vehicle No", "Received By"],
                ["Sr", "Item", "Make/Model", "Serial No", "Qty", "Unit", "Condition", "Remarks"]),
}


def doc_hint(doc_type: str) -> tuple[str, str]:
    if doc_type not in TEMPLATES:
        return "Auto-detected Document", "Choose the most sensible header fields and table columns yourself."
    title, fields, cols = TEMPLATES[doc_type]
    return title, (f"Use EXACTLY these header field keys (value \"\" if not on the paper; you may add extra keys "
                   f"for other important info): {fields}. Use EXACTLY these table columns in this order: {cols}. "
                   f"If a row has extra info that fits no column, put it in Remarks.")

PROMPT = """You read rough handwritten or printed notes from a mechanical engineering company
(thermal spray coating, surface engineering, machinery repair). Notes may be in English, Hindi or Gujarati, or mixed.

Document type: {title}. {hint}

Return ONLY a JSON object, no prose, with this shape:
{{
  "title": "short title for the sheet",
  "language_detected": "e.g. English + Gujarati",
  "fields": {{"Label": "value", ...}},
  "table": {{"columns": ["..."], "rows": [["...", "..."]]}},
  "notes": "anything that doesn't fit the table, incl. a short description of any drawing/sketch",
  "raw_text": "faithful transcription of everything written, in the original script",
  "uncertain_cells": [[row_index, col_index], ...]
}}

Rules:
- Convert Gujarati (૦-૯) and Devanagari (०-९) digits to Western digits 0-9.
- Put units in their own column where possible; keep numbers clean (e.g. "250", not "250 mic").
- Translate labels/column names to English; keep original wording in raw_text.
- NEVER invent values. If unreadable, leave the cell "" and add its [row, col] (0-based) to uncertain_cells.
  Also list cells you read but are not confident about.
- Every row must have exactly as many cells as there are columns.
"""

app = FastAPI(title="Scan2Excel")


def _parse_json(text: str) -> dict:
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip())
    start, end = text.find("{"), text.rfind("}")
    return json.loads(text[start:end + 1])


def _call_claude(b64: str, mime: str, prompt: str) -> str:
    import anthropic
    client = anthropic.Anthropic()
    msg = client.messages.create(
        model=os.getenv("CLAUDE_MODEL", "claude-sonnet-5-5"),
        max_tokens=8000,
        messages=[{"role": "user", "content": [
            {"type": "image", "source": {"type": "base64", "media_type": mime, "data": b64}},
            {"type": "text", "text": prompt},
        ]}],
    )
    return "".join(b.text for b in msg.content if b.type == "text")


def _call_grok(b64: str, mime: str, prompt: str) -> str:
    from openai import OpenAI
    client = OpenAI(api_key=os.getenv("XAI_API_KEY"), base_url="https://api.x.ai/v1")
    resp = client.chat.completions.create(
        model=os.getenv("GROK_MODEL", "grok-4"),
        messages=[{"role": "user", "content": [
            {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}", "detail": "high"}},
            {"type": "text", "text": prompt},
        ]}],
    )
    return resp.choices[0].message.content


def normalize(data: dict) -> dict:
    """Make model output safe for the UI/Excel: square table, string cells, valid uncertain indices."""
    table = data.get("table") or {}
    cols = [str(c) for c in table.get("columns") or []]
    rows = [[("" if v is None else str(v)) for v in r] for r in table.get("rows") or []]
    if not cols and rows:
        cols = [f"Column {i + 1}" for i in range(max(map(len, rows)))]
    rows = [(r + [""] * len(cols))[:len(cols)] for r in rows]
    unc = [[int(r), int(c)] for r, c in (data.get("uncertain_cells") or [])
           if 0 <= int(r) < len(rows) and 0 <= int(c) < len(cols)]
    return {
        "title": str(data.get("title") or "Extracted Data"),
        "language_detected": str(data.get("language_detected") or ""),
        "fields": {str(k): ("" if v is None else str(v)) for k, v in (data.get("fields") or {}).items()},
        "table": {"columns": cols, "rows": rows},
        "notes": str(data.get("notes") or ""),
        "raw_text": str(data.get("raw_text") or ""),
        "uncertain_cells": unc,
    }


@app.get("/")
def index():
    return FileResponse(HERE / "static" / "index.html")


@app.post("/extract")
async def extract(image: UploadFile = File(...), doc_type: str = Form("auto"), provider: str = Form("claude")):
    mime = image.content_type or ""
    if mime not in ("image/jpeg", "image/png", "image/webp", "image/gif"):
        raise HTTPException(400, "Please upload a photo (JPG, PNG or WEBP).")
    raw = await image.read()
    if len(raw) > MAX_BYTES:
        raise HTTPException(400, "Photo is too large (max 10 MB).")
    title, hint = doc_hint(doc_type)
    prompt = PROMPT.format(title=title, hint=hint)
    call = _call_grok if provider == "grok" else _call_claude
    b64 = base64.b64encode(raw).decode()

    last_err = None
    for _ in range(2):  # one retry on bad JSON
        try:
            data = normalize(_parse_json(call(b64, mime, prompt)))
            data["doc_type"] = title
            return data
        except (ValueError, KeyError, TypeError) as e:
            last_err = e
        except Exception as e:  # provider/auth/network errors
            raise HTTPException(502, f"The AI service could not be reached ({type(e).__name__}). Please try again.")
    raise HTTPException(502, f"Could not understand the photo clearly. Try a sharper photo. ({last_err})")


# ---------- Excel ----------
NAVY = "1E3A5F"
THIN = Side(style="thin", color="B0B7C3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
YELLOW = PatternFill("solid", fgColor="FFF59D")


def _num(v: str):
    s = v.replace(",", "").strip()
    try:
        return int(s) if re.fullmatch(r"-?\d+", s) else float(s) if re.fullmatch(r"-?\d*\.\d+", s) else v
    except ValueError:
        return v


def build_workbook(data: dict, wb: Workbook | None = None, sheet: str = "Data") -> Workbook:
    """Write data into a new workbook, or into a new sheet of `wb` (no 'Original Text' sheet then)."""
    data = normalize(data)
    standalone = wb is None
    if standalone:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
    else:
        ws = wb.create_sheet(sheet)
    cols, rows = data["table"]["columns"], data["table"]["rows"]
    width = max(len(cols), 2)

    ws.cell(1, 1, data["title"]).font = Font(bold=True, size=14, color="FFFFFF")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    for c in range(1, width + 1):
        ws.cell(1, c).fill = PatternFill("solid", fgColor=NAVY)
    ws.cell(2, 1, f"Generated {datetime.now():%d-%b-%Y %H:%M}").font = Font(italic=True, color="6B7280")

    r = 4
    for k, v in data["fields"].items():
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, _num(v))
        r += 1
    r += 1 if data["fields"] else 0

    header_row = r
    if cols:
        for c, name in enumerate(cols, 1):
            cell = ws.cell(r, c, name)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0F766E")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
        unc = {tuple(x) for x in data["uncertain_cells"]}
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                cell = ws.cell(r + 1 + i, j + 1, _num(v))
                cell.border = BORDER
                if (i, j) in unc:
                    cell.fill = YELLOW
        ws.freeze_panes = ws.cell(header_row + 1, 1)
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(cols))}{header_row + len(rows)}"

    for c in range(1, width + 1):
        letter = get_column_letter(c)
        longest = max((len(str(cell.value)) for cell in ws[letter][2:] if cell.value is not None), default=8)
        ws.column_dimensions[letter].width = min(max(longest + 2, 10), 50)

    if not standalone:
        return wb
    src = wb.create_sheet("Original Text")
    src.column_dimensions["A"].width = 100
    src["A1"] = "Original transcription"
    src["A2"] = data["raw_text"]
    src["A4"] = "Notes"
    src["A5"] = data["notes"]
    src["A1"].font = src["A4"].font = Font(bold=True)
    for ref in ("A2", "A5"):
        src[ref].alignment = Alignment(wrap_text=True, vertical="top")
    return wb


@app.post("/excel")
def excel(data: dict):
    buf = io.BytesIO()
    build_workbook(data).save(buf)
    buf.seek(0)
    slug = re.sub(r"[^A-Za-z0-9]+", "_", data.get("doc_type") or "Scan").strip("_")[:40] or "Scan"
    name = f"{slug}_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{name}"'})
