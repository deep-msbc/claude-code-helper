# Scan2Excel — photo of handwritten notes → Excel (POC)

```bash
cd scan2excel
pip install -r requirements.txt
cp .env.example .env          # add ANTHROPIC_API_KEY and/or XAI_API_KEY
python test_excel.py          # should print OK
uvicorn app:app --host 0.0.0.0 --port 8000
```

- Laptop: http://localhost:8000
- Phone (same Wi-Fi): http://<laptop-ip>:8000 (find the IP with `ipconfig`). If it won't load, allow port 8000 in Windows Firewall.

## Demo kit (`samples/`)
| Image | Paper type | What it tests |
|---|---|---|
| `demo1_inspection_gujarati_digits.jpg` | Inspection / Readings | Gujarati digits in table, date, sketch with dimensions |
| `demo2_site_visit_hindi_mix.jpg` | Site Visit / Sales | Hindi + English, Hindi digits, Indian number format (3,85,000) |
| `demo3_material_inward.jpg` | Material / Machine | Printed form + handwriting, serials, note to put in Remarks |
| `web_*.jpg/png` | Not sure (Auto) | Real handwriting from Wikimedia Commons (`CREDITS.txt`) |

`samples/ATS_Demo_Template.xlsx` has a "How to Demo" sheet, the expected answer for each demo image, and blank templates. Columns match the app output exactly.
Regenerate it with `python samples/make_template.py`.

Flow: take a photo, pick the paper type, convert, fix any yellow cells, then download the .xlsx.
Engines: Claude (default) or Grok, switched with the toggle on the page. Each scan costs a few cents.
