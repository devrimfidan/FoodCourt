from openpyxl import load_workbook
from pathlib import Path
import json
from datetime import datetime, date

xlsx_path = Path(__file__).resolve().parent.parent / "menu.xlsx"
wb = load_workbook(filename=xlsx_path, read_only=True, data_only=True)

info = {"sheets": []}
for ws in wb.worksheets:
    headers = []
    # Read first row as headers
    for cell in ws[1]:
        headers.append(cell.value)
    # Sample first 3 rows after header
    samples = []
    for row in ws.iter_rows(min_row=2, max_row=4, values_only=True):
        normalized = []
        for v in row:
            if isinstance(v, (datetime, date)):
                normalized.append(v.strftime("%Y-%m-%d"))
            else:
                normalized.append(v)
        samples.append(normalized)
    info["sheets"].append({
        "title": ws.title,
        "headers": headers,
        "sample_rows": samples,
        "max_row": ws.max_row,
        "max_column": ws.max_column,
    })

print(json.dumps(info, ensure_ascii=False, indent=2))
