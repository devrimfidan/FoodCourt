from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime, date
import json

root = Path(__file__).resolve().parent.parent
xlsx_path = root / "menu.xlsx"
json_path = root / "menu.json"

wb = load_workbook(filename=xlsx_path, read_only=True, data_only=True)
ws = wb["menu"]

headers = [cell.value for cell in ws[1]]
expected = ["Date", "Meal", "Menu_Item_TR", "Menu_Item_EN", "Dietary", "KCAL"]
if headers != expected:
    raise RuntimeError(f"Unexpected headers: {headers} != {expected}")

MEAL_MAP = {
    "KAHVALTI": "Breakfast",
    "ÖĞLE BÜFESİ": "Lunch",
    "AKŞAM BÜFESİ": "Dinner",
    "Breakfast": "Breakfast",
    "Lunch": "Lunch",
    "Dinner": "Dinner",
}

def map_meal(meal_value: str) -> str:
    if meal_value is None:
        return None
    return MEAL_MAP.get(meal_value, meal_value)

def detect_dietary(tr_name: str, en_name: str, provided: str = None) -> str:
    if provided and provided.strip():
        return provided.strip()
    text = " ".join([str(tr_name or ""), str(en_name or "")]).lower()
    if "vegan" in text:
        return "Vegan"
    if "vegetarian" in text or "vejetaryen" in text:
        return "Vegetarian"
    return None

out = []
for row in ws.iter_rows(min_row=2, values_only=True):
    raw_date, meal, tr, en, dietary, kcal = row
    if isinstance(raw_date, (datetime, date)):
        date_str = raw_date.strftime("%Y-%m-%d")
    else:
        date_str = str(raw_date)
    # Normalize kcal to float or None
    if kcal is None or (isinstance(kcal, str) and kcal.strip() == ""):
        kcal_val = None
    else:
        try:
            kcal_val = float(kcal)
        except Exception:
            kcal_val = None
    item = {
        "Date": date_str,
        "Meal": map_meal(str(meal) if meal is not None else None),
        "Menu_Item_TR": str(tr) if tr is not None else None,
        "Menu_Item_EN": str(en) if en is not None else None,
        "Dietary": detect_dietary(tr, en, str(dietary) if dietary is not None else None),
        "KCAL": kcal_val,
    }
    out.append(item)

json_text = json.dumps(out, ensure_ascii=False, indent=4)
json_path.write_text(json_text, encoding="utf-8")
print(f"Updated {json_path} with {len(out)} entries.")
