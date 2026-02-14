from pathlib import Path
from datetime import date, timedelta
import csv
import json
from openpyxl import load_workbook

root = Path(__file__).resolve().parent.parent
xlsx_path = root / "menu.xlsx"
csv_path = root / "menu.csv"
json_path = root / "menu.json"

# Load entries from XLSX (authoritative for available rows)
wb = load_workbook(filename=xlsx_path, read_only=True, data_only=True)
ws = wb["menu"]
headers = [cell.value for cell in ws[1]]
expected = ["Date", "Meal", "Menu_Item_TR", "Menu_Item_EN", "Dietary", "KCAL"]
if headers != expected:
    raise RuntimeError(f"Unexpected headers: {headers} != {expected}")

# Translations and meal mapping
TRANSLATIONS = {
    # Breakfast
    "Haşlanmış Yumurta": "Boiled Eggs",
    "Omlet": "Omelet",
    "Kaşarlı Omlet": "Cheese Omelet",
    "Sebzeli Omlet": "Vegetable Omelet",
    "Menemen": "Menemen",
    "Yumurtasız Menemen": "Vegan Menemen",
    "Sosis": "Sausages",
    "Peynirli Su Böreği": "Su Böreği with Cheese",
    "Poğaça": "Poğaça",
    "Pogaça": "Poğaça",
    "Simit": "Simit",
    "Çikolatalı Kruvasan": "Chocolate Croissant",
    "Granola": "Granola",
    "Yulaf Ezmesi": "Oatmeal",
    "Patatesli Rulo Börek": "Potato Roll Börek",
    "Biber Kızartması": "Fried Peppers",

    # Soups
    "Domates Çorba": "Tomato Soup",
    "Domates Çorbası": "Tomato Soup",
    "Ezogelin Çorbası": "Ezogelin Soup",
    "Ezogelin Çorba": "Ezogelin Soup",
    "Tel Şehriye Çorbası": "Vermicelli Soup",
    "Tarhana Çorba": "Tarhana Soup",
    "Tarhana Çorbası": "Tarhana Soup",
    "Mercimek Çorba": "Lentil Soup",
    "Mercimek Çorbası": "Lentil Soup",
    "Düğün Çorba": "Wedding Soup",
    "Düğün Çorbası": "Wedding Soup",

    # Lunch/Dinner mains
    "Izgara Köfte/Patates": "Grilled Meatballs and Potato",
    "Piliç Beğendi": "Chicken with Eggplant Puree",
    "Orman Kebabı": "Forest Kebab",
    "Piliç Tandır": "Roasted Chicken",
    "Et Döner/Patates": "Beef Döner and Potato",
    "Çıtır Piliç/Parmak Patates": "Crispy Chicken and French Fries",
    "Etli Elbasan Tava": "Elbasan Pan with Meat",
    "Soya Soslu Susamlı Piliç But": "Chicken Drumstick with Soy and Sesame",
    "Hasanpaşa Köfte": "Hasanpaşa Meatballs",
    "Köri Soslu Tavuk Sote": "Chicken Saute with Curry Sauce",
    "Sebzeli Kebap": "Vegetable Kebab",
    "Piliç Baget": "Chicken Drumsticks",
    "Püreli Et Sote": "Meat Saute with Puree",
    "Piliç Kavurma": "Chicken Kavurma",
    "Ekşili Köfte": "Meatballs in Sour Sauce",
    "Kremalı Mantarlı Piliç Izgara": "Grilled Chicken with Creamy Mushroom",
    "Tas Kebabı": "Tas Kebab",
    "Piliç Emense": "Chicken Emince",
    "Çoban Kavurma": "Shepherd's Saute",
    "Piliç Roti": "Rotisserie Chicken",
    "Köri Soslu Piliç": "Curry Chicken",
    "Macar Gulaş": "Hungarian Goulash",

    # Sides & vegetable dishes
    "Yeşil Mercimek Yemeği": "Green Lentil Dish",
    "Patates Musakka": "Potato Musakka",
    "Barbunya Yemeği": "Borlotti Bean Dish",
    "Domatesli Brokoli": "Broccoli with Tomato",
    "Nohut Yemeği": "Chickpea Dish",
    "Ispanak Yemeği": "Spinach Dish",
    "Kuru Fasulye": "Beans Stew",
    "Mantar Sote": "Mushroom Saute",
    "Börülce Yemeği": "Black Eyed Pea Dish",
    "Taze Fasulye Yemeği": "Green Bean Dish",
    "Yeşil Mercimek": "Green Lentil",
    "Bezelye Yemeği": "Pea Dish",
    "Karnabahar Yemeği": "Cauliflower Dish",
    "Patates Yemeği": "Potato Dish",
    "Mevsim Türlü": "Seasonal Mixed Vegetable Stew",
    "Kabak Kalye": "Zucchini Stew",
    "Sebze Sote": "Vegetable Saute",

    # Rice/Pasta
    "Erişte Makarna": "Noodle",
    "Mısırlı Pilav": "Rice with Corn",
    "Bulgur Pilavı": "Cracked Wheat Pilaf",
    "Burgu Makarna": "Pasta (Fusilli)",
    "Pirinç Pilavı": "Rice Pilaf",
    "Sebzeli Burgu Makarna": "Fusilli with Vegetables",
    "Meyhane Pilavı": "Meyhane Pilaf",
    "Penne Makarna": "Penne Pasta",
    "Ankara Pilavı": "Ankara Pilaf",
    "Melek Pilavı": "Melek Pilaf",

    # Cold/olive oil dishes
    "Zy.Yoğurtlu Köz Biber": "Roasted Peppers with Yogurt and Olive Oil",
    "Zy.Ispanak": "Spinach with Olive Oil",
    "Zy.Ratatü Sebze": "Ratatouille with Olive Oil",
    "Zy. Havuç Kalye": "Carrot with Olive Oil",
    "Zy.İmam Bayıldı": "Imam Bayildi (Olive Oil Eggplant)",
    "Zy.Amerikan Salatası": "American Salad",
    "Zy.Hardallı Patates Salatası": "Mustard Potato Salad",
    "Zy.Humus": "Hummus",
    "Zy.Havuç Tarator": "Carrot Tarator",
    "Zy.Karışık Kızartma": "Mixed Fried Vegetables with Olive Oil",
    "Zy.Köz Biberli Mısır Salata": "Corn Salad with Roasted Peppers and Olive Oil",

    # Desserts
    "Muzlu Puding": "Milky Dessert with Banana Sauce",
    "Ceviz Tatlısı": "Walnut Dessert",
    "Supangle": "Chocolate Dessert",
    "Kelmapaşa": "Kemalpaşa Dessert",
    "Kemalpaşa": "Kemalpaşa Dessert",
    "Sütlü Revani": "Milky Revani",
    "Keşkül": "Keskul",
    "Şekerpare": "Sekerpare",
    "Çilekli Puding": "Strawberry Pudding",
    "Kabak Tatlısı": "Pumpkin Dessert",
    "Çikolatalı Şarlot": "Chocolate Charlotte",
    "Meyveli Muhallebi": "Fruit Custard",
}

def translate(tr_name: str) -> str:
    if tr_name is None:
        return None
    return TRANSLATIONS.get(tr_name, tr_name)

MEAL_MAP = {
    # Turkish → English simple names
    "KAHVALTI": "Breakfast",
    "ÖĞLE BÜFESİ": "Lunch",
    "AKŞAM BÜFESİ": "Dinner",
    # Sometimes sources may already be in English or mixed
    "Breakfast": "Breakfast",
    "Lunch": "Lunch",
    "Dinner": "Dinner",
}

def map_meal(meal_value: str) -> str:
    if meal_value is None:
        return None
    return MEAL_MAP.get(meal_value, meal_value)

def detect_dietary(tr_name: str, en_name: str, provided: str = None) -> str:
    # Respect provided dietary if already present
    if provided and provided.strip():
        return provided.strip()
    text = " ".join([str(tr_name or ""), str(en_name or "")]).lower()
    if "vegan" in text:
        return "Vegan"
    if "vegetarian" in text or "vejetaryen" in text:
        return "Vegetarian"
    return None

xlsx_entries = []
for row in ws.iter_rows(min_row=2, values_only=True):
    d, meal, tr, en, dietary, kcal = row
    # Normalize date to string
    if hasattr(d, "strftime"):
        d_str = d.strftime("%Y-%m-%d")
    else:
        d_str = str(d)
    kcal_val = None
    if kcal is not None and str(kcal).strip() != "":
        try:
            kcal_val = float(kcal)
        except Exception:
            kcal_val = None
    xlsx_entries.append({
        "Date": d_str,
        "Meal": map_meal(str(meal) if meal is not None else None),
        "Menu_Item_TR": str(tr) if tr is not None else None,
        "Menu_Item_EN": str(en) if en is not None else str(tr) if tr is not None else None,
        "Dietary": detect_dietary(tr, en, str(dietary) if dietary is not None else None),
        "KCAL": kcal_val,
    })

# Parse CSV rows as daily structure
csv_days = []
with csv_path.open("r", encoding="utf-8") as f:
    reader = csv.DictReader(f)
    for row in reader:
        csv_days.append(row)

# Build a dict for quick lookup of XLSX dates to skip/merge
xlsx_dates = {e["Date"] for e in xlsx_entries}

# (definitions moved above)
TRANSLATIONS = {
    # Breakfast
    "Haşlanmış Yumurta": "Boiled Eggs",
    "Omlet": "Omelet",
    "Kaşarlı Omlet": "Cheese Omelet",
    "Sebzeli Omlet": "Vegetable Omelet",
    "Menemen": "Menemen",
    "Yumurtasız Menemen": "Vegan Menemen",
    "Sosis": "Sausages",
    "Peynirli Su Böreği": "Su Böreği with Cheese",
    "Poğaça": "Poğaça",
    "Pogaça": "Poğaça",
    "Simit": "Simit",
    "Çikolatalı Kruvasan": "Chocolate Croissant",
    "Granola": "Granola",
    "Yulaf Ezmesi": "Oatmeal",
    "Patatesli Rulo Börek": "Potato Roll Börek",
    "Biber Kızartması": "Fried Peppers",

    # Soups
    "Domates Çorba": "Tomato Soup",
    "Domates Çorbası": "Tomato Soup",
    "Ezogelin Çorbası": "Ezogelin Soup",
    "Ezogelin Çorba": "Ezogelin Soup",
    "Tel Şehriye Çorbası": "Vermicelli Soup",
    "Tarhana Çorba": "Tarhana Soup",
    "Tarhana Çorbası": "Tarhana Soup",
    "Mercimek Çorba": "Lentil Soup",
    "Mercimek Çorbası": "Lentil Soup",
    "Düğün Çorba": "Wedding Soup",
    "Düğün Çorbası": "Wedding Soup",

    # Lunch/Dinner mains
    "Izgara Köfte/Patates": "Grilled Meatballs and Potato",
    "Piliç Beğendi": "Chicken with Eggplant Puree",
    "Orman Kebabı": "Forest Kebab",
    "Piliç Tandır": "Roasted Chicken",
    "Et Döner/Patates": "Beef Döner and Potato",
    "Çıtır Piliç/Parmak Patates": "Crispy Chicken and French Fries",
    "Etli Elbasan Tava": "Elbasan Pan with Meat",
    "Soya Soslu Susamlı Piliç But": "Chicken Drumstick with Soy and Sesame",
    "Hasanpaşa Köfte": "Hasanpaşa Meatballs",
    "Köri Soslu Tavuk Sote": "Chicken Saute with Curry Sauce",
    "Sebzeli Kebap": "Vegetable Kebab",
    "Piliç Baget": "Chicken Drumsticks",
    "Püreli Et Sote": "Meat Saute with Puree",
    "Piliç Kavurma": "Chicken Kavurma",
    "Ekşili Köfte": "Meatballs in Sour Sauce",
    "Kremalı Mantarlı Piliç Izgara": "Grilled Chicken with Creamy Mushroom",
    "Tas Kebabı": "Tas Kebab",
    "Piliç Emense": "Chicken Emince",
    "Çoban Kavurma": "Shepherd's Saute",
    "Piliç Roti": "Rotisserie Chicken",
    "Köri Soslu Piliç": "Curry Chicken",
    "Macar Gulaş": "Hungarian Goulash",

    # Sides & vegetable dishes
    "Yeşil Mercimek Yemeği": "Green Lentil Dish",
    "Patates Musakka": "Potato Musakka",
    "Barbunya Yemeği": "Borlotti Bean Dish",
    "Domatesli Brokoli": "Broccoli with Tomato",
    "Nohut Yemeği": "Chickpea Dish",
    "Ispanak Yemeği": "Spinach Dish",
    "Kuru Fasulye": "Beans Stew",
    "Mantar Sote": "Mushroom Saute",
    "Börülce Yemeği": "Black Eyed Pea Dish",
    "Taze Fasulye Yemeği": "Green Bean Dish",
    "Yeşil Mercimek": "Green Lentil",
    "Bezelye Yemeği": "Pea Dish",
    "Karnabahar Yemeği": "Cauliflower Dish",
    "Patates Yemeği": "Potato Dish",
    "Mevsim Türlü": "Seasonal Mixed Vegetable Stew",
    "Kabak Kalye": "Zucchini Stew",
    "Sebze Sote": "Vegetable Saute",

    # Rice/Pasta
    "Erişte Makarna": "Noodle",
    "Mısırlı Pilav": "Rice with Corn",
    "Bulgur Pilavı": "Cracked Wheat Pilaf",
    "Burgu Makarna": "Pasta (Fusilli)",
    "Pirinç Pilavı": "Rice Pilaf",
    "Sebzeli Burgu Makarna": "Fusilli with Vegetables",
    "Meyhane Pilavı": "Meyhane Pilaf",
    "Penne Makarna": "Penne Pasta",
    "Ankara Pilavı": "Ankara Pilaf",
    "Melek Pilavı": "Melek Pilaf",

    # Cold/olive oil dishes
    "Zy.Yoğurtlu Köz Biber": "Roasted Peppers with Yogurt and Olive Oil",
    "Zy.Ispanak": "Spinach with Olive Oil",
    "Zy.Ratatü Sebze": "Ratatouille with Olive Oil",
    "Zy. Havuç Kalye": "Carrot with Olive Oil",
    "Zy.İmam Bayıldı": "Imam Bayildi (Olive Oil Eggplant)",
    "Zy.Amerikan Salatası": "American Salad",
    "Zy.Hardallı Patates Salatası": "Mustard Potato Salad",
    "Zy.Humus": "Hummus",
    "Zy.Havuç Tarator": "Carrot Tarator",
    "Zy.Karışık Kızartma": "Mixed Fried Vegetables with Olive Oil",
    "Zy.Köz Biberli Mısır Salata": "Corn Salad with Roasted Peppers and Olive Oil",

    # Desserts
    "Muzlu Puding": "Milky Dessert with Banana Sauce",
    "Ceviz Tatlısı": "Walnut Dessert",
    "Supangle": "Chocolate Dessert",
    "Kelmapaşa": "Kemalpaşa Dessert",
    "Kemalpaşa": "Kemalpaşa Dessert",
    "Sütlü Revani": "Milky Revani",
    "Keşkül": "Keskul",
    "Şekerpare": "Sekerpare",
    "Çilekli Puding": "Strawberry Pudding",
    "Kabak Tatlısı": "Pumpkin Dessert",
    "Çikolatalı Şarlot": "Chocolate Charlotte",
    "Meyveli Muhallebi": "Fruit Custard",
}

def translate(tr_name: str) -> str:
    if tr_name is None:
        return None
    return TRANSLATIONS.get(tr_name, tr_name)

MEAL_MAP = {
    # Turkish → English simple names
    "KAHVALTI": "Breakfast",
    "ÖĞLE BÜFESİ": "Lunch",
    "AKŞAM BÜFESİ": "Dinner",
    # Sometimes sources may already be in English or mixed
    "Breakfast": "Breakfast",
    "Lunch": "Lunch",
    "Dinner": "Dinner",
}

def map_meal(meal_value: str) -> str:
    if meal_value is None:
        return None
    return MEAL_MAP.get(meal_value, meal_value)

def add_item(out, d_str, meal, tr, kcal):
    out.append({
        "Date": d_str,
        "Meal": map_meal(meal),
        "Menu_Item_TR": tr,
        "Menu_Item_EN": translate(tr),
        "Dietary": detect_dietary(tr, translate(tr), None),
        "KCAL": (float(kcal) if (kcal is not None and str(kcal).strip() != "") else None)
    })

# Generate full month Jan 2026
start = date(2026, 1, 1)
end = date(2026, 1, 31)

out = []
# First incorporate xlsx entries (authoritative)
out.extend(xlsx_entries)

# Build sequence for days available in CSV beyond those in XLSX
csv_by_date = {r["date"]: r for r in csv_days}

# Determine pattern days to repeat: use CSV dates not in XLSX, sorted
pattern_dates = sorted([d for d in csv_by_date.keys() if d not in xlsx_dates])
# If there are no pattern dates, use all csv dates
if not pattern_dates:
    pattern_dates = sorted(csv_by_date.keys())

# Iterate calendar days
current = start
pattern_index = 0
while current <= end:
    d_str = current.strftime("%Y-%m-%d")
    if d_str in xlsx_dates:
        # already present via xlsx
        current += timedelta(days=1)
        continue
    # If CSV has exact row for this date, use it; else repeat from pattern
    row = csv_by_date.get(d_str)
    if row is None:
        if not pattern_dates:
            current += timedelta(days=1)
            continue
        row = csv_by_date[pattern_dates[pattern_index % len(pattern_dates)]]
        # Keep the date as current day
    # Map breakfast items
    for i in range(1, 7):
        tr = row.get(f"breakfast_{i}")
        if tr and tr.strip() != "":
            add_item(out, d_str, "Breakfast", tr.strip(), None)
    # Lunch items
    lunch_fields = [
        ("lunch_soup", "Lunch", "lunch_soup_cal"),
        ("lunch_main", "Lunch", "lunch_main_cal"),
        ("lunch_side", "Lunch", "lunch_side_cal"),
        ("lunch_rice", "Lunch", "lunch_rice_cal"),
        ("lunch_cold", "Lunch", "lunch_cold_cal"),
        ("lunch_dessert", "Lunch", "lunch_dessert_cal"),
    ]
    for field, meal_name, cal_field in lunch_fields:
        tr = row.get(field)
        kcal = row.get(cal_field)
        if tr and tr.strip() != "":
            add_item(out, d_str, meal_name, tr.strip(), kcal)
    # Dinner items
    dinner_fields = [
        ("dinner_main", "Dinner", "dinner_main_cal"),
        ("dinner_side", "Dinner", "dinner_side_cal"),
    ]
    for field, meal_name, cal_field in dinner_fields:
        tr = row.get(field)
        kcal = row.get(cal_field)
        if tr and tr.strip() != "":
            add_item(out, d_str, meal_name, tr.strip(), kcal)

    pattern_index += 1
    current += timedelta(days=1)

# Sort output by date then meal for deterministic order
out.sort(key=lambda e: (e["Date"], e["Meal"]))

json_text = json.dumps(out, ensure_ascii=False, indent=4)
json_path.write_text(json_text, encoding="utf-8")
print(f"Updated {json_path} with {len(out)} entries spanning {start} to {end}.")
