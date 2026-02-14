# FoodCourt Menu Data Generation

This workspace contains scripts to generate a full-month `menu.json` from available sources.

## Sources
- `menu.xlsx`: authoritative entries (TR + EN) for early January.
- `menu.csv`: structured daily items (TR and calories) for Jan 1–11.

## Scripts
- `scripts/update_menu_json_from_xlsx.py`: writes `menu.json` directly from `menu.xlsx`.
- `scripts/generate_full_month_from_sources.py`: combines `menu.xlsx` and `menu.csv` and repeats the CSV pattern to fill Jan 12–31.

## Usage
Run in the configured virtualenv:

```bash
/Users/eminfidan/Documents/FoodCourt/.venv/bin/python /Users/eminfidan/Documents/FoodCourt/scripts/update_menu_json_from_xlsx.py
/Users/eminfidan/Documents/FoodCourt/.venv/bin/python /Users/eminfidan/Documents/FoodCourt/scripts/generate_full_month_from_sources.py
```

The second script updates `menu.json` with entries for all days in January 2026.

## Notes
- `Menu_Item_EN` falls back to the TR name when English is not available.
- `Dietary` remains `null` unless provided in sources.
- Calories are captured where present; otherwise `null`.
