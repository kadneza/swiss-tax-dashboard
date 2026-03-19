"""
Convert ESTV Excel tax data to JSON for the Swiss Tax Dashboard.
Run: python3 convert.py
Output: data/tax_data.json
"""

import json
import openpyxl

EXCEL_PATH = "/Users/danielleibrock/Library/CloudStorage/OneDrive-Personal/Privat/Steuerunterlagen/Schweiz/2025/estv_2025_income_prot_total.xlsx"
OUTPUT_PATH = "data/tax_data.json"

wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
ws = wb["Export"]

rows = list(ws.iter_rows(values_only=True))

# Row 9 (index 8) is the header row
header = rows[8]
# Income levels start at column index 3
income_levels = [h for h in header[3:] if h is not None]

communes = {}
cantons_set = set()

for row in rows[9:]:
    if not row[0]:
        continue

    canton = row[0]
    bfs_id = row[1]
    name = row[2]

    if bfs_id is None:
        continue

    taxes = []
    rates = []
    for i, income in enumerate(income_levels):
        col_idx = 3 + i
        tax = row[col_idx] if col_idx < len(row) else None
        tax = tax if tax is not None else 0
        taxes.append(int(tax))
        rate = round((tax / income) * 100, 4) if income > 0 and tax > 0 else 0.0
        rates.append(rate)

    communes[str(bfs_id)] = {
        "canton": canton,
        "name": name,
        "taxes": taxes,
        "rates": rates,
    }
    cantons_set.add(canton)

output = {
    "metadata": {
        "year": 2025,
        "profile": "Unmarried, no children, Protestant",
        "source": "ESTV (Swiss Federal Tax Administration)",
        "income_levels": income_levels,
    },
    "communes": communes,
}

with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
    json.dump(output, f, ensure_ascii=False, separators=(",", ":"))

print(f"Done. {len(communes)} communes, {len(cantons_set)} cantons.")
print(f"Income levels: {income_levels}")
print(f"Output: {OUTPUT_PATH}")
print(f"File size: {len(json.dumps(output, ensure_ascii=False))/ 1024:.1f} KB")
