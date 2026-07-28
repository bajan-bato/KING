#!/usr/bin/env python3
"""
Clean dates in column F (Excel) – remove time part (00:00:00) from all sheets.
Processes all .xlsx files from 'in/' and saves cleaned versions to 'out/'.
"""

import re
from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime

# ========== CONFIG ==========
INPUT_DIR = Path("in")
OUTPUT_DIR = Path("out")
COLUMN = 'F'          # stupac koji se čisti
# ============================

def clean_date_value(value):
    """Uklanja vrijeme iz datuma, ostavlja samo datum."""
    if value is None:
        return None

    # Ako je datetime objekt (npr. 2026-06-30 00:00:00)
    if isinstance(value, datetime):
        return value.date()   # vraća samo datum

    # Ako je string, pokušaj ukloniti vremenski dio na kraju
    if isinstance(value, str):
        # Ukloni ' 00:00:00', ' 0:00:00', ' 12:30:45' itd.
        cleaned = re.sub(r'\s+\d{1,2}:\d{2}:\d{2}$', '', value.strip())
        # Ako nakon uklanjanja ostane prazno, vrati None
        if cleaned == '':
            return None
        return cleaned

    # Za ostale tipove (broj, bool, ...) – ne mijenjamo
    return value

def process_file(filepath):
    print(f"📄 Processing: {filepath.name}")
    wb = load_workbook(filepath, data_only=True)  # data_only=True čita stvarne vrijednosti

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        modified = False
        for row in range(1, ws.max_row + 1):
            cell = ws[f'{COLUMN}{row}']
            original = cell.value
            if original is None:
                continue
            cleaned = clean_date_value(original)
            if cleaned != original:
                cell.value = cleaned
                modified = True
                print(f"  Sheet '{sheet_name}' row {row}: '{original}' → '{cleaned}'")
        if not modified:
            print(f"  Sheet '{sheet_name}': no changes.")

    # Spremi u output mapu
    output_path = OUTPUT_DIR / filepath.name
    wb.save(output_path)
    print(f"✅ Saved to {output_path}\n")

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    files = list(INPUT_DIR.glob("*.xlsx"))
    if not files:
        print("❌ No Excel files found in 'in/'")
        return

    print(f"🔍 Found {len(files)} Excel file(s).\n")
    for f in files:
        process_file(f)

    print("🎉 All done!")

if __name__ == "__main__":
    main()