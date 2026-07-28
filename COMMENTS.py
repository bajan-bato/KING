#!/usr/bin/env python3
"""
Merge dates from multiple Excel files into a copy of the main Excel file.
Dates are appended (with newline) if different.
Comments are ignored (not modified).
Outputs three files:
  - main_updated.xlsx (main with merged dates)
  - commented_rows.xlsx (only rows with existing comments, with wrapped text)
  - date_additions.xlsx (rows where a new date was added)
"""

import os
import re
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from collections import defaultdict

# ========== CONFIGURATION ==========
MAIN_EXCEL = "in/CARNET_G1_G2_plan_v0.29.xlsx"
SOURCE_DIR = "in"
OUTPUT_DIR = "out"

OUTPUT_MAIN = "CARNET_G1_G2_plan_v0.30.xlsx"
OUTPUT_COMMENTED = "commented_rows.xlsx"
OUTPUT_ADDITIONS = "date_additions.xlsx"

SHEETS = ["G1_ planiranje", "G2_ planiranje"]

# Column indices (0‑based)
COL_EL = 2
COL_ID = 3
COL_DATE = 5
COL_TIP = 6
COL_USTANOVA = 7
COL_ADRESA = 9
COL_KOMENTAR = 4
COL_KOMENTAR_STUD = 19
# ===================================

def extract_name_from_filename(filename):
    base = os.path.basename(filename)
    base = os.path.splitext(base)[0]
    parts = base.split('_')
    return parts[-1] if parts else "nepoznato"

def build_row_key(row):
    el = str(row[COL_EL]).strip() if not pd.isna(row[COL_EL]) else ''
    id_val = str(row[COL_ID]).strip() if not pd.isna(row[COL_ID]) else ''
    return (el, id_val)

def load_main_workbook():
    if not os.path.exists(MAIN_EXCEL):
        raise FileNotFoundError(f"Main Excel not found: {MAIN_EXCEL}")
    return load_workbook(MAIN_EXCEL)

def build_main_lookup(ws):
    lookup = {}
    for row_idx in range(1, ws.max_row + 1):
        el_cell = ws.cell(row=row_idx, column=COL_EL+1)
        id_cell = ws.cell(row=row_idx, column=COL_ID+1)
        el = str(el_cell.value).strip() if el_cell.value else ''
        id_val = str(id_cell.value).strip() if id_cell.value else ''
        if el and id_val:
            lookup[(el, id_val)] = row_idx
    return lookup

def process_other_file(file_path, main_wb, source_name, additions_list):
    print(f"Processing: {os.path.basename(file_path)}")
    for sheet_name in SHEETS:
        if sheet_name not in main_wb.sheetnames:
            continue
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=None, dtype=str)
        except Exception as e:
            print(f"  Warning: Could not read {sheet_name}: {e}")
            continue
        if df.empty:
            continue

        main_ws = main_wb[sheet_name]
        lookup = build_main_lookup(main_ws)

        for idx, row in df.iterrows():
            el, id_val = build_row_key(row)
            if not el or not id_val:
                continue
            key = (el, id_val)
            if key not in lookup:
                continue
            main_row = lookup[key]

            # ---- Dates (append with newline if different) ----
            date_val = row[COL_DATE] if len(row) > COL_DATE and pd.notna(row[COL_DATE]) else ''
            if date_val:
                main_cell = main_ws.cell(row=main_row, column=COL_DATE+1)
                existing = main_cell.value
                new_date = str(date_val).strip()

                if not existing:
                    # First date: just set it
                    main_cell.value = new_date
                    # Record as addition (from empty to new)
                    additions_list.append({
                        'Sheet': sheet_name,
                        'ELO': el,
                        'ID': id_val,
                        'Existing date': '',
                        'Added date': new_date,
                        'Source file': source_name
                    })
                else:
                    existing_str = str(existing).strip()
                    existing_dates = [d.strip() for d in existing_str.split('\n') if d.strip()]
                    if new_date not in existing_dates:
                        # Append new date
                        main_cell.value = existing_str + "\n" + new_date
                        additions_list.append({
                            'Sheet': sheet_name,
                            'ELO': el,
                            'ID': id_val,
                            'Existing date': existing_str,
                            'Added date': new_date,
                            'Source file': source_name
                        })

            # ---- Comments are IGNORED (not modified) ----

def generate_commented_excel(main_wb, output_path):
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        for sheet_name in SHEETS:
            if sheet_name not in main_wb.sheetnames:
                continue
            ws = main_wb[sheet_name]
            data = []
            for row_idx in range(1, ws.max_row + 1):
                el = ws.cell(row=row_idx, column=COL_EL+1).value or ''
                id_val = ws.cell(row=row_idx, column=COL_ID+1).value or ''
                tip = ws.cell(row=row_idx, column=COL_TIP+1).value or ''
                ustanova = ws.cell(row=row_idx, column=COL_USTANOVA+1).value or ''
                adresa = ws.cell(row=row_idx, column=COL_ADRESA+1).value or ''
                komentar = ws.cell(row=row_idx, column=COL_KOMENTAR+1).value or ''
                komentar_stud = ws.cell(row=row_idx, column=COL_KOMENTAR_STUD+1).value or ''
                if str(komentar).strip() or str(komentar_stud).strip():
                    data.append({
                        'ELO': el,
                        'ID': id_val,
                        'Tip opreme': tip,
                        'Ustanova': ustanova,
                        'Adresa isporuke': adresa,
                        'Komentar': komentar,
                        'Komentar studenata': komentar_stud
                    })
            if data:
                df = pd.DataFrame(data)
                df.to_excel(writer, sheet_name=sheet_name, index=False)
                workbook = writer.book
                worksheet = workbook[sheet_name]
                # Enable wrap text for all text columns (1-7)
                for col_idx in range(1, 8):
                    for row in range(2, worksheet.max_row + 1):
                        cell = worksheet.cell(row=row, column=col_idx)
                        if cell.value:
                            cell.alignment = Alignment(wrap_text=True, vertical='top')
                # Auto row height
                for row in range(2, worksheet.max_row + 1):
                    worksheet.row_dimensions[row].height = None
                # Auto-width
                for col_idx in range(1, len(df.columns) + 1):
                    max_len = len(df.columns[col_idx-1])
                    col_letter = get_column_letter(col_idx)
                    for row in range(2, worksheet.max_row + 1):
                        val = worksheet.cell(row=row, column=col_idx).value
                        if val:
                            lines = str(val).split('\n')
                            max_line = max(len(l) for l in lines) if lines else 0
                            max_len = max(max_len, max_line)
                    worksheet.column_dimensions[col_letter].width = min(max_len + 2, 60)
    print(f"Commented rows saved to {output_path} (wrapped text enabled)")

def generate_additions_report(additions_list, output_path):
    if not additions_list:
        print("No date additions were made.")
        # Optionally, we could still create an empty file or skip.
        return
    df = pd.DataFrame(additions_list)
    # Reorder columns for clarity
    columns = ['Sheet', 'ELO', 'ID', 'Existing date', 'Added date', 'Source file']
    df = df[columns]
    df.to_excel(output_path, index=False)
    print(f"Date additions report saved to {output_path} ({len(additions_list)} additions)")

def main():
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # Find all matching Excel files
    pattern = re.compile(r'CARNET_G1_G2_plan_v.*\.xlsx$', re.IGNORECASE)
    all_files = [os.path.join(SOURCE_DIR, f) for f in os.listdir(SOURCE_DIR) if pattern.match(f)]
    print(f"Found {len(all_files)} matching Excel files.")

    main_wb = load_main_workbook()
    additions_list = []  # will store dicts for each addition

    for file_path in all_files:
        if os.path.samefile(file_path, MAIN_EXCEL):
            continue
        source_name = extract_name_from_filename(file_path)
        process_other_file(file_path, main_wb, source_name, additions_list)

    # Save updated main workbook
    main_output_path = os.path.join(OUTPUT_DIR, OUTPUT_MAIN)
    main_wb.save(main_output_path)
    print(f"Updated main Excel saved to {main_output_path}")

    # Generate commented rows Excel (unchanged, only existing comments)
    commented_path = os.path.join(OUTPUT_DIR, OUTPUT_COMMENTED)
    generate_commented_excel(main_wb, commented_path)

    # Generate additions report
    additions_path = os.path.join(OUTPUT_DIR, OUTPUT_ADDITIONS)
    generate_additions_report(additions_list, additions_path)

    print("Done.")

if __name__ == "__main__":
    main()