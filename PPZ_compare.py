#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import shutil
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import Workbook

# ============================================================
# KONFIGURACIJA
# ============================================================
IN_DIR = Path("in")
OUT_DIR = Path("out")
ORIGINAL_EXCEL = "CARNET_G1_G2_plan_v0.28.xlsx"
MODIFIED_EXCEL = "CARNET_G1_G2_plan_v0.28_Magdalena.xlsx"
OUTPUT_UPDATED = "CARNET_G1_G2_plan_v0.28.xlsx"
OUTPUT_DIFF = "differences_report.xlsx"

SHEETS = ["G1_ planiranje", "G2_ planiranje"]

# Stupci (1‑indeksirani za openpyxl)
COL_EL = 3      # C
COL_ID = 4      # D
COL_PPZ = 2     # B
COL_KOMENTAR = 5  # E
COL_DATUM = 6   # F
# ============================================================

def normalize(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def build_lookup(ws):
    """Vraća rječnik: (el, id) -> row index (1‑based)."""
    lookup = {}
    for row in range(2, ws.max_row + 1):
        el = normalize(ws.cell(row=row, column=COL_EL).value)
        id_val = normalize(ws.cell(row=row, column=COL_ID).value)
        if not el or not id_val:
            continue
        lookup[(el, id_val)] = row
    return lookup

def get_cell_value(ws, row, col):
    return normalize(ws.cell(row=row, column=col).value)

def set_cell_value(ws, row, col, value):
    ws.cell(row=row, column=col, value=value)

def append_comment(existing, new):
    if not existing:
        return new
    if new in existing:
        return existing  # avoid duplicate
    return existing + "\n" + new

def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    original_path = IN_DIR / ORIGINAL_EXCEL
    modified_path = IN_DIR / MODIFIED_EXCEL
    if not original_path.exists():
        print(f"Original file not found: {original_path}")
        return
    if not modified_path.exists():
        print(f"Modified file not found: {modified_path}")
        return

    # 1. Kopiraj original u output (sačuvat ćemo formatiranje)
    output_path = OUT_DIR / OUTPUT_UPDATED
    shutil.copy2(original_path, output_path)

    # Učitaj radnu knjigu
    wb_orig = load_workbook(output_path)
    wb_mod = load_workbook(modified_path)

    # Pripremi report
    report_rows = []

    for sheet_name in SHEETS:
        if sheet_name not in wb_orig.sheetnames or sheet_name not in wb_mod.sheetnames:
            print(f"Sheet {sheet_name} nije pronađen u obje datoteke, preskačem.")
            continue

        ws_orig = wb_orig[sheet_name]
        ws_mod = wb_mod[sheet_name]

        # Izgradi lookup za original i modified
        lookup_orig = build_lookup(ws_orig)
        lookup_mod = build_lookup(ws_mod)

        # Prođi kroz sve retke u originalu
        for (el, id_val), row_orig in lookup_orig.items():
            if (el, id_val) not in lookup_mod:
                continue  # redak ne postoji u modified, preskoči
            row_mod = lookup_mod[(el, id_val)]

            # Usporedi PPZ
            ppz_orig = get_cell_value(ws_orig, row_orig, COL_PPZ)
            ppz_mod = get_cell_value(ws_mod, row_mod, COL_PPZ)
            if ppz_orig != ppz_mod:
                # Zabilježi razliku
                report_rows.append({
                    "Sheet": sheet_name,
                    "EL": el,
                    "ID": id_val,
                    "Column": "PPZ",
                    "Original": ppz_orig,
                    "Modified": ppz_mod
                })
                # Prepiši PPZ iz modified u original
                set_cell_value(ws_orig, row_orig, COL_PPZ, ppz_mod)

            # Usporedi Datum isporuke
            datum_orig = get_cell_value(ws_orig, row_orig, COL_DATUM)
            datum_mod = get_cell_value(ws_mod, row_mod, COL_DATUM)
            if datum_orig != datum_mod:
                report_rows.append({
                    "Sheet": sheet_name,
                    "EL": el,
                    "ID": id_val,
                    "Column": "Datum isporuke",
                    "Original": datum_orig,
                    "Modified": datum_mod
                })
                # Ne prepisujemo datum, samo bilježimo razliku

            # Usporedi Komentar
            kom_orig = get_cell_value(ws_orig, row_orig, COL_KOMENTAR)
            kom_mod = get_cell_value(ws_mod, row_mod, COL_KOMENTAR)
            if kom_orig != kom_mod:
                report_rows.append({
                    "Sheet": sheet_name,
                    "EL": el,
                    "ID": id_val,
                    "Column": "Komentar",
                    "Original": kom_orig,
                    "Modified": kom_mod
                })
                # Ažuriraj komentar: ako original nema, prepiši; ako ima, append
                new_kom = append_comment(kom_orig, kom_mod)
                set_cell_value(ws_orig, row_orig, COL_KOMENTAR, new_kom)

    # Spremi ažuriranu originalnu datoteku
    wb_orig.save(output_path)
    print(f"Ažurirana datoteka spremljena: {output_path}")

    # Generiraj report razlika
    if report_rows:
        wb_report = Workbook()
        ws_report = wb_report.active
        ws_report.title = "Razlike"
        headers = ["Sheet", "EL", "ID", "Column", "Original", "Modified"]
        ws_report.append(headers)

        for row in report_rows:
            ws_report.append([
                row["Sheet"],
                row["EL"],
                row["ID"],
                row["Column"],
                row["Original"],
                row["Modified"]
            ])

        # Podešavanje širine stupaca
        for col_idx in range(1, ws_report.max_column + 1):
            max_len = 0
            col_letter = get_column_letter(col_idx)
            for r in range(1, ws_report.max_row + 1):
                cell = ws_report.cell(row=r, column=col_idx)
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws_report.column_dimensions[col_letter].width = min(max_len + 2, 40)

        report_path = OUT_DIR / OUTPUT_DIFF
        wb_report.save(report_path)
        print(f"Izvještaj razlika spremljen: {report_path}")
    else:
        print("Nema razlika između datoteka.")

    print("Gotovo.")

if __name__ == "__main__":
    main()