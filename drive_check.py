#!/usr/bin/env python3
import re
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ============================================================
# KONFIGURACIJA
# ============================================================
DRIVE_BASE = Path(r"G:\My Drive\posaoKING\Skenirani dokumenti")

# Excel datoteke
EXCEL_ELU = Path("data/CARNET_G1_G2_plan usluga_v0.13.xlsx")
EXCEL_ELO = Path("data/CARNET_G1_G2_plan_v0.35.xlsx")

# Sheetovi
SHEETS_ELU = {1: "G1_ plan usluga", 2: "G2_ plan usluga"}
SHEETS_ELO = {1: "G1_ planiranje", 2: "G2_ planiranje"}

# ---- STUPCI (1-based, za openpyxl) ----
# ELU datoteka
ELU_COL_PPZ = 2   # B
ELU_COL_EL  = 3   # C
ELU_COL_ID  = 4   # D

# ELO datoteka
ELO_COL_PPZ = 2   # B
ELO_COL_EL  = 4   # E
ELO_COL_ID  = 5   # F

# Izlaz
OUT_DIR = Path("out")
REPORT_FILE = OUT_DIR / "report.xlsx"


# ============================================================
# POMOĆNE
# ============================================================
def clean_display(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def normalize_val(value):
    """Briše vodeće nule i razmake, pretvara u lowercase."""
    if value is None:
        return ""
    text = str(value).strip().lower()
    if text.endswith(".0"):
        text = text[:-2]
    if text.isdigit():
        return str(int(text))
    m = re.match(r'^0*(\d+)([a-z]?)$', text)
    if m:
        return m.group(1) + m.group(2)
    return text


def parse_pdf_name(filename):
    name = filename.upper()
    for dash in ("–", "—", "−"):
        name = name.replace(dash, "-")
    name = name.replace("_", " ")

    m1 = re.search(r'G([12])\s*(EL[UO])\s*(\d+[A-Z]?)\s*-\s*(\d+)', name)
    if m1:
        return (m1.group(2), int(m1.group(1)), 
                normalize_val(m1.group(3)), normalize_val(m1.group(4)))

    m2 = re.search(r'(EL[UO])\s*G([12])\s*(\d+[A-Z]?)\s*-\s*(\d+)', name)
    if m2:
        return (m2.group(1), int(m2.group(2)), 
                normalize_val(m2.group(3)), normalize_val(m2.group(4)))
    return None


def scan_drive():
    """Vraća dva seta: (standard_keys, edukacija_keys)."""
    standard_keys = set()
    edukacija_keys = set()
    
    if not DRIVE_BASE.exists():
        print(f"UPOZORENJE: Drive {DRIVE_BASE} ne postoji.")
        return standard_keys, edukacija_keys

    print("Pretražujem drive...")
    for p in DRIVE_BASE.rglob("*.pdf"):
        parsed = parse_pdf_name(p.name)
        if parsed:
            if "_edukacija" in p.stem.lower():
                edukacija_keys.add(parsed)
            else:
                standard_keys.add(parsed)
    
    print(f"Pronađeno {len(standard_keys)} standardnih PDF-ova.")
    print(f"Pronađeno {len(edukacija_keys)} edukacijskih PDF-ova.")
    return standard_keys, edukacija_keys


def add_report(reports, group, ptype, el, id_val, error_msg):
    reports[f"G{group}_{ptype}"].append((el, id_val, error_msg))


def natural_sort_key(item):
    """Sortira po EL (broj pa slova), zatim po ID (broj)."""
    el_str = str(item[0])
    id_str = str(item[1])
    
    m = re.match(r'^(\d+)([a-zA-Z]*)$', el_str)
    if m:
        el_num = int(m.group(1))
        el_alpha = m.group(2)
    else:
        el_num = 999999
        el_alpha = el_str
        
    try:
        id_num = int(id_str)
    except ValueError:
        id_num = 999999
        
    return (el_num, el_alpha, id_num, id_str)


# ============================================================
# MAIN
# ============================================================
def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    standard_keys, edukacija_keys = scan_drive()

    reports = {"G1_ELU": [], "G2_ELU": [], "G1_ELO": [], "G2_ELO": []}
    excel_keys = set()

    # 1. Obrada Excel datoteka
    for ptype, excel_path, sheets, col_ppz, col_el, col_id in [
        ("ELU", EXCEL_ELU, SHEETS_ELU, ELU_COL_PPZ, ELU_COL_EL, ELU_COL_ID),
        ("ELO", EXCEL_ELO, SHEETS_ELO, ELO_COL_PPZ, ELO_COL_EL, ELO_COL_ID),
    ]:
        if not excel_path.exists():
            print(f"GREŠKA: Ne mogu naći {excel_path}")
            continue

        print(f"\nObrađujem {ptype} ({excel_path.name})...")
        wb = load_workbook(excel_path)

        for group, sheet_name in sheets.items():
            if sheet_name not in wb.sheetnames:
                continue

            ws = wb[sheet_name]

            for row in range(2, ws.max_row + 1):
                el = normalize_val(ws.cell(row=row, column=col_el).value)
                id_val = normalize_val(ws.cell(row=row, column=col_id).value)
                ppz = clean_display(ws.cell(row=row, column=col_ppz).value)

                if not el or not id_val:
                    continue

                key = (ptype, group, el, id_val)
                excel_keys.add(key)

                if key in standard_keys:
                    # Standardni PDF postoji na driveu (sve je ok)
                    if not ppz:
                        ws.cell(row=row, column=col_ppz).value = 6
                        add_report(reports, group, ptype, el, id_val, "Nema PPZ (upisano 6)")
                elif key in edukacija_keys:
                    # Samo edukacija postoji, standardni fali
                    add_report(reports, group, ptype, el, id_val, "Samo edukacija")
                else:
                    # Ništa ne postoji na driveu
                    if ppz:
                        add_report(reports, group, ptype, el, id_val, "Nema na driveu")

        out_excel = OUT_DIR / excel_path.name
        wb.save(out_excel)
        print(f"  Spremljeno: {out_excel}")

    # 2. Preostali PDF-ovi s drivea koji nisu pronađeni u Excelu
    print("\nProvjeravam PDF-ove kojih nema u Excelu...")
    for key in standard_keys:
        if key not in excel_keys:
            ptype, group, el, id_val = key
            add_report(reports, group, ptype, el, id_val, "Nema u Excelu")
            
    for key in edukacija_keys:
        if key not in excel_keys:
            ptype, group, el, id_val = key
            add_report(reports, group, ptype, el, id_val, "Nema u Excelu (samo edukacija)")

    # 3. Generiranje report.xlsx
    print("\nGeneriram report.xlsx...")
    wb_report = Workbook()
    wb_report.remove(wb_report.active)

    for sheet_name in ["G1_ELU", "G2_ELU", "G1_ELO", "G2_ELO"]:
        ws = wb_report.create_sheet(sheet_name)
        ws.append(["EL", "ID", "GREŠKA"])

        # Sortiraj koristeći prirodni ključ
        for row_data in sorted(reports[sheet_name], key=natural_sort_key):
            ws.append(row_data)

        if ws.max_row >= 1:
            tab_range = f"A1:C{ws.max_row}"
            tab = Table(displayName=f"Table_{sheet_name}", ref=tab_range)
            style = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False
            )
            tab.tableStyleInfo = style
            ws.add_table(tab)

        # Auto-širina
        for col_idx in range(1, 4):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for cell in ws[col_letter]:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(max_len + 2, 10)

    wb_report.save(REPORT_FILE)
    print(f"Gotovo! Report spremljen u: {REPORT_FILE}")


if __name__ == "__main__":
    main()