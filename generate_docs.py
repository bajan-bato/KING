#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import re
import pandas as pd
from pathlib import Path
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml.ns import qn
from collections import defaultdict

# ============================================================
# KONFIGURACIJA
# ============================================================
DATA_DIR = Path("data")
OUT_DIR = Path("out")

ELO_EXCEL = "CARNET_G1_G2_plan_v0.28.xlsx"
ELU_EXCEL = "CARNET_G1_G2_plan usluga_v0.8_1.1.xlsx"

ELO_SHEETS = {
    1: "G1_ planiranje",
    2: "G2_ planiranje",
}
ELU_SHEETS = {
    1: "G1_ plan usluga",
    2: "G2_ plan usluga",
}

ELO_COLS = {
    "PPZ": 1,
    "ELO": 2,
    "ID": 3,
    "Tip opreme": 6,
    "Ustanove": 7,
    "Kom.": 8,
}

ELU_COLS = {
    "PPZ": 1,
    "ELU": 2,
    "ID": 3,
    "Tip opreme": 5,   # Usluga
    "Ustanove": 4,
    "Kom.": 6,
}
# ============================================================

def sort_key_el(el_str):
    """
    Vraća ključ za sortiranje ELO/ELU brojeva u prirodnom redoslijedu:
    1, 1a, 2, 2a, 2b, 3, ...
    """
    if not el_str:
        return (0, "")
    match = re.match(r'^(\d+)([a-z]*)$', el_str)
    if match:
        return (int(match.group(1)), match.group(2))
    return (0, el_str)

def ucitaj_excel(putanja, sheets_map, col_map, tip):
    podaci = defaultdict(list)
    for grupa, sheet_name in sheets_map.items():
        df = pd.read_excel(putanja, sheet_name=sheet_name, header=None, dtype=str, skiprows=2)
        for _, row in df.iterrows():
            if len(row) <= max(col_map.values()):
                continue
            ppz = str(row.iloc[col_map["PPZ"]]).strip() if not pd.isna(row.iloc[col_map["PPZ"]]) else ""
            el = str(row.iloc[col_map[tip]]).strip() if not pd.isna(row.iloc[col_map[tip]]) else ""
            id_val = str(row.iloc[col_map["ID"]]).strip() if not pd.isna(row.iloc[col_map["ID"]]) else ""
            tip_opreme = str(row.iloc[col_map["Tip opreme"]]).strip() if not pd.isna(row.iloc[col_map["Tip opreme"]]) else ""
            ustanova = str(row.iloc[col_map["Ustanove"]]).strip() if not pd.isna(row.iloc[col_map["Ustanove"]]) else ""
            kom = str(row.iloc[col_map["Kom."]]).strip() if not pd.isna(row.iloc[col_map["Kom."]]) else ""
            if not el or not id_val:
                continue
            podaci[(grupa, ppz)].append({
                "EL": el,
                "ID": id_val,
                "Tip": tip_opreme,
                "Ustanova": ustanova,
                "Kom.": kom,
            })
    return podaci

def kreiraj_docx(elo_rows, elu_rows, grupa, ppz, out_dir):
    has_elo = bool(elo_rows)
    has_elu = bool(elu_rows)
    if not has_elo and not has_elu:
        return None, 0

    # Sortiraj retke po EL broju
    elo_rows = sorted(elo_rows, key=lambda r: sort_key_el(r["EL"]))
    elu_rows = sorted(elu_rows, key=lambda r: sort_key_el(r["EL"]))

    doc = Document()
    total_rows = 0

    if has_elo:
        table = doc.add_table(rows=1, cols=5)
        table.style = 'Table Grid'
        header = table.rows[0].cells
        header[0].text = "ELO"
        header[1].text = "ID"
        header[2].text = "Tip opreme"
        header[3].text = "Ustanove"
        header[4].text = "Količina"
        for h in header:
            for paragraph in h.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)
                    run.font.name = 'Arial'
                    try:
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
                    except:
                        pass
        for row_data in elo_rows:
            row = table.add_row().cells
            row[0].text = row_data["EL"]
            row[1].text = row_data["ID"]
            row[2].text = row_data["Tip"]
            row[3].text = row_data["Ustanova"]
            row[4].text = row_data["Kom."]
            total_rows += 1

        col_widths = [Inches(0.8), Inches(0.8), Inches(2.5), Inches(2.5), Inches(0.8)]
        for i, width in enumerate(col_widths):
            table.columns[i].width = width

    if has_elu:
        if has_elo:
            doc.add_paragraph()
        table = doc.add_table(rows=1, cols=5)
        table.style = 'Table Grid'
        header = table.rows[0].cells
        header[0].text = "ELU"
        header[1].text = "ID"
        header[2].text = "Usluga"
        header[3].text = "Ustanove"
        header[4].text = "Količina"
        for h in header:
            for paragraph in h.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)
                    run.font.name = 'Arial'
                    try:
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')
                    except:
                        pass
        for row_data in elu_rows:
            row = table.add_row().cells
            row[0].text = row_data["EL"]
            row[1].text = row_data["ID"]
            row[2].text = row_data["Tip"]
            row[3].text = row_data["Ustanova"]
            row[4].text = row_data["Kom."]
            total_rows += 1

        col_widths = [Inches(0.8), Inches(0.8), Inches(2.5), Inches(2.5), Inches(0.8)]
        for i, width in enumerate(col_widths):
            table.columns[i].width = width

    suffix = ""
    if has_elo and not has_elu:
        suffix = " ELO"
    elif has_elu and not has_elo:
        suffix = " ELU"
    if ppz == "4":
        ppz_str = "04"
    else:
        ppz_str = f"{int(ppz):02d}"
    ime = f"G{grupa} PPZ{ppz_str}{suffix}.docx"
    putanja = out_dir / ime
    doc.save(putanja)
    return ime, total_rows

def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    print("Učitavam ELO Excel...")
    elo_podaci_raw = ucitaj_excel(DATA_DIR / ELO_EXCEL, ELO_SHEETS, ELO_COLS, "ELO")
    print(f"  Učitano {len(elo_podaci_raw)} kombinacija (grupa, PPZ) za ELO.")

    print("Učitavam ELU Excel...")
    elu_podaci_raw = ucitaj_excel(DATA_DIR / ELU_EXCEL, ELU_SHEETS, ELU_COLS, "ELU")
    print(f"  Učitano {len(elu_podaci_raw)} kombinacija (grupa, PPZ) za ELU.")

    # Reklasifikacija: sve što nije 1,2,3 ide u PPZ 4
    elo_podaci = defaultdict(list)
    elu_podaci = defaultdict(list)

    reclass_elo = 0
    reclass_elu = 0
    empty_elo = 0
    empty_elu = 0

    for (g, ppz), rows in elo_podaci_raw.items():
        if ppz not in ("1", "2", "3"):
            if ppz == "":
                empty_elo += len(rows)
            elo_podaci[(g, "4")].extend(rows)
            reclass_elo += len(rows)
        else:
            elo_podaci[(g, ppz)].extend(rows)

    for (g, ppz), rows in elu_podaci_raw.items():
        if ppz not in ("1", "2", "3"):
            if ppz == "":
                empty_elu += len(rows)
            elu_podaci[(g, "4")].extend(rows)
            reclass_elu += len(rows)
        else:
            elu_podaci[(g, ppz)].extend(rows)

    print("\n" + "="*60)
    print("STATISTIKA NAKON REKLASIFIKACIJE")
    print("="*60)

    print("\n[ELO]")
    print("-"*40)
    for grupa in [1, 2]:
        print(f"  Grupa G{grupa}:")
        for ppz in sorted(["1", "2", "3", "4"], key=lambda x: int(x)):
            count = len(elo_podaci.get((grupa, ppz), []))
            print(f"    PPZ{ppz}: {count} redaka")
        total = sum(len(elo_podaci.get((grupa, p), [])) for p in ["1", "2", "3", "4"])
        print(f"    Ukupno: {total} redaka")

    print("\n[ELU]")
    print("-"*40)
    for grupa in [1, 2]:
        print(f"  Grupa G{grupa}:")
        for ppz in sorted(["1", "2", "3", "4"], key=lambda x: int(x)):
            count = len(elu_podaci.get((grupa, ppz), []))
            print(f"    PPZ{ppz}: {count} redaka")
        total = sum(len(elu_podaci.get((grupa, p), [])) for p in ["1", "2", "3", "4"])
        print(f"    Ukupno: {total} redaka")

    print("\n" + "="*60)
    print("REKLASIFIKACIJA")
    print("="*60)
    print(f"  ELO: {reclass_elo} redaka reklasificirano u PPZ=4 (od toga praznih: {empty_elo})")
    print(f"  ELU: {reclass_elu} redaka reklasificirano u PPZ=4 (od toga praznih: {empty_elu})")

    sve_grupe = set()
    svi_ppz = set()
    for (g, ppz) in list(elo_podaci.keys()) + list(elu_podaci.keys()):
        sve_grupe.add(g)
        if ppz.isdigit():
            svi_ppz.add(ppz)

    print(f"\nGeneriram DOCX datoteke za grupe: {sorted(sve_grupe)}")
    print(f"PPZ vrijednosti: {sorted(svi_ppz, key=lambda x: int(x))}\n")

    kreirano = 0
    for grupa in sorted(sve_grupe):
        for ppz in sorted(svi_ppz, key=lambda x: int(x)):
            elo_rows = elo_podaci.get((grupa, ppz), [])
            elu_rows = elu_podaci.get((grupa, ppz), [])
            if not elo_rows and not elu_rows:
                continue
            ime, rows = kreiraj_docx(elo_rows, elu_rows, grupa, ppz, OUT_DIR)
            if ime:
                print(f"Kreirano: {ime} ({rows} redaka)")
                kreirano += 1

    print(f"\nGotovo. Kreirano {kreirano} DOCX datoteka u {OUT_DIR}")

if __name__ == "__main__":
    main()