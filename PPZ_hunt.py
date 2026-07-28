#!/usr/bin/env python3
"""
Copy PDFs from a local Google Drive folder to ./out based on a PPZ number.
User can provide type, group, PPZ as command-line arguments or interactively.
"""

import os
import re
import shutil
import sys
from pathlib import Path
import pandas as pd

# ========== CONFIGURATION ==========
DRIVE_BASE = Path(r"G:\My Drive\posaoKING\Skenirani dokumenti")
ELO_EXCEL = Path("data/CARNET_G1_G2_plan_v0.24.xlsx")
ELU_EXCEL = Path("data/CARNET_G1_G2_plan usluga_v0.8.xlsx")
SHEETS = {
    "ELO": {"G1": "G1_ planiranje", "G2": "G2_ planiranje"},
    "ELU": {"G1": "G1_ plan usluga", "G2": "G2_ plan usluga"},
}
COL_PPZ = 1   # B
COL_EL = 2    # C
COL_ID = 3    # D
OUTPUT_DIR = Path("out")
# ===================================

def normalize_value(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s

def split_el_cell(el_cell):
    if pd.isna(el_cell):
        return []
    text = str(el_cell)
    for d in ['\r\n', '\n', '\r', '<br>']:
        text = text.replace(d, '\n')
    return [p.strip() for p in text.split('\n') if p.strip()]

def find_el_id_by_ppz(excel_path, sheet_name, ppz_value):
    if not excel_path.exists():
        raise FileNotFoundError(f"Excel not found: {excel_path}")
    df = pd.read_excel(excel_path, sheet_name=sheet_name, header=None, dtype=str)
    results = set()
    for _, row in df.iterrows():
        ppz_cell = row[COL_PPZ] if len(row) > COL_PPZ else None
        ppz = normalize_value(ppz_cell)
        if ppz != str(ppz_value).strip():
            continue
        el_raw = row[COL_EL] if len(row) > COL_EL else None
        id_raw = row[COL_ID] if len(row) > COL_ID else None
        id_val = normalize_value(id_raw)
        if not id_val:
            continue
        el_list = split_el_cell(el_raw)
        for el in el_list:
            el_clean = normalize_value(el)
            if el_clean:
                results.add((el_clean, id_val))
    return results

def find_pdf_files(drive_folder, file_type, group):
    """
    Recursively find all PDFs in drive_folder (and subfolders)
    that match the naming patterns for the given type and group.
    Returns a dict: (el, id) -> list of full paths.
    """
    if not drive_folder.exists():
        return {}
    # Create patterns with actual type and group
    pat1 = re.compile(rf"^{file_type}\s+{group}\s+(?P<el>.+?)-(?P<id>.+?)\.pdf$", re.IGNORECASE)
    pat2 = re.compile(rf"^{group}\s+{file_type}\s+(?P<el>.+?)-(?P<id>.+?)\.pdf$", re.IGNORECASE)
    matches = {}
    for pdf in drive_folder.rglob("*.pdf"):
        for pat in (pat1, pat2):
            m = pat.match(pdf.name)
            if m:
                el = normalize_value(m.group("el"))
                id_val = normalize_value(m.group("id"))
                key = (el, id_val)
                matches.setdefault(key, []).append(pdf)
                break
    return matches

def main():
    # Parse command-line arguments or prompt
    if len(sys.argv) >= 4:
        file_type = sys.argv[1].upper()
        group = sys.argv[2].upper()
        ppz_value = sys.argv[3].strip()
    else:
        print("=== Copy PDFs by PPZ ===")
        file_type = input("Type (ELO/ELU): ").strip().upper()
        if file_type not in ("ELO", "ELU"):
            print("Invalid type. Must be ELO or ELU.")
            return
        group = input("Group (G1/G2): ").strip().upper()
        if group not in ("G1", "G2"):
            print("Invalid group. Must be G1 or G2.")
            return
        ppz_value = input("PPZ number: ").strip()

    if not ppz_value:
        print("No PPZ entered.")
        return

    # Determine Excel file and sheet
    if file_type == "ELO":
        excel_path = ELO_EXCEL
    else:
        excel_path = ELU_EXCEL
    sheet_name = SHEETS[file_type][group]
    print(f"\nUsing Excel: {excel_path}")
    print(f"Sheet: {sheet_name}")
    print(f"Searching for PPZ = {ppz_value}")

    try:
        el_id_set = find_el_id_by_ppz(excel_path, sheet_name, ppz_value)
    except Exception as e:
        print(f"Error reading Excel: {e}")
        return

    if not el_id_set:
        print("No EL‑ID pairs found with that PPZ.")
        return

    print(f"Found {len(el_id_set)} EL‑ID pairs:")
    for el, id_val in sorted(el_id_set):
        print(f"  {el} – {id_val}")

    # Determine drive folder to search
    if file_type == "ELO":
        drive_folder = DRIVE_BASE / group
    else:
        drive_folder = DRIVE_BASE / "ELU skenirani dokumenti" / group
    print(f"\nSearching in: {drive_folder}")

    pdf_map = find_pdf_files(drive_folder, file_type, group)
    if not pdf_map:
        print("No PDFs found on drive.")
        return

    found_pdfs = []
    for (el, id_val) in el_id_set:
        key = (el, id_val)
        if key in pdf_map:
            found_pdfs.extend(pdf_map[key])
        else:
            print(f"Warning: PDF for EL={el}, ID={id_val} not found on drive.")

    if not found_pdfs:
        print("No matching PDFs found.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    copied = 0
    for src in found_pdfs:
        dst = OUTPUT_DIR / src.name
        if dst.exists():
            stem = dst.stem
            suffix = dst.suffix
            counter = 1
            while dst.exists():
                dst = OUTPUT_DIR / f"{stem}_{counter}{suffix}"
                counter += 1
        shutil.copy2(src, dst)
        print(f"Copied: {src.name} -> {dst}")
        copied += 1

    print(f"\nDone. Copied {copied} PDF(s) to {OUTPUT_DIR.absolute()}")

if __name__ == "__main__":
    main()