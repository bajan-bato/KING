#!/usr/bin/env python3
"""
Sort PDF files (ELU or ELO) from 'out' into local folder structure mimicking drive.
For ELU: use Excel "CARNET_G1_G2_plan usluga_v0.7.xlsx" sheets "G1_ plan usluga"/"G2_ plan usluga".
For ELO: use Excel "CARNET_G1_G2_plan_v0.23.xlsx" sheets "G1_ planiranje"/"G2_ planiranje".
"""

import os
import re
import shutil
from pathlib import Path
import difflib
import pandas as pd

# ========== CONFIGURATION ==========
PDF_INPUT_DIR = "out/"
DRIVE_BASE = r"G:\\My Drive\\posaoKING\\Skenirani dokumenti"
OUTPUT_BASE = "sortiranje_pdf"

# Excel for ELU
EXCEL_ELU = "data/CARNET_G1_G2_plan usluga_v0.10.xlsx"
SHEETS_ELU = {
    1: "G1_ plan usluga",
    2: "G2_ plan usluga",
}

# Excel for ELO
EXCEL_ELO = "data/CARNET_G1_G2_plan_v0.32.xlsx"
SHEETS_ELO = {
    1: "G1_ planiranje",
    2: "G2_ planiranje",
}

# Column indices (0-based)
COL_EL  = 3      # C
COL_ID  = 4      # D
COL_TIP = 7     # F

REMOVE_PREFIX = "Multimedijska oprema - "
FUZZY_THRESHOLD = 0.2

# NOVO: uključi rekurzivno pretraživanje PDF‑ova
RECURSIVE_SEARCH = True
# ===================================

def normalize_el(el):
    if not el:
        return ""
    el = str(el).strip()
    if el.endswith('.0'):
        el = el[:-2]
    return el.lower()

def normalize_id(id_val):
    if not id_val:
        return ""
    id_val = str(id_val).strip()
    if id_val.endswith('.0'):
        id_val = id_val[:-2]
    return id_val

def normalize_name(name):
    if not name:
        return ""
    name = name.lower()
    name = re.sub(r'^\d+\.\s*G[12]\s+', '', name)
    if name.startswith(REMOVE_PREFIX.lower()):
        name = name[len(REMOVE_PREFIX.lower()):]
    name = re.sub(r'[^\w\s]', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name

def parse_pdf_filename(filename):
    patterns = [
        re.compile(r'^(ELU)\s+G([12])\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)\.pdf$', re.IGNORECASE),
        re.compile(r'^(ELO)\s+G([12])\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)\.pdf$', re.IGNORECASE),
        re.compile(r'^G([12])\s+ELO\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)\.pdf$', re.IGNORECASE),
        re.compile(r'^G([12])\s+ELU\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)\.pdf$', re.IGNORECASE),
    ]
    for pat in patterns:
        m = pat.match(filename)
        if m:
            groups = m.groups()
            if len(groups) == 4:
                ptype = groups[0].upper()
                group = groups[1]
                el = groups[2]
                id_val = groups[3]
            else:
                group = groups[0]
                el = groups[1]
                id_val = groups[2]
                ptype = 'ELU' if 'ELU' in pat.pattern else 'ELO'
            return ptype, int(group), normalize_el(el), normalize_id(id_val)
    return None

def load_tip_lookup(excel_path, sheets_map):
    lookup = {}
    for group, sheet_name in sheets_map.items():
        try:
            df = pd.read_excel(excel_path, sheet_name=sheet_name, header=None, dtype=str, engine='openpyxl')
        except Exception as e:
            print(f"Error reading {sheet_name}: {e}")
            continue
        for _, row in df.iterrows():
            if len(row) <= max(COL_EL, COL_ID, COL_TIP):
                continue
            el_raw = row[COL_EL] if not pd.isna(row[COL_EL]) else ''
            id_raw = row[COL_ID] if not pd.isna(row[COL_ID]) else ''
            tip_raw = row[COL_TIP] if not pd.isna(row[COL_TIP]) else ''
            if not el_raw or not id_raw or not tip_raw:
                continue
            el_list = [el.strip() for el in re.split(r'[\n\r]+', el_raw) if el.strip()]
            for el in el_list:
                key = (group, normalize_el(el), normalize_id(id_raw))
                lookup[key] = tip_raw.strip()
    return lookup

def find_target_folder(tip, group, base_drive):
    if not os.path.isdir(base_drive):
        return None
    folders = [f for f in os.listdir(base_drive) if os.path.isdir(os.path.join(base_drive, f))]
    if not folders:
        return None

    norm_tip = normalize_name(tip)
    # Exact
    for folder in folders:
        if normalize_name(folder) == norm_tip:
            return os.path.join(base_drive, folder)
    # Substring
    for folder in folders:
        norm_folder = normalize_name(folder)
        if norm_tip in norm_folder or norm_folder in norm_tip:
            return os.path.join(base_drive, folder)
    # Fuzzy
    best_match = None
    best_score = 0.0
    for folder in folders:
        score = difflib.SequenceMatcher(None, norm_tip, normalize_name(folder)).ratio()
        if score > best_score:
            best_score = score
            best_match = folder
    if best_score >= FUZZY_THRESHOLD:
        return os.path.join(base_drive, best_match)
    return None

def main():
    pdf_dir = Path(PDF_INPUT_DIR)
    if not pdf_dir.is_dir():
        print(f"Error: PDF input directory '{pdf_dir}' not found.")
        return

    print("Loading ELU tips...")
    elu_tip = load_tip_lookup(EXCEL_ELU, SHEETS_ELU)
    print(f"  {len(elu_tip)} entries.")
    print("Loading ELO tips...")
    elo_tip = load_tip_lookup(EXCEL_ELO, SHEETS_ELO)
    print(f"  {len(elo_tip)} entries.")

    # Rekurzivno ili samo korijen
    if RECURSIVE_SEARCH:
        pdf_files = list(pdf_dir.rglob("*.pdf"))
        print(f"Searching recursively in '{pdf_dir}'")
    else:
        pdf_files = list(pdf_dir.glob("*.pdf"))
        print(f"Searching only in root of '{pdf_dir}'")

    print(f"Found {len(pdf_files)} PDF files.")

    output_base = Path(OUTPUT_BASE)
    output_base.mkdir(parents=True, exist_ok=True)

    stats = {'matched': 0, 'no_tip': 0, 'no_folder': 0, 'invalid': 0}
    unmatched = []

    for pdf_path in pdf_files:
        parsed = parse_pdf_filename(pdf_path.name)   # koristi samo ime datoteke
        if not parsed:
            unmatched.append(f"Invalid filename: {pdf_path.name}")
            stats['invalid'] += 1
            continue
        ptype, group, el, id_val = parsed

        if ptype == 'ELU':
            tip = elu_tip.get((group, el, id_val))
            drive_sub = os.path.join(DRIVE_BASE, "ELU skenirani dokumenti", f"G{group}")
        else:
            tip = elo_tip.get((group, el, id_val))
            drive_sub = os.path.join(DRIVE_BASE, f"G{group}")

        if not tip:
            unmatched.append(f"No tip for {ptype} G{group} EL={el} ID={id_val} in {pdf_path.name}")
            stats['no_tip'] += 1
            continue

        if not os.path.isdir(drive_sub):
            unmatched.append(f"Drive folder not accessible: {drive_sub}")
            stats['no_folder'] += 1
            continue

        target = find_target_folder(tip, group, drive_sub)
        if not target:
            unmatched.append(f"No matching folder for tip '{tip}' ({ptype} {pdf_path.name})")
            stats['no_folder'] += 1
            continue

        rel = os.path.relpath(target, drive_sub)
        local = output_base / rel
        local.mkdir(parents=True, exist_ok=True)

        dst = local / pdf_path.name
        if dst.exists():
            base, ext = dst.stem, dst.suffix
            cnt = 1
            while dst.exists():
                dst = local / f"{base}_{cnt}{ext}"
                cnt += 1
        shutil.copy2(pdf_path, dst)
        stats['matched'] += 1
        print(f"Copied: {pdf_path.name} -> {local.relative_to(output_base)}")

    print("\n=== SUMMARY ===")
    print(f"Total: {len(pdf_files)}")
    print(f"Matched: {stats['matched']}")
    print(f"No tip: {stats['no_tip']}")
    print(f"No folder: {stats['no_folder']}")
    print(f"Invalid filename: {stats['invalid']}")
    if unmatched:
        log = output_base / "unmatched.log"
        log.write_text("\n".join(unmatched), encoding='utf-8')
        print(f"Unmatched details saved to {log}")

if __name__ == "__main__":
    main()