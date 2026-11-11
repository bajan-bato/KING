#!/usr/bin/env python3
"""
Provjera: imaju li svi PDF-ovi (ELO/ELU) koji su na Google Driveu upisan PPZ u planu.

Za svaki PDF na Driveu (Skenirani dokumenti/G1|G2 = ELO, Skenirani dokumenti/ELU skenirani dokumenti/G1|G2 = ELU)
iz imena procita grupu, EL i ID, nade taj redak u Excelu i javi ako PPZ nije upisan.
Retci bez PDF-a na Driveu se ne prijavljuju (to je ok).

  python check_ppz.py          -> ELO i ELU
  python check_ppz.py --elo    -> samo ELO
  python check_ppz.py --elu    -> samo ELU
  python check_ppz.py --local 6  -> zapisima bez PPZ-a koji postoje lokalno upise PPZ 6
                                    i spremi tablicu u out/ pod istim imenom (original se ne dira)
"""

import argparse
import os
import re
import sys
from collections import defaultdict
from pathlib import Path

import pandas as pd

from SORT_files import drive_service, find_drive_root, drive_subfolders, _list, FOLDER_MIME, ELU_SUBFOLDER

# ========== KONFIGURACIJA ==========
EXCEL_ELU = "data/CARNET_G1_G2_plan usluga_v0.14.xlsx"
SHEETS_ELU = {1: "G1_ plan usluga", 2: "G2_ plan usluga"}
ELU_COL_PPZ = 1   # B
ELU_COL_EL  = 2   # C
ELU_COL_ID  = 3   # D

EXCEL_ELO = "data/CARNET_G1_G2_plan_v0.36.xlsx"
SHEETS_ELO = {1: "G1_ planiranje", 2: "G2_ planiranje"}
ELO_COL_PPZ = 1   # B
ELO_COL_EL  = 3   # D
ELO_COL_ID  = 4   # E

MISSING_PPZ = ("",)            # vrijednosti PPZ-a koje se smatraju "nije upisan" (npr. dodaj "0")
SKIP_FOLDERS = ("_Skenovi od rujna_",)   # mape na Driveu koje se preskacu
REPORT_FILE = "ppz_provjera.xlsx"
LOCAL_SEARCH_DIR = "."         # gdje se lokalno (rekurzivno) traze PDF-ovi bez PPZ-a
OUT_DIR = "out"                # --local: ovdje se sprema tablica s upisanim PPZ-om (isto ime)
# ===================================

CONFIG = {
    "ELO": (EXCEL_ELO, SHEETS_ELO, ELO_COL_PPZ, ELO_COL_EL, ELO_COL_ID),
    "ELU": (EXCEL_ELU, SHEETS_ELU, ELU_COL_PPZ, ELU_COL_EL, ELU_COL_ID),
}


def clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
        return ""
    v = str(v).strip()
    return v[:-2] if v.endswith(".0") else v


def load_table(ptype):
    """{(grupa, el, id): [ {'ppz', 'sheet', 'row'} ]}"""
    path, sheets, c_ppz, c_el, c_id = CONFIG[ptype]
    table = defaultdict(list)
    for group, sheet in sheets.items():
        df = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, engine="openpyxl")
        for idx, row in df.iterrows():
            if len(row) <= max(c_ppz, c_el, c_id):
                continue
            el_raw, id_val = clean(row[c_el]), clean(row[c_id])
            if not el_raw or not id_val or not re.fullmatch(r"\d+", id_val):
                continue
            for el in re.split(r"[\n\r]+", el_raw):
                el = el.strip().lower()
                if el:
                    table[(group, el, id_val)].append({"ppz": clean(row[c_ppz]), "sheet": sheet, "row": idx + 1})
    return table


NAME_RE = re.compile(r"^(?:(EL[OU])\s*G\s*([12])|G\s*([12])\s*(EL[OU]))\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)", re.IGNORECASE)


def parse_name(name):
    m = NAME_RE.match(name)
    if not m:
        return None
    ptype = (m.group(1) or m.group(4)).upper()
    group = int(m.group(2) or m.group(3))
    return ptype, group, m.group(5).lower(), m.group(6)


def walk_pdfs(svc, folder_id, path, out):
    for f in _list(svc, f"'{folder_id}' in parents and trashed = false"):
        if f["mimeType"] == FOLDER_MIME:
            if f["name"] not in SKIP_FOLDERS:
                walk_pdfs(svc, f["id"], path + [f["name"]], out)
        elif f["name"].lower().endswith(".pdf"):
            out.append(("/".join(path), f["name"]))


def drive_pdfs(svc, ptype):
    """[(grupa iz mape, putanja, ime)]"""
    top = drive_subfolders(svc, find_drive_root(svc))
    parent = top if ptype == "ELO" else drive_subfolders(svc, top[ELU_SUBFOLDER])
    res = []
    for g in (1, 2):
        gid = parent.get(f"G{g}")
        if not gid:
            print(f"UPOZORENJE: na Driveu nema mape {ptype} G{g}")
            continue
        found = []
        walk_pdfs(svc, gid, [f"G{g}"], found)
        res += [(g, p, n) for p, n in found]
    return res


_LOCAL = None


def local_index():
    """{'G1 ELO 747-4917': [relativne putanje PDF-ova]} za sve PDF-ove u LOCAL_SEARCH_DIR (rekurzivno)."""
    global _LOCAL
    if _LOCAL is None:
        _LOCAL = defaultdict(list)
        root = Path(LOCAL_SEARCH_DIR).resolve()
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames if not d.startswith(".")]
            for fn in filenames:
                if fn.lower().endswith(".pdf"):
                    p = parse_name(fn)
                    if p:
                        rel = (Path(dirpath) / fn).relative_to(root).as_posix()
                        _LOCAL[f"G{p[1]} {p[0]} {p[2]}-{p[3]}"].append(rel)
    return _LOCAL


def check(svc, ptype, local_ppz=None):
    print(f"\n===== {ptype} =====")
    table = load_table(ptype)
    print(f"Tablica {CONFIG[ptype][0]}: {len(table)} EL-ID zapisa")
    pdfs = drive_pdfs(svc, ptype)
    print(f"Drive: {len(pdfs)} PDF-ova")

    missing, not_in_table, bad_name, ok = [], [], [], 0
    empty_rows = defaultdict(set)   # label -> {(sheet, excel_red)} bez PPZ-a
    for g, path, name in pdfs:
        p = parse_name(name)
        if not p:
            bad_name.append((ptype, path, name, "ime se ne moze procitati"))
            continue
        n_type, n_group, el, id_val = p
        if n_type != ptype or n_group != g:
            bad_name.append((ptype, path, name, f"ime kaze {n_type} G{n_group}, a mapa je {ptype} G{g}"))
        rows = table.get((n_group, el, id_val))
        if not rows:
            not_in_table.append((ptype, path, name, f"G{n_group} EL {el} ID {id_val}"))
            continue
        empty = [r for r in rows if r["ppz"] in MISSING_PPZ]
        if empty:
            where = ", ".join(f"{r['sheet']} red {r['row']}" for r in empty)
            label = f"G{n_group} {ptype} {el}-{id_val}"
            missing.append((ptype, path, name, label, f"{len(empty)}/{len(rows)} redaka bez PPZ: {where}"))
            empty_rows[label].update((r["sheet"], r["row"]) for r in empty)
        else:
            ok += 1

    print(f"\nOK (PPZ upisan): {ok}")
    labels = sorted({m[3] for m in missing}, key=lambda s: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)])
    print(f"BEZ PPZ-a: {len(labels)}")
    local = local_index()
    for label in labels:
        paths = local.get(label, [])
        print(f"  {label}  ->  {'lokalno: ' + str(len(paths)) if paths else 'nema lokalno'}")
        for p in paths:
            print(f"      {p}")
    missing[:] = [m + ("\n".join(local.get(m[3], [])) or "nema lokalno",) for m in missing]
    print(f"Nema u tablici: {len(not_in_table)}")
    for m in not_in_table:
        print(f"  {m[1]}/{m[2]}  ({m[3]})")
    print(f"Problem s imenom: {len(bad_name)}")
    for m in bad_name:
        print(f"  {m[1]}/{m[2]}  ({m[3]})")

    if local_ppz is not None:
        fill_local_ppz(ptype, {lb: empty_rows[lb] for lb in labels if local.get(lb)}, local_ppz)
    return missing, not_in_table, bad_name


def fill_local_ppz(ptype, rows_by_label, ppz):
    """Upise PPZ u retke bez PPZ-a za zapise koji postoje lokalno; spremi kopiju tablice u OUT_DIR."""
    from openpyxl import load_workbook

    src = Path(CONFIG[ptype][0])
    col = CONFIG[ptype][2] + 1          # openpyxl stupci krecu od 1
    dst = Path(OUT_DIR) / src.name
    print(f"\n--local {ppz}: upisujem PPZ za {len(rows_by_label)} {ptype} zapisa koji postoje lokalno")
    if not rows_by_label:
        print("  Nema sto upisati, tablica nije spremljena.")
        return
    wb = load_workbook(src)
    n = 0
    for label, rows in sorted(rows_by_label.items()):
        for sheet, row in sorted(rows):
            cell = wb[sheet].cell(row=row, column=col)
            if cell.value not in (None, "") and str(cell.value).strip() not in MISSING_PPZ:
                print(f"  PRESKACEM {label}: {sheet} red {row} vec ima PPZ '{cell.value}'")
                continue
            cell.value = ppz
            n += 1
            print(f"  {label}: {sheet} red {row} -> PPZ {ppz}")
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)
    print(f"  Upisano {n} celija. Spremljeno: {dst}")


def main():
    ap = argparse.ArgumentParser(description="Provjera upisanog PPZ-a za PDF-ove na Driveu.")
    ap.add_argument("--elo", action="store_true", help="samo ELO")
    ap.add_argument("--elu", action="store_true", help="samo ELU")
    ap.add_argument("--local", type=int, metavar="PPZ",
                    help=f"upisi ovaj PPZ svim zapisima bez PPZ-a koji postoje lokalno; tablica se sprema u {OUT_DIR}")
    args = ap.parse_args()
    types = [t for t, on in (("ELO", args.elo), ("ELU", args.elu)) if on] or ["ELO", "ELU"]

    svc = drive_service()
    print("Prijavljen kao:", svc.about().get(fields="user(emailAddress)").execute()["user"]["emailAddress"])

    all_missing, all_not, all_bad = [], [], []
    for t in types:
        m, n, b = check(svc, t, args.local)
        all_missing += m; all_not += n; all_bad += b

    with pd.ExcelWriter(REPORT_FILE) as xw:
        pd.DataFrame(all_missing, columns=["Tip", "Mapa", "Datoteka", "Kljuc", "Detalji", "Lokalno"]).to_excel(xw, sheet_name="Bez PPZ", index=False)
        pd.DataFrame(all_not, columns=["Tip", "Mapa", "Datoteka", "Kljuc"]).to_excel(xw, sheet_name="Nema u tablici", index=False)
        pd.DataFrame(all_bad, columns=["Tip", "Mapa", "Datoteka", "Problem"]).to_excel(xw, sheet_name="Problem s imenom", index=False)
    print(f"\nIzvjestaj: {REPORT_FILE}")
    sys.exit(1 if all_missing else 0)


if __name__ == "__main__":
    main()
