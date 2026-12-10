#!/usr/bin/env python3
"""
Izvjestaj za raspetljavanje aneksa: svi ELO/ELU PDF-ovi s brojem >= ANEKS_MIN (800+) koji su na Driveu
IZVAN mape 'Aneks ugovora 1', s trenutnom putanjom, prijedlogom gdje trebaju biti i PPZ-om iz tablica aneksa.

  python aneks_report.py      -> out/aneks_raspetljavanje.xlsx
"""
import importlib.util
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

spec = importlib.util.spec_from_file_location("sf", Path(__file__).with_name("SORT_files.py"))
sf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sf)

ELO_TABLE = ("in/CARNET_G1_G2_plan aneks_v0.10.xlsx", 1, 2, 3, 6)          # PPZ, ELO, ID, TIP (0-based)
ELU_TABLE = ("in/CARNET_G1_G2_plan usluga aneks_v0.2.xlsx", 1, 2, 3, 6)
SHEETS = {1: "G1_ planiranje", 2: "G2_ planiranje"}
OUT = Path("out/aneks_raspetljavanje.xlsx")


def table(path, c_ppz, c_el, c_id, c_tip):
    d = defaultdict(list)
    for g, sh in SHEETS.items():
        df = pd.read_excel(path, sheet_name=sh, header=None, dtype=str)
        for _, r in df.iterrows():
            if len(r) <= max(c_ppz, c_el, c_id, c_tip) or pd.isna(r[c_el]) or pd.isna(r[c_id]):
                continue
            for el in re.split(r"[\r\n]+", str(r[c_el])):
                if el.strip():
                    d[(g, el.strip().lower(), str(r[c_id]).strip().removesuffix(".0"))].append(
                        ("" if pd.isna(r[c_ppz]) else str(r[c_ppz]).strip(), "" if pd.isna(r[c_tip]) else str(r[c_tip]).strip()))
    return d


def main():
    svc = sf.drive_service()
    mf = sf.load_model_folders(svc)
    root = sf.find_drive_root(svc)
    elo_t, elu_t = table(*ELO_TABLE), table(*ELU_TABLE)

    rows = []

    def walk(fid, path):
        for f in sf._list(svc, f"'{fid}' in parents and trashed = false"):
            if f["mimeType"] == sf.FOLDER_MIME:
                if not (path == sf.DRIVE_ROOT_NAME and f["name"] == sf.ANEKS_DRIVE_FOLDER):
                    walk(f["id"], f"{path}/{f['name']}")
                continue
            p = sf.parse_pdf_filename(f["name"])
            if not p or not sf.is_aneks(p[0], p[2]):
                continue
            t, g, el, i = p
            entries = (elo_t if t == "ELO" else elu_t).get((g, el, i), [])
            ppz = ", ".join(sorted({e[0] or "-" for e in entries})) if entries else "nema u tablici"
            tips = sorted({e[1] for e in entries if e[1]})
            if t == "ELO":
                proposal = f"{sf.ANEKS_DRIVE_FOLDER}/ELO/G{g}/"
            else:
                allowed = [m for m in (mf.get(("ELU", g)) or {}) if m.startswith(sf.ANEKS_ELU_FOLDERS.get(g, ()))]
                folder = sf.find_target_folder(tips[0], allowed) if tips else None
                proposal = f"{sf.ANEKS_DRIVE_FOLDER}/ELU/G{g}/{folder}/" if folder else "? (tip nije u usluga aneks v0.2)"
            rows.append((t, f"G{g}", f["name"], path.removeprefix(sf.DRIVE_ROOT_NAME + "/") or "(korijen)",
                         ppz, "; ".join(tips), proposal))
    walk(root, sf.DRIVE_ROOT_NAME)
    rows.sort(key=lambda r: (r[0], r[1], r[3], r[2]))

    dup = defaultdict(int)
    for r in rows:
        dup[r[2].lower()] += 1

    OUT.parent.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Aneks izvan mape aneksa"
    ws.append(["Tip", "Grupa", "Datoteka", "Trenutno na Driveu", "PPZ u tablici aneksa", "Tip opreme", "Treba biti u",
               "Kopija i drugdje"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(list(r) + ["da" if dup[r[2].lower()] > 1 else ""])
    for col, w in zip("ABCDEFGH", (6, 7, 30, 60, 14, 50, 70, 10)):
        ws.column_dimensions[col].width = w
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    wb.save(OUT)

    by_loc = defaultdict(int)
    for r in rows:
        by_loc[(r[0], r[3])] += 1
    print(f"Aneks (>= {sf.ANEKS_MIN}) PDF-ova izvan '{sf.ANEKS_DRIVE_FOLDER}': {len(rows)}")
    for (t, loc), n in sorted(by_loc.items()):
        print(f"  {t} {n:3d}  {loc}")
    print(f"PPZ: " + ", ".join(f"{k}: {v}" for k, v in sorted(
        {p: sum(1 for r in rows if r[4] == p) for p in {r[4] for r in rows}}.items())))
    print(f"Izvjestaj: {OUT}")


if __name__ == "__main__":
    main()
