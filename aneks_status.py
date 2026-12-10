#!/usr/bin/env python3
"""
Izvjestaj: koji su aneksi NOVI, a koji STARI - za sve PDF-ove u 'Skenirani dokumenti/Aneks ugovora 1'.

  NOVO  = dosao kroz nase batcheve (sortiranje_pdf/batches.json), npr. sken od 17. 11.
  STARO = bio je na Driveu od prije (najcesce PPZ 5 u aneks v0.10) i premjesten je u mapu aneksa

Za svaku datoteku: batch i datum, prethodna mapa (za stare), PPZ i tip opreme iz tablica aneksa
(ako postoji out/ verzija tablice, uzima nju - s upisanim PPZ 6) i postoji li starija kopija izvan aneksa.

  python aneks_status.py      -> out/aneks_novi_stari.xlsx
"""
import csv
import importlib.util
import json
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

spec = importlib.util.spec_from_file_location("sf", Path(__file__).with_name("SORT_files.py"))
sf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sf)

TABLES = {  # tip: (datoteka, PPZ, EL, ID, TIP) - 0-based stupci
    "ELO": ("CARNET_G1_G2_plan aneks_v0.10.xlsx", 1, 2, 3, 6),
    "ELU": ("CARNET_G1_G2_plan usluga aneks_v0.2.xlsx", 1, 2, 3, 6),
}
SHEETS = {1: "G1_ planiranje", 2: "G2_ planiranje"}
MOVE_LOG = Path("out/aneks_move_log.csv")
OUT = Path("out/aneks_novi_stari.xlsx")


def load_table(name, c_ppz, c_el, c_id, c_tip):
    path = Path("out") / name if (Path("out") / name).exists() else Path("in") / name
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
    return d, path


def main():
    tables = {t: load_table(*cfg) for t, cfg in TABLES.items()}
    db = json.loads(Path(sf.OUTPUT_BASE, sf.DB_FILE).read_text(encoding="utf-8"))
    in_batch = {}                                   # ime -> (batch, datum) - zadnji batch vrijedi
    for b in db["batches"]:
        for rel in b["files"]:
            in_batch[rel.rsplit("/", 1)[-1].lower()] = (b["id"], b["sorted_at"][:10])
    moved = {}
    if MOVE_LOG.exists():
        with MOVE_LOG.open(encoding="utf-8-sig") as fh:
            for r in csv.DictReader(fh, delimiter=";"):
                moved[r["datoteka"].lower()] = r["stara_mapa"]

    svc = sf.drive_service()
    mf = sf.load_model_folders(svc)
    root = sf.find_drive_root(svc)
    top = sf.drive_subfolders(svc, root)
    aneks_id = top[sf.ANEKS_DRIVE_FOLDER]

    # sve aneks datoteke IZVAN mape aneksa (starije kopije)
    outside = defaultdict(list)

    def walk_out(fid, path):
        for f in sf._list(svc, f"'{fid}' in parents and trashed = false"):
            if f["mimeType"] == sf.FOLDER_MIME:
                if not (path == sf.DRIVE_ROOT_NAME and f["name"] == sf.ANEKS_DRIVE_FOLDER):
                    walk_out(f["id"], f"{path}/{f['name']}")
            elif f["name"].lower().endswith(".pdf"):
                outside[f["name"].lower()].append(path.removeprefix(sf.DRIVE_ROOT_NAME + "/") or "(korijen)")
    walk_out(root, sf.DRIVE_ROOT_NAME)

    # pretpostavljena stara mapa za datoteke premjestene bez loga (prvi pokusaj): po tipu opreme
    def folder_for_tip(t, g, tip):
        folders = mf.get((t, g)) or {}
        return f"G{g}/{sf.find_target_folder(tip, folders)}" if tip and folders else ""

    rows = []

    def walk_in(fid, path):
        for f in sf._list(svc, f"'{fid}' in parents and trashed = false"):
            if f["mimeType"] == sf.FOLDER_MIME:
                walk_in(f["id"], f"{path}/{f['name']}")
                continue
            name = f["name"]
            p = sf.parse_pdf_filename(name)
            t, g = (p[0], p[1]) if p else ("?", "?")
            entries = tables[t][0].get((g, p[2], p[3]), []) if p and t in tables else []
            ppz = ", ".join(sorted({e[0] for e in entries if e[0]})) or ("-" if entries else "nema u tablici")
            tip = "; ".join(sorted({e[1] for e in entries if e[1]}))
            key = name.lower()
            if key in in_batch:
                status, src = "NOVO", f"batch {in_batch[key][0]} ({in_batch[key][1]})"
                prev = ""
            else:
                status = "STARO"
                prev = moved.get(key) or (folder_for_tip(t, g, tip.split("; ")[0]) + "  (po tipu opreme)")
                src = "bio na Driveu od prije, premjesten u aneks"
            copies = "; ".join(outside.get(key, []))
            if status == "NOVO" and (copies or "5" in ppz.split(", ")):
                src += " - PONOVNI SKEN (lista postojala od prije" + (", PPZ 5" if "5" in ppz.split(", ") else "") + ")"
            rows.append((status, t, f"G{g}", name, src, prev, ppz, tip, copies,
                         path.removeprefix(sf.DRIVE_ROOT_NAME + "/")))
    walk_in(aneks_id, f"{sf.DRIVE_ROOT_NAME}/{sf.ANEKS_DRIVE_FOLDER}")
    rows.sort(key=lambda r: (r[0] != "NOVO", r[1], r[2], [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", r[3])]))

    OUT.parent.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Aneks novi i stari"
    ws.append(["Status", "Tip", "Grupa", "Datoteka", "Izvor", "Prethodna mapa (stari)", "PPZ", "Tip opreme",
               "Kopija i izvan aneksa", "Mapa na Driveu"])
    for c in ws[1]:
        c.font = Font(bold=True)
    fills = {"NOVO": PatternFill("solid", fgColor="E2EFDA"), "STARO": PatternFill("solid", fgColor="FFF2CC")}
    for r in rows:
        ws.append(list(r))
        ws.cell(ws.max_row, 1).fill = fills.get(r[0], PatternFill())
    for col, w in zip("ABCDEFGHIJ", (8, 5, 6, 26, 40, 62, 8, 60, 50, 60)):
        ws.column_dimensions[col].width = w
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("Sazetak")
    ws2.append(["Status", "Tip", "Grupa", "Broj"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    cnt = defaultdict(int)
    for r in rows:
        cnt[(r[0], r[1], r[2])] += 1
    for k in sorted(cnt):
        ws2.append(list(k) + [cnt[k]])
    ws2.append(["UKUPNO", "", "", len(rows)])
    wb.save(OUT)

    print(f"Datoteka u '{sf.ANEKS_DRIVE_FOLDER}': {len(rows)}")
    for k in sorted(cnt):
        print(f"  {k[0]:5s} {k[1]} {k[2]}: {cnt[k]}")
    print("PPZ (NOVO):", dict(sorted({p: sum(1 for r in rows if r[0] == 'NOVO' and r[6] == p) for p in {r[6] for r in rows if r[0] == 'NOVO'}}.items())))
    print("PPZ (STARO):", dict(sorted({p: sum(1 for r in rows if r[0] == 'STARO' and r[6] == p) for p in {r[6] for r in rows if r[0] == 'STARO'}}.items())))
    print("S kopijom izvan aneksa:", [r[3] for r in rows if r[8]])
    print(f"Tablice: {tables['ELO'][1]}, {tables['ELU'][1]}")
    print(f"Izvjestaj: {OUT}")


if __name__ == "__main__":
    main()
