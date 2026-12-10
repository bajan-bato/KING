#!/usr/bin/env python3
"""
Prenese stupac ShP iz jedne verzije plana usluga u drugu (npr. iz 'v0.14 _ dina' u 'v0.14').

- Stupac se umece preko Excela (COM), pa se formule, uvjetno oblikovanje, filter i sirine stupaca
  ispravno pomaknu (openpyxl to ne radi).
- Vrijednosti se prenose po kljucu (ELU, ID), ne po broju retka (tablice imaju razlicit broj redaka).
- Ako ciljna tablica vec ima ShP, samo se popune vrijednosti.

  python merge_shp.py <izvor_sa_ShP.xlsx> <cilj.xlsx> <izlaz.xlsx>
"""
import re
import sys
from pathlib import Path

import pandas as pd

SHEETS = ("G1_ plan usluga", "G2_ plan usluga")
HEADER_ROW = 2          # 1-based redak zaglavlja (PPZ, ShP, ELU, ID...)


def norm(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
        return ""
    v = str(v).strip()
    return v[:-2] if v.endswith(".0") else v


def keys_of(el, id_):
    el, id_ = norm(el).lower(), norm(id_)
    if not el or not id_:
        return []
    full = (re.sub(r"\s+", " ", el), id_)
    parts = [(p.strip(), id_) for p in re.split(r"[\r\n]+", el) if p.strip()]
    return [full] + [p for p in parts if p != full]


def source_map(path):
    """{sheet: {(el, id): ShP}} iz izvorne tablice."""
    out = {}
    for sh in SHEETS:
        df = pd.read_excel(path, sheet_name=sh, header=None, dtype=str)
        hdr = [norm(x) for x in df.iloc[HEADER_ROW - 1]]
        c_shp, c_el, c_id = hdr.index("ShP"), hdr.index("ELU"), hdr.index("ID")
        m = {}
        for _, r in df.iloc[HEADER_ROW:].iterrows():
            for k in keys_of(r[c_el], r[c_id]):
                m.setdefault(k, norm(r[c_shp]))
        out[sh] = m
    return out


def main():
    src, dst, out = (str(Path(a).resolve()) for a in sys.argv[1:4])
    smap = source_map(src)

    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    report = []
    try:
        wb = xl.Workbooks.Open(dst)
        for sh in SHEETS:
            ws = wb.Worksheets(sh)
            last_col = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
            hdr = [norm(ws.Cells(HEADER_ROW, c).Value) for c in range(1, last_col + 1)]
            if "ShP" not in hdr:
                c_ppz = hdr.index("PPZ") + 1
                ws.Columns(c_ppz + 1).Insert()          # novi stupac odmah iza PPZ (kao u izvoru)
                ws.Cells(HEADER_ROW, c_ppz + 1).Value = "ShP"
                hdr = [norm(ws.Cells(HEADER_ROW, c).Value) for c in range(1, last_col + 2)]
            c_shp, c_el, c_id = hdr.index("ShP") + 1, hdr.index("ELU") + 1, hdr.index("ID") + 1
            last_row = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
            filled = notfound = 0
            missing = []
            used = set()
            for r in range(HEADER_ROW + 1, last_row + 1):
                ks = keys_of(ws.Cells(r, c_el).Value, ws.Cells(r, c_id).Value)
                if not ks:
                    continue
                val = next((smap[sh][k] for k in ks if k in smap[sh]), None)
                if val is None:
                    notfound += 1
                    missing.append(f"{sh} red {r}: ELU {norm(ws.Cells(r, c_el).Value)} ID {norm(ws.Cells(r, c_id).Value)}")
                    continue
                used.update(k for k in ks if k in smap[sh])
                if val:
                    ws.Cells(r, c_shp).Value = val
                    filled += 1
            extra = sorted({k for k in smap[sh] if k not in used and smap[sh][k]})
            report.append((sh, filled, notfound, missing, extra))
        wb.SaveAs(out, 51)                      # 51 = xlsx
        wb.Close(False)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()

    for sh, filled, notfound, missing, extra in report:
        print(f"{sh}: upisano ShP={filled}, redaka bez para u izvoru={notfound}")
        for m in missing:
            print("   bez para:", m)
        if extra:
            print(f"   u izvoru, a nema u cilju (s vrijednoscu ShP): {len(extra)}", extra[:15])
    print("Spremljeno:", out)


if __name__ == "__main__":
    main()
