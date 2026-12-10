#!/usr/bin/env python3
"""
Provjera za fakturiranje: ima li svaka ELO lista (PDF na Driveu) navedene SVE tipove opreme
koje tablica aneksa ima za taj ELO-ID (i iste kolicine, gdje se mogu procitati).

- PDF-ovi: Skenirani dokumenti/Aneks ugovora 1/ELO/G1|G2 (preuzimaju se s Drivea)
- OCR: OCR.space preko PDFscanner.ocr_image_from_api, prva 2 stranice; tekst se sprema u cache
- Tablica: aneks v0.10 (sheetovi G1_ planiranje / G2_ planiranje), stupci se traze po zaglavlju

  python aneks_verify.py <tablica_aneksa.xlsx>      -> out/provjera_aneks_ELO.xlsx
"""
import importlib.util
import io
import json
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from pdf2image import convert_from_bytes
from googleapiclient.http import MediaIoBaseDownload

HERE = Path(__file__).parent


def load(name, file):
    spec = importlib.util.spec_from_file_location(name, HERE / file)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


sf = load("sf", "SORT_files.py")
ps = load("ps", "PDFscanner.py")

SHEETS = {1: "G1_ planiranje", 2: "G2_ planiranje"}
CACHE = Path("sortiranje_pdf/_ocr_cache_aneks_verify.json")
OUT = Path("out/provjera_aneks_ELO.xlsx")
PAGES = 2
CHECK_QTY = False   # kolicina iz OCR-a nije pouzdana (naziv se ponavlja u recenicama) - provjeravaju se samo tipovi
PREFIX = "multimedijska oprema - "


def norm_text(s):
    s = unicodedata.normalize("NFKD", ps.normalize_ocr(str(s or ""))).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def type_key(t):
    t = str(t or "").strip()
    if t.lower().startswith(PREFIX):
        t = t[len(PREFIX):]
    return norm_text(t)


def read_table(path):
    rows = defaultdict(list)          # (g, elo, id) -> [(tip, kolicina, ppz, excel_red)]
    for g, sh in SHEETS.items():
        df = pd.read_excel(path, sheet_name=sh, header=None, dtype=str)
        hdr_i = next(i for i in range(6) if "ID" in [str(x).strip() for x in df.iloc[i]])
        hdr = [str(x).strip() for x in df.iloc[hdr_i]]
        c_ppz, c_el, c_id = hdr.index("PPZ"), hdr.index("ELO"), hdr.index("ID")
        c_tip = next(i for i, h in enumerate(hdr) if h.startswith("Tip opreme"))
        c_kol = next(i for i, h in enumerate(hdr) if h.startswith("Aneks"))
        for i, r in df.iloc[hdr_i + 1:].iterrows():
            if pd.isna(r[c_el]) or pd.isna(r[c_id]):
                continue
            for el in re.split(r"[\r\n]+", str(r[c_el])):
                if el.strip():
                    rows[(g, el.strip().lower(), str(r[c_id]).strip().removesuffix(".0"))].append(
                        (str(r[c_tip]).strip(), "" if pd.isna(r[c_kol]) else str(r[c_kol]).strip().removesuffix(".0"),
                         "" if pd.isna(r[c_ppz]) else str(r[c_ppz]).strip(), i + 1))
    return rows


def download(svc, fid):
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, svc.files().get_media(fileId=fid, supportsAllDrives=True))
    done = False
    while not done:
        _, done = dl.next_chunk()
    return buf.getvalue()


ALIASES = {"motorizirani": "motorizani"}   # na samim listama pise "Motorizani stalak za zaslone"


def variants(tkey):
    out = {tkey}
    for a, b in ALIASES.items():
        out |= {v.replace(a, b) for v in list(out)}
    return out


def fuzzy_in(needle, hay, thr=0.9):
    """needle (normaliziran) se pojavljuje u hay tocno ili gotovo tocno (OCR greske)."""
    if any(v in hay for v in variants(needle)):
        return True
    from difflib import SequenceMatcher
    nw, hw = needle.split(), hay.split()
    k = len(nw)
    for i in range(0, max(1, len(hw) - k + 1)):
        if SequenceMatcher(None, needle, " ".join(hw[i:i + k])).ratio() >= thr:
            return True
    return False


def count_occ(needle, hay):
    return sum(len(re.findall(r"(?<![a-z0-9])" + re.escape(v) + r"(?![a-z0-9])", hay)) for v in variants(needle))


def short_name(tkey):
    # 'Projektor ... Tip 2': OCR u tablici serijskih brojeva prelomi broj tipa u novi red
    return re.sub(r" tip \d+( i tip \d+)?$", "", tkey)


def item_count(text_norm, tkey):
    """Broj stavki u tablici serijskih brojeva: pojave kratkog naziva umanjene za pojave s prefiksom
    'multimedijska oprema' (tablica Model i recenica '... se sastoji od')."""
    short = short_name(tkey)
    return count_occ(short, text_norm) - count_occ("multimedijska oprema " + short, text_norm)


def main():
    table_path = sys.argv[1]
    table = read_table(table_path)
    all_types = {type_key(t) for v in table.values() for t, *_ in v}
    cache = json.loads(CACHE.read_text(encoding="utf-8")) if CACHE.exists() else {}

    svc = sf.drive_service()
    root = sf.find_drive_root(svc)
    aneks = sf.drive_subfolders(svc, root)[sf.ANEKS_DRIVE_FOLDER]
    elo = sf.drive_subfolders(svc, aneks)["ELO"]
    files = []
    for gname, gid in sorted(sf.drive_subfolders(svc, elo).items()):
        files += [(gname, f) for f in sf._list(svc, f"'{gid}' in parents and trashed = false and mimeType != '{sf.FOLDER_MIME}'")]
    print(f"PDF-ova u {sf.ANEKS_DRIVE_FOLDER}/ELO: {len(files)}", flush=True)

    # broj stranica svakog PDF-a (kolicina se provjerava samo ako je tablica serijskih brojeva cijela u procitanim stranicama)
    pages_total = cache.get("_pages", {})
    for gname, f in files:
        if f["id"] not in pages_total:
            from PyPDF2 import PdfReader
            pages_total[f["id"]] = len(PdfReader(io.BytesIO(download(svc, f["id"]))).pages)
    cache["_pages"] = pages_total
    CACHE.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    results = []
    for n, (gname, f) in enumerate(sorted(files, key=lambda x: x[1]["name"])):
        name = f["name"]
        p = sf.parse_pdf_filename(name)
        key = (p[1], p[2], p[3]) if p else None
        texts = []
        for page in range(1, PAGES + 1):
            ck = f"{f['id']}#{page}"
            if ck not in cache:
                if page == 1 or "pdf" not in locals():
                    pdf = download(svc, f["id"])
                imgs = convert_from_bytes(pdf, dpi=200, first_page=page, last_page=page)
                if not imgs:
                    cache[ck] = ""
                    continue
                cache[ck] = ps.ocr_image_from_api(imgs[0])
                CACHE.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
            texts.append(cache[ck])
        tn = norm_text(" ".join(texts))
        rows = table.get(key, []) if key else []
        expected = {}
        for t, kol, ppz, red in rows:
            expected.setdefault(type_key(t), [t, 0, ppz, []])
            try:
                expected[type_key(t)][1] += int(kol or 0)
            except ValueError:
                pass
            expected[type_key(t)][3].append(red)
        missing, qty_diff = [], []
        for tk, (t, kol, ppz, reds) in expected.items():
            if not fuzzy_in(tk, tn):
                missing.append(t)
            elif CHECK_QTY and kol and pages_total.get(f["id"], 99) <= PAGES:
                same_short = [e for e in expected if short_name(e) == short_name(tk)]
                q = item_count(tn, tk)
                if q > 0 and len(same_short) == 1 and q != kol:
                    qty_diff.append(f"{t}: tablica {kol}, na listi {q} stavki")
        # tip koji je u tablici 'Model' na listi (puni naziv s prefiksom), a nema ga u tablici za taj ELO
        extra = [t for t in all_types if t and t not in expected
                 and count_occ("multimedijska oprema " + t, tn) > 0
                 and not any(t in e for e in expected)]
        ppzs = sorted({r[2] for r in rows if r[2]}) or ["-"]
        if not rows:
            status = "NEMA U TABLICI"
        elif missing or extra:
            status = "PROVJERI TIP"
        elif qty_diff:
            status = "PROVJERI KOLICINU"
        else:
            status = "OK"
        results.append((status, gname, name, ", ".join(ppzs), len(rows),
                        "; ".join(f"{v[0]} ({v[1]})" for v in expected.values()),
                        "; ".join(missing), "; ".join(sorted(extra)), "; ".join(qty_diff),
                        ", ".join(str(r) for v in expected.values() for r in v[3])))
        if (n + 1) % 20 == 0:
            print(f"  {n + 1}/{len(files)}", flush=True)

    OUT.parent.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Provjera ELO aneks"
    ws.append(["Status", "Grupa", "Datoteka", "PPZ u tablici", "Redaka u tablici",
               "Tipovi u tablici (kolicina)", "NEMA NA LISTI", "Na listi, a nema u tablici", "Razlika kolicine",
               "Redci u Excelu"])
    for c in ws[1]:
        c.font = Font(bold=True)
    fill = {"OK": "E2EFDA", "PROVJERI TIP": "F8CBAD", "PROVJERI KOLICINU": "FCE4D6", "NEMA U TABLICI": "FFF2CC"}
    order = {"PROVJERI TIP": 0, "PROVJERI KOLICINU": 1, "NEMA U TABLICI": 2, "OK": 3}
    for r in sorted(results, key=lambda r: (order[r[0]], r[1], r[2])):
        ws.append(list(r))
        ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=fill[r[0]])
    for col, w in zip("ABCDEFGHIJ", (14, 6, 24, 10, 8, 80, 45, 45, 40, 18)):
        ws.column_dimensions[col].width = w
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    wb.save(OUT)
    cnt = defaultdict(int)
    for r in results:
        cnt[r[0]] += 1
    print("Rezultat:", dict(cnt), "| OCR zahtjeva:", ps.request_count)
    print("Izvjestaj:", OUT)


if __name__ == "__main__":
    main()
