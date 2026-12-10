#!/usr/bin/env python3
"""
Upis serijskih brojeva u Word evidencijske liste (in/*.docx -> out/), varijanta
"sve otpremnice u jednom excelu".

  py -3.10 serijski_jedan.py [--datum "14. 12. 2026."] [--excel ...] [--serijski ...]

- data/serijski/excel.xlsx    : ELO, ID, OTPREMA (broj otpremnice); stupci se traze po zaglavlju
- data/serijski/serijski.xlsx : Broj dokumenta (= otpremnica), Opis materijala, Serijski broj
  (broj dokumenta s vodecim nulama 0080094042 = otpremnica 80094042)

Za svaki dokument "G<n> ELO <elo> – <id>.docx" uzimaju se sve otpremnice tog ELO-ID-a, a
serijski brojevi se upisuju pored predmeta po nazivu modela (isti matching kao serijski_split.py).
Datum (--datum) se upisuje iza "Datum isporuke:" na dnu; prazno = ne dira se.
Rezultat: out/*.docx + out/zastavice.xlsx (Sazetak, Upozorenja, Svi redci, Legenda).
"""
import argparse
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import serijski_split as core

MAIN_HEADERS = {
    "elo": ["ELO"],
    "id": ["ID"],
    "otpremnica": ["OTPREMA", "Otpremnica", "Broj otpremnice", "Otpremnice"],
    "tip": ["Tip opreme"],
}
SERIAL_HEADERS = {
    "doc": ["Broj dokumenta", "Otpremnica", "Broj otpremnice"],
    "opis": ["Opis materijala", "Opis", "Model", "Naziv"],
    "serial": ["Serijski broj", "Serijski", "Serial number", "Serial"],
}


def norm_doc(value):
    """Broj otpremnice/dokumenta bez vodecih nula i razmaka."""
    return core.clean_display(value).replace(" ", "").lstrip("0").casefold()


def find_header(ws, wanted):
    """{kljuc: indeks stupca} i redak zaglavlja; prvo tocan naziv, onda 'pocinje s'."""
    for row in range(1, min(ws.max_row, core.HEADER_SEARCH_MAX_ROWS) + 1):
        cells = {c: core.normalize_for_match(ws.cell(row, c).value) for c in range(1, ws.max_column + 1)}
        found = {}
        for key, names in wanted.items():
            for name in names:
                n = core.normalize_for_match(name)
                col = next((c for c, t in cells.items() if t == n), None) or \
                      next((c for c, t in cells.items() if t and t.startswith(n)), None)
                if col:
                    found[key] = col
                    break
        required = [k for k in wanted if k != "tip"]
        if all(k in found for k in required):
            return found, row
    raise ValueError(f"U '{ws.parent.path if hasattr(ws.parent, 'path') else ws.title}' nisu nadjena zaglavlja: "
                     f"{ {k: v for k, v in wanted.items()} }")


def configure_main_excel(path):
    wb = load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    cols, header_row = find_header(ws, MAIN_HEADERS)
    core.INPUT_EXCEL = Path(path)
    core.COL_ELO = get_column_letter(cols["elo"])
    core.COL_ID = get_column_letter(cols["id"])
    core.COL_OTPREMNICA = get_column_letter(cols["otpremnica"])
    core.COL_TIP = get_column_letter(cols["tip"]) if "tip" in cols else None
    core.START_ROW = header_row + 1
    return cols


def read_serials(path):
    """{otpremnica: [SerialRecord]} iz jedne tablice serijskih brojeva."""
    path = Path(path)
    wb = load_workbook(path, data_only=True)
    by_doc = defaultdict(list)
    for ws in wb.worksheets:
        try:
            cols, header_row = find_header(ws, SERIAL_HEADERS)
        except ValueError:
            continue
        for r in range(header_row + 1, ws.max_row + 1):
            doc = norm_doc(ws.cell(r, cols["doc"]).value)
            opis = core.clean_display(ws.cell(r, cols["opis"]).value)
            if not doc or not opis:
                continue
            for serial in core.split_lines(ws.cell(r, cols["serial"]).value):
                serial = core.clean_display(serial)
                if serial:
                    by_doc[doc].append(core.SerialRecord(opis, serial, path, ws.title, r))
    if not by_doc:
        raise ValueError(f"{path}: nema redaka sa zaglavljima {SERIAL_HEADERS}")
    return by_doc


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--datum", default="", help='Datum isporuke, npr. "14. 12. 2026." (prazno = ne upisuje se)')
    ap.add_argument("--excel", default=str(core.DATA_DIR / "excel.xlsx"), help="ELO-ID -> otpremnica")
    ap.add_argument("--serijski", default=None, help="tablica serijskih (default data/serijski/serijski.xlsx)")
    ap.add_argument("--in", dest="indir", default=str(core.INPUT_DOCX_DIR))
    ap.add_argument("--out", dest="outdir", default=str(core.OUTPUT_DIR))
    args = ap.parse_args()

    serial_path = args.serijski
    if not serial_path:   # serijski.xlsx / serijski.XLSX
        serial_path = next((p for p in core.DATA_DIR.glob("*") if p.name.casefold() == "serijski.xlsx"),
                           core.DATA_DIR / "serijski.xlsx")

    core.INPUT_DOCX_DIR = Path(args.indir)
    core.OUTPUT_DIR = Path(args.outdir)
    core.OUTPUT_FLAGS_EXCEL = core.OUTPUT_DIR / "zastavice.xlsx"

    configure_main_excel(args.excel)
    by_doc = read_serials(serial_path)

    def loader(otpremnica, _cache):
        recs = by_doc.get(norm_doc(otpremnica))
        if not recs:
            return [], ("NEMA_OTPREMNICE_U_SERIJSKIMA", f"Otpremnica {otpremnica} nije u {Path(serial_path).name}")
        return recs, None

    main_records = core.read_main_excel_records()
    index = core.build_main_index(main_records)
    flags, processed, skipped, rejected, docx_files, entries, matched = core.process_docx_files(
        index, serial_loader=loader, date_text=args.datum)

    # otpremnice iz tablice serijskih koje ne pripadaju nijednom dokumentu
    used_docs = {norm_doc(p) for r in main_records for p in core.split_otpremnice(r.otpremnica)}
    docs_of_docx = {norm_doc(o) for f in docx_files for o in core.doc_otpremnice(index, core.parse_docx_name(f), f.name)}
    for doc, recs in sorted(by_doc.items()):
        if doc not in docs_of_docx:
            where = "nema je u excel.xlsx" if doc not in used_docs else "nema Word dokumenta za taj ELO-ID u in/"
            flags.append(["", doc, "OTPREMNICA_BEZ_DOKUMENTA", "", f"{len(recs)} serijskih; {where}"])

    core.write_flags_workbook(flags, docx_files, processed, skipped, rejected, entries, matched)
    print(f"ELO-ID redaka u excelu: {len(main_records)} | otpremnica u serijskima: {len(by_doc)}")
    print(f"DOCX: {len(docx_files)} | spremljeno u {core.OUTPUT_DIR}/: {processed} | preskočeno (bez ijednog serijskog): {skipped} | nije otvoreno: {rejected}")
    print(f"Redaka opreme: {entries} | upisano serijskih: {matched}")
    print(f"Zastavice: {core.OUTPUT_FLAGS_EXCEL}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"GRESKA: {exc}", file=sys.stderr)
        raise
