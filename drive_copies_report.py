#!/usr/bin/env python3
"""
Izvjestaj: koje datoteke iz batcha (sortiranje_pdf/batches.json) vec postoje na Driveu,
bilo gdje u 'Skenirani dokumenti' (sve podmape, ukljucujuci Studeni 2026, _Skenovi od rujna_...).

Usporedba:
  - isto ime (bez obzira na velika/mala slova i .pdf/.PDF)
  - isti dokument (isti tip ELO/ELU, grupa, EL i ID; drugi nastavak npr. _evidencija)

  python drive_copies_report.py <batch_id>       -> out/kopije_na_driveu_batch<id>.xlsx
"""
import sys
import importlib.util
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

spec = importlib.util.spec_from_file_location("sf", Path(__file__).with_name("SORT_files.py"))
sf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sf)

OUT_DIR = Path("out")


def drive_index(svc):
    """Sve PDF datoteke pod DRIVE_ROOT_NAME: [(putanja, ime)]."""
    root = sf.find_drive_root(svc)
    out = []

    def walk(fid, path):
        for f in sf._list(svc, f"'{fid}' in parents and trashed = false"):
            if f["mimeType"] == sf.FOLDER_MIME:
                walk(f["id"], f"{path}/{f['name']}")
            elif f["name"].lower().endswith(".pdf"):
                out.append((path, f["name"]))
    walk(root, sf.DRIVE_ROOT_NAME)
    return out


def doc_key(name):
    p = sf.parse_pdf_filename(name)
    return p if p else None


def main():
    if len(sys.argv) < 2:
        sys.exit("Upotreba: python drive_copies_report.py <batch_id>")
    batch_id = int(sys.argv[1])
    db = sf.load_db()
    batch = sf.get_batch(db, batch_id)
    names = [r.rsplit("/", 1)[-1] for r in batch["files"]]

    svc = sf.drive_service()
    idx = drive_index(svc)
    print(f"Na Driveu pod '{sf.DRIVE_ROOT_NAME}': {len(idx)} PDF-ova")
    by_name, by_key = defaultdict(list), defaultdict(list)
    for path, n in idx:
        by_name[n.lower()].append(f"{path}/{n}")
        k = doc_key(n)
        if k:
            by_key[k].append(f"{path}/{n}")

    rows = []
    for n in names:
        same = by_name.get(n.lower(), [])
        k = doc_key(n)
        similar = [p for p in by_key.get(k, []) if p not in same] if k else []
        status = "VEC NA DRIVEU" if same else ("SLICAN DOKUMENT NA DRIVEU" if similar else "NOVO")
        rows.append((n, status, "\n".join(same), "\n".join(similar)))

    OUT_DIR.mkdir(exist_ok=True)
    out = OUT_DIR / f"kopije_na_driveu_batch{batch_id}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = f"Batch {batch_id}"
    ws.append(["Datoteka", "Status", "Isto ime na Driveu (putanja)", "Isti EL-ID, drugo ime (putanja)"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append(list(r))
    for col, w in zip("ABCD", (34, 26, 110, 110)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(out)

    for n, status, same, similar in rows:
        print(f"{status:26s} {n}")
        for p in (same.split("\n") if same else []) + (similar.split("\n") if similar else []):
            print(f"{'':26s}   - {p}")
    print(f"\nVec na Driveu: {sum(r[1] == 'VEC NA DRIVEU' for r in rows)}, "
          f"slican dokument: {sum(r[1].startswith('SLICAN') for r in rows)}, "
          f"novo: {sum(r[1] == 'NOVO' for r in rows)}")
    print(f"Izvjestaj: {out}")


if __name__ == "__main__":
    main()
