#!/usr/bin/env python3
"""
Premjesti stare aneks ELO PDF-ove (broj >= ANEKS_MIN) koji su na Driveu izvan 'Aneks ugovora 1'
u 'Aneks ugovora 1/ELO/G1|G2/'. Datoteke se PREMJESTAJU (isti ID i link), ne kopiraju.

Ne dira:
  - mape iz SKIP_FOLDERS (npr. '_Skenovi od rujna_' - to su namjerne kopije)
  - datoteke cije ime vec postoji u ciljnoj mapi (novija verzija je vec u aneksu) -> samo se prijave

  python aneks_move.py          -> suhi prolaz (samo popis)
  python aneks_move.py --move   -> premjesti; log s ID-evima za vracanje: out/aneks_move_log.csv
"""
import csv
import importlib.util
import sys
from pathlib import Path

spec = importlib.util.spec_from_file_location("sf", Path(__file__).with_name("SORT_files.py"))
sf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sf)

SKIP_FOLDERS = ("_Skenovi od rujna_",)
LOG = Path("out/aneks_move_log.csv")


def main():
    do_move = "--move" in sys.argv
    svc = sf.drive_service()
    root = sf.find_drive_root(svc)
    cache = {}
    aneks = sf.ensure_folder_path(svc, root, [sf.ANEKS_DRIVE_FOLDER], cache)
    targets = {g: sf.ensure_folder_path(svc, aneks, ["ELO", f"G{g}"], cache) for g in (1, 2)}
    in_target = {g: {f["name"].lower() for f in sf._list(svc, f"'{targets[g]}' in parents and trashed = false")}
                 for g in (1, 2)}

    found = []

    def walk(fid, path):
        for f in sf._list(svc, f"'{fid}' in parents and trashed = false"):
            if f["mimeType"] == sf.FOLDER_MIME:
                top_level = path == sf.DRIVE_ROOT_NAME
                if top_level and (f["name"] == sf.ANEKS_DRIVE_FOLDER or f["name"] in SKIP_FOLDERS):
                    continue
                walk(f["id"], f"{path}/{f['name']}")
                continue
            p = sf.parse_pdf_filename(f["name"])
            if p and p[0] == "ELO" and sf.is_aneks(p[0], p[2]):
                found.append((p[1], f["id"], f["name"], fid, path))
    walk(root, sf.DRIVE_ROOT_NAME)

    moved, conflicts, failed = [], [], []
    for g, file_id, name, parent, path in sorted(found, key=lambda x: (x[0], x[4], x[2])):
        where = path.removeprefix(sf.DRIVE_ROOT_NAME + "/") or "(korijen)"
        if name.lower() in in_target[g]:
            conflicts.append((g, name, where))
            continue
        if do_move:
            try:
                svc.files().update(fileId=file_id, addParents=targets[g], removeParents=parent,
                                   supportsAllDrives=True).execute()
            except Exception as e:
                failed.append((g, name, where, str(e).split('returned')[-1].strip()[:90]))
                continue
        in_target[g].add(name.lower())
        moved.append((g, file_id, name, where, parent, targets[g]))

    print(f"{'PREMJESTENO' if do_move else 'ZA PREMJESTANJE'}: {len(moved)}")
    by = {}
    for m in moved:
        by[(m[0], m[3])] = by.get((m[0], m[3]), 0) + 1
    for (g, w), n in sorted(by.items()):
        print(f"  {n:3d}  {w}  ->  {sf.ANEKS_DRIVE_FOLDER}/ELO/G{g}/")
    print(f"\nNIJE PREMJESTENO - isto ime vec postoji u {sf.ANEKS_DRIVE_FOLDER}/ELO/G<n>/ (stara kopija ostala na mjestu): {len(conflicts)}")
    for g, name, where in conflicts:
        print(f"  {where}/{name}")

    if failed:
        print(f"\nNEUSPJELO (Drive odbio, npr. drugi vlasnik): {len(failed)}")
        for g, name, where, err in failed:
            print(f"  {where}/{name}  ({err})")

    if do_move:
        LOG.parent.mkdir(exist_ok=True)
        with LOG.open("w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["grupa", "file_id", "datoteka", "stara_mapa", "stari_parent_id", "novi_parent_id"])
            w.writerows(moved)
        print(f"\nLog (za vracanje): {LOG}")


if __name__ == "__main__":
    main()
