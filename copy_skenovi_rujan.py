"""Kopira sve PDF-ove iz 'Skenirani dokumenti/' izmijenjene od 1.9.2026. (modifiedTime)
u 'Skenirani dokumenti/_Skenovi od rujna_/' uz zadrzavanje strukture mapa.

  python copy_skenovi_rujan.py          -> suhi prolaz (samo popis, nista ne kopira)
  python copy_skenovi_rujan.py --copy   -> stvarno kopiranje
"""
import csv
import json
import sys

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ["https://www.googleapis.com/auth/drive"]
ROOT_NAME = "Skenirani dokumenti"
DEST_NAME = "_Skenovi od rujna_"
CUTOFF = "2026-09-01T00:00:00"  # ukljucivo, lokalno vrijeme (CET/CEST ~ UTC+2)
CUTOFF_UTC = "2026-08-31T22:00:00.000Z"
FOLDER = "application/vnd.google-apps.folder"
SHORTCUT = "application/vnd.google-apps.shortcut"
FIELDS = ("nextPageToken, files(id, name, mimeType, modifiedTime, createdTime, owners(emailAddress), "
          "ownedByMe, capabilities(canCopy), shortcutDetails, trashed)")
COMMON = dict(supportsAllDrives=True, includeItemsFromAllDrives=True)


def service():
    creds = None
    try:
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)
    except FileNotFoundError:
        pass
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            creds = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES).run_local_server(port=0)
        with open("token.json", "w") as f:
            f.write(creds.to_json())
    return build("drive", "v3", credentials=creds)


def q_list(svc, q):
    out, token = [], None
    while True:
        r = svc.files().list(q=q, fields=FIELDS, pageSize=1000, pageToken=token, **COMMON).execute()
        out += r.get("files", [])
        token = r.get("nextPageToken")
        if not token:
            return out


def esc(s):
    return s.replace("\\", "\\\\").replace("'", "\\'")


def find_root(svc):
    hits = q_list(svc, f"name = '{esc(ROOT_NAME)}' and mimeType = '{FOLDER}' and trashed = false")
    if len(hits) != 1:
        print("Pronadeno mapa s imenom", ROOT_NAME, ":", [(h["id"], h.get("owners")) for h in hits])
        if not hits:
            sys.exit("Mapa nije pronadena!")
    return hits[0]


def walk(svc, folder_id, path, results, stats):
    for f in q_list(svc, f"'{folder_id}' in parents and trashed = false"):
        mt = f["mimeType"]
        if mt == SHORTCUT:
            sd = f.get("shortcutDetails", {})
            stats["shortcuts"].append(("/".join(path + [f["name"]]), sd.get("targetMimeType")))
            if sd.get("targetMimeType") == FOLDER:
                walk(svc, sd["targetId"], path + [f["name"]], results, stats)
                continue
            try:
                f = svc.files().get(fileId=sd["targetId"], fields=FIELDS.split("files(")[1][:-1], **COMMON).execute()
            except Exception as e:
                stats["errors"].append(("/".join(path + [f["name"]]), str(e)))
                continue
            mt = f["mimeType"]
        if mt == FOLDER:
            if not path and f["name"] == DEST_NAME:
                continue
            walk(svc, f["id"], path + [f["name"]], results, stats)
            continue
        is_pdf = mt == "application/pdf" or f["name"].lower().endswith(".pdf")
        if not is_pdf:
            stats["non_pdf"] += 1
            continue
        stats["pdf_total"] += 1
        if not f.get("ownedByMe"):
            stats["pdf_not_mine"] += 1
        if f["modifiedTime"] >= CUTOFF_UTC:
            results.append((path, f))


def dest_path(path):
    """'G1/x' -> 'ELO/G1/x';  'ELU skenirani dokumenti/G1/x' -> 'ELU/G1/x'."""
    if path and path[0] == "ELU skenirani dokumenti":
        return ["ELU"] + path[1:]
    return ["ELO"] + path


def write_old_table(results):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    rows = [(p, f) for p, f in results if f["createdTime"] < CUTOFF_UTC]
    wb = Workbook()
    ws = wb.active
    ws.title = "Dodano prije rujna"
    ws.append(["Tip", "Grupa", "Model (mapa)", "Datoteka", "Dodano (created)", "Izmijenjeno (modified)", "Vlasnik"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for p, f in rows:
        d = dest_path(p)
        ws.append([d[0], d[1] if len(d) > 1 else "", "/".join(d[2:]), f["name"],
                   f["createdTime"][:19].replace("T", " "), f["modifiedTime"][:19].replace("T", " "),
                   ",".join(o["emailAddress"] for o in f.get("owners", []))])
    for col, w in zip("ABCDEFG", (6, 7, 70, 45, 20, 20, 32)):
        ws.column_dimensions[col].width = w
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    wb.save("skenovi_rujan_dodano_prije.xlsx")
    print(f"Tablica 'dodano prije rujna, izmijenjeno nakon': {len(rows)} redaka -> skenovi_rujan_dodano_prije.xlsx")


def ensure_folder(svc, parent_id, name, cache):
    key = (parent_id, name)
    if key in cache:
        return cache[key]
    hits = q_list(svc, f"'{parent_id}' in parents and name = '{esc(name)}' and mimeType = '{FOLDER}' and trashed = false")
    if hits:
        fid = hits[0]["id"]
    else:
        fid = svc.files().create(body={"name": name, "mimeType": FOLDER, "parents": [parent_id]},
                                 fields="id", supportsAllDrives=True).execute()["id"]
    cache[key] = fid
    return fid


def main():
    do_copy = "--copy" in sys.argv
    svc = service()
    me = svc.about().get(fields="user(emailAddress)").execute()["user"]["emailAddress"]
    print("Prijavljen kao:", me)
    root = find_root(svc)
    print("Korijen:", root["name"], root["id"], "vlasnik:", [o["emailAddress"] for o in root.get("owners", [])])

    results, stats = [], {"pdf_total": 0, "pdf_not_mine": 0, "non_pdf": 0, "shortcuts": [], "errors": []}
    walk(svc, root["id"], [], results, stats)
    results.sort(key=lambda r: ("/".join(r[0]), r[1]["name"]))

    with open("skenovi_rujan_popis.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["putanja", "datoteka", "modified", "created", "vlasnik", "moj", "moze_kopirati"])
        for path, f in results:
            w.writerow(["/".join(path), f["name"], f["modifiedTime"], f["createdTime"],
                        ",".join(o["emailAddress"] for o in f.get("owners", [])),
                        f.get("ownedByMe"), f.get("capabilities", {}).get("canCopy")])

    not_mine = [r for r in results if not r[1].get("ownedByMe")]
    no_copy = [r for r in results if not r[1].get("capabilities", {}).get("canCopy", True)]
    owners = {}
    for _, f in not_mine:
        for o in f.get("owners", []):
            owners[o["emailAddress"]] = owners.get(o["emailAddress"], 0) + 1
    print(f"\nUkupno PDF-ova u stablu: {stats['pdf_total']} (tudih: {stats['pdf_not_mine']}), ostalih datoteka: {stats['non_pdf']}")
    print(f"PDF-ova izmijenjenih od {CUTOFF}: {len(results)}  (od toga tudih: {len(not_mine)})")
    print("Tudi vlasnici:", owners)
    print("Precaci:", len(stats["shortcuts"]), stats["shortcuts"][:10])
    print("Greske:", stats["errors"])
    print("NE MOGU KOPIRATI (zabrana kopiranja):", [("/".join(p), f["name"]) for p, f in no_copy])
    by_dir = {}
    for p, _ in results:
        by_dir["/".join(p)] = by_dir.get("/".join(p), 0) + 1
    print("\nPo mapama:")
    for d, n in sorted(by_dir.items()):
        print(f"  {n:4d}  {d}")

    write_old_table(results)

    if not do_copy:
        print("\nSuhi prolaz - nista nije kopirano. Popis: skenovi_rujan_popis.csv")
        return

    cache = {}
    dest_root = ensure_folder(svc, root["id"], DEST_NAME, cache)
    done = skipped = failed = 0
    for path, f in results:
        parent = dest_root
        for part in dest_path(path):
            parent = ensure_folder(svc, parent, part, cache)
        existing = q_list(svc, f"'{parent}' in parents and name = '{esc(f['name'])}' and trashed = false")
        if existing:
            skipped += 1
            continue
        try:
            svc.files().copy(fileId=f["id"], body={"name": f["name"], "parents": [parent], "modifiedTime": f["modifiedTime"]},
                             fields="id", supportsAllDrives=True).execute()
            done += 1
            print("OK  ", "/".join(path + [f["name"]]))
        except Exception as e:
            failed += 1
            print("FAIL", "/".join(path + [f["name"]]), e)
    print(f"\nKopirano: {done}, preskoceno (vec postoji): {skipped}, neuspjelo: {failed}")


if __name__ == "__main__":
    main()
