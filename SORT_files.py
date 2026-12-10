#!/usr/bin/env python3
"""
Sort PDF files (ELU or ELO) from 'out' into local folder structure mimicking drive.
For ELU: use Excel "CARNET_G1_G2_plan usluga_v0.13.xlsx" sheets "G1_ plan usluga"/"G2_ plan usluga".
For ELO: use Excel "CARNET_G1_G2_plan aneks_v0.10.xlsx" sheets "G1_ planiranje"/"G2_ planiranje".

Mape modela cita preko Google Drive API-ja (credentials.json / token.json),
pa radi i za mape koje su "Shared with me" i ne vide se na G:\\ disku.

  python SORT_files.py               -> sortira PDF_INPUT_DIR u sortiranje_pdf/<ELO|ELU>/<G1|G2>/<model>/
                                        i zapise novi batch u sortiranje_pdf/batches.json
  python SORT_files.py --push [id]    -> ucita batch (ili sve) u iste mape na Driveu; postojece
                                        dobiju novu verziju. Upise pushed_at. Log: sortiranje_pdf/push.log
  python SORT_files.py --copy [id]    -> bez uploada: vec postojece na Driveu -> sortiranje_pdf/modified/
                                        (bez strukture), nove -> sortiranje_pdf/new/ (sa strukturom)
  python SORT_files.py --push --copy [id] -> oboje
  python SORT_files.py --push --copy [id] --target "Studeni 2026"
                                     -> ucita u Skenirani dokumenti/Studeni 2026/<ELO|ELU>/<G1|G2>/<model>/
  python SORT_files.py --export <id>  -> PDF-ovi batcha u sortiranje_pdf/export_<id>/ (lokalno, inace s Drivea)
  python SORT_files.py --delete <id>  -> obrise lokalne datoteke batcha i batch iz baze (Drive se ne dira)
  python SORT_files.py --redo <id>    -> --delete pa ponovno sortiranje u isti batch ID
"""

import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
import difflib
import pandas as pd

from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

# ========== CONFIGURATION ==========
PDF_INPUT_DIR = "IN/"
OUTPUT_BASE = "sortiranje_pdf"

# Google Drive
CREDENTIALS_FILE = "credentials.json"
TOKEN_FILE = os.environ.get("DRIVE_TOKEN", "token.json")   # drugi racun: set DRIVE_TOKEN=token_toni.json
SCOPES = ["https://www.googleapis.com/auth/drive"]
DRIVE_ROOT_NAME = "Skenirani dokumenti"
DRIVE_ROOT_ID = None   # ako ima vise mapa s istim imenom, upisi ID ovdje
ELU_SUBFOLDER = "ELU skenirani dokumenti"

# Excel for ELU
EXCEL_ELU = "data/CARNET_G1_G2_plan usluga_v0.13.xlsx"
SHEETS_ELU = {
    1: "G1_ plan usluga",
    2: "G2_ plan usluga",
}

# ELU - vise izvora, prvi ima prednost (0-based: EL, ID, TIP). v0.14 ima stupac ShP (C) ispred ELU (D).
ELU_SOURCES = [
    ("data/CARNET_G1_G2_plan usluga_v0.15.xlsx", {1: "G1_ plan usluga", 2: "G2_ plan usluga"}, 3, 4, 6),
    ("data/CARNET_G1_G2_plan usluga_v0.13.xlsx", {1: "G1_ plan usluga", 2: "G2_ plan usluga"}, 2, 3, 5),
]

# Excel for ELO - vise izvora (plan + aneks), svaki sa svojim stupcima (0-based: EL, ID, TIP)
ELO_SOURCES = [
    ("data/CARNET_G1_G2_plan_v0.36.xlsx",     {1: "G1_ planiranje", 2: "G2_ planiranje"}, 3, 4, 7),
    ("data/CARNET_G1_G2_plan aneks_v0.12.xlsx", {1: "G1_ planiranje", 2: "G2_ planiranje"}, 2, 3, 6),
]

# ANEKS UGOVORA: ELO/ELU s brojem >= ANEKS_MIN idu u Skenirani dokumenti/<ANEKS_DRIVE_FOLDER>/
#   ELO -> ELO/G1|G2/            (ravno, bez mapa modela)
#   ELU -> ELU/G1|G2/<mapa modela> (samo mape iz ANEKS_ELU_FOLDERS, tip iz ELU_ANEKS_SOURCES)
# Lokalno: sortiranje_pdf/ANEKS/ELO/G1/ime.pdf  i  sortiranje_pdf/ANEKS/ELU/G1/<mapa>/ime.pdf
# Aneks se uvijek pusha u ANEKS_DRIVE_FOLDER (--target vrijedi samo za osnovni ugovor).
ANEKS_MIN = 800
ANEKS_DRIVE_FOLDER = "Aneks ugovora 1"
ANEKS_LOCAL = "ANEKS"
ELU_ANEKS_SOURCES = [
    ("data/CARNET_G1_G2_plan usluga aneks_v0.2.xlsx", {1: "G1_ planiranje", 2: "G2_ planiranje"}, 2, 3, 6),
]
ANEKS_ELU_FOLDERS = {1: ("15.1 ", "16.1 ", "17.1 "), 2: ("7.1 ", "10.1 ")}   # pocetak imena ELU mapa modela

# Column indices (0-based) - ELU tablica
COL_EL  = 2
COL_ID  = 3
COL_TIP = 5

REMOVE_PREFIX = "Multimedijska oprema - "
FUZZY_THRESHOLD = 0.2

# NOVO: uključi rekurzivno pretraživanje PDF‑ova
RECURSIVE_SEARCH = True
# ===================================

FOLDER_MIME = "application/vnd.google-apps.folder"
SHORTCUT_MIME = "application/vnd.google-apps.shortcut"
ALL_DRIVES = dict(supportsAllDrives=True, includeItemsFromAllDrives=True)


# ---------- Google Drive ----------
def drive_service():
    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
    if not creds or not creds.valid:
        refreshed = False
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
                refreshed = True
            except RefreshError:
                print("Token je istekao ili opozvan - otvaram Google prijavu u pregledniku...")
        if not refreshed:
            creds = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES).run_local_server(port=0)
        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())
    return build("drive", "v3", credentials=creds)


def _esc(s):
    return s.replace("\\", "\\\\").replace("'", "\\'")


def _list(svc, q):
    out, token = [], None
    while True:
        r = svc.files().list(q=q, pageSize=1000, pageToken=token,
                             fields="nextPageToken, files(id, name, mimeType, shortcutDetails)",
                             **ALL_DRIVES).execute()
        out += r.get("files", [])
        token = r.get("nextPageToken")
        if not token:
            return out


def drive_subfolders(svc, parent_id):
    """{ime_mape: id} za sve podmape (ukljucujuci precace na mape)."""
    res = {}
    for f in _list(svc, f"'{parent_id}' in parents and trashed = false "
                        f"and (mimeType = '{FOLDER_MIME}' or mimeType = '{SHORTCUT_MIME}')"):
        if f["mimeType"] == FOLDER_MIME:
            res[f["name"]] = f["id"]
        elif f.get("shortcutDetails", {}).get("targetMimeType") == FOLDER_MIME:
            res[f["name"]] = f["shortcutDetails"]["targetId"]
    return res


def find_drive_root(svc):
    if DRIVE_ROOT_ID:
        return DRIVE_ROOT_ID
    hits = _list(svc, f"name = '{_esc(DRIVE_ROOT_NAME)}' and mimeType = '{FOLDER_MIME}' and trashed = false")
    if not hits:
        sys.exit(f"Mapa '{DRIVE_ROOT_NAME}' nije pronadena na Driveu.")
    if len(hits) > 1:
        print(f"UPOZORENJE: {len(hits)} mapa '{DRIVE_ROOT_NAME}', koristim prvu. ID-evi: {[h['id'] for h in hits]}")
    return hits[0]["id"]


def load_model_folders(svc):
    """{('ELU'|'ELO', grupa): {ime mape modela: id}} (None ako grupa ne postoji)"""
    root_id = find_drive_root(svc)
    top = drive_subfolders(svc, root_id)
    elu = drive_subfolders(svc, top[ELU_SUBFOLDER]) if ELU_SUBFOLDER in top else {}
    result = {}
    for g in (1, 2):
        for ptype, parent in (("ELO", top), ("ELU", elu)):
            gid = parent.get(f"G{g}")
            if gid:
                sub = drive_subfolders(svc, gid)
                result[(ptype, g)] = {k: sub[k] for k in sorted(sub)}
            else:
                result[(ptype, g)] = None
    return result


# ---------- Parsiranje ----------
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
        re.compile(r'^(ELU)\s+G([12])\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)(?:_(?:evidencija|edukacija))\.pdf$', re.IGNORECASE),
        re.compile(r'^(ELO)\s+G([12])\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)(?:_(?:evidencija|edukacija))?\.pdf$', re.IGNORECASE),
        re.compile(r'^G([12])\s+ELO\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)(?:_(?:evidencija|edukacija))?(?:_\d+)?\.pdf$', re.IGNORECASE),
        re.compile(r'^G([12])\s+ELU\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)(?:_(?:evidencija|edukacija))?(?:_\d+)?\.pdf$', re.IGNORECASE),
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

def load_tip_lookup(excel_path, sheets_map, col_el=None, col_id=None, col_tip=None, multi=None):
    """{(grupa, el, id): tip}. multi (dict) skuplja kljuceve s vise razlicitih tipova (jedan ELO, vise opreme)."""
    COL_EL = col_el if col_el is not None else globals()["COL_EL"]
    COL_ID = col_id if col_id is not None else globals()["COL_ID"]
    COL_TIP = col_tip if col_tip is not None else globals()["COL_TIP"]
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
                if multi is not None and key in lookup and lookup[key] != tip_raw.strip():
                    multi.setdefault(key, {lookup[key]}).add(tip_raw.strip())
                lookup.setdefault(key, tip_raw.strip())      # prvi redak iz tablice vrijedi
    return lookup

def is_aneks(ptype, el):
    """ELO/ELU s brojem EL >= ANEKS_MIN (npr. '856', '133d' -> 133) pripada aneksu ugovora."""
    if ANEKS_MIN is None or ptype not in ("ELO", "ELU"):
        return False
    m = re.match(r"(\d+)", str(el))
    return bool(m) and int(m.group(1)) >= ANEKS_MIN


def is_aneks_rel(rel):
    return rel.startswith(ANEKS_LOCAL + "/")


def find_target_folder(tip, folders):
    """Vraca ime mape modela (s Drivea) koja odgovara tipu, ili None."""
    if not folders:
        return None

    norm_tip = normalize_name(tip)
    # Exact
    for folder in folders:
        if normalize_name(folder) == norm_tip:
            return folder
    # Substring
    for folder in folders:
        norm_folder = normalize_name(folder)
        if norm_tip in norm_folder or norm_folder in norm_tip:
            return folder
    # Fuzzy
    best_match = None
    best_score = 0.0
    for folder in folders:
        score = difflib.SequenceMatcher(None, norm_tip, normalize_name(folder)).ratio()
        if score > best_score:
            best_score = score
            best_match = folder
    if best_score >= FUZZY_THRESHOLD:
        return best_match
    return None


MODIFIED_DIR = "modified"   # --copy: PDF-ovi koji su vec bili na Driveu (bez strukture)
NEW_DIR = "new"             # --copy: PDF-ovi kojih nije bilo na Driveu (sa strukturom)
DB_FILE = "batches.json"    # baza batcheva, u OUTPUT_BASE


# ---------- Baza batcheva ----------
def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def db_path():
    return Path(OUTPUT_BASE) / DB_FILE


def load_db():
    p = db_path()
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return {"next_id": 1, "batches": []}


def save_db(db):
    db_path().parent.mkdir(parents=True, exist_ok=True)
    db_path().write_text(json.dumps(db, ensure_ascii=False, indent=2), encoding="utf-8")


def get_batch(db, batch_id):
    for b in db["batches"]:
        if b["id"] == batch_id:
            return b
    sys.exit(f"Batch {batch_id} ne postoji u {db_path()}. Postojeci: {[b['id'] for b in db['batches']]}")


def selected_batches(db, batch_id):
    return [get_batch(db, batch_id)] if batch_id is not None else list(db["batches"])


def files_of(batches):
    """Jedinstven popis datoteka (relativne putanje ELO|ELU/G<n>/<model>/ime.pdf), redom."""
    seen, out = set(), []
    for b in batches:
        for f in b["files"]:
            if f not in seen:
                seen.add(f)
                out.append(f)
    return out


def warn_untracked(db):
    base = Path(OUTPUT_BASE)
    tracked = set(files_of(db["batches"]))
    untracked = [p.relative_to(base).as_posix() for t in ("ELO", "ELU", ANEKS_LOCAL) if (base / t).is_dir()
                 for p in sorted((base / t).rglob("*.pdf"))
                 if p.relative_to(base).as_posix() not in tracked]
    if untracked:
        print(f"\nUPOZORENJE: {len(untracked)} PDF-ova u ELO/ELU nije ni u jednom batchu (ne obraduju se):")
        for u in untracked[:20]:
            print("  " + u)
        if len(untracked) > 20:
            print(f"  ... i jos {len(untracked) - 20}")


def split_rel(rel):
    """'ELO/G1/model/ime.pdf' -> ('ELO', 1, 'model', 'ime.pdf') ili None.
    Aneks: 'ANEKS/ELO/G1/ime.pdf' -> ('ELO', 1, None, 'ime.pdf'); 'ANEKS/ELU/G1/model/ime.pdf' -> ('ELU', 1, 'model', ...)."""
    parts = rel.split("/")
    if parts and parts[0] == ANEKS_LOCAL:
        if len(parts) == 4 and parts[1] == "ELO" and re.fullmatch(r"G[12]", parts[2]):
            return "ELO", int(parts[2][1]), None, parts[3]
        if len(parts) == 5 and parts[1] == "ELU" and re.fullmatch(r"G[12]", parts[2]):
            return "ELU", int(parts[2][1]), parts[3], parts[4]
        return None
    if len(parts) != 4 or parts[0] not in ("ELO", "ELU") or not re.fullmatch(r"G[12]", parts[1]):
        return None
    return parts[0], int(parts[1][1]), parts[2], parts[3]


ARCHIVE_DIRS = ("ELUS", "ELOS")   # lokalne arhive ranije sortiranih mapa (npr. ELUS/ELU3/G1/<model>/...)


def local_path(rel):
    """Lokalna datoteka za putanju iz baze ('ELU/G1/<model>/ime.pdf'). Ako je mapa ELU/ELO premjestena
    u arhivu (npr. sortiranje_pdf/ELUS/ELU3/G1/<model>/ime.pdf), nade je ondje (najnovija po izmjeni)."""
    base = Path(OUTPUT_BASE)
    p = base / rel
    if p.is_file():
        return p
    sp = split_rel(rel)
    if not sp:
        return p
    _, group, model, name = sp
    if model is None or is_aneks_rel(rel):
        return p
    hits = [c for a in ARCHIVE_DIRS if (base / a).is_dir()
            for c in (base / a).glob(f"*/G{group}/{glob_escape(model)}/{glob_escape(name)}") if c.is_file()]
    return max(hits, key=lambda c: c.stat().st_mtime) if hits else p


def glob_escape(s):
    return re.sub(r"([\[\]*?])", r"[\1]", s)


def find_on_drive(svc, model_folders, rel):
    """(folder_id, [postojece datoteke istog imena]) ili (None, [])."""
    ptype, group, model, name = split_rel(rel)
    if model is None:
        return None, []
    folder_id = (model_folders.get((ptype, group)) or {}).get(model)
    if not folder_id:
        return None, []
    return folder_id, _list(svc, f"'{folder_id}' in parents and name = '{_esc(name)}' and trashed = false")


def ensure_folder_path(svc, parent_id, parts, cache):
    """Vrati ID mape parent/parts[0]/parts[1]/...; mape koje ne postoje kreira."""
    fid = parent_id
    for part in parts:
        key = (fid, part)
        if key not in cache:
            hits = _list(svc, f"'{fid}' in parents and name = '{_esc(part)}' "
                              f"and mimeType = '{FOLDER_MIME}' and trashed = false")
            if hits:
                cache[key] = hits[0]["id"]
            else:
                cache[key] = svc.files().create(body={"name": part, "mimeType": FOLDER_MIME, "parents": [fid]},
                                                fields="id", supportsAllDrives=True).execute()["id"]
                print(f"  kreirana mapa: {part}")
        fid = cache[key]
    return fid


# ---------- Push / copy ----------
def push_to_drive(svc, model_folders, db, batch_id=None, upload=True, copy=False, target=None, only=None):
    """Obradi datoteke odabranog batcha (ili svih batcheva).
    upload: ucitava u istu mapu na Driveu; ako datoteka s istim imenom vec postoji,
            ucita novu verziju preko nje.
    target: ime mape unutar DRIVE_ROOT_NAME (npr. "Studeni 2026"); tada se ucitava u
            target/<ELO|ELU>/G<n>/<mapa modela>/ (mape se kreiraju), a glavne mape modela se ne diraju.
            "Vec bilo na Driveu" = postoji u glavnoj mapi modela ili u target mapi.
    copy:   vec postojece kopira u OUTPUT_BASE/modified/ (bez strukture),
            nove u OUTPUT_BASE/new/<ELO|ELU>/G<n>/<mapa modela>/. Postojece se prepisuju."""
    from googleapiclient.http import MediaFileUpload

    base = Path(OUTPUT_BASE)
    batches = selected_batches(db, batch_id)
    if not batches:
        sys.exit("Nema nijednog batcha u bazi - prvo pokreni sortiranje.")
    print(f"Obradujem batch(eve): {[b['id'] for b in batches]}")

    target_id, folder_cache = None, {}
    if target:
        top = drive_subfolders(svc, find_drive_root(svc))
        target_id = top.get(target)
        if not target_id:
            sys.exit(f"Mapa '{target}' ne postoji u '{DRIVE_ROOT_NAME}' na Driveu. Postojece: {sorted(top)}")
        print(f"Cilj: {DRIVE_ROOT_NAME}/{target}/<ELO|ELU>/<G1|G2>/<mapa modela>/")

    aneks_id = None
    if any(is_aneks_rel(r) for r in files_of(batches)):
        top_all = drive_subfolders(svc, find_drive_root(svc))
        aneks_id = top_all.get(ANEKS_DRIVE_FOLDER)
        if not aneks_id and upload:
            aneks_id = ensure_folder_path(svc, find_drive_root(svc), [ANEKS_DRIVE_FOLDER], folder_cache)
        print(f"Aneks: {DRIVE_ROOT_NAME}/{ANEKS_DRIVE_FOLDER}/<ELO|ELU>/<G1|G2>/...")

    stats = {'new': 0, 'existing': 0, 'skipped': 0, 'failed': 0}
    new_files, existing_files, problems = [], [], []

    rels = files_of(batches)
    if only:
        wanted = {o.strip().lower() for o in only}
        rels = [r for r in rels if r.rsplit("/", 1)[-1].lower() in wanted]
        missing = wanted - {r.rsplit("/", 1)[-1].lower() for r in rels}
        if missing:
            print(f"UPOZORENJE: --only datoteke nisu u odabranom batchu: {sorted(missing)}")
        print(f"--only: obradujem {len(rels)} datoteka")
    for rel in rels:
        pdf = local_path(rel)
        sp = split_rel(rel)
        if not sp:
            problems.append(f"Kriva putanja u bazi (ocekujem ELO|ELU/G1|G2/<model>/datoteka.pdf): {rel}")
            stats['skipped'] += 1
            continue
        ptype, group, model, name = sp
        if not pdf.is_file():
            problems.append(f"Nema lokalno: {rel}")
            stats['skipped'] += 1
            continue

        parsed = parse_pdf_filename(name)
        if not parsed:
            problems.append(f"Ime se ne moze procitati (ELO/ELU, grupa): {rel}")
            stats['skipped'] += 1
            continue
        if parsed[0] != ptype or parsed[1] != group:
            problems.append(f"NE ODGOVARA: datoteka je {parsed[0]} G{parsed[1]}, a mapa {ptype}/G{group}: {rel}")
            stats['skipped'] += 1
            continue

        aneks = is_aneks_rel(rel)
        folder_id, existing = find_on_drive(svc, model_folders, rel)
        if not folder_id and not aneks:
            problems.append(f"Mapa modela ne postoji na Driveu ({ptype}/G{group}): '{model}' -> {name}")
            stats['skipped'] += 1
            continue
        upload_folder, to_update = folder_id, existing
        dest_root, dest_parts = None, None
        if aneks:
            dest_root, dest_parts = aneks_id, [ptype, f"G{group}"] + ([model] if model else [])
        elif target_id:
            dest_root, dest_parts = target_id, [ptype, f"G{group}", model]
        if dest_root or aneks:
            try:
                upload_folder = ensure_folder_path(svc, dest_root, dest_parts, folder_cache) \
                    if upload and dest_root else None
            except Exception as e:
                stats['failed'] += 1
                problems.append(f"Ne mogu kreirati mapu {dest_parts} za {rel} ({e})")
                continue
            in_target = []
            if upload_folder:
                in_target = _list(svc, f"'{upload_folder}' in parents and name = '{_esc(name)}' and trashed = false")
            to_update = in_target
            existing = existing or in_target
        if len(to_update) > 1:
            problems.append(f"Na Driveu postoji {len(to_update)} datoteka istog imena, azuriram prvu: {rel}")

        try:
            if upload:
                media = MediaFileUpload(str(pdf), mimetype="application/pdf")
                if to_update:
                    svc.files().update(fileId=to_update[0]["id"], media_body=media,
                                       supportsAllDrives=True).execute()
                else:
                    svc.files().create(body={"name": name, "parents": [upload_folder]}, media_body=media,
                                       fields="id", supportsAllDrives=True).execute()
        except Exception as e:
            stats['failed'] += 1
            problems.append(f"Upload nije uspio: {rel} ({e})")
            continue

        if existing:
            stats['existing'] += 1
            existing_files.append(rel)
            print(f"{'Nova verzija' if upload else 'Vec na Driveu'}: {rel}")
            if copy:
                (base / MODIFIED_DIR).mkdir(parents=True, exist_ok=True)
                shutil.copy2(pdf, base / MODIFIED_DIR / name)
        else:
            stats['new'] += 1
            new_files.append(rel)
            print(f"{'Ucitano' if upload else 'Novo'}: {rel}")
            if copy:
                dst = base / NEW_DIR / Path(rel).parent
                dst.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pdf, dst / name)

    if upload:
        ts = now()
        for b in batches:
            b["pushed_at"] = ts
        save_db(db)

    title = "PUSH" if upload else "PROVJERA"
    summary = [f"=== {title} SUMMARY (batch: {batch_id if batch_id is not None else 'svi'}) ===",
               f"Novo (nije bilo na Driveu){', ucitano' if upload else ''}: {stats['new']}",
               f"Vec bilo na Driveu{', ucitana nova verzija' if upload else ''}: {stats['existing']}",
               f"Preskoceno: {stats['skipped']}",
               f"Neuspjelo: {stats['failed']}"]
    if copy:
        summary.append(f"Kopirano u {base / NEW_DIR} i {base / MODIFIED_DIR}")
    print("\n" + "\n".join(summary))
    if problems:
        print("\nProblemi:")
        for p in problems:
            print("  " + p)

    log = summary + ["", f"--- VEC BILO NA DRIVEU ({len(existing_files)}) ---"] + existing_files \
        + ["", f"--- NOVO ({len(new_files)}) ---"] + new_files \
        + ["", f"--- PROBLEMI ({len(problems)}) ---"] + problems
    (base / "push.log").write_text("\n".join(log), encoding="utf-8")
    print(f"\nLog: {base / 'push.log'}")
    warn_untracked(db)


# ---------- Export ----------
def export_batch(db, batch_id, get_svc):
    from googleapiclient.http import MediaIoBaseDownload

    base = Path(OUTPUT_BASE)
    batch = get_batch(db, batch_id)
    out = base / f"export_{batch_id}"
    svc = model_folders = None
    ok_local = ok_drive = failed = 0

    for rel in batch["files"]:
        sp = split_rel(rel)
        if not sp:
            print(f"UPOZORENJE: kriva putanja u bazi, preskacem: {rel}")
            failed += 1
            continue
        dst = out / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        src = local_path(rel)
        if src.is_file():
            shutil.copy2(src, dst)
            ok_local += 1
            continue
        try:
            if svc is None:
                svc, model_folders = get_svc()
            _, existing = find_on_drive(svc, model_folders, rel)
            if not existing:
                raise FileNotFoundError("nema ga na Driveu")
            with open(dst, "wb") as fh:
                dl = MediaIoBaseDownload(fh, svc.files().get_media(fileId=existing[0]["id"], supportsAllDrives=True))
                done = False
                while not done:
                    _, done = dl.next_chunk()
            ok_drive += 1
            print(f"S Drivea: {rel}")
        except Exception as e:
            if dst.exists() and dst.stat().st_size == 0:
                dst.unlink()
            print(f"UPOZORENJE: ne mogu nabaviti ni lokalno ni s Drivea: {rel} ({e})")
            failed += 1

    print(f"\n=== EXPORT batch {batch_id} -> {out} ===")
    print(f"Lokalno: {ok_local}, s Drivea: {ok_drive}, nije uspjelo: {failed}")


# ---------- Delete ----------
def remove_batch_files(db, batch_id):
    """Brise lokalne datoteke batcha (ELO/ELU, new/, modified/), osim onih koje su i u drugom batchu."""
    base = Path(OUTPUT_BASE)
    batch = get_batch(db, batch_id)
    others = {}
    for b in db["batches"]:
        if b["id"] != batch_id:
            for f in b["files"]:
                others.setdefault(f, b["id"])
    other_names = {f.rsplit("/", 1)[-1] for f in others}

    removed = kept = 0
    for rel in batch["files"]:
        if rel in others:
            print(f"Ostavljam (pripada i batchu {others[rel]}): {rel}")
            kept += 1
            continue
        name = rel.rsplit("/", 1)[-1]
        targets = [base / rel, base / NEW_DIR / rel]
        if name not in other_names:
            targets.append(base / MODIFIED_DIR / name)
        for t in targets:
            if t.is_file():
                t.unlink()
                for d in (t.parent, t.parent.parent, t.parent.parent.parent):  # prazne mape
                    if d.resolve() == base.resolve():
                        break
                    try:
                        d.rmdir()
                    except OSError:
                        break
        removed += 1
    print(f"Obrisano lokalno: {removed} datoteka, ostavljeno: {kept}")


def delete_batch(db, batch_id):
    batch = get_batch(db, batch_id)
    print(f"Batch {batch_id}: {len(batch['files'])} datoteka, sortirano {batch['sorted_at']}, pushano {batch['pushed_at']}")
    if input("Obrisati lokalne datoteke i batch iz baze? Drive se ne dira. [d/N] ").strip().lower() not in ("d", "da", "y"):
        print("Odustajem.")
        return
    remove_batch_files(db, batch_id)
    db["batches"] = [b for b in db["batches"] if b["id"] != batch_id]
    save_db(db)
    print(f"Batch {batch_id} obrisan iz {db_path()}.")


# ---------- Sortiranje ----------
def sort_pdfs(model_folders, db, batch_id=None):
    """Sortira PDF-ove iz PDF_INPUT_DIR. batch_id=None -> novi batch, inace prepise taj batch (redo)."""
    pdf_dir = Path(PDF_INPUT_DIR)
    if not pdf_dir.is_dir():
        sys.exit(f"Error: PDF input directory '{pdf_dir}' not found.")

    print("Loading ELU tips...")
    elu_tip = {}
    for path, sheets, c_el, c_id, c_tip in ELU_SOURCES:
        if not Path(path).exists():
            print(f"  (nema {path}, preskacem)")
            continue
        part = load_tip_lookup(path, sheets, c_el, c_id, c_tip)
        print(f"  {path}: {len(part)} entries")
        for k, v in part.items():
            elu_tip.setdefault(k, v)
    print(f"  ukupno {len(elu_tip)} ELU entries.")
    print("Loading ELO tips...")
    elo_tip, elo_multi = {}, {}
    for path, sheets, c_el, c_id, c_tip in ELO_SOURCES:
        part = load_tip_lookup(path, sheets, c_el, c_id, c_tip, multi=elo_multi)
        print(f"  {path}: {len(part)} entries")
        for k, v in part.items():
            elo_tip.setdefault(k, v)
    print(f"  ukupno {len(elo_tip)} ELO entries.")
    print("Loading ELU aneks tips...")
    elu_aneks_tip = {}
    for path, sheets, c_el, c_id, c_tip in ELU_ANEKS_SOURCES:
        part = load_tip_lookup(path, sheets, c_el, c_id, c_tip)
        print(f"  {path}: {len(part)} entries")
        for k, v in part.items():
            elu_aneks_tip.setdefault(k, v)

    if RECURSIVE_SEARCH:
        pdf_files = sorted(pdf_dir.rglob("*.pdf"))
        print(f"Searching recursively in '{pdf_dir}'")
    else:
        pdf_files = sorted(pdf_dir.glob("*.pdf"))
        print(f"Searching only in root of '{pdf_dir}'")
    print(f"Found {len(pdf_files)} PDF files.")

    output_base = Path(OUTPUT_BASE)
    output_base.mkdir(parents=True, exist_ok=True)

    stats = {'matched': 0, 'replaced': 0, 'no_tip': 0, 'no_folder': 0, 'invalid': 0}
    unmatched, batch_files = [], []

    for pdf_path in pdf_files:
        parsed = parse_pdf_filename(pdf_path.name)   # koristi samo ime datoteke
        if not parsed:
            unmatched.append(f"Invalid filename: {pdf_path.name}")
            stats['invalid'] += 1
            continue
        ptype, group, el, id_val = parsed
        key = (group, el, id_val)

        if is_aneks(ptype, el) and ptype == 'ELO':
            # aneks ELO: ravno u ANEKS/ELO/G<n>/ (bez mape modela)
            if key not in elo_tip:
                unmatched.append(f"ANEKS ELO nije u tablici (sortirano svejedno): {pdf_path.name}")
            local = output_base / ANEKS_LOCAL / "ELO" / f"G{group}"
        elif is_aneks(ptype, el) and ptype == 'ELU':
            tip = elu_aneks_tip.get(key)
            if not tip:
                unmatched.append(f"No tip for ANEKS ELU G{group} EL={el} ID={id_val} in {pdf_path.name}")
                stats['no_tip'] += 1
                continue
            allowed = [f for f in (model_folders.get(('ELU', group)) or {})
                       if f.startswith(ANEKS_ELU_FOLDERS.get(group, ()))]
            target = find_target_folder(tip, allowed)
            if not target:
                unmatched.append(f"No ANEKS ELU folder for tip '{tip}' ({pdf_path.name})")
                stats['no_folder'] += 1
                continue
            local = output_base / ANEKS_LOCAL / "ELU" / f"G{group}" / target
        else:
            tip = (elu_tip if ptype == 'ELU' else elo_tip).get(key)
            if not tip:
                unmatched.append(f"No tip for {ptype} G{group} EL={el} ID={id_val} in {pdf_path.name}")
                stats['no_tip'] += 1
                continue
            if ptype == 'ELO' and key in elo_multi:
                unmatched.append(f"VISE TIPOVA ({pdf_path.name}): {sorted(elo_multi[key])} "
                                 f"-> sortirano po prvom: '{tip}' - provjeri mapu")
            folders = model_folders.get((ptype, group))
            if folders is None:
                unmatched.append(f"Drive folder not found: {ptype} G{group}")
                stats['no_folder'] += 1
                continue
            target = find_target_folder(tip, folders)
            if not target:
                unmatched.append(f"No matching folder for tip '{tip}' ({ptype} {pdf_path.name})")
                stats['no_folder'] += 1
                continue
            local = output_base / ptype / f"G{group}" / target

        local.mkdir(parents=True, exist_ok=True)
        dst = local / pdf_path.name
        if dst.exists():
            stats['replaced'] += 1            # uvijek vrijedi najnovija verzija
        shutil.copy2(pdf_path, dst)
        rel = dst.relative_to(output_base).as_posix()
        if rel not in batch_files:
            batch_files.append(rel)
        stats['matched'] += 1
        print(f"Copied: {pdf_path.name} -> {local.relative_to(output_base)}")

    if batch_id is None:
        if batch_files:
            batch_id = db["next_id"]
            db["next_id"] += 1
            db["batches"].append({"id": batch_id, "sorted_at": now(), "pushed_at": None,
                                  "source": str(PDF_INPUT_DIR), "files": batch_files})
    else:
        b = get_batch(db, batch_id)
        b.update(sorted_at=now(), pushed_at=None, source=str(PDF_INPUT_DIR), files=batch_files)
    save_db(db)

    print("\n=== SUMMARY ===")
    print(f"Total: {len(pdf_files)}")
    print(f"Matched: {stats['matched']} (od toga prepisano starijih verzija: {stats['replaced']})")
    print(f"No tip: {stats['no_tip']}")
    print(f"No folder: {stats['no_folder']}")
    print(f"Invalid filename: {stats['invalid']}")
    if batch_id is not None:
        print(f"Batch: {batch_id} ({len(batch_files)} datoteka) -> {db_path()}")
    else:
        print("Nista nije sortirano - batch nije kreiran.")
    if unmatched:
        log = output_base / "unmatched.log"
        log.write_text("\n".join(unmatched), encoding='utf-8')
        print(f"Unmatched details saved to {log}")


def main():
    ap = argparse.ArgumentParser(description="Sortiranje ELO/ELU PDF-ova i push na Google Drive.")
    ap.add_argument("--push", action="store_true", help="ucitaj batch (ili sve) na Drive")
    ap.add_argument("--only", nargs="+", metavar="DATOTEKA",
                    help="uz --push/--copy: obradi samo ove datoteke iz batcha (ime .pdf)")
    ap.add_argument("--target", metavar="MAPA",
                    help=f"ucitaj u {DRIVE_ROOT_NAME}/MAPA/<ELO|ELU>/<G1|G2>/<model>/ umjesto u glavne mape modela")
    ap.add_argument("--copy", action="store_true", help="kopiraj batch (ili sve) u new/ i modified/")
    ap.add_argument("batch", nargs="?", type=int, help="ID batcha za --push/--copy (bez broja: svi)")
    ap.add_argument("--export", type=int, metavar="BATCH", help="izvezi PDF-ove batcha u sortiranje_pdf/export_<id>/")
    ap.add_argument("--delete", type=int, metavar="BATCH", help="obrisi lokalne datoteke batcha i batch iz baze")
    ap.add_argument("--redo", type=int, metavar="BATCH", help="obrisi batch lokalno i ponovno sortiraj u isti ID")
    args = ap.parse_args()

    actions = [a for a in ("export", "delete", "redo") if getattr(args, a) is not None]
    if len(actions) > 1 or (actions and (args.push or args.copy)):
        sys.exit("--export, --delete, --redo i --push/--copy ne mogu se kombinirati.")
    if args.batch is not None and not (args.push or args.copy):
        sys.exit("Broj batcha bez --push/--copy nema smisla (za ostalo koristi --export/--delete/--redo <id>).")

    db = load_db()

    if args.delete is not None:
        delete_batch(db, args.delete)
        return

    cache = {}

    def connect():
        if not cache:
            print("Connecting to Google Drive...")
            svc = drive_service()
            me = svc.about().get(fields="user(emailAddress)").execute()["user"]["emailAddress"]
            print(f"  Logged in as {me}")
            mf = load_model_folders(svc)
            for (ptype, g), names in sorted(mf.items()):
                print(f"  {ptype} G{g}: {'NIJE PRONADENO' if names is None else f'{len(names)} mapa modela'}")
            cache["v"] = (svc, mf)
        return cache["v"]

    if args.export is not None:
        export_batch(db, args.export, connect)
        return

    if args.push or args.copy:
        svc, mf = connect()
        push_to_drive(svc, mf, db, args.batch, upload=args.push, copy=args.copy, target=args.target, only=args.only)
        return

    _, mf = connect()
    if args.redo is not None:
        b = get_batch(db, args.redo)
        if b.get("source") and Path(b["source"]).resolve() != Path(PDF_INPUT_DIR).resolve():
            print(f"UPOZORENJE: batch {args.redo} je sortiran iz '{b['source']}', a sada citam iz '{PDF_INPUT_DIR}'.")
        remove_batch_files(db, args.redo)
        sort_pdfs(mf, db, batch_id=args.redo)
    else:
        sort_pdfs(mf, db)


if __name__ == "__main__":
    main()
