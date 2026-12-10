"""
mail_serijski.py - skupi Word ELO liste iz POSLANIH Gmail mailova za jednu ustanovu
i iz njihovih tablica izvuce Model + Serijski broj u Excel.

  python mail_serijski.py --ustanova "Sveučilište u Dubrovniku"
  python mail_serijski.py --ustanova "Sveučilište u Dubrovniku" --racun holewithair
  python mail_serijski.py --id 3990                      (izravno po ID-u ustanove)
  python mail_serijski.py --ustanova "..." --alias 3390=3990   (Word s krivim ID-om u imenu, npr. "697-3390")
  python mail_serijski.py --ustanova "..." --samo-lokalno (bez Gmaila, samo docx koji su vec u in/)

Koraci:
  1. Iz najnovijih plan tablica (data/ i in/, listovi G1_/G2_ planiranje) nade ID-eve ustanove.
  2. Gmail: poslani mailovi s .docx/.zip/.rar/.7z/.eml prilozima -> .docx izravno, iz arhiva (WinRAR za rar/7z)
     i iz proslijedenih mailova. Skinuti prilozi se cuvaju u mail_cache/ (drugo pokretanje je brzo).
  3. Uzme samo ELO datoteke cije ime je "G1 ELO 123a-3990" ili "ELO G1 123a-3990" (redoslijed G/ELO svejedno)
     i ciji ID pripada ustanovi. Sprema ih u in/ (isti sadrzaj se sprema samo jednom).
  4. Iz svake tablice koja ima stupce "Model" i "Serijski" cita retke.
     Ako za istu ELO listu postoji vise razlicitih Wordova, u tablicu ide najnoviji poslani.
  5. out/serijski_<ustanova>.xlsx: list "Serijski" (Grupa, ELO, ID, Model, Serijski) + list "Datoteke" (porijeklo, napomene).

Prijava: prvi put otvori Google prijavu u pregledniku; odaberi racun ciji Sent se pretrazuje.
Token se sprema u token_gmail_<racun>.json (Drive tokeni se ne diraju). Treba samo gmail.readonly.
"""
import argparse
import base64
import email
import email.header
import email.utils
import glob
import hashlib
import shutil
import io
import os
import re
import subprocess
import sys
import tempfile
import time
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

CREDENTIALS_FILE = "credentials.json"
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]
GMAIL_QUERY = "in:sent (filename:docx OR filename:zip OR filename:rar OR filename:7z OR filename:eml)"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# "G1 ELO 123a-3990", "ELO G2 28d - 3990", "G1ELO 5-137 (1)", "ELO_G1_66-3990" ...
ELO_NAME = re.compile(
    r"^\s*(?:G\s*(?P<g1>[12])[\s_-]*ELO|ELO[\s_-]*G\s*(?P<g2>[12]))[\s_-]+"
    r"(?P<elo>\d+[a-z]?)\s*[-–—_]\s*(?P<id>\d+)\b",
    re.IGNORECASE)


# ---------- pomocne ----------
def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def parse_elo_name(filename):
    """'ELO G1 513a-3990 (2).docx' -> (1, '513a', '3990') ili None."""
    m = ELO_NAME.match(Path(filename).stem)
    if not m:
        return None
    return int(m.group("g1") or m.group("g2")), m.group("elo").lower(), m.group("id")


def elo_sort_key(g, elo):
    m = re.match(r"(\d+)(.*)", elo)
    return (g, int(m.group(1)), m.group(2)) if m else (g, 10**9, elo)


# ---------- ustanova -> ID ----------
def latest(pattern):
    def ver(p):
        m = re.search(r"_v(\d+)\.(\d+)", p)
        return (int(m.group(1)), int(m.group(2))) if m else (0, 0)
    files = [f for f in glob.glob(pattern) if not os.path.basename(f).startswith("~$")]
    return max(files, key=ver) if files else None


def ids_for_ustanova(ustanova):
    """{ID: ime ustanove} iz najnovije osnovne i aneks plan tablice (data/ i in/)."""
    sources = []
    for pat in ("CARNET_G1_G2_plan_v*.xlsx", "CARNET_G1_G2_plan aneks_v*.xlsx"):
        cands = [f for f in (latest(f"data/{pat}"), latest(f"in/{pat}")) if f]
        if cands:
            sources.append(max(cands, key=lambda p: tuple(map(int, re.search(r"_v(\d+)\.(\d+)", p).groups()))))
    want = norm(ustanova)
    found = {}
    for src in sources:
        wb = load_workbook(src, read_only=True, data_only=True)
        for sh in wb.sheetnames:
            if not re.match(r"G[12]_\s*planiranje", sh):
                continue
            rows = wb[sh].iter_rows(values_only=True)
            hdr = None
            for i, r in enumerate(rows):
                if hdr is None:
                    cells = [norm(c) for c in r]
                    if "id" in cells and "ustanove" in cells:
                        hdr = (cells.index("id"), cells.index("ustanove"))
                    elif i > 5:
                        break
                    continue
                id_, ust = r[hdr[0]], r[hdr[1]]
                if id_ is None or not ust or want not in norm(ust):
                    continue
                found[str(id_).strip().removesuffix(".0")] = str(ust).strip()
        print(f"  {src}")
    return found


# ---------- Word ----------
def cell_text(tc):
    parts = []
    for p in tc.iter(f"{W}p"):
        t = re.sub(r"\s+", " ", "".join(x.text or "" for x in p.iter(f"{W}t")).replace("\xa0", " ")).strip()
        if t:
            parts.append(t)
    out = ""
    for t in parts:          # "GG0912-" + "251539070" -> bez razmaka
        out += t if (not out or out.endswith("-")) else " " + t
    return out.strip()


def table_rows(tbl):
    """Retci kao liste teksta, gridSpan se razvije da indeksi stupaca budu poravnati."""
    rows = []
    for tr in tbl.findall(f"{W}tr"):
        row = []
        for tc in tr.findall(f"{W}tc"):
            span = tc.find(f"{W}tcPr/{W}gridSpan")
            n = int(span.get(f"{W}val")) if span is not None else 1
            row += [cell_text(tc)] * n
        rows.append(row)
    return rows


def read_model_serial(path):
    """[(model, serijski)] iz svih tablica koje imaju stupce Model i Serijski."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    out = []
    for tbl in root.iter(f"{W}tbl"):
        rows = table_rows(tbl)
        for hi, row in enumerate(rows):
            low = [norm(c) for c in row]
            mi = next((i for i, c in enumerate(low) if c.startswith("model")), None)
            si = next((i for i, c in enumerate(low) if "serijski" in c), None)
            if mi is not None and si is not None:
                for r in rows[hi + 1:]:
                    model = r[mi] if mi < len(r) else ""
                    ser = r[si] if si < len(r) else ""
                    if model or ser:
                        out.append((model, ser))
                break
    return out


# ---------- Gmail ----------
def gmail_service(racun):
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    token = f"token_gmail_{racun}.json"
    creds = Credentials.from_authorized_user_file(token, SCOPES) if os.path.exists(token) else None
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                creds = None
        if not creds or not creds.valid:
            print(f"Otvaram Google prijavu - odaberi racun za '{racun}'...")
            creds = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES).run_local_server(port=0)
        with open(token, "w") as f:
            f.write(creds.to_json())
    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def _hdr(headers, name):
    return next((h["value"] for h in headers if h["name"].lower() == name), "")


ARCHIVE_EXT = (".zip", ".rar", ".7z")
WINRAR = next((x for x in (r"C:\Program Files\WinRAR\WinRAR.exe", r"C:\Program Files (x86)\WinRAR\WinRAR.exe")
               if os.path.exists(x)), None)
CACHE_DIR = Path("mail_cache")      # skinuti prilozi (po id-u poruke + ime), da drugi put ne ide opet na Gmail


def _docx_from_archive(name, data, depth=0):
    """[(ime, bytes)] .docx iz zip/rar/7z (i arhive u arhivi, i .eml u arhivi). Ostalo se ne raspakirava."""
    if depth > 3:
        return []
    low = name.lower()
    out = []
    if low.endswith(".zip"):
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile:
            return []
        for info in z.infolist():
            fn = info.filename
            if not (info.flag_bits & 0x800):          # stari zip bez UTF-8 zastavice -> Windows imena
                try:
                    fn = fn.encode("cp437").decode("cp852")
                except (UnicodeEncodeError, UnicodeDecodeError):
                    pass
            base = fn.replace("\\", "/").split("/")[-1]
            bl = base.lower()
            if bl.endswith(".docx") and not base.startswith("~$"):
                out.append((base, z.read(info)))
            elif bl.endswith(ARCHIVE_EXT):
                out += _docx_from_archive(base, z.read(info), depth + 1)
            elif bl.endswith(".eml"):
                out += _docx_from_eml(z.read(info), depth + 1)
    elif low.endswith((".rar", ".7z")):
        if not WINRAR:
            print(f"    UPOZORENJE: nema WinRAR-a, preskacem {name}")
            return []
        with tempfile.TemporaryDirectory() as tmp:
            arc = Path(tmp) / ("a" + Path(low).suffix)
            arc.write_bytes(data)
            dest = Path(tmp) / "x"; dest.mkdir()
            # samo .docx/.zip/.rar/.7z/.eml, bez lozinke, tiho
            subprocess.run([WINRAR, "x", "-ibck", "-inul", "-y", "-p-", str(arc),
                            "*.docx", "*.zip", "*.rar", "*.7z", "*.eml", str(dest) + os.sep],
                           timeout=300, check=False)
            for f in dest.rglob("*"):
                if not f.is_file():
                    continue
                fl = f.name.lower()
                if fl.endswith(".docx") and not f.name.startswith("~$"):
                    out.append((f.name, f.read_bytes()))
                elif fl.endswith(ARCHIVE_EXT):
                    out += _docx_from_archive(f.name, f.read_bytes(), depth + 1)
                elif fl.endswith(".eml"):
                    out += _docx_from_eml(f.read_bytes(), depth + 1)
    return out


def _docx_from_eml(raw, depth=0):
    """[(ime, bytes)] .docx priloga iz sirovog .eml (rekurzivno: ugnijezdeni mailovi i arhive)."""
    out = []
    msg = email.message_from_bytes(raw)
    for part in msg.walk():
        fn = part.get_filename()
        if not fn:
            continue
        fn = str(email.header.make_header(email.header.decode_header(fn)))
        data = part.get_payload(decode=True) or b""
        low = fn.lower()
        if low.endswith(".docx"):
            out.append((fn, data))
        elif low.endswith(".eml") and depth < 3:
            out += _docx_from_eml(data, depth + 1)
        elif low.endswith(ARCHIVE_EXT):
            out += _docx_from_archive(fn, data, depth + 1)
    return out


def _exec(req, tries=8):
    """execute() s ponavljanjem kad Gmail javi limit (403 rateLimitExceeded / 429)."""
    from googleapiclient.errors import HttpError
    for k in range(tries):
        try:
            return req.execute()
        except HttpError as e:
            status = getattr(e.resp, "status", 0)
            if status in (429, 500, 503) or (status == 403 and "rateLimit" in str(e)) or "Quota exceeded" in str(e):
                wait = min(60, 5 * 2 ** k)
                print(f"    Gmail limit, cekam {wait}s...")
                time.sleep(wait)
                continue
            raise
    return req.execute()


def gmail_docx(svc, query):
    """Generator: (ime, bytes, meta) za svaki ELO .docx u mailovima (izravno, u .eml i u zip/rar/7z prilozima)."""
    ids, tok = [], None
    while True:
        r = _exec(svc.users().messages().list(userId="me", q=query, pageToken=tok, maxResults=500))
        ids += [m["id"] for m in r.get("messages", [])]
        tok = r.get("nextPageToken")
        if not tok:
            break
    print(f"  mailova: {len(ids)}")
    CACHE_DIR.mkdir(exist_ok=True)
    for n, mid in enumerate(ids, 1):
        msg = _exec(svc.users().messages().get(userId="me", id=mid, format="full"))
        h = msg["payload"].get("headers", [])
        meta = dict(id=mid, to=_hdr(h, "to"), subject=_hdr(h, "subject"),
                    date=datetime.fromtimestamp(int(msg["internalDate"]) / 1000, timezone.utc).astimezone())

        def fetch(part):
            b = part.get("body", {})
            if "data" in b:
                return base64.urlsafe_b64decode(b["data"])
            key = hashlib.md5(f"{mid}|{part.get('partId')}|{part.get('filename')}".encode()).hexdigest()
            cached = CACHE_DIR / key
            if cached.exists():
                return cached.read_bytes()
            att = _exec(svc.users().messages().attachments().get(userId="me", messageId=mid, id=b["attachmentId"]))
            data = base64.urlsafe_b64decode(att["data"])
            cached.write_bytes(data)
            return data

        stack = [msg["payload"]]
        while stack:
            p = stack.pop()
            stack += p.get("parts", [])
            fn = p.get("filename") or ""
            low = fn.lower()
            found = []
            if low.endswith(".docx"):
                if parse_elo_name(fn):
                    found = [(fn, fetch(p))]
            elif low.endswith(ARCHIVE_EXT):
                found = _docx_from_archive(fn, fetch(p))
                if found:
                    print(f"    {fn}: {len(found)} Word datoteka u arhivi")
            elif low.endswith(".eml") or (p.get("mimeType") == "message/rfc822" and p.get("body", {}).get("attachmentId")):
                found = _docx_from_eml(fetch(p))
            for efn, data in found:
                if parse_elo_name(efn):
                    yield efn, data, meta
        if n % 25 == 0:
            print(f"  ... {n}/{len(ids)}")


# ---------- glavni tok ----------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ustanova", help='npr. "Sveučilište u Dubrovniku" (dio imena je dovoljan)')
    ap.add_argument("--id", action="append", default=[], help="ID ustanove (moze vise puta), umjesto/uz --ustanova")
    ap.add_argument("--alias", action="append", default=[], metavar="KRIVI=PRAVI",
                    help="tipfeler ID-a u imenu Worda, npr. 3390=3990 (moze vise puta)")
    ap.add_argument("--racun", default="toni", help="oznaka racuna -> token_gmail_<racun>.json (default: toni)")
    ap.add_argument("--upit", default=GMAIL_QUERY, help=f'Gmail upit (default: "{GMAIL_QUERY}")')
    ap.add_argument("--in", dest="in_dir", default="in")
    ap.add_argument("--out", dest="out_dir", default="out")
    ap.add_argument("--rezultat", help="mapa za Wordove koji su usli u tablicu (default: <out>/rezultat)")
    ap.add_argument("--samo-lokalno", action="store_true", help="ne ide na Gmail, cita samo .docx koji su vec u --in")
    a = ap.parse_args()
    if not a.ustanova and not a.id:
        ap.error("treba --ustanova ili --id")

    ids = {i: "" for i in a.id}
    if a.ustanova:
        print(f"Trazim ID-eve za '{a.ustanova}' u:")
        ids.update(ids_for_ustanova(a.ustanova))
    if not ids:
        sys.exit("Nijedan ID nije pronaden za tu ustanovu.")
    print(f"  ID-evi: {', '.join(f'{k} ({v})' if v else k for k, v in sorted(ids.items()))}")

    aliases = dict(x.split("=", 1) for x in a.alias)
    in_dir = Path(a.in_dir); in_dir.mkdir(exist_ok=True)
    docs = {}  # md5 -> dict(file, g, elo, id, date, to, subject)

    if not a.samo_lokalno:
        print(f"Gmail ({a.racun}): {a.upit}")
        svc = gmail_service(a.racun)
        print(f"  prijavljen: {svc.users().getProfile(userId='me').execute()['emailAddress']}")
        for fn, data, meta in gmail_docx(svc, a.upit):
            g, elo, id_ = parse_elo_name(fn)
            id_ = aliases.get(id_, id_)
            if id_ not in ids:
                continue
            md5 = hashlib.md5(data).hexdigest()
            if md5 in docs:
                if meta["date"] > docs[md5]["date"]:
                    docs[md5].update(date=meta["date"], to=meta["to"], subject=meta["subject"])
                continue
            target = in_dir / Path(fn).name
            if target.exists() and hashlib.md5(target.read_bytes()).hexdigest() != md5:
                target = in_dir / f"{target.stem} [{meta['date']:%Y-%m-%d} {md5[:6]}]{target.suffix}"
            target.write_bytes(data)
            docs[md5] = dict(file=target, g=g, elo=elo, id=id_, date=meta["date"], to=meta["to"], subject=meta["subject"])
        print(f"  skinuto razlicitih Wordova: {len(docs)} -> {in_dir}/")
    else:
        for p in sorted(in_dir.glob("*.docx")):
            parsed = parse_elo_name(p.name)
            if parsed and aliases.get(parsed[2], parsed[2]) in ids:
                parsed = (parsed[0], parsed[1], aliases.get(parsed[2], parsed[2]))
                md5 = hashlib.md5(p.read_bytes()).hexdigest()
                docs.setdefault(md5, dict(file=p, g=parsed[0], elo=parsed[1], id=parsed[2],
                                          date=datetime.fromtimestamp(p.stat().st_mtime).astimezone(), to="", subject="(lokalno)"))

    # citanje + odabir najnovije verzije po ELO listi
    by_list = {}
    for d in docs.values():
        try:
            d["rows"] = read_model_serial(d["file"])
            d["err"] = ""
        except Exception as e:
            d["rows"], d["err"] = [], f"ne mogu procitati: {e}"
        by_list.setdefault((d["g"], d["elo"], d["id"]), []).append(d)

    wb = Workbook()
    ws = wb.active; ws.title = "Serijski"
    ws.append(["Grupa", "ELO", "ID", "Model", "Serijski"])
    info = wb.create_sheet("Datoteke")
    info.append(["Grupa", "ELO", "ID", "Datoteka (in/)", "U rezultat/ kao", "Poslano", "Primatelj", "Naslov maila", "Br. serijskih", "Status"])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    rezultat = []
    for key in sorted(by_list, key=lambda k: elo_sort_key(k[0], k[1])):
        g, elo, id_ = key
        versions = sorted(by_list[key], key=lambda d: d["date"], reverse=True)
        chosen = next((d for d in versions if d["rows"]), versions[0])
        real = lambda d: {s for _, s in d["rows"] if s and s.strip() not in ("/", "-")}
        # verzija s potpuno drugim serijskima = druga fizicka lista istog broja (npr. 456 sa 2 skena) -> i ona u tablicu
        extra = [d for d in versions if d is not chosen and real(d) and real(chosen) and not (real(d) & real(chosen))]
        used = sorted([chosen] + extra, key=lambda d: d["date"]) if chosen["rows"] else []
        for i, d in enumerate(used, 1):
            d["rez"] = f"G{g} ELO {elo}-{id_}" + (f"_{i}" if len(used) > 1 else "") + ".docx"
            rezultat.append(d)
            for model, ser in d["rows"]:
                ws.append([f"G{g}", elo, id_, model, ser])
        for d in versions:
            nser = sum(1 for _, s in d["rows"] if s)
            if d["err"]:
                st = d["err"]
            elif d in extra:
                st = "U TABLICI - druga lista istog broja (potpuno drugi serijski)"
            elif d is chosen:
                st = "U TABLICI" + ("" if nser else " - nema serijskih u Wordu") + \
                     (f" (najnovija od {len(versions)} razlicitih verzija)" if len(versions) > 1 else "")
            else:
                st = "starija/druga verzija - nije u tablici"
            info.append([f"G{g}", elo, id_, d["file"].name, d.get("rez", ""), d["date"].strftime("%d.%m.%Y %H:%M"),
                         d["to"], d["subject"], nser, st])
            if not st.startswith("U TABLICI") or len(versions) > 1 or not nser:
                for c in info[info.max_row]:
                    c.fill = yellow

    for sh, widths in ((ws, (7, 8, 8, 40, 26)), (info, (7, 8, 8, 42, 26, 17, 34, 40, 12, 50))):
        for c in sh[1]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9EAF7")
        for i, w in enumerate(widths):
            sh.column_dimensions[chr(65 + i)].width = w
        sh.freeze_panes = "A2"; sh.auto_filter.ref = sh.dimensions
    for row in info.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)

    Path(a.out_dir).mkdir(exist_ok=True)
    label = re.sub(r"[^\w]+", "_", norm(a.ustanova)).strip("_") if a.ustanova else "ID_" + "_".join(sorted(ids))
    out = Path(a.out_dir) / f"serijski_{label}.xlsx"
    wb.save(out)
    rez_dir = Path(a.rezultat) if a.rezultat else Path(a.out_dir) / "rezultat"
    rez_dir.mkdir(parents=True, exist_ok=True)
    for old in rez_dir.glob("*.docx"):
        old.unlink()
    for d in rezultat:
        shutil.copy2(d["file"], rez_dir / d["rez"])
    print(f"Wordova u tablici: {len(rezultat)} -> {rez_dir}/")
    print(f"\nELO lista: {len(by_list)} | redaka u tablici: {ws.max_row - 1} -> {out}")
    for key in sorted(by_list, key=lambda k: elo_sort_key(k[0], k[1])):
        vs = by_list[key]
        print(f"  G{key[0]} ELO {key[1]}-{key[2]}: {len(vs)} verzija, serijskih (najnovija): "
              f"{sum(1 for _, s in max(vs, key=lambda d: d['date'])['rows'] if s)}")


if __name__ == "__main__":
    main()
