#!/usr/bin/env python3
"""
Upis serijskih brojeva u Word evidencijske liste (in/*.docx -> out/), varijanta
"svaka otpremnica ima svoj excel" (data/serijski/<broj otpremnice>.xlsx).

  py -3.10 serijski_split.py [--datum "14. 12. 2026."]

data/serijski/excel.xlsx povezuje ELO-ID s brojem otpremnice. Za varijantu u kojoj su
sve otpremnice u jednom excelu vidi serijski_jedan.py (koristi matching iz ove skripte).
Izvjestaj sa zastavicama: out/zastavice.xlsx
"""
from pathlib import Path
from dataclasses import dataclass
from collections import defaultdict
from copy import deepcopy
from difflib import SequenceMatcher
import re
import sys
import unicodedata

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ============================================================
# CONFIG
# ============================================================

DATA_DIR = Path("data/serijski")
INPUT_EXCEL = DATA_DIR / "excel.xlsx"
INPUT_DOCX_DIR = Path("in")
OUTPUT_DIR = Path("out")
OUTPUT_FLAGS_EXCEL = OUTPUT_DIR / "zastavice.xlsx"

START_ROW = 1

COL_ELO = "B"
COL_ID = "C"
COL_OTPREMNICA = "D"
COL_TIP = "E"

NO_SERIAL_TEXT = "/"

DOCX_NAME_PATTERN = re.compile(
    r"^G(?P<group>\d+)\s+(?P<type>EL[OU])\s+(?P<elo>.+?)\s*[-–—]\s*(?P<id>.+?)\.docx$",
    re.IGNORECASE,
)

DOCX_MODEL_HEADER_TEXT = "Model"
DOCX_SERIAL_HEADER_TEXT = "Serijski broj"
DOCX_STAVKA_HEADER_TEXT = "Stavka"
DOCX_KOLICINA_HEADER_TEXT = "Količina"

DOCX_FALLBACK_STAVKA_COL_IDX = 0
DOCX_FALLBACK_MODEL_COL_IDX = 2
DOCX_FALLBACK_SERIAL_COL_IDX = 3
DOCX_FALLBACK_KOLICINA_COL_IDX = 1

OTPREMNICA_XLSX_DIR = DATA_DIR
OTPREMNICA_XLSX_SHEET = None

OTPREMNICA_MODEL_COL = None
OTPREMNICA_SERIJSKI_COL = None
OTPREMNICA_START_ROW = 1

OTPREMNICA_MODEL_HEADER_CANDIDATES = [
    "Opis materijala", "opis", "model", "naziv", "tip", "artikl",
]

OTPREMNICA_SERIJSKI_HEADER_CANDIDATES = [
    "Serijski broj", "serijski", "serial", "serial number",
]

HEADER_SEARCH_MAX_ROWS = 20

FONT_NAME = "Arial"
FONT_SIZE_PT = 10

OVERWRITE_OUTPUT_DOCX = True

BEST_MATCH_MIN_SCORE = 0.43
WORD_MATCH_MIN_COVERAGE = 0.60
AMBIGUOUS_SCORE_MARGIN = 0.06

EXPAND_ROWS_BY_KOLICINA = True

MATCH_STOPWORDS = {
    "i", "s", "sa", "za", "u", "na", "od", "do", "po", "the", "a", "an",
    "tip", "model", "oprema", "uredaj", "uređaj", "kom", "komad", "komada",
    "broj", "serijski", "materijala", "opis", "led", "panel",
}

SIGNATURE_KEYWORDS = [
    "za izvršitelja", "za izvrsitelja", "za ustanovu",
    "ime i prezime", "potpis",
]

VERBOSE = False


# ============================================================
# DATA
# ============================================================

@dataclass
class MainExcelRecord:
    sheet: str
    row: int
    elo: str
    id_value: str
    otpremnica: str
    tip: str


@dataclass
class SerialRecord:
    opis: str
    serial: str
    source_file: Path
    sheet: str
    row: int
    used: bool = False


@dataclass
class DocxRowInfo:
    row_idx: int
    stavka: str
    model: str
    kolicina: int


# ============================================================
# TEXT / MATCHING
# ============================================================

def strip_accents(text: str) -> str:
    text = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in text if not unicodedata.combining(ch))


def clean_display(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    text = text.replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    return re.sub(r"\s+", " ", text).strip()


def split_otpremnice(value):
    raw = clean_display(value)
    if not raw:
        return []
    parts = re.split(r"\s*[+,;&/]\s*|\s{2,}", raw)
    return [p.strip() for p in parts if p.strip()]


def normalize_key(value) -> str:
    return clean_display(value).casefold()


# isti proizvodjac pod drugim imenom (u Wordu "Philips 86BDL...", na otpremnici "PPDS 86BDL...")
BRAND_ALIASES = {"philips": "ppds"}


def normalize_for_match(value) -> str:
    text = clean_display(value)
    text = strip_accents(text).casefold()
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("+", " plus ")
    text = re.sub(r"([a-z])([A-Z])", r"\1 \2", text)
    text = re.sub(r"[^0-9a-zA-Z]+", " ", text)
    text = " ".join(BRAND_ALIASES.get(w, w) for w in text.split())
    return re.sub(r"\s+", " ", text).strip()


def model_codes(value):
    """Sifre modela: rijeci sa slovima i brojkama, barem 5 znakova (npr. 86bdl4252e)."""
    return {t for t in normalize_for_match(value).split()
            if len(t) >= 5 and re.search(r"[a-z]", t) and re.search(r"\d", t)}


def compact_for_match(value) -> str:
    return re.sub(r"[^0-9a-zA-Z]+", "", normalize_for_match(value))


def tokenize_for_match(value):
    text = normalize_for_match(value)
    tokens = [t for t in text.split() if t and t not in MATCH_STOPWORDS]
    expanded = []
    for token in tokens:
        expanded.append(token)
        for part in re.findall(r"[a-z]+|\d+", token):
            if part and part not in MATCH_STOPWORDS:
                expanded.append(part)
    seen = set()
    out = []
    for token in expanded:
        if token not in seen:
            seen.add(token)
            out.append(token)
    return out


def numeric_tokens(tokens):
    return {t for t in tokens if any(ch.isdigit() for ch in t)}


def get_numeric_tokens(value):
    if not value:
        return set()
    return numeric_tokens(set(tokenize_for_match(value)))


def shared_word_info(query_text, candidate_text):
    q_set = set(tokenize_for_match(query_text))
    c_set = set(tokenize_for_match(candidate_text))
    shared = q_set & c_set
    if not q_set or not c_set:
        return shared, 0.0, 0.0
    smaller_coverage = len(shared) / max(1, min(len(q_set), len(c_set)))
    query_coverage = len(shared) / max(1, len(q_set))
    return shared, smaller_coverage, query_coverage


def similarity_score(query_text: str, candidate_text: str) -> float:
    q_norm = normalize_for_match(query_text)
    c_norm = normalize_for_match(candidate_text)
    if not q_norm or not c_norm:
        return 0.0

    q_compact = compact_for_match(query_text)
    c_compact = compact_for_match(candidate_text)
    if q_compact and c_compact and q_compact == c_compact:
        return 1.0

    q_tokens = tokenize_for_match(query_text)
    c_tokens = tokenize_for_match(candidate_text)
    if not q_tokens or not c_tokens:
        return SequenceMatcher(None, q_norm, c_norm).ratio() * 0.35

    q_set, c_set = set(q_tokens), set(c_tokens)
    shared = q_set & c_set
    seq = SequenceMatcher(None, q_norm, c_norm).ratio()

    if not shared:
        if q_compact and c_compact and (q_compact in c_compact or c_compact in q_compact):
            return max(0.62, seq)
        return seq * 0.35

    smaller_coverage = len(shared) / max(1, min(len(q_set), len(c_set)))
    query_coverage = len(shared) / max(1, len(q_set))
    candidate_coverage = len(shared) / max(1, len(c_set))
    jaccard = len(shared) / max(1, len(q_set | c_set))

    score = (0.42 * smaller_coverage + 0.24 * query_coverage +
             0.12 * candidate_coverage + 0.12 * jaccard + 0.10 * seq)

    if q_norm in c_norm or c_norm in q_norm:
        score += 0.18
    if q_compact and c_compact and (q_compact in c_compact or c_compact in q_compact):
        score += 0.18

    q_nums, c_nums = numeric_tokens(q_set), numeric_tokens(c_set)
    if q_nums and c_nums:
        num_shared = q_nums & c_nums
        if num_shared:
            score += 0.12 * (len(num_shared) / max(1, min(len(q_nums), len(c_nums))))
        else:
            score -= 0.18

    if len(shared) == 1 and len(q_set) >= 3 and len(c_set) >= 3:
        only = next(iter(shared))
        if not any(ch.isdigit() for ch in only):
            score -= 0.10

    return max(0.0, min(score, 1.0))


def classify_match(query_text, candidate_text, score):
    q_norm = normalize_for_match(query_text)
    c_norm = normalize_for_match(candidate_text)
    q_compact = compact_for_match(query_text)
    c_compact = compact_for_match(candidate_text)
    shared, smaller_coverage, _ = shared_word_info(query_text, candidate_text)

    if q_norm and c_norm and q_norm == c_norm:
        return "EXACT", ""
    if q_compact and c_compact and q_compact == c_compact:
        return "COMPACT", ""
    if q_compact and c_compact and (q_compact in c_compact or c_compact in q_compact):
        return "COMPACT", ""
    if shared and smaller_coverage >= WORD_MATCH_MIN_COVERAGE:
        return "WORD", ""
    return "FUZZY", f"Fuzzy score: {score:.3f}"


def best_score_for_docx_row(row_info: DocxRowInfo, candidate_opis: str):
    texts = []
    if row_info.model:
        texts.append(("model", row_info.model))
    if row_info.stavka:
        texts.append(("stavka", row_info.stavka))
    if row_info.stavka and row_info.model:
        texts.append(("stavka+model", f"{row_info.stavka} {row_info.model}"))

    best = (0.0, "", "", "", "")
    for source, text in texts:
        score = similarity_score(text, candidate_opis)
        method, details = classify_match(text, candidate_opis, score)
        if score > best[0]:
            best = (score, source, text, method, details)
    return best


def split_lines(value):
    if value is None:
        return []
    text = str(value)
    for tag in ("<br>", "<br/>", "<br />"):
        text = text.replace(tag, "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return [line.strip() for line in text.split("\n") if line.strip()]


def parse_int_like(value, default=1):
    text = clean_display(value)
    if not text:
        return default
    m = re.search(r"\d+", text)
    if not m:
        return default
    try:
        return max(1, int(m.group(0)))
    except Exception:
        return default


def parse_docx_name(path):
    match = DOCX_NAME_PATTERN.match(path.name)
    if not match:
        return None
    return {
        "group": match.group("group"),
        "type": match.group("type").upper(),
        "elo": clean_display(match.group("elo")),
        "id": clean_display(match.group("id")),
        "elo_key": normalize_key(match.group("elo")),
        "id_key": normalize_key(match.group("id")),
    }


def output_docx_name(path, parsed):
    """Konzistentno ime izlaza: 'G2 ELO 907-152.docx' (bez razmaka oko crte, obicna crtica).
    Ako se ime ne da procitati, ostaje originalno."""
    if not parsed:
        return path.name
    return f"G{parsed['group']} {parsed['type']} {parsed['elo']}-{parsed['id']}.docx"


def is_header_like(*values):
    combined = " ".join(clean_display(v).casefold() for v in values)
    if not combined.strip():
        return True
    header_words = ["elo", "id", "otprem", "serijski", "opis", "tip", "model", "stavka"]
    return sum(word in combined for word in header_words) >= 2


def unique_output_path(path):
    if OVERWRITE_OUTPUT_DOCX:
        return path
    if not path.exists():
        return path
    counter = 2
    while True:
        candidate = path.parent / f"{path.stem}__{counter}{path.suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


# ============================================================
# CLEANUP: EMPTY PAGES
# ============================================================

def _el_has_content(el):
    if el.tag != qn("w:p"):
        return True
    for t in el.iter(qn("w:t")):
        if t.text and t.text.strip():
            return True
    if el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")):
        return True
    if el.findall(".//" + qn("w:tab")):
        return True
    return False


def remove_empty_pages(doc):
    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))

    for el in list(body.iter(qn("w:lastRenderedPageBreak"))):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)

    for el in list(body):
        if el.tag != qn("w:p"):
            continue

        first_br = None
        for br in el.iter(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                first_br = br
                break

        if first_br is None:
            continue

        text_before = False
        for child in el.iter():
            if child is first_br:
                break
            if child.tag == qn("w:t") and child.text and child.text.strip():
                text_before = True
                break
            if child.tag in (qn("w:drawing"), qn("w:pict")):
                text_before = True
                break

        if text_before:
            continue

        br_parent = first_br.getparent()
        if br_parent is not None:
            br_parent.remove(first_br)
            has_t = any(
                (c.tag == qn("w:t") and c.text and c.text.strip())
                for c in br_parent.iter()
                if c is not br_parent
            )
            if not has_t:
                run_parent = br_parent.getparent()
                if run_parent is not None:
                    run_parent.remove(br_parent)

        pPr = el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            el.insert(0, pPr)
        existing_pbb = pPr.find(qn("w:pageBreakBefore"))
        if existing_pbb is None:
            pbb = OxmlElement("w:pageBreakBefore")
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                pStyle.addnext(pbb)
            else:
                pPr.insert(0, pbb)

    for el in list(body):
        if el.tag == qn("w:p") and not _el_has_content(el):
            pPr = el.find(qn("w:pPr"))
            if pPr is not None:
                pbb = pPr.find(qn("w:pageBreakBefore"))
                if pbb is not None:
                    pPr.remove(pbb)

    for el in reversed(list(body)):
        if el is sectPr:
            continue
        if el.tag == qn("w:p") and not _el_has_content(el):
            body.remove(el)
        else:
            break

    def collect_breaks():
        breaks = []
        for el in body:
            if el.tag != qn("w:p"):
                continue
            pPr = el.find(qn("w:pPr"))
            if pPr is not None:
                pbb = pPr.find(qn("w:pageBreakBefore"))
                if pbb is not None:
                    breaks.append(("pbb", pbb, el))
            for br in el.iter(qn("w:br")):
                if br.get(qn("w:type")) == "page":
                    breaks.append(("br", br, el))
                    break
        return breaks

    def content_between(a_el, b_el):
        cur = a_el.getnext()
        while cur is not None and cur is not b_el:
            if cur.tag == qn("w:tbl"):
                return True
            if cur.tag == qn("w:p") and _el_has_content(cur):
                return True
            cur = cur.getnext()
        return False

    for _ in range(30):
        breaks = collect_breaks()
        if len(breaks) < 2:
            break
        removed = False
        for i in range(len(breaks) - 1):
            _, t1, e1 = breaks[i]
            _, t2, e2 = breaks[i + 1]
            if e1 is e2:
                continue
            if t1.getparent() is None or t2.getparent() is None:
                continue
            if not content_between(e1, e2):
                parent = t1.getparent()
                if parent is not None:
                    parent.remove(t1)
                    removed = True
                    break
        if not removed:
            break

    for el in list(body):
        if el.tag != qn("w:p"):
            continue
        pPr = el.find(qn("w:pPr"))
        if pPr is None:
            continue
        if pPr.find(qn("w:pageBreakBefore")) is None:
            continue
        prev = el.getprevious()
        to_remove = []
        while prev is not None and prev.tag == qn("w:p") and not _el_has_content(prev):
            to_remove.append(prev)
            prev = prev.getprevious()
        for r in to_remove:
            body.remove(r)


# ============================================================
# SIGNATURE TABLE: NEW PAGE
# ============================================================

def _tbl_looks_like_signature(tbl):
    text = "".join(tbl.itertext()).lower()
    return any(kw in text for kw in SIGNATURE_KEYWORDS)


def ensure_signature_on_new_page(document):
    body = document.element.body
    target_tbl = None
    for el in body:
        if el.tag == qn("w:tbl") and _tbl_looks_like_signature(el):
            target_tbl = el
            break

    if target_tbl is None:
        return False

    # "Ovaj dokument je izrađen u tri (3) primjerka..." pripada drugom listu, iznad potpisa:
    # ako je odmah iznad tablice (preko praznih redaka), prijelom ide ispred tog paragrafa.
    el = target_tbl.getprevious()
    while el is not None and el.tag == qn("w:p") and not "".join(el.itertext()).strip():
        el = el.getprevious()
    if el is not None and el.tag == qn("w:p") and \
            strip_accents("".join(el.itertext())).replace("đ", "d").strip().lower().startswith("ovaj dokument je izraden"):
        anchor = el
        before = anchor.getprevious()
        if before is not None and before.tag == qn("w:p") and not "".join(before.itertext()).strip():
            anchor = before  # zadrzi prazan red na vrhu druge stranice, kao u podlozi
        pPr = anchor.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            anchor.insert(0, pPr)
        if pPr.find(qn("w:pageBreakBefore")) is None:
            pPr.insert(0, OxmlElement("w:pageBreakBefore"))
        return True

    prev = target_tbl.getprevious()
    if prev is not None and prev.tag == qn("w:p"):
        pPr = prev.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            prev.insert(0, pPr)
        if pPr.find(qn("w:pageBreakBefore")) is None:
            pbb = OxmlElement("w:pageBreakBefore")
            pPr.insert(0, pbb)
        return True

    new_p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    pbb = OxmlElement("w:pageBreakBefore")
    pPr.append(pbb)
    new_p.append(pPr)
    target_tbl.addprevious(new_p)
    return True


# ============================================================
# TABLE MERGE
# ============================================================

def _tbl_col_count(tbl):
    tr = tbl.find(qn("w:tr"))
    if tr is None:
        return 0
    return len(tr.findall(qn("w:tc")))


def _tbl_cell_text(tc):
    return "".join(tc.itertext()).strip()


def _tbl_detect_model_col(tbl):
    tr = tbl.find(qn("w:tr"))
    if tr is None:
        return None
    wanted = normalize_for_match(DOCX_MODEL_HEADER_TEXT)
    for idx, tc in enumerate(tr.findall(qn("w:tc"))):
        if wanted and wanted in normalize_for_match(_tbl_cell_text(tc)):
            return idx
    return None


def _is_model_header_cell(text):
    if not text:
        return False
    norm = normalize_for_match(text).replace(" ", "")
    if not norm:
        return False
    while norm.startswith("model"):
        norm = norm[5:]
    return norm == ""


def _tbl_has_data_rows(tbl, model_col_idx):
    rows = tbl.findall(qn("w:tr"))
    if len(rows) <= 1:
        return False
    for tr in rows[1:]:
        tcs = tr.findall(qn("w:tc"))
        if model_col_idx >= len(tcs):
            continue
        text = _tbl_cell_text(tcs[model_col_idx])
        if text and not _is_model_header_cell(text):
            return True
    return False


def _tbl_first_data_model(tbl, model_col_idx):
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if model_col_idx >= len(tcs):
            continue
        text = _tbl_cell_text(tcs[model_col_idx])
        if not text:
            continue
        if _is_model_header_cell(text):
            continue
        return text
    return ""


def _tbl_last_data_model(tbl, model_col_idx):
    result = ""
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if model_col_idx >= len(tcs):
            continue
        text = _tbl_cell_text(tcs[model_col_idx])
        if not text:
            continue
        if _is_model_header_cell(text):
            continue
        result = text
    return result


def _tbl_data_matches_any_serial(tbl, model_col_idx, serial_records):
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if model_col_idx >= len(tcs):
            continue
        text = _tbl_cell_text(tcs[model_col_idx])
        if not text or _is_model_header_cell(text):
            continue
        for rec in serial_records:
            if similarity_score(text, rec.opis) >= BEST_MATCH_MIN_SCORE:
                return True
    return False


def merge_adjacent_tables_same_model(document, serial_records):
    """
    Spaja tablice koje pripadaju istoj logičkoj tablici:
    1. Ako tablica ima data redove i sljedeća tablica (bez paragrafa s tekstom
       između) ima isti broj kolona i NEMA vlastiti 'Model' header u prvom retku
       (znaci nastavak je iste tablice), spoji ih bez obzira na modele.
    2. Ako tablica ima samo header (bez data redova), traži sljedeće tablice s
       istim brojem kolona čiji data redovi fuzzy-matchaju otpremnicu i spoji ih.
       Zaustavlja se na sljedećoj header tablici.
    Vraća broj spojenih tablica.
    """
    body = document.element.body
    children = list(body)
    merged = 0

    if VERBOSE:
        print(f"[MERGE] Body children: {len(children)}")

    i = 0
    while i < len(children):
        el = children[i]
        if el.tag != qn("w:tbl"):
            i += 1
            continue

        model_col = _tbl_detect_model_col(el)
        if model_col is None:
            i += 1
            continue

        cols_curr = _tbl_col_count(el)
        if cols_curr == 0:
            i += 1
            continue

        if VERBOSE:
            has_data = _tbl_has_data_rows(el, model_col)
            print(f"[MERGE] tbl@{i}: model_col={model_col} cols={cols_curr} has_data={has_data}")

        # Slučaj 1: tablica ima data redove - traži nastavak
        if _tbl_has_data_rows(el, model_col):
            j = i + 1
            while j < len(children):
                nxt = children[j]
                if nxt.tag == qn("w:tbl"):
                    break
                if nxt.tag == qn("w:p") and "".join(nxt.itertext()).strip():
                    break
                j += 1

            if j < len(children) and children[j].tag == qn("w:tbl"):
                next_tbl = children[j]
                next_cols = _tbl_col_count(next_tbl)
                next_has_header = _tbl_detect_model_col(next_tbl) is not None
                next_is_signature = _tbl_looks_like_signature(next_tbl)

                if VERBOSE:
                    print(f"[MERGE]   -> next@{j}: cols={next_cols} has_header={next_has_header} is_signature={next_is_signature}")

                if next_cols == cols_curr and not next_has_header and not next_is_signature:
                    if VERBOSE:
                        print(f"[MERGE]   -> SPAJAM (case 1, continuation)")
                    for tr in next_tbl.findall(qn("w:tr")):
                        next_tbl.remove(tr)
                        el.append(tr)
                    body.remove(next_tbl)
                    merged += 1
                    children = list(body)
                    continue

            i += 1
            continue

        # Slučaj 2: header tablica bez data redova
        if VERBOSE:
            print(f"[MERGE]   -> header bez data, tražim data tablice u nastavku")

        j = i + 1
        while j < len(children):
            nxt = children[j]
            if nxt.tag == qn("w:tbl"):
                if _tbl_detect_model_col(nxt) is not None:
                    if VERBOSE:
                        print(f"[MERGE]   -> nova header tablica na {j}, prekidam")
                    break
                if _tbl_looks_like_signature(nxt):
                    if VERBOSE:
                        print(f"[MERGE]   -> signature tablica na {j}, prekidam")
                    break
                if _tbl_col_count(nxt) != cols_curr:
                    j += 1
                    continue
                if _tbl_data_matches_any_serial(nxt, model_col, serial_records):
                    if VERBOSE:
                        print(f"[MERGE]   -> SPAJAM data tablicu s {j}")
                    for tr in nxt.findall(qn("w:tr")):
                        nxt.remove(tr)
                        el.append(tr)
                    body.remove(nxt)
                    merged += 1
                    children = list(body)
                    continue
                else:
                    j += 1
                    continue
            j += 1

        i += 1

    if VERBOSE:
        print(f"[MERGE] Ukupno spojeno: {merged}")
    return merged


# ============================================================
# MAIN EXCEL
# ============================================================

def read_main_excel_records():
    if not INPUT_EXCEL.exists():
        raise FileNotFoundError(f"Excel file not found: {INPUT_EXCEL}")

    wb = load_workbook(INPUT_EXCEL, data_only=True)
    records = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_num in range(START_ROW, ws.max_row + 1):
            elo_raw = ws[f"{COL_ELO}{row_num}"].value
            id_raw = ws[f"{COL_ID}{row_num}"].value
            otpremnica_raw = ws[f"{COL_OTPREMNICA}{row_num}"].value
            tip_raw = ws[f"{COL_TIP}{row_num}"].value if COL_TIP else ""

            if is_header_like(elo_raw, id_raw, otpremnica_raw):
                continue

            elo = clean_display(elo_raw)
            id_value = clean_display(id_raw)
            otpremnica = clean_display(otpremnica_raw)
            tip = clean_display(tip_raw)
            if not elo or not id_value:
                continue
            records.append(MainExcelRecord(sheet_name, row_num, elo, id_value, otpremnica, tip))

    return records


def build_main_index(records):
    index = defaultdict(list)
    for record in records:
        index[(normalize_key(record.elo), normalize_key(record.id_value))].append(record)
    return index


def choose_main_records(records_for_key):
    with_otpremnica = [record for record in records_for_key if record.otpremnica]
    return with_otpremnica if with_otpremnica else records_for_key


# ============================================================
# OTPREMNICA XLSX
# ============================================================

def find_otpremnica_xlsx(otpremnica):
    raw = clean_display(otpremnica)
    if not raw:
        return None

    candidates = [
        OTPREMNICA_XLSX_DIR / f"{raw}{ext}"
        for ext in (".xlsx", ".XLSX", ".xlsm", ".XLSM")
    ]
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw).strip()
    if safe != raw:
        candidates.extend(
            OTPREMNICA_XLSX_DIR / f"{safe}{ext}"
            for ext in (".xlsx", ".XLSX", ".xlsm", ".XLSM")
        )
    for candidate in candidates:
        if candidate.exists():
            return candidate

    wanted = raw.casefold().lstrip("0")
    for path in OTPREMNICA_XLSX_DIR.glob("*.xls*"):
        if path.stem.casefold().lstrip("0") == wanted:
            return path
    return None


def detect_column_by_header(ws, candidates):
    max_row = min(ws.max_row, HEADER_SEARCH_MAX_ROWS)
    for candidate_raw in candidates:
        candidate = normalize_for_match(candidate_raw)
        if not candidate:
            continue
        for row_num in range(1, max_row + 1):
            for col_num in range(1, ws.max_column + 1):
                text = normalize_for_match(ws.cell(row=row_num, column=col_num).value)
                if text == candidate:
                    return col_num, row_num
    for candidate_raw in candidates:
        candidate = normalize_for_match(candidate_raw)
        if not candidate:
            continue
        for row_num in range(1, max_row + 1):
            for col_num in range(1, ws.max_column + 1):
                text = normalize_for_match(ws.cell(row=row_num, column=col_num).value)
                if text and candidate in text:
                    return col_num, row_num
    return None, None


def get_otpremnica_columns(ws):
    if OTPREMNICA_MODEL_COL:
        model_col_idx = column_index_from_string(OTPREMNICA_MODEL_COL)
        model_header_row = OTPREMNICA_START_ROW - 1
    else:
        model_col_idx, model_header_row = detect_column_by_header(ws, OTPREMNICA_MODEL_HEADER_CANDIDATES)

    if OTPREMNICA_SERIJSKI_COL:
        serial_col_idx = column_index_from_string(OTPREMNICA_SERIJSKI_COL)
        serial_header_row = OTPREMNICA_START_ROW - 1
    else:
        serial_col_idx, serial_header_row = detect_column_by_header(ws, OTPREMNICA_SERIJSKI_HEADER_CANDIDATES)
    return model_col_idx, serial_col_idx, model_header_row, serial_header_row


def read_otpremnica_serials(otpremnica_xlsx):
    wb = load_workbook(otpremnica_xlsx, data_only=True)
    if OTPREMNICA_XLSX_SHEET:
        if OTPREMNICA_XLSX_SHEET not in wb.sheetnames:
            raise ValueError(f"Sheet '{OTPREMNICA_XLSX_SHEET}' not found in {otpremnica_xlsx}")
        ws = wb[OTPREMNICA_XLSX_SHEET]
    else:
        ws = wb.active

    model_col_idx, serial_col_idx, model_header_row, serial_header_row = get_otpremnica_columns(ws)
    if not model_col_idx:
        raise ValueError(f"Could not detect Opis/Model column in {otpremnica_xlsx}.")
    if not serial_col_idx:
        raise ValueError(f"Could not detect Serijski column in {otpremnica_xlsx}.")

    detected = [r for r in (model_header_row, serial_header_row) if r is not None]
    start_row = max(max(detected) + 1, OTPREMNICA_START_ROW) if detected else OTPREMNICA_START_ROW

    records = []
    for row_num in range(start_row, ws.max_row + 1):
        opis_raw = ws.cell(row=row_num, column=model_col_idx).value
        serial_raw = ws.cell(row=row_num, column=serial_col_idx).value
        opis = clean_display(opis_raw)
        serials = split_lines(serial_raw)
        if is_header_like(opis_raw, serial_raw):
            continue
        if not opis:
            continue
        for serial in serials:
            serial = clean_display(serial)
            if not serial:
                continue
            records.append(SerialRecord(opis=opis, serial=serial, source_file=otpremnica_xlsx, sheet=ws.title, row=row_num))
    return records


# ============================================================
# DOCX HELPERS
# ============================================================

def set_cell_text_arial_11(cell, text):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(str(text))
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE_PT)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


def clear_cell_text(cell):
    cell.text = ""


def format_cell_runs_arial_11(cell):
    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in paragraph.runs:
            run.font.name = FONT_NAME
            run.font.size = Pt(FONT_SIZE_PT)
            run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


def detect_docx_column_by_header(table, header_text):
    if not table.rows:
        return None
    header_row = table.rows[0]
    wanted = normalize_for_match(header_text)
    for idx, cell in enumerate(header_row.cells):
        text = normalize_for_match(cell.text)
        if wanted and wanted in text:
            return idx
    return None


def get_all_docx_equipment_tables(document):
    results = []
    for table in document.tables:
        if not table.rows:
            continue
        model_col_idx = detect_docx_column_by_header(table, DOCX_MODEL_HEADER_TEXT)
        serial_col_idx = detect_docx_column_by_header(table, DOCX_SERIAL_HEADER_TEXT)
        if model_col_idx is None or serial_col_idx is None:
            continue
        stavka_col_idx = detect_docx_column_by_header(table, DOCX_STAVKA_HEADER_TEXT)
        kolicina_col_idx = detect_docx_column_by_header(table, DOCX_KOLICINA_HEADER_TEXT)
        if stavka_col_idx is None:
            stavka_col_idx = DOCX_FALLBACK_STAVKA_COL_IDX
        if kolicina_col_idx is None:
            kolicina_col_idx = DOCX_FALLBACK_KOLICINA_COL_IDX
        results.append((table, stavka_col_idx, kolicina_col_idx, model_col_idx, serial_col_idx))
    return results


def row_cell_text(row, idx):
    if idx is None or idx >= len(row.cells):
        return ""
    return clean_display(row.cells[idx].text)


def get_docx_row_info(table, row_idx, stavka_col_idx, kolicina_col_idx, model_col_idx):
    row = table.rows[row_idx]
    return DocxRowInfo(
        row_idx=row_idx,
        stavka=row_cell_text(row, stavka_col_idx),
        model=row_cell_text(row, model_col_idx),
        kolicina=parse_int_like(row_cell_text(row, kolicina_col_idx), default=1),
    )


def duplicate_table_row_after(table, template_row_idx):
    template_tr = table.rows[template_row_idx]._tr
    new_tr = deepcopy(template_tr)
    template_tr.addnext(new_tr)
    return template_row_idx + 1


def different_size(row_info, candidate_opis):
    """Sifre modela na obje strane, a vodeci broj (dijagonala, npr. 65 u 65BDL4050Q) se razlikuje
    -> to nikako nije isti uredaj (65" vs 75"), ni kao zamjenski model."""
    row_codes = model_codes(row_info.model) | model_codes(row_info.stavka)
    cand_codes = model_codes(candidate_opis)
    if not row_codes or not cand_codes or (row_codes & cand_codes):
        return False
    lead = lambda codes: {m.group() for c in codes if (m := re.match(r"\d{2,3}", c))}
    rl, cl = lead(row_codes), lead(cand_codes)
    return bool(rl and cl and not (rl & cl))


def find_best_unused_serial(row_info, serial_records):
    scored = []
    for idx, rec in enumerate(serial_records):
        if rec.used:
            continue
        if different_size(row_info, rec.opis):
            continue
        score, source, matched_text, method, method_details = best_score_for_docx_row(row_info, rec.opis)
        scored.append((score, idx, rec, source, matched_text, method, method_details))
    scored.sort(key=lambda x: x[0], reverse=True)
    if not scored:
        return None, None
    best = scored[0]
    second = scored[1] if len(scored) > 1 else None
    return best, second


def count_later_similar_docx_rows(table, start_row_idx, row_info, stavka_col_idx, model_col_idx):
    current_key = normalize_for_match(f"{row_info.stavka} {row_info.model}")
    count = 0
    for idx in range(start_row_idx + 1, len(table.rows)):
        other = table.rows[idx]
        other_text = normalize_for_match(f"{row_cell_text(other, stavka_col_idx)} {row_cell_text(other, model_col_idx)}")
        if current_key and other_text and SequenceMatcher(None, current_key, other_text).ratio() >= 0.88:
            count += 1
    return count


def serials_matching_same_row(row_info, serial_records, already_chosen_idx):
    matches = []
    for idx, rec in enumerate(serial_records):
        if idx == already_chosen_idx or rec.used or different_size(row_info, rec.opis):
            continue
        score, source, matched_text, method, method_details = best_score_for_docx_row(row_info, rec.opis)
        if score >= BEST_MATCH_MIN_SCORE:
            matches.append((score, idx, rec, source, matched_text, method, method_details))
    matches.sort(key=lambda x: x[0], reverse=True)
    return matches


def make_match_flag(method):
    if method == "WORD":
        return "MATCH_RIJEČIMA"
    if method == "FUZZY":
        return "FUZZY_MATCH"
    if method == "COMPACT":
        return "MATCH_BEZ_RAZMAKA"
    return ""


def check_different_model(row_info, candidate_opis):
    row_codes = model_codes(row_info.model) | model_codes(row_info.stavka)
    cand_codes = model_codes(candidate_opis)
    if row_codes and cand_codes:
        # sifra modela je najjaci signal: ako postoji na obje strane, odlucuje ona
        return not (row_codes & cand_codes), row_codes, cand_codes
    row_numeric = get_numeric_tokens(row_info.model) | get_numeric_tokens(row_info.stavka)
    cand_numeric = get_numeric_tokens(candidate_opis)
    if not row_numeric or not cand_numeric:
        return False, set(), set()
    if row_numeric & cand_numeric:
        return False, row_numeric, cand_numeric
    return True, row_numeric, cand_numeric


def append_extra_match_flags(flags, row_info, extra_rec, extra_method, extra_details, visible_name):
    warning = make_match_flag(extra_method)
    flags.append([warning or "SPOJENO", extra_rec.serial, f"{visible_name} -> {extra_rec.opis}; {extra_details}".rstrip("; ")])
    diff_model, row_nums, cand_nums = check_different_model(row_info, extra_rec.opis)
    if diff_model:
        flags.append([
            "RAZLIČIT_MODEL", extra_rec.serial,
            f"{visible_name} -> {extra_rec.opis}; šifra modela se ne poklapa "
            f"(docx: {sorted(row_nums)}, otpremnica: {sorted(cand_nums)})"
        ])


def assign_serials_to_docx_table(table, stavka_col_idx, kolicina_col_idx, model_col_idx, serial_col_idx, serial_records):
    flags = []
    matched_count = 0
    entry_count = 0
    row_idx = 1

    while row_idx < len(table.rows):
        entry_count += 1
        row_info = get_docx_row_info(table, row_idx, stavka_col_idx, kolicina_col_idx, model_col_idx)
        visible_name = row_info.model or row_info.stavka

        if not visible_name:
            set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], NO_SERIAL_TEXT)
            flags.append(["NIJE_MATCHANO", NO_SERIAL_TEXT, "Prazan Model/Stavka"])
            row_idx += 1
            continue

        best, second = find_best_unused_serial(row_info, serial_records)
        if not best:
            set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], NO_SERIAL_TEXT)
            flags.append(["NIJE_MATCHANO", NO_SERIAL_TEXT, visible_name])
            row_idx += 1
            continue

        best_score, best_idx, best_rec, _, _, method, method_details = best
        if best_score < BEST_MATCH_MIN_SCORE:
            set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], NO_SERIAL_TEXT)
            flags.append(["NIJE_MATCHANO", NO_SERIAL_TEXT, visible_name])
            row_idx += 1
            continue

        set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], best_rec.serial)
        best_rec.used = True
        matched_count += 1

        warning = make_match_flag(method)
        flags.append([warning or "SPOJENO", best_rec.serial, f"{visible_name} -> {best_rec.opis}; {method_details}".rstrip("; ")])

        diff_model, row_nums, cand_nums = check_different_model(row_info, best_rec.opis)
        if diff_model:
            flags.append([
                "RAZLIČIT_MODEL", best_rec.serial,
                f"{visible_name} -> {best_rec.opis}; šifra modela se ne poklapa "
                f"(docx: {sorted(row_nums)}, otpremnica: {sorted(cand_nums)})"
            ])

        if second and (best_score - second[0]) < AMBIGUOUS_SCORE_MARGIN and \
                normalize_for_match(second[2].opis) != normalize_for_match(best_rec.opis):
            flags.append([
                "BLIZAK_MATCH", best_rec.serial,
                f"{visible_name} -> {best_rec.opis}; drugi mogući: {second[2].opis}",
            ])

        if EXPAND_ROWS_BY_KOLICINA and row_info.kolicina > 1:
            later_similar = count_later_similar_docx_rows(table, row_idx, row_info, stavka_col_idx, model_col_idx)
            rows_needed = max(0, row_info.kolicina - 1 - later_similar)
            extra_matches = serials_matching_same_row(row_info, serial_records, best_idx)

            for _ in range(rows_needed):
                entry_count += 1
                new_row_idx = duplicate_table_row_after(table, row_idx)
                clear_cell_text(table.rows[new_row_idx].cells[serial_col_idx])

                if extra_matches:
                    _, _, extra_rec, _, _, extra_method, extra_details = extra_matches.pop(0)
                    set_cell_text_arial_11(table.rows[new_row_idx].cells[serial_col_idx], extra_rec.serial)
                    extra_rec.used = True
                    matched_count += 1
                    append_extra_match_flags(flags, row_info, extra_rec, extra_method, extra_details, visible_name)
                else:
                    set_cell_text_arial_11(table.rows[new_row_idx].cells[serial_col_idx], NO_SERIAL_TEXT)
                    flags.append(["NIJE_MATCHANO", NO_SERIAL_TEXT, visible_name])
                row_idx = new_row_idx

        row_idx += 1

    for row in table.rows:
        if serial_col_idx is not None and serial_col_idx < len(row.cells):
            format_cell_runs_arial_11(row.cells[serial_col_idx])

    return flags, entry_count, matched_count


# ============================================================
# DATUM ISPORUKE
# ============================================================

DATE_LABEL_RE = re.compile(r"datum\s+isporuke\s*:?", re.IGNORECASE)


def fill_delivery_date(document, date_text):
    """Upisuje datum iza 'Datum isporuke:' (zadnji takav paragraf u dokumentu), umjesto crte ____.
    Vraca True ako je upisano. Prazan date_text -> nista."""
    date_text = (date_text or "").strip()
    if not date_text:
        return False
    target = None
    for paragraph in document.paragraphs:
        if DATE_LABEL_RE.search(paragraph.text):
            target = paragraph
    if target is None:
        return False

    runs = target.runs
    label_idx = next((i for i, r in enumerate(runs) if DATE_LABEL_RE.search(r.text)), None)
    if label_idx is None:
        # labela je razbijena na vise runova: datum ide na kraj paragrafa
        label_idx = len(runs) - 1
    blank = next((r for r in runs[label_idx + 1:] if r.text.strip() and set(r.text.strip()) <= {"_", "."}), None)

    if blank is None:
        blank = target.add_run()
    else:
        for r in runs[label_idx + 1:]:
            if r is not blank and set(r.text.strip()) <= {"_", "."}:
                r.text = ""
    blank.text = date_text
    blank.font.name = FONT_NAME
    blank.font.size = Pt(11)
    blank.font.bold = False
    blank.font.color.rgb = None
    rPr = blank._element.get_or_add_rPr()
    rPr.get_or_add_rFonts().set(qn("w:eastAsia"), FONT_NAME)
    for tag in ("w:shd", "w:color"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
    return True


# ============================================================
# PROCESSING
# ============================================================

def load_serials_split(otpremnica, cache):
    """Serijski brojevi jedne otpremnice iz data/serijski/<otpremnica>.xlsx.
    Vraca (records, (zastavica, detalji) ili None)."""
    otpremnica_xlsx = find_otpremnica_xlsx(otpremnica)
    if not otpremnica_xlsx:
        return [], ("NEMA_XLSX_OTPREMNICE", "Nije pronađen XLSX za otpremnicu")
    try:
        if otpremnica_xlsx not in cache:
            cache[otpremnica_xlsx] = read_otpremnica_serials(otpremnica_xlsx)
    except Exception as exc:
        return [], ("GREŠKA_XLSX_OTPREMNICE", str(exc))
    return cache[otpremnica_xlsx], None


def lookup_main_records(index, parsed):
    """Redci iz excel.xlsx za dokument. Ako ELO sa slovom (npr. 955a) nema u excelu, uzima se ELO
    bez slova (955) - matching po modelu onda odabere prave serijske. Vraca (redci, koristen_elo)."""
    if not parsed:
        return [], None
    records = index.get((parsed["elo_key"], parsed["id_key"]), [])
    if records:
        return records, parsed["elo"]
    base = re.sub(r"[a-z]+$", "", parsed["elo_key"])
    if base != parsed["elo_key"]:
        records = index.get((base, parsed["id_key"]), [])
        if records:
            return records, base
    return [], None


def doc_otpremnice(index, parsed, docx_name, flags=None):
    """Lista otpremnica za dokument (bez duplikata); problemi se dodaju u flags."""
    def flag(code, details):
        if flags is not None:
            flags.append([docx_name, "", code, "", details])
    if not parsed:
        flag("KRIVI_NAZIV_DATOTEKE", "Očekivano: G1 ELO <elo>-<id>.docx")
        return []
    records, used_elo = lookup_main_records(index, parsed)
    if not records:
        flag("NIJE_NAĐENO_U_EXCELU", f"ELO-ID: {parsed['elo']}-{parsed['id']}")
        return []
    if used_elo != parsed["elo"]:
        flag("ELO_BEZ_SLOVA", f"{parsed['elo']}-{parsed['id']} nema u excelu; korišten {used_elo}-{parsed['id']} "
                              f"(sve njegove otpremnice, serijski se biraju po modelu)")
    out = []
    for r in choose_main_records(records):
        for part in split_otpremnice(r.otpremnica):
            if part not in out:
                out.append(part)
    if not out:
        flag("NEMA_OTPREMNICE", f"ELO-ID: {parsed['elo']}-{parsed['id']}")
    return out


def process_docx_files(index, serial_loader=load_serials_split, date_text=""):
    flags = []
    processed_count = 0
    skipped_count = 0
    rejected_count = 0
    total_entries = 0
    total_matched = 0

    if not INPUT_DOCX_DIR.exists():
        flags.append(["", "", "GREŠKA", "", f"Input folder ne postoji: {INPUT_DOCX_DIR}"])
        return flags, 0, 0, 0, [], 0, 0

    docx_files = sorted(
        [p for p in INPUT_DOCX_DIR.glob("*.docx") if not p.name.startswith("~$")],
        key=lambda p: p.name.casefold(),
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    serial_cache = {}

    for docx_path in docx_files:
        # Dokument ide u out/ samo ako je upisan barem jedan serijski (ostali redci dobiju '/'); problemi idu u zastavice.
        parsed = parse_docx_name(docx_path)
        out_name = output_docx_name(docx_path, parsed)   # u zastavicama ime kao u out/
        otpremnice = doc_otpremnice(index, parsed, out_name, flags)
        otpremnice_str = ", ".join(otpremnice)
        serial_records = []
        for otpremnica in otpremnice:
            recs, problem = serial_loader(otpremnica, serial_cache)
            if problem:
                flags.append([out_name, otpremnica, problem[0], "", problem[1]])
                continue
            serial_records.extend(
                SerialRecord(r.opis, r.serial, r.source_file, r.sheet, r.row, False) for r in recs
            )

        if otpremnice and not serial_records:
            flags.append([out_name, otpremnice_str, "NEMA_SERIJSKIH_BROJEVA", "", "Nijedna otpremnica nije dala serijske brojeve"])

        try:
            document = Document(docx_path)
        except Exception as exc:
            flags.append([out_name, otpremnice_str, "GREŠKA_DOCX", "", str(exc)])
            rejected_count += 1
            continue

        merged_count = merge_adjacent_tables_same_model(document, serial_records)
        if merged_count:
            flags.append([
                out_name, otpremnice_str, "SPOJENE_TABLICE", "",
                f"Spojeno {merged_count} susjednih tablica."
            ])

        equipment_tables = get_all_docx_equipment_tables(document)
        if not equipment_tables:
            flags.append([out_name, otpremnice_str, "NEMA_TABLICE", "", "DOCX nema tablicu s Model/Serijski broj"])

        doc_matched = 0
        doc_entries = 0
        for t_idx, (table, stavka_col_idx, kolicina_col_idx, model_col_idx, serial_col_idx) in enumerate(equipment_tables, 1):
            table_flags, entry_count, matched_count = assign_serials_to_docx_table(
                table=table,
                stavka_col_idx=stavka_col_idx,
                kolicina_col_idx=kolicina_col_idx,
                model_col_idx=model_col_idx,
                serial_col_idx=serial_col_idx,
                serial_records=serial_records,
            )
            total_entries += entry_count
            total_matched += matched_count
            doc_matched += matched_count
            doc_entries += entry_count
            for warning, serial, details in table_flags:
                flags.append([out_name, otpremnice_str, warning, serial, f"[tablica {t_idx}] {details}"])

        for rec in serial_records:
            if not rec.used:
                flags.append([out_name, otpremnice_str, "NEISKORIŠTEN_SERIJSKI", rec.serial,
                              f"{rec.opis} (nije upisan ni u jedan redak dokumenta)"])

        if doc_matched == 0:
            flags.append([
                out_name, otpremnice_str, "BEZ_IJEDNOG_SERIJSKOG", "",
                f"NIJE spremljen u out/ - nijedan serijski nije upisan (redaka: {doc_entries})"
            ])
            skipped_count += 1
            continue

        if date_text:
            if fill_delivery_date(document, date_text):
                flags.append([out_name, otpremnice_str, "DATUM_UPISAN", "", date_text])
            else:
                flags.append([out_name, otpremnice_str, "NEMA_DATUMA_U_DOKUMENTU", "",
                              "Nije nađen paragraf 'Datum isporuke:'"])

        try:
            remove_empty_pages(document)
        except Exception as exc:
            flags.append([out_name, otpremnice_str, "UPOZORENJE_CLEANUP", "", f"Greška pri uklanjanju praznih stranica: {exc}"])

        try:
            if ensure_signature_on_new_page(document):
                flags.append([out_name, otpremnice_str, "POTPISI_NOVA_STRANICA", "", "Tablica s potpisima prebačena na novu stranicu."])
        except Exception as exc:
            flags.append([out_name, otpremnice_str, "UPOZORENJE_POTPISI", "", f"Greška pri prebacivanju potpisa na novu stranicu: {exc}"])

        output_path = unique_output_path(OUTPUT_DIR / output_docx_name(docx_path, parsed))
        try:
            document.save(output_path)
            processed_count += 1
        except Exception as exc:
            flags.append([out_name, otpremnice_str, "GREŠKA_SPRESMANJA_DOCX", "", str(exc)])

    return flags, processed_count, skipped_count, rejected_count, docx_files, total_entries, total_matched


# ============================================================
# REPORT
# ============================================================

def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    warn_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    error_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    warning_col = next(
        (cell.column for cell in ws[1] if clean_display(cell.value).casefold() == "upozorenje"),
        None,
    )

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ok_fill = PatternFill(fill_type="solid", fgColor="E2EFDA")
    if warning_col:
        for row_num in range(2, ws.max_row + 1):
            warning = clean_display(ws.cell(row=row_num, column=warning_col).value)
            if warning in ERROR_FLAGS:
                fill = error_fill
            elif warning in INFO_FLAGS:
                fill = ok_fill
            elif warning:
                fill = warn_fill
            else:
                fill = None
            if fill:
                for col_num in range(1, ws.max_column + 1):
                    ws.cell(row=row_num, column=col_num).fill = fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            if cell.value is not None:
                lengths = [len(line) for line in str(cell.value).split("\n")]
                max_len = max(max_len, max(lengths) if lengths else 0)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 70)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def append_sheet(wb, title, headers, rows):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    style_sheet(ws)


ERROR_FLAGS = {
    "NIJE_MATCHANO", "GREŠKA", "GREŠKA_XLSX_OTPREMNICE", "GREŠKA_DOCX",
    "GREŠKA_SPRESMANJA_DOCX", "KRIVI_NAZIV_DATOTEKE", "NIJE_NAĐENO_U_EXCELU",
    "NEMA_OTPREMNICE", "NEMA_XLSX_OTPREMNICE", "NEMA_TABLICE", "NEMA_SERIJSKIH_BROJEVA",
    "NEMA_OTPREMNICE_U_SERIJSKIMA", "BEZ_IJEDNOG_SERIJSKOG", "NEMA_DATUMA_U_DOKUMENTU",
}
# informativno (zeleno), ne ide na list "Upozorenja"
INFO_FLAGS = {"SPOJENO", "DATUM_UPISAN", "SPOJENE_TABLICE", "POTPISI_NOVA_STRANICA"}
FLAG_LEGEND = [
    ["SPOJENO", "Serijski upisan, naziv modela isti (ili isti bez razmaka/interpunkcije)"],
    ["MATCH_BEZ_RAZMAKA", "Upisan; jedan naziv sadrzi drugi kad se maknu razmaci"],
    ["MATCH_RIJEČIMA", "Upisan po zajednickim rijecima (slican naziv) - provjeriti"],
    ["FUZZY_MATCH", "Upisan po slicnosti teksta (slab match) - obavezno provjeriti"],
    ["RAZLIČIT_MODEL", "Upisan, ali se brojevi u nazivu modela ne poklapaju - vjerojatno krivo"],
    ["BLIZAK_MATCH", "Upisan, ali postoji drugi gotovo jednako dobar kandidat"],
    ["NIJE_MATCHANO", "Redak bez serijskog (upisano '/') - nema odgovarajuceg serijskog"],
    ["NEISKORIŠTEN_SERIJSKI", "Serijski s otpremnice koji nije upisan nigdje u dokumentu"],
    ["NEMA_OTPREMNICE_U_SERIJSKIMA", "Otpremnica iz excel.xlsx ne postoji u tablici serijskih"],
    ["NIJE_NAĐENO_U_EXCELU", "ELO-ID iz imena dokumenta nema u excel.xlsx"],
    ["BEZ_IJEDNOG_SERIJSKOG", "Nijedan serijski nije upisan - dokument NIJE spremljen u out/ (ostaje u in/ za idući đir)"],
    ["ELO_BEZ_SLOVA", "ELO sa slovom (npr. 955a) nema u excelu; korišten ELO bez slova i sve njegove otpremnice"],
    ["OTPREMNICA_BEZ_DOKUMENTA", "Otpremnica iz tablice serijskih koja nije završila ni u jednom dokumentu"],
    ["DATUM_UPISAN", "Datum isporuke upisan na dno dokumenta"],
]


def write_flags_workbook(flags, docx_files, processed_count, skipped_count, rejected_count, total_entries, total_matched):
    errors = sum(1 for row in flags if row[2] in ERROR_FLAGS)
    counts = defaultdict(int)
    for row in flags:
        counts[row[2]] += 1

    wb = Workbook()
    wb.remove(wb.active)

    append_sheet(wb, "Sažetak", ["Stavka", "Vrijednost"], [
        ["Pronađeno DOCX datoteka", len(docx_files)],
        ["Spremljeno u out/", processed_count],
        ["Nije spremljeno (bez ijednog serijskog)", skipped_count],
        ["Nije moguće otvoriti/spremiti", rejected_count],
        ["Pronađeno redaka/opreme", total_entries],
        ["Matchano redaka/opreme", total_matched],
        ["Grešaka / nematchanih", errors],
        ["", ""],
    ] + [[f"Zastavica: {k}", v] for k, v in sorted(counts.items())])

    headers = ["Naziv datoteke", "Otpremnica", "Upozorenje", "Serijski broj", "Detalji"]
    append_sheet(wb, "Upozorenja", headers, [r for r in flags if r[2] not in INFO_FLAGS])
    append_sheet(wb, "Svi redci", headers, flags)
    append_sheet(wb, "Legenda", ["Zastavica", "Značenje"], FLAG_LEGEND)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_FLAGS_EXCEL)


# ============================================================
# MAIN
# ============================================================

def parse_args():
    import argparse
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--datum", default="", help='Datum isporuke za upis na dno dokumenta, npr. "14. 12. 2026." (prazno = ne upisuje se)')
    return ap.parse_args()


def main():
    args = parse_args()
    try:
        main_records = read_main_excel_records()
        index = build_main_index(main_records)
        flags, processed_count, skipped_count, rejected_count, docx_files, total_entries, total_matched = process_docx_files(
            index, date_text=args.datum)

        write_flags_workbook(
            flags=flags,
            docx_files=docx_files,
            processed_count=processed_count,
            skipped_count=skipped_count,
            rejected_count=rejected_count,
            total_entries=total_entries,
            total_matched=total_matched,
        )

        print(f"Main Excel records read: {len(main_records)}")
        print(f"DOCX files found: {len(docx_files)}")
        print(f"DOCX files saved to out/: {processed_count}")
        print(f"DOCX files without any serial: {skipped_count}")
        print(f"DOCX files failed to open: {rejected_count}")
        print(f"Entries found: {total_entries}")
        print(f"Entries matched: {total_matched}")
        print(f"Flags workbook saved to: {OUTPUT_FLAGS_EXCEL}")
        print(f"Edited DOCX files saved to: {OUTPUT_DIR}")
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise


if __name__ == "__main__":
    main()