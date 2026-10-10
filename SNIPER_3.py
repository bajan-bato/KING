#!/usr/bin/env python3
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


# ============================================================
# CONFIG
# ============================================================

DATA_DIR = Path("data/serijski")
INPUT_EXCEL = DATA_DIR / "excel.xlsx"
INPUT_DOCX_DIR = Path("in")
OUTPUT_DIR = Path("out")
OUTPUT_FLAGS_EXCEL = OUTPUT_DIR / "zastavice.xlsx"

SHEETS_TO_READ = None
START_ROW = 1

COL_ELO = "B"
COL_ID = "C"
COL_OTPREMNICA = "D"
COL_TIP = "E"

NO_SERIAL_TEXT = "/"

DOCX_NAME_PATTERN = re.compile(
    r"^G(?P<group>\d+)\s+ELO\s+(?P<elo>.+?)\s*[-–]\s*(?P<id>.+?)\.docx$",
    re.IGNORECASE,
)

DOCX_TABLE_INDEX = 1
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
    "Opis materijala",
    "opis",
    "model",
    "naziv",
    "tip",
    "artikl",
]

OTPREMNICA_SERIJSKI_HEADER_CANDIDATES = [
    "Serijski broj",
    "serijski",
    "serial",
    "serial number",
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
    text = text.replace("\u00a0", " ")
    text = text.replace("\n", " ")
    text = text.replace("\r", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_key(value) -> str:
    return clean_display(value).casefold()


def normalize_for_match(value) -> str:
    text = clean_display(value)
    text = strip_accents(text).casefold()
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("+", " plus ")
    text = re.sub(r"([a-z])([A-Z])", r"\1 \2", text)
    text = re.sub(r"[^0-9a-zA-Z]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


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

    q_set = set(q_tokens)
    c_set = set(c_tokens)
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

    score = (
        0.42 * smaller_coverage
        + 0.24 * query_coverage
        + 0.12 * candidate_coverage
        + 0.12 * jaccard
        + 0.10 * seq
    )

    if q_norm in c_norm or c_norm in q_norm:
        score += 0.18

    if q_compact and c_compact and (q_compact in c_compact or c_compact in q_compact):
        score += 0.18

    q_nums = numeric_tokens(q_set)
    c_nums = numeric_tokens(c_set)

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
    shared, smaller_coverage, query_coverage = shared_word_info(query_text, candidate_text)

    if q_norm and c_norm and q_norm == c_norm:
        return "EXACT", ""

    if q_compact and c_compact and q_compact == c_compact:
        return "COMPACT", ""

    if q_compact and c_compact and (q_compact in c_compact or c_compact in q_compact):
        return "COMPACT", ""

    if shared and smaller_coverage >= WORD_MATCH_MIN_COVERAGE:
        words = ", ".join(sorted(shared))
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
    text = text.replace("<br>", "\n")
    text = text.replace("<br/>", "\n")
    text = text.replace("<br />", "\n")
    text = text.replace("\r\n", "\n")
    text = text.replace("\r", "\n")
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
        "elo": clean_display(match.group("elo")),
        "id": clean_display(match.group("id")),
        "elo_key": normalize_key(match.group("elo")),
        "id_key": normalize_key(match.group("id")),
    }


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
# MAIN EXCEL
# ============================================================

def read_main_excel_records():
    if not INPUT_EXCEL.exists():
        raise FileNotFoundError(f"Excel file not found: {INPUT_EXCEL}")

    wb = load_workbook(INPUT_EXCEL, data_only=True)
    sheet_names = SHEETS_TO_READ if SHEETS_TO_READ else wb.sheetnames
    records = []

    for sheet_name in sheet_names:
        if sheet_name not in wb.sheetnames:
            continue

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


def choose_main_record(records_for_key):
    with_otpremnica = [record for record in records_for_key if record.otpremnica]
    return with_otpremnica[0] if with_otpremnica else records_for_key[0]


# ============================================================
# OTPREMNICA XLSX
# ============================================================

def find_otpremnica_xlsx(otpremnica):
    raw = clean_display(otpremnica)
    if not raw:
        return None

    candidates = [
        OTPREMNICA_XLSX_DIR / f"{raw}.xlsx",
        OTPREMNICA_XLSX_DIR / f"{raw}.XLSX",
        OTPREMNICA_XLSX_DIR / f"{raw}.xlsm",
        OTPREMNICA_XLSX_DIR / f"{raw}.XLSM",
    ]

    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw).strip()
    if safe != raw:
        candidates.extend([
            OTPREMNICA_XLSX_DIR / f"{safe}.xlsx",
            OTPREMNICA_XLSX_DIR / f"{safe}.XLSX",
            OTPREMNICA_XLSX_DIR / f"{safe}.xlsm",
            OTPREMNICA_XLSX_DIR / f"{safe}.XLSM",
        ])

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
        raise ValueError(f"Could not detect Opis/Model column in {otpremnica_xlsx}. Set OTPREMNICA_MODEL_COL manually.")
    if not serial_col_idx:
        raise ValueError(f"Could not detect Serijski column in {otpremnica_xlsx}. Set OTPREMNICA_SERIJSKI_COL manually.")

    detected_header_rows = [r for r in [model_header_row, serial_header_row] if r is not None]
    start_row = max(max(detected_header_rows) + 1, OTPREMNICA_START_ROW) if detected_header_rows else OTPREMNICA_START_ROW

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


def get_docx_table_and_columns(document):
    if len(document.tables) <= DOCX_TABLE_INDEX:
        return None, None, None, None, None, "Missing configured DOCX table"

    table = document.tables[DOCX_TABLE_INDEX]
    if not table.rows:
        return table, None, None, None, None, "Configured DOCX table has no rows"

    stavka_col_idx = detect_docx_column_by_header(table, DOCX_STAVKA_HEADER_TEXT)
    kolicina_col_idx = detect_docx_column_by_header(table, DOCX_KOLICINA_HEADER_TEXT)
    model_col_idx = detect_docx_column_by_header(table, DOCX_MODEL_HEADER_TEXT)
    serial_col_idx = detect_docx_column_by_header(table, DOCX_SERIAL_HEADER_TEXT)

    warnings = []

    if stavka_col_idx is None:
        stavka_col_idx = DOCX_FALLBACK_STAVKA_COL_IDX
        warnings.append(f"Could not detect DOCX Stavka column. Using fallback index {stavka_col_idx}.")
    if kolicina_col_idx is None:
        kolicina_col_idx = DOCX_FALLBACK_KOLICINA_COL_IDX
        warnings.append(f"Could not detect DOCX Količina column. Using fallback index {kolicina_col_idx}.")
    if model_col_idx is None:
        model_col_idx = DOCX_FALLBACK_MODEL_COL_IDX
        warnings.append(f"Could not detect DOCX Model column. Using fallback index {model_col_idx}.")
    if serial_col_idx is None:
        serial_col_idx = DOCX_FALLBACK_SERIAL_COL_IDX
        warnings.append(f"Could not detect DOCX Serijski broj column. Using fallback index {serial_col_idx}.")

    return table, stavka_col_idx, kolicina_col_idx, model_col_idx, serial_col_idx, "\n".join(warnings)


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


def find_best_unused_serial(row_info, serial_records):
    scored = []

    for idx, rec in enumerate(serial_records):
        if rec.used:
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
        if idx == already_chosen_idx or rec.used:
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

        best_score, best_idx, best_rec, best_source, best_matched_text, method, method_details = best

        if best_score < BEST_MATCH_MIN_SCORE:
            set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], NO_SERIAL_TEXT)
            flags.append(["NIJE_MATCHANO", NO_SERIAL_TEXT, visible_name])
            row_idx += 1
            continue

        set_cell_text_arial_11(table.rows[row_idx].cells[serial_col_idx], best_rec.serial)
        best_rec.used = True
        matched_count += 1

        warning = make_match_flag(method)
        if warning:
            details = f"{visible_name} -> {best_rec.opis}; {method_details}"
            flags.append([warning, best_rec.serial, details])

        if second and (best_score - second[0]) < AMBIGUOUS_SCORE_MARGIN:
            flags.append([
                "BLIZAK_MATCH",
                best_rec.serial,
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
                    score, extra_idx, extra_rec, extra_source, extra_matched_text, extra_method, extra_details = extra_matches.pop(0)
                    set_cell_text_arial_11(table.rows[new_row_idx].cells[serial_col_idx], extra_rec.serial)
                    extra_rec.used = True
                    matched_count += 1

                    warning = make_match_flag(extra_method)
                    if warning:
                        flags.append([
                            warning,
                            extra_rec.serial,
                            f"{visible_name} -> {extra_rec.opis}; {extra_details}",
                        ])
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
# PROCESSING
# ============================================================

def process_docx_files(index):
    flags = []
    processed_count = 0
    skipped_count = 0
    total_entries = 0
    total_matched = 0

    if not INPUT_DOCX_DIR.exists():
        flags.append(["", "", "GREŠKA", "", f"Input folder ne postoji: {INPUT_DOCX_DIR}"])
        return flags, 0, 0, [], 0, 0

    docx_files = sorted(
        [p for p in INPUT_DOCX_DIR.glob("*.docx") if not p.name.startswith("~$")],
        key=lambda p: p.name.casefold(),
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    serial_cache = {}

    for docx_path in docx_files:
        parsed = parse_docx_name(docx_path)

        if not parsed:
            flags.append([docx_path.name, "", "KRIVI_NAZIV_DATOTEKE", "", "Očekivano: G1 ELO <elo>-<id>.docx"])
            continue

        key = (parsed["elo_key"], parsed["id_key"])
        records_for_key = index.get(key, [])

        if not records_for_key:
            flags.append([docx_path.name, "", "NIJE_NAĐENO_U_EXCELU", "", f"ELO-ID: {parsed['elo']}-{parsed['id']}"])
            continue

        record = choose_main_record(records_for_key)

        if not record.otpremnica:
            flags.append([docx_path.name, "", "NEMA_OTPREMNICE", "", f"ELO-ID: {parsed['elo']}-{parsed['id']}"])
            continue

        otpremnica_xlsx = find_otpremnica_xlsx(record.otpremnica)

        if not otpremnica_xlsx:
            flags.append([docx_path.name, record.otpremnica, "NEMA_XLSX_OTPREMNICE", "", "Nije pronađen XLSX za otpremnicu"])
            continue

        try:
            if otpremnica_xlsx not in serial_cache:
                serial_cache[otpremnica_xlsx] = read_otpremnica_serials(otpremnica_xlsx)
            serial_records = [SerialRecord(r.opis, r.serial, r.source_file, r.sheet, r.row, False) for r in serial_cache[otpremnica_xlsx]]
        except Exception as exc:
            flags.append([docx_path.name, record.otpremnica, "GREŠKA_XLSX_OTPREMNICE", "", str(exc)])
            continue

        try:
            document = Document(docx_path)
        except Exception as exc:
            flags.append([docx_path.name, record.otpremnica, "GREŠKA_DOCX", "", str(exc)])
            continue

        table, stavka_col_idx, kolicina_col_idx, model_col_idx, serial_col_idx, table_warning = get_docx_table_and_columns(document)

        if table_warning:
            flags.append([docx_path.name, record.otpremnica, "UPOZORENJE_TABLICA", "", table_warning])

        if table is None:
            flags.append([docx_path.name, record.otpremnica, "NEMA_TABLICE", "", "DOCX nema konfiguriranu tablicu"])
            continue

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

        for warning, serial, details in table_flags:
            flags.append([docx_path.name, record.otpremnica, warning, serial, details])

        if matched_count == 0:
            flags.append([
                docx_path.name,
                record.otpremnica,
                "PRESKOČENO_BEZ_MATCHA",
                "",
                f"Nema upisanih serijskih brojeva (pronađeno redaka: {entry_count})"
            ])
            skipped_count += 1
            continue

        output_path = unique_output_path(OUTPUT_DIR / docx_path.name)

        try:
            document.save(output_path)
            processed_count += 1
        except Exception as exc:
            flags.append([docx_path.name, record.otpremnica, "GREŠKA_SPRESMANJA_DOCX", "", str(exc)])

    return flags, processed_count, skipped_count, docx_files, total_entries, total_matched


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

    warning_col = None
    for cell in ws[1]:
        if clean_display(cell.value).casefold() == "upozorenje":
            warning_col = cell.column
            break

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    if warning_col:
        for row_num in range(2, ws.max_row + 1):
            warning = clean_display(ws.cell(row=row_num, column=warning_col).value)

            if warning in {"NIJE_MATCHANO", "GREŠKA", "GREŠKA_XLSX_OTPREMNICE", "GREŠKA_DOCX", "GREŠKA_SPRESMANJA_DOCX"}:
                fill = error_fill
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
                line_lengths = [len(line) for line in str(cell.value).split("\n")]
                max_len = max(max_len, max(line_lengths) if line_lengths else 0)

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 70)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def append_sheet(wb, title, headers, rows):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    style_sheet(ws)


def write_flags_workbook(flags, docx_files, processed_count, skipped_count, total_entries, total_matched):
    errors = sum(1 for row in flags if row[2] in {
        "NIJE_MATCHANO",
        "GREŠKA",
        "GREŠKA_XLSX_OTPREMNICE",
        "GREŠKA_DOCX",
        "GREŠKA_SPRESMANJA_DOCX",
        "KRIVI_NAZIV_DATOTEKE",
        "NIJE_NAĐENO_U_EXCELU",
        "NEMA_OTPREMNICE",
        "NEMA_XLSX_OTPREMNICE",
        "NEMA_TABLICE",
    })

    wb = Workbook()
    wb.remove(wb.active)

    append_sheet(wb, "Sažetak", ["Stavka", "Vrijednost"], [
        ["Pronađeno DOCX datoteka", len(docx_files)],
        ["Spremljeno u out/", processed_count],
        ["Preskočeno (bez matcha)", skipped_count],
        ["Pronađeno redaka/opreme", total_entries],
        ["Matchano redaka/opreme", total_matched],
        ["Grešaka / nematchanih", errors],
        ["Upozorenja ukupno", len(flags)],
    ])

    append_sheet(wb, "Upozorenja", [
        "Naziv datoteke",
        "Otpremnica",
        "Upozorenje",
        "Serijski broj",
        "Detalji",
    ], flags)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_FLAGS_EXCEL)


# ============================================================
# MAIN
# ============================================================

def main():
    try:
        main_records = read_main_excel_records()
        index = build_main_index(main_records)

        flags, processed_count, skipped_count, docx_files, total_entries, total_matched = process_docx_files(index)

        write_flags_workbook(
            flags=flags,
            docx_files=docx_files,
            processed_count=processed_count,
            skipped_count=skipped_count,
            total_entries=total_entries,
            total_matched=total_matched,
        )

        print(f"Main Excel records read: {len(main_records)}")
        print(f"DOCX files found: {len(docx_files)}")
        print(f"DOCX files saved to out/: {processed_count}")
        print(f"DOCX files skipped (no match): {skipped_count}")
        print(f"Entries found: {total_entries}")
        print(f"Entries matched: {total_matched}")
        print(f"Flags workbook saved to: {OUTPUT_FLAGS_EXCEL}")
        print(f"Edited DOCX files saved to: {OUTPUT_DIR}")

    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise


if __name__ == "__main__":
    main()