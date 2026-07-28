#!/usr/bin/env python3
from pathlib import Path
from dataclasses import dataclass
from difflib import SequenceMatcher
import re
import unicodedata
import shutil

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIG
# ============================================================

INPUT_PDF_DIR = Path("in/neuneseno")
OUT_DIR = Path("out")
OUTPUT_EXCEL = OUT_DIR / "pdf_folder_mapping.xlsx"

GOOGLE_SCAN_ROOT = Path(r"G:\My Drive\posaoKING\Skenirani dokumenti")

ELO_EXCEL = Path("data/CARNET_G1_G2_plan_v0.22.xlsx")
ELU_EXCEL = Path("data/CARNET_G1_G2_plan usluga_v0.5.xlsx")

ELO_SHEETS = {
    "1": "G1_ planiranje",
    "2": "G2_ planiranje",
}

ELU_SHEETS = {
    "1": "G1_ plan usluga",
    "2": "G2_ plan usluga",
}

# Zero-based columns:
# A = 0
# B = 1
# C = 2
# D = 3
# E = 4
# F = 5
# G = 6

COL_PPZ = 1
COL_EL = 2
COL_ID = 3

# ELO workbook:
# B = PPZ
# C = EL
# D = ID
# F = Tip opreme
# G = Ustanova
ELO_COL_TIP = 5
ELO_COL_USTANOVA = 6

# ELU workbook:
# B = PPZ
# C = EL
# D = ID
# E = Tip opreme
# F = Ustanova
ELU_COL_TIP = 4
ELU_COL_USTANOVA = 5

START_ROW = 1
PPZ_VALUE_TO_WRITE_IF_EMPTY = 6

MIN_FOLDER_MATCH_SCORE = 0.35

PDF_NAME_PATTERN = re.compile(
    r"^G(?P<group>[12])\s+EL(?P<kind>[OU])\s+(?P<el>.+?)\s*[-–]\s*(?P<id>.+?)\.pdf$",
    re.IGNORECASE,
)

STOPWORDS = {
    "g1",
    "g2",
    "tip",
    "opreme",
    "oprema",
    "i",
    "s",
    "sa",
    "za",
    "u",
    "na",
    "od",
    "do",
    "po",
}


# ============================================================
# DATA
# ============================================================

@dataclass
class ExcelEntry:
    kind: str
    group: str
    sheet_name: str
    row_num: int
    el: str
    id_value: str
    ppz: str
    tip: str
    ustanova: str


# ============================================================
# TEXT HELPERS
# ============================================================

def clean(value):
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value).strip()

    if text.endswith(".0"):
        text = text[:-2]

    text = text.replace("\u00a0", " ")

    return re.sub(r"\s+", " ", text).strip()


def strip_accents(text):
    text = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in text if not unicodedata.combining(ch))


def normalize_key(value):
    text = clean(value).casefold()
    text = strip_accents(text)
    text = re.sub(r"\s+", "", text)

    if text.endswith(".0"):
        text = text[:-2]

    return text


def normalize_id(value):
    text = normalize_key(value)
    text = text.lstrip("0") or "0"
    return text


def normalize_match(value):
    text = clean(value).casefold()
    text = strip_accents(text)

    # Remove folder numbering like:
    # "20. Stolno računalo"
    text = re.sub(r"^\s*\d+\.\s*", "", text)

    text = re.sub(r"[^0-9a-zA-Zčćžšđ]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    return text


def words(value):
    return {
        word
        for word in normalize_match(value).split()
        if word and word not in STOPWORDS
    }


def match_score(tip_from_excel, folder_name):
    a = normalize_match(tip_from_excel)
    b = normalize_match(folder_name)

    if not a or not b:
        return 0.0

    if a == b:
        return 1.0

    compact_a = re.sub(r"\s+", "", a)
    compact_b = re.sub(r"\s+", "", b)

    if compact_a == compact_b:
        return 1.0

    if compact_a in compact_b or compact_b in compact_a:
        return 0.90

    aw = words(a)
    bw = words(b)
    shared = aw & bw

    if aw and bw and shared:
        smaller_coverage = len(shared) / max(1, min(len(aw), len(bw)))
        jaccard = len(shared) / max(1, len(aw | bw))
        seq = SequenceMatcher(None, a, b).ratio()

        return max(
            smaller_coverage,
            0.70 * smaller_coverage + 0.20 * jaccard + 0.10 * seq,
        )

    return SequenceMatcher(None, a, b).ratio() * 0.50


def parse_pdf_name(path):
    match = PDF_NAME_PATTERN.match(path.name)

    if not match:
        return None

    return {
        "group": match.group("group"),
        "kind": match.group("kind").upper(),  # O = ELO, U = ELU
        "el": clean(match.group("el")),
        "id": clean(match.group("id")),
    }


def split_el_values(value):
    text = clean(value)

    if not text:
        return []

    return [
        clean(part)
        for part in re.split(r"[\n\r]+", text)
        if clean(part)
    ]


# ============================================================
# EXCEL READING
# ============================================================

def load_excel_entries(excel_path, kind, sheets, col_tip, col_ustanova):
    if not excel_path.exists():
        raise FileNotFoundError(f"Excel not found: {excel_path}")

    wb = load_workbook(excel_path, data_only=False)
    entries = {}

    max_col = max(COL_PPZ, COL_EL, COL_ID, col_tip, col_ustanova) + 1

    for group, sheet_name in sheets.items():
        if sheet_name not in wb.sheetnames:
            print(f"WARNING: sheet not found: {sheet_name}")
            continue

        ws = wb[sheet_name]

        for row_num in range(START_ROW, ws.max_row + 1):
            row_values = [
                ws.cell(row=row_num, column=col_idx + 1).value
                for col_idx in range(max_col)
            ]

            ppz_raw = row_values[COL_PPZ]
            el_raw = row_values[COL_EL]
            id_raw = row_values[COL_ID]
            tip_raw = row_values[col_tip]
            ustanova_raw = row_values[col_ustanova]

            id_value = clean(id_raw)

            if not id_value:
                continue

            if clean(el_raw).casefold() in {"el", "elo", "elu"}:
                continue

            el_values = split_el_values(el_raw)

            if not el_values:
                continue

            for el in el_values:
                key = (
                    kind,
                    group,
                    normalize_key(el),
                    normalize_id(id_value),
                )

                entries[key] = ExcelEntry(
                    kind=kind,
                    group=group,
                    sheet_name=sheet_name,
                    row_num=row_num,
                    el=el,
                    id_value=id_value,
                    ppz=clean(ppz_raw),
                    tip=clean(tip_raw),
                    ustanova=clean(ustanova_raw),
                )

    return wb, entries


def write_ppz_if_empty(wb, entry):
    ws = wb[entry.sheet_name]
    cell = ws.cell(row=entry.row_num, column=COL_PPZ + 1)

    current_value = clean(cell.value)

    if current_value:
        return current_value, f"ppz exists: {current_value}"

    cell.value = PPZ_VALUE_TO_WRITE_IF_EMPTY
    return str(PPZ_VALUE_TO_WRITE_IF_EMPTY), ""


# ============================================================
# GOOGLE DRIVE FOLDER MATCHING
# ============================================================

def get_type_root(kind, group):
    if kind == "O":
        return GOOGLE_SCAN_ROOT / f"G{group}"

    return GOOGLE_SCAN_ROOT / "ELU skenirani dokumenti" / f"G{group}"


def list_type_folders(kind, group):
    root = get_type_root(kind, group)

    if not root.exists():
        print(f"WARNING: folder does not exist: {root}")
        return []

    return sorted(
        [p for p in root.iterdir() if p.is_dir()],
        key=lambda p: p.name.casefold(),
    )


def best_folder_name(tip_from_excel, folders):
    if not tip_from_excel or not folders:
        return tip_from_excel

    best_folder = None
    best_score = 0.0

    for folder in folders:
        score = match_score(tip_from_excel, folder.name)

        if score > best_score:
            best_score = score
            best_folder = folder

    if best_folder and best_score >= MIN_FOLDER_MATCH_SCORE:
        return best_folder.name

    return tip_from_excel


# ============================================================
# OUTPUT EXCEL
# ============================================================

def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_output(rows, skipped_rows):
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()

    ws = wb.active
    ws.title = "PDF map"

    ws.append([
        "ELO/ELU",
        "GRUPA",
        "EL",
        "ID",
        "Tip",
        "Ustanova",
        "Flags",
    ])

    for row in rows:
        ws.append(row)

    style_sheet(ws)

    if skipped_rows:
        ws2 = wb.create_sheet("Skipped")

        ws2.append([
            "PDF",
            "Reason",
            "Parsed kind",
            "Group",
            "EL",
            "ID",
            "Lookup key",
        ])

        for row in skipped_rows:
            ws2.append(row)

        style_sheet(ws2)

    wb.save(OUTPUT_EXCEL)


def save_modified_workbook(wb, source_path):
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    output_path = OUT_DIR / source_path.name
    wb.save(output_path)
    return output_path


# ============================================================
# MAIN
# ============================================================

def main():
    if not INPUT_PDF_DIR.exists():
        raise FileNotFoundError(f"Input folder not found: {INPUT_PDF_DIR}")

    elo_wb, elo_entries = load_excel_entries(
        excel_path=ELO_EXCEL,
        kind="O",
        sheets=ELO_SHEETS,
        col_tip=ELO_COL_TIP,
        col_ustanova=ELO_COL_USTANOVA,
    )

    elu_wb, elu_entries = load_excel_entries(
        excel_path=ELU_EXCEL,
        kind="U",
        sheets=ELU_SHEETS,
        col_tip=ELU_COL_TIP,
        col_ustanova=ELU_COL_USTANOVA,
    )

    lookup = {}
    lookup.update(elo_entries)
    lookup.update(elu_entries)

    folder_cache = {}
    output_rows = []
    skipped_rows = []

    pdf_files = sorted(
        [
            p for p in INPUT_PDF_DIR.glob("*.pdf")
            if not p.name.startswith("~$")
        ],
        key=lambda p: p.name.casefold(),
    )

    elo_changed = False
    elu_changed = False

    for pdf_path in pdf_files:
        parsed = parse_pdf_name(pdf_path)

        if not parsed:
            print(f"SKIP bad PDF name: {pdf_path.name}")
            skipped_rows.append([
                pdf_path.name,
                "BAD PDF NAME",
                "",
                "",
                "",
                "",
                "",
            ])
            continue

        kind = parsed["kind"]
        group = parsed["group"]
        el = parsed["el"]
        id_value = parsed["id"]

        key = (
            kind,
            group,
            normalize_key(el),
            normalize_id(id_value),
        )

        entry = lookup.get(key)

        if not entry:
            print(f"NOT FOUND: {pdf_path.name} -> key={key}")
            skipped_rows.append([
                pdf_path.name,
                "NOT FOUND IN EXCEL",
                "ELO" if kind == "O" else "ELU",
                f"G{group}",
                el,
                id_value,
                str(key),
            ])
            continue

        if kind == "O":
            _ppz_value, flags = write_ppz_if_empty(elo_wb, entry)
            if not entry.ppz:
                elo_changed = True
        else:
            _ppz_value, flags = write_ppz_if_empty(elu_wb, entry)
            if not entry.ppz:
                elu_changed = True

        folder_key = (kind, group)

        if folder_key not in folder_cache:
            folder_cache[folder_key] = list_type_folders(kind, group)

        folder_name = best_folder_name(entry.tip, folder_cache[folder_key])

        kind_label = "ELO" if kind == "O" else "ELU"

        output_rows.append([
            kind_label,
            f"G{group}",
            el,
            id_value,
            folder_name,
            entry.ustanova,
            flags,
        ])

    write_output(output_rows, skipped_rows)

    elo_output = save_modified_workbook(elo_wb, ELO_EXCEL)
    elu_output = save_modified_workbook(elu_wb, ELU_EXCEL)

    print("Done.")
    print(f"PDF files read: {len(pdf_files)}")
    print(f"Rows written: {len(output_rows)}")
    print(f"Skipped PDFs: {len(skipped_rows)}")
    print(f"Mapping output: {OUTPUT_EXCEL}")
    print(f"ELO workbook output: {elo_output}")
    print(f"ELU workbook output: {elu_output}")


if __name__ == "__main__":
    main()