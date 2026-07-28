#!/usr/bin/env python3
"""
Match EL/ID/otpremnica from first Excel, join with otpremnica/opis/serijski from second Excel,
fill Word templates (second table, columns "Model" and "Serijski broj") with serial numbers.

Matching supports:
  - exact match
  - match without spaces/punctuation
  - word-overlap match
  - fuzzy fallback

If second Excel has more opis/serijski entries than the DOCX table has rows,
the script duplicates the last DOCX data row until counts match, then fills serials.

Outputs:
  - joined.xlsx
  - flagged_rows.xlsx, if needed
  - flags.xlsx (with sheets: Sažetak, Upozorenja, Matches)
  - edited DOCX files in out/
"""

import os
import re
import pandas as pd
import unicodedata
from pathlib import Path
from copy import deepcopy
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from difflib import SequenceMatcher
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side


# ========== CONFIGURATION ==========

EXCEL1_PATH = "data/serijski/excel.xlsx"
EXCEL1_SHEET = "Sheet1"
EXCEL1_COL_EL = 1
EXCEL1_COL_ID = 2
EXCEL1_COL_OTP = 3

EXCEL2_PATH = "data/serijski/serijski.xlsx"
EXCEL2_SHEET = "Sheet1"
EXCEL2_COL_OTP = 2
EXCEL2_COL_OPIS = 4
EXCEL2_COL_SER = 5

INPUT_DIR = "in"
OUTPUT_DIR = "out"
DEFAULT_ROW_HEIGHT = 30

TABLE_INDEX = 1
MODEL_COL_NAME = "Model"
SER_COL_NAME = "Serijski broj"

FONT_NAME = "Arial"
FONT_SIZE_PT = 11

BEST_MATCH_MIN_SCORE = 0.384
WORD_MATCH_MIN_COVERAGE = 0.60

FLAGS_XLSX = "flags.xlsx"

MATCH_STOPWORDS = {
    "i", "s", "sa", "za", "u", "na", "od", "do", "po",
    "the", "a", "an",
    "tip", "model", "oprema", "uredaj", "uređaj",
    "kom", "komad", "komada",
    "broj", "serijski", "materijala", "opis",
    "led", "panel",
}

# ===================================


def clean_text(value):
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    text = text.replace("\u00a0", " ")
    return re.sub(r"\s+", " ", text).strip()


def strip_accents(text):
    text = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in text if not unicodedata.combining(ch))


def normalize_for_match(value):
    text = clean_text(value)
    text = strip_accents(text).casefold()
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("+", " plus ")
    text = re.sub(r"[^0-9a-zA-Z]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def compact_for_match(value):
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


def match_score(model_text, opis_text):
    model_norm = normalize_for_match(model_text)
    opis_norm = normalize_for_match(opis_text)

    if not model_norm or not opis_norm:
        return 0.0, "EMPTY", ""

    model_compact = compact_for_match(model_text)
    opis_compact = compact_for_match(opis_text)

    if model_norm == opis_norm:
        return 1.0, "TOČNO", f"{model_text} <==> {opis_text}"

    if model_compact and opis_compact and model_compact == opis_compact:
        return 1.0, "BEZ_RAZMAKA", f"{model_text} <==> {opis_text}"

    model_tokens = tokenize_for_match(model_text)
    opis_tokens = tokenize_for_match(opis_text)

    if not model_tokens or not opis_tokens:
        score = SequenceMatcher(None, model_norm, opis_norm).ratio()
        return score, "FUZZY", f"{model_text} <==> {opis_text}"

    model_set = set(model_tokens)
    opis_set = set(opis_tokens)
    shared = model_set & opis_set

    seq = SequenceMatcher(None, model_norm, opis_norm).ratio()

    if not shared:
        if model_compact and opis_compact and (model_compact in opis_compact or opis_compact in model_compact):
            return max(0.62, seq), "BEZ_RAZMAKA", f"{model_text} <==> {opis_text}"
        return seq * 0.35, "FUZZY", f"{model_text} <==> {opis_text}"

    smaller_coverage = len(shared) / max(1, min(len(model_set), len(opis_set)))
    model_coverage = len(shared) / max(1, len(model_set))
    opis_coverage = len(shared) / max(1, len(opis_set))
    jaccard = len(shared) / max(1, len(model_set | opis_set))

    score = (
        0.42 * smaller_coverage
        + 0.24 * model_coverage
        + 0.12 * opis_coverage
        + 0.12 * jaccard
        + 0.10 * seq
    )

    if model_norm in opis_norm or opis_norm in model_norm:
        score += 0.18

    if model_compact and opis_compact and (model_compact in opis_compact or opis_compact in model_compact):
        score += 0.18

    model_nums = numeric_tokens(model_set)
    opis_nums = numeric_tokens(opis_set)

    if model_nums and opis_nums:
        shared_nums = model_nums & opis_nums
        if shared_nums:
            score += 0.12 * (len(shared_nums) / max(1, min(len(model_nums), len(opis_nums))))
        else:
            score -= 0.18

    method = "MATCH_RIJEČIMA" if smaller_coverage >= WORD_MATCH_MIN_COVERAGE else "FUZZY"
    return max(0.0, min(score, 1.0)), method, f"{model_text} <==> {opis_text}"


def clean_el(el):
    return re.sub(r"\s+", "", str(el).strip())


def parse_el_otp_pair(el_cell, otp_cell):
    if pd.isna(el_cell) or pd.isna(otp_cell):
        return [], False

    el_str = str(el_cell).strip()
    otp_str = str(otp_cell).strip()

    el_list = [clean_el(e) for e in re.split(r"[\n\r]+", el_str) if e.strip()]
    otp_lines = [line.strip() for line in re.split(r"[\n\r]+", otp_str) if line.strip()]

    otp_numbers = []
    for line in otp_lines:
        parts = line.split()
        otp_numbers.append(parts[0].strip() if parts else "")

    otp_list = [o for o in otp_numbers if o]

    if not el_list or not otp_list:
        return [], False

    if len(el_list) == 1 and len(otp_list) == 1:
        return [(el_list[0], otp_list[0])], False

    if len(el_list) == len(otp_list):
        return [(el_list[i], otp_list[i]) for i in range(len(el_list))], False

    return [], True


def load_second_excel():
    try:
        df = pd.read_excel(EXCEL2_PATH, sheet_name=EXCEL2_SHEET, header=None, dtype=str, engine="openpyxl")
    except Exception as e:
        print(f"Error reading second Excel: {e}")
        return {}, {}

    otp_to_entries = defaultdict(list)
    otp_to_row_count = defaultdict(int)

    for _, row in df.iterrows():
        otp_cell = row[EXCEL2_COL_OTP] if len(row) > EXCEL2_COL_OTP else None
        opis_cell = row[EXCEL2_COL_OPIS] if len(row) > EXCEL2_COL_OPIS else None
        ser_cell = row[EXCEL2_COL_SER] if len(row) > EXCEL2_COL_SER else None

        if pd.isna(otp_cell) or pd.isna(opis_cell) or pd.isna(ser_cell):
            continue

        otp_clean = str(otp_cell).strip().lstrip("0")
        opis = str(opis_cell).strip()
        ser = str(ser_cell).strip()

        if not otp_clean or not opis or not ser:
            continue

        otp_to_entries[otp_clean].append((opis, ser))
        otp_to_row_count[otp_clean] += 1

    return otp_to_entries, otp_to_row_count


def load_first_excel(otp_to_entries):
    try:
        df = pd.read_excel(EXCEL1_PATH, sheet_name=EXCEL1_SHEET, header=None, dtype=str, engine="openpyxl")
    except Exception as e:
        print(f"Error reading first Excel: {e}")
        return [], []

    mapping = []
    flagged_rows = []

    for idx, row in df.iterrows():
        el_cell = row[EXCEL1_COL_EL] if len(row) > EXCEL1_COL_EL else None
        id_cell = row[EXCEL1_COL_ID] if len(row) > EXCEL1_COL_ID else None
        otp_cell = row[EXCEL1_COL_OTP] if len(row) > EXCEL1_COL_OTP else None

        if pd.isna(id_cell):
            continue

        id_val = str(id_cell).strip()
        pairs, flagged = parse_el_otp_pair(el_cell, otp_cell)

        if flagged:
            flagged_rows.append((idx + 1, el_cell, id_val, otp_cell, []))
        else:
            for el, otp in pairs:
                mapping.append((el, id_val, otp))

    return mapping, flagged_rows


def write_dataframe_to_excel_with_formatting(df, filepath, sheet_name="Sheet1"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    for col_idx, col_name in enumerate(df.columns, 1):
        ws.cell(row=1, column=col_idx, value=col_name)

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    for col_idx, col_name in enumerate(df.columns, 1):
        col_letter = get_column_letter(col_idx)
        max_len = len(col_name)

        for row_idx in range(2, len(df) + 2):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value:
                max_len = max(max_len, len(str(cell_value)))

        ws.column_dimensions[col_letter].width = min(max_len + 2, 50)

    for row_idx in range(1, len(df) + 2):
        ws.row_dimensions[row_idx].height = DEFAULT_ROW_HEIGHT

    wb.save(filepath)


def parse_docx_filename(filename):
    pattern = r"^G([12])\s+ELO\s+([0-9]+[a-z]?)\s*[-–]\s*([0-9]+)\.docx$"
    m = re.match(pattern, filename, re.IGNORECASE)
    if m:
        return int(m.group(1)), m.group(2), m.group(3)
    return None, None, None


def set_cell_text(cell, text, font_name=FONT_NAME, font_size=FONT_SIZE_PT):
    cell.text = ""
    paragraph = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    run = paragraph.add_run(str(text) if text is not None else "")
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def duplicate_last_data_row(table):
    last_row = table.rows[-1]
    new_tr = deepcopy(last_row._tr)
    table._tbl.append(new_tr)
    return table.rows[-1]


def expand_docx_rows_if_needed(table, target_data_rows_count):
    current_data_rows_count = max(0, len(table.rows) - 1)

    if target_data_rows_count <= current_data_rows_count:
        return 0

    if current_data_rows_count == 0:
        return -1

    added = target_data_rows_count - current_data_rows_count

    for _ in range(added):
        duplicate_last_data_row(table)

    return added


def find_best_entry(model_text, entries):
    best = None
    best_score = 0.0
    best_method = ""
    best_details = ""

    for idx, entry in enumerate(entries):
        if entry["used"]:
            continue

        score, method, details = match_score(model_text, entry["opis"])

        if score > best_score:
            best = idx
            best_score = score
            best_method = method
            best_details = details

    if best is None or best_score < BEST_MATCH_MIN_SCORE:
        return None, best_score, best_method, best_details

    return best, best_score, best_method, best_details


def fill_serial_numbers_by_model(doc, otp_entries, otp, filename, match_details_accum):
    """
    Returns:
      success, message, flags
      match_details_accum is appended with (filename, model, opis, ser, method, score)
    """
    flags = []

    if len(doc.tables) <= TABLE_INDEX:
        return False, f"Document has fewer than {TABLE_INDEX + 1} tables.", flags

    table = doc.tables[TABLE_INDEX]
    header = table.rows[0]

    model_col_idx = None
    ser_col_idx = None

    for idx, cell in enumerate(header.cells):
        text = cell.text.strip().lower()
        if MODEL_COL_NAME.lower() in text:
            model_col_idx = idx
        if SER_COL_NAME.lower() in text:
            ser_col_idx = idx

    if model_col_idx is None or ser_col_idx is None:
        return False, f"Columns '{MODEL_COL_NAME}' or '{SER_COL_NAME}' not found.", flags

    original_docx_rows = max(0, len(table.rows) - 1)
    excel_rows = len(otp_entries)

    if original_docx_rows > excel_rows:
        return False, f"DOCX has {original_docx_rows} rows, second Excel has only {excel_rows} opis/serijski entries for otpremnica {otp}.", flags

    added_rows = expand_docx_rows_if_needed(table, excel_rows)

    if added_rows == -1:
        return False, f"DOCX table has no data rows, cannot duplicate rows for otpremnica {otp}.", flags

    if added_rows > 0:
        flags.append([
            "DODANI_REDCI_DOCX",
            "",
            f"Dodano {added_rows} redaka u DOCX jer DOCX ima {original_docx_rows}, a Excel ima {excel_rows} serijskih."
        ])

    data_rows = list(table.rows[1:])

    entries = [
        {
            "opis": opis,
            "ser": ser,
            "used": False,
        }
        for opis, ser in otp_entries
    ]

    for row in data_rows:
        model_text = row.cells[model_col_idx].text.strip()

        if not model_text:
            continue

        best_idx, best_score, method, details = find_best_entry(model_text, entries)

        if best_idx is None:
            return False, f"Model '{model_text}' does not match any opis from second Excel for otpremnica {otp}. Best score={best_score:.3f}.", flags

        entry = entries[best_idx]
        entry["used"] = True

        ser = entry["ser"]
        set_cell_text(row.cells[ser_col_idx], ser)

        # Dodaj u izvještaj
        match_details_accum.append((
            filename,
            model_text,
            entry["opis"],
            ser,
            method,
            best_score
        ))

        if method != "TOČNO":
            flags.append([method, ser, details])

    unused = [entry for entry in entries if not entry["used"]]
    if unused:
        unused_text = "; ".join(f"{entry['opis']} / {entry['ser']}" for entry in unused)
        return False, f"Some serial entries were not used for otpremnica {otp}: {unused_text}", flags

    return True, None, flags


def style_flags_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    warning_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    error_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")

    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    warning_col = None
    for cell in ws[1]:
        if str(cell.value).strip().casefold() == "upozorenje":
            warning_col = cell.column
            break

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    error_flags = {
        "GREŠKA",
        "KRIVI_NAZIV_DATOTEKE",
        "NEMA_OTPREMNICE",
        "NEMA_SERIJSKIH_ZA_OTPREMNICU",
        "NIJE_MATCHANO",
    }

    if warning_col:
        for row_num in range(2, ws.max_row + 1):
            warning = str(ws.cell(row=row_num, column=warning_col).value or "")
            fill = error_fill if warning in error_flags else warning_fill

            for col_num in range(1, ws.max_column + 1):
                ws.cell(row=row_num, column=col_num).fill = fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is not None:
                lines = str(cell.value).split("\n")
                max_len = max(max_len, max(len(line) for line in lines))

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 70)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_flags_xlsx(flags, docx_found, entries_found, matched_files, match_details):
    wb = Workbook()
    wb.remove(wb.active)

    # Sažetak
    ws = wb.create_sheet("Sažetak")
    ws.append(["Stavka", "Vrijednost"])
    ws.append(["Pronađeno DOCX datoteka", docx_found])
    ws.append(["Pronađeno serijskih/opisa", entries_found])
    ws.append(["Uspješno obrađeno DOCX datoteka", matched_files])
    ws.append(["Ukupno uparenih redaka", len(match_details)])
    ws.append(["Grešaka / upozorenja", len(flags)])
    style_flags_sheet(ws)

    # Upozorenja
    ws = wb.create_sheet("Upozorenja")
    ws.append(["Naziv datoteke", "Otpremnica", "Upozorenje", "Serijski broj", "Detalji"])
    for row in flags:
        ws.append(row)
    style_flags_sheet(ws)

    # Matches
    ws = wb.create_sheet("Matches")
    ws.append(["Datoteka", "Model", "Opis", "Serijski", "Metoda", "Ocjena"])
    for row in match_details:
        ws.append(row)
    style_flags_sheet(ws)

    wb.save(os.path.join(OUTPUT_DIR, FLAGS_XLSX))


def main():
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    flags = []  # <-- INICIJALIZIRANO NA POČETKU

    print("Loading second Excel (serijski with opis)...")
    otp_to_entries, otp_to_row_count = load_second_excel()
    print(f"  Loaded {len(otp_to_entries)} unique otpremnice with opis/serijski entries.")

    print("\nLoading first Excel...")
    el_id_otp, flagged_rows = load_first_excel(otp_to_entries)
    print(f"  Loaded {len(el_id_otp)} (EL, ID, otpremnica) entries.")
    print(f"  Flagged {len(flagged_rows)} rows (mismatched EL/otpremnica counts).")

    print("\nJoining data...")
    joined = []
    missing_otp = []

    for el, id_val, otp in el_id_otp:
        entries = otp_to_entries.get(otp, [])

        if not entries:
            missing_otp.append((el, id_val, otp))

        for opis, ser in entries:
            joined.append((el, id_val, otp, opis, ser))

    print(f"  Joined {len(joined)} rows (EL, ID, otpremnica, opis, serijski).")

    for el, id_val, otp in missing_otp:
        flags.append(["", otp, "NEMA_SERIJSKIH_ZA_OTPREMNICU", "", f"EL={el}, ID={id_val}"])

    joined_df = pd.DataFrame(joined, columns=["EL", "ID", "Otpremnica", "Opis", "Serijski"])
    joined_path = os.path.join(OUTPUT_DIR, "joined.xlsx")
    write_dataframe_to_excel_with_formatting(joined_df, joined_path, "Joined")
    print(f"\nSaved joined data to {joined_path}")

    if flagged_rows:
        flagged_data = []
        for row_num, el_cell, id_val, otp_cell, _ in flagged_rows:
            flagged_data.append({
                "Row": row_num,
                "EL": el_cell,
                "ID": id_val,
                "Otpremnica": otp_cell,
            })

        flagged_df = pd.DataFrame(flagged_data)
        flagged_path = os.path.join(OUTPUT_DIR, "flagged_rows.xlsx")
        write_dataframe_to_excel_with_formatting(flagged_df, flagged_path, "Flagged")
        print(f"Flagged rows saved to {flagged_path}")

    print("\nProcessing DOCX files...")

    if not os.path.isdir(INPUT_DIR):
        print(f"  Input directory '{INPUT_DIR}' not found, skipping.")
        flags.append(["", "", "GREŠKA", "", f"Input directory '{INPUT_DIR}' not found"])
        docx_files = []
        processed = 0
        all_match_details = []
    else:
        docx_files = [f for f in os.listdir(INPUT_DIR) if f.endswith(".docx") and not f.startswith("~$")]
        print(f"  Found {len(docx_files)} DOCX files.")

        el_id_to_otp = {(el, id_val): otp for el, id_val, otp in el_id_otp}
        processed = 0
        all_match_details = []

        for filename in docx_files:
            group, el, id_val = parse_docx_filename(filename)

            if group is None:
                print(f"  SKIP: {filename} (invalid name format)")
                flags.append([filename, "", "KRIVI_NAZIV_DATOTEKE", "", "Očekivano: G1 ELO <el>-<id>.docx"])
                continue

            key = (el, id_val)

            if key not in el_id_to_otp:
                print(f"  SKIP: {filename} (no otpremnica found in first Excel)")
                flags.append([filename, "", "NEMA_OTPREMNICE", "", f"EL={el}, ID={id_val}"])
                continue

            otp = el_id_to_otp[key]

            if otp not in otp_to_entries:
                print(f"  SKIP: {filename} (otpremnica {otp} has no opis/serijski entries)")
                flags.append([filename, otp, "NEMA_SERIJSKIH_ZA_OTPREMNICU", "", "Otpremnica nema opis/serijski u drugom Excelu"])
                continue

            entries = otp_to_entries[otp]
            doc_path = os.path.join(INPUT_DIR, filename)
            doc = Document(doc_path)

            file_match_details = []
            success, msg, file_flags = fill_serial_numbers_by_model(doc, entries, otp, filename, file_match_details)

            all_match_details.extend(file_match_details)

            for warning, serial, details in file_flags:
                flags.append([filename, otp, warning, serial, details])

            if not success:
                flags.append([filename, otp, "NIJE_MATCHANO", "", msg])
                print(f"  MISMATCH: {filename} -> {msg}")
                continue

            out_name = f"G{group} ELO {el}-{id_val}.docx"
            out_path = os.path.join(OUTPUT_DIR, out_name)
            doc.save(out_path)

            print(f"  OK: {out_name}")
            processed += 1

        print(f"  Processed {processed} DOCX files.")

    write_flags_xlsx(
        flags=flags,
        docx_found=len(docx_files),
        entries_found=len(joined),
        matched_files=processed,
        match_details=all_match_details
    )

    print(f"\nFlags saved to {os.path.join(OUTPUT_DIR, FLAGS_XLSX)}")
    print("\nDone.")


if __name__ == "__main__":
    main()