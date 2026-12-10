from pathlib import Path
import re
from openpyxl import load_workbook


# ============================================================
# CONFIG
# ============================================================

# Profil iz PROFILES: "ELO", "ELU", "ELO_ANEKS", "ELU_ANEKS" (tablica, sheetovi, stupci, tip imena)
# Moze i iz komandne linije: python PPZ_new.py ELU_ANEKS
MODE = "ELO"
import sys as _sys
if len(_sys.argv) > 1:
    MODE = _sys.argv[1]

PROFILES = {
    "ELU": dict(
        INPUT_EXCEL="in/CARNET_G1_G2_plan usluga_v0.14.xlsx",
        OUTPUT_EXCEL="out/CARNET_G1_G2_plan usluga_v0.14.xlsx",
        INPUT_PDF_DIR="out/elu_17_11/",
        SHEETS={"1": "G1_ plan usluga", "2": "G2_ plan usluga"},
        COL_PPZ="B", COL_EL="D", COL_ID="E", COL_TIP="G",      # v0.14: B PPZ, C ShP, D ELU, E ID, G tip
    ),
    "ELO": dict(
        INPUT_EXCEL="in/CARNET_G1_G2_plan_v0.36.xlsx",
        OUTPUT_EXCEL="out/CARNET_G1_G2_plan_v0.36.xlsx",
        INPUT_PDF_DIR="in/",
        SHEETS={"1": "G1_ planiranje", "2": "G2_ planiranje"},
        COL_PPZ="B", COL_EL="D", COL_ID="E", COL_TIP="H",
    ),
    # Aneks ugovora 1 (ELO/ELU s brojem 800+)
    "ELO_ANEKS": dict(
        TYPE="ELO",
        INPUT_EXCEL="in/CARNET_G1_G2_plan aneks_v0.10.xlsx",
        OUTPUT_EXCEL="out/CARNET_G1_G2_plan aneks_v0.10.xlsx",
        INPUT_PDF_DIR="out/aneks_17_11/",
        SHEETS={"1": "G1_ planiranje", "2": "G2_ planiranje"},
        COL_PPZ="B", COL_EL="C", COL_ID="D", COL_TIP="G",
    ),
    "ELU_ANEKS": dict(
        TYPE="ELU",
        INPUT_EXCEL="in/CARNET_G1_G2_plan usluga aneks_v0.2.xlsx",
        OUTPUT_EXCEL="out/CARNET_G1_G2_plan usluga aneks_v0.2.xlsx",
        INPUT_PDF_DIR="out/aneks_17_11/",
        SHEETS={"1": "G1_ planiranje", "2": "G2_ planiranje"},
        COL_PPZ="B", COL_EL="C", COL_ID="D", COL_TIP="G",
    ),
}

_P = PROFILES[MODE]
LIST_TYPE = _P.get("TYPE", MODE)          # ELO ili ELU u imenu datoteke
INPUT_EXCEL = _P["INPUT_EXCEL"]
OUTPUT_EXCEL = _P["OUTPUT_EXCEL"]

# Scans recursively through every folder inside INPUT_PDF_DIR
INPUT_PDF_DIR = _P["INPUT_PDF_DIR"]

LOG_FILE = f"out/unmatched_pdfs_{MODE}.log"

# Filename group -> Excel sheet
SHEETS = _P["SHEETS"]

# Excel columns
COL_PPZ = _P["COL_PPZ"]
COL_EL = _P["COL_EL"]
COL_ID = _P["COL_ID"]
COL_TIP = _P["COL_TIP"]

# Value to write into COL_PPZ when PDF is matched
MATCH_VALUE = 6

# False: celija koja vec ima DRUGI PPZ se ne prepisuje, nego se prijavi u logu ([ALREADY PPZ])
OVERWRITE_EXISTING = False

# If True, bad/unmarked PDFs are written to the log.
# If False, files like UNMARKED_page_001.pdf are silently ignored.
LOG_BAD_FILENAMES = True

# ============================================================


PDF_PATTERN = re.compile(
    r"^G\s*(?P<group>[12])\s+" + LIST_TYPE + r"\s+(?P<el>.+?)-(?P<id>[0-9]+)(?:_(?:evidencija|edukacija))?(?:__\d+)?\.pdf$",
    re.IGNORECASE,
)


def normalize_excel_value(value):
    if value is None:
        return ""
    return str(value).strip().lower()


def normalize_el(value):
    text = normalize_excel_value(value)

    # Clean common accidental formatting
    if text.endswith(".0"):
        text = text[:-2]

    return text


def normalize_id(value):
    text = normalize_excel_value(value)

    # Excel sometimes reads IDs as 1234.0
    if text.endswith(".0"):
        text = text[:-2]

    return text


def split_multiline_cell(value):
    if value is None:
        return []

    text = str(value)

    parts = [
        part.strip()
        for part in re.split(r"[\r\n]+", text)
        if part.strip()
    ]

    return parts


def parse_pdf_filename(filename):
    match = PDF_PATTERN.match(filename)

    if not match:
        return None

    group = match.group("group").strip()
    el = match.group("el").strip()
    row_id = match.group("id").strip()

    return {
        "group": group,
        "el": normalize_el(el),
        "id": normalize_id(row_id),
        "original_filename": filename,
    }


def build_sheet_index(ws):
    """
    Builds lookup:

        (EL, ID) -> row number

    Supports multiline EL cells.
    """
    index = {}
    duplicates = []

    for row_num in range(1, ws.max_row + 1):
        el_value = ws[f"{COL_EL}{row_num}"].value
        id_value = ws[f"{COL_ID}{row_num}"].value

        id_key = normalize_id(id_value)

        if not id_key:
            continue

        el_values = split_multiline_cell(el_value)

        for el_raw in el_values:
            el_key = normalize_el(el_raw)

            if not el_key:
                continue

            key = (el_key, id_key)

            if key not in index:
                index[key] = row_num
            else:
                duplicates.append(
                    f"Duplicate Excel key in sheet '{ws.title}': "
                    f"EL='{el_key}', ID='{id_key}' rows {index[key]} and {row_num}"
                )

    return index, duplicates


def should_skip_pdf(pdf_path):
    name_lower = pdf_path.name.lower()

    if name_lower.startswith("unmarked_page_"):
        return True

    return False


def main():
    input_excel_path = Path(INPUT_EXCEL)
    output_excel_path = Path(OUTPUT_EXCEL)
    input_pdf_dir = Path(INPUT_PDF_DIR)
    log_file_path = Path(LOG_FILE)

    if not input_excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {input_excel_path}")

    if not input_pdf_dir.exists():
        raise FileNotFoundError(f"PDF root folder not found: {input_pdf_dir}")

    output_excel_path.parent.mkdir(parents=True, exist_ok=True)
    log_file_path.parent.mkdir(parents=True, exist_ok=True)

    wb = load_workbook(input_excel_path)

    sheet_indexes = {}
    excel_duplicate_warnings = []

    for group_num, sheet_name in SHEETS.items():
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet not found in workbook: {sheet_name}")

        ws = wb[sheet_name]
        index, duplicate_warnings = build_sheet_index(ws)

        sheet_indexes[group_num] = {
            "worksheet": ws,
            "index": index,
        }

        excel_duplicate_warnings.extend(duplicate_warnings)

    unmatched = []
    already = []
    skipped = []
    matched_count = 0
    processed_pdf_count = 0
    bad_filename_count = 0
    skipped_count = 0

    # Recursive scan through every folder inside out/
    pdf_files = sorted(
        [p for p in input_pdf_dir.rglob("*.pdf") if p.is_file()],
        key=lambda p: str(p).lower(),
    )

    for pdf_path in pdf_files:
        relative_pdf_path = pdf_path.relative_to(input_pdf_dir)

        if should_skip_pdf(pdf_path):
            skipped_count += 1
            skipped.append(f"[SKIPPED UNMARKED] {relative_pdf_path}")
            continue

        parsed = parse_pdf_filename(pdf_path.name)

        if parsed is None:
            bad_filename_count += 1

            if LOG_BAD_FILENAMES:
                unmatched.append(f"[BAD NAME] {relative_pdf_path}")

            continue

        processed_pdf_count += 1

        group = parsed["group"]
        el = parsed["el"]
        row_id = parsed["id"]
        filename = parsed["original_filename"]

        if group not in sheet_indexes:
            unmatched.append(
                f"[BAD GROUP] {relative_pdf_path} -> group={group}"
            )
            continue

        ws = sheet_indexes[group]["worksheet"]
        index = sheet_indexes[group]["index"]

        row_num = index.get((el, row_id))

        if row_num is None:
            unmatched.append(
                f"[NOT FOUND] {relative_pdf_path} -> "
                f"sheet='{ws.title}', EL='{el}', ID='{row_id}'"
            )
            continue

        cell = ws[f"{COL_PPZ}{row_num}"]
        old = cell.value
        if old not in (None, "") and str(old).strip() != str(MATCH_VALUE):
            if not OVERWRITE_EXISTING:
                already.append(f"[ALREADY PPZ {old}] {relative_pdf_path} -> sheet='{ws.title}' row {row_num} (nije prepisano)")
                continue
            already.append(f"[OVERWRITTEN PPZ {old} -> {MATCH_VALUE}] {relative_pdf_path} -> sheet='{ws.title}' row {row_num}")
        elif old not in (None, ""):
            already.append(f"[VEC {MATCH_VALUE}] {relative_pdf_path} -> sheet='{ws.title}' row {row_num}")
        cell.value = MATCH_VALUE
        matched_count += 1

    wb.save(output_excel_path)

    log_lines = [
        f"Mode: {MODE}",
        f"Input Excel: {input_excel_path}",
        f"Output Excel: {output_excel_path}",
        f"PDF root folder scanned recursively: {input_pdf_dir}",
        "",
        f"Total PDF files found recursively: {len(pdf_files)}",
        f"Validly parsed G1/G2 PDFs: {processed_pdf_count}",
        f"Matched PDFs: {matched_count}",
        f"Bad filename PDFs: {bad_filename_count}",
        f"Skipped unmarked PDFs: {skipped_count}",
        f"Unmatched entries: {len(unmatched)}",
        "",
        "Sheets used:",
    ]

    for group_num, sheet_name in SHEETS.items():
        log_lines.append(f"  G{group_num} -> {sheet_name}")

    log_lines.extend([
        "",
        "Column config:",
        f"  PPZ/write column: {COL_PPZ}",
        f"  EL column: {COL_EL}",
        f"  ID column: {COL_ID}",
        f"  TIP column: {COL_TIP}",
        f"  Match value written: {MATCH_VALUE}",
        "",
    ])

    if excel_duplicate_warnings:
        log_lines.extend([
            "Excel duplicate key warnings:",
            "-----------------------------",
        ])
        log_lines.extend(excel_duplicate_warnings)
        log_lines.append("")

    if skipped:
        log_lines.extend([
            "Skipped files:",
            "--------------",
        ])
        log_lines.extend(skipped)
        log_lines.append("")

    if already:
        log_lines.extend(["PPZ vec upisan:", "---------------"])
        log_lines.extend(already)
        log_lines.append("")

    log_lines.extend([
        "Unmatched / bad files:",
        "----------------------",
    ])

    if unmatched:
        log_lines.extend(unmatched)
    else:
        log_lines.append("No unmatched PDFs.")

    log_file_path.write_text("\n".join(log_lines), encoding="utf-8")

    print(f"Done. Updated Excel saved to: {output_excel_path}")
    print(f"Log saved to: {log_file_path}")
    print(f"Total PDF files found recursively: {len(pdf_files)}")
    print(f"Validly parsed G1/G2 PDFs: {processed_pdf_count}")
    print(f"Matched PDFs: {matched_count}")
    print(f"Bad filename PDFs: {bad_filename_count}")
    print(f"Skipped unmarked PDFs: {skipped_count}")
    print(f"Unmatched entries: {len(unmatched)}")
    for line in already + unmatched:
        print("  " + line)


if __name__ == "__main__":
    main()