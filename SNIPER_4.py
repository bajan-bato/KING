from pathlib import Path
from difflib import SequenceMatcher
import re

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH


# =========================
# CONFIG
# =========================

EXCEL_PATH = Path(r"data/serijski/1AW6 - nalog 3 - serijski.XLSX")
DOCX_DIR = Path("in")
OUT_DIR = Path("out")

REPORT_PATH = OUT_DIR / "serial_match_report.xlsx"

EXCEL_OPIS_COL = "E"
EXCEL_SERIAL_COL = "F"

DOCX_TABLE_INDEX = 0

MODEL_HEADER = "Model"
SERIAL_HEADER = "Serijski"

FONT_NAME = "Arial"
FONT_SIZE = 11

MIN_MATCH_SCORE = 0.60
NO_MATCH_TEXT = "/"

STOPWORDS = {
    "i", "s", "sa", "za", "u", "na", "od", "do", "po",
    "the", "a", "an",
    "model", "tip", "oprema", "uredaj", "uređaj",
    "kom", "komad", "komada",
    "serijski", "broj", "opis", "materijala",
}


# =========================
# HELPERS
# =========================

def clean(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return re.sub(r"\s+", " ", text)


def norm(value):
    text = clean(value).lower()
    text = (
        text.replace("č", "c")
        .replace("ć", "c")
        .replace("š", "s")
        .replace("ž", "z")
        .replace("đ", "d")
    )
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def words(value):
    return {
        w for w in norm(value).split()
        if w and w not in STOPWORDS
    }


def score(model, opis):
    model_norm = norm(model)
    opis_norm = norm(opis)

    if not model_norm or not opis_norm:
        return 0, "EMPTY"

    if model_norm == opis_norm:
        return 1.0, "EXACT"

    model_words = words(model)
    opis_words = words(opis)

    shared = model_words & opis_words

    if model_norm in opis_norm or opis_norm in model_norm:
        substring_score = 0.80 + 0.20 * SequenceMatcher(None, model_norm, opis_norm).ratio()
        return min(substring_score, 1.0), "SUBSTRING"

    if shared:
        shared_score = len(shared) / max(1, min(len(model_words), len(opis_words)))
        fuzzy_score = SequenceMatcher(None, model_norm, opis_norm).ratio()
        final_score = max(shared_score, fuzzy_score)

        # Bonus if matching model numbers are shared.
        shared_numbers = {w for w in shared if any(ch.isdigit() for ch in w)}
        if shared_numbers:
            final_score += 0.15

        return min(final_score, 1.0), "SHARED_WORDS"

    fuzzy_score = SequenceMatcher(None, model_norm, opis_norm).ratio()
    return fuzzy_score, "FUZZY"


def read_serials():
    wb = load_workbook(EXCEL_PATH, data_only=True)
    ws = wb.active

    serials = []

    for row in range(1, ws.max_row + 1):
        opis = clean(ws[f"{EXCEL_OPIS_COL}{row}"].value)
        serial = clean(ws[f"{EXCEL_SERIAL_COL}{row}"].value)

        if not opis or not serial:
            continue

        if "opis" in opis.lower() or "serijski" in serial.lower():
            continue

        serials.append({
            "opis": opis,
            "serial": serial,
            "used": False,
            "row": row,
        })

    return serials


def find_col(table, header_text, fallback):
    header = table.rows[0]

    for idx, cell in enumerate(header.cells):
        if header_text.lower() in cell.text.lower():
            return idx

    return fallback


def write_arial_11(cell, text):
    cell.text = ""

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = p.add_run(str(text))
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


def best_serial(model, serials):
    best = None
    best_score = 0
    best_method = ""

    for item in serials:
        if item["used"]:
            continue

        s, method = score(model, item["opis"])

        if s > best_score:
            best_score = s
            best_method = method
            best = item

    if best and best_score >= MIN_MATCH_SCORE:
        return best, best_score, best_method

    return None, best_score, best_method


def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    fail_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    warning_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    ok_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")

    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    flag_col = None
    for cell in ws[1]:
        if clean(cell.value).lower() == "status":
            flag_col = cell.column
            break

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    if flag_col:
        for row_idx in range(2, ws.max_row + 1):
            status = clean(ws.cell(row_idx, flag_col).value)
            fill = None

            if status == "OK":
                fill = ok_fill
            elif status == "NOT_MATCHED":
                fill = fail_fill
            elif status in {"UNUSED_SERIAL", "LOW_CONFIDENCE"}:
                fill = warning_fill

            if fill:
                for col_idx in range(1, ws.max_column + 1):
                    ws.cell(row_idx, col_idx).fill = fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 80)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_report(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"

    headers = [
        "File",
        "DOCX row",
        "Model",
        "Written serial",
        "Matched Excel opis",
        "Excel row",
        "Score",
        "Method",
        "Status",
    ]

    ws.append(headers)

    for row in rows:
        ws.append(row)

    style_sheet(ws)
    wb.save(REPORT_PATH)


# =========================
# MAIN
# =========================

def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    base_serials = read_serials()
    report_rows = []

    for docx_path in DOCX_DIR.glob("*.docx"):
        if docx_path.name.startswith("~$"):
            continue

        print(f"Processing: {docx_path.name}")

        serials = [
            {
                "opis": x["opis"],
                "serial": x["serial"],
                "used": False,
                "row": x["row"],
            }
            for x in base_serials
        ]

        doc = Document(docx_path)
        table = doc.tables[DOCX_TABLE_INDEX]

        model_col = find_col(table, MODEL_HEADER, 2)
        serial_col = find_col(table, SERIAL_HEADER, 3)

        for row_idx in range(1, len(table.rows)):
            row = table.rows[row_idx]
            model = clean(row.cells[model_col].text)

            if not model:
                write_arial_11(row.cells[serial_col], NO_MATCH_TEXT)
                report_rows.append([
                    docx_path.name,
                    row_idx + 1,
                    "",
                    NO_MATCH_TEXT,
                    "",
                    "",
                    "",
                    "",
                    "NOT_MATCHED",
                ])
                continue

            match, match_score, method = best_serial(model, serials)

            if match:
                write_arial_11(row.cells[serial_col], match["serial"])
                match["used"] = True

                status = "OK"
                if match_score < 0.50:
                    status = "LOW_CONFIDENCE"

                report_rows.append([
                    docx_path.name,
                    row_idx + 1,
                    model,
                    match["serial"],
                    match["opis"],
                    match["row"],
                    round(match_score, 3),
                    method,
                    status,
                ])

                print(f"  OK: {model} -> {match['serial']} ({match_score:.2f}, {method})")
            else:
                write_arial_11(row.cells[serial_col], NO_MATCH_TEXT)

                report_rows.append([
                    docx_path.name,
                    row_idx + 1,
                    model,
                    NO_MATCH_TEXT,
                    "",
                    "",
                    round(match_score, 3),
                    method,
                    "NOT_MATCHED",
                ])

                print(f"  NO MATCH: {model} ({match_score:.2f})")

        for item in serials:
            if not item["used"]:
                report_rows.append([
                    docx_path.name,
                    "",
                    "",
                    item["serial"],
                    item["opis"],
                    item["row"],
                    "",
                    "",
                    "UNUSED_SERIAL",
                ])

        out_path = OUT_DIR / docx_path.name
        doc.save(out_path)

    write_report(report_rows)

    print("Done.")
    print(f"Report: {REPORT_PATH}")


if __name__ == "__main__":
    main()