from pathlib import Path
import re

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document


# =========================
# CONFIG
# =========================

EXCEL_PATH = Path(r"data/serijski/serijski.xlsx")
DOCX_DIR = Path("in")
OUT_DIR = Path("out")
REPORT_PATH = OUT_DIR / "unused_serials_report.xlsx"

COL_OTPREMNICA = "C"
COL_SERIJSKI = "F"

SHEETS_TO_READ = None  # None = all sheets


# =========================
# HELPERS
# =========================

def clean(value):
    if value is None:
        return ""

    text = str(value).strip()

    if text.endswith(".0"):
        text = text[:-2]

    text = text.replace("\u00a0", " ")
    return re.sub(r"\s+", " ", text)


def normalize_serial(value):
    text = clean(value).upper()
    text = text.replace(" ", "")
    text = text.replace("-", "")
    text = text.replace("_", "")
    return text


def split_serials(value):
    """
    Handles serials separated by newline, comma, semicolon, slash.
    """
    text = clean(value)

    if not text:
        return []

    parts = re.split(r"[\n\r,;/]+", text)

    return [clean(p) for p in parts if clean(p)]


def read_excel_serials():
    wb = load_workbook(EXCEL_PATH, data_only=True)
    sheet_names = SHEETS_TO_READ if SHEETS_TO_READ else wb.sheetnames

    serials = {}

    for sheet_name in sheet_names:
        if sheet_name not in wb.sheetnames:
            continue

        ws = wb[sheet_name]

        for row in range(1, ws.max_row + 1):
            otpremnica = clean(ws[f"{COL_OTPREMNICA}{row}"].value)
            serial_cell = ws[f"{COL_SERIJSKI}{row}"].value

            for serial in split_serials(serial_cell):
                serial_key = normalize_serial(serial)

                if not serial_key:
                    continue

                if "SERIJSKI" in serial_key or "BROJ" in serial_key:
                    continue

                if serial_key not in serials:
                    serials[serial_key] = {
                        "serial": serial,
                        "otpremnica": otpremnica,
                        "sheet": sheet_name,
                        "row": row,
                        "used_in": [],
                    }

    return serials


def read_docx_serials():
    used = {}

    for docx_path in sorted(DOCX_DIR.glob("*.docx"), key=lambda p: p.name.casefold()):
        if docx_path.name.startswith("~$"):
            continue

        doc = Document(docx_path)

        for table_index, table in enumerate(doc.tables):
            if not table.rows:
                continue

            # Try to find "Serijski broj" column.
            serial_col = None

            for idx, cell in enumerate(table.rows[0].cells):
                header = clean(cell.text).lower()
                if "serijski" in header:
                    serial_col = idx
                    break

            # If no serial header found, skip this table.
            if serial_col is None:
                continue

            for row_idx in range(1, len(table.rows)):
                row = table.rows[row_idx]

                if serial_col >= len(row.cells):
                    continue

                serial_text = clean(row.cells[serial_col].text)

                if not serial_text:
                    continue

                if serial_text in {"/", "n.p.", "N.P.", "-"}:
                    continue

                for serial in split_serials(serial_text):
                    serial_key = normalize_serial(serial)

                    if not serial_key:
                        continue

                    used.setdefault(serial_key, []).append({
                        "file": docx_path.name,
                        "table": table_index + 1,
                        "row": row_idx + 1,
                        "serial": serial,
                    })

    return used


def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    unused_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    used_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")

    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    status_col = None
    for cell in ws[1]:
        if clean(cell.value).lower() == "status":
            status_col = cell.column
            break

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    if status_col:
        for row_num in range(2, ws.max_row + 1):
            status = clean(ws.cell(row_num, status_col).value)

            if status == "UNUSED":
                fill = unused_fill
            elif status == "USED":
                fill = used_fill
            else:
                fill = None

            if fill:
                for col in range(1, ws.max_column + 1):
                    ws.cell(row_num, col).fill = fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is not None:
                lines = str(cell.value).split("\n")
                max_len = max(max_len, max(len(line) for line in lines))

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 80)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_report(serials, used_serials):
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Unused Serials"

    ws.append([
        "Serijski broj",
        "Otpremnica",
        "Excel sheet",
        "Excel row",
        "Status",
        "Used in DOCX",
    ])

    unused_count = 0
    used_count = 0

    for serial_key, info in sorted(serials.items(), key=lambda x: (x[1]["otpremnica"], x[1]["serial"])):
        used_locations = used_serials.get(serial_key, [])

        if used_locations:
            status = "USED"
            used_count += 1
            used_in = "\n".join(
                f"{x['file']} | table {x['table']} | row {x['row']} | {x['serial']}"
                for x in used_locations
            )
        else:
            status = "UNUSED"
            unused_count += 1
            used_in = ""

        ws.append([
            info["serial"],
            info["otpremnica"],
            info["sheet"],
            info["row"],
            status,
            used_in,
        ])

    style_sheet(ws)

    summary = wb.create_sheet("Summary")
    summary.append(["Metric", "Value"])
    summary.append(["Excel serials total", len(serials)])
    summary.append(["Used serials", used_count])
    summary.append(["Unused serials", unused_count])
    summary.append(["DOCX folder", str(DOCX_DIR)])
    summary.append(["Excel file", str(EXCEL_PATH)])
    style_sheet(summary)

    wb.save(REPORT_PATH)


def main():
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Excel not found: {EXCEL_PATH}")

    if not DOCX_DIR.exists():
        raise FileNotFoundError(f"DOCX folder not found: {DOCX_DIR}")

    serials = read_excel_serials()
    used_serials = read_docx_serials()

    write_report(serials, used_serials)

    unused_count = sum(1 for key in serials if key not in used_serials)

    print("Done.")
    print(f"Excel serials read: {len(serials)}")
    print(f"Serials found in DOCX: {len(used_serials)}")
    print(f"Unused serials: {unused_count}")
    print(f"Report written to: {REPORT_PATH}")


if __name__ == "__main__":
    main()