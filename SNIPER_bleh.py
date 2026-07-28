from pathlib import Path
import re
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH


# =========================
# CONFIG
# =========================

INPUT_DOCX_DIR = Path("in")
OUTPUT_DIR = Path("out")

START_NUMBER = 1000

DOCX_TABLE_INDEX = 1  # second table
SERIAL_HEADER_TEXT = "Serijski broj"

FONT_NAME = "Arial"
FONT_SIZE_PT = 11

MATCH_VALUES = {
    "n.p",
    "n.p.",
    "np",
    "n.p",
    "N.P",
    "N.P.",
}


# =========================
# HELPERS
# =========================

def clean(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip())


def normalize_np(value):
    text = clean(value).lower()
    text = text.replace(" ", "")
    text = text.replace(",", ".")
    return text


def is_np(value):
    return normalize_np(value) in {
        "n.p",
        "n.p.",
        "np",
    }


def find_serial_column(table):
    if not table.rows:
        return None

    header_row = table.rows[0]

    for idx, cell in enumerate(header_row.cells):
        header_text = clean(cell.text).lower()

        if SERIAL_HEADER_TEXT.lower() in header_text:
            return idx

    return None


def set_cell_text_arial_11(cell, text):
    cell.text = ""

    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = paragraph.add_run(str(text))
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE_PT)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


# =========================
# MAIN
# =========================

def main():
    if not INPUT_DOCX_DIR.exists():
        raise FileNotFoundError(f"Input folder not found: {INPUT_DOCX_DIR}")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    current_number = START_NUMBER
    edited_files = 0
    replaced_total = 0

    docx_files = sorted(
        [
            p for p in INPUT_DOCX_DIR.glob("*.docx")
            if not p.name.startswith("~$")
        ],
        key=lambda p: p.name.casefold(),
    )

    for docx_path in docx_files:
        print(f"Processing: {docx_path.name}")

        document = Document(docx_path)

        if len(document.tables) <= DOCX_TABLE_INDEX:
            print("  SKIP: second table not found")
            continue

        table = document.tables[DOCX_TABLE_INDEX]
        serial_col_idx = find_serial_column(table)

        if serial_col_idx is None:
            print("  SKIP: Serijski broj column not found")
            continue

        file_replacements = 0

        for row_idx in range(1, len(table.rows)):
            row = table.rows[row_idx]

            if serial_col_idx >= len(row.cells):
                continue

            cell = row.cells[serial_col_idx]

            if is_np(cell.text):
                set_cell_text_arial_11(cell, current_number)
                print(f"  {current_number} -> row {row_idx + 1}")

                current_number += 1
                file_replacements += 1
                replaced_total += 1

        if file_replacements > 0:
            output_path = OUTPUT_DIR / docx_path.name
            document.save(output_path)
            edited_files += 1
            print(f"  SAVED: {output_path}")
        else:
            print("  NO n.p found, not saving unedited file")

    print()
    print("Done.")
    print(f"DOCX files found: {len(docx_files)}")
    print(f"Edited files saved: {edited_files}")
    print(f"Total replacements: {replaced_total}")
    print(f"Last used number: {current_number - 1 if replaced_total else 'none'}")
    print(f"Output folder: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()