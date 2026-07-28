#!/usr/bin/env python3
"""
Check ELO/ELU PDF files against ELO/ELU Excel workbooks and PPZ values.

What it checks:
1. Reads PDFs from four configured folders:
      ELO G1, ELO G2, ELU G1, ELU G2

2. PDF filename must look like:
      G1 ELO 131a-1233.pdf   OR   ELO G1 131a-1233.pdf
      G2 ELU 200-4567.pdf    OR   ELU G2 200-4567.pdf

3. For every PDF, checks the configured workbook/sheet/columns:
      ELO PDFs -> ELO_EXCEL_PATH + ELO_SHEETS
      ELU PDFs -> ELU_EXCEL_PATH + ELU_SHEETS

4. Flags PDFs that:
      - have a bad filename
      - are in the wrong configured folder
      - are not found in Excel
      - are found in Excel but the PPZ column is empty
      - match multiple Excel rows

5. Also flags Excel rows where PPZ has a value but the matching PDF does not exist
   in the configured folders.

6. Creates an Excel report:
      out/ppz_pdf_excel_check_report.xlsx
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from collections import defaultdict
from typing import Dict, List, Tuple, Iterable
import re
import sys

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIG - CHANGE THESE ONLY
# ============================================================

# ---- Input Excel files ----
# IMPORTANT:
# If your files are .xlsx, include .xlsx here.
ELO_EXCEL_PATH = Path("data/CARNET_G1_G2_plan_v0.28.xlsx")
ELU_EXCEL_PATH = Path("data/CARNET_G1_G2_plan usluga_v0.9.xlsx")

# ---- PDF folders ----
# The script scans direct PDFs and PDFs exactly one folder below these folders.
#
# Example with SCAN_DEPTH = 1:
#   G1/file.pdf          YES
#   G1/1/file.pdf        YES
#   G1/2/file.pdf        YES
#   G1/1/sub/file.pdf    NO
#
ELO_PDF_DIRS = {
    "1": Path(r"G:\\My Drive\\posaoKING\\Skenirani dokumenti\\G1"),
    "2": Path(r"G:\\My Drive\\posaoKING\\Skenirani dokumenti\\G2"),
}

ELU_PDF_DIRS = {
    "1": Path(r"G:\\My Drive\\posaoKING\\Skenirani dokumenti\\ELU skenirani dokumenti\\G1"),
    "2": Path(r"G:\\My Drive\\posaoKING\\Skenirani dokumenti\\ELU skenirani dokumenti\\G2"),
}

# ---- Excel sheets ----
# Key is group number from filename: G1 or G2.
ELO_SHEETS = {
    "1": "G1_ planiranje",
    "2": "G2_ planiranje",
}

ELU_SHEETS = {
    "1": "G1_ plan usluga",
    "2": "G2_ plan usluga",
}

# ---- Excel columns ----
# Use Excel letters: A, B, C, D, ...
ELO_COL_EL = "C"
ELO_COL_ID = "D"
ELO_COL_PPZ = "B"

ELU_COL_EL = "C"
ELU_COL_ID = "D"
ELU_COL_PPZ = "B"

# Start row for reading Excel data.
# Keep 1 if you want the script to auto-skip header-looking rows.
START_ROW = 1

# ---- Output report ----
OUTPUT_DIR = Path("out")
REPORT_EXCEL = OUTPUT_DIR / "ppz_pdf_excel_check_report.xlsx"

# ---- Scan behavior ----
# 0 = only PDFs directly in configured G1/G2 folder
# 1 = PDFs directly in configured folder + PDFs inside one subfolder
# 2 = allow two nested folder levels, etc.
SCAN_DEPTH = 1

IGNORE_TEMP_OFFICE_FILES = True

# If True, filenames like "G1 ELO 131a-1233__2.pdf" are treated as
# "G1 ELO 131a-1233.pdf".
ALLOW_DUPLICATE_SUFFIX_IN_PDF_NAME = True

# ============================================================


# Updated regex to accept both orders: "G1 ELO ..." and "ELO G1 ..."
PDF_PATTERN = re.compile(
    r"^(?:"
    r"G\s*(?P<group>[12])\s+EL(?P<kind>[OU])\s+|"
    r"EL(?P<kind2>[OU])\s+G\s*(?P<group2>[12])\s+"
    r")(?P<el>.+?)-(?P<id>.+?)(?P<dupe>__\d+)?\.pdf$",
    re.IGNORECASE,
)

KIND_ELO = "O"
KIND_ELU = "U"


@dataclass(frozen=True)
class DatasetConfig:
    kind: str
    label: str
    excel_path: Path
    pdf_dirs: Dict[str, Path]
    sheets: Dict[str, str]
    col_el: str
    col_id: str
    col_ppz: str


@dataclass
class ExcelRecord:
    kind: str
    label: str
    group: str
    excel_path: Path
    sheet_name: str
    row_num: int
    el_display: str
    id_display: str
    ppz_display: str
    el_key: str
    id_key: str
    has_ppz: bool


@dataclass
class PdfFileRecord:
    configured_kind: str
    configured_label: str
    configured_group: str
    configured_folder: Path
    path: Path
    relative_path: str
    folder_depth: int
    filename: str
    parsed_ok: bool
    parsed_group: str = ""
    parsed_kind: str = ""
    parsed_el_display: str = ""
    parsed_id_display: str = ""
    parsed_el_key: str = ""
    parsed_id_key: str = ""
    parse_note: str = ""


# ============================================================
# NORMALIZATION / PARSING
# ============================================================

def clean_display(value) -> str:
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value).strip()

    if text.endswith(".0"):
        text = text[:-2]

    text = text.replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text).strip()

    return text


def normalize_key(value) -> str:
    return clean_display(value).casefold()


def has_value(value) -> bool:
    return clean_display(value) != ""


def split_excel_el_cell(value) -> List[str]:
    """
    Supports multiline EL/ELO/ELU cells.

    Example:
        131a
        131b

    becomes:
        ["131a", "131b"]
    """
    if value is None:
        return []

    text = str(value)
    text = text.replace("<br>", "\n")
    text = text.replace("<br/>", "\n")
    text = text.replace("<br />", "\n")
    text = text.replace("\r\n", "\n")
    text = text.replace("\r", "\n")

    parts = [clean_display(part) for part in text.split("\n")]
    return [part for part in parts if part]


def is_header_like(el_value, id_value, ppz_value) -> bool:
    combined = " ".join(
        clean_display(x).casefold()
        for x in [el_value, id_value, ppz_value]
    )

    if not combined.strip():
        return True

    header_words = ["elo", "elu", "el", "id", "ppz"]
    return sum(word in combined for word in header_words) >= 2


def parse_pdf_filename(path: Path) -> Tuple[bool, dict, str]:
    match = PDF_PATTERN.match(path.name)

    if not match:
        return False, {}, "Filename does not match: G<x> EL<y> <el>-<id>.pdf or EL<y> G<x> <el>-<id>.pdf"

    dupe_suffix = match.group("dupe") or ""

    if dupe_suffix and not ALLOW_DUPLICATE_SUFFIX_IN_PDF_NAME:
        return False, {}, f"Filename has duplicate suffix '{dupe_suffix}'"

    # Extract group and kind from whichever alternative matched
    group = match.group("group")
    kind = match.group("kind")
    if group is None:
        group = match.group("group2")
        kind = match.group("kind2")

    if group is None or kind is None:
        return False, {}, "Could not extract group or kind from filename"

    parsed = {
        "group": group.strip(),
        "kind": kind.upper().strip(),
        "el_display": clean_display(match.group("el")),
        "id_display": clean_display(match.group("id")),
        "el_key": normalize_key(match.group("el")),
        "id_key": normalize_key(match.group("id")),
        "dupe_suffix": dupe_suffix,
    }

    return True, parsed, ""


# ============================================================
# CONFIG / INPUT HELPERS
# ============================================================

def build_dataset_configs() -> List[DatasetConfig]:
    return [
        DatasetConfig(
            kind=KIND_ELO,
            label="ELO",
            excel_path=ELO_EXCEL_PATH,
            pdf_dirs=ELO_PDF_DIRS,
            sheets=ELO_SHEETS,
            col_el=ELO_COL_EL,
            col_id=ELO_COL_ID,
            col_ppz=ELO_COL_PPZ,
        ),
        DatasetConfig(
            kind=KIND_ELU,
            label="ELU",
            excel_path=ELU_EXCEL_PATH,
            pdf_dirs=ELU_PDF_DIRS,
            sheets=ELU_SHEETS,
            col_el=ELU_COL_EL,
            col_id=ELU_COL_ID,
            col_ppz=ELU_COL_PPZ,
        ),
    ]


def folder_depth_from_root(root_folder: Path, file_path: Path) -> int:
    """
    Depth meaning:
      root/file.pdf           -> 0
      root/sub/file.pdf       -> 1
      root/sub/sub/file.pdf   -> 2
    """
    try:
        relative = file_path.relative_to(root_folder)
    except ValueError:
        return 999999

    parent = relative.parent

    if str(parent) == ".":
        return 0

    return len(parent.parts)


def iter_pdf_files(folder: Path) -> Iterable[Path]:
    """
    Scans PDFs only up to SCAN_DEPTH.

    With SCAN_DEPTH = 1:
      folder/*.pdf
      folder/*/*.pdf
    """
    if not folder.exists():
        return []

    files = []

    for path in folder.rglob("*.pdf"):
        if not path.is_file():
            continue

        if IGNORE_TEMP_OFFICE_FILES and path.name.startswith("~$"):
            continue

        depth = folder_depth_from_root(folder, path)

        if depth > SCAN_DEPTH:
            continue

        files.append(path)

    return sorted(files, key=lambda p: str(p).casefold())


def detect_duplicate_configured_folders(configs: List[DatasetConfig]) -> List[List]:
    """
    Warn if the same folder is configured for multiple groups/types.
    This catches accidental setup like:
        G1 -> ...\\G1
        G2 -> ...\\G1
    """
    rows = []
    seen = defaultdict(list)

    for cfg in configs:
        for group, folder in cfg.pdf_dirs.items():
            normalized = str(folder).casefold()
            seen[normalized].append((cfg.label, group, folder))

    for normalized_folder, items in seen.items():
        if len(items) <= 1:
            continue

        details = "\n".join(
            f"{label} G{group} -> {folder}"
            for label, group, folder in items
        )

        rows.append([
            "CONFIG",
            "",
            normalized_folder,
            "DUPLICATE_CONFIGURED_FOLDER",
            (
                "Same folder is configured more than once. "
                "This can cause duplicate scanning and wrong-folder flags.\n"
                + details
            ),
        ])

    return rows


# ============================================================
# READING INPUTS
# ============================================================

def read_pdf_files(configs: List[DatasetConfig]) -> Tuple[List[PdfFileRecord], List[List]]:
    pdf_records: List[PdfFileRecord] = []
    setup_errors: List[List] = []

    for cfg in configs:
        for group, folder in cfg.pdf_dirs.items():
            if not folder.exists():
                setup_errors.append([
                    cfg.label,
                    group,
                    str(folder),
                    "FOLDER_NOT_FOUND",
                    "Configured PDF folder does not exist.",
                ])
                continue

            for pdf_path in iter_pdf_files(folder):
                try:
                    relative_path = str(pdf_path.relative_to(folder))
                except ValueError:
                    relative_path = str(pdf_path)

                depth = folder_depth_from_root(folder, pdf_path)
                parsed_ok, parsed, note = parse_pdf_filename(pdf_path)

                pdf_record = PdfFileRecord(
                    configured_kind=cfg.kind,
                    configured_label=cfg.label,
                    configured_group=group,
                    configured_folder=folder,
                    path=pdf_path,
                    relative_path=relative_path,
                    folder_depth=depth,
                    filename=pdf_path.name,
                    parsed_ok=parsed_ok,
                    parsed_group=parsed.get("group", "") if parsed_ok else "",
                    parsed_kind=parsed.get("kind", "") if parsed_ok else "",
                    parsed_el_display=parsed.get("el_display", "") if parsed_ok else "",
                    parsed_id_display=parsed.get("id_display", "") if parsed_ok else "",
                    parsed_el_key=parsed.get("el_key", "") if parsed_ok else "",
                    parsed_id_key=parsed.get("id_key", "") if parsed_ok else "",
                    parse_note=note,
                )

                pdf_records.append(pdf_record)

    return pdf_records, setup_errors


def read_excel_records(configs: List[DatasetConfig]) -> Tuple[List[ExcelRecord], List[List]]:
    records: List[ExcelRecord] = []
    setup_errors: List[List] = []

    for cfg in configs:
        if not cfg.excel_path.exists():
            setup_errors.append([
                cfg.label,
                "",
                str(cfg.excel_path),
                "EXCEL_NOT_FOUND",
                "Configured Excel file does not exist.",
            ])
            continue

        try:
            wb = load_workbook(cfg.excel_path, data_only=True)
        except Exception as exc:
            setup_errors.append([
                cfg.label,
                "",
                str(cfg.excel_path),
                "EXCEL_OPEN_ERROR",
                str(exc),
            ])
            continue

        for group, sheet_name in cfg.sheets.items():
            if sheet_name not in wb.sheetnames:
                setup_errors.append([
                    cfg.label,
                    group,
                    str(cfg.excel_path),
                    "SHEET_NOT_FOUND",
                    f"Sheet not found: {sheet_name}",
                ])
                continue

            ws = wb[sheet_name]

            for row_num in range(START_ROW, ws.max_row + 1):
                el_raw = ws[f"{cfg.col_el}{row_num}"].value
                id_raw = ws[f"{cfg.col_id}{row_num}"].value
                ppz_raw = ws[f"{cfg.col_ppz}{row_num}"].value

                if is_header_like(el_raw, id_raw, ppz_raw):
                    continue

                id_display = clean_display(id_raw)

                if not id_display:
                    continue

                el_values = split_excel_el_cell(el_raw)

                if not el_values:
                    continue

                ppz_display = clean_display(ppz_raw)
                ppz_has_value = has_value(ppz_raw)

                for el_display in el_values:
                    records.append(
                        ExcelRecord(
                            kind=cfg.kind,
                            label=cfg.label,
                            group=group,
                            excel_path=cfg.excel_path,
                            sheet_name=sheet_name,
                            row_num=row_num,
                            el_display=el_display,
                            id_display=id_display,
                            ppz_display=ppz_display,
                            el_key=normalize_key(el_display),
                            id_key=normalize_key(id_display),
                            has_ppz=ppz_has_value,
                        )
                    )

    return records, setup_errors


# ============================================================
# CHECKING
# ============================================================

def build_excel_index(records: List[ExcelRecord]) -> Dict[Tuple[str, str, str, str], List[ExcelRecord]]:
    index = defaultdict(list)

    for rec in records:
        key = (rec.kind, rec.group, rec.el_key, rec.id_key)
        index[key].append(rec)

    return index


def build_config_lookup(configs: List[DatasetConfig]) -> Dict[Tuple[str, str], DatasetConfig]:
    lookup = {}

    for cfg in configs:
        for group in cfg.sheets.keys():
            lookup[(cfg.kind, group)] = cfg

    return lookup


def expected_filename(label: str, group: str, el_display: str, id_display: str) -> str:
    # Standard format, but the script now accepts both orders
    return f"G{group} {label} {el_display}-{id_display}.pdf"


def check_everything(
    configs: List[DatasetConfig],
    pdf_records: List[PdfFileRecord],
    excel_records: List[ExcelRecord],
) -> Tuple[List[List], List[List], List[List], List[List]]:
    """
    Returns:
      pdf_problem_rows
      excel_ppz_without_pdf_rows
      matched_ok_rows
      duplicate_excel_key_rows
    """
    excel_index = build_excel_index(excel_records)
    config_lookup = build_config_lookup(configs)

    pdf_problem_rows: List[List] = []
    matched_ok_rows: List[List] = []
    valid_pdf_keys_seen = defaultdict(list)

    for pdf in pdf_records:
        if not pdf.parsed_ok:
            pdf_problem_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                "",
                "",
                "BAD_FILENAME",
                pdf.parse_note,
                "",
                "",
            ])
            continue

        if pdf.parsed_kind != pdf.configured_kind or pdf.parsed_group != pdf.configured_group:
            pdf_problem_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                pdf.parsed_el_display,
                pdf.parsed_id_display,
                "WRONG_FOLDER_OR_FILENAME_TYPE",
                (
                    f"File is in configured {pdf.configured_label} G{pdf.configured_group} folder, "
                    f"but filename says EL{pdf.parsed_kind} G{pdf.parsed_group}."
                ),
                "",
                "",
            ])
            continue

        key = (pdf.parsed_kind, pdf.parsed_group, pdf.parsed_el_key, pdf.parsed_id_key)
        valid_pdf_keys_seen[key].append(pdf)

        matching_records = excel_index.get(key, [])

        if not matching_records:
            pdf_problem_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                pdf.parsed_el_display,
                pdf.parsed_id_display,
                "PDF nije u excelu",
                "No Excel row found for this EL + ID in the configured workbook/sheet.",
                "",
                "",
            ])
            continue

        excel_locations = "\n".join(
            f"{rec.sheet_name} row {rec.row_num}"
            for rec in matching_records
        )

        ppz_values = "\n".join(
            rec.ppz_display if rec.ppz_display else "<EMPTY>"
            for rec in matching_records
        )

        if len(matching_records) > 1:
            pdf_problem_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                pdf.parsed_el_display,
                pdf.parsed_id_display,
                "PDF je u više redaka",
                "The same EL + ID appears more than once in Excel. Check duplicate rows.",
                excel_locations,
                ppz_values,
            ])

        if not any(rec.has_ppz for rec in matching_records):
            pdf_problem_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                pdf.parsed_el_display,
                pdf.parsed_id_display,
                "PPZ nije unesen u Excel",
                "PDF exists, Excel row exists, but PPZ cell is empty.",
                excel_locations,
                ppz_values,
            ])
        else:
            matched_ok_rows.append([
                pdf.configured_label,
                pdf.configured_group,
                str(pdf.path),
                pdf.relative_path,
                pdf.folder_depth,
                pdf.filename,
                pdf.parsed_el_display,
                pdf.parsed_id_display,
                excel_locations,
                ppz_values,
            ])

    excel_ppz_without_pdf_rows: List[List] = []

    for rec in excel_records:
        if not rec.has_ppz:
            continue

        key = (rec.kind, rec.group, rec.el_key, rec.id_key)

        if key in valid_pdf_keys_seen:
            continue

        cfg = config_lookup.get((rec.kind, rec.group))
        expected_folder = ""

        if cfg:
            expected_folder = str(cfg.pdf_dirs.get(rec.group, ""))

        excel_ppz_without_pdf_rows.append([
            rec.label,
            rec.group,
            str(rec.excel_path),
            rec.sheet_name,
            rec.row_num,
            rec.el_display,
            rec.id_display,
            rec.ppz_display,
            expected_filename(rec.label, rec.group, rec.el_display, rec.id_display),
            expected_folder,
            "PPZ unesen, ali PDF ne postoji",
        ])

    duplicate_excel_key_rows: List[List] = []

    for (_kind, group, _el_key, _id_key), grouped in sorted(excel_index.items()):
        if len(grouped) <= 1:
            continue

        first = grouped[0]

        duplicate_excel_key_rows.append([
            first.label,
            group,
            first.el_display,
            first.id_display,
            len(grouped),
            "\n".join(f"{rec.sheet_name} row {rec.row_num}" for rec in grouped),
            "\n".join(rec.ppz_display if rec.ppz_display else "<EMPTY>" for rec in grouped),
        ])

    return pdf_problem_rows, excel_ppz_without_pdf_rows, matched_ok_rows, duplicate_excel_key_rows


# ============================================================
# REPORT WORKBOOK
# ============================================================

def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    error_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")
    ok_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    header_map = {cell.value: cell.column for cell in ws[1] if cell.value}

    status_col = header_map.get("Flag") or header_map.get("Status")

    if status_col:
        for row_num in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_num, column=status_col)
            text = str(cell.value or "")

            if "OK" in text:
                cell.fill = ok_fill
            elif text:
                cell.fill = error_fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is None:
                continue

            lines = str(cell.value).split("\n")
            max_len = max(max_len, max(len(line) for line in lines))

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 75)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def append_sheet(wb: Workbook, title: str, headers: List[str], rows: List[List]):
    ws = wb.create_sheet(title)
    ws.append(headers)

    for row in rows:
        ws.append(row)

    style_sheet(ws)
    return ws


def write_report(
    setup_errors: List[List],
    pdf_records: List[PdfFileRecord],
    excel_records: List[ExcelRecord],
    pdf_problem_rows: List[List],
    excel_ppz_without_pdf_rows: List[List],
    matched_ok_rows: List[List],
    duplicate_excel_key_rows: List[List],
):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)

    summary_rows = [
        ["PDF files scanned", len(pdf_records)],
        ["Scan depth", SCAN_DEPTH],
        ["Excel EL/ID rows indexed", len(excel_records)],
        ["Setup errors", len(setup_errors)],
        ["PDF problems", len(pdf_problem_rows)],
        ["Excel PPZ rows without PDF", len(excel_ppz_without_pdf_rows)],
        ["Matched OK PDFs", len(matched_ok_rows)],
        ["Duplicate Excel keys", len(duplicate_excel_key_rows)],
        ["Report path", str(REPORT_EXCEL)],
    ]

    append_sheet(wb, "Summary", ["Metric", "Value"], summary_rows)

    append_sheet(
        wb,
        "PDF_Problems",
        [
            "Type",
            "Group",
            "PDF path",
            "Relative path",
            "Folder depth",
            "Filename",
            "EL",
            "ID",
            "Flag",
            "Details",
            "Excel location(s)",
            "PPZ value(s)",
        ],
        pdf_problem_rows,
    )

    append_sheet(
        wb,
        "Excel_PPZ_No_PDF",
        [
            "Type",
            "Group",
            "Excel path",
            "Sheet",
            "Row",
            "EL",
            "ID",
            "PPZ value",
            "Expected filename",
            "Expected folder",
            "Flag",
        ],
        excel_ppz_without_pdf_rows,
    )

    append_sheet(
        wb,
        "Duplicate_Excel_Keys",
        [
            "Type",
            "Group",
            "EL",
            "ID",
            "Count",
            "Excel location(s)",
            "PPZ value(s)",
        ],
        duplicate_excel_key_rows,
    )

    append_sheet(
        wb,
        "Matched_OK",
        [
            "Type",
            "Group",
            "PDF path",
            "Relative path",
            "Folder depth",
            "Filename",
            "EL",
            "ID",
            "Excel location(s)",
            "PPZ value(s)",
        ],
        matched_ok_rows,
    )

    append_sheet(
        wb,
        "Setup_Errors",
        ["Type", "Group", "Path", "Flag", "Details"],
        setup_errors,
    )

    wb.save(REPORT_EXCEL)


# ============================================================
# MAIN
# ============================================================

def main():
    configs = build_dataset_configs()

    duplicate_folder_warnings = detect_duplicate_configured_folders(configs)

    pdf_records, pdf_setup_errors = read_pdf_files(configs)
    excel_records, excel_setup_errors = read_excel_records(configs)

    setup_errors = duplicate_folder_warnings + pdf_setup_errors + excel_setup_errors

    pdf_problem_rows, excel_ppz_without_pdf_rows, matched_ok_rows, duplicate_excel_key_rows = check_everything(
        configs=configs,
        pdf_records=pdf_records,
        excel_records=excel_records,
    )

    write_report(
        setup_errors=setup_errors,
        pdf_records=pdf_records,
        excel_records=excel_records,
        pdf_problem_rows=pdf_problem_rows,
        excel_ppz_without_pdf_rows=excel_ppz_without_pdf_rows,
        matched_ok_rows=matched_ok_rows,
        duplicate_excel_key_rows=duplicate_excel_key_rows,
    )

    print("Done.")
    print(f"PDF files scanned: {len(pdf_records)}")
    print(f"Scan depth: {SCAN_DEPTH}")
    print(f"Excel EL/ID rows indexed: {len(excel_records)}")
    print(f"Setup errors: {len(setup_errors)}")
    print(f"PDF problems: {len(pdf_problem_rows)}")
    print(f"Excel PPZ rows without PDF: {len(excel_ppz_without_pdf_rows)}")
    print(f"Matched OK PDFs: {len(matched_ok_rows)}")
    print(f"Duplicate Excel keys: {len(duplicate_excel_key_rows)}")
    print(f"Report saved to: {REPORT_EXCEL}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise