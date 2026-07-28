#!/usr/bin/env python3
from pathlib import Path
from dataclasses import dataclass
from collections import defaultdict
from datetime import datetime, date
from difflib import SequenceMatcher
import re
import sys

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIG
# ============================================================

DATA_DIR = Path("data")
OUT_DIR = Path("out")

EXCEL1_PATH = DATA_DIR / "excel1.xlsx"
EXCEL2_PATH = DATA_DIR / "excel2.xlsx"

OUTPUT_EXCEL = OUT_DIR / "set_component_report.xlsx"

STOP_AFTER_EMPTY_ROWS_EXCEL1 = 5
STOP_AFTER_EMPTY_ROWS_EXCEL2 = 100

# Excel1: setovi / komponente
EXCEL1_SHEETS = [
    "G1",
    "G2",
]

EXCEL1_START_ROW = 5

EXCEL1_COL_DOBAVLJAC = "C"
EXCEL1_COL_NAZIV = "D"
EXCEL1_COL_KOLICINA = "E"

HEADER_FILL_HEX = "C00000"

# Excel2: plan isporuke
EXCEL2_SHEETS = [
    "G1_ planiranje",
    "G2_ planiranje",
]

# Mapiranje Excel2 sheetova na grupe.
EXCEL2_SHEET_TO_GROUP = {
    "G1_ planiranje": "G1",
    "G2_ planiranje": "G2",
}

EXCEL2_START_ROW = 1

EXCEL2_COL_PPZ = "B"
EXCEL2_COL_TIP_OPREME = "G"
EXCEL2_COL_PLAN_ISPORUKE = "Q"

CUTOFF_DATE = date(2026, 5, 15)

# Ako je False: bilo koja vrijednost u PPZ broji kao 1 isporučeni set.
# Ako je True: PPZ vrijednost 2 broji kao 2 isporučena seta.
COUNT_PPZ_VALUE_AS_QUANTITY = False

FUZZY_MATCH_MIN_SCORE = 0.62
FUZZY_MATCH_FLAG_SCORE = 0.97

SKIP_HEADER_PREFIXES = [
    "Usluga",
]

# ============================================================


@dataclass
class SetInfo:
    group: str
    source_sheet: str
    header_row: int
    naziv_stavke: str
    set_qty: float
    component_count_per_set: float
    total_components_planned: float
    component_rows: int


@dataclass
class ComponentInfo:
    group: str
    source_sheet: str
    header_row: int
    component_row: int
    set_name: str
    dobavljac: str
    component_name: str
    raw_qty: object
    normalized_qty: float


@dataclass
class DeliveryRow:
    group: str
    source_sheet: str
    row: int
    ppz: str
    tip_opreme: str
    plan_isporuke: object
    parsed_date: date | None
    included: bool
    count_qty: float
    matched_set: str
    match_score: float
    match_type: str
    flag: str


def clean_display(value) -> str:
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value).strip()
    text = text.replace("\u00a0", " ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)

    return text.strip()


def normalize_text(value) -> str:
    text = clean_display(value).casefold()
    text = text.replace("–", "-").replace("—", "-")
    text = re.sub(r"[^0-9a-zčćžšđ\- ]+", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def tokenize(value):
    text = normalize_text(value)
    tokens = [t for t in re.split(r"[\s\-]+", text) if t]

    stopwords = {
        "i", "s", "sa", "za", "u", "na", "od", "do", "po",
        "tip", "model", "oprema", "uređaj", "uredaj",
    }

    return [t for t in tokens if t not in stopwords]


def text_score(a, b) -> float:
    a_norm = normalize_text(a)
    b_norm = normalize_text(b)

    if not a_norm or not b_norm:
        return 0.0

    if a_norm == b_norm:
        return 1.0

    a_tokens = set(tokenize(a))
    b_tokens = set(tokenize(b))

    if not a_tokens or not b_tokens:
        return SequenceMatcher(None, a_norm, b_norm).ratio()

    shared = a_tokens & b_tokens
    union = a_tokens | b_tokens

    token_score = len(shared) / max(1, len(union))
    smaller_coverage = len(shared) / max(1, min(len(a_tokens), len(b_tokens)))
    seq_score = SequenceMatcher(None, a_norm, b_norm).ratio()

    score = (0.45 * token_score) + (0.35 * smaller_coverage) + (0.20 * seq_score)

    if a_norm in b_norm or b_norm in a_norm:
        score += 0.15

    return max(0.0, min(score, 1.0))


def get_group_name(sheet_name: str) -> str:
    text = str(sheet_name).upper()

    if "G1" in text:
        return "G1"

    if "G2" in text:
        return "G2"

    return str(sheet_name)


def is_empty_row(ws, row_num, cols):
    for col in cols:
        if clean_display(ws[f"{col}{row_num}"].value):
            return False

    return True


def cell_has_header_color(cell) -> bool:
    fill = cell.fill

    if not fill or fill.fill_type != "solid":
        return False

    color = fill.fgColor
    candidates = []

    if color.type == "rgb" and color.rgb:
        candidates.append(str(color.rgb).upper())

    if color.indexed is not None:
        candidates.append(str(color.indexed).upper())

    target = HEADER_FILL_HEX.upper().replace("#", "")

    for c in candidates:
        c = c.replace("#", "")

        if c.endswith(target):
            return True

    return False


def normalize_qty(value) -> float:
    """
    Pravila:
    - prazno / nije broj -> 0
    - 0.00 -> 1
    - 0.07 / 0.31 / bilo što manje od 1 -> 1
    - 1.00 / 15.00 -> normalna vrijednost
    """
    if value is None:
        return 0.0

    if isinstance(value, (int, float)):
        num = float(value)
    else:
        text = clean_display(value)
        text = text.replace(",", ".")
        match = re.search(r"-?\d+(?:\.\d+)?", text)

        if not match:
            return 0.0

        num = float(match.group(0))

    if num < 1:
        return 1.0

    return float(num)


def should_skip_set(header_name: str) -> bool:
    name = clean_display(header_name)

    for prefix in SKIP_HEADER_PREFIXES:
        if name.casefold().startswith(prefix.casefold()):
            return True

    return False


def parse_date_value(value) -> date | None:
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    text = clean_display(value)

    if not text:
        return None

    formats = [
        "%A, %B %d, %Y",
        "%A, %d %B %Y",
        "%B %d, %Y",
        "%d.%m.%Y",
        "%d.%m.%y",
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%m/%d/%Y",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    if "," in text:
        without_weekday = text.split(",", 1)[1].strip()

        for fmt in ["%B %d, %Y", "%d %B %Y"]:
            try:
                return datetime.strptime(without_weekday, fmt).date()
            except ValueError:
                pass

    return None


def ppz_count_value(ppz_value) -> float:
    text = clean_display(ppz_value)

    if not text:
        return 0.0

    if not COUNT_PPZ_VALUE_AS_QUANTITY:
        return 1.0

    text = text.replace(",", ".")
    match = re.search(r"\d+(?:\.\d+)?", text)

    if not match:
        return 1.0

    num = float(match.group(0))

    return num if num > 0 else 1.0


def read_excel1_sets():
    if not EXCEL1_PATH.exists():
        raise FileNotFoundError(f"Excel1 nije pronađen: {EXCEL1_PATH}")

    wb = load_workbook(EXCEL1_PATH, data_only=True)

    sets = []
    components = []
    warnings = []

    for sheet_name in EXCEL1_SHEETS:
        if sheet_name not in wb.sheetnames:
            warnings.append(["Excel1", sheet_name, "", "SHEET_NOT_FOUND", f"Sheet nije pronađen: {sheet_name}"])
            continue

        ws = wb[sheet_name]
        group = get_group_name(sheet_name)
        row = EXCEL1_START_ROW
        consecutive_empty_rows = 0

        while row <= ws.max_row:
            if is_empty_row(
                ws,
                row,
                [EXCEL1_COL_DOBAVLJAC, EXCEL1_COL_NAZIV, EXCEL1_COL_KOLICINA],
            ):
                consecutive_empty_rows += 1

                if consecutive_empty_rows >= STOP_AFTER_EMPTY_ROWS_EXCEL1:
                    break

                row += 1
                continue

            consecutive_empty_rows = 0

            naziv_cell = ws[f"{EXCEL1_COL_NAZIV}{row}"]
            naziv = clean_display(naziv_cell.value)

            if not naziv:
                row += 1
                continue

            if not cell_has_header_color(naziv_cell):
                row += 1
                continue

            header_name = naziv
            header_row = row
            set_qty = normalize_qty(ws[f"{EXCEL1_COL_KOLICINA}{row}"].value)

            skip_this_set = should_skip_set(header_name)

            row += 1

            component_sum = 0.0
            component_rows = 0

            while row <= ws.max_row:
                if is_empty_row(
                    ws,
                    row,
                    [EXCEL1_COL_DOBAVLJAC, EXCEL1_COL_NAZIV, EXCEL1_COL_KOLICINA],
                ):
                    break

                current_name_cell = ws[f"{EXCEL1_COL_NAZIV}{row}"]
                current_name = clean_display(current_name_cell.value)

                if current_name and cell_has_header_color(current_name_cell):
                    row -= 1
                    break

                if current_name and not skip_this_set:
                    raw_qty = ws[f"{EXCEL1_COL_KOLICINA}{row}"].value
                    qty = normalize_qty(raw_qty)

                    component_sum += qty
                    component_rows += 1

                    components.append(
                        ComponentInfo(
                            group=group,
                            source_sheet=sheet_name,
                            header_row=header_row,
                            component_row=row,
                            set_name=header_name,
                            dobavljac=clean_display(ws[f"{EXCEL1_COL_DOBAVLJAC}{row}"].value),
                            component_name=current_name,
                            raw_qty=raw_qty,
                            normalized_qty=qty,
                        )
                    )

                row += 1

            if not skip_this_set:
                sets.append(
                    SetInfo(
                        group=group,
                        source_sheet=sheet_name,
                        header_row=header_row,
                        naziv_stavke=header_name,
                        set_qty=set_qty,
                        component_count_per_set=component_sum,
                        total_components_planned=component_sum * set_qty,
                        component_rows=component_rows,
                    )
                )

            row += 1

    return sets, components, warnings


def build_set_matcher(sets):
    exact = defaultdict(list)

    for s in sets:
        exact[(s.group, normalize_text(s.naziv_stavke))].append(s)

    return exact


def find_best_set_match(tip_opreme, group, sets, exact_index):
    tip_norm = normalize_text(tip_opreme)
    exact_key = (group, tip_norm)

    if exact_key in exact_index:
        return exact_index[exact_key][0], 1.0, "TOČNO"

    scored = []

    for s in sets:
        if s.group != group:
            continue

        score = text_score(tip_opreme, s.naziv_stavke)
        scored.append((score, s))

    scored.sort(key=lambda x: x[0], reverse=True)

    if not scored:
        return None, 0.0, "NEMA_SETOVA"

    best_score, best_set = scored[0]

    if best_score < FUZZY_MATCH_MIN_SCORE:
        return None, best_score, "NEMA_DOBROG_MATCHA"

    return best_set, best_score, "FUZZY"


def read_excel2_deliveries(sets):
    if not EXCEL2_PATH.exists():
        raise FileNotFoundError(f"Excel2 nije pronađen: {EXCEL2_PATH}")

    wb = load_workbook(EXCEL2_PATH, data_only=True)
    exact_index = build_set_matcher(sets)

    deliveries = []
    match_flags = []
    warnings = []

    for sheet_name in EXCEL2_SHEETS:
        if sheet_name not in wb.sheetnames:
            warnings.append(["Excel2", sheet_name, "", "SHEET_NOT_FOUND", f"Sheet nije pronađen: {sheet_name}"])
            continue

        ws = wb[sheet_name]
        group = EXCEL2_SHEET_TO_GROUP.get(sheet_name, get_group_name(sheet_name))
        consecutive_empty_rows = 0

        for row in range(EXCEL2_START_ROW, ws.max_row + 1):
            ppz_raw = ws[f"{EXCEL2_COL_PPZ}{row}"].value
            tip_raw = ws[f"{EXCEL2_COL_TIP_OPREME}{row}"].value
            date_raw = ws[f"{EXCEL2_COL_PLAN_ISPORUKE}{row}"].value

            if not clean_display(ppz_raw) and not clean_display(tip_raw) and not clean_display(date_raw):
                consecutive_empty_rows += 1

                if consecutive_empty_rows >= STOP_AFTER_EMPTY_ROWS_EXCEL2:
                    break

                continue

            consecutive_empty_rows = 0

            ppz = clean_display(ppz_raw)
            tip = clean_display(tip_raw)

            if not tip:
                continue

            if tip.casefold() in {"tip opreme", "oprema", "naziv stavke"}:
                continue

            parsed_date = parse_date_value(date_raw)

            matched_set, score, match_type = find_best_set_match(
                tip_opreme=tip,
                group=group,
                sets=sets,
                exact_index=exact_index,
            )

            matched_name = matched_set.naziv_stavke if matched_set else ""

            date_ok = parsed_date is not None and parsed_date <= CUTOFF_DATE
            ppz_ok = bool(ppz)

            included = bool(matched_set and ppz_ok and date_ok)

            flag = ""

            if not matched_set:
                flag = "NIJE_UPARENO"
            elif match_type == "FUZZY" and score < FUZZY_MATCH_FLAG_SCORE:
                flag = "FUZZY_PROVJERITI"
            elif not ppz_ok:
                flag = "PRAZAN_PPZ"
            elif parsed_date is None:
                flag = "NEISPRAVAN_DATUM"
            elif parsed_date > CUTOFF_DATE:
                flag = "NAKON_GRANIČNOG_DATUMA"

            count_qty = ppz_count_value(ppz_raw) if included else 0.0

            deliveries.append(
                DeliveryRow(
                    group=group,
                    source_sheet=sheet_name,
                    row=row,
                    ppz=ppz,
                    tip_opreme=tip,
                    plan_isporuke=date_raw,
                    parsed_date=parsed_date,
                    included=included,
                    count_qty=count_qty,
                    matched_set=matched_name,
                    match_score=score,
                    match_type=match_type,
                    flag=flag,
                )
            )

            if flag in {"NIJE_UPARENO", "FUZZY_PROVJERITI", "NEISPRAVAN_DATUM"}:
                match_flags.append([
                    "Excel2",
                    group,
                    sheet_name,
                    row,
                    ppz,
                    tip,
                    clean_display(date_raw),
                    parsed_date.isoformat() if parsed_date else "",
                    matched_name,
                    round(score, 4),
                    match_type,
                    flag,
                ])

    return deliveries, match_flags, warnings


def make_summary(sets, deliveries):
    shipped_counts = defaultdict(float)

    for d in deliveries:
        if d.included and d.matched_set:
            shipped_counts[(d.group, d.matched_set)] += d.count_qty

    rows_by_group = defaultdict(list)
    all_rows = []

    for s in sets:
        shipped_sets = shipped_counts.get((s.group, s.naziv_stavke), 0.0)
        shipped_components = shipped_sets * s.component_count_per_set

        group_row = [
            s.naziv_stavke,
            s.component_rows,
            s.component_count_per_set,
            s.set_qty,
            s.total_components_planned,
            shipped_sets,
            shipped_components,
        ]

        all_row = [
            s.group,
            s.naziv_stavke,
            s.component_rows,
            s.component_count_per_set,
            s.set_qty,
            s.total_components_planned,
            shipped_sets,
            shipped_components,
        ]

        rows_by_group[s.group].append(group_row)
        all_rows.append(all_row)

    return rows_by_group, all_rows


def add_total_row(rows, has_group_column=False):
    rows = list(rows)

    if not rows:
        return rows

    last_data_row = len(rows) + 1

    if has_group_column:
        rows.append([
            "UKUPNO",
            "",
            "",
            "",
            f"=SUM(E2:E{last_data_row})",
            f"=SUM(F2:F{last_data_row})",
            f"=SUM(G2:G{last_data_row})",
            f"=SUM(H2:H{last_data_row})",
        ])
    else:
        rows.append([
            "UKUPNO",
            "",
            "",
            f"=SUM(D2:D{last_data_row})",
            f"=SUM(E2:E{last_data_row})",
            f"=SUM(F2:F{last_data_row})",
            f"=SUM(G2:G{last_data_row})",
        ])

    return rows


def style_sheet(ws):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    total_fill = PatternFill(fill_type="solid", fgColor="E2F0D9")
    warning_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    error_fill = PatternFill(fill_type="solid", fgColor="FCE4D6")

    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    flag_col = None

    if ws.max_row >= 1:
        for cell in ws[1]:
            if str(cell.value).casefold() in {"napomena", "flag", "status"}:
                flag_col = cell.column
                break

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    for row_num in range(2, ws.max_row + 1):
        first_value = clean_display(ws.cell(row=row_num, column=1).value)

        if first_value == "UKUPNO":
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_num, column=col)
                cell.fill = total_fill
                cell.font = Font(bold=True)

        if flag_col:
            flag_text = clean_display(ws.cell(row=row_num, column=flag_col).value)

            if flag_text in {"NIJE_UPARENO", "NEISPRAVAN_DATUM", "SHEET_NOT_FOUND"}:
                ws.cell(row=row_num, column=flag_col).fill = error_fill
            elif flag_text:
                ws.cell(row=row_num, column=flag_col).fill = warning_fill

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0

        for cell in ws[col_letter]:
            if cell.value is not None:
                value_text = str(cell.value)
                line_lengths = [len(line) for line in value_text.split("\n")]
                max_len = max(max_len, max(line_lengths) if line_lengths else 0)

        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 60)

    for row in range(2, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)

            if isinstance(cell.value, (int, float)):
                cell.number_format = "0.00"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def append_sheet(wb, title, headers, rows):
    ws = wb.create_sheet(title)
    ws.append(headers)

    for row in rows:
        ws.append(row)

    style_sheet(ws)
    return ws


def safe_sheet_name(name):
    name = str(name)
    name = re.sub(r'[\[\]\*:/\\?]', "_", name)
    return name[:31]


def write_report(sets, deliveries, rows_by_group, all_rows, match_flags, warnings):
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)

    all_rows_with_total = add_total_row(all_rows, has_group_column=True)

    total_sets = sum(s.set_qty for s in sets)
    total_components = sum(s.total_components_planned for s in sets)

    total_sets_cutoff = sum(
        row[6]
        for row in all_rows
    )

    total_components_cutoff = sum(
        row[7]
        for row in all_rows
    )

    append_sheet(
        wb,
        "Sažetak",
        ["Stavka", "Vrijednost"],
        [
            ["Excel setovi/komponente", str(EXCEL1_PATH)],
            ["Excel plan isporuke", str(EXCEL2_PATH)],
            ["Granični datum", CUTOFF_DATE.strftime("%d.%m.%Y.")],
            ["Ukupno tipova opreme", len(sets)],
            ["Ukupno setova", total_sets],
            ["Ukupno komponenti", total_components],
            ["Setova poslano do graničnog datuma", total_sets_cutoff],
            ["Komponenti poslano do graničnog datuma", total_components_cutoff],
            ["Redaka za provjeru", len(match_flags) + len(warnings)],
        ],
    )

    group_headers = [
        "Naziv stavke",
        "Jedinstvenih komponenti",
        "Komponenti u setu",
        "Ukupno setova",
        "Ukupno komponenti",
        f"Setova poslano do {CUTOFF_DATE.strftime('%d.%m.%Y.')}",
        f"Komponenti poslano do {CUTOFF_DATE.strftime('%d.%m.%Y.')}",
    ]

    all_headers = [
        "Grupa",
        "Naziv stavke",
        "Jedinstvenih komponenti",
        "Komponenti u setu",
        "Ukupno setova",
        "Ukupno komponenti",
        f"Setova poslano do {CUTOFF_DATE.strftime('%d.%m.%Y.')}",
        f"Komponenti poslano do {CUTOFF_DATE.strftime('%d.%m.%Y.')}",
    ]

    for group_name in ["G1", "G2"]:
        rows = rows_by_group.get(group_name, [])
        rows = add_total_row(rows, has_group_column=False)
        append_sheet(wb, group_name, group_headers, rows)

    append_sheet(
        wb,
        "Sve",
        all_headers,
        all_rows_with_total,
    )

    check_rows = []

    for row in match_flags:
        check_rows.append(row)

    for source, sheet, row, flag, details in warnings:
        check_rows.append([
            source,
            "",
            sheet,
            row,
            "",
            "",
            "",
            "",
            "",
            "",
            "",
            flag,
            details,
        ])

    append_sheet(
        wb,
        "Provjera",
        [
            "Izvor",
            "Grupa",
            "Sheet",
            "Redak",
            "PPZ",
            "Tip opreme",
            "Plan isporuke",
            "Datum",
            "Upareno s",
            "Score",
            "Vrsta uparivanja",
            "Napomena",
            "Detalji",
        ],
        check_rows,
    )

    wb.save(OUTPUT_EXCEL)


def main():
    sets, components, warnings1 = read_excel1_sets()
    deliveries, match_flags, warnings2 = read_excel2_deliveries(sets)
    rows_by_group, all_rows = make_summary(sets, deliveries)

    write_report(
        sets=sets,
        deliveries=deliveries,
        rows_by_group=rows_by_group,
        all_rows=all_rows,
        match_flags=match_flags,
        warnings=warnings1 + warnings2,
    )

    print("Gotovo.")
    print(f"Tipova opreme: {len(sets)}")
    print(f"Komponenti pročitano: {len(components)}")
    print(f"Redaka isporuke pročitano: {len(deliveries)}")
    print(f"Izvještaj spremljen u: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"GREŠKA: {exc}", file=sys.stderr)
        raise