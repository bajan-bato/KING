from pathlib import Path
from decimal import Decimal, InvalidOperation
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


INPUT_MAIN = Path("data/serijski/excel.xlsx")
INPUT_G1 = Path("data/serijski/G1.xlsx")
INPUT_G2 = Path("data/serijski/G2.xlsx")
OUTPUT = Path("out/excel.xlsx")

SHIPPED_WORD = "KING ICT"
STOCK_WORD = "Rugvica"

SHEETS = {
    "G1": INPUT_G1,
    "G2": INPUT_G2,
}


def to_number(value):
    """
    Convert value to Decimal if possible.
    Returns None if value cannot be converted.

    Handles:
    - integers
    - floats
    - strings like "123"
    - strings like "1,234"
    - strings like "1.234,56"
    - strings like "1234,56"
    """
    if value is None:
        return None

    if isinstance(value, bool):
        return None

    if isinstance(value, Decimal):
        return value

    if isinstance(value, int):
        return Decimal(value)

    if isinstance(value, float):
        return Decimal(str(value))

    if isinstance(value, str):
        text = value.strip()

        if not text:
            return None

        # Remove spaces
        text = text.replace(" ", "")

        # European format: 1.234,56
        if "." in text and "," in text:
            if text.rfind(",") > text.rfind("."):
                text = text.replace(".", "")
                text = text.replace(",", ".")
            else:
                text = text.replace(",", "")

        # Croatian/simple decimal comma: 1234,56
        elif "," in text and "." not in text:
            # If comma is probably decimal separator
            if len(text.split(",")[-1]) in (1, 2):
                text = text.replace(",", ".")
            else:
                text = text.replace(",", "")

        try:
            return Decimal(text)
        except InvalidOperation:
            return None

    return None


def normalize_id(value):
    """
    Convert ID to a stable integer-like Decimal.

    Example:
    1578504, 1578504.0, "1578504" all become Decimal("1578504").
    """
    number = to_number(value)

    if number is None:
        return None

    return number.quantize(Decimal("1"))


def decimal_to_excel_value(value):
    """
    Convert Decimal into int/float for Excel writing.
    """
    if value is None:
        return None

    if value == value.to_integral_value():
        return int(value)

    return float(value)


def load_source_amounts(path):
    """
    Opens G1.xlsx or G2.xlsx and reads:
    A = ID
    C = amount
    H = word

    Creates mapping:
    {
        ID: {
            "shipped": amount where H == KING ICT,
            "stock": amount where H == Rugvica
        }
    }

    If the same ID appears multiple times with the same word,
    amounts are added together.
    """

    # data_only=True is important in case C contains formulas
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    result = {}

    for row in range(1, ws.max_row + 1):
        id_value = ws[f"A{row}"].value
        amount_value = ws[f"C{row}"].value
        word_value = ws[f"H{row}"].value

        item_id = normalize_id(id_value)
        amount = to_number(amount_value)

        if item_id is None or amount is None:
            continue

        word = str(word_value).strip()

        if item_id not in result:
            result[item_id] = {
                "shipped": Decimal("0"),
                "stock": Decimal("0"),
            }

        if word == SHIPPED_WORD:
            result[item_id]["shipped"] += amount

        elif word == STOCK_WORD:
            result[item_id]["stock"] += amount

    return result


def read_main_sheet_mapping(values_ws):
    """
    Reads excel.xlsx G1/G2 sheet:
    D = name
    G = total amount
    J = shipped out amount
    L = ID

    Only rows where L can be converted to number are used.

    Creates mapping:
    {
        ID: {
            "name": first name found in D,
            "total": sum of G,
            "shipped_j": sum of J
        }
    }

    IMPORTANT:
    values_ws must come from workbook opened with data_only=True,
    otherwise formulas in G/J are read as text instead of calculated values.
    """
    result = {}

    for row in range(1, values_ws.max_row + 1):
        id_value = values_ws[f"L{row}"].value
        item_id = normalize_id(id_value)

        if item_id is None:
            continue

        name_value = values_ws[f"D{row}"].value
        total_value = to_number(values_ws[f"G{row}"].value)
        shipped_j_value = to_number(values_ws[f"J{row}"].value)

        if item_id not in result:
            result[item_id] = {
                "name": str(name_value).strip() if name_value is not None else "",
                "total": Decimal("0"),
                "shipped_j": Decimal("0"),
            }

        if total_value is not None:
            result[item_id]["total"] += total_value

        if shipped_j_value is not None:
            result[item_id]["shipped_j"] += shipped_j_value

    return result


def recreate_sheet(wb, sheet_name):
    """
    Deletes sheet if it already exists, then creates it again.
    """
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

    return wb.create_sheet(sheet_name)


def style_output_sheet(ws):
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    widths = {
        "A": 14,
        "B": 55,
        "C": 18,
        "D": 22,
        "E": 20,
        "F": 22,
        "G": 18,
    }

    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_summary_sheet(wb, output_sheet_name, main_mapping, source_mapping):
    """
    Creates summary sheet with columns:

    A: ID
    B: Naziv stavke
    C: Ukupne količine
    D: Isporučene količine
    E: Potrebne količine
    F: Stanje na skladištu
    G: Višak/manjak
    """
    ws = recreate_sheet(wb, output_sheet_name)

    headers = [
        "ID",
        "Naziv stavke",
        "Ukupne količine",
        "Isporučene količine",
        "Potrebne količine",
        "Stanje na skladištu",
        "Višak/manjak",
    ]

    ws.append(headers)

    sorted_ids = sorted(main_mapping.keys())

    for item_id in sorted_ids:
        main_data = main_mapping[item_id]

        source_data = source_mapping.get(
            item_id,
            {
                "shipped": Decimal("0"),
                "stock": Decimal("0"),
            },
        )

        total = main_data["total"]
        shipped_from_source = source_data["shipped"]
        stock = source_data["stock"]

        ws.append(
            [
                decimal_to_excel_value(item_id),
                main_data["name"],
                decimal_to_excel_value(total),
                decimal_to_excel_value(shipped_from_source),
                None,
                decimal_to_excel_value(stock),
                None,
            ]
        )

        current_row = ws.max_row

        # E: Potrebne količine = C - D
        ws[f"E{current_row}"] = f"=C{current_row}-D{current_row}"

        # G: Višak/manjak = F - E
        ws[f"G{current_row}"] = f"=F{current_row}-E{current_row}"

    style_output_sheet(ws)


def main():
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)

    # Workbook used only for reading calculated values.
    # This is the key fix for formulas in G/J.
    values_wb = openpyxl.load_workbook(INPUT_MAIN, data_only=True)

    # Workbook used for writing and preserving original workbook structure/formulas.
    output_wb = openpyxl.load_workbook(INPUT_MAIN)

    for sheet_name, source_file in SHEETS.items():
        if sheet_name not in values_wb.sheetnames:
            print(f"Skipping missing sheet in excel.xlsx: {sheet_name}")
            continue

        print(f"Processing {sheet_name}...")

        values_ws = values_wb[sheet_name]

        main_mapping = read_main_sheet_mapping(values_ws)
        source_mapping = load_source_amounts(source_file)

        print(f"Found {len(main_mapping)} unique IDs in excel.xlsx sheet {sheet_name}")
        print(f"Found {len(source_mapping)} unique IDs in source file {source_file}")

        output_sheet_name = f"{sheet_name} pregled"

        write_summary_sheet(
            wb=output_wb,
            output_sheet_name=output_sheet_name,
            main_mapping=main_mapping,
            source_mapping=source_mapping,
        )

    output_wb.save(OUTPUT)
    print(f"Saved output to: {OUTPUT}")


if __name__ == "__main__":
    main()