#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import re
from copy import copy
from collections import defaultdict, Counter
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from difflib import SequenceMatcher

INPUT_PLAN = "data/excel.xlsx"  # planning workbook (two sheets)
INPUT_CONTACTS = "data/CARNET_G1_G2_plan_v0.16.xlsx"  # contact lookup workbook
OUTPUT_FILE = "out/CARNET_G1_G2_plan_usluga_v0.1.xlsx"
SHEETS_TO_PROCESS = ["G1_ plan usluga", "G2_ plan usluga"]  # sheets in excel.xlsx
CONTACT_SHEET = "Pregled_po_ustanovi"  # sheet with addresses/contacts

# Column names to use (plan workbook)
COL_ELU = "ELU"
COL_ID = "ID"
COL_TIP = "Tip opreme"
COL_KOM = "Kom."
COL_ADRESA = "Adresa/e isporuke"
COL_KONTAKT = "Kontakt broj"
COL_IME = "Ime i prezime"
COL_EMAIL = "e-mail"

# Fill colours for header/data rows and missing‑quantity cells
COLOR_HEADER = PatternFill(fill_type="solid", fgColor="DDEBF7")
COLOR_LIGHT = PatternFill(fill_type="solid", fgColor="EAF4E2")
COLOR_DARK = PatternFill(fill_type="solid", fgColor="A9D18E")
COLOR_MISSING_QTY = PatternFill(fill_type="solid", fgColor="FFC7CE")
BORDER_THIN = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

# Regular expression patterns for quantities written in address field
QTY_PATTERNS = [
    re.compile(r"\b(\d+)\s*[x×]?\s*kom\.?", re.IGNORECASE),
    re.compile(r"-\s*(\d+)\s*kom\.?", re.IGNORECASE),
]

def split_lines(value):
    """Split on newlines into non‑empty trimmed strings."""
    if not value:
        return []
    return [line.strip() for line in str(value).replace("<br>", "\n").split("\n") if line.strip()]

def extract_qty(address_str):
    """Return (cleaned_address, qty) by stripping quantity markers."""
    if not address_str:
        return address_str, None
    cleaned = address_str
    qty = None
    for pattern in QTY_PATTERNS:
        m = pattern.search(cleaned)
        if m:
            qty = int(m.group(1))
            cleaned = pattern.sub("", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" ,.-")
    return cleaned.strip(), qty

def normalize_key(s):
    """Normalize string for fuzzy matching: remove punctuation, collapse spaces, lower‑case."""
    if not s:
        return ""
    s = re.sub(r"[^\w\s]", " ", s.lower())
    return re.sub(r"\s+", " ", s).strip()

class ContactLookup:
    def __init__(self, contact_wb):
        """Build mapping: (Ustanova, normalized_address) -> {name, phone, email}."""
        sheet = contact_wb[CONTACT_SHEET]
        self.lookup = defaultdict(list)
        # find column indices by header names
        header = [c.value for c in next(sheet.iter_rows(max_row=1))]
        col_map = {name: idx for idx, name in enumerate(header)}
        # expected headers
        for row in sheet.iter_rows(min_row=2, values_only=True):
            ustanova = row[col_map.get("Ustanova")]
            address = row[col_map.get("Adresa")]
            name = row[col_map.get("Ime i prezime")]
            phone = row[col_map.get("Kontakt broj")]
            email = row[col_map.get("e-mail")]
            if not address:
                continue
            key = (ustanova, normalize_key(address))
            self.lookup[key].append((name, phone, email))

    def match(self, ustanova, address):
        """Return best contact tuple for the given ustanova/address using substring/fuzzy match."""
        norm_addr = normalize_key(address)
        candidates = self.lookup.get((ustanova, norm_addr), [])
        # fallback: substring match
        if not candidates:
            for (u, a), contacts in self.lookup.items():
                if u == ustanova and (norm_addr in a or a in norm_addr):
                    candidates.extend(contacts)
        # fallback: simple fuzzy match (SequenceMatcher) if nothing found
        if not candidates:
            best_score, best_contact = 0, None
            for (u, a), contacts in self.lookup.items():
                if u == ustanova:
                    score = SequenceMatcher(None, norm_addr, a).ratio()
                    if score > best_score:
                        best_score, best_contact = score, contacts[0]
            if best_score > 0.8:
                candidates.append(best_contact)
        return candidates[0] if candidates else (None, None, None)

def detect_header_row(ws):
    """Find the first row containing the expected header names and return its index."""
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row and COL_ELU in row and COL_ADRESA in row and COL_KOM in row:
            return row_idx
    return 1

def process_sheet(ws, contact_lookup, warnings):
    """Split rows with multiple ELU/address entries and assign contacts."""
    hdr_row = detect_header_row(ws)
    header = [c.value for c in ws[hdr_row]]
    col_indices = {name: idx for idx, name in enumerate(header)}
    # collect all original rows (values & styles)
    rows = list(ws.iter_rows(values_only=False))
    # build new worksheet data (rows as dict)
    new_rows = []
    # track for summing Kom. per title row
    last_title_idx = None
    section_totals = defaultdict(int)

    def add_row(row_vals, row_styles, qty_missing=False):
        new_rows.append((row_vals, row_styles, qty_missing))

    for r_idx, row in enumerate(rows, start=1):
        values = [c.value for c in row]
        styles = [c for c in row]  # keep cell objects for style copying
        # copy title/header rows unchanged
        if r_idx <= hdr_row or not values[col_indices[COL_ELU]]:
            add_row(values, styles)
            if r_idx > hdr_row and values[col_indices[COL_ELU]] is None and values[col_indices[COL_KOM]] is not None:
                # store section break
                last_title_idx = len(new_rows) - 1
            continue
        # gather relevant fields
        elus = split_lines(values[col_indices[COL_ELU]])
        addresses = split_lines(values[col_indices[COL_ADRESA]])
        names = split_lines(values[col_indices[COL_IME]])
        phones = split_lines(values[col_indices[COL_KONTAKT]])
        emails = split_lines(values[col_indices[COL_EMAIL]])
        # if only one ELU/address, copy row as is
        if len(elus) == 1 and len(addresses) == 1:
            add_row(values, styles)
            continue
        # warn if counts mismatch
        if len(elus) != len(addresses):
            warnings.append(("Row {}".format(len(new_rows)+1), "Mismatched ELU/address count"))
        # use max of both lists; pad missing values
        max_n = max(len(elus), len(addresses))
        for i in range(max_n):
            new_vals = list(values)
            new_styles = styles
            elu = elus[i] if i < len(elus) else elus[-1]
            addr = addresses[i] if i < len(addresses) else addresses[-1]
            addr_clean, qty = extract_qty(addr)
            new_vals[col_indices[COL_ELU]] = elu
            new_vals[col_indices[COL_ADRESA]] = addr_clean
            # assign quantity: if qty missing and multiple addresses, default 1 and flag
            if len(addresses) > 1:
                if qty is None:
                    new_vals[col_indices[COL_KOM]] = 1
                    add_row(new_vals, new_styles, qty_missing=True)
                else:
                    new_vals[col_indices[COL_KOM]] = qty
                    add_row(new_vals, new_styles)
            else:
                new_vals[col_indices[COL_KOM]] = qty or values[col_indices[COL_KOM]]
                add_row(new_vals, new_styles)
            # look up contact
            ustanova = values[col_indices.get("Ustanova", 0)]
            name, phone, email = contact_lookup.match(ustanova, addr_clean)
            if name:
                new_vals[col_indices[COL_IME]] = name
            if phone:
                new_vals[col_indices[COL_KONTAKT]] = phone
            if email:
                new_vals[col_indices[COL_EMAIL]] = email
    # compute sums in title rows
    total_kom = 0
    for idx, (vals, _, _) in enumerate(new_rows):
        if vals[col_indices[COL_ELU]] is None and vals[col_indices[COL_KOM]] is not None:
            # write sum from last title to this
            for i in range(last_title_idx+1, idx):
                total_kom += int(float(new_rows[i][0][col_indices[COL_KOM]]) or 0)
            vals[col_indices[COL_KOM]] = total_kom
            total_kom = 0
            last_title_idx = idx
    return new_rows, header, col_indices

def write_new_sheet(ws_dest, new_rows, header, col_indices):
    """Write rows into ws_dest while preserving basic styles and coloring."""
    for r_idx, (vals, source_cells, qty_missing) in enumerate(new_rows, start=1):
        for c_idx, val in enumerate(vals, start=1):
            dest = ws_dest.cell(row=r_idx, column=c_idx, value=val)
            # copy minimal styling from source
            if r_idx == 1:
                dest.fill = COLOR_HEADER
                dest.font = copy(source_cells[c_idx-1].font) if source_cells[c_idx-1].has_style else dest.font
            else:
                dest.fill = COLOR_LIGHT if r_idx % 2 else COLOR_DARK
            dest.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            dest.border = BORDER_THIN
        # colour Kom. cell red if quantity missing
        if qty_missing and r_idx > 1:
            kcol = col_indices[COL_KOM] + 1
            ws_dest.cell(row=r_idx, column=kcol).fill = COLOR_MISSING_QTY
    # freeze header
    ws_dest.freeze_panes = "A2"
    # width auto‑fit (simplistic)
    for col in ws_dest.columns:
        length = max(len(str(cell.value) if cell.value else "") for cell in col)
        ws_dest.column_dimensions[col[0].column_letter].width = min(length + 2, 50)

def main():
    # load workbooks
    plan_wb = load_workbook(INPUT_PLAN)
    contact_wb = load_workbook(INPUT_CONTACTS)
    contact_lookup = ContactLookup(contact_wb)
    out_wb = Workbook()
    # remove default sheet
    out_wb.remove(out_wb.active)
    all_warnings = []
    for sheet_name in SHEETS_TO_PROCESS:
        if sheet_name not in plan_wb.sheetnames:
            print(f"Warning: {sheet_name} not found.")
            continue
        ws = plan_wb[sheet_name]
        new_rows, header, col_indices = process_sheet(ws, contact_lookup, all_warnings)
        ws_dest = out_wb.create_sheet(title=sheet_name)
        write_new_sheet(ws_dest, new_rows, header, col_indices)
    # warnings sheet
    ws_warn = out_wb.create_sheet(title="Warnings")
    ws_warn.append(["Row", "Reason"])
    for row_ref, reason in all_warnings:
        ws_warn.append([row_ref, reason])
    out_wb.save(OUTPUT_FILE)
    print("Saved:", OUTPUT_FILE)

if __name__ == "__main__":
    main()