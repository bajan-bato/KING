import os
import re
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill
from fuzzywuzzy import fuzz, process

# ---------------------------- Paths -----------------------------
INPUT_PATH = "data/serijski/tmp/input.xlsx"
CARNET_PATH = "data/serijski/tmp/CARNET_G1_G2_plan_v0.26_ dodane aneks količine.xlsx"
OUTPUT_DIR = "out"
REPORT_PATH = os.path.join(OUTPUT_DIR, "report.xlsx")

# ------------------------- Helper Functions ----------------------
def normalize(s):
    if s is None:
        return ""
    return str(s).strip().lower()

def exact_match(target, rows, key):
    target_norm = normalize(target)
    return [row for row in rows if normalize(row[key]) == target_norm]

def fuzzy_match(target, rows, key, threshold=80):
    if not rows:
        return []
    target_norm = normalize(target)
    cand = [(normalize(row[key]), row) for row in rows]
    best = process.extractOne(target_norm, [s for s, _ in cand], scorer=fuzz.ratio)
    if best is None or best[1] < threshold:
        return []
    best_str = best[0]
    return [row for s, row in cand if s == best_str]

def word_match(target, rows, key):
    if not rows:
        return []
    target_words = set(re.findall(r'\w+', normalize(target)))
    best_row = None
    best_count = -1
    for row in rows:
        cand_words = set(re.findall(r'\w+', normalize(row[key])))
        common = len(target_words & cand_words)
        if common > best_count:
            best_count = common
            best_row = row
    if best_row is not None and best_count > 0:
        return [best_row]
    return []

def match_field(target, rows, key, methods=('exact', 'fuzzy', 'word')):
    if not rows:
        return []
    if 'exact' in methods:
        res = exact_match(target, rows, key)
        if res:
            return res
    if 'fuzzy' in methods:
        res = fuzzy_match(target, rows, key)
        if res:
            return res
    if 'word' in methods:
        res = word_match(target, rows, key)
        if res:
            return res
    return []

# ------------------------- Main Processing -----------------------
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 1. Load input workbook
    wb_input = load_workbook(INPUT_PATH, data_only=True)
    ws_input = wb_input.active

    # Read header row (row 1) to find type columns (from E to AA)
    input_headers = {}
    for col in range(5, ws_input.max_column + 1):
        header = ws_input.cell(row=1, column=col).value
        if header:
            input_headers[col] = str(header).strip()
        else:
            break

    # Read input data rows (starting row 2)
    input_data = []
    for row_idx in range(2, ws_input.max_row + 1):
        name = ws_input.cell(row=row_idx, column=1).value
        address = ws_input.cell(row=row_idx, column=2).value
        if not name and not address:
            continue
        types = {}
        for col, typ in input_headers.items():
            val = ws_input.cell(row=row_idx, column=col).value
            if val is None:
                val = 0
            try:
                val = float(val)
            except (ValueError, TypeError):
                val = 0
            types[typ] = val
        input_data.append({
            'name': str(name).strip() if name else '',
            'address': str(address).strip() if address else '',
            'types': types
        })

    # 2. Load CARNET workbook
    wb_carnet = load_workbook(CARNET_PATH)
    sheets = ['G1_ planiranje', 'G2_ planiranje']

    all_rows = []

    for sheet_name in sheets:
        ws = wb_carnet[sheet_name]
        for row_idx in range(2, ws.max_row + 1):
            org = ws.cell(row=row_idx, column=8).value   # H
            address = ws.cell(row=row_idx, column=11).value # K
            typ = ws.cell(row=row_idx, column=7).value    # G
            if org is None and address is None and typ is None:
                continue
            aneks = ws.cell(row=row_idx, column=10).value  # J
            all_rows.append({
                'sheet': sheet_name,
                'row_idx': row_idx,
                'org': str(org).strip() if org else '',
                'address': str(address).strip() if address else '',
                'typ': str(typ).strip() if typ else '',
                'aneks': aneks,
                'filled': False,          # whether we placed a new value here
                'color_yellow': False
            })

    # 3. Process each input entry
    unplaced_entries = []   # list of (name, address, typ, value)

    for entry in input_data:
        name = entry['name']
        address = entry['address']
        for typ, value in entry['types'].items():
            # Skip zeros? According to spec, they should be placed but not counted.
            # We'll still try to place them, but if no room, we don't report them as unplaced.
            # We'll report unplaced only if value != 0.
            candidates_org = match_field(name, all_rows, 'org')
            if not candidates_org:
                if value != 0:
                    unplaced_entries.append((name, address, typ, value, "Nema ustanove"))
                continue
            candidates = match_field(typ, candidates_org, 'typ')
            if not candidates:
                if value != 0:
                    unplaced_entries.append((name, address, typ, value, "Nema tipa"))
                continue

            # Odredi grupu (svi retci s istom normaliziranom org+typ) za bojanje
            first = candidates[0]
            group_org = first['org']
            group_typ = first['typ']
            group_rows = [r for r in all_rows
                          if normalize(r['org']) == normalize(group_org)
                          and normalize(r['typ']) == normalize(group_typ)]

            # Oboji cijelu grupu ako ima ≥2 retka
            if len(group_rows) >= 2:
                for r in group_rows:
                    r['color_yellow'] = True

            # Traži slobodan redak (not filled) među kandidatima
            unfilled_candidates = [r for r in candidates if not r['filled']]
            if not unfilled_candidates:
                if value != 0:
                    unplaced_entries.append((name, address, typ, value, "Nema slobodnog retka"))
                continue

            # Pokušaj adresni match među slobodnima
            addr_matches = match_field(address, unfilled_candidates, 'address')
            if addr_matches:
                row = addr_matches[0]
            else:
                # Uzmi prvi slobodni po redoslijedu sheetova i redaka
                sorted_candidates = sorted(unfilled_candidates,
                                           key=lambda r: (sheets.index(r['sheet']), r['row_idx']))
                row = sorted_candidates[0]

            # Upisi vrijednost i označi kao popunjeno
            row['aneks'] = value
            row['filled'] = True

    # 4. Write updates and apply formatting
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    for row_info in all_rows:
        ws = wb_carnet[row_info['sheet']]
        row_idx = row_info['row_idx']
        if row_info['aneks'] is not None:
            try:
                val = float(row_info['aneks'])
            except (ValueError, TypeError):
                val = row_info['aneks']
            ws.cell(row=row_idx, column=10).value = val
        if row_info['color_yellow']:
            ws.cell(row=row_idx, column=10).fill = yellow_fill

    # Save updated CARNET file
    output_carnet_path = os.path.join(OUTPUT_DIR, os.path.basename(CARNET_PATH))
    wb_carnet.save(output_carnet_path)

    # 5. Generate report
    report_data = {}
    total_count = 0
    total_sum = 0.0

    for sheet_name in sheets:
        count = 0
        total = 0.0
        for row_info in all_rows:
            if row_info['sheet'] != sheet_name:
                continue
            # Brojimo samo novounesene (filled) i != 0
            if row_info['filled']:
                val = row_info['aneks']
                if val is not None:
                    try:
                        num_val = float(val)
                        if num_val != 0:
                            count += 1
                            total += num_val
                    except (ValueError, TypeError):
                        pass
        report_data[sheet_name] = (count, total)
        total_count += count
        total_sum += total

    # Create report workbook
    wb_report = Workbook()
    # Glavni sheet
    ws_report = wb_report.active
    ws_report.title = "Report"

    ws_report.cell(row=1, column=1, value="Grupa")
    ws_report.cell(row=1, column=2, value="Uneseno")
    ws_report.cell(row=1, column=3, value="Suma")

    row_idx = 2
    for sheet_name, (cnt, sm) in report_data.items():
        ws_report.cell(row=row_idx, column=1, value=sheet_name)
        ws_report.cell(row=row_idx, column=2, value=cnt)
        ws_report.cell(row=row_idx, column=3, value=sm)
        row_idx += 1

    ws_report.cell(row=row_idx, column=1, value="Ukupno")
    ws_report.cell(row=row_idx, column=2, value=total_count)
    ws_report.cell(row=row_idx, column=3, value=total_sum)

    # Dodaj sheet za nepremapirane (ako ih ima)
    if unplaced_entries:
        ws_unplaced = wb_report.create_sheet("Nepremapirano")
        headers = ["Ustanova", "Adresa", "Tip", "Vrijednost", "Razlog"]
        for col, h in enumerate(headers, 1):
            ws_unplaced.cell(row=1, column=col, value=h)
        for i, (name, addr, typ, val, reason) in enumerate(unplaced_entries, start=2):
            ws_unplaced.cell(row=i, column=1, value=name)
            ws_unplaced.cell(row=i, column=2, value=addr)
            ws_unplaced.cell(row=i, column=3, value=typ)
            ws_unplaced.cell(row=i, column=4, value=val)
            ws_unplaced.cell(row=i, column=5, value=reason)

    wb_report.save(REPORT_PATH)

    print(f"Processing complete. Updated file saved to: {output_carnet_path}")
    print(f"Report saved to: {REPORT_PATH}")
    if unplaced_entries:
        print(f"Broj nepremapiranih unosa (vrijednost != 0): {len(unplaced_entries)}")

if __name__ == "__main__":
    main()