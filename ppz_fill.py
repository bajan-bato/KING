#!/usr/bin/env python3
"""
PPZ mora biti upisan u SVE retke jedne liste (isti EL + ID), ne samo u prvi.

1) --set: upise zadani PPZ u sve retke navedenih lista (ako redak vec ima DRUGI PPZ -> sukob, ne dira se)
2) za svaku listu koja vec ima tocno jednu PPZ vrijednost, ta se vrijednost upise i u njezine prazne retke
3) liste s vise razlicitih PPZ-ova se prijave (ne diraju se)

  python ppz_fill.py <ulaz.xlsx> <izlaz.xlsx> [--set 6 <popis.txt>]
     popis.txt: po jedna lista u retku, npr. "G1 ELO 823-4660" ili ime PDF-a
"""
import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook


def key_of(group, el, id_):
    el = str(el or "").strip().lower()
    id_ = str(id_ or "").strip()
    id_ = id_[:-2] if id_.endswith(".0") else id_
    return (group, el, id_) if el and id_ else None


def parse_list_name(s):
    m = re.search(r"G\s*([12])\s+EL[OU]\s+([0-9]+[a-z]?)\s*-\s*([0-9]+)", s, re.IGNORECASE)
    return (int(m.group(1)), m.group(2).lower(), m.group(3)) if m else None


def find_header(ws):
    for r in range(1, 8):
        vals = [str(c.value).strip() if c.value is not None else "" for c in ws[r]]
        if "PPZ" in vals and "ID" in vals and ("ELO" in vals or "ELU" in vals):
            el = "ELO" if "ELO" in vals else "ELU"
            return r, vals.index("PPZ") + 1, vals.index(el) + 1, vals.index("ID") + 1
    return None


def main():
    src, dst = sys.argv[1], sys.argv[2]
    set_value, set_keys = None, set()
    if "--set" in sys.argv:
        i = sys.argv.index("--set")
        set_value = int(sys.argv[i + 1])
        for line in Path(sys.argv[i + 2]).read_text(encoding="utf-8").splitlines():
            k = parse_list_name(line)
            if k:
                set_keys.add(k)

    wb = load_workbook(src)
    changes, conflicts, not_found = [], [], set(set_keys)
    for ws in wb.worksheets:
        h = find_header(ws)
        m = re.match(r"G([12])", ws.title)
        if not h or not m:
            continue
        group = int(m.group(1))
        hr, c_ppz, c_el, c_id = h
        rows = defaultdict(list)
        for r in range(hr + 1, ws.max_row + 1):
            for el in re.split(r"[\r\n]+", str(ws.cell(r, c_el).value or "")):
                k = key_of(group, el, ws.cell(r, c_id).value)
                if k:
                    rows[k].append(r)

        def val(r):
            v = ws.cell(r, c_ppz).value
            return "" if v is None or str(v).strip() == "" else str(v).strip().removesuffix(".0")

        for k, rs in rows.items():
            if k in set_keys:
                not_found.discard(k)
                others = {val(r) for r in rs if val(r) and val(r) != str(set_value)}
                if others:
                    conflicts.append((ws.title, k, f"vec ima PPZ {sorted(others)}, nije upisan {set_value}", rs))
                    continue
                for r in rs:
                    if val(r) != str(set_value):
                        ws.cell(r, c_ppz).value = set_value
                        changes.append((ws.title, r, k, "", set_value, "upisano"))
            vals = {val(r) for r in rs if val(r)}
            if len(vals) == 1:
                v = vals.pop()
                for r in rs:
                    if not val(r):
                        ws.cell(r, c_ppz).value = int(v) if v.isdigit() else v
                        changes.append((ws.title, r, k, "", v, "nadopunjeno"))
            elif len(vals) > 1:
                conflicts.append((ws.title, k, f"razliciti PPZ u retcima: {sorted(vals)}", rs))

    wb.save(dst)
    by = defaultdict(int)
    for c in changes:
        by[(c[0], c[5], str(c[4]))] += 1
    print(f"{src} -> {dst}")
    for k, n in sorted(by.items()):
        print(f"  {k[0]}: {k[1]} PPZ {k[2]} u {n} redaka")
    print(f"  ukupno promijenjenih celija: {len(changes)}")
    for c in conflicts:
        print(f"  SUKOB {c[0]} G{c[1][0]} {c[1][1]}-{c[1][2]}: {c[2]} (redci {c[3]})")
    for k in sorted(not_found):
        print(f"  NIJE NADENO U TABLICI: G{k[0]} {k[1]}-{k[2]}")


if __name__ == "__main__":
    main()
