#!/usr/bin/env python3
from pathlib import Path
import re
from docx import Document


IN_DIR = Path("in")


def normalize(value):
    if value is None:
        return ""
    text = str(value).strip()
    text = text.replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    return re.sub(r"\s+", " ", text).strip()


def collect_serials(doc):
    serials = []
    for table in doc.tables:
        if not table.rows:
            continue
        header = table.rows[0]
        col = None
        for idx, cell in enumerate(header.cells):
            t = normalize(cell.text).casefold()
            if "serijski" in t or "serial" in t:
                col = idx
                break
        if col is None:
            continue
        for row in table.rows[1:]:
            if col < len(row.cells):
                s = normalize(row.cells[col].text)
                if s:
                    serials.append(s)
    return serials


def main():
    files = sorted(p for p in IN_DIR.glob("*.docx") if not p.name.startswith("~$"))
    all_serials = []
    for f in files:
        try:
            all_serials.extend(collect_serials(Document(f)))
        except Exception as e:
            print(f"GREŠKA ({f.name}): {e}")

    nums = sorted({int(s) for s in all_serials if s.isdigit()})

    # 1000-te: 1000-1999 (4-znamenkasti)
    t1000 = [n for n in nums if 1000 <= n <= 1999]
    # 10000-te: 10000-19999 (5-znamenkasti)
    t10000 = [n for n in nums if 10000 <= n <= 19999]

    print(f"Zadnji 1000-ti:  {max(t1000) if t1000 else '-'}")
    print(f"Zadnji 10000-ti: {max(t10000) if t10000 else '-'}")


if __name__ == "__main__":
    main()