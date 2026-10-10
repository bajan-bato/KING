from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


IN_DIR = Path("in")
OUT_DIR = Path("out_unpacked")

VERBOSE = True


def _has_visible_border(tbl):
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        return False

    explicit_all_none = False
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        any_visible = False
        for border in tblBorders:
            val = border.get(qn("w:val"))
            if val and val not in ("none", "nil"):
                any_visible = True
                break
        if any_visible:
            return True
        explicit_all_none = True

    tblStyle = tblPr.find(qn("w:tblStyle"))
    if tblStyle is not None:
        style_val = (tblStyle.get(qn("w:val")) or "").lower()
        if any(k in style_val for k in ("grid", "bordered", "listtable",
                                        "lightshading", "lightgrid", "medium")):
            if not explicit_all_none:
                return True

    return False


def _is_single_column(tbl):
    rows = tbl.findall(qn("w:tr"))
    if not rows:
        return False
    for tr in rows:
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) > 1:
            return False
        for tc in tcs:
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                continue
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None:
                try:
                    if int(gs.get(qn("w:val")) or "1") > 1:
                        return False
                except ValueError:
                    pass
    return True


def _has_section_break_inside(tbl):
    for p in tbl.iter(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            return True
    return False


def _qualifies(tbl):
    if _has_visible_border(tbl):
        return False
    if not _is_single_column(tbl):
        return False
    if _has_section_break_inside(tbl):
        return False
    return True


def _extract_children(tbl):
    result = []
    for tr in tbl.findall(qn("w:tr")):
        for tc in tr.findall(qn("w:tc")):
            for child in list(tc):
                if child.tag in (qn("w:p"), qn("w:tbl")):
                    result.append(child)
    return result


def _describe(tbl):
    rows = tbl.findall(qn("w:tr"))
    cols = [len(tr.findall(qn("w:tc"))) for tr in rows]
    return f"rows={len(rows)} cols_per_row={cols}"


def unpack_layout_tables(doc):
    body = doc.element.body
    total_unpacked = 0
    total_kept = 0

    for _ in range(100):
        unpacked_this_round = 0
        for tbl in list(body.findall(qn("w:tbl"))):
            if _qualifies(tbl):
                children = _extract_children(tbl)
                for el in children:
                    tbl.addprevious(el)
                body.remove(tbl)
                unpacked_this_round += 1
                total_unpacked += 1
                if VERBOSE:
                    print(f"    raspakirano: {_describe(tbl)} ({len(children)} blokova)")
            else:
                total_kept += 1
                if VERBOSE:
                    reasons = []
                    if _has_visible_border(tbl):
                        reasons.append("border")
                    if not _is_single_column(tbl):
                        reasons.append("multi-column")
                    if _has_section_break_inside(tbl):
                        reasons.append("sectPr")
                    print(f"    zadržano: {_describe(tbl)} ({', '.join(reasons)})")
        if unpacked_this_round == 0:
            break

    return total_unpacked, total_kept


def process_file(path_in, path_out):
    doc = Document(str(path_in))
    print(f"  Raspakiravanje tablica...")
    unpacked, kept = unpack_layout_tables(doc)
    print(f"  Ukupno: {unpacked} raspakirano, {kept} zadržano")
    doc.save(str(path_out))


def main():
    OUT_DIR.mkdir(exist_ok=True)
    files = sorted(f for f in IN_DIR.glob("*.docx") if not f.name.startswith("~$"))
    if not files:
        print(f"Nema .docx datoteka u {IN_DIR}/")
        return
    for f in files:
        print(f"Obrađujem: {f.name}")
        try:
            process_file(f, OUT_DIR / f.name)
            print(f"  OK -> {OUT_DIR / f.name}")
        except Exception as e:
            print(f"  GREŠKA: {e}")
            import traceback
            traceback.print_exc()


if __name__ == "__main__":
    main()