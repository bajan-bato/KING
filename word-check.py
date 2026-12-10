from pathlib import Path
import re
from collections import defaultdict
import bisect
import time

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl import Workbook


OUT_DIR = Path("out")
REPORT_PATH = OUT_DIR / "report.xlsx"

ACRONYMS_HEADING = "Acronyms"
TABLES_AND_FIGURES_HEADING = "tables and figures"

TABLE_CAPTION_RE = re.compile(r"\b(?:Table|Tablica)\s*(\d+)", re.IGNORECASE)
FIGURE_CAPTION_RE = re.compile(r"\b(?:Figure|Fig\.?|Slika)\s*(\d+)", re.IGNORECASE)
UPPER_RE = re.compile(r"\b[A-Z]{2,}\b")

SKIP_WORDS = {"OK", "ID"}

# Mora odgovarati docx-format.py (CAPTION_SEPARATOR / CAPTION_MISSING_TEXT)
CAPTION_SEPARATOR = " - "
CAPTION_MISSING_TEXT = "[NEDOSTAJE OPIS]"
CAPTION_LABEL_RE = re.compile(r"^\s*(Table|Tablica|Figure|Fig\.?|Slika)\s*(\d+)(.*)$", re.IGNORECASE | re.S)


# =============================================================
# python-docx helpers
# =============================================================
def is_heading(p):
    s = p.style
    return s is not None and s.name is not None and s.name.startswith(("Heading", "Naslov", "Title"))


def heading_level(p):
    s = p.style
    if s is None or s.name is None:
        return None
    m = re.search(r"(\d+)", s.name)
    return int(m.group(1)) if m else None


def iterate_body(doc):
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            yield ("p", Paragraph(el, doc), el)
        elif el.tag == qn("w:tbl"):
            yield ("tbl", Table(el, doc), el)


def el_text(el):
    """Sav tekst elementa, i iz polja koja Word spremi kao w:fldSimple (python-docx .text ih preskace)."""
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def has_seq_field(el):
    if any("SEQ" in (i.text or "") for i in el.iter(qn("w:instrText"))):
        return True
    return any("SEQ" in (f.get(qn("w:instr")) or "") for f in el.iter(qn("w:fldSimple")))


def has_image_el(el):
    return bool(el.findall(".//" + qn("w:drawing"))) or bool(el.findall(".//" + qn("w:pict")))


def table_column_count(tbl_el):
    grid = tbl_el.find(qn("w:tblGrid"))
    if grid is None:
        return 0
    return len(grid.findall(qn("w:gridCol")))


def one_diff(a, b):
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) == 1
    if len(a) > len(b):
        a, b = b, a
    i = j = 0
    diffs = 0
    while i < len(a) and j < len(b):
        if a[i] != b[j]:
            diffs += 1
            if diffs > 1:
                return False
            j += 1
        else:
            i += 1
            j += 1
    return True


def find_one_diff(w, candidates):
    for c in sorted(candidates):
        if c == w:
            continue
        if one_diff(w, c):
            return c
    return ""


def find_acronyms_table(doc):
    elements = list(iterate_body(doc))
    found_heading = False
    for i, (kind, item, el) in enumerate(elements):
        if kind == "p":
            if not found_heading and is_heading(item) and ACRONYMS_HEADING.lower() in (item.text or "").lower():
                found_heading = True
            continue
        if kind == "tbl" and found_heading:
            if len(item.columns) == 2:
                return item, i, elements
    return None, -1, elements


def extract_acronyms(table):
    terms = set()
    if not table.rows:
        return terms
    first_row_text = " ".join(c.text.lower() for c in table.rows[0].cells)
    skip_first = any(k in first_row_text for k in ("term", "abbrev", "explanation", "kratica"))
    for row_idx, row in enumerate(table.rows):
        if skip_first and row_idx == 0:
            continue
        if not row.cells:
            continue
        text = row.cells[0].text.strip()
        if not text:
            continue
        m = re.match(r"^([A-Za-z][A-Za-z0-9]*)\b", text)
        if m:
            terms.add(m.group(1))
    return terms


def find_nearby_caption(elements, idx, pattern, max_offset=5):
    kind, item, el = elements[idx]
    if kind == "p":
        text = el_text(el)
        m = pattern.search(text)
        if m:
            return text.strip(), int(m.group(1))

    for offset in range(1, max_offset + 1):
        for sign in (1, -1):
            j = idx + sign * offset
            if not (0 <= j < len(elements)):
                continue
            kind, item, el = elements[j]
            if kind == "p":
                text = el_text(el)
                m = pattern.search(text)
                if m:
                    return text.strip(), int(m.group(1))
            elif kind == "tbl":
                for row in item.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            text = el_text(p._element)
                            m = pattern.search(text)
                            if m:
                                return text.strip(), int(m.group(1))
    return None, None


def caption_problem(text):
    """Za tekst opisa ('Table 70 - ...') vrati (oznaka, greska) ili None ako je opis u redu."""
    m = CAPTION_LABEL_RE.match(text or "")
    if not m:
        return None
    label = f"{m.group(1).capitalize()} {m.group(2)}"
    tail = m.group(3).rstrip()
    if CAPTION_MISSING_TEXT and CAPTION_MISSING_TEXT in tail:
        return label, "Prazan opis (označeno " + CAPTION_MISSING_TEXT + ")"
    if not tail.strip(" :-.–—"):
        return label, "Prazan opis"
    if CAPTION_SEPARATOR and not tail.startswith(CAPTION_SEPARATOR):
        return label, f"Separator nije '{CAPTION_SEPARATOR.strip()}'"
    return None


def collect_caption_problems(doc):
    """Opisi (paragrafi sa SEQ poljem) koji su prazni / oznaceni / s krivim separatorom."""
    out = []
    for el in doc.element.body.iter(qn("w:p")):
        if not has_seq_field(el):
            continue
        text = el_text(el)
        if "\t" in text:
            continue
        prob = caption_problem(text)
        if prob:
            out.append(prob)
    return out


def caption_pages(wdoc):
    """{'Table 70': stranica} preko SEQ polja u Wordu."""
    pages = {}
    try:
        for f in wdoc.Fields:
            if f.Type != 12:      # wdFieldSequence
                continue
            par = f.Result.Paragraphs(1)
            m = CAPTION_LABEL_RE.match(par.Range.Text or "")
            if m:
                pages.setdefault(f"{m.group(1).capitalize()} {m.group(2)}", par.Range.Information(3))
    except Exception as e:
        print(f"    (stranice opisa: {e})", flush=True)
    return pages


def collect_tandf_entries(elements):
    entries = set()
    in_section = False
    section_level = None
    for kind, item, el in elements:
        if kind == "p":
            if is_heading(item):
                level = heading_level(item)
                if not in_section and any(
                    k in (item.text or "").lower()
                    for k in ("tables and figures", "tables & figures", "list of tables", "tables", "tablice", "popis tablica")
                ):
                    in_section = True
                    section_level = level
                    continue
                elif in_section and level is not None and section_level is not None and level <= section_level:
                    in_section = False
                    continue
            if in_section:
                text = el_text(el)
                for m in TABLE_CAPTION_RE.finditer(text):
                    entries.add(("table", int(m.group(1))))
                for m in FIGURE_CAPTION_RE.finditer(text):
                    entries.add(("figure", int(m.group(1))))
        elif kind == "tbl":
            if in_section:
                for row in item.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            text = el_text(p._element)
                            for m in TABLE_CAPTION_RE.finditer(text):
                                entries.add(("table", int(m.group(1))))
                            for m in FIGURE_CAPTION_RE.finditer(text):
                                entries.add(("figure", int(m.group(1))))
    return entries


# =============================================================
# Word COM helpers
# =============================================================
def open_word():
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        print("  win32com nije instaliran", flush=True)
        return None, None
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = False
    word.ScreenUpdating = False
    return word, pythoncom


def close_word(word, pythoncom):
    if word is not None:
        try:
            word.Quit()
        except Exception:
            pass
    if pythoncom is not None:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def dump_pages(wdoc):
    try:
        total = int(wdoc.ComputeStatistics(2))
    except Exception:
        return [], []

    if total <= 0:
        return [], []

    starts = []
    for p in range(1, total + 1):
        try:
            rng = wdoc.GoTo(1, 1, p)
            starts.append(rng.Start)
        except Exception:
            starts.append(None)

    content_end = wdoc.Content.End
    texts = []
    for i in range(len(starts)):
        s = starts[i]
        if s is None:
            texts.append("")
            continue
        e = starts[i + 1] if (i + 1 < len(starts) and starts[i + 1] is not None) else content_end
        try:
            rng = wdoc.Range(s, e)
            texts.append(rng.Text or "")
        except Exception:
            texts.append("")

    return starts, texts


def find_page_by_pos(starts, pos):
    return bisect.bisect_right(starts, pos)


def norm_text(t):
    return " ".join(t.split())


# =============================================================
# Analysis
# =============================================================
def analyze_docx(path, word):
    doc = Document(str(path))
    acr_table, acr_idx, elements = find_acronyms_table(doc)
    acronyms_set = extract_acronyms(acr_table) if acr_table is not None else set()
    max_len = max((len(a) for a in acronyms_set), default=10)

    tandf_entries = collect_tandf_entries(elements)

    table_issues = []
    figure_issues = []

    table_counter = 0
    figure_counter = 0

    for idx, (kind, item, el) in enumerate(elements):
        if kind == "tbl":
            n_cols = table_column_count(el)
            if n_cols <= 1:
                continue
            my_idx = table_counter
            table_counter += 1
            if acr_idx >= 0 and idx <= acr_idx:
                continue
            cell_text = "".join(c.text for row in item.rows for c in row.cells).strip()
            if not cell_text:
                continue
            caption_text, caption_num = find_nearby_caption(elements, idx, TABLE_CAPTION_RE)
            if caption_text is None:
                table_issues.append((my_idx, "Nema opisa"))
            elif ("table", caption_num) not in tandf_entries:
                table_issues.append((my_idx, "Nije u Tables and figures"))
        elif kind == "p":
            if not has_image_el(el):
                continue
            my_idx = figure_counter
            figure_counter += 1
            if acr_idx >= 0 and idx <= acr_idx:
                continue
            caption_text, caption_num = find_nearby_caption(elements, idx, FIGURE_CAPTION_RE)
            if caption_text is None:
                figure_issues.append((my_idx, "Nema opisa"))
            elif ("figure", caption_num) not in tandf_entries:
                figure_issues.append((my_idx, "Nije u Tables and figures"))

    caption_issues = collect_caption_problems(doc)
    caption_page = {}

    starts = []
    page_texts = []
    table_page_by_idx = {}
    figure_page_by_idx = {}

    if word is not None:
        try:
            t0 = time.time()
            wdoc = word.Documents.Open(str(path.resolve()), ReadOnly=True)
            try:
                wdoc.Repaginate()
            except Exception:
                pass
            print(f"    open+repaginate: {time.time()-t0:.1f}s", flush=True)

            t1 = time.time()
            starts, page_texts = dump_pages(wdoc)
            print(f"    dump {len(page_texts)} stranica: {time.time()-t1:.1f}s", flush=True)

            t2 = time.time()
            try:
                n_tbl = wdoc.Tables.Count
            except Exception:
                n_tbl = 0
            top_level_idx = 0
            skipped_nested = 0
            skipped_1col = 0
            for ti in range(1, n_tbl + 1):
                try:
                    t = wdoc.Tables(ti)
                    nesting = 1
                    try:
                        nesting = t.NestingLevel
                    except Exception:
                        pass
                    if nesting > 1:
                        skipped_nested += 1
                        continue
                    try:
                        ncols = t.Columns.Count
                    except Exception:
                        ncols = 0
                    if ncols <= 1:
                        skipped_1col += 1
                        continue
                    pos = t.Range.Start
                    table_page_by_idx[top_level_idx] = find_page_by_pos(starts, pos)
                    top_level_idx += 1
                except Exception:
                    pass
            print(f"    tablice: {top_level_idx} obrađeno, {skipped_nested} nested, {skipped_1col} 1-col: {time.time()-t2:.1f}s", flush=True)

            t3 = time.time()
            try:
                n_sh = wdoc.InlineShapes.Count
            except Exception:
                n_sh = 0
            for si in range(1, n_sh + 1):
                try:
                    pos = wdoc.InlineShapes(si).Range.Start
                    figure_page_by_idx[si - 1] = find_page_by_pos(starts, pos)
                except Exception:
                    pass
            print(f"    slike ({n_sh}): {time.time()-t3:.1f}s", flush=True)

            if caption_issues:
                caption_page = caption_pages(wdoc)

            wdoc.Close(False)
        except Exception as e:
            print(f"  Word greska: {e}", flush=True)

    acr_page = None
    for p, txt in enumerate(page_texts):
        n = norm_text(txt)
        if "Term/Abbreviation" in n or "Term / Abbreviation" in n:
            acr_page = p
            break
    if acr_page is None:
        for p, txt in enumerate(page_texts):
            n = norm_text(txt)
            if "ACRONYMS" in n.upper() and "Explanation" in n:
                acr_page = p
                break

    known_pages = defaultdict(set)
    unknown_pages = defaultdict(set)

    start_page = (acr_page + 1) if acr_page is not None else 0

    for p in range(start_page, len(page_texts)):
        txt = page_texts[p]
        page_num = p + 1
        for m in UPPER_RE.finditer(txt):
            w = m.group()
            if w in acronyms_set:
                known_pages[w].add(page_num)
            else:
                if len(w) > max_len:
                    continue
                if w in SKIP_WORDS:
                    continue
                unknown_pages[w].add(page_num)

    for acr in acronyms_set:
        if re.match(r"^[A-Z]{2,}$", acr):
            continue
        pat = re.compile(r"(?<![A-Za-z0-9])" + re.escape(acr) + r"(?![A-Za-z0-9])")
        for p in range(start_page, len(page_texts)):
            if pat.search(page_texts[p]):
                known_pages[acr].add(p + 1)

    known_rows = []
    for acr in sorted(acronyms_set):
        pages_list = sorted(known_pages.get(acr, set()))
        pages_str = ", ".join(str(p) for p in pages_list)
        known_rows.append((acr, pages_str))

    unknown_rows = []
    for acr in sorted(unknown_pages.keys()):
        pages_list = sorted(unknown_pages[acr])
        pages_str = ", ".join(str(p) for p in pages_list)
        closest = find_one_diff(acr, acronyms_set)
        unknown_rows.append((acr, closest, pages_str))

    ft_rows = []
    for widx, err in table_issues:
        pg = table_page_by_idx.get(widx, "?")
        ft_rows.append(("Tablica", err, str(pg)))
    for widx, err in figure_issues:
        pg = figure_page_by_idx.get(widx, "?")
        ft_rows.append(("Figura", err, str(pg)))
    for label, err in caption_issues:
        kind = "Tablica" if label.lower().startswith(("table", "tablica")) else "Figura"
        ft_rows.append((kind, f"{label}: {err}", str(caption_page.get(label, "?"))))

    return known_rows, unknown_rows, ft_rows


# =============================================================
# Excel styling
# =============================================================
def _style_sheet(ws):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.table import Table as XLTable, TableStyleInfo
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill(fill_type="solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            if cell.value is not None:
                for line in str(cell.value).split("\n"):
                    max_len = max(max_len, len(line))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = border
            if cell.row > 1:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    try:
        ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        safe_name = "".join(ch for ch in ws.title if ch.isalnum() or ch == "_") or "Sheet"
        tab = XLTable(displayName=f"T_{safe_name}", ref=ref)
        style = TableStyleInfo(
            name="TableStyleLight9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        tab.tableStyleInfo = style
        ws.add_table(tab)
    except Exception as e:
        print(f"    (Table style na {ws.title}: {e})", flush=True)

    ws.freeze_panes = "A2"


# =============================================================
# Main
# =============================================================
def main():
    files = sorted(f for f in OUT_DIR.glob("*.docx") if not f.name.startswith("~$"))
    if not files:
        print("Nema .docx u out/", flush=True)
        return

    multi = len(files) > 1

    wb = Workbook()
    ws_unk = wb.active
    ws_unk.title = "Nepoznate kratice"
    ws_kno = wb.create_sheet("Kratice")
    ws_cap = wb.create_sheet("Figure i tablice")

    if multi:
        ws_unk.append(["Datoteka", "Nepoznata", "Slična postojeća", "Stranica"])
        ws_kno.append(["Datoteka", "Kratica", "Pojave"])
        ws_cap.append(["Datoteka", "Tip", "Greška", "Stranica"])
    else:
        ws_unk.append(["Nepoznata", "Slična postojeća", "Stranica"])
        ws_kno.append(["Kratica", "Pojave"])
        ws_cap.append(["Tip", "Greška", "Stranica"])

    word, pythoncom = open_word()

    try:
        for f in files:
            print(f"Obrađujem: {f.name}", flush=True)
            try:
                known_rows, unknown_rows, ft_rows = analyze_docx(f, word)
            except Exception as e:
                print(f"  GREŠKA: {e}", flush=True)
                import traceback
                traceback.print_exc()
                continue

            for r in unknown_rows:
                ws_unk.append(([f.name] if multi else []) + list(r))
            for r in known_rows:
                ws_kno.append(([f.name] if multi else []) + list(r))
            for r in ft_rows:
                ws_cap.append(([f.name] if multi else []) + list(r))

            print(f"  gotovo ({len(known_rows)} kratica, {len(unknown_rows)} nepoznatih, {len(ft_rows)} greški)", flush=True)
    finally:
        close_word(word, pythoncom)

    _style_sheet(ws_unk)
    _style_sheet(ws_kno)
    _style_sheet(ws_cap)

    wb.save(str(REPORT_PATH))
    print(f"Report spremljen: {REPORT_PATH}", flush=True)


if __name__ == "__main__":
    main()