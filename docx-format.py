from pathlib import Path
import copy
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# ============================================================
# CONFIG
# ============================================================
MARGIN_LEFT = 1.27
MARGIN_RIGHT = 1.27
MARGIN_TOP = None
MARGIN_BOTTOM = None

SKIP_PAGES = 1

TEXT_INDENT = 1.27

FIRST_BULLET_INDENT = 1
BULLET_LEVEL_INDENT = 0.75
BULLET_TEXT_OFFSET = 0.75

FIRST_LINE_INDENT = None
HEADER_LEFT_DISTANCE = None

NESTED_BULLET_EXTRA_INDENT = 0.75
DEBUG_LISTS = False

INHERIT_LIST_LEVEL = False

IMAGE_ALIGNMENT = "center"
IMAGE_EDGE_DISTANCE = None
IMAGE_WIDTH_CM = 16            # = TABLE_WIDTH_CM -> slike i tablice iste sirine
IMAGE_HEIGHT_CM = None
IMAGE_MAX_HEIGHT_CM = 14       # visoke slike se smanje da stanu na stranicu (tada su uze)
IMAGE_KEEP_ASPECT_RATIO = True
IMAGE_BORDER = True
IMAGE_BORDER_WIDTH_PT = 1.0
IMAGE_BORDER_COLOR = "000000"

TABLE_ALIGNMENT = "center"
TABLE_EDGE_DISTANCE = None
SHRINK_WIDE_TABLES = True
TABLE_WIDTH_CM = 16
CAPTION_GAP_PT = 0             # razmak tablica/slika -> opis (LLD: bez razmaka)
CAPTION_BOLD = False           # True/False: cijeli opis (Table N: ...) podebljan ili ne; None = ne diraj
NORMALIZE_CAPTIONS = True      # "Table 4:Text" / "Table 48:  Text" -> "Table 4: Text"
KEEP_CAPTION_WITH_OBJECT = True  # keepNext: slika/zadnji red tablice ostaje na istoj stranici kao opis
UPDATE_FIELDS_ON_OPEN = True   # Word pri otvaranju ponudi azuriranje sadrzaja i popisa tablica/slika
ENSURE_IMAGE_CAPTION_SAME_PAGE = False  # stari COM nacin (spor); zamijenjen s KEEP_CAPTION_WITH_OBJECT
TABLE_CELL_ALIGNMENT = "left"  # tekst u celijama (centrirane celije ostaju centrirane); None = ne diraj
TABLE_CELL_SPACING_BEFORE = 2  # isti razmak u svim celijama (pt); None = ne diraj
TABLE_CELL_SPACING_AFTER = 2
HEADING_NUMBER_POS_CM = 1.5    # broj naslova (1., 6.1., 6.1.1.) od lijeve margine
HEADING_TEXT_POS_CM = 3.0      # tekst naslova od lijeve margine - isto za sve razine
DEFAULT_FONT_SIZE_PT = 11    # zadana velicina dokumenta (opisi, celije tablica bez stila...)
NORMALIZE_FONT_SIZES = True    # makni rucno zadane velicine u tekstu i tablicama (npr. 10 pt kopirano s weba)
SYMBOL_FONTS = ("symbol", "wingdings", "webdings", "courier new")  # fontovi koje ne mijenjamo (bulleti)
FONT_NAME = "CorpoS"
FONT_SIZE = None

HEADING_FONT_SIZE = None
LINE_SPACING = None

PARAGRAPH_SPACING_BEFORE = 1.5
PARAGRAPH_SPACING_AFTER = 1.5

HEADING_SPACING_BEFORE = 12
HEADING_SPACING_AFTER = 8

TABLE_SPACING_BEFORE = 16
TABLE_SPACING_AFTER = 16

IMAGE_SPACING_BEFORE = 12
IMAGE_SPACING_AFTER = 16

TEXT_ALIGNMENT = "justify"
HEADING_ALIGNMENT = "left"

IN_DIR = Path("in")
OUT_DIR = Path("out")
CAPTION_RE = re.compile(r"^(?:Figure|Fig\.?|Table)\s+\d+", re.IGNORECASE)
CAPTION_SEPARATOR = " - "      # STANDARD za sve dokumente (najcesci u LLD-u); "auto" = najcesci u dokumentu
CAPTION_MISSING_TEXT = "[NEDOSTAJE OPIS]"  # upise se u opis bez teksta (npr. 'Table 70 -'); word-check.py ga prijavi
CAPTION_MISSING_HIGHLIGHT = "yellow"      # oznaci tekst u Wordu; None = bez oznake
CAPTION_ONLY_RE = re.compile(r"^(?:Figure|Fig\.?|Slika)\s*\d+", re.IGNORECASE)

EMU_PER_TWIP = 635


# ============================================================
# OSNOVNI HELPERS
# ============================================================
def _align(name):
    return {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}.get(name)


def _has_page_break_before(p_el):
    pPr = p_el.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None


def _has_any_section_break(p_el):
    if p_el.tag != qn("w:p"):
        return False
    pPr = p_el.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:sectPr")) is not None


def _inline_page_breaks(p_el):
    return sum(1 for br in p_el.iter(qn("w:br")) if br.get(qn("w:type")) == "page")


def _has_image(p):
    return any(r._element.findall(".//" + qn("w:drawing")) or r._element.findall(".//" + qn("w:pict"))
               for r in p.runs)


def _is_caption_el(p_el, text=None):
    """Opis = tekst 'Table/Figure N...' I SEQ polje (broj). Recenice poput 'Figure 1 shows ...'
    (s REF poljem ili obicnim tekstom) nisu opisi."""
    if p_el is None or p_el.tag != qn("w:p"):
        return False
    if text is None:
        text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
    if not (text and CAPTION_RE.match(text)):
        return False
    if any("SEQ" in (i.text or "") for i in p_el.iter(qn("w:instrText"))):
        return True
    # Word nakon azuriranja polja sprema broj kao <w:fldSimple w:instr=" SEQ Table ...">
    return any("SEQ" in (f.get(qn("w:instr")) or "") for f in p_el.iter(qn("w:fldSimple")))


def _is_heading_style_id(style_id):
    if not style_id:
        return False
    s = style_id.lower().replace(" ", "")
    return s.startswith(("heading", "naslov", "title", "podnaslov"))


def _is_heading(p):
    style = p.style
    if style is None:
        return False
    name = getattr(style, "name", None)
    if name and name.startswith(("Heading", "Naslov", "Title")):
        return True
    try:
        return _is_heading_style_id(style.style_id or "")
    except Exception:
        return False


def _is_toc_paragraph(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return False
    pStyle = pPr.find(qn("w:pStyle"))
    if pStyle is not None:
        sv = (pStyle.get(qn("w:val")) or "").lower()
        if "toc" in sv or "tableoffigures" in sv or "tableoftables" in sv:
            return True
    tabs = pPr.find(qn("w:tabs"))
    if tabs is not None and any(tab.get(qn("w:leader")) for tab in tabs.findall(qn("w:tab"))):
        return True
    return False


def _list_info(p):
    pPr = p._element.find(qn("w:pPr"))
    if pPr is not None:
        numPr = pPr.find(qn("w:numPr"))
        if numPr is not None:
            ilvl = numPr.find(qn("w:ilvl"))
            return int(ilvl.get(qn("w:val"))) if ilvl is not None else 0
    style = p.style
    if style is not None and style.name:
        n = style.name
        if n.startswith("List") or "Bullet" in n or "Number" in n or n.startswith("Popis"):
            return 0
    return None


def _bullet_indent(level, extra_cm=0):
    if None in (FIRST_BULLET_INDENT, BULLET_LEVEL_INDENT):
        return None
    return Cm((TEXT_INDENT or 0) + FIRST_BULLET_INDENT + level * BULLET_LEVEL_INDENT + (extra_cm or 0))


def _ensure_space(p_el, before=None, after=None):
    if p_el is None or p_el.tag != qn("w:p"):
        return
    pf = Paragraph(p_el, None).paragraph_format
    if before is not None:
        cur = pf.space_before.pt if pf.space_before is not None else 0
        if cur < before:
            pf.space_before = Pt(before)
    if after is not None:
        cur = pf.space_after.pt if pf.space_after is not None else 0
        if cur < after:
            pf.space_after = Pt(after)


def _force_space(p_el, before=None, after=None):
    if p_el is None or p_el.tag != qn("w:p"):
        return
    pf = Paragraph(p_el, None).paragraph_format
    if before is not None:
        pf.space_before = Pt(before)
    if after is not None:
        pf.space_after = Pt(after)


def _zero_ind(p_el):
    """Eksplicitno postavi sve indent atribute na 0 na paragrafu (nadjačava stil)."""
    if p_el is None or p_el.tag != qn("w:p"):
        return
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    for ind_el in pPr.findall(qn("w:ind")):
        pPr.remove(ind_el)
    ind = OxmlElement("w:ind")
    for attr in ("w:left", "w:start", "w:right", "w:end",
                 "w:firstLine", "w:hanging",
                 "w:leftChars", "w:startChars", "w:rightChars", "w:endChars",
                 "w:firstLineChars", "w:hangingChars"):
        ind.set(qn(attr), "0")
    pPr.append(ind)


def _set_left_indent_cm(p_el, cm_val):
    pf = Paragraph(p_el, None).paragraph_format
    pf.left_indent = Cm(cm_val)
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        return
    for attr in ("w:leftChars", "w:startChars", "w:firstLineChars",
                 "w:endChars", "w:rightChars", "w:hangingChars"):
        a = qn(attr)
        if ind.get(a) is not None:
            del ind.attrib[a]


# ============================================================
# FONT
# ============================================================
def _set_rFonts(rPr, name):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), name)
    # theme atributi (npr. minorHAnsi = Calibri) imaju prednost pred w:ascii -> makni ih
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]


def _set_document_defaults(doc):
    """Zadani font/velicina dokumenta i font svih stilova = FONT_NAME, da tekst bez izravnog
    formatiranja (npr. sadrzaj nakon azuriranja, celije tablica, opisi) ne ispadne u Times New Roman."""
    styles = doc.styles.element
    dd = styles.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles.insert(0, dd)
    rpd = dd.find(qn("w:rPrDefault"))
    if rpd is None:
        rpd = OxmlElement("w:rPrDefault")
        dd.insert(0, rpd)
    rPr = rpd.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rpd.append(rPr)
    if FONT_NAME is not None:
        _set_rFonts(rPr, FONT_NAME)
    if DEFAULT_FONT_SIZE_PT is not None:
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), str(int(DEFAULT_FONT_SIZE_PT * 2)))
    if FONT_NAME is None:
        return
    for style in styles.findall(qn("w:style")):
        rFonts = style.find(qn("w:rPr") + "/" + qn("w:rFonts"))
        if rFonts is None:
            continue
        name = (rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or "").lower()
        if name.startswith(SYMBOL_FONTS):
            continue
        _set_rFonts(style.find(qn("w:rPr")), FONT_NAME)


def _normalize_font_sizes(doc):
    """Tekst i celije tablica (bez naslova, sadrzaja i naslovne stranice) dobivaju istu velicinu:
    makne izravno zadane velicine pa vrijedi stil / DEFAULT_FONT_SIZE_PT."""
    if not NORMALIZE_FONT_SIZES or DEFAULT_FONT_SIZE_PT is None:
        return
    started = False
    for p_el in doc.element.body.iter(qn("w:p")):
        p = Paragraph(p_el, doc)
        if not started:
            started = _is_heading(p)
            if not started:
                continue
        if _is_heading(p) or _is_toc_paragraph(p_el):
            continue
        sn = (p.style.name or "") if p.style is not None else ""
        if sn.lower().startswith(("toc", "table of figures", "title")):
            continue
        # izravno postavi DEFAULT_FONT_SIZE_PT (stilovi imaju razlicite velicine: Normal 12, List Paragraph 10...)
        for r_el in p_el.iter(qn("w:r")):
            if r_el.find(qn("w:t")) is None:
                continue
            Run(r_el, p).font.size = Pt(DEFAULT_FONT_SIZE_PT)
            rPr = r_el.find(qn("w:rPr"))
            szcs = rPr.find(qn("w:szCs"))
            if szcs is None:
                szcs = OxmlElement("w:szCs")
                rPr.find(qn("w:sz")).addnext(szcs)
            szcs.set(qn("w:val"), str(int(DEFAULT_FONT_SIZE_PT * 2)))


def _is_symbol_only_run(r_el):
    """Run s posebnim simbolom (w:sym ili font tipa Symbol/Wingdings) - font se ne mijenja.
    Obicna interpunkcija (npr. ': ' u opisu tablice) dobiva isti font kao ostatak teksta."""
    if r_el.find(qn("w:sym")) is not None:
        return True
    rFonts = r_el.find(qn("w:rPr") + "/" + qn("w:rFonts"))
    if rFonts is not None:
        name = (rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi")) or "").lower()
        if name.startswith(SYMBOL_FONTS):
            return True
    return False


def _apply_font_to_runs(root_el):
    if FONT_NAME is None or root_el is None:
        return
    for r_el in root_el.iter(qn("w:r")):
        if _is_symbol_only_run(r_el):
            continue
        rPr = r_el.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r_el.insert(0, rPr)
        _set_rFonts(rPr, FONT_NAME)


def _set_run_font(run, size_pt):
    if FONT_NAME is not None:
        _set_rFonts(run._element.get_or_add_rPr(), FONT_NAME)
    if size_pt is not None:
        run.font.size = Pt(size_pt)


def _apply_font_everywhere(doc):
    if FONT_NAME is None:
        return
    _apply_font_to_runs(doc.element.body)
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                   s.even_page_header, s.even_page_footer):
            if hf is not None:
                try:
                    _apply_font_to_runs(hf._element)
                except Exception:
                    pass
    for attr in ("footnotes_part", "endnotes_part"):
        try:
            part = getattr(doc.part, attr)
        except (AttributeError, KeyError, NotImplementedError):
            continue
        if part is not None:
            try:
                _apply_font_to_runs(part.element)
            except Exception:
                pass


# ============================================================
# SKIP PAGES, MARGINE, HEADER/FOOTER
# ============================================================
def _disable_track_changes(doc):
    settings = doc.settings.element
    for el in settings.findall(qn("w:trackChanges")):
        settings.remove(el)


def _isolate_skip_pages(doc):
    if SKIP_PAGES <= 0:
        return False
    body = doc.element.body
    body_sectPr = body.find(qn("w:sectPr"))
    if body_sectPr is None:
        return False
    original_sectPr = copy.deepcopy(body_sectPr)
    for t in original_sectPr.findall(qn("w:type")):
        original_sectPr.remove(t)
    type_el = OxmlElement("w:type")
    type_el.set(qn("w:val"), "continuous")
    original_sectPr.insert(0, type_el)
    counter = 0
    prev_p = None
    split_done = False
    for el in body:
        if el.tag == qn("w:p"):
            if _has_page_break_before(el) or _has_any_section_break(el):
                counter += 1
            if counter >= SKIP_PAGES and prev_p is not None and not split_done:
                nxt = prev_p.getnext()
                if nxt is not None and nxt.tag == qn("w:tbl"):
                    counter += _inline_page_breaks(el)
                    prev_p = el
                    continue
                pPr = prev_p.find(qn("w:pPr"))
                if pPr is None:
                    pPr = OxmlElement("w:pPr")
                    prev_p.insert(0, pPr)
                existing = pPr.find(qn("w:sectPr"))
                if existing is not None:
                    pPr.remove(existing)
                pPr.append(original_sectPr)
                split_done = True
            counter += _inline_page_breaks(el)
            prev_p = el
    return split_done


def _apply_margins(doc, skip_first=False):
    sections = list(doc.sections)
    if skip_first:
        sections = sections[1:]
    for s in sections:
        if MARGIN_LEFT is not None:
            s.left_margin = Cm(MARGIN_LEFT)
        if MARGIN_RIGHT is not None:
            s.right_margin = Cm(MARGIN_RIGHT)
        if MARGIN_TOP is not None:
            s.top_margin = Cm(MARGIN_TOP)
        if MARGIN_BOTTOM is not None:
            s.bottom_margin = Cm(MARGIN_BOTTOM)


def _fix_header_footer_width(doc):
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                   s.even_page_header, s.even_page_footer):
            if hf is None:
                continue
            for t in hf.tables:
                tblPr = t._element.tblPr
                if tblPr is None:
                    tblPr = OxmlElement("w:tblPr")
                    t._element.insert(0, tblPr)
                tblW = tblPr.find(qn("w:tblW"))
                if tblW is None:
                    tblW = OxmlElement("w:tblW")
                    tblPr.append(tblW)
                tblW.set(qn("w:w"), "5000")
                tblW.set(qn("w:type"), "pct")
                t.autofit = True


def _apply_header_indent(doc):
    if HEADER_LEFT_DISTANCE is None:
        return
    for s in doc.sections:
        for h in (s.header, s.first_page_header, s.even_page_header):
            if h is None:
                continue
            for p in h.paragraphs:
                p.paragraph_format.left_indent = Cm(HEADER_LEFT_DISTANCE)


# ============================================================
# NUMERACIJA
# ============================================================
_num_info_cache = {}


def _get_num_info(doc, num_id, ilvl):
    key = (num_id, ilvl)
    if key in _num_info_cache:
        return _num_info_cache[key]
    result_fmt = None
    result_text = None
    try:
        numbering_el = doc.part.numbering_part.element
    except (KeyError, NotImplementedError, AttributeError):
        _num_info_cache[key] = (None, None)
        return (None, None)
    abstract_id = None
    for num in numbering_el.findall(qn("w:num")):
        if num.get(qn("w:numId")) != str(num_id):
            continue
        for lvl_override in num.findall(qn("w:lvlOverride")):
            if lvl_override.get(qn("w:ilvl")) != str(ilvl):
                continue
            ovr = lvl_override.find(qn("w:lvl"))
            if ovr is not None:
                fmt_el = ovr.find(qn("w:numFmt"))
                if fmt_el is not None and fmt_el.get(qn("w:val")):
                    result_fmt = fmt_el.get(qn("w:val"))
                text_el = ovr.find(qn("w:lvlText"))
                if text_el is not None:
                    result_text = text_el.get(qn("w:val"))
                if result_fmt is not None:
                    break
        if result_fmt is None:
            ref = num.find(qn("w:abstractNumId"))
            if ref is not None:
                abstract_id = ref.get(qn("w:val"))
        break
    if result_fmt is None and abstract_id is not None:
        for abstract_num in numbering_el.findall(qn("w:abstractNum")):
            if abstract_num.get(qn("w:abstractNumId")) != abstract_id:
                continue
            for lvl in abstract_num.findall(qn("w:lvl")):
                if lvl.get(qn("w:ilvl")) != str(ilvl):
                    continue
                fmt_el = lvl.find(qn("w:numFmt"))
                if fmt_el is not None and fmt_el.get(qn("w:val")):
                    result_fmt = fmt_el.get(qn("w:val"))
                text_el = lvl.find(qn("w:lvlText"))
                if text_el is not None:
                    result_text = text_el.get(qn("w:val"))
                break
            break
    _num_info_cache[key] = (result_fmt, result_text)
    return (result_fmt, result_text)


def _get_paragraph_num_info(p):
    pPr = p._element.find(qn("w:pPr"))
    if pPr is None:
        return None, None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None, None
    num_id_el = numPr.find(qn("w:numId"))
    if num_id_el is None:
        return None, None
    try:
        num_id = int(num_id_el.get(qn("w:val")))
    except (TypeError, ValueError):
        return None, None
    ilvl = 0
    ilvl_el = numPr.find(qn("w:ilvl"))
    if ilvl_el is not None:
        try:
            ilvl = int(ilvl_el.get(qn("w:val")))
        except (TypeError, ValueError):
            ilvl = 0
    return num_id, ilvl


def _classify_list_item(doc, p):
    if _list_info(p) is None:
        return False, False
    num_id, ilvl = _get_paragraph_num_info(p)
    if num_id is None:
        style = p.style
        if style is not None and style.name and ("Bullet" in style.name or "Popis" in style.name):
            return False, True
        return False, False
    fmt, lvl_text = _get_num_info(doc, num_id, ilvl)
    if fmt is None or fmt == "none":
        return False, False
    if fmt == "bullet":
        return False, True
    if fmt == "decimal":
        if lvl_text and len(re.findall(r"%\d+", lvl_text)) >= 2:
            return False, True
        return (ilvl == 0), (ilvl != 0)
    return False, True


def _is_heading_numbering(abstract_num):
    for lvl in abstract_num.findall(qn("w:lvl")):
        pStyle = lvl.find(qn("w:pStyle"))
        if pStyle is not None and _is_heading_style_id(pStyle.get(qn("w:val")) or ""):
            return True
    return False


def _fix_numbering_indents(doc):
    try:
        numbering_el = doc.part.numbering_part.element
    except (KeyError, NotImplementedError, AttributeError):
        return
    for abstract_num in numbering_el.findall(qn("w:abstractNum")):
        if _is_heading_numbering(abstract_num):
            continue
        for lvl in abstract_num.findall(qn("w:lvl")):
            ilvl_attr = lvl.get(qn("w:ilvl"))
            ilvl = int(ilvl_attr) if ilvl_attr else 0
            left_cm = (TEXT_INDENT or 0) + (FIRST_BULLET_INDENT or 0) + ilvl * (BULLET_LEVEL_INDENT or 0)
            hanging_cm = BULLET_TEXT_OFFSET or 0
            pPr = lvl.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                rPr = lvl.find(qn("w:rPr"))
                if rPr is not None:
                    rPr.addprevious(pPr)
                else:
                    lvl.append(pPr)
            ind = pPr.find(qn("w:ind"))
            if ind is None:
                ind = OxmlElement("w:ind")
                pPr.append(ind)
            ind.set(qn("w:left"), str(int(Cm(left_cm).twips)))
            ind.set(qn("w:hanging"), str(int(Cm(hanging_cm).twips)))
            if ind.get(qn("w:firstLine")):
                del ind.attrib[qn("w:firstLine")]


# ============================================================
# SLIKE
# ============================================================
def _containing_table_col_count(el):
    p = el.getparent()
    while p is not None:
        if p.tag == qn("w:tbl"):
            grid = p.find(qn("w:tblGrid"))
            if grid is None:
                return 0
            return len(grid.findall(qn("w:gridCol")))
        p = p.getparent()
    return None


def _should_skip_image_resize(drawing):
    cols = _containing_table_col_count(drawing)
    if cols is None:
        return False
    return cols > 1


def _add_image_border(container):
    EMU_PER_PT = 12700
    width_emu = int(IMAGE_BORDER_WIDTH_PT * EMU_PER_PT)
    for pic in container.iter(qn("pic:pic")):
        spPr = pic.find(qn("pic:spPr"))
        if spPr is None:
            continue
        existing_ln = spPr.find(qn("a:ln"))
        if existing_ln is not None:
            spPr.remove(existing_ln)
        ln = OxmlElement("a:ln")
        ln.set("w", str(width_emu))
        ln.set("cap", "flat")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", IMAGE_BORDER_COLOR)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        insert_after = None
        for child in spPr:
            if child.tag in (qn("a:xfrm"), qn("a:prstGeom"), qn("a:custGeom"), qn("a:noFill"),
                             qn("a:solidFill"), qn("a:gradFill"), qn("a:blipFill"),
                             qn("a:pattFill"), qn("a:grpFill")):
                insert_after = child
        if insert_after is not None:
            insert_after.addnext(ln)
        else:
            spPr.append(ln)


def _process_drawing(drawing, emu_per_cm):
    inline = drawing.find(qn("wp:inline"))
    anchor = drawing.find(qn("wp:anchor"))
    container = inline if inline is not None else anchor
    if container is None:
        return
    if not _should_skip_image_resize(drawing):
        extent = container.find(qn("wp:extent"))
        if extent is not None:
            try:
                cx_orig = int(extent.get("cx"))
                cy_orig = int(extent.get("cy"))
            except (TypeError, ValueError):
                cx_orig = cy_orig = 0
            if cx_orig > 0 and cy_orig > 0:
                new_cx = int(IMAGE_WIDTH_CM * emu_per_cm) if IMAGE_WIDTH_CM is not None else None
                new_cy = int(IMAGE_HEIGHT_CM * emu_per_cm) if IMAGE_HEIGHT_CM is not None else None
                if new_cx is not None and new_cy is None:
                    new_cy = int(new_cx * (cy_orig / cx_orig)) if IMAGE_KEEP_ASPECT_RATIO else cy_orig
                elif new_cx is None and new_cy is not None:
                    new_cx = int(new_cy * (cx_orig / cy_orig)) if IMAGE_KEEP_ASPECT_RATIO else cx_orig
                if new_cx is not None and new_cy is not None and IMAGE_MAX_HEIGHT_CM is not None:
                    max_cy = int(IMAGE_MAX_HEIGHT_CM * emu_per_cm)
                    if new_cy > max_cy:
                        new_cx = int(new_cx * max_cy / new_cy)
                        new_cy = max_cy
                if new_cx is not None and new_cy is not None:
                    extent.set("cx", str(new_cx))
                    extent.set("cy", str(new_cy))
                    for xfrm_ext in container.iter(qn("a:ext")):
                        if xfrm_ext.get("cx") is not None and xfrm_ext.get("cy") is not None:
                            xfrm_ext.set("cx", str(new_cx))
                            xfrm_ext.set("cy", str(new_cy))
    if IMAGE_BORDER:
        _add_image_border(container)


def _resize_and_border_images(doc):
    EMU_PER_CM = 360000
    counter = 0
    for p_el in doc.element.body.iter(qn("w:p")):
        if _has_page_break_before(p_el) or _has_any_section_break(p_el):
            counter += 1
        if counter >= SKIP_PAGES:
            for drawing in p_el.iter(qn("w:drawing")):
                _process_drawing(drawing, EMU_PER_CM)
        counter += _inline_page_breaks(p_el)


# ============================================================
# CENTRIRANJE SLIKA I CAPTIONA
# ============================================================
def _center_parent_table_if_callout(p_el):
    tbl = p_el.getparent()
    while tbl is not None and tbl.tag != qn("w:tbl"):
        tbl = tbl.getparent()
    if tbl is None:
        return
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        return
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None and any(
            (b.get(qn("w:val")) and b.get(qn("w:val")) not in ("none", "nil")) for b in tblBorders):
        return
    for el in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(el)
    for el in tblPr.findall(qn("w:jc")):
        tblPr.remove(el)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None:
        tblW.addnext(jc)
    else:
        tblPr.insert(0, jc)


def _force_center_paragraph(p_el, doc=None):
    if doc is not None:
        pPr_check = p_el.find(qn("w:pPr"))
        if pPr_check is not None:
            pStyle = pPr_check.find(qn("w:pStyle"))
            if pStyle is not None and _is_heading_style_id(pStyle.get(qn("w:val")) or ""):
                return
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    for tag in (qn("w:pStyle"), qn("w:numPr"), qn("w:tabs"), qn("w:jc"), qn("w:ind")):
        for el in pPr.findall(tag):
            pPr.remove(el)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    ind = OxmlElement("w:ind")
    for attr in ("w:left", "w:right", "w:start", "w:end", "w:firstLine", "w:leftChars",
                 "w:rightChars", "w:startChars", "w:endChars", "w:firstLineChars"):
        ind.set(qn(attr), "0")
    rPr = pPr.find(qn("w:rPr"))
    if rPr is not None:
        rPr.addprevious(ind)
        ind.addprevious(jc)
    else:
        pPr.append(ind)
        pPr.append(jc)
    _center_parent_table_if_callout(p_el)


def _center_images_and_captions(doc):
    counter = 0
    for p_el in doc.element.body.iter(qn("w:p")):
        if _has_page_break_before(p_el) or _has_any_section_break(p_el):
            counter += 1
        if counter >= SKIP_PAGES:
            if _is_heading(Paragraph(p_el, doc)):
                counter += _inline_page_breaks(p_el)
                continue
            if _is_toc_paragraph(p_el):
                counter += _inline_page_breaks(p_el)
                continue
            has_img = bool(p_el.findall(".//" + qn("w:drawing"))) or bool(p_el.findall(".//" + qn("w:pict")))
            text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
            has_br = bool(p_el.findall(".//" + qn("w:br")))
            is_caption = bool(_is_caption_el(p_el, text) and not has_br)
            if has_img or is_caption:
                _force_center_paragraph(p_el, doc)
        counter += _inline_page_breaks(p_el)


# ============================================================
# FORMATIRANJE PARAGRAFA I TABLICA
# ============================================================
def _format_paragraph(p, inherit_list_level=None, force_alignment=None, extra_indent_cm=0):
    is_heading = _is_heading(p)
    lvl = _list_info(p)
    effective_level = lvl if lvl is not None else inherit_list_level
    has_img = _has_image(p)
    size = HEADING_FONT_SIZE if is_heading else FONT_SIZE
    for run in p.runs:
        if _is_symbol_only_run(run._element):
            continue
        _set_run_font(run, size)
    pf = p.paragraph_format
    if LINE_SPACING is not None:
        pf.line_spacing = LINE_SPACING
    if is_heading:
        if HEADING_SPACING_BEFORE is not None:
            pf.space_before = Pt(HEADING_SPACING_BEFORE)
        elif PARAGRAPH_SPACING_BEFORE is not None:
            pf.space_before = Pt(PARAGRAPH_SPACING_BEFORE)
        if HEADING_SPACING_AFTER is not None:
            pf.space_after = Pt(HEADING_SPACING_AFTER)
        elif PARAGRAPH_SPACING_AFTER is not None:
            pf.space_after = Pt(PARAGRAPH_SPACING_AFTER)
    else:
        if PARAGRAPH_SPACING_BEFORE is not None:
            pf.space_before = Pt(PARAGRAPH_SPACING_BEFORE)
        if PARAGRAPH_SPACING_AFTER is not None:
            pf.space_after = Pt(PARAGRAPH_SPACING_AFTER)

    if force_alignment is not None:
        pf.alignment = _align(force_alignment)
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        pf.first_line_indent = Cm(0)
    elif has_img and IMAGE_ALIGNMENT is not None:
        pf.alignment = _align(IMAGE_ALIGNMENT)
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        if IMAGE_ALIGNMENT == "left" and IMAGE_EDGE_DISTANCE is not None:
            pf.left_indent = Cm(IMAGE_EDGE_DISTANCE)
        elif IMAGE_ALIGNMENT == "right" and IMAGE_EDGE_DISTANCE is not None:
            pf.right_indent = Cm(IMAGE_EDGE_DISTANCE)
    elif is_heading and HEADING_ALIGNMENT is not None:
        pf.alignment = _align(HEADING_ALIGNMENT)
    elif TEXT_ALIGNMENT is not None and not is_heading:
        pf.alignment = _align(TEXT_ALIGNMENT)

    if effective_level is not None and not is_heading:
        base = _bullet_indent(effective_level, extra_cm=extra_indent_cm) or _bullet_indent(0, extra_cm=extra_indent_cm)
        if base is not None:
            _set_left_indent_cm(p._element, base.cm)
        if lvl is not None and BULLET_TEXT_OFFSET is not None:
            pf.first_line_indent = Cm(-BULLET_TEXT_OFFSET)
    elif not is_heading and not has_img and force_alignment is None and not _is_toc_paragraph(p._element):
        if TEXT_INDENT:
            _set_left_indent_cm(p._element, TEXT_INDENT)
        else:
            _zero_ind(p._element)
        if FIRST_LINE_INDENT is not None:
            pf.first_line_indent = Cm(FIRST_LINE_INDENT)


def _format_table(t):
    tblPr = t._element.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        t._element.insert(0, tblPr)
    tblpPr = tblPr.find(qn("w:tblpPr"))
    if tblpPr is not None:
        tblPr.remove(tblpPr)
    if TABLE_ALIGNMENT is not None:
        t.alignment = {"left": WD_TABLE_ALIGNMENT.LEFT, "center": WD_TABLE_ALIGNMENT.CENTER,
                       "right": WD_TABLE_ALIGNMENT.RIGHT}.get(TABLE_ALIGNMENT)
    existing_ind = tblPr.find(qn("w:tblInd"))
    if existing_ind is not None:
        tblPr.remove(existing_ind)
    if TABLE_ALIGNMENT in ("left", "right"):
        distance = TABLE_EDGE_DISTANCE if TABLE_EDGE_DISTANCE is not None else 0
        twips = int(Cm(distance).twips) or 1
        tblInd = OxmlElement("w:tblInd")
        tblInd.set(qn("w:w"), str(twips))
        tblInd.set(qn("w:type"), "dxa")
        inserted = False
        for succ in (qn("w:tblBorders"), qn("w:shd"), qn("w:tblLayout"), qn("w:tblCellMar"), qn("w:tblLook")):
            ref = tblPr.find(succ)
            if ref is not None:
                ref.addprevious(tblInd)
                inserted = True
                break
        if not inserted:
            tblPr.append(tblInd)


def _format_table_cells(doc):
    """Isti razmak i poravnanje teksta u svim celijama tablica (obostrano poravnanje u uskim
    celijama razvlaci rijeci; razmaci su bili 0/0, 0/3, 3/3, 5/5... ovisno o izvoru teksta)."""
    for tbl in doc.element.body.iter(qn("w:tbl")):
        for p_el in tbl.iter(qn("w:p")):
            p = Paragraph(p_el, doc)
            pf = p.paragraph_format
            if TABLE_CELL_SPACING_BEFORE is not None:
                pf.space_before = Pt(TABLE_CELL_SPACING_BEFORE)
            if TABLE_CELL_SPACING_AFTER is not None:
                pf.space_after = Pt(TABLE_CELL_SPACING_AFTER)
            if TABLE_CELL_ALIGNMENT is None or p_el.findall(".//" + qn("w:drawing")):
                continue
            al, st = p.alignment, p.style
            while al is None and st is not None:
                al, st = st.paragraph_format.alignment, st.base_style
            if al not in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT):
                pf.alignment = _align(TABLE_CELL_ALIGNMENT)


def _format_all_tables(doc):
    counter = 0
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            if _has_page_break_before(el) or _has_any_section_break(el):
                counter += 1
            counter += _inline_page_breaks(el)
        elif el.tag == qn("w:tbl"):
            if counter >= SKIP_PAGES:
                for tbl_el in el.iter(qn("w:tbl")):
                    _format_table(Table(tbl_el, doc))


# ============================================================
# CROP SLIKA U TABLICAMA
# ============================================================
def _force_center_image_paragraph(drawing):
    p = drawing.getparent()
    while p is not None and p.tag != qn("w:p"):
        p = p.getparent()
    if p is None:
        return
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    for tag in (qn("w:jc"), qn("w:ind")):
        for el in pPr.findall(tag):
            pPr.remove(el)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)
    ind = OxmlElement("w:ind")
    for attr in ("w:left", "w:right", "w:start", "w:end", "w:firstLine",
                 "w:leftChars", "w:rightChars", "w:startChars", "w:endChars",
                 "w:firstLineChars"):
        ind.set(qn(attr), "0")
    pPr.append(ind)


def _crop_drawing_to_width(drawing, max_width_emu):
    inline = drawing.find(qn("wp:inline"))
    anchor = drawing.find(qn("wp:anchor"))
    container = inline if inline is not None else anchor
    if container is None:
        return
    extent = container.find(qn("wp:extent"))
    if extent is None:
        return
    try:
        cx = int(extent.get("cx"))
    except (TypeError, ValueError):
        return
    if cx <= 0 or max_width_emu <= 0 or cx <= max_width_emu:
        _force_center_image_paragraph(drawing)
        return
    fraction = (1 - max_width_emu / cx) / 2
    crop_val = int(fraction * 100000)
    for blip in drawing.iter(qn("a:blip")):
        blipFill = blip.getparent()
        if blipFill is None or blipFill.tag != qn("a:blipFill"):
            continue
        srcRect = blipFill.find(qn("a:srcRect"))
        if srcRect is None:
            srcRect = OxmlElement("a:srcRect")
            blip.addnext(srcRect)
        try:
            l_old = int(srcRect.get("l") or "0")
        except ValueError:
            l_old = 0
        try:
            r_old = int(srcRect.get("r") or "0")
        except ValueError:
            r_old = 0
        srcRect.set("l", str(min(100000, l_old + crop_val)))
        srcRect.set("r", str(min(100000, r_old + crop_val)))
    extent.set("cx", str(max_width_emu))
    for xfrm_ext in container.iter(qn("a:ext")):
        if xfrm_ext.get("cx") is not None:
            xfrm_ext.set("cx", str(max_width_emu))
    _force_center_image_paragraph(drawing)


def _crop_images_in_table_cells(tbl_el, new_widths_twips):
    for tr in tbl_el.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        grid_col = 0
        for tc in tcs:
            tcPr = tc.find(qn("w:tcPr"))
            span = 1
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None:
                    try:
                        span = int(gs.get(qn("w:val")) or "1")
                    except ValueError:
                        span = 1
            cell_twips = sum(new_widths_twips[grid_col:grid_col + span])
            cell_emu = cell_twips * EMU_PER_TWIP
            for drawing in tc.iter(qn("w:drawing")):
                _crop_drawing_to_width(drawing, cell_emu)
            grid_col += span


def _set_fixed_layout(tbl_el):
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        return
    for el in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(el)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    inserted = False
    for succ in (qn("w:tblCellMar"), qn("w:tblLook")):
        ref = tblPr.find(succ)
        if ref is not None:
            ref.addprevious(layout)
            inserted = True
            break
    if not inserted:
        tblPr.append(layout)


def _fit_table_to_width(tbl_el, target_twips):
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        return
    grid = tbl_el.find(qn("w:tblGrid"))
    if grid is None:
        return
    for el in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(el)
    avail = target_twips
    cols = grid.findall(qn("w:gridCol"))
    widths = []
    for c in cols:
        try:
            widths.append(int(c.get(qn("w:w")) or "0"))
        except ValueError:
            widths.append(0)
    total = sum(widths)
    if total <= 0 or total == avail:
        _set_fixed_layout(tbl_el)
        return
    factor = avail / total
    new_widths = []
    for c, w in zip(cols, widths):
        new_w = max(200, int(w * factor))
        c.set(qn("w:w"), str(new_w))
        new_widths.append(new_w)
    diff = avail - sum(new_widths)
    if new_widths:
        # razliku (zaokruzivanje / min. sirina 200) skine ili doda najsiri stupac, da tablica bude tocno avail
        k = max(range(len(new_widths)), key=lambda i: new_widths[i])
        new_widths[k] = max(200, new_widths[k] + diff)
        cols[k].set(qn("w:w"), str(new_widths[k]))
    for tr in tbl_el.findall(qn("w:tr")):
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            try:
                old_w = int(tcW.get(qn("w:w")) or "0")
            except ValueError:
                old_w = 0
            if old_w > 0:
                tcW.set(qn("w:w"), str(max(200, int(old_w * factor))))
            tcW.set(qn("w:type"), "dxa")
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(sum(new_widths)))
    tblW.set(qn("w:type"), "dxa")
    _set_fixed_layout(tbl_el)
    if len(new_widths) > 1:
        _crop_images_in_table_cells(tbl_el, new_widths)
    for tr in tbl_el.findall(qn("w:tr")):
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        trHeight = trPr.find(qn("w:trHeight"))
        if trHeight is None:
            trHeight = OxmlElement("w:trHeight")
            trPr.append(trHeight)
        trHeight.set(qn("w:hRule"), "atLeast")


def _shrink_wide_tables(doc):
    if not SHRINK_WIDE_TABLES:
        return
    if TABLE_WIDTH_CM is not None:
        target = int(Cm(TABLE_WIDTH_CM).twips)
        for el in doc.element.body:
            if el.tag == qn("w:tbl"):
                for tbl_el in el.iter(qn("w:tbl")):
                    _fit_table_to_width(tbl_el, target)
        return
    section_ends = set()
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            pPr = el.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                section_ends.add(el)
    sec_widths = []
    for s in doc.sections:
        try:
            w = s.page_width - s.left_margin - s.right_margin
            sec_widths.append(max(0, int(w / 635)))
        except Exception:
            sec_widths.append(0)
    current_section = 0
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            if el in section_ends:
                current_section += 1
        elif el.tag == qn("w:tbl"):
            if current_section >= len(sec_widths):
                continue
            avail = sec_widths[current_section]
            if avail <= 0:
                continue
            for tbl_el in el.iter(qn("w:tbl")):
                _fit_table_to_width(tbl_el, avail)


def _clean_table_styles(doc):
    for style in doc.styles.element.findall(qn("w:style")):
        style_id = style.get(qn("w:styleId")) or ""
        if "TableGrid" not in style_id and not style_id.startswith("Table"):
            continue
        tblPr = style.find(qn("w:tblPr"))
        if tblPr is None:
            continue
        for tag in (qn("w:tblInd"), qn("w:jc"), qn("w:tblLayout")):
            for el in tblPr.findall(tag):
                tblPr.remove(el)


# ============================================================
# CAPTION CLEANUP + SPACING
# ============================================================
def _block_kind(el, doc):
    if el.tag == qn("w:tbl"):
        return "table"
    if el.tag != qn("w:p"):
        return "other"
    pPr = el.find(qn("w:pPr"))
    has_sect = pPr is not None and pPr.find(qn("w:sectPr")) is not None
    has_pbb = pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None
    if el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")):
        return "image"
    text = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
    if text:
        return "caption" if _is_caption_el(el, text) else "other"
    if has_sect or has_pbb:
        return "other"
    return "empty"


def _iter_containers(doc):
    seen = set()
    roots = [doc.element.body]
    yield doc.element.body
    seen.add(id(doc.element.body))
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                   s.even_page_header, s.even_page_footer):
            if hf is None:
                continue
            el = hf._element
            if id(el) in seen:
                continue
            seen.add(id(el))
            roots.append(el)
            yield el
    for root in roots:
        for el in root.iter():
            if el.tag in (qn("w:tc"), qn("w:txbxContent")):
                if id(el) in seen:
                    continue
                seen.add(id(el))
                yield el


def _process_container_empties(container, doc):
    children = [c for c in container if c.tag in (qn("w:p"), qn("w:tbl"))]
    n = len(children)
    to_remove = []
    i = 0
    while i < n:
        if _block_kind(children[i], doc) != "empty":
            i += 1
            continue
        j = i
        while j < n and _block_kind(children[j], doc) == "empty":
            j += 1
        prev_kind = None
        k = i - 1
        while k >= 0 and _block_kind(children[k], doc) == "empty":
            k -= 1
        if k >= 0:
            prev_kind = _block_kind(children[k], doc)
        next_kind = _block_kind(children[j], doc) if j < n else None
        if (prev_kind in ("image", "table") and next_kind == "caption") or \
           (prev_kind == "caption" and next_kind in ("image", "table")):
            for x in range(i, j):
                to_remove.append(children[x])
        i = j
    for el in to_remove:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def _remove_empty_paragraphs_around_captions(doc):
    for container in _iter_containers(doc):
        try:
            _process_container_empties(container, doc)
        except Exception:
            pass


def _equalize_caption_spacing(doc):
    if CAPTION_GAP_PT is None:
        return
    for container in _iter_containers(doc):
        try:
            children = [c for c in container if c.tag in (qn("w:p"), qn("w:tbl"))]
            for i, child in enumerate(children):
                if _block_kind(child, doc) != "caption":
                    continue
                j = i - 1
                while j >= 0 and _block_kind(children[j], doc) == "empty":
                    j -= 1
                if j < 0:
                    continue
                if _block_kind(children[j], doc) not in ("image", "table"):
                    continue
                _force_space(child, before=CAPTION_GAP_PT)
                if children[j].tag == qn("w:p"):
                    _force_space(children[j], after=0)
        except Exception:
            pass


def _ensure_empty_paragraph_after_captions(doc):
    for container in _iter_containers(doc):
        try:
            ch = [c for c in container if c.tag in (qn("w:p"), qn("w:tbl"))]
            for i, c in enumerate(ch):
                if _block_kind(c, doc) != "caption":
                    continue
                j = i - 1
                while j >= 0 and _block_kind(ch[j], doc) == "empty":
                    j -= 1
                if j < 0 or _block_kind(ch[j], doc) not in ("image", "table"):
                    continue
                if i + 1 >= len(ch) or _block_kind(ch[i + 1], doc) != "empty":
                    c.addnext(OxmlElement("w:p"))
        except Exception:
            pass


# ============================================================
# UNIFORMNOST OPISA, NASLOVA, POLJA
# ============================================================
def _is_body_caption(p_el):
    if p_el.tag != qn("w:p") or _is_toc_paragraph(p_el):
        return False
    if p_el.findall(".//" + qn("w:drawing")) or p_el.findall(".//" + qn("w:pict")):
        return False
    text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
    return bool(_is_caption_el(p_el, text) and "\t" not in text)


def _caption_paragraphs(doc):
    return [p for p in doc.element.body.iter(qn("w:p")) if _is_body_caption(p)]


_SEP_RE = re.compile(r"^\s*(:|\.|-|–|—)?\s*")


def _caption_tail_runs(p_el):
    """w:t elementi iza SEQ polja (broja) u opisu."""
    fld_end, in_seq = None, False
    for r_el in p_el.iter(qn("w:r")):
        instr = r_el.find(qn("w:instrText"))
        if instr is not None and "SEQ" in (instr.text or ""):
            in_seq = True
        fc = r_el.find(qn("w:fldChar"))
        if in_seq and fc is not None and fc.get(qn("w:fldCharType")) == "end":
            fld_end = r_el
            break
    if fld_end is None:
        # broj kao <w:fldSimple w:instr=" SEQ ..."> (dokument koji je Word vec spremio)
        fs = next((f for f in p_el.iter(qn("w:fldSimple")) if "SEQ" in (f.get(qn("w:instr")) or "")), None)
        if fs is None:
            return []
        inside = set(fs.iter(qn("w:r")))
        runs = list(p_el.iter(qn("w:r")))
        last_inside = max(i for i, r in enumerate(runs) if r in inside) if inside else -1
        if last_inside < 0:
            return []
        return [t for r_el in runs[last_inside + 1:] for t in r_el.findall(qn("w:t"))]
    runs = list(p_el.iter(qn("w:r")))
    return [t for r_el in runs[runs.index(fld_end) + 1:] for t in r_el.findall(qn("w:t"))]


def _caption_separator(doc, caps):
    if CAPTION_SEPARATOR != "auto":
        return CAPTION_SEPARATOR
    seps = {":": ": ", ".": ": ", "-": " - ", "–": " – ", "—": " – "}
    cnt = {}
    for p_el in caps:
        joined = "".join(t.text or "" for t in _caption_tail_runs(p_el))
        m = _SEP_RE.match(joined)
        if m and m.group(1):
            s = seps[m.group(1)]
            cnt[s] = cnt.get(s, 0) + 1
    return max(cnt, key=cnt.get) if cnt else ": "


def _normalize_captions(doc):
    """Isti izgled svih opisa: podebljanje prema CAPTION_BOLD i isti separator iza broja."""
    caps = _caption_paragraphs(doc)
    sep = _caption_separator(doc, caps)
    for p_el in caps:
        if CAPTION_BOLD is not None:
            for r_el in p_el.iter(qn("w:r")):
                rPr = r_el.find(qn("w:rPr"))
                if rPr is None:
                    rPr = OxmlElement("w:rPr")
                    r_el.insert(0, rPr)
                for tag in (qn("w:b"), qn("w:bCs")):
                    for el in rPr.findall(tag):
                        rPr.remove(el)
                if CAPTION_BOLD:
                    for tag in ("w:b", "w:bCs"):
                        rPr.append(OxmlElement(tag))
        if not NORMALIZE_CAPTIONS:
            continue
        first_t = next((t for t in p_el.iter(qn("w:t")) if t.text), None)
        if first_t is not None and first_t.text != first_t.text.lstrip():
            first_t.text = first_t.text.lstrip()     # ' Table 99 - ...' -> 'Table 99 - ...'
        # tekst nakon SEQ polja (broja) spoji u jedan w:t: '<sep>Opis'
        ts = _caption_tail_runs(p_el)
        if not ts:
            continue
        joined = "".join(t.text or "" for t in ts)
        new = sep + re.sub(r"\s{2,}", " ", _SEP_RE.sub("", joined, count=1)).rstrip()
        missing = not new.strip(" :-–") or (CAPTION_MISSING_TEXT and CAPTION_MISSING_TEXT in new)
        if missing:
            new = sep
        ts[0].text = new
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in ts[1:]:
            r_el = t.getparent()
            r_el.remove(t)
            if not [c for c in r_el if c.tag != qn("w:rPr")]:
                r_el.getparent().remove(r_el)
        if missing and CAPTION_MISSING_TEXT:
            # opis bez teksta: dodaj oznaku (posebni run, istaknut) da ga word-check prijavi
            src_r = ts[0].getparent()
            mr = copy.deepcopy(src_r)
            for c in [c for c in mr if c.tag != qn("w:rPr")]:
                mr.remove(c)
            t = OxmlElement("w:t"); t.text = CAPTION_MISSING_TEXT
            mr.append(t)
            if CAPTION_MISSING_HIGHLIGHT:
                rPr = mr.find(qn("w:rPr"))
                if rPr is None:
                    rPr = OxmlElement("w:rPr"); mr.insert(0, rPr)
                for el in rPr.findall(qn("w:highlight")):
                    rPr.remove(el)
                hl = OxmlElement("w:highlight"); hl.set(qn("w:val"), CAPTION_MISSING_HIGHLIGHT)
                after = None
                for tag in ("w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
                            "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof",
                            "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern",
                            "w:position", "w:sz", "w:szCs"):
                    el = rPr.find(qn(tag))
                    if el is not None:
                        after = el
                if after is not None:
                    after.addnext(hl)
                else:
                    rPr.insert(0, hl)
            src_r.addnext(mr)


def _set_keep_next(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    if pPr.find(qn("w:keepNext")) is None:
        kn = OxmlElement("w:keepNext")
        ps = pPr.find(qn("w:pStyle"))
        if ps is not None:
            ps.addnext(kn)
        else:
            pPr.insert(0, kn)


def _keep_captions_with_objects(doc):
    """Slika (ili zadnji red tablice) ostaje na istoj stranici kao opis ispod nje."""
    if not KEEP_CAPTION_WITH_OBJECT:
        return
    for p_el in _caption_paragraphs(doc):
        prev = p_el.getprevious()
        while prev is not None and prev.tag == qn("w:p") and _block_kind(prev, doc) == "empty":
            _set_keep_next(prev)
            prev = prev.getprevious()
        if prev is None:
            continue
        if prev.tag == qn("w:tbl"):
            rows = prev.findall(qn("w:tr"))
            if rows:
                for cp in rows[-1].iter(qn("w:p")):
                    _set_keep_next(cp)
        elif prev.tag == qn("w:p") and _block_kind(prev, doc) == "image":
            _set_keep_next(prev)


def _strip_heading_whitespace(doc):
    """' ONL Environment ...' / 'Network Infrastructure ' -> bez razmaka na rubovima."""
    for p_el in doc.element.body.iter(qn("w:p")):
        if not _is_heading(Paragraph(p_el, doc)):
            continue
        ts = [t for t in p_el.iter(qn("w:t")) if t.text]
        if ts:
            ts[0].text = ts[0].text.lstrip()
            ts[-1].text = ts[-1].text.rstrip()


def _uniform_heading_indents(doc):
    """Svi numerirani naslovi (Heading 1-3) jednako povuceni: broj na HEADING_NUMBER_POS_CM,
    tekst na HEADING_TEXT_POS_CM od margine (bili su rucno uvlaceni na 4 razlicita nacina)."""
    if HEADING_NUMBER_POS_CM is None or HEADING_TEXT_POS_CM is None:
        return
    text_tw = int(Cm(HEADING_TEXT_POS_CM).twips)
    hang_tw = text_tw - int(Cm(HEADING_NUMBER_POS_CM).twips)
    for p_el in doc.element.body.iter(qn("w:p")):
        p = Paragraph(p_el, doc)
        name = (p.style.name or "") if p.style is not None else ""
        if name not in ("Heading 1", "Heading 2", "Heading 3"):
            continue
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
        for tag in (qn("w:tabs"), qn("w:ind")):
            for el in pPr.findall(tag):
                pPr.remove(el)
        tabs = OxmlElement("w:tabs")
        for pos in (360, 792, 1440):            # tabovi iz definicije numeracije naslova
            t = OxmlElement("w:tab"); t.set(qn("w:val"), "clear"); t.set(qn("w:pos"), str(pos)); tabs.append(t)
        t = OxmlElement("w:tab"); t.set(qn("w:val"), "num"); t.set(qn("w:pos"), str(text_tw)); tabs.append(t)
        ind = OxmlElement("w:ind"); ind.set(qn("w:left"), str(text_tw)); ind.set(qn("w:hanging"), str(hang_tw))
        # redoslijed u pPr: ... tabs ... spacing, ind ... jc
        anchor = None
        for tag in ("w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:widowControl", "w:numPr"):
            el = pPr.find(qn(tag))
            if el is not None:
                anchor = el
        if anchor is not None:
            anchor.addnext(tabs)
        else:
            pPr.insert(0, tabs)
        sp = pPr.find(qn("w:spacing"))
        (sp if sp is not None else tabs).addnext(ind)


def _set_update_fields_on_open(doc):
    """Word pri otvaranju pita za azuriranje polja (sadrzaj, popis tablica/slika, brojevi stranica)."""
    if not UPDATE_FIELDS_ON_OPEN:
        return
    settings = doc.settings.element
    for el in settings.findall(qn("w:updateFields")):
        settings.remove(el)
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    settings.append(uf)


# ============================================================
# BODY FORMATIRANJE
# ============================================================
def _format_body(doc):
    counter = 0
    prev_list_level = None
    prev_list_extra_indent = 0
    prev_was_image = False
    prev_elem_was_table = False
    prev_p_el = None
    list_run_min_numbered_lvl = None

    for el in doc.element.body:
        if el.tag == qn("w:p"):
            if _has_page_break_before(el) or _has_any_section_break(el):
                counter += 1
            if counter >= SKIP_PAGES:
                if _is_toc_paragraph(el):
                    counter += _inline_page_breaks(el)
                    prev_p_el = el
                    continue
                p = Paragraph(el, doc)
                lvl = _list_info(p)
                has_img = _has_image(p)
                is_heading = _is_heading(p)
                has_text = bool(p.text.strip()) or has_img
                text_stripped = p.text.strip() if p.text else ""
                is_caption = _is_caption_el(el, text_stripped)
                force_align = None
                if is_caption and not is_heading and not has_img:
                    force_align = "center"
                # obican tekst odmah ispod tablice/slike NE centriramo (samo opis), ostaje TEXT_ALIGNMENT
                inherit = None
                if INHERIT_LIST_LEVEL and lvl is None and not is_heading and not has_img and has_text and not is_caption:
                    if prev_list_level is not None:
                        inherit = prev_list_level
                is_primary_numbered = False
                is_nested_list_item = False
                if lvl is not None and not is_heading and not is_caption:
                    is_primary_numbered, is_nested_list_item = _classify_list_item(doc, p)
                extra_indent = 0
                if is_nested_list_item and list_run_min_numbered_lvl is not None:
                    extra_indent = NESTED_BULLET_EXTRA_INDENT
                elif inherit is not None:
                    extra_indent = prev_list_extra_indent
                _format_paragraph(p, inherit_list_level=inherit, force_alignment=force_align,
                                  extra_indent_cm=extra_indent)
                if is_primary_numbered:
                    if list_run_min_numbered_lvl is None or lvl < list_run_min_numbered_lvl:
                        list_run_min_numbered_lvl = lvl
                    prev_list_extra_indent = extra_indent
                elif is_nested_list_item:
                    prev_list_extra_indent = extra_indent
                elif lvl is not None and not is_heading:
                    prev_list_extra_indent = extra_indent
                elif is_heading:
                    list_run_min_numbered_lvl = None
                    prev_list_extra_indent = 0
                elif has_img or is_caption:
                    pass
                elif has_text and inherit is None:
                    list_run_min_numbered_lvl = None
                    prev_list_extra_indent = 0
                if has_img:
                    if prev_p_el is not None:
                        _ensure_space(prev_p_el, after=IMAGE_SPACING_BEFORE)
                    _ensure_space(el, after=IMAGE_SPACING_AFTER)
                elif prev_was_image:
                    _ensure_space(el, before=IMAGE_SPACING_AFTER)
                if prev_elem_was_table:
                    _ensure_space(el, before=TABLE_SPACING_AFTER)
                if is_heading:
                    prev_list_level = None
                    prev_was_image = False
                    prev_elem_was_table = False
                elif lvl is not None:
                    prev_list_level = lvl
                    prev_was_image = False
                    prev_elem_was_table = False
                elif has_img:
                    prev_was_image = True
                    prev_elem_was_table = False
                    prev_list_level = None
                elif has_text:
                    prev_was_image = False
                    prev_elem_was_table = False
                    prev_list_level = None
                prev_p_el = el
            counter += _inline_page_breaks(el)
        elif el.tag == qn("w:tbl"):
            if counter >= SKIP_PAGES:
                if prev_p_el is not None:
                    _ensure_space(prev_p_el, after=TABLE_SPACING_BEFORE)
                nxt = el.getnext()
                while nxt is not None and nxt.tag != qn("w:p"):
                    nxt = nxt.getnext()
                if nxt is not None:
                    _ensure_space(nxt, before=TABLE_SPACING_AFTER)
                prev_elem_was_table = True
                prev_was_image = False
                prev_list_level = None
                list_run_min_numbered_lvl = None
                prev_list_extra_indent = 0


# ============================================================
# WORD COM FIX
# ============================================================
def _word_fix_image_caption(path):
    if not ENSURE_IMAGE_CAPTION_SAME_PAGE:
        return
    try:
        import pythoncom, win32com.client
    except ImportError:
        return
    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        wdoc = word.Documents.Open(str(path.resolve()))
        wdoc.Repaginate()
        fixed = 0
        for i in range(wdoc.InlineShapes.Count, 0, -1):
            try:
                sp = wdoc.InlineShapes(i).Range.Paragraphs(1)
                p = sp.Next(1)
                cap = None
                for _ in range(6):
                    if p is None:
                        break
                    t = p.Range.Text.strip()
                    if t and "\t" not in t and CAPTION_ONLY_RE.match(t):
                        cap = p
                        break
                    p = p.Next(1)
                if cap is None or sp.Range.Information(1) == cap.Range.Information(1):
                    continue
                q = sp.Next(1)
                while q is not None and q.Range.Start < cap.Range.Start:
                    if not q.Range.Text.strip():
                        q.Range.Delete()
                        q = sp.Next(1)
                    else:
                        q = q.Next(1)
                if sp.Range.Information(1) != cap.Range.Information(1):
                    rng = sp.Range
                    rng.Collapse(1)
                    rng.InsertBreak(7)
                    fixed += 1
            except Exception:
                pass
        if fixed:
            print(f"    image/caption: {fixed} ispravljeno", flush=True)
        wdoc.Save()
        wdoc.Close(False)
    except Exception as e:
        print(f"  Greška (Word): {e}", flush=True)
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


# ============================================================
# MAIN
# ============================================================
def process_file(path_in, path_out):
    _num_info_cache.clear()
    doc = Document(str(path_in))
    _disable_track_changes(doc)
    _set_document_defaults(doc)
    _apply_font_everywhere(doc)
    _normalize_font_sizes(doc)
    split = _isolate_skip_pages(doc)
    _apply_margins(doc, skip_first=split)
    _fix_header_footer_width(doc)
    _apply_header_indent(doc)
    _clean_table_styles(doc)
    _fix_numbering_indents(doc)
    _format_body(doc)
    _format_all_tables(doc)
    _format_table_cells(doc)
    _shrink_wide_tables(doc)
    _resize_and_border_images(doc)
    _remove_empty_paragraphs_around_captions(doc)
    _center_images_and_captions(doc)
    _equalize_caption_spacing(doc)
    _ensure_empty_paragraph_after_captions(doc)
    _normalize_captions(doc)
    _keep_captions_with_objects(doc)
    _strip_heading_whitespace(doc)
    _uniform_heading_indents(doc)
    _set_update_fields_on_open(doc)
    doc.save(str(path_out))
    _word_fix_image_caption(path_out)


def main():
    OUT_DIR.mkdir(exist_ok=True)
    files = sorted(f for f in IN_DIR.glob("*.docx") if not f.name.startswith("~$"))
    if not files:
        print(f"Nema .docx datoteka u {IN_DIR}/")
        return
    for f in files:
        try:
            process_file(f, OUT_DIR / f.name)
            print(f"OK: {f.name}")
        except Exception as e:
            print(f"GREŠKA ({f.name}): {e}")


if __name__ == "__main__":
    main()