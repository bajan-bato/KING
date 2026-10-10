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

# ---------- POSTAVKE ----------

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

# Dodatno uvlačenje (cm) za nested listu (bullet, a) b) c), 1.1. 1.2., rimske...)
NESTED_BULLET_EXTRA_INDENT = 0.75

# Debug ispis za liste
DEBUG_LISTS = False

IMAGE_ALIGNMENT = "center"
IMAGE_EDGE_DISTANCE = None

IMAGE_WIDTH_CM = 12
IMAGE_HEIGHT_CM = None
IMAGE_KEEP_ASPECT_RATIO = True

IMAGE_BORDER = True
IMAGE_BORDER_WIDTH_PT = 1.0
IMAGE_BORDER_COLOR = "000000"

TABLE_ALIGNMENT = "left"
TABLE_EDGE_DISTANCE = 1.27

SHRINK_WIDE_TABLES = False

# Word COM: slika + caption (Figure N) na istoj stranici.
# Usporava obradu (otvara Word). Isključi ako nije potrebno.
ENSURE_IMAGE_CAPTION_SAME_PAGE = True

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

# ---------- KRAJ POSTAVKI ----------

IN_DIR = Path("in")
OUT_DIR = Path("out")

CAPTION_RE = re.compile(r"^(?:Figure|Fig\.?|Table)\s+\d+", re.IGNORECASE)
CAPTION_ONLY_RE = re.compile(r"^(?:Figure|Fig\.?|Slika)\s*\d+", re.IGNORECASE)


def _align(name):
    return {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(name)


def _has_page_break_before(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return False
    return pPr.find(qn("w:pageBreakBefore")) is not None


def _inline_page_breaks(p_el):
    return sum(1 for br in p_el.iter(qn("w:br")) if br.get(qn("w:type")) == "page")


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
            if _has_page_break_before(el):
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


# ---------- HEADING DETEKCIJA (jezik-nezavisno) ----------

def _is_heading_style_id(style_id):
    if not style_id:
        return False
    s = style_id.lower().replace(" ", "")
    return (
        s.startswith("heading")
        or s.startswith("naslov")
        or s.startswith("title")
        or s.startswith("podnaslov")
    )


def _is_heading(p):
    style = p.style
    if style is None:
        return False
    name = getattr(style, "name", None)
    if name and name.startswith(("Heading", "Naslov", "Title")):
        return True
    try:
        style_id = style.style_id or ""
    except Exception:
        style_id = ""
    return _is_heading_style_id(style_id)


def _list_info(p):
    pPr = p._element.find(qn("w:pPr"))
    if pPr is not None:
        numPr = pPr.find(qn("w:numPr"))
        if numPr is not None:
            ilvl = numPr.find(qn("w:ilvl"))
            return int(ilvl.get(qn("w:val"))) if ilvl is not None else 0
    style = p.style
    if style is not None and style.name:
        name = style.name
        if name.startswith("List") or "Bullet" in name or "Number" in name or name.startswith("Popis"):
            return 0
    return None


# ---------- NUMERACIJA ----------

_num_info_cache = {}


def _get_num_info(doc, num_id, ilvl):
    """Vraća (numFmt, lvlText) za dati numId/ilvl."""
    key = (num_id, ilvl)
    if key in _num_info_cache:
        return _num_info_cache[key]

    result_fmt = None
    result_text = None

    try:
        numbering_part = doc.part.numbering_part
    except (KeyError, NotImplementedError, AttributeError):
        _num_info_cache[key] = (None, None)
        return (None, None)

    numbering_el = numbering_part.element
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
    """(is_primary_numbered, is_nested_list_item)."""
    lvl = _list_info(p)
    if lvl is None:
        return False, False

    num_id, ilvl = _get_paragraph_num_info(p)
    if num_id is None:
        style = p.style
        if style is not None and style.name:
            name = style.name
            if "Bullet" in name or "Popis" in name:
                return False, True
        return False, False

    fmt, lvl_text = _get_num_info(doc, num_id, ilvl)
    if fmt is None or fmt == "none":
        return False, False

    if fmt == "bullet":
        return False, True

    if fmt == "decimal":
        if lvl_text:
            parts = re.findall(r"%\d+", lvl_text)
            if len(parts) >= 2:
                return False, True
        if ilvl == 0:
            return True, False
        return False, True

    return False, True


# ---------- POMOĆNE ----------

def _has_image(p):
    for run in p.runs:
        el = run._element
        if el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")):
            return True
    return False


def _set_run_font(run, size_pt):
    if FONT_NAME is not None:
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rFonts.set(qn(attr), FONT_NAME)
    if size_pt is not None:
        run.font.size = Pt(size_pt)


def _bullet_indent(level, extra_cm=0):
    if TEXT_INDENT is None or FIRST_BULLET_INDENT is None or BULLET_LEVEL_INDENT is None:
        return None
    return Cm(TEXT_INDENT + FIRST_BULLET_INDENT + level * BULLET_LEVEL_INDENT + (extra_cm or 0))


def _ensure_space_after(p_el, pts):
    if pts is None:
        return
    para = Paragraph(p_el, None)
    pf = para.paragraph_format
    cur = pf.space_after.pt if pf.space_after is not None else 0
    if cur < pts:
        pf.space_after = Pt(pts)


def _ensure_space_before(p_el, pts):
    if pts is None:
        return
    para = Paragraph(p_el, None)
    pf = para.paragraph_format
    cur = pf.space_before.pt if pf.space_before is not None else 0
    if cur < pts:
        pf.space_before = Pt(pts)


def _is_heading_numbering(abstract_num):
    for lvl in abstract_num.findall(qn("w:lvl")):
        pStyle = lvl.find(qn("w:pStyle"))
        if pStyle is None:
            continue
        style_id = pStyle.get(qn("w:val")) or ""
        if _is_heading_style_id(style_id):
            return True
    return False


def _fix_numbering_indents(doc):
    try:
        numbering_part = doc.part.numbering_part
    except (KeyError, NotImplementedError, AttributeError):
        return
    numbering_el = numbering_part.element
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
            if child.tag in (qn("a:xfrm"), qn("a:prstGeom"), qn("a:custGeom"),
                             qn("a:noFill"), qn("a:solidFill"), qn("a:gradFill"),
                             qn("a:blipFill"), qn("a:pattFill"), qn("a:grpFill")):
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
    extent = container.find(qn("wp:extent"))
    if extent is not None:
        try:
            cx_orig = int(extent.get("cx"))
            cy_orig = int(extent.get("cy"))
        except (TypeError, ValueError):
            cx_orig = cy_orig = 0
        if cx_orig > 0 and cy_orig > 0:
            new_cx = None
            new_cy = None
            if IMAGE_WIDTH_CM is not None:
                new_cx = int(IMAGE_WIDTH_CM * emu_per_cm)
            if IMAGE_HEIGHT_CM is not None:
                new_cy = int(IMAGE_HEIGHT_CM * emu_per_cm)
            if new_cx is not None and new_cy is None:
                new_cy = int(new_cx * (cy_orig / cx_orig)) if IMAGE_KEEP_ASPECT_RATIO else cy_orig
            elif new_cx is None and new_cy is not None:
                new_cx = int(new_cy * (cx_orig / cy_orig)) if IMAGE_KEEP_ASPECT_RATIO else cx_orig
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
        if _has_page_break_before(p_el):
            counter += 1
        if counter >= SKIP_PAGES:
            for drawing in p_el.iter(qn("w:drawing")):
                _process_drawing(drawing, EMU_PER_CM)
        counter += _inline_page_breaks(p_el)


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
    has_visible_border = False
    if tblBorders is not None:
        for border in tblBorders:
            val = border.get(qn("w:val"))
            if val and val not in ("none", "nil"):
                has_visible_border = True
                break
    if has_visible_border:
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
    # Sigurnosna brava: nikad ne diraj heading stilove.
    if doc is not None:
        pPr_check = p_el.find(qn("w:pPr"))
        if pPr_check is not None:
            pStyle = pPr_check.find(qn("w:pStyle"))
            if pStyle is not None:
                style_id = pStyle.get(qn("w:val")) or ""
                if _is_heading_style_id(style_id):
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
    for attr in ("w:left", "w:right", "w:start", "w:end",
                 "w:firstLine", "w:leftChars", "w:rightChars",
                 "w:startChars", "w:endChars", "w:firstLineChars"):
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
        if _has_page_break_before(p_el):
            counter += 1
        if counter >= SKIP_PAGES:
            p_obj = Paragraph(p_el, doc)
            if _is_heading(p_obj):
                counter += _inline_page_breaks(p_el)
                continue

            pPr = p_el.find(qn("w:pPr"))
            is_toc = False
            if pPr is not None:
                pStyle = pPr.find(qn("w:pStyle"))
                if pStyle is not None:
                    style_val = (pStyle.get(qn("w:val")) or "").lower()
                    if "toc" in style_val or "tableoffigures" in style_val:
                        is_toc = True
                tabs = pPr.find(qn("w:tabs"))
                if tabs is not None:
                    for tab in tabs.findall(qn("w:tab")):
                        if tab.get(qn("w:leader")):
                            is_toc = True
                            break
            if is_toc:
                counter += _inline_page_breaks(p_el)
                continue
            has_img = bool(p_el.findall(".//" + qn("w:drawing"))) or bool(p_el.findall(".//" + qn("w:pict")))
            text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
            has_br = bool(p_el.findall(".//" + qn("w:br")))
            is_caption = bool(text and CAPTION_RE.match(text) and not has_br)
            if has_img or is_caption:
                _force_center_paragraph(p_el, doc)
        counter += _inline_page_breaks(p_el)


def _format_paragraph(p, inherit_list_level=None, force_alignment=None, extra_indent_cm=0):
    is_heading = _is_heading(p)
    lvl = _list_info(p)
    effective_level = lvl if lvl is not None else inherit_list_level
    has_img = _has_image(p)
    size = HEADING_FONT_SIZE if is_heading else FONT_SIZE
    for run in p.runs:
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
        base = _bullet_indent(effective_level, extra_cm=extra_indent_cm)
        if base is None:
            base = _bullet_indent(0, extra_cm=extra_indent_cm)
        if base is not None:
            pf.left_indent = base
        if lvl is not None and BULLET_TEXT_OFFSET is not None:
            pf.first_line_indent = Cm(-BULLET_TEXT_OFFSET)
    elif not is_heading and not has_img:
        if TEXT_INDENT is not None:
            pf.left_indent = Cm(TEXT_INDENT)
        if FIRST_LINE_INDENT is not None:
            pf.first_line_indent = Cm(FIRST_LINE_INDENT)
    if force_alignment is not None:
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        pf.first_line_indent = Cm(0)


def _format_table(t):
    tblPr = t._element.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        t._element.insert(0, tblPr)
    tblpPr = tblPr.find(qn("w:tblpPr"))
    if tblpPr is not None:
        tblPr.remove(tblpPr)
    if TABLE_ALIGNMENT is not None:
        t.alignment = {
            "left": WD_TABLE_ALIGNMENT.LEFT,
            "center": WD_TABLE_ALIGNMENT.CENTER,
            "right": WD_TABLE_ALIGNMENT.RIGHT,
        }.get(TABLE_ALIGNMENT)
    existing_ind = tblPr.find(qn("w:tblInd"))
    if existing_ind is not None:
        tblPr.remove(existing_ind)
    if TABLE_ALIGNMENT in ("left", "right"):
        distance = TABLE_EDGE_DISTANCE if TABLE_EDGE_DISTANCE is not None else 0
        twips = int(Cm(distance).twips)
        if twips == 0:
            twips = 1
        tblInd = OxmlElement("w:tblInd")
        tblInd.set(qn("w:w"), str(twips))
        tblInd.set(qn("w:type"), "dxa")
        successors = [qn("w:tblBorders"), qn("w:shd"), qn("w:tblLayout"),
                      qn("w:tblCellMar"), qn("w:tblLook")]
        inserted = False
        for succ in successors:
            ref = tblPr.find(succ)
            if ref is not None:
                ref.addprevious(tblInd)
                inserted = True
                break
        if not inserted:
            tblPr.append(tblInd)


def _format_all_tables(doc):
    counter = 0
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            if _has_page_break_before(el):
                counter += 1
            counter += _inline_page_breaks(el)
        elif el.tag == qn("w:tbl"):
            if counter >= SKIP_PAGES:
                for tbl_el in el.iter(qn("w:tbl")):
                    _format_table(Table(tbl_el, doc))


def _shrink_one_table(tbl_el, avail_twips):
    tblPr = tbl_el.find(qn("w:tblPr"))
    if tblPr is None:
        return
    tblInd = tblPr.find(qn("w:tblInd"))
    ind_twips = 0
    if tblInd is not None:
        try:
            ind_twips = int(tblInd.get(qn("w:w")) or "0")
        except ValueError:
            pass
    grid = tbl_el.find(qn("w:tblGrid"))
    if grid is None:
        return
    cols = grid.findall(qn("w:gridCol"))
    widths = []
    for c in cols:
        try:
            widths.append(int(c.get(qn("w:w")) or "0"))
        except ValueError:
            widths.append(0)
    total = sum(widths)
    if total <= 0:
        return
    limit = avail_twips - ind_twips
    if total <= limit:
        return
    factor = limit / total
    new_widths = []
    for c, w in zip(cols, widths):
        new_w = max(200, int(w * factor))
        c.set(qn("w:w"), str(new_w))
        new_widths.append(new_w)
    for tr in tbl_el.findall(qn("w:tr")):
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                continue
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                continue
            try:
                old_w = int(tcW.get(qn("w:w")) or "0")
            except ValueError:
                continue
            if old_w > 0:
                tcW.set(qn("w:w"), str(max(200, int(old_w * factor))))
                tcW.set(qn("w:type"), "dxa")
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(sum(new_widths)))
    tblW.set(qn("w:type"), "dxa")
    for tr in tbl_el.findall(qn("w:tr")):
        trPr = tr.find(qn("w:trPr"))
        if trPr is not None:
            trHeight = trPr.find(qn("w:trHeight"))
            if trHeight is not None:
                trHeight.set(qn("w:hRule"), "atLeast")


def _shrink_wide_tables(doc):
    if not SHRINK_WIDE_TABLES:
        return
    section_ends = set()
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            pPr = el.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                section_ends.add(el)
    sections = list(doc.sections)
    sec_widths = []
    for s in sections:
        try:
            w = s.page_width - s.left_margin - s.right_margin
            sec_widths.append(max(0, int(w / 635)))
        except Exception:
            sec_widths.append(0)
    skip_sections = 1 if SKIP_PAGES > 0 else 0
    current_section = 0
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            if el in section_ends:
                current_section += 1
        elif el.tag == qn("w:tbl"):
            if current_section < skip_sections:
                continue
            if current_section >= len(sec_widths):
                continue
            avail = sec_widths[current_section]
            if avail <= 0:
                continue
            for tbl_el in el.iter(qn("w:tbl")):
                _shrink_one_table(tbl_el, avail)


def _clean_table_styles(doc):
    styles_el = doc.styles.element
    for style in styles_el.findall(qn("w:style")):
        style_id = style.get(qn("w:styleId")) or ""
        if "TableGrid" not in style_id and not style_id.startswith("Table"):
            continue
        tblPr = style.find(qn("w:tblPr"))
        if tblPr is None:
            continue
        for tag in (qn("w:tblInd"), qn("w:jc")):
            for el in tblPr.findall(tag):
                tblPr.remove(el)


def _remove_empty_paragraphs_around_captions(doc):
    body = doc.element.body
    elements = list(body)
    to_remove = []

    def kind_of_entry(entry):
        if entry is None:
            return "none"
        tag, el, para = entry
        if tag == "tbl":
            return "table"
        if para is not None and _has_image(para):
            return "image"
        if para is not None and para.text and CAPTION_RE.match(para.text.strip()):
            return "caption"
        return "other"

    for i, el in enumerate(elements):
        if el.tag != qn("w:p"):
            continue
        p = Paragraph(el, doc)
        if p.text.strip() or _has_image(p):
            continue
        prev_info = None
        for j in range(i - 1, -1, -1):
            cur = elements[j]
            if cur.tag == qn("w:tbl"):
                prev_info = ("tbl", cur, None)
                break
            if cur.tag == qn("w:p"):
                pp = Paragraph(cur, doc)
                if pp.text.strip() or _has_image(pp):
                    prev_info = ("p", cur, pp)
                    break
        next_info = None
        for j in range(i + 1, len(elements)):
            cur = elements[j]
            if cur.tag == qn("w:tbl"):
                next_info = ("tbl", cur, None)
                break
            if cur.tag == qn("w:p"):
                pp = Paragraph(cur, doc)
                if pp.text.strip() or _has_image(pp):
                    next_info = ("p", cur, pp)
                    break
        pk = kind_of_entry(prev_info)
        nk = kind_of_entry(next_info)
        if (pk in ("image", "table") and nk == "caption") or \
           (nk in ("image", "table") and pk == "caption"):
            to_remove.append(el)
    for el in to_remove:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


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
            if _has_page_break_before(el):
                counter += 1
            if counter >= SKIP_PAGES:
                p = Paragraph(el, doc)
                lvl = _list_info(p)
                has_img = _has_image(p)
                is_heading = _is_heading(p)
                has_text = bool(p.text.strip()) or has_img
                text_stripped = p.text.strip() if p.text else ""
                is_caption = bool(text_stripped and CAPTION_RE.match(text_stripped))
                force_align = None
                if is_caption and not is_heading and not has_img:
                    force_align = "center"
                elif not is_heading and lvl is None and has_text and not has_img:
                    if prev_was_image and IMAGE_ALIGNMENT is not None:
                        force_align = IMAGE_ALIGNMENT
                    elif prev_elem_was_table and TABLE_ALIGNMENT is not None:
                        force_align = TABLE_ALIGNMENT
                inherit = None
                if lvl is None and not is_heading and not has_img and has_text and not is_caption:
                    if prev_list_level is not None:
                        inherit = prev_list_level

                is_primary_numbered = False
                is_nested_list_item = False
                if lvl is not None and not is_heading and not is_caption:
                    is_primary_numbered, is_nested_list_item = _classify_list_item(doc, p)
                    if DEBUG_LISTS:
                        num_id_dbg, ilvl_dbg = _get_paragraph_num_info(p)
                        if num_id_dbg is not None:
                            fmt_dbg, txt_dbg = _get_num_info(doc, num_id_dbg, ilvl_dbg)
                        else:
                            fmt_dbg, txt_dbg = (None, None)
                        print(
                            f"    [list] lvl={lvl} fmt={fmt_dbg!r} text={txt_dbg!r} "
                            f"primary={is_primary_numbered} nested={is_nested_list_item} "
                            f"run_min_num_lvl={list_run_min_numbered_lvl} "
                            f"prev_extra={prev_list_extra_indent} "
                            f"content={text_stripped[:50]!r}",
                            flush=True,
                        )

                extra_indent = 0
                if is_nested_list_item and list_run_min_numbered_lvl is not None:
                    extra_indent = NESTED_BULLET_EXTRA_INDENT
                elif inherit is not None:
                    extra_indent = prev_list_extra_indent

                _format_paragraph(
                    p,
                    inherit_list_level=inherit,
                    force_alignment=force_align,
                    extra_indent_cm=extra_indent,
                )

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
                        _ensure_space_after(prev_p_el, IMAGE_SPACING_BEFORE)
                    _ensure_space_after(el, IMAGE_SPACING_AFTER)
                elif prev_was_image:
                    _ensure_space_before(el, IMAGE_SPACING_AFTER)
                if prev_elem_was_table:
                    _ensure_space_before(el, TABLE_SPACING_AFTER)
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
                prev_p_el = el
            counter += _inline_page_breaks(el)
        elif el.tag == qn("w:tbl"):
            if counter >= SKIP_PAGES:
                if prev_p_el is not None:
                    _ensure_space_after(prev_p_el, TABLE_SPACING_BEFORE)
                nxt = el.getnext()
                while nxt is not None and nxt.tag != qn("w:p"):
                    nxt = nxt.getnext()
                if nxt is not None:
                    _ensure_space_before(nxt, TABLE_SPACING_AFTER)
                prev_elem_was_table = True
                prev_was_image = False
                prev_list_level = None
                list_run_min_numbered_lvl = None
                prev_list_extra_indent = 0


# ---------- WORD COM: slika + caption na istoj stranici ----------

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


def process_file(path_in, path_out):
    _num_info_cache.clear()
    doc = Document(str(path_in))
    _disable_track_changes(doc)
    split = _isolate_skip_pages(doc)
    _apply_margins(doc, skip_first=split)
    _fix_header_footer_width(doc)
    _apply_header_indent(doc)
    _clean_table_styles(doc)
    _fix_numbering_indents(doc)
    _remove_empty_paragraphs_around_captions(doc)
    _format_body(doc)
    _format_all_tables(doc)
    _shrink_wide_tables(doc)
    _resize_and_border_images(doc)
    _center_images_and_captions(doc)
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