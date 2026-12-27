"""Reusable python-pptx helpers for the NEU group-meeting PPT skill."""

from copy import deepcopy
import os
from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# Official palette
BLUE = RGBColor(0x03, 0x4C, 0x9C)       # Primary NEU blue
BLUE_LIGHT = RGBColor(0xE8, 0xF0, 0xFA) # Highlight card / table accent fill
CARD_BG = RGBColor(0xF2, 0xF4, 0xF8)    # Default text/derivation card fill
CARD_BORDER = RGBColor(0xB8, 0xC9, 0xDE)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"

_EQ_COUNTER = 1000


def emu(inches: float) -> int:
    return int(round(inches * 914400))


def _set_run_fonts(rPr, ea_font="华文宋体", latin_font="Times New Roman"):
    for tag in ("a:latin", "a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    etree.SubElement(rPr, qn("a:latin"), typeface=latin_font)
    etree.SubElement(rPr, qn("a:ea"), typeface=ea_font)
    etree.SubElement(rPr, qn("a:cs"), typeface=latin_font)


def _norm_color_bold(color, bold):
    """Enforce pure-black text rule: colored emphasis becomes black+bold; keep white."""
    if color == WHITE:
        return WHITE, bold
    if color == BLUE:
        return BLACK, True
    return BLACK, bold


def add_title_pill(slide, title_text: str, width_in: float = None, subtitle: str = None):
    """Add top-left #034C9C rounded title pill (27pt white) and optional right subtitle."""
    if width_in is None:
        n_cn = sum(1 for ch in title_text if ord(ch) > 127)
        n_en = len(title_text) - n_cn
        width_in = max(2.05, n_cn * 0.42 + n_en * 0.25 + 0.55)

    pill = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.20), Inches(0.27), Inches(width_in), Inches(0.80)
    )
    pill.fill.solid()
    pill.fill.fore_color.rgb = BLUE
    pill.line.fill.background()
    av = pill._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
    if av is not None:
        for c in list(av):
            av.remove(c)

    tb = slide.shapes.add_textbox(Inches(0.20), Inches(0.27), Inches(width_in), Inches(0.80))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.18)
    tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title_text
    r.font.size = Pt(27)
    r.font.color.rgb = WHITE
    rPr = r._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    etree.SubElement(rPr, qn("a:latin"), typeface="Times New Roman")
    etree.SubElement(rPr, qn("a:ea"), typeface="黑体")
    etree.SubElement(rPr, qn("a:cs"), typeface="Times New Roman")

    if subtitle:
        sx = 0.20 + width_in + 0.24
        sw = max(5.0, 11.70 - sx)  # keep clear of top-right NEU logo
        stb = slide.shapes.add_textbox(Inches(sx), Inches(0.36), Inches(sw), Inches(0.62))
        stf = stb.text_frame
        stf.word_wrap = True
        stf.vertical_anchor = MSO_ANCHOR.MIDDLE
        sp = stf.paragraphs[0]
        sr = sp.add_run()
        sr.text = subtitle
        sr.font.size = Pt(13.2 if len(subtitle) > 42 else 14)
        sr.font.color.rgb = BLACK
        srPr = sr._r.get_or_add_rPr()
        srPr.set("lang", "zh-CN")
        srPr.set("altLang", "en-US")
        _set_run_fonts(srPr, ea_font="黑体", latin_font="Times New Roman")


def add_card(slide, x, y, w, h, bg=CARD_BG, border=CARD_BORDER, border_pt=1.0, adj=2800):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = bg
    sh.line.color.rgb = border
    sh.line.width = Pt(border_pt)
    if adj is not None:
        av = sh._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
        if av is not None:
            for c in list(av):
                av.remove(c)
            etree.SubElement(av, qn("a:gd"), name="adj", fmla=f"val {adj}")
    return sh


def add_accent_bar(slide, x, y, h=0.24, w=0.065, color=BLUE):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def add_text(slide, x, y, w, h, runs, size=14, color=BLACK, bold=False,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.18,
             margin=(0.04, 0.02, 0.04, 0.02), ea_font="华文宋体"):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left, tf.margin_top = Inches(margin[0]), Inches(margin[1])
    tf.margin_right, tf.margin_bottom = Inches(margin[2]), Inches(margin[3])
    paras = [[(runs, {})]] if isinstance(runs, str) else runs
    for pi, para in enumerate(paras):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if isinstance(para, str):
            para = [(para, {})]
        for seg in para:
            txt, kw = (seg, {}) if isinstance(seg, str) else seg
            c, b = _norm_color_bold(kw.get("color", color), kw.get("bold", bold))
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(kw.get("size", size))
            r.font.bold = b
            r.font.italic = kw.get("italic", False)
            r.font.color.rgb = c
            rPr = r._r.get_or_add_rPr()
            rPr.set("lang", "zh-CN")
            rPr.set("altLang", "en-US")
            _set_run_fonts(rPr, ea_font=kw.get("ea_font", ea_font), latin_font="Times New Roman")
    return tb


def add_section_heading(slide, x, y, w, text: str, size=15.5):
    add_accent_bar(slide, x, y + 0.04, 0.24, w=0.065, color=BLUE)
    add_text(slide, x + 0.13, y, w - 0.13, 0.34, text, size=size, color=BLACK, bold=True, margin=(0, 0, 0, 0), ea_font="黑体")


def add_omml(slide, omml_xml_str: str, x, y, w, h, pt_size=15, color_hex="000000", align="ctr", name="Equation"):
    """Embed native editable PowerPoint OMML equation (<m:oMathPara>) into slide."""
    global _EQ_COUNTER
    _EQ_COUNTER += 1
    sz_str = str(int(round(pt_size * 100)))
    omml_para = deepcopy(etree.fromstring(omml_xml_str.encode("utf-8")))
    for mcjc in omml_para.findall(f".//{{{M_NS}}}mcJc"):
        if mcjc.get(f"{{{M_NS}}}val") == "center":
            mcjc.set(f"{{{M_NS}}}val", "left")
    # Prevent nested \sum / \prod from inflating disproportionately in PowerPoint
    for nary in omml_para.findall(f".//{{{M_NS}}}nary"):
        naryPr = nary.find(f"{{{M_NS}}}naryPr")
        if naryPr is None:
            naryPr = etree.Element(f"{{{M_NS}}}naryPr")
            nary.insert(0, naryPr)
        grow = naryPr.find(f"{{{M_NS}}}grow")
        if grow is None:
            grow = etree.Element(f"{{{M_NS}}}grow")
            # Insert after limLoc if present, else after chr, else at 0
            pos = 0
            for child in naryPr:
                if child.tag in (f"{{{M_NS}}}chr", f"{{{M_NS}}}limLoc"):
                    pos += 1
            naryPr.insert(pos, grow)
        grow.set(f"{{{M_NS}}}val", "0")
    jc_val = "left" if align == "l" else ("right" if align == "r" else "centerGroup")
    if omml_para.find(f"{{{M_NS}}}oMathParaPr") is None:
        ppr = etree.Element(f"{{{M_NS}}}oMathParaPr")
        etree.SubElement(ppr, f"{{{M_NS}}}jc", {f"{{{M_NS}}}val": jc_val})
        omml_para.insert(0, ppr)
    for mr in omml_para.findall(f".//{{{M_NS}}}r"):
        for old in mr.findall(f"{{{A_NS}}}rPr"):
            mr.remove(old)
        arpr = etree.Element(f"{{{A_NS}}}rPr", lang="en-US", altLang="zh-CN", sz=sz_str)
        sf = etree.SubElement(arpr, f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color_hex)
        etree.SubElement(arpr, f"{{{A_NS}}}latin", typeface="Cambria Math")
        etree.SubElement(arpr, f"{{{A_NS}}}cs", typeface="Cambria Math")
        mrpr = mr.find(f"{{{M_NS}}}rPr")
        mr.insert((list(mr).index(mrpr) + 1) if mrpr is not None else 0, arpr)

    ac = etree.Element(f"{{{MC_NS}}}AlternateContent", nsmap={"mc": MC_NS})
    choice = etree.SubElement(ac, f"{{{MC_NS}}}Choice", nsmap={"a14": A14_NS}, Requires="a14")
    sp = etree.SubElement(choice, f"{{{P_NS}}}sp")
    nv = etree.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    etree.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(_EQ_COUNTER), name=name)
    etree.SubElement(nv, f"{{{P_NS}}}cNvSpPr", txBox="1")
    etree.SubElement(nv, f"{{{P_NS}}}nvPr")
    spPr = etree.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = etree.SubElement(spPr, f"{{{A_NS}}}xfrm")
    etree.SubElement(xf, f"{{{A_NS}}}off", x=str(emu(x)), y=str(emu(y)))
    etree.SubElement(xf, f"{{{A_NS}}}ext", cx=str(emu(w)), cy=str(emu(h)))
    etree.SubElement(etree.SubElement(spPr, f"{{{A_NS}}}prstGeom", prst="rect"), f"{{{A_NS}}}avLst")
    etree.SubElement(spPr, f"{{{A_NS}}}noFill")
    txBody = etree.SubElement(sp, f"{{{P_NS}}}txBody")
    bp = etree.SubElement(txBody, f"{{{A_NS}}}bodyPr", wrap="none", rtlCol="0",
                          lIns="0", tIns="0", rIns="0", bIns="0", anchor="ctr")
    etree.SubElement(bp, f"{{{A_NS}}}spAutoFit")
    etree.SubElement(txBody, f"{{{A_NS}}}lstStyle")
    ap = etree.SubElement(txBody, f"{{{A_NS}}}p")
    apPr = etree.SubElement(ap, f"{{{A_NS}}}pPr", algn=align)
    etree.SubElement(etree.SubElement(apPr, f"{{{A_NS}}}defRPr", sz=sz_str), f"{{{A_NS}}}latin", typeface="Cambria Math")
    etree.SubElement(ap, f"{{{A14_NS}}}m").append(omml_para)
    slide.shapes._spTree.append(ac)
    return ac


def add_picture_fit(slide, img_path: str, x, y, max_w, max_h, caption: str = None, cap_h=0.28, cap_size=11.5):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    img_max_h = max_h - (cap_h if caption else 0)
    if max_w / img_max_h > ratio:
        h = img_max_h; w = h * ratio
    else:
        w = max_w; h = w / ratio
    px = x + (max_w - w) / 2.0
    py = y + (img_max_h - h) / 2.0
    pic = slide.shapes.add_picture(img_path, Inches(px), Inches(py), width=Inches(w), height=Inches(h))
    if caption:
        add_text(slide, x, py + h + 0.03, max_w, cap_h, caption, size=cap_size,
                 color=BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    return pic


def set_cell_border(cell, top=None, bottom=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for side, spec in [("lnT", top), ("lnB", bottom), ("lnL", None), ("lnR", None)]:
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)
        if spec is None:
            etree.SubElement(etree.SubElement(tcPr, qn(f"a:{side}"), w="0"), qn("a:noFill"))
        else:
            w_pt, clr = spec
            ln = etree.SubElement(tcPr, qn(f"a:{side}"), w=str(int(w_pt * 12700)))
            etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr"), val=clr)


def insert_new_slides_after(prs, orig_count: int, after_1based: int):
    """Move slides appended after orig_count to immediately after 1-based slide index."""
    sldIdLst = prs.slides._sldIdLst
    new_ids = list(sldIdLst)[orig_count:]
    for el in new_ids:
        sldIdLst.remove(el)
    for offset, el in enumerate(new_ids):
        sldIdLst.insert(after_1based + offset, el)
