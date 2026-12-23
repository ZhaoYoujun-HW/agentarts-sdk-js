#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Apply the OfficeEval pilot-68615-r2 Word requirements to input/WORD.docx.

The script rewrites the OOXML package in place with lxml so that properties
python-docx does not expose (gradient text fill, text shadow / reflection /
glow / 3D effects, text outline, page grid, multi-column sections, drop cap,
picture bullets, built-in style, cover page, picture watermark, table shading
and borders) can be expressed directly.

Usage:  python3 build.py [src.docx] [dst.docx]
"""
import copy
import os
import sys
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
VML = "urn:schemas-microsoft-com:vml"
OFFICE = "urn:schemas-microsoft-com:office:office"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"

NSDECL = (
    'xmlns:w="%s" xmlns:r="%s" xmlns:w14="%s" xmlns:v="%s" xmlns:o="%s" '
    'xmlns:wp="%s" xmlns:xml="%s"'
    % (W, R, W14, VML, OFFICE, WP, XML)
)


def qn(tag):
    return "{%s}%s" % (W, tag)


def qn14(tag):
    return "{%s}%s" % (W14, tag)


def frag(xml):
    """Parse a fragment declaring every namespace we need."""
    root = etree.fromstring(("<root %s>%s</root>" % (NSDECL, xml)).encode("utf-8"))
    return root[0]


# ---------------------------------------------------------------------------
# ECMA-376 child order tables (Word rejects out-of-order children)
# ---------------------------------------------------------------------------
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath",
]
TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
]
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]
TBLBORDERS_ORDER = ["top", "left", "bottom", "right", "insideH", "insideV"]


def _idx(order, tag):
    return order.index(tag) if tag in order else len(order)


def put_el(parent, tag, el, order):
    for e in parent.findall(qn(tag)):
        parent.remove(e)
    i = _idx(order, tag)
    pos = len(parent)
    for j, ch in enumerate(parent):
        if _idx(order, etree.QName(ch).localname) > i:
            pos = j
            break
    parent.insert(pos, el)
    return el


def put(parent, tag, attrs=None, order=PPR_ORDER, text=None):
    el = etree.Element(qn(tag))
    for k, v in (attrs or {}).items():
        el.set(qn(k), v)
    if text is not None:
        el.text = text
    return put_el(parent, tag, el, order)


def get_or_add(parent, tag, order=PPR_ORDER):
    el = parent.find(qn(tag))
    if el is None:
        el = etree.Element(qn(tag))
        put_el(parent, tag, el, order)
    return el


def get_or_add_rpr(el):
    """Return (rPr) for a w:r or w:p element, creating/ordering it."""
    r = el.find(qn("rPr"))
    if r is not None:
        return r
    r = etree.Element(qn("rPr"))
    if etree.QName(el).localname == "p":
        pPr = el.find(qn("pPr"))
        if pPr is None:
            pPr = etree.Element(qn("pPr"))
            el.insert(0, pPr)
        put_el(pPr, "rPr", r, PPR_ORDER)
    else:
        el.insert(0, r)
    return r


def set_rfonts(rpr, ascii_=None, eastAsia=None, hAnsi=None, hint=None):
    rf = rpr.find(qn("rFonts"))
    if rf is None:
        rf = etree.Element(qn("rFonts"))
        put_el(rpr, "rFonts", rf, RPR_ORDER)
    for attr in list(rf.attrib):
        # drop theme references so explicit fonts win
        if etree.QName(attr).localname.endswith("Theme"):
            del rf.attrib[attr]
    if ascii_ is not None:
        rf.set(qn("ascii"), ascii_)
    if hAnsi is not None:
        rf.set(qn("hAnsi"), hAnsi)
    if eastAsia is not None:
        rf.set(qn("eastAsia"), eastAsia)
    if hint is not None:
        rf.set(qn("hint"), hint)


def set_size(rpr, halfpoints):
    put(rpr, "sz", {"val": str(halfpoints)}, RPR_ORDER)
    put(rpr, "szCs", {"val": str(halfpoints)}, RPR_ORDER)


def iter_runs(p):
    return p.findall(qn("r"))


# ---------------------------------------------------------------------------
# text helpers
# ---------------------------------------------------------------------------
def para_text(p):
    out = []
    for r in p.iter(qn("r")):
        for node in r.iter():
            ln = etree.QName(node).localname
            if ln == "t":
                out.append(node.text or "")
            elif ln == "tab":
                out.append("\t")
            elif ln == "br":
                out.append("\n")
    return "".join(out)


def load_parts(path):
    z = zipfile.ZipFile(path, "r")
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    return parts


def write_parts(parts, path):
    order = ["[Content_Types].xml", "_rels/.rels"]
    names = order + [n for n in parts if n not in order]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, parts[n])


# ---------------------------------------------------------------------------
# w14 text effects
# ---------------------------------------------------------------------------
def add_text_fill_gradient(rpr):
    # 预设渐变: 径向渐变-个性色2 / 矩形 / 从中心 / 光圈透明度50% / 亮度10%
    xml = (
        '<w14:textFill><w14:gradFill>'
        '<w14:gsLst>'
        '<w14:gs w14:pos="0"><w14:schemeClr w14:val="accent2">'
        '<w14:alpha w14:val="50000"/>'
        '<w14:lumMod w14:val="90000"/><w14:lumOff w14:val="10000"/>'
        '</w14:schemeClr></w14:gs>'
        '<w14:gs w14:pos="23000"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="89000"/></w14:schemeClr></w14:gs>'
        '<w14:gs w14:pos="69000"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="75000"/></w14:schemeClr></w14:gs>'
        '<w14:gs w14:pos="97000"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="70000"/></w14:schemeClr></w14:gs>'
        '</w14:gsLst>'
        '<w14:path w14:path="rect">'
        '<w14:fillToRect w14:l="50000" w14:t="50000" '
        'w14:r="50000" w14:b="50000"/>'
        '</w14:path>'
        '</w14:gradFill></w14:textFill>'
    )
    rpr.append(frag(xml))


def add_text_shadow(rpr):
    # 预设 外部/偏移：右下斜, 黄色(标准色), 距离20磅 (254000 EMU)
    xml = (
        '<w14:shadow w14:blurRad="50800" w14:dist="254000" w14:dir="2700000" '
        'w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">'
        '<w14:srgbClr w14:val="FFFF00"><w14:alpha w14:val="60000"/></w14:srgbClr>'
        '</w14:shadow>'
    )
    rpr.append(frag(xml))


def add_text_reflection(rpr):
    # 映像变体/紧密映像：8pt 偏移量
    xml = (
        '<w14:reflection w14:blurRad="6350" w14:stA="50000" w14:stPos="0" '
        'w14:endA="300" w14:endPos="50000" w14:dist="60007" w14:dir="5400000" '
        'w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" '
        'w14:kx="0" w14:ky="0" w14:algn="bl" w14:rotWithShape="0"/>'
    )
    rpr.append(frag(xml))


def add_text_outline(rpr, width_emu, scheme=None, srgb=None):
    if scheme is not None:
        fill = '<w14:schemeClr w14:val="%s"><w14:lumMod w14:val="50000"/></w14:schemeClr>' % scheme
    else:
        fill = '<w14:srgbClr w14:val="%s"/>' % srgb
    xml = (
        '<w14:textOutline w14:w="%d" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr">'
        '<w14:solidFill>%s</w14:solidFill>'
        '<w14:prstDash w14:val="solid"/>'
        '</w14:textOutline>' % (width_emu, fill)
    )
    rpr.append(frag(xml))


def add_text_glow(rpr, rad_emu, scheme):
    # 发光：11磅；水绿色，个性色5
    xml = (
        '<w14:glow w14:rad="%d"><w14:schemeClr w14:val="%s">'
        '<w14:alpha w14:val="60000"/><w14:satMod w14:val="175000"/>'
        '</w14:schemeClr></w14:glow>' % (rad_emu, scheme)
    )
    rpr.append(frag(xml))


def add_text_3d(rpr):
    # 三维格式：底部棱台 relaxedInset(松散嵌入) 高15磅；红色深度10磅；
    # 紫色曲面图1磅；材料线框
    xml = (
        '<w14:props3d w14:extrusionH="127000" w14:contourW="12700" '
        'w14:prstMaterial="legacyWireframe">'
        '<w14:bevelB w14:w="38100" w14:h="190500" w14:prst="relaxedInset"/>'
        '<w14:extrusionClr><w14:srgbClr w14:val="FF0000"/></w14:extrusionClr>'
        '<w14:contourClr><w14:srgbClr w14:val="7030A0"/></w14:contourClr>'
        '</w14:props3d>'
    )
    rpr.append(frag(xml))


# ---------------------------------------------------------------------------
# section properties
# ---------------------------------------------------------------------------
def build_sectpr(cols=None, sect_type=None, header_rid=None):
    sp = etree.Element(qn("sectPr"))
    if header_rid:
        sp.append(frag('<w:headerReference w:type="default" r:id="%s"/>' % header_rid))
    if sect_type:
        sp.append(frag('<w:type w:val="%s"/>' % sect_type))
    sp.append(frag('<w:pgSz w:w="11906" w:h="16838"/>'))
    sp.append(frag(
        '<w:pgMar w:top="1701" w:right="1418" w:bottom="1701" w:left="1418" '
        'w:header="1134" w:footer="1134" w:gutter="1134"/>'))
    if cols is None:
        sp.append(frag('<w:cols w:space="425"/>'))
    else:
        sp.append(cols)
    sp.append(frag('<w:docGrid w:type="linesAndChars" w:linePitch="353" '
                   'w:charSpace="2139"/>'))
    return sp


def two_cols():
    return frag(
        '<w:cols w:num="2" w:sep="1" w:equalWidth="0" w:space="676">'
        '<w:col w:w="3300" w:space="676"/>'
        '<w:col w:w="3960"/>'
        '</w:cols>')


# ---------------------------------------------------------------------------
# cover page
# ---------------------------------------------------------------------------
def cover_para(text, size, bold=False, color="404040", before=0, after=0,
               jc="center", line=None):
    p = frag('<w:p><w:pPr><w:jc w:val="%s"/></w:pPr></w:p>' % jc)
    pPr = p.find(qn("pPr"))
    sp_attrs = 'w:before="%d" w:after="%d"' % (before, after)
    if line is not None:
        sp_attrs += ' w:line="%d" w:lineRule="auto"' % line
    put(pPr, "spacing", None or {}, PPR_ORDER)
    # replace with explicit attrs
    sp = pPr.find(qn("spacing"))
    for k, v in [("before", str(before)), ("after", str(after))]:
        sp.set(qn(k), v)
    if line is not None:
        sp.set(qn("line"), str(line))
        sp.set(qn("lineRule"), "auto")
    r = etree.SubElement(p, qn("r"))
    rPr = etree.SubElement(r, qn("rPr"))
    set_rfonts(rPr, ascii_="Times New Roman", hAnsi="Times New Roman",
               eastAsia="宋体")
    if bold:
        put(rPr, "b", {}, RPR_ORDER)
        put(rPr, "bCs", {}, RPR_ORDER)
    put(rPr, "color", {"val": color}, RPR_ORDER)
    set_size(rPr, size)
    t = etree.SubElement(r, qn("t"))
    t.set("{%s}space" % XML, "preserve")
    t.text = text
    return p


def cover_rule():
    """A decorative double rule used as the filigree divider."""
    p = frag('<w:p><w:pPr><w:pBdr>'
             '<w:bottom w:val="double" w:sz="6" w:space="1" w:color="A6A6A6"/>'
             '</w:pBdr><w:jc w:val="center"/></w:pPr>'
             '<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>'
             '</w:p>')
    return p


def _esc(s):
    from xml.sax.saxutils import escape
    return escape(s)


def _cover_rpr(size, bold=False, color="404040"):
    b = '<w:b/><w:bCs/>' if bold else ''
    return ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
            'w:eastAsia="宋体"/><w:color w:val="%s"/><w:sz w:val="%d"/>'
            '<w:szCs w:val="%d"/>%s</w:rPr>' % (color, size, size, b))


def _cover_inner_para(text, size, bold=False, color="404040", jc="center"):
    return ('<w:p><w:pPr><w:jc w:val="%s"/></w:pPr><w:r>%s'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p>'
            % (jc, _cover_rpr(size, bold, color), _esc(text)))


def _cover_cc(alias, text, size, bold=False, color="404040", jc="center"):
    """A block-level content control (一级控件) holding one paragraph."""
    global _CC_ID
    _CC_ID += 1
    xml = (
        '<w:sdt><w:sdtPr><w:alias w:val="%s"/><w:tag w:val="%s"/>'
        '<w:id w:val="%d"/><w:text/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>'
        % (_esc(alias), _esc(alias), _CC_ID,
           _cover_inner_para(text, size, bold, color, jc)))
    return frag(xml)


_CC_ID = 2000000000


def build_cover(title, subtitle, date_txt, company, address):
    ps = []
    for _ in range(4):
        ps.append(cover_para(" ", 24, before=0, after=0))
    ps.append(_cover_cc("标题", title, 52, bold=True, color="1F3864"))
    ps.append(cover_rule())
    ps.append(_cover_cc("副标题", subtitle, 32, color="595959"))
    for _ in range(6):
        ps.append(cover_para(" ", 24, before=0, after=0))
    ps.append(_cover_cc("日期", date_txt, 24))
    ps.append(_cover_cc("公司", company, 24))
    ps.append(_cover_cc("地址", address, 24))
    ps.append(cover_para(" ", 24, before=0, after=0))
    return ps


# ---------------------------------------------------------------------------
# main build
# ---------------------------------------------------------------------------
def set_para_body(pPr, first_line_chars=0):
    """Body paragraph spacing/indent used for paragraphs 1..4 of requirement 3."""
    sp = etree.Element(qn("spacing"))
    sp.set(qn("before"), "0")
    sp.set(qn("after"), "144")
    sp.set(qn("afterLines"), "60")
    sp.set(qn("line"), "276")
    sp.set(qn("lineRule"), "auto")
    put_el(pPr, "spacing", sp, PPR_ORDER)
    ind = etree.Element(qn("ind"))
    ind.set(qn("left"), "63")
    ind.set(qn("leftChars"), "30")
    ind.set(qn("right"), "63")
    ind.set(qn("rightChars"), "30")
    if first_line_chars:
        ind.set(qn("firstLine"), str(first_line_chars * 21))
        ind.set(qn("firstLineChars"), str(first_line_chars * 100))
    put_el(pPr, "ind", ind, PPR_ORDER)


def build(src, dst):
    parts = load_parts(src)

    doc = etree.fromstring(parts["word/document.xml"])
    body = doc.find(qn("body"))
    children = list(body)
    paras = [c for c in children if etree.QName(c).localname == "p"]
    tbl = [c for c in children if etree.QName(c).localname == "tbl"][0]
    final_sectpr = body.find(qn("sectPr"))

    P = paras  # 15 paragraphs, indexes as inspected

    # =====================================================================
    # 1) TITLE paragraph (P0): style heading 5 + font + effects
    # =====================================================================
    title = P[0]
    tpPr = title.find(qn("pPr"))
    if tpPr is None:
        tpPr = etree.Element(qn("pPr"))
        title.insert(0, tpPr)
    put(tpPr, "pStyle", {"val": "5"}, PPR_ORDER)
    put(tpPr, "jc", {"val": "center"}, PPR_ORDER)
    sp = etree.Element(qn("spacing"))
    sp.set(qn("before"), "60")
    sp.set(qn("after"), "60")
    sp.set(qn("line"), "276")
    sp.set(qn("lineRule"), "auto")
    put_el(tpPr, "spacing", sp, PPR_ORDER)
    # remove per-paragraph rPr defaults so runs control formatting
    for r in iter_runs(title):
        rpr = get_or_add_rpr(r)
        set_rfonts(rpr, ascii_="黑体", hAnsi="黑体", eastAsia="黑体")
        set_size(rpr, 30)  # 小三 = 15pt
        add_text_fill_gradient(rpr)
        add_text_shadow(rpr)
        add_text_reflection(rpr)

    # =====================================================================
    # 2) BODY paragraph 1 (P1): 10.5 宋体 + outline + drop cap 2 lines
    # =====================================================================
    p1 = P[1]
    p1_text = para_text(p1)
    # take first visible char for the drop cap
    first_char = p1_text[0]
    rest_text = p1_text[1:]

    def body_run_rpr(rpr, outline=False):
        set_rfonts(rpr, ascii_="宋体", hAnsi="宋体", eastAsia="宋体")
        set_size(rpr, 21)
        if outline:
            add_text_outline(rpr, 8890, scheme="bg2")

    # --- drop cap paragraph ---
    dc_p = frag(
        '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="2" w:hSpace="113" '
        'w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>'
        '<w:jc w:val="left"/></w:pPr></w:p>')
    dc_r = etree.SubElement(dc_p, qn("r"))
    dc_rPr = etree.SubElement(dc_r, qn("rPr"))
    set_rfonts(dc_rPr, ascii_="宋体", hAnsi="宋体", eastAsia="宋体")
    set_size(dc_rPr, 42)  # 2 lines tall (~21pt)
    add_text_outline(dc_rPr, 8890, scheme="bg2")
    dc_t = etree.SubElement(dc_r, qn("t"))
    dc_t.text = first_char

    # --- rest of paragraph 1 ---
    rest_p = frag('<w:p><w:pPr></w:pPr></w:p>')
    rest_pPr = rest_p.find(qn("pPr"))
    put(rest_pPr, "widowControl", {"val": "0"}, PPR_ORDER)
    put(rest_pPr, "jc", {"val": "left"}, PPR_ORDER)
    set_para_body(rest_pPr, first_line_chars=0)
    rest_r = etree.SubElement(rest_p, qn("r"))
    rest_rPr = etree.SubElement(rest_r, qn("rPr"))
    body_run_rpr(rest_rPr, outline=True)
    rest_t = etree.SubElement(rest_r, qn("t"))
    rest_t.set("{%s}space" % XML, "preserve")
    rest_t.text = rest_text

    # placeholder: we will re-insert dc_p + rest_p in place of p1 later
    p1_index = list(body).index(p1)

    # =====================================================================
    # 3) BODY paragraphs P1..P4 typography (P2,P3 also column + first line)
    #    P4 typography.  P2,P3 get first-line indent 2 chars.
    # =====================================================================
    def set_body_typography(p, first_line_chars=0):
        pPr = get_or_add_ppr(p)
        set_para_body(pPr, first_line_chars)
        for r in iter_runs(p):
            rpr = get_or_add_rpr(r)
            body_run_rpr(rpr, outline=False)

    for idx in (2, 3):
        set_body_typography(P[idx], first_line_chars=2)
    set_body_typography(P[4], first_line_chars=0)

    # =====================================================================
    # 4) BULLETS
    #    P6,P7 -> picture bullet (Tulips)
    #    P9,P10,P11 -> Wingdings smiley bullet
    # =====================================================================
    for idx in (6, 7):
        pPr = get_or_add_ppr(P[idx])
        put(pPr, "numPr", {}, PPR_ORDER)
        numPr = pPr.find(qn("numPr"))
        numPr.append(frag('<w:ilvl w:val="0"/>'))
        numPr.append(frag('<w:numId w:val="%d"/>' % NUM_TULIPS))
        ind = etree.Element(qn("ind"))
        ind.set(qn("left"), "420")
        ind.set(qn("hanging"), "360")
        put_el(pPr, "ind", ind, PPR_ORDER)
    for idx in (9, 10, 11):
        pPr = get_or_add_ppr(P[idx])
        put(pPr, "numPr", {}, PPR_ORDER)
        numPr = pPr.find(qn("numPr"))
        numPr.append(frag('<w:ilvl w:val="0"/>'))
        numPr.append(frag('<w:numId w:val="%d"/>' % NUM_SMILEY))
        ind = etree.Element(qn("ind"))
        ind.set(qn("left"), "420")
        ind.set(qn("hanging"), "360")
        put_el(pPr, "ind", ind, PPR_ORDER)

    # =====================================================================
    # 5) CAPTION P13: page break + 四号 bold + 3D text effect
    # =====================================================================
    cap = P[13]
    capPr = cap.find(qn("pPr"))
    if capPr is None:
        capPr = etree.Element(qn("pPr"))
        cap.insert(0, capPr)
    put(capPr, "pageBreakBefore", {}, PPR_ORDER)
    for r in iter_runs(cap):
        rpr = get_or_add_rpr(r)
        set_rfonts(rpr, ascii_="宋体", hAnsi="宋体", eastAsia="宋体")
        set_size(rpr, 28)  # 四号 14pt
        put(rpr, "b", {}, RPR_ORDER)
        put(rpr, "bCs", {}, RPR_ORDER)
        add_text_3d(rpr)

    # =====================================================================
    # 6) TABLE: shading + side-column borders + glow on red words
    # =====================================================================
    apply_table(tbl)

    # remove opaque white paragraph shading so the watermark remains visible
    for child in list(body):
        if etree.QName(child).localname != "p":
            continue
        pPr = child.find(qn("pPr"))
        if pPr is None:
            continue
        shd = pPr.find(qn("shd"))
        if shd is not None and (shd.get(qn("fill")) or "").upper() == "FFFFFF":
            pPr.remove(shd)

    # =====================================================================
    # 7) Assemble body: cover + replace P1 with dropcap+rest + sections
    # =====================================================================
    # --- replace original p1 with dc_p + rest_p ---
    body.remove(p1)
    # find reference: insert where p1 used to be (before next child)
    # recompute children; p1 was removed, locate P2 (old P2) position
    # We inserted nothing yet; insert dc/rest right before old P[2] element
    anchors = list(body)
    p2_el = P[2]
    pos = anchors.index(p2_el)
    body.insert(pos, rest_p)
    body.insert(pos, dc_p)  # after this order: dc_p, rest_p, P2

    # --- cover paragraphs prepended ---
    cover = build_cover(
        title="大学智慧校园实践",
        subtitle="智慧校园",
        date_txt="2020年9月10日",
        company="NCRE",
        address="北京市海淀区甲5号",
    )
    # last cover paragraph carries the cover-section sectPr (next page)
    cover_sect = build_sectpr(cols=None, sect_type="nextPage", header_rid=HEADER_RID)
    last_cover = cover[-1]
    last_cover_pPr = get_or_add_ppr(last_cover)
    last_cover_pPr.append(cover_sect)

    for i, cp in enumerate(cover):
        body.insert(i, cp)

    # --- section break on rest_p (ends single-column body section 2) ---
    rest_pPr = get_or_add_ppr(rest_p)
    rest_pPr.append(build_sectpr(cols=None, sect_type="nextPage", header_rid=HEADER_RID))

    # --- section break on P3 (ends the two-column section) ---
    p3Pr = get_or_add_ppr(P[3])
    p3Pr.append(build_sectpr(cols=two_cols(), sect_type="continuous", header_rid=HEADER_RID))

    # --- final sectPr: rebuild with our page setup ---
    new_final = build_sectpr(cols=None, sect_type="continuous", header_rid=HEADER_RID)
    body.replace(final_sectpr, new_final)

    parts["word/document.xml"] = etree.tostring(
        doc, xml_declaration=True, encoding="UTF-8", standalone=True)

    # =====================================================================
    # 8) styles: add Heading 5 ("标题5")
    # =====================================================================
    add_heading5_style(parts)

    # =====================================================================
    # 9) numbering: picture bullet (Tulips) + Wingdings smiley
    # =====================================================================
    add_numbering(parts, src)

    # =====================================================================
    # 10) header with picture watermark (keep name WORD.docx)
    # =====================================================================
    add_header_watermark(parts, src)

    # =====================================================================
    # 11) document properties
    # =====================================================================
    set_doc_props(parts)

    write_parts(parts, dst)
    print("wrote", dst)


# globals filled in for numIds / header rid
NUM_TULIPS = 100
NUM_SMILEY = 101
HEADER_RID = "rIdHdr1"


def get_or_add_ppr(p):
    pPr = p.find(qn("pPr"))
    if pPr is None:
        pPr = etree.Element(qn("pPr"))
        p.insert(0, pPr)
    return pPr


def apply_table(tbl):
    rows = tbl.findall(qn("tr"))
    # content-cell shading keyed by row index
    shd_map = {
        # kind, pct-val, fill, themeColor, tint, shade
        0: ('pct', 'pct10', 'FFFFFF', 'background1', None, None),
        1: ('clear', None, 'FDE9D9', 'accent6', '33', None),      # orange accent6 lighter 80%
        2: ('clear', None, 'F2F2F2', 'background1', None, 'F2'),  # white bg1 darker 5%
        4: ('clear', None, 'EEECE1', 'background2', None, None),  # tan background2
    }
    side_grid_cols = {1, 18, 19}
    for ri, tr in enumerate(rows):
        gridpos = 0
        for tc in tr.findall(qn("tc")):
            tcPr = tc.find(qn("tcPr"))
            if tcPr is None:
                tcPr = etree.Element(qn("tcPr"))
                tc.insert(0, tcPr)
            gs = tcPr.find(qn("gridSpan"))
            span = int(gs.get(qn("val"))) if gs is not None else 1
            start = gridpos
            gridpos += span
            # borders for the three side columns
            if start in side_grid_cols and span == 1:
                tb = etree.Element(qn("tcBorders"))
                for side in ("top", "left", "bottom", "right"):
                    e = etree.Element(qn(side))
                    e.set(qn("val"), "single")
                    e.set(qn("sz"), "4")
                    e.set(qn("space"), "0")
                    e.set(qn("color"), "auto")
                    tb.append(e)
                put_el(tcPr, "tcBorders", tb, TCPR_ORDER)
            # content cell shading (tc index 2 of rows 0,1,2,4)
            if ri in shd_map and start == 2:
                kind, pval, fill, theme, tint, shade = shd_map[ri]
                if kind == 'pct':
                    attrs = 'w:val="%s" w:color="auto" w:fill="%s"' % (pval, fill)
                    if theme:
                        attrs += ' w:themeFill="%s"' % theme
                    shd = frag('<w:shd %s/>' % attrs)
                else:
                    attrs = 'w:val="clear" w:color="auto" w:fill="%s"' % fill
                    if theme:
                        attrs += ' w:themeFill="%s"' % theme
                    if tint:
                        attrs += ' w:themeFillTint="%s"' % tint
                    if shade:
                        attrs += ' w:themeFillShade="%s"' % shade
                    shd = frag('<w:shd %s/>' % attrs)
                put_el(tcPr, "shd", shd, TCPR_ORDER)
            # glow on the red "智慧xx" words (first grid column)
            if start == 0:
                for r in tc.iter(qn("r")):
                    rpr = get_or_add_rpr(r)
                    col = rpr.find(qn("color"))
                    if col is not None and (col.get(qn("val")) or "").upper() == "FF0000":
                        add_text_glow(rpr, 139700, "accent5")  # 11pt


def add_heading5_style(parts):
    styles = etree.fromstring(parts["word/styles.xml"])
    have = {s.get(qn("styleId")) for s in styles.findall(qn("style"))}
    if "5" not in have:
        xml = (
            '<w:style w:type="paragraph" w:styleId="5">'
            '<w:name w:val="标题5"/>'
            '<w:aliases w:val="标题 5,标题5,Heading 5"/>'
            '<w:basedOn w:val="a"/><w:next w:val="a"/>'
            '<w:uiPriority w:val="9"/><w:qFormat/>'
            '<w:pPr><w:keepNext/><w:keepLines/>'
            '<w:spacing w:before="60" w:after="60" w:line="276" w:lineRule="auto"/>'
            '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
            '<w:jc w:val="center"/><w:outlineLvl w:val="4"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/>'
            '<w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>'
            '</w:style>'
        )
        styles.append(frag(xml))
    parts["word/styles.xml"] = etree.tostring(
        styles, xml_declaration=True, encoding="UTF-8", standalone=True)


def add_numbering(parts, src):
    num = etree.fromstring(parts["word/numbering.xml"])
    # add a fresh picture bullet for Tulips if not already present at id 1
    existing_pic_ids = {p.get(qn("numPicBulletId"))
                        for p in num.findall(qn("numPicBullet"))}
    tulips_pic_id = "1"
    if tulips_pic_id not in existing_pic_ids:
        pic = frag(
            '<w:numPicBullet w:numPicBulletId="1">'
            '<w:pict>'
            '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
            'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
            '<v:stroke joinstyle="miter"/>'
            '<v:formulas>'
            '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
            '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>'
            '<v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>'
            '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
            '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
            '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>'
            '</v:formulas>'
            '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
            '<o:lock v:ext="edit" aspectratio="t"/>'
            '</v:shapetype>'
            '<v:shape id="_x0000_i1101" type="#_x0000_t75" '
            'style="width:14pt;height:10.5pt" o:bullet="t">'
            '<v:imagedata r:id="rIdTulips" o:title="Tulips"/>'
            '</v:shape>'
            '</w:pict>'
            '</w:numPicBullet>'
        )
        # numPicBullet elements must come before abstractNum elements
        first_abs = num.find(qn("abstractNum"))
        idx = list(num).index(first_abs) if first_abs is not None else 0
        num.insert(idx, pic)

    # abstractNum for Tulips picture bullet
    if not any(a.get(qn("abstractNumId")) == "100" for a in num.findall(qn("abstractNum"))):
        abs_tulips = frag(
            '<w:abstractNum w:abstractNumId="100">'
            '<w:multiLevelType w:val="hybridMultilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
            '<w:lvlText w:val=""/><w:lvlPicBulletId w:val="1"/>'
            '<w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="420" w:hanging="360"/></w:pPr>'
            '</w:lvl></w:abstractNum>'
        )
        num.append(abs_tulips)
    # abstractNum for Wingdings smiley
    if not any(a.get(qn("abstractNumId")) == "101" for a in num.findall(qn("abstractNum"))):
        abs_smiley = frag(
            '<w:abstractNum w:abstractNumId="101">'
            '<w:multiLevelType w:val="hybridMultilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
            '<w:lvlText w:val="\uF04A"/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="420" w:hanging="360"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" '
            'w:eastAsia="Wingdings" w:hint="default"/></w:rPr>'
            '</w:lvl></w:abstractNum>'
        )
        num.append(abs_smiley)
    # num instances
    have_nums = {x.get(qn("numId")) for x in num.findall(qn("num"))}
    if "100" not in have_nums:
        num.append(frag('<w:num w:numId="100"><w:abstractNumId w:val="100"/></w:num>'))
    if "101" not in have_nums:
        num.append(frag('<w:num w:numId="101"><w:abstractNumId w:val="101"/></w:num>'))
    parts["word/numbering.xml"] = etree.tostring(
        num, xml_declaration=True, encoding="UTF-8", standalone=True)

    # numbering rels: add Tulips image
    rels = etree.fromstring(parts["word/_rels/numbering.xml.rels"])
    ids = {r.get("Id") for r in rels}
    if "rIdTulips" not in ids:
        rel = etree.SubElement(rels, "{%s}Relationship" % PKG)
        rel.set("Id", "rIdTulips")
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/"
                        "2006/relationships/image")
        rel.set("Target", "media/tulips.jpeg")
    parts["word/_rels/numbering.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # copy Tulips image into the media folder
    src_dir = os.path.dirname(os.path.abspath(src))
    tulips_path = os.path.join(src_dir, "Tulips.jpg")
    if os.path.exists(tulips_path):
        with open(tulips_path, "rb") as f:
            parts["word/media/tulips.jpeg"] = f.read()


def add_header_watermark(parts, src):
    src_dir = os.path.dirname(os.path.abspath(src))
    pic_path = os.path.join(src_dir, "picture1.jpg")
    with open(pic_path, "rb") as f:
        parts["word/media/watermark.jpeg"] = f.read()

    # picture1.jpg is 500x333 @96dpi -> 375x249.75pt.  80% scale -> 300 x 199.8pt
    w_pt = 300.0
    h_pt = 199.8
    style = ("position:absolute;margin-left:0;margin-top:0;"
             "width:%.1fpt;height:%.1fpt;z-index:-251657216;"
             "mso-position-horizontal:center;"
             "mso-position-horizontal-relative:margin;"
             "mso-position-vertical:center;"
             "mso-position-vertical-relative:margin" % (w_pt, h_pt))
    hdr = (
        '<w:hdr xmlns:w="%s" xmlns:r="%s" xmlns:v="%s" xmlns:o="%s">'
        '<w:p><w:pPr><w:pStyle w:val="a4"/></w:pPr>'
        '<w:r><w:rPr><w:noProof/></w:rPr>'
        '<w:pict>'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
        'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
        '<v:stroke joinstyle="miter"/>'
        '<v:formulas>'
        '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
        '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>'
        '<v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>'
        '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
        '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
        '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>'
        '</v:formulas>'
        '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
        '<o:lock v:ext="edit" aspectratio="t"/>'
        '</v:shapetype>'
        '<v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" '
        'type="#_x0000_t75" style="%s" o:allowincell="f">'
        '<v:imagedata r:id="rId1" o:title="picture1" gain="19661f" blacklevel="22938f"/>'
        '</v:shape>'
        '</w:pict>'
        '</w:r></w:p></w:hdr>'
        % (W, R, VML, OFFICE, style)
    )
    parts["word/header1.xml"] = hdr.encode("utf-8")

    # header relationships
    hdr_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/image" Target="media/watermark.jpeg"/>'
        '</Relationships>' % PKG
    )
    parts["word/_rels/header1.xml.rels"] = hdr_rels.encode("utf-8")

    # document rels -> header
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    ids = {r.get("Id") for r in rels}
    if HEADER_RID not in ids:
        rel = etree.SubElement(rels, "{%s}Relationship" % PKG)
        rel.set("Id", HEADER_RID)
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/"
                        "2006/relationships/header")
        rel.set("Target", "header1.xml")
    parts["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # content types -> header override
    ct = etree.fromstring(parts["[Content_Types].xml"])
    have = {o.get("PartName") for o in ct.findall("{%s}Override" % CT)}
    if "/word/header1.xml" not in have:
        ov = etree.SubElement(ct, "{%s}Override" % CT)
        ov.set("PartName", "/word/header1.xml")
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                              "wordprocessingml.header+xml")
    # ensure jpeg default covers our .jpeg media (already present, but be safe)
    defaults = {d.get("Extension") for d in ct.findall("{%s}Default" % CT)}
    if "jpeg" not in defaults:
        d = etree.SubElement(ct, "{%s}Default" % CT)
        d.set("Extension", "jpeg")
        d.set("ContentType", "image/jpeg")
    parts["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_doc_props(parts):
    core = etree.fromstring(parts["docProps/core.xml"])
    DC = "http://purl.org/dc/elements/1.1/"
    CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    def setel(tag, ns, text):
        el = core.find("{%s}%s" % (ns, tag))
        if el is None:
            el = etree.SubElement(core, "{%s}%s" % (ns, tag))
        el.text = text
    setel("title", DC, "大学智慧校园实践")
    setel("subject", DC, "智慧校园")
    setel("creator", DC, "NCRER")
    setel("lastModifiedBy", CP, "NCRER")
    parts["docProps/core.xml"] = etree.tostring(
        core, xml_declaration=True, encoding="UTF-8", standalone=True)

    app = etree.fromstring(parts["docProps/app.xml"])
    EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    comp = app.find("{%s}Company" % EP)
    if comp is None:
        comp = etree.SubElement(app, "{%s}Company" % EP)
    comp.text = "NCRE"
    parts["docProps/app.xml"] = etree.tostring(
        app, xml_declaration=True, encoding="UTF-8", standalone=True)


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    src = sys.argv[1] if len(sys.argv) > 1 else os.path.join(base_dir, "input", "WORD.docx")
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    build(src, dst)
