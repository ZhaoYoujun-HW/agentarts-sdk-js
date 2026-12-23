#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Apply the OfficeEval pilot-68615-r3 WORD.DOCX requirements in place.

python-docx does not expose most of the requested Word 2010 text effects
(gradient text fill, shadow, reflection, outline, 3-D format, glow), the
document grid, multi-column sections, drop cap, picture bullets, a built-in
cover page or a picture watermark, so this script rewrites the OOXML package
directly with lxml.

Usage: python3 build_word.py [src.docx] [dst.docx]
"""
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
    'xmlns:wp="%s" xmlns:xml="%s"' % (W, R, W14, VML, OFFICE, WP, XML)
)


def qn(tag):
    return "{%s}%s" % (W, tag)


def qn14(tag):
    return "{%s}%s" % (W14, tag)


def frag(xml):
    root = etree.fromstring(("<root %s>%s</root>" % (NSDECL, xml)).encode("utf-8"))
    return root[0]


# ECMA-376 child order tables (Word rejects out-of-order children).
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


def put(parent, tag, attrs=None, order=PPR_ORDER):
    el = etree.Element(qn(tag))
    for k, v in (attrs or {}).items():
        el.set(qn(k), v)
    return put_el(parent, tag, el, order)


def get_or_add_rpr(el):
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
# w14 text effects (Word 2010 run properties)
# ---------------------------------------------------------------------------
def add_text_fill_gradient(rpr):
    # 预设渐变 / 径向渐变-个性色2, 类型/矩形, 方向/从中心, 透明50%, 亮度10%
    xml = (
        '<w14:textFill><w14:gradFill>'
        '<w14:gsLst>'
        '<w14:gs w14:pos="0"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="100000"/><w14:lumOff w14:val="10000"/>'
        '<w14:alpha w14:val="50000"/></w14:schemeClr></w14:gs>'
        '<w14:gs w14:pos="50000"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="87000"/><w14:lumOff w14:val="13000"/>'
        '<w14:alpha w14:val="50000"/></w14:schemeClr></w14:gs>'
        '<w14:gs w14:pos="100000"><w14:schemeClr w14:val="accent2">'
        '<w14:lumMod w14:val="70000"/><w14:lumOff w14:val="10000"/>'
        '<w14:alpha w14:val="50000"/></w14:schemeClr></w14:gs>'
        '</w14:gsLst>'
        '<w14:path w14:path="rect"><w14:fillToRect w14:l="50000" w14:t="50000" '
        'w14:r="50000" w14:b="50000"/></w14:path>'
        '</w14:gradFill></w14:textFill>'
    )
    rpr.append(frag(xml))


def add_text_shadow(rpr):
    # 预设/外部/偏移：右下斜, 黄色(标准色), 距离20磅(254000 EMU)
    xml = (
        '<w14:shadow w14:blurRad="50800" w14:dist="254000" w14:dir="2700000" '
        'w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">'
        '<w14:srgbClr w14:val="FFFF00"/>'
        '</w14:shadow>'
    )
    rpr.append(frag(xml))


def add_text_reflection(rpr):
    # 预设/映像变体/紧密映像：8pt偏移量 (dist 101600 EMU)
    xml = (
        '<w14:reflection w14:blurRad="6350" w14:stA="50000" w14:stPos="0" '
        'w14:endA="300" w14:endPos="35000" w14:dist="101600" w14:dir="5400000" '
        'w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" '
        'w14:kx="0" w14:ky="0" w14:algn="bl" w14:rotWithShape="0"/>'
    )
    rpr.append(frag(xml))


def add_text_outline(rpr, width_emu=8890, scheme="bg2"):
    # 实线, 茶色/背景2/深色50%, 0.7磅
    xml = (
        '<w14:textOutline w14:w="%d" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr">'
        '<w14:solidFill><w14:schemeClr w14:val="%s">'
        '<w14:lumMod w14:val="50000"/></w14:schemeClr></w14:solidFill>'
        '<w14:prstDash w14:val="solid"/><w14:bevel/>'
        '</w14:textOutline>' % (width_emu, scheme)
    )
    rpr.append(frag(xml))


def add_text_glow(rpr, rad_emu, scheme):
    # 发光11磅, 个性色5 (accent5)
    xml = (
        '<w14:glow w14:rad="%d"><w14:schemeClr w14:val="%s">'
        '<w14:alpha w14:val="60000"/></w14:schemeClr></w14:glow>'
        % (rad_emu, scheme)
    )
    rpr.append(frag(xml))


def add_text_3d(rpr):
    # 底部棱台/松散嵌入 高度15磅; 深度 红色(标准色) 大小10磅;
    # 曲面图 紫色(标准色) 大小1磅; 材料 线框
    xml = (
        '<w14:props3d w14:extrusionH="127000" w14:contourW="12700" '
        'w14:prstMaterial="wireframe">'
        '<w14:bevelB w14:w="190500" w14:h="190500" w14:prst="relaxedInset"/>'
        '<w14:extrusionClr><w14:srgbClr w14:val="FF0000"/></w14:extrusionClr>'
        '<w14:contourClr><w14:srgbClr w14:val="7030A0"/></w14:contourClr>'
        '</w14:props3d>'
    )
    rpr.append(frag(xml))


# ---------------------------------------------------------------------------
# sections
# ---------------------------------------------------------------------------
def build_cols(cols_xml=None):
    if cols_xml is None:
        return frag('<w:cols w:space="425"/>')
    if isinstance(cols_xml, str):
        return frag(cols_xml)
    return cols_xml


def build_two_cols():
    # 15字符 / 18字符，字符网格步距 252 twips -> 3780 / 4536，栏间分隔线
    return frag(
        '<w:cols w:num="2" w:sep="1" w:equalWidth="0" w:space="756">'
        '<w:col w:w="3780" w:space="756"/><w:col w:w="4536"/></w:cols>')


def build_sectpr(cols_xml=None, sect_type=None, header_rid=None):
    sp = etree.Element(qn("sectPr"))
    if header_rid:
        sp.append(frag('<w:headerReference w:type="default" r:id="%s"/>' % header_rid))
    if sect_type:
        sp.append(frag('<w:type w:val="%s"/>' % sect_type))
    sp.append(frag('<w:pgSz w:w="11906" w:h="16838"/>'))
    sp.append(frag(
        '<w:pgMar w:top="1701" w:right="1417" w:bottom="1701" w:left="1417" '
        'w:header="1134" w:footer="1134" w:gutter="1134"/>'))
    sp.append(build_cols(cols_xml))
    sp.append(frag('<w:docGrid w:type="linesAndChars" w:linePitch="353" '
                   'w:charSpace="42"/>'))
    return sp


# ---------------------------------------------------------------------------
# cover page (built-in "花丝"/Filigree style approximation with content
# controls for title/subtitle/date/company/address)
# ---------------------------------------------------------------------------
def cover_text_run(text, size, color="1F3864", bold=False, font="黑体"):
    r = frag('<w:r><w:rPr/></w:r>')
    rpr = r.find(qn("rPr"))
    set_rfonts(rpr, ascii_=font, hAnsi=font, eastAsia=font)
    if bold:
        put(rpr, "b", {}, RPR_ORDER)
        put(rpr, "bCs", {}, RPR_ORDER)
    put(rpr, "color", {"val": color}, RPR_ORDER)
    set_size(rpr, size)
    t = etree.SubElement(r, qn("t"))
    t.set("{%s}space" % XML, "preserve")
    t.text = text
    return r


def cover_control(alias, text, size, color="404040", bold=False, font="宋体",
                  before=0, after=0, cid=1, caps=False, rule=False):
    """A cover line rendered as a normal run (kept as visible text).

    ``alias`` documents the built-in cover field it stands in for.
    """
    p = frag('<w:p><w:pPr/></w:p>')
    pPr = p.find(qn("pPr"))
    sp = etree.Element(qn("spacing"))
    sp.set(qn("before"), str(before))
    sp.set(qn("after"), str(after))
    put_el(pPr, "spacing", sp, PPR_ORDER)
    put(pPr, "jc", {"val": "center"}, PPR_ORDER)
    if rule:
        pPr_bdr = frag(
            '<w:pBdr><w:bottom w:val="double" w:sz="6" w:space="1" '
            'w:color="A6A6A6"/></w:pBdr>')
        put_el(pPr, "pBdr", pPr_bdr, PPR_ORDER)
    run = cover_text_run(text, size, color=color, bold=bold, font=font)
    p.append(run)
    return p


def cover_blank(before=0, after=0, size=24):
    p = frag('<w:p><w:pPr/></w:p>')
    pPr = p.find(qn("pPr"))
    sp = etree.Element(qn("spacing"))
    sp.set(qn("before"), str(before))
    sp.set(qn("after"), str(after))
    sp.set(qn("line"), str(size * 20))
    sp.set(qn("lineRule"), "exact")
    put_el(pPr, "spacing", sp, PPR_ORDER)
    return p


def build_cover(title, subtitle, date_txt, company, address):
    ps = []
    ps.append(cover_blank(after=400))
    ps.append(cover_control("标题", title, 52, color="1F3864", bold=True,
                            font="黑体", before=200, after=120, cid=101))
    ps.append(cover_control("副标题", subtitle, 32, color="595959",
                            font="宋体", before=60, after=120, cid=102, rule=True))
    for _ in range(6):
        ps.append(cover_blank(after=0, size=20))
    ps.append(cover_control("日期", date_txt, 28, color="404040", cid=103,
                            before=40, after=60))
    ps.append(cover_control("公司", company, 28, color="404040", cid=104,
                            before=0, after=60))
    ps.append(cover_control("地址", address, 28, color="404040", cid=105,
                            before=0, after=60))
    return ps


# ---------------------------------------------------------------------------
# body helpers
# ---------------------------------------------------------------------------
def set_para_body(pPr, first_line_chars=0):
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
        ind.set(qn("firstLine"), str(first_line_chars * 210))
        ind.set(qn("firstLineChars"), str(first_line_chars * 100))
    put_el(pPr, "ind", ind, PPR_ORDER)


def body_run_rpr(rpr, outline=False):
    set_rfonts(rpr, ascii_="宋体", hAnsi="宋体", eastAsia="宋体")
    set_size(rpr, 21)
    if outline:
        add_text_outline(rpr, 8890, scheme="bg2")


def get_or_add_ppr(p):
    pPr = p.find(qn("pPr"))
    if pPr is None:
        pPr = etree.Element(qn("pPr"))
        p.insert(0, pPr)
    return pPr


# ---------------------------------------------------------------------------
# table
# ---------------------------------------------------------------------------
def apply_table(tbl):
    rows = tbl.findall(qn("tr"))
    shd_map = {
        # row: (kind, pct/val, fill, themeFill, tint, shade)
        0: ("pct", "pct10", None, None, None, None),
        1: ("clear", None, "FDEADA", "accent6", "CC", None),   # 橙色 个性色6 淡色80%
        2: ("clear", None, "F2F2F2", "background1", None, "F2"),  # 白色 背景1 深色5%
        4: ("clear", None, "EEECE1", "background2", None, None),  # 茶色 背景2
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
            if ri in shd_map and start == 2:
                kind, pval, fill, theme, tint, shade = shd_map[ri]
                if kind == "pct":
                    shd = frag('<w:shd w:val="%s" w:color="auto" w:fill="auto"/>' % pval)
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
            if start == 0:
                for r in tc.iter(qn("r")):
                    rpr = get_or_add_rpr(r)
                    col = rpr.find(qn("color"))
                    if col is not None and (col.get(qn("val")) or "").upper() == "FF0000":
                        add_text_glow(rpr, 139700, "accent5")  # 11pt


# ---------------------------------------------------------------------------
# styles / numbering / header / props
# ---------------------------------------------------------------------------
def add_heading5_style(parts):
    styles = etree.fromstring(parts["word/styles.xml"])
    have = {s.get(qn("styleId")) for s in styles.findall(qn("style"))}
    if "5" not in have:
        xml = (
            '<w:style w:type="paragraph" w:styleId="5">'
            '<w:name w:val="标题5"/>'
            '<w:aliases w:val="heading 5,Heading 5,标题 5"/>'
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


def add_numbering(parts):
    num = etree.fromstring(parts["word/numbering.xml"])
    children = list(num)
    # insert a new picture bullet (Tulips) before the first abstractNum
    existing_pic_ids = {p.get(qn("numPicBulletId"))
                        for p in num.findall(qn("numPicBullet"))}
    first_abs = num.find(qn("abstractNum"))
    if "1" not in existing_pic_ids:
        pic = frag(
            '<w:numPicBullet w:numPicBulletId="1"><w:pict>'
            '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
            'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
            '<v:stroke joinstyle="miter"/><v:formulas>'
            '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
            '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>'
            '<v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>'
            '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
            '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
            '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>'
            '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" '
            'o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
            '<v:shape id="_x0000_i1101" type="#_x0000_t75" '
            'style="width:14pt;height:10.5pt" o:bullet="t">'
            '<v:imagedata r:id="rIdTulips" o:title="Tulips"/></v:shape>'
            '</w:pict></w:numPicBullet>')
        idx = list(num).index(first_abs) if first_abs is not None else len(num)
        num.insert(idx, pic)

    def insert_abs(xml, aid):
        if any(a.get(qn("abstractNumId")) == aid
               for a in num.findall(qn("abstractNum"))):
            return
        a = frag(xml)
        first_num = num.find(qn("num"))
        idx = list(num).index(first_num) if first_num is not None else len(num)
        num.insert(idx, a)

    insert_abs(
        '<w:abstractNum w:abstractNumId="100">'
        '<w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val=""/><w:lvlPicBulletId w:val="1"/>'
        '<w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="420" w:hanging="360"/></w:pPr>'
        '</w:lvl></w:abstractNum>', "100")
    insert_abs(
        '<w:abstractNum w:abstractNumId="101">'
        '<w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val="\uF04A"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="420" w:hanging="360"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" '
        'w:eastAsia="Wingdings" w:hint="default"/></w:rPr>'
        '</w:lvl></w:abstractNum>', "101")

    have_nums = {x.get(qn("numId")) for x in num.findall(qn("num"))}
    if "100" not in have_nums:
        num.append(frag('<w:num w:numId="100"><w:abstractNumId w:val="100"/></w:num>'))
    if "101" not in have_nums:
        num.append(frag('<w:num w:numId="101"><w:abstractNumId w:val="101"/></w:num>'))

    parts["word/numbering.xml"] = etree.tostring(
        num, xml_declaration=True, encoding="UTF-8", standalone=True)

    rels = etree.fromstring(parts["word/_rels/numbering.xml.rels"])
    ids = {r.get("Id") for r in rels}
    if "rIdTulips" not in ids:
        rel = etree.SubElement(rels, "{%s}Relationship" % PKG)
        rel.set("Id", "rIdTulips")
        rel.set("Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/"
                "relationships/image")
        rel.set("Target", "media/tulips.jpeg")
    parts["word/_rels/numbering.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    src_dir = os.path.dirname(os.path.abspath(SRC))
    tulips_path = os.path.join(src_dir, "Tulips.jpg")
    if os.path.exists(tulips_path):
        with open(tulips_path, "rb") as f:
            parts["word/media/tulips.jpeg"] = f.read()


def add_header_watermark(parts):
    src_dir = os.path.dirname(os.path.abspath(SRC))
    pic_path = os.path.join(src_dir, "picture1.jpg")
    with open(pic_path, "rb") as f:
        parts["word/media/watermark.jpeg"] = f.read()

    # picture1.jpg 500x333 @96dpi -> 375pt x 249.75pt; 80% scale -> 300 x 199.8pt
    w_pt = 500 * 72.0 / 96.0 * 0.8
    h_pt = 333 * 72.0 / 96.0 * 0.8
    style = ("position:absolute;margin-left:0;margin-top:0;"
             "width:%.1fpt;height:%.1fpt;z-index:-251657216;"
             "mso-position-horizontal:center;"
             "mso-position-horizontal-relative:margin;"
             "mso-position-vertical:center;"
             "mso-position-vertical-relative:margin" % (w_pt, h_pt))
    hdr = (
        '<w:hdr xmlns:w="%s" xmlns:r="%s" xmlns:v="%s" xmlns:o="%s">'
        '<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict>'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
        'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
        '<v:stroke joinstyle="miter"/><v:formulas>'
        '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
        '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>'
        '<v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>'
        '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
        '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
        '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>'
        '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" '
        'o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
        '<v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" '
        'type="#_x0000_t75" style="%s" o:allowincell="f">'
        '<v:imagedata r:id="rId1" o:title="picture1" gain="19661f" '
        'blacklevel="22938f"/></v:shape></w:pict></w:r></w:p></w:hdr>'
        % (W, R, VML, OFFICE, style)
    )
    parts["word/header1.xml"] = hdr.encode("utf-8")

    hdr_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="%s"><Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/image" Target="media/watermark.jpeg"/>'
        '</Relationships>' % PKG
    )
    parts["word/_rels/header1.xml.rels"] = hdr_rels.encode("utf-8")

    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    ids = {r.get("Id") for r in rels}
    if HEADER_RID not in ids:
        rel = etree.SubElement(rels, "{%s}Relationship" % PKG)
        rel.set("Id", HEADER_RID)
        rel.set("Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/"
                "relationships/header")
        rel.set("Target", "header1.xml")
    parts["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    ct = etree.fromstring(parts["[Content_Types].xml"])
    have = {o.get("PartName") for o in ct.findall("{%s}Override" % CT)}
    if "/word/header1.xml" not in have:
        ov = etree.SubElement(ct, "{%s}Override" % CT)
        ov.set("PartName", "/word/header1.xml")
        ov.set("ContentType",
               "application/vnd.openxmlformats-officedocument."
               "wordprocessingml.header+xml")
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


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
NUM_TULIPS = 100
NUM_SMILEY = 101
HEADER_RID = "rIdHdr1"
SRC = None


def build(src, dst):
    global SRC
    SRC = src
    parts = load_parts(src)

    doc = etree.fromstring(parts["word/document.xml"])
    body = doc.find(qn("body"))
    children = list(body)
    paras = [c for c in children if etree.QName(c).localname == "p"]
    tbl = [c for c in children if etree.QName(c).localname == "tbl"][0]
    final_sectpr = body.find(qn("sectPr"))
    P = paras

    # ---- 1) title paragraph: Heading 5 + 小三 黑体 居中 + effects ----
    title = P[0]
    tpPr = get_or_add_ppr(title)
    put(tpPr, "pStyle", {"val": "5"}, PPR_ORDER)
    put(tpPr, "jc", {"val": "center"}, PPR_ORDER)
    sp = etree.Element(qn("spacing"))
    sp.set(qn("before"), "60")
    sp.set(qn("after"), "60")
    sp.set(qn("line"), "276")
    sp.set(qn("lineRule"), "auto")
    put_el(tpPr, "spacing", sp, PPR_ORDER)
    for r in iter_runs(title):
        rpr = get_or_add_rpr(r)
        set_rfonts(rpr, ascii_="黑体", hAnsi="黑体", eastAsia="黑体")
        set_size(rpr, 30)
        add_text_fill_gradient(rpr)
        add_text_shadow(rpr)
        add_text_reflection(rpr)

    # ---- 2) body paragraphs 1..4: 10.5 宋体 + indents + spacing ----
    def set_body_typography(p, first_line_chars=0):
        pPr = get_or_add_ppr(p)
        set_para_body(pPr, first_line_chars)
        for r in iter_runs(p):
            body_run_rpr(get_or_add_rpr(r))

    # P1 additionally gets the outline + drop cap
    p1 = P[1]
    p1Pr = get_or_add_ppr(p1)
    set_para_body(p1Pr, 0)
    frame = etree.Element(qn("framePr"))
    frame.set(qn("dropCap"), "drop")
    frame.set(qn("lines"), "2")
    frame.set(qn("hSpace"), "113")  # 0.2cm
    frame.set(qn("wrap"), "around")
    frame.set(qn("vAnchor"), "text")
    frame.set(qn("hAnchor"), "text")
    put_el(p1Pr, "framePr", frame, PPR_ORDER)
    p1_runs = iter_runs(p1)
    for i, r in enumerate(p1_runs):
        rpr = get_or_add_rpr(r)
        body_run_rpr(rpr, outline=True)
        if i == 0:
            set_size(rpr, 42)  # 2-line drop cap character

    set_body_typography(P[2], first_line_chars=2)
    set_body_typography(P[3], first_line_chars=2)
    set_body_typography(P[4], first_line_chars=0)

    # ---- 3) bullets ----
    for idx in (6, 7):
        pPr = get_or_add_ppr(P[idx])
        numPr = etree.Element(qn("numPr"))
        numPr.append(frag('<w:ilvl w:val="0"/>'))
        numPr.append(frag('<w:numId w:val="%d"/>' % NUM_TULIPS))
        put_el(pPr, "numPr", numPr, PPR_ORDER)
        ind = etree.Element(qn("ind"))
        ind.set(qn("left"), "420")
        ind.set(qn("hanging"), "360")
        put_el(pPr, "ind", ind, PPR_ORDER)
    for idx in (9, 10, 11):
        pPr = get_or_add_ppr(P[idx])
        numPr = etree.Element(qn("numPr"))
        numPr.append(frag('<w:ilvl w:val="0"/>'))
        numPr.append(frag('<w:numId w:val="%d"/>' % NUM_SMILEY))
        put_el(pPr, "numPr", numPr, PPR_ORDER)
        ind = etree.Element(qn("ind"))
        ind.set(qn("left"), "420")
        ind.set(qn("hanging"), "360")
        put_el(pPr, "ind", ind, PPR_ORDER)

    # ---- 4) caption: page break + 四号 bold + 3-D text effect ----
    cap = P[13]
    capPr = get_or_add_ppr(cap)
    # literal page break (插入分页符) in front of the table caption
    br_run = frag('<w:r><w:br w:type="page"/></w:r>')
    cap.insert(list(cap).index(capPr) + 1, br_run)
    for r in iter_runs(cap):
        if r is br_run:
            continue
        rpr = get_or_add_rpr(r)
        set_rfonts(rpr, ascii_="宋体", hAnsi="宋体", eastAsia="宋体")
        set_size(rpr, 28)  # 四号 14pt
        put(rpr, "b", {}, RPR_ORDER)
        put(rpr, "bCs", {}, RPR_ORDER)
        add_text_3d(rpr)

    # ---- 5) table shading / borders / glow ----
    apply_table(tbl)

    # remove opaque white paragraph shading so the watermark shows through
    for child in list(body):
        if etree.QName(child).localname != "p":
            continue
        pPr = child.find(qn("pPr"))
        if pPr is None:
            continue
        shd = pPr.find(qn("shd"))
        if shd is not None and (shd.get(qn("fill")) or "").upper() == "FFFFFF":
            pPr.remove(shd)

    # ---- 6) assemble: cover + sections ----
    cover = build_cover("大学智慧校园实践", "智慧校园", "2020年9月10日",
                        "NCRE", "北京市海淀区甲5号")
    last_cover = cover[-1]
    last_cover_pPr = get_or_add_ppr(last_cover)
    last_cover_pPr.append(
        build_sectpr(cols_xml=None, sect_type="nextPage", header_rid=HEADER_RID))
    for i, cp in enumerate(cover):
        body.insert(i, cp)

    # end of title section: a dedicated (near-zero height) break paragraph
    # after P1 so the drop-cap paragraph is not itself a section break.
    bp = etree.Element(qn("p"))
    bpPr = etree.SubElement(bp, qn("pPr"))
    sp_bp = etree.Element(qn("spacing"))
    sp_bp.set(qn("before"), "0")
    sp_bp.set(qn("after"), "0")
    sp_bp.set(qn("line"), "20")
    sp_bp.set(qn("lineRule"), "exact")
    put_el(bpPr, "spacing", sp_bp, PPR_ORDER)
    bpRpr = etree.SubElement(bpPr, qn("rPr"))
    put(bpRpr, "sz", {"val": "2"}, RPR_ORDER)
    put(bpRpr, "szCs", {"val": "2"}, RPR_ORDER)
    bpPr.append(build_sectpr(cols_xml=None, sect_type="nextPage",
                             header_rid=HEADER_RID))
    p1_pos = list(body).index(p1)
    body.insert(p1_pos + 1, bp)
    # end of two-column section (P3) -> continuous, 2 columns
    p3Pr = get_or_add_ppr(P[3])
    p3Pr.append(build_sectpr(cols_xml=build_two_cols(), sect_type="continuous",
                             header_rid=HEADER_RID))
    # final section
    new_final = build_sectpr(cols_xml=None, sect_type="continuous",
                             header_rid=HEADER_RID)
    body.replace(final_sectpr, new_final)

    parts["word/document.xml"] = etree.tostring(
        doc, xml_declaration=True, encoding="UTF-8", standalone=True)

    add_heading5_style(parts)
    add_numbering(parts)
    add_header_watermark(parts)
    set_doc_props(parts)

    write_parts(parts, dst)
    print("wrote", dst)


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    src = sys.argv[1] if len(sys.argv) > 1 else os.path.join(base_dir, "input", "WORD.docx")
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    build(src, dst)
