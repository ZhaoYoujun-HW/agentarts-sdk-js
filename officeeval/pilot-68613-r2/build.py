#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Apply the OfficeEval pilot-68613-r2 Word requirements to input/WORD.docx.

The script rewrites the document package with lxml based OOXML manipulation so
that properties Word does not expose through python-docx (text effects,
reflection, drop cap, multi-column section, page borders, art page border,
footnote, table merges/borders/shading) can be expressed exactly.

Usage:  python3 build.py [src.docx] [dst.docx]
"""
import copy
import re
import sys
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML = "http://www.w3.org/XML/1998/namespace"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

for _p, _u in [("w", W), ("r", R), ("w14", W14), ("wp", WP)]:
    etree.register_namespace(_p, _u)


def qn(tag):
    return "{%s}%s" % (W, tag)


def qn14(tag):
    return "{%s}%s" % (W14, tag)


# ---------------------------------------------------------------------------
# canonical child ordering (ECMA-376 schema order) so Word accepts the file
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
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription",
]
TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
]
TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
]
TBLBORDERS_ORDER = ["top", "left", "bottom", "right", "insideH", "insideV"]
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]


def _idx(order, tag):
    return order.index(tag) if tag in order else len(order)


def mk(tag, attrs=None, text=None):
    el = etree.Element(qn(tag))
    for k, v in (attrs or {}).items():
        if k.startswith("r:"):
            el.set("{%s}%s" % (R, k[2:]), v)
        elif k.startswith("xml:"):
            el.set("{%s}%s" % (XML, k[4:]), v)
        else:
            el.set(qn(k), v)
    if text is not None:
        el.text = text
    return el


def mk14(tag, attrs=None):
    el = etree.Element(qn14(tag))
    for k, v in (attrs or {}).items():
        el.set(qn14(k), v)
    return el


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
    return put_el(parent, tag, mk(tag, attrs, text), order)


def get_or_add(parent, tag, order=PPR_ORDER):
    el = parent.find(qn(tag))
    if el is None:
        el = mk(tag)
        put_el(parent, tag, el, order)
    return el


def get_or_add_pPr(p):
    pPr = p.find(qn("pPr"))
    if pPr is None:
        pPr = mk("pPr")
        p.insert(0, pPr)
    return pPr


def new_par():
    p = mk("p")
    pPr = mk("pPr")
    p.append(pPr)
    return p, pPr


# ---------------------------------------------------------------------------
# text helpers
# ---------------------------------------------------------------------------
def para_full_text(p):
    """Paragraph run text including tab / line break characters.

    Only run content is walked so that the tab-stop definitions inside
    ``w:pPr/w:tabs`` are not mistaken for real tab characters."""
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


def convert_fullwidth_letters(text):
    out = []
    for c in text:
        o = ord(c)
        if 0xFF21 <= o <= 0xFF3A:       # full-width A-Z
            out.append(chr(o - 0xFEE0))
        elif 0xFF41 <= o <= 0xFF5A:     # full-width a-z
            out.append(chr(o - 0xFEE0))
        else:
            out.append(c)
    return "".join(out)


def fix_text(text):
    text = convert_fullwidth_letters(text)
    text = text.replace("\u7329\u7329", "\u884c\u661f")  # 猩猩 -> 行星
    return text


MARKERS = ["<\u6807\u9898>", "<\u6b63\u6587\u5f00\u59cb>", "<\u6b63\u6587\u7ed3\u675f>"]  # <标题> <正文开始> <正文结束>


def split_markers(text):
    """Split text into [(segment, hidden_bool)] around the hidden markers."""
    segs = []
    i = 0
    while i < len(text):
        nxt = None
        for m in MARKERS:
            j = text.find(m, i)
            if j != -1 and (nxt is None or j < nxt[0]):
                nxt = (j, m)
        if nxt is None:
            segs.append((text[i:], False))
            break
        j, m = nxt
        if j > i:
            segs.append((text[i:j], False))
        segs.append((m, True))
        i = j + len(m)
    # merge empty
    return [(s, h) for (s, h) in segs if s != ""]


# ---------------------------------------------------------------------------
# run / paragraph builders
# ---------------------------------------------------------------------------
def body_rpr(rPr):
    put(rPr, "rFonts", {"ascii": "Arial", "hAnsi": "Arial", "cs": "Arial",
                        "eastAsia": "\u5fae\u8f6f\u96c5\u9ed1"}, RPR_ORDER)  # 微软雅黑
    put(rPr, "sz", {"val": "21"}, RPR_ORDER)
    put(rPr, "szCs", {"val": "21"}, RPR_ORDER)


def table_rpr(rPr):
    put(rPr, "rFonts", {"ascii": "Times New Roman", "hAnsi": "Times New Roman",
                        "cs": "Times New Roman", "eastAsia": "\u5b8b\u4f53"}, RPR_ORDER)  # 宋体
    put(rPr, "color", {"val": "333333"}, RPR_ORDER)
    put(rPr, "sz", {"val": "21"}, RPR_ORDER)
    put(rPr, "szCs", {"val": "21"}, RPR_ORDER)


def title_rpr(rPr):
    put(rPr, "rFonts", {"ascii": "\u9ed1\u4f53", "hAnsi": "\u9ed1\u4f53",
                        "cs": "\u9ed1\u4f53", "eastAsia": "\u9ed1\u4f53"}, RPR_ORDER)  # 黑体
    put(rPr, "b", {}, RPR_ORDER)
    put(rPr, "bCs", {}, RPR_ORDER)
    put(rPr, "spacing", {"val": "200"}, RPR_ORDER)   # +10pt character spacing
    put(rPr, "sz", {"val": "52"}, RPR_ORDER)          # 一号 = 26pt
    put(rPr, "szCs", {"val": "52"}, RPR_ORDER)
    # text effect: no fill
    tf = mk14("textFill")
    tf.append(mk14("noFill"))
    rPr.append(tf)
    # text outline: dark red (C00000), 1pt
    to = mk14("textOutline", {"w": "12700", "cap": "flat", "cmpd": "sng",
                              "algn": "ctr"})
    sf = mk14("solidFill")
    sf.append(mk14("srgbClr", {"val": "C00000"}))
    to.append(sf)
    to.append(mk14("prstDash", {"val": "solid"}))
    rPr.append(to)
    # reflection: half reflection, 8pt offset
    rPr.append(mk14("reflection", {
        "blurRad": "6350", "stA": "50000", "endA": "300", "endPos": "55000",
        "dist": "101600", "dir": "5400000", "fadeDir": "5400000",
        "sy": "-50000", "algn": "bl", "rotWithShape": "0"}))


def make_run(text, rpr_builder, vanish=False):
    r = mk("r")
    rPr = mk("rPr")
    r.append(rPr)
    rpr_builder(rPr)
    if vanish:
        put(rPr, "vanish", {}, RPR_ORDER)
    t = mk("t", {"xml:space": "preserve"}, text)
    r.append(t)
    return r


def body_para(segments, bullet=False, no_indent=False):
    p, pPr = new_par()
    put(pPr, "widowControl", {"val": "0"}, PPR_ORDER)
    if bullet:
        num = put(pPr, "numPr", {}, PPR_ORDER)
        num.append(mk("ilvl", {"val": "0"}))
        num.append(mk("numId", {"val": "1"}))
    put(pPr, "spacing", {"line": "400", "lineRule": "exact",
                         "before": "0", "after": "0"}, PPR_ORDER)  # 20pt
    if no_indent:
        put(pPr, "ind", {"firstLine": "0", "firstLineChars": "0",
                          "left": "0", "right": "0"}, PPR_ORDER)
    else:
        put(pPr, "ind", {"firstLine": "420", "firstLineChars": "200",
                          "left": "0", "right": "0"}, PPR_ORDER)  # 2 chars
    for text, hidden in segments:
        p.append(make_run(text, body_rpr, vanish=hidden))
    return p


def dropcap_para(ch):
    p, pPr = new_par()
    put(pPr, "framePr", {"dropCap": "drop", "lines": "2", "hSpace": "113",
                         "wrap": "around", "vAnchor": "text",
                         "hAnchor": "text"}, PPR_ORDER)  # 0.2cm = 113 twips

    def dc_rpr(rPr):
        put(rPr, "rFonts", {"ascii": "Arial", "hAnsi": "Arial", "cs": "Arial",
                            "eastAsia": "\u5fae\u8f6f\u96c5\u9ed1"}, RPR_ORDER)
        put(rPr, "sz", {"val": "84"}, RPR_ORDER)    # ~2 lines tall
        put(rPr, "szCs", {"val": "84"}, RPR_ORDER)

    p.append(make_run(ch, dc_rpr))
    return p


# ---------------------------------------------------------------------------
# section builders
# ---------------------------------------------------------------------------
def add_page_setup(sp):
    sp.append(mk("pgSz", {"w": "12240", "h": "15840"}))          # A4 portrait
    sp.append(mk("pgMar", {"top": "1814", "right": "1814",
                           "bottom": "1814", "left": "1814",
                           "header": "851", "footer": "992",
                           "gutter": "567"}))                    # 3.2cm / 1cm
    # art page border: "方框" box, red apple, 20pt
    pb = mk("pgBorders", {"offsetFrom": "page"})
    for side in ("top", "left", "bottom", "right"):
        pb.append(mk(side, {"val": "apples", "sz": "20", "space": "24",
                            "color": "auto"}))
    sp.append(pb)


def section(headers=True, continuous=False, cols=None, start=None, border=True):
    sp = mk("sectPr")
    if headers:
        sp.append(mk("headerReference", {"type": "default", "r:id": "rId10"}))
        sp.append(mk("headerReference", {"type": "even", "r:id": "rId11"}))
    if continuous:
        sp.append(mk("type", {"val": "continuous"}))
    sp.append(mk("pgSz", {"w": "12240", "h": "15840"}))
    sp.append(mk("pgMar", {"top": "1814", "right": "1814",
                           "bottom": "1814", "left": "1814",
                           "header": "851", "footer": "992",
                           "gutter": "567"}))
    if border:
        pb = mk("pgBorders", {"offsetFrom": "page"})
        for side in ("top", "left", "bottom", "right"):
            pb.append(mk(side, {"val": "apples", "sz": "20", "space": "24",
                                "color": "auto"}))
        sp.append(pb)
    if start is not None:
        sp.append(mk("pgNumType", {"fmt": "decimal", "start": str(start)}))
    if cols is None:
        sp.append(mk("cols", {"space": "425"}))
    else:
        sp.append(cols)
    sp.append(mk("docGrid", {"type": "lines", "linePitch": "312"}))
    return sp


# ---------------------------------------------------------------------------
# table helpers
# ---------------------------------------------------------------------------
def cell_shd(tcPr):
    put(tcPr, "shd", {"val": "clear", "color": "auto", "fill": "FDEADA",
                      "themeColor": "accent6", "themeTint": "CC"}, TCPR_ORDER)


def cell_borders(tcPr, top=None, bottom=None):
    tb = get_or_add(tcPr, "tcBorders", TCPR_ORDER)
    if top is not None:
        put_el(tb, "top", mk("top", top), TBLBORDERS_ORDER)
    if bottom is not None:
        put_el(tb, "bottom", mk("bottom", bottom), TBLBORDERS_ORDER)


def make_cell(width, texts, jc=None, valign=None, vmerge=None,
              top_border=None, bottom_border=None):
    tc = mk("tc")
    tcPr = mk("tcPr")
    tc.append(tcPr)
    put(tcPr, "tcW", {"w": str(width), "type": "dxa"}, TCPR_ORDER)
    if vmerge == "restart":
        put(tcPr, "vMerge", {"val": "restart"}, TCPR_ORDER)
    elif vmerge == "continue":
        put(tcPr, "vMerge", {}, TCPR_ORDER)
    if top_border or bottom_border:
        cell_borders(tcPr, top=top_border, bottom=bottom_border)
    cell_shd(tcPr)
    if valign:
        put(tcPr, "vAlign", {"val": valign}, TCPR_ORDER)
    for txt in texts:
        p, pPr = new_par()
        if jc:
            put(pPr, "jc", {"val": jc}, PPR_ORDER)
        put(pPr, "spacing", {"before": "0", "after": "0", "line": "240",
                             "lineRule": "auto"}, PPR_ORDER)
        p.append(make_run(txt, table_rpr))
        tc.append(p)
    return tc


def build_table(rows_text):
    """rows_text: list of 10 lists of 8 strings."""
    ncol = 8
    widths = [964, 1134, 964, 964, 964, 964, 964, 964]  # 1.7 / 2.0 cm
    tbl = mk("tbl")
    tblPr = mk("tblPr")
    tbl.append(tblPr)
    put(tblPr, "tblW", {"w": str(sum(widths)), "type": "dxa"}, TBLPR_ORDER)
    put(tblPr, "jc", {"val": "center"}, TBLPR_ORDER)
    put(tblPr, "tblLayout", {"type": "fixed"}, TBLPR_ORDER)
    borders = mk("tblBorders")
    outer = {"val": "double", "sz": "4", "space": "0", "color": "FF0000"}
    inner = {"val": "single", "sz": "6", "space": "0", "color": "FF0000"}
    for side in ("top", "left", "bottom", "right"):
        borders.append(mk(side, dict(outer)))
    borders.append(mk("insideH", dict(inner)))
    borders.append(mk("insideV", dict(inner)))
    put_el(tblPr, "tblBorders", borders, TBLPR_ORDER)
    mar = mk("tblCellMar")
    mar.append(mk("left", {"w": "57", "type": "dxa"}))   # 0.1cm
    mar.append(mk("right", {"w": "57", "type": "dxa"}))
    put_el(tblPr, "tblCellMar", mar, TBLPR_ORDER)

    grid = mk("tblGrid")
    for w in widths:
        grid.append(mk("gridCol", {"w": str(w)}))
    tbl.append(grid)

    header0, header1 = rows_text[0], rows_text[1]
    data = rows_text[2:]
    # sort data rows by volume column (index 3) numerically descending
    def vol(row):
        try:
            return float(row[3])
        except ValueError:
            return float("-inf")
    data_sorted = sorted(data, key=vol, reverse=True)

    double_b = {"val": "double", "sz": "4", "space": "0", "color": "FF0000"}

    # header row 0 : merged (restart) cells carrying both header lines
    def header_tr():
        tr = mk("tr")
        trPr = mk("trPr")
        tr.append(trPr)
        put(trPr, "cantSplit", {}, TRPR_ORDER)
        put(trPr, "trHeight", {"val": "907", "hRule": "atLeast"}, TRPR_ORDER)  # 1.6cm
        put(trPr, "tblHeader", {}, TRPR_ORDER)
        for c in range(ncol):
            tr.append(make_cell(widths[c], [header0[c], header1[c]], jc="center",
                                vmerge="restart", bottom_border=double_b))
        return tr

    # header row 1 : continue cells (empty, merged into row 0)
    def header_tr2():
        tr = mk("tr")
        trPr = mk("trPr")
        tr.append(trPr)
        put(trPr, "cantSplit", {}, TRPR_ORDER)
        put(trPr, "trHeight", {"val": "397", "hRule": "atLeast"}, TRPR_ORDER)  # 0.7cm
        for c in range(ncol):
            tr.append(make_cell(widths[c], [""], jc="center",
                                vmerge="continue", bottom_border=double_b))
        return tr

    tbl.append(header_tr())
    tbl.append(header_tr2())
    for row in data_sorted:
        tr = mk("tr")
        trPr = mk("trPr")
        tr.append(trPr)
        put(trPr, "cantSplit", {}, TRPR_ORDER)
        put(trPr, "trHeight", {"val": "397", "hRule": "atLeast"}, TRPR_ORDER)
        for c in range(ncol):
            jc = "center" if c == 0 else "right"
            tb = double_b if True else None
            tr.append(make_cell(widths[c], [row[c]], jc=jc, valign="center",
                                top_border=double_b))
        tbl.append(tr)
    return tbl


# ---------------------------------------------------------------------------
# header parts
# ---------------------------------------------------------------------------
def build():
    src = sys.argv[1] if len(sys.argv) > 1 else "input/WORD.docx"
    dst = sys.argv[2] if len(sys.argv) > 2 else src

    zin = zipfile.ZipFile(src, "r")
    parts = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    # ---- read original document -------------------------------------------
    doc = etree.fromstring(parts["word/document.xml"])
    body = doc.find(qn("body"))
    children = list(body)
    orig_paras = [c for c in children if etree.QName(c).localname == "p"]
    texts = [fix_text(para_full_text(p)) for p in orig_paras]
    caption = copy.deepcopy(orig_paras[9])

    # meta author / company for the odd header
    author = "\u8d75\u96e8\u6d01"  # 赵雨洁
    company = "NCRE"
    core = etree.fromstring(parts["docProps/core.xml"])
    dc_creator = core.find("{http://purl.org/dc/elements/1.1/}creator")
    if dc_creator is not None and dc_creator.text:
        author = dc_creator.text
    app = etree.fromstring(parts["docProps/app.xml"])
    comp = app.find("{http://schemas.openxmlformats.org/officeDocument/2006/"
                    "extended-properties}Company")
    if comp is not None and comp.text:
        company = comp.text

    # ---- rebuild body ------------------------------------------------------
    for c in list(body):
        body.remove(c)

    # 1. title paragraph
    title_segs = split_markers(texts[0])
    p_title, pPr = new_par()
    put(pPr, "jc", {"val": "center"}, PPR_ORDER)
    for text, hidden in title_segs:
        p_title.append(make_run(text, title_rpr, vanish=hidden))
    body.append(p_title)

    # 2. body paragraph 1 -> drop cap char + remainder
    segs1 = split_markers(texts[1])
    # first visible segment starts with the visible body text; take first char
    vis = ""
    rest_segs = []
    taken = False
    for text, hidden in segs1:
        if not taken and not hidden:
            vis = text[0]
            if len(text) > 1:
                rest_segs.append((text[1:], False))
            taken = True
        else:
            rest_segs.append((text, hidden))
    body.append(dropcap_para(vis))
    p_b1, pPr1 = new_par()
    put(pPr1, "widowControl", {"val": "0"}, PPR_ORDER)
    put(pPr1, "spacing", {"line": "400", "lineRule": "exact",
                          "before": "0", "after": "0"}, PPR_ORDER)
    put(pPr1, "ind", {"firstLine": "0", "firstLineChars": "0",
                      "left": "0", "right": "0"}, PPR_ORDER)
    for text, hidden in rest_segs:
        p_b1.append(make_run(text, body_rpr, vanish=hidden))
    # section A ends here
    pPr1.append(section(headers=True, continuous=False, start=3))
    body.append(p_b1)

    # 3. body paragraph 2 -> own two-column continuous section
    p_b2 = body_para(split_markers(texts[2]))
    p_b2_pPr = p_b2.find(qn("pPr"))
    p_b2_pPr.append(section(headers=True, continuous=True,
                            cols=mk("cols", {"num": "2", "space": "425",
                                             "equalWidth": "1", "sep": "1",
                                             "width": "3990"})))
    body.append(p_b2)

    # 4. body paragraphs 3..8
    for idx in range(3, 9):
        bullet = idx in (4, 5, 6)
        body.append(body_para(split_markers(texts[idx]), bullet=bullet))

    # 5. caption (reuse original formatting) + footnote reference
    for t in caption.iter(qn("t")):
        t.text = fix_text(t.text or "")
    fn_run = mk("r")
    fn_rPr = mk("rPr")
    put(fn_rPr, "rStyle", {"val": "ac"}, RPR_ORDER)  # footnote reference
    fn_run.append(fn_rPr)
    fn_run.append(mk("footnoteReference", {"id": "1"}))
    caption.append(fn_run)
    body.append(caption)

    # 6. table from last 10 paragraphs
    rows_text = [texts[i].split("\t") for i in range(10, 20)]
    # normalise to 8 columns
    rows_text = [(r + [""] * 8)[:8] for r in rows_text]
    body.append(build_table(rows_text))

    # trailing empty paragraph after the table
    trailing, _tppr = new_par()
    body.append(trailing)

    # final section
    body.append(section(headers=True, continuous=True, start=None))

    parts["word/document.xml"] = etree.tostring(
        doc, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- footnotes ---------------------------------------------------------
    fnotes = etree.fromstring(parts["word/footnotes.xml"])
    fn = mk("footnote", {"id": "1"})
    fp = mk("p")
    fppr = mk("pPr")
    put(fppr, "pStyle", {"val": "aa"}, PPR_ORDER)  # footnote text
    fp.append(fppr)
    fr = mk("r")
    frr = mk("rPr")
    put(frr, "rStyle", {"val": "ac"}, RPR_ORDER)
    fr.append(frr)
    fr.append(mk("footnoteRef"))
    fp.append(fr)
    fp.append(make_run(" \u6570\u636e\u6765\u6e90\uff1a\u767e\u5ea6\u767e\u79d1",
                       table_rpr))  # 数据来源：百度百科
    fn.append(fp)
    fnotes.append(fn)
    parts["word/footnotes.xml"] = etree.tostring(
        fnotes, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- styles: add header/footer + normal table already exist; nothing ---
    # ---- numbering part ----------------------------------------------------
    numbering = (
        '<w:numbering xmlns:w="%s">'
        '<w:abstractNum w:abstractNumId="0">'
        '<w:multiLevelType w:val="hybridMultilevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val="\u25cf"/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="0" w:hanging="0"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="\u5b8b\u4f53" w:eastAsia="\u5b8b\u4f53" '
        'w:hAnsi="\u5b8b\u4f53" w:hint="eastAsia"/></w:rPr></w:lvl>'
        '</w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        '</w:numbering>' % W)
    parts["word/numbering.xml"] = numbering.encode("utf-8")

    # ---- headers -----------------------------------------------------------
    def hdr(inner):
        return ('<w:hdr xmlns:w="%s" xmlns:r="%s">%s</w:hdr>' % (W, R, inner)).encode("utf-8")

    odd = ('<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
           '<w:r><w:rPr><w:rFonts w:ascii="\u5b8b\u4f53" w:eastAsia="\u5b8b\u4f53" '
           'w:hAnsi="\u5b8b\u4f53"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
           '<w:t xml:space="preserve">\u4f5c\u8005\uff1a%s\uff1b\u5355\u4f4d\uff1a%s</w:t></w:r></w:p>'
           % (author, company))

    def fld(instr, placeholder):
        return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                '<w:r><w:t>%s</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % (instr, placeholder))

    even = ('<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="\u5b8b\u4f53" w:eastAsia="\u5b8b\u4f53" '
            'w:hAnsi="\u5b8b\u4f53"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
            '<w:t xml:space="preserve">\u7b2c</w:t></w:r>'
            + fld("PAGE", "3") +
            '<w:r><w:rPr><w:rFonts w:ascii="\u5b8b\u4f53" w:eastAsia="\u5b8b\u4f53" '
            'w:hAnsi="\u5b8b\u4f53"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
            '<w:t xml:space="preserve">\u9875/\u5171</w:t></w:r>'
            + fld("NUMPAGES", "1") +
            '<w:r><w:rPr><w:rFonts w:ascii="\u5b8b\u4f53" w:eastAsia="\u5b8b\u4f53" '
            'w:hAnsi="\u5b8b\u4f53"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
            '<w:t xml:space="preserve">\u9875</w:t></w:r></w:p>')

    parts["word/header_odd.xml"] = hdr(odd)
    parts["word/header_even.xml"] = hdr(even)

    # ---- relationships -----------------------------------------------------
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    existing = {r.get("Id") for r in rels}
    for rid, typ, target in [
        ("rId9", "/numbering", "numbering.xml"),
        ("rId10", "/header", "header_odd.xml"),
        ("rId11", "/header", "header_even.xml"),
    ]:
        if rid in existing:
            continue
        rel = etree.SubElement(rels, "{%s}Relationship" % PKG)
        rel.set("Id", rid)
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/"
                        "2006/relationships" + typ)
        rel.set("Target", target)
    parts["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- content types -----------------------------------------------------
    ct = etree.fromstring(parts["[Content_Types].xml"])
    have = {o.get("PartName") for o in ct.findall("{%s}Override" % CT)}
    for part, ctype in [
        ("/word/numbering.xml", "application/vnd.openxmlformats-officedocument."
                                "wordprocessingml.numbering+xml"),
        ("/word/header_odd.xml", "application/vnd.openxmlformats-officedocument."
                                 "wordprocessingml.header+xml"),
        ("/word/header_even.xml", "application/vnd.openxmlformats-officedocument."
                                  "wordprocessingml.header+xml"),
    ]:
        if part in have:
            continue
        ov = etree.SubElement(ct, "{%s}Override" % CT)
        ov.set("PartName", part)
        ov.set("ContentType", ctype)
    parts["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- settings: even/odd headers + refresh fields -----------------------
    sroot = etree.fromstring(parts["word/settings.xml"])
    if sroot.find(qn("evenAndOddHeaders")) is None:
        el = mk("evenAndOddHeaders")
        anchor = sroot.find(qn("defaultTabStop"))
        if anchor is not None:
            anchor.addprevious(el)
        else:
            sroot.append(el)
    if sroot.find(qn("updateFields")) is None:
        sroot.append(mk("updateFields", {"val": "true"}))
    parts["word/settings.xml"] = etree.tostring(
        sroot, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- write package -----------------------------------------------------
    order = ["[Content_Types].xml", "_rels/.rels"]
    names = order + [n for n in parts if n not in order]
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, parts[n])
    print("wrote", dst)


if __name__ == "__main__":
    build()
