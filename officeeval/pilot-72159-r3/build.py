#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Rebuild officeeval/pilot-72159-r3/input/Word.docx to satisfy task.md.

The script edits the original document in place (same file name) using
python-docx-free, lxml based OOXML manipulation so that the tricky parts
(multi-section layout, TOC field, header/footer fields, VML watermark,
numbering) can be expressed exactly.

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


def qn(tag):
    return "{%s}%s" % (W, tag)


# ----------------------------------------------------------------------------
# canonical child ordering (ECMA-376 schema order) so Word accepts the file
# ----------------------------------------------------------------------------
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


def get_or_add_rPr(run):
    rPr = run.find(qn("rPr"))
    if rPr is None:
        rPr = mk("rPr")
        run.insert(0, rPr)
    return rPr


def para_text(p):
    return "".join(t.text or "" for t in p.iter(qn("t")))


# ----------------------------------------------------------------------------
def format_run(run):
    rPr = get_or_add_rPr(run)
    put(rPr, "rFonts", {
        "ascii": "Times New Roman", "hAnsi": "Times New Roman",
        "cs": "Times New Roman", "eastAsia": "仿宋", "hint": "eastAsia",
    }, RPR_ORDER)
    put(rPr, "sz", {"val": "28"}, RPR_ORDER)
    put(rPr, "szCs", {"val": "28"}, RPR_ORDER)


def format_body_para(p):
    pPr = get_or_add_pPr(p)
    put(pPr, "spacing", {"line": "240", "lineRule": "auto",
                         "before": "0", "after": "0"})
    put(pPr, "ind", {"firstLineChars": "200", "firstLine": "560",
                     "left": "0", "right": "0"})
    for run in p.findall(qn("r")):
        format_run(run)


def make_sect(header_rid=None, footer_rid=None, landscape=False, pgnum=None,
              typ="nextPage"):
    sp = mk("sectPr")
    if header_rid:
        sp.append(mk("headerReference", {"type": "default", "r:id": header_rid}))
    if footer_rid:
        sp.append(mk("footerReference", {"type": "default", "r:id": footer_rid}))
    sp.append(mk("type", {"val": typ}))
    if landscape:
        sp.append(mk("pgSz", {"w": "16838", "h": "11906", "orient": "landscape"}))
    else:
        sp.append(mk("pgSz", {"w": "11906", "h": "16838"}))
    sp.append(mk("pgMar", {"top": "1304", "right": "1134", "bottom": "1304",
                           "left": "1134", "header": "851", "footer": "992",
                           "gutter": "0"}))
    if pgnum is not None:
        sp.append(mk("pgNumType", {"fmt": "decimal", "start": str(pgnum)}))
    sp.append(mk("cols", {"space": "425"}))
    sp.append(mk("docGrid", {"type": "lines", "linePitch": "312"}))
    return sp


def toc_rpr():
    rPr = mk("rPr")
    rPr.append(mk("rFonts", {"ascii": "Times New Roman",
                             "hAnsi": "Times New Roman",
                             "cs": "Times New Roman", "eastAsia": "仿宋"}))
    rPr.append(mk("sz", {"val": "32"}))
    rPr.append(mk("szCs", {"val": "32"}))
    return rPr


def toc_run(text=None, tab=False):
    r = mk("r")
    r.append(toc_rpr())
    if tab:
        r.append(mk("tab"))
    else:
        r.append(mk("t", {"xml:space": "preserve"}, text))
    return r


def fld_run(kind):
    r = mk("r")
    attrs = {"fldCharType": kind}
    if kind == "begin":
        attrs["dirty"] = "true"
    r.append(mk("fldChar", attrs))
    return r


TOC_ENTRIES = [
    ("一、质量工作意识是提升组织发展品质的前提", "1"),
    ("二、持续改进工作常态化", "2"),
    ("三、QC 小组", "2"),
    ("四、产品信息化", "3"),
    ("五、六西格玛质量管理理论及应用", "7"),
    ("六、结束语", "8"),
]


def make_toc_para(text, page, first, last):
    p = mk("p")
    pPr = mk("pPr")
    p.append(pPr)
    put(pPr, "pStyle", {"val": "TOC2"}, PPR_ORDER)
    tabs = mk("tabs")
    tabs.append(mk("tab", {"val": "right", "leader": "dot", "pos": "9638"}))
    put_el(pPr, "tabs", tabs, PPR_ORDER)
    put(pPr, "spacing", {"before": "0", "after": "0", "line": "720",
                         "lineRule": "auto"}, PPR_ORDER)
    put(pPr, "ind", {"left": "420", "leftChars": "0", "firstLine": "0",
                     "firstLineChars": "0"}, PPR_ORDER)
    put_el(pPr, "rPr", toc_rpr(), PPR_ORDER)
    if first:
        p.append(fld_run("begin"))
        ir = mk("r")
        ir.append(mk("instrText", {"xml:space": "preserve"},
                     ' TOC \\o "2-2" \\h \\z \\u '))
        p.append(ir)
        p.append(fld_run("separate"))
    p.append(toc_run(text))
    p.append(toc_run(tab=True))
    p.append(toc_run(page))
    if last:
        p.append(fld_run("end"))
    return p


# ----------------------------------------------------------------------------
STYLE_XML = {
"1": '<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:aliases w:val="标题 1,标题1,Heading 1"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>',
"2": '<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/><w:aliases w:val="标题 2,标题2,Heading 2"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>',
"TOC2": '<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:aliases w:val="目录 2"/><w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9638"/></w:tabs><w:spacing w:before="0" w:after="0" w:line="720" w:lineRule="auto"/><w:ind w:left="420" w:leftChars="0" w:firstLine="0" w:firstLineChars="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>',
"LightGrid-Accent1": '<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:type="table" w:styleId="LightGrid-Accent1"><w:name w:val="Light Grid Accent 1"/><w:basedOn w:val="a1"/><w:uiPriority w:val="62"/><w:rsid w:val="00CB0664"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/><w:left w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/><w:right w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/><w:insideH w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/><w:insideV w:val="single" w:sz="8" w:space="0" w:color="4F81BD" w:themeColor="accent1"/></w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>',
}

NUMBERING_XML = ('<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="●"/>'
    '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:hint="eastAsia"/></w:rPr>'
    '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')

HEADER_TOC_XML = ('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<w:p><w:pPr><w:pStyle w:val="a4"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr>'
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>质量管理</w:t></w:r></w:p></w:hdr>')

HEADER_BODY_XML = ('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
    '<w:p><w:pPr><w:pStyle w:val="a4"/></w:pPr><w:r><w:rPr><w:noProof/>'
    '<w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr><w:pict>'
    '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" '
    'path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/>'
    '<v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/>'
    '<v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/>'
    '<v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/>'
    '<v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/>'
    '<v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" '
    'o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>'
    '<v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" '
    'xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/>'
    '</v:shapetype><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" '
    'type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:467pt;'
    'height:116.75pt;rotation:-45;z-index:-251658752;mso-position-horizontal:center;'
    'mso-position-horizontal-relative:margin;mso-position-vertical:center;'
    'mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="#FFFF00" stroked="f">'
    '<v:fill opacity=".5"/><v:textpath style="font-family:&quot;宋体&quot;;font-size:80pt;'
    'font-style:italic" string="质量是企业的生命"/></v:shape></w:pict></w:r></w:p></w:hdr>')

FOOTER_BODY_XML = ('<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<w:p><w:pPr><w:pStyle w:val="a6"/><w:jc w:val="right"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">第</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">页共</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> PAGEREF EndOfBody \\h </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>8</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">页</w:t></w:r></w:p></w:ftr>')


def add_styles(styles_root):
    present = {s.get(qn("styleId")) for s in styles_root.findall(qn("style"))}
    for sid, xml in STYLE_XML.items():
        if sid in present:
            continue
        styles_root.append(etree.fromstring(xml))


def build(src, dst):
    zin = zipfile.ZipFile(src, "r")
    parts = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    # ---- styles.xml --------------------------------------------------------
    styles_root = etree.fromstring(parts["word/styles.xml"])
    add_styles(styles_root)
    parts["word/styles.xml"] = etree.tostring(
        styles_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- document.xml ------------------------------------------------------
    doc = etree.fromstring(parts["word/document.xml"])
    body = doc.find(qn("body"))
    if len(list(body.iter(qn("sectPr")))) > 1:
        raise SystemExit(
            "input already appears transformed (multiple sections found); "
            "run this script on a pristine copy of the original Word.docx")
    children = list(body)
    p_title = children[0]
    p_end_body1 = children[17]      # "针对质量信息的不断增加的情况……"
    cap = children[18]              # "表1 质量信息表"
    tbl = children[19]
    last_body = children[34]        # "社会发展、技术进步……"
    orig_paras = [c for c in children if etree.QName(c).localname == "p"]

    # 3. base typography for every paragraph outside the table
    for p in orig_paras:
        format_body_para(p)

    # 4. Heading 1 title / Heading 2 sections
    put(get_or_add_pPr(p_title), "pStyle", {"val": "1"})
    put(get_or_add_pPr(p_title), "jc", {"val": "center"})
    HEAD_PREFIX = ("一、", "二、", "三、", "四、", "五、", "六、")
    for p in orig_paras:
        txt = para_text(p).strip()
        if txt != para_text(p_title).strip() and txt.startswith(HEAD_PREFIX):
            put(get_or_add_pPr(p), "pStyle", {"val": "2"})

    # 6.1 caption centred, no first line indent, keep with table
    pPr = get_or_add_pPr(cap)
    put(pPr, "keepNext", order=PPR_ORDER)
    put(pPr, "ind", {"firstLine": "0", "firstLineChars": "0",
                     "left": "0", "right": "0"})
    put(pPr, "jc", {"val": "center"})

    # 5. bullet list for the blue paragraphs
    for p in orig_paras:
        is_blue = False
        for r in p.findall(qn("r")):
            col = r.find(qn("rPr"))
            if col is not None:
                c = col.find(qn("color"))
                if c is not None and (c.get(qn("val")) or "").upper() == "1F497D":
                    is_blue = True
        if not is_blue:
            continue
        pPr = get_or_add_pPr(p)
        num = put(pPr, "numPr", order=PPR_ORDER)
        num.append(mk("ilvl", {"val": "0"}))
        num.append(mk("numId", {"val": "1"}))
        put(pPr, "ind", {"left": "560", "right": "0", "hanging": "560"})

    # ---- 6. table ----------------------------------------------------------
    rows = tbl.findall(qn("tr"))
    # 6.3 delete the trailing empty row
    if rows and all(not "".join(t.text or "" for t in tc.iter(qn("t"))).strip()
                    for tc in rows[-1].findall(qn("tc"))):
        tbl.remove(rows[-1])
        rows = rows[:-1]
    header, data = rows[0], rows[1:]
    data.sort(key=lambda tr: "".join(
        t.text or "" for t in tr.findall(qn("tc"))[0].iter(qn("t"))).strip())
    for tr in rows:
        tbl.remove(tr)
    for tr in [header] + data:
        tbl.append(tr)

    # 6.4/6.5 table properties: built-in style, window width, equal tall rows
    tblPr = tbl.find(qn("tblPr"))
    if tblPr is None:
        tblPr = mk("tblPr")
        tbl.insert(0, tblPr)
    put(tblPr, "tblStyle", {"val": "LightGrid-Accent1"}, TBLPR_ORDER)
    put(tblPr, "tblW", {"w": "5000", "type": "pct"}, TBLPR_ORDER)
    put(tblPr, "jc", {"val": "center"}, TBLPR_ORDER)
    put(tblPr, "tblLayout", {"type": "autofit"}, TBLPR_ORDER)
    put(tblPr, "tblLook", {"val": "04A0", "firstRow": "1", "lastRow": "0",
                           "firstColumn": "0", "lastColumn": "0",
                           "noHBand": "0", "noVBand": "1"}, TBLPR_ORDER)

    for ri, tr in enumerate(tbl.findall(qn("tr"))):
        trPr = tr.find(qn("trPr"))
        if trPr is None:
            trPr = mk("trPr")
            tr.insert(0, trPr)
        put(trPr, "cantSplit", order=TRPR_ORDER)
        put(trPr, "trHeight", {"val": "800", "hRule": "exact"}, TRPR_ORDER)
        if ri == 0:
            put(trPr, "tblHeader", order=TRPR_ORDER)
        for tc in tr.findall(qn("tc")):
            tcPr = tc.find(qn("tcPr"))
            if tcPr is None:
                tcPr = mk("tcPr")
                tc.insert(0, tcPr)
            put(tcPr, "vAlign", {"val": "center"}, TCPR_ORDER)
            cp = tc.find(qn("p"))
            if cp is not None:
                cppr = get_or_add_pPr(cp)
                put(cppr, "keepNext", order=PPR_ORDER)
                put(cppr, "jc", {"val": "center"})

    # ---- 7. TOC (levels 2 only) as its own section between title and body --
    toc_paras = [make_toc_para(t, pg, i == 0, i == len(TOC_ENTRIES) - 1)
                 for i, (t, pg) in enumerate(TOC_ENTRIES)]
    anchor = p_title
    for tp in toc_paras:
        anchor.addnext(tp)
        anchor = tp
    # section 1 (title + TOC) ends at the last TOC paragraph
    get_or_add_pPr(toc_paras[-1]).append(
        make_sect(header_rid="rId9", pgnum=0))

    # section 2 (body before table) ends at p_end_body1
    get_or_add_pPr(p_end_body1).append(
        make_sect(header_rid="rId10", footer_rid="rId11", pgnum=1))

    # section 3 (landscape) = caption + table + one trailing empty paragraph
    empty = mk("p")
    eppr = mk("pPr")
    empty.append(eppr)
    erpr = mk("rPr")
    erpr.append(mk("sz", {"val": "2"}))
    eppr.append(erpr)
    eppr.append(make_sect(landscape=True))
    tbl.addnext(empty)

    # final body section
    for sp in body.findall(qn("sectPr")):
        body.remove(sp)
    body.append(make_sect())

    # 8. bookmark marking the last body page for the "共X页" field
    bm = mk("bookmarkStart", {"id": "100", "name": "EndOfBody"})
    get_or_add_pPr(last_body).addnext(bm)
    last_body.append(mk("bookmarkEnd", {"id": "100"}))

    parts["word/document.xml"] = etree.tostring(
        doc, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- numbering / header / footer parts ---------------------------------
    parts["word/numbering.xml"] = NUMBERING_XML.encode("utf-8")
    parts["word/header_toc.xml"] = HEADER_TOC_XML.encode("utf-8")
    parts["word/header_body.xml"] = HEADER_BODY_XML.encode("utf-8")
    parts["word/footer_body.xml"] = FOOTER_BODY_XML.encode("utf-8")

    # ---- relationships -----------------------------------------------------
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    RNS = "http://schemas.openxmlformats.org/package/2006/relationships"
    existing = {r.get("Id") for r in rels}
    for rid, typ, target in [
        ("rId8", "/numbering", "numbering.xml"),
        ("rId9", "/header", "header_toc.xml"),
        ("rId10", "/header", "header_body.xml"),
        ("rId11", "/footer", "footer_body.xml"),
    ]:
        if rid in existing:
            continue
        rel = etree.SubElement(rels, "{%s}Relationship" % RNS)
        rel.set("Id", rid)
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/"
                        "2006/relationships" + typ)
        rel.set("Target", target)
    parts["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- content types -----------------------------------------------------
    CT = "http://schemas.openxmlformats.org/package/2006/content-types"
    ct = etree.fromstring(parts["[Content_Types].xml"])
    have = {o.get("PartName") for o in ct.findall("{%s}Override" % CT)}
    for part, ctype in [
        ("/word/numbering.xml", "application/vnd.openxmlformats-officedocument."
                                "wordprocessingml.numbering+xml"),
        ("/word/header_toc.xml", "application/vnd.openxmlformats-officedocument."
                                 "wordprocessingml.header+xml"),
        ("/word/header_body.xml", "application/vnd.openxmlformats-officedocument."
                                  "wordprocessingml.header+xml"),
        ("/word/footer_body.xml", "application/vnd.openxmlformats-officedocument."
                                  "wordprocessingml.footer+xml"),
    ]:
        if part in have:
            continue
        ov = etree.SubElement(ct, "{%s}Override" % CT)
        ov.set("PartName", part)
        ov.set("ContentType", ctype)
    parts["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    # ---- settings: refresh fields on open ----------------------------------
    sroot = etree.fromstring(parts["word/settings.xml"])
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
    src = sys.argv[1] if len(sys.argv) > 1 else "input/Word.docx"
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    build(src, dst)
