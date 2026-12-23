# -*- coding: utf-8 -*-
"""Build the formatted OfficeEval pilot-68613-r1 WORD.docx from the original input.

Raw OOXML rewrite approach: read every part of the package, transform
word/document.xml and related parts, then re-zip.
"""
import os, copy, zipfile
from lxml import etree
from xml.sax.saxutils import escape

BASE = "/tmp/b68613"
SRC = os.path.join(BASE, "src")
# OUT is defined after input path resolution

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"

def w(tag):
    return "{%s}%s" % (W, tag)

def frag(xml):
    root = etree.fromstring(
        ('<root xmlns:w="%s" xmlns:r="%s" xmlns:w14="%s">%s</root>' % (W, R, W14, xml)).encode("utf-8"))
    return root[0]

# ---------------------------------------------------------------- load parts
def read_parts():
    z = zipfile.ZipFile(OUT if os.path.exists(OUT) else os.path.join(BASE, "orig.docx"))
    data = {n: z.read(n) for n in z.namelist()}
    z.close()
    return data

import sys
INPUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "input", "WORD.docx")
OUT = INPUT
_zin = zipfile.ZipFile(INPUT, "r")
parts = {n: _zin.read(n) for n in _zin.namelist()}
_zin.close()

doc = etree.fromstring(parts["word/document.xml"])
body = doc.find(w("body"))
top_paras = [c for c in body if c.tag == w("p")]
assert len(top_paras) == 20, len(top_paras)
title_p = top_paras[0]
body_ps = top_paras[1:9]
table_title_p = top_paras[9]
data_ps = top_paras[10:20]

# ---------------------------------------------------------------- text helpers
def fw2hw(s):
    out = []
    for ch in s:
        o = ord(ch)
        if 0xFF21 <= o <= 0xFF3A or 0xFF41 <= o <= 0xFF5A:
            out.append(chr(o - 0xFEE0))
        else:
            out.append(ch)
    return "".join(out)

def para_text(p):
    out = []
    for r in p.findall(w("r")):
        for node in r.iter():
            if node.tag == w("t"):
                out.append(node.text or "")
            elif node.tag == w("tab"):
                out.append("\t")
            elif node.tag == w("br"):
                out.append("\n")
    return "".join(out)

# 1a + 1b : fullwidth letters -> halfwidth letters, replace 猩猩 -> 行星
for t in doc.iter(w("t")):
    if t.text:
        t.text = fw2hw(t.text).replace("猩猩", "行星")

# ---------------------------------------------------------------- run / pPr utils
PPR_ORDER = ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl",
    "numPr","suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku",
    "wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi",
    "adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents",
    "suppressOverlap","jc","textDirection","textAlignment","textboxTightWrap","outlineLvl",
    "divId","cnfStyle","rPr","sectPr","pPrChange"]
RPR_ORDER = ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike",
    "outline","shadow","emboss","imprint","noProof","snapToGrid","vanish","webHidden",
    "color","spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr",
    "shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish","oMath"]

def get_ppr(p):
    ppr = p.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        p.insert(0, ppr)
    return ppr

def get_rpr(r):
    rpr = r.find(w("rPr"))
    if rpr is None:
        rpr = etree.Element(w("rPr"))
        r.insert(0, rpr)
    return rpr

def insert_ordered(parent, el, order):
    ln = etree.QName(el).localname
    idx = order.index(ln) if ln in order else len(order)
    for ch in list(parent):
        l2 = etree.QName(ch).localname
        if l2 in order and order.index(l2) > idx:
            ch.addprevious(el)
            return
    parent.append(el)

def put(parent, tag, order, attrs=None, xml=None):
    existing = parent.find(w(tag))
    if existing is not None:
        parent.remove(existing)
    el = frag(xml) if xml is not None else etree.Element(w(tag))
    if attrs:
        for k, v in attrs.items():
            el.set(w(k), v)
    insert_ordered(parent, el, order)
    return el

def drop(parent, tag):
    e = parent.find(w(tag))
    if e is not None:
        parent.remove(e)

# ---------------------------------------------------------------- 1c hide tokens
def hide_tokens(p, tokens):
    runs = p.findall(w("r"))
    texts = ["".join(x.text or "" for x in r.findall(w("t"))) for r in runs]
    full = "".join(texts)
    if not any(tok in full for tok in tokens):
        return
    ranges = []
    for tok in tokens:
        i = 0
        while True:
            j = full.find(tok, i)
            if j < 0:
                break
            ranges.append((j, j + len(tok)))
            i = j + len(tok)
    bounds = set([0])
    pos = 0
    poslist = []
    for tx in texts:
        poslist.append((pos, pos + len(tx)))
        pos += len(tx)
        bounds.add(pos)
    for a, b in ranges:
        bounds.add(a); bounds.add(b)
    bounds = sorted(bounds)
    pieces = []
    for k in range(len(bounds) - 1):
        a, b = bounds[k], bounds[k + 1]
        if a >= b:
            continue
        idx = None
        for i, (s, e) in enumerate(poslist):
            if s <= a and b <= e:
                idx = i
                break
        if idx is None:
            continue
        s, e = poslist[idx]
        piece = texts[idx][a - s:b - s]
        inside = any(a >= ra and b <= rb for ra, rb in ranges)
        pieces.append((idx, piece, inside))
    for r in runs:
        p.remove(r)
    for idx, piece, inside in pieces:
        newr = copy.deepcopy(runs[idx])
        for ch in list(newr):
            if ch.tag != w("rPr"):
                newr.remove(ch)
        tel = etree.SubElement(newr, w("t"))
        tel.set("{%s}space" % XML, "preserve")
        tel.text = piece
        if inside:
            rpr = newr.find(w("rPr"))
            if rpr is None:
                rpr = etree.Element(w("rPr"))
                newr.insert(0, rpr)
            if rpr.find(w("vanish")) is None:
                insert_ordered(rpr, etree.Element(w("vanish")), RPR_ORDER)
        p.append(newr)

hide_tokens(title_p, ["<标题>"])
hide_tokens(body_ps[0], ["<正文开始>"])
hide_tokens(body_ps[7], ["<正文结束>"])

def move_hidden_last(p):
    runs = p.findall(w("r"))
    def is_hidden(r):
        rpr = r.find(w("rPr"))
        return rpr is not None and rpr.find(w("vanish")) is not None
    vis = [r for r in runs if not is_hidden(r)]
    hid = [r for r in runs if is_hidden(r)]
    for r in runs:
        p.remove(r)
    for r in vis + hid:
        p.append(r)

# drop cap needs the first visible character; keep hidden marker runs after it
move_hidden_last(body_ps[0])

# ---------------------------------------------------------------- 1d title format
def add_text_effects(rpr):
    for tag in ["{%s}textFill" % W14, "{%s}textOutline" % W14, "{%s}reflection" % W14]:
        e = rpr.find(tag)
        if e is not None:
            rpr.remove(e)
    rpr.append(frag('<w14:textFill><w14:noFill/></w14:textFill>'))
    rpr.append(frag('<w14:textOutline w14:w="12700" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr">'
                    '<w14:solidFill><w14:srgbClr w14:val="C00000"/></w14:solidFill>'
                    '<w14:prstDash w14:val="solid"/></w14:textOutline>'))
    rpr.append(frag('<w14:reflection w14:blurRad="6350" w14:stA="50000" w14:endA="300" '
                    'w14:endPos="55000" w14:dist="101600" w14:dir="5400000" w14:fadeDir="5400000" '
                    'w14:sy="-50000" w14:algn="bl" w14:rotWithShape="0"/>'))

def style_title_run(r):
    rpr = get_rpr(r)
    for tag in ["rFonts", "b", "bCs", "sz", "szCs"]:
        drop(rpr, tag)
    put(rpr, "rFonts", RPR_ORDER, {"ascii": "黑体", "hAnsi": "黑体", "cs": "黑体", "eastAsia": "黑体", "hint": "eastAsia"})
    put(rpr, "b", RPR_ORDER)
    put(rpr, "bCs", RPR_ORDER)
    put(rpr, "sz", RPR_ORDER, {"val": "52"})
    put(rpr, "szCs", RPR_ORDER, {"val": "52"})
    put(rpr, "spacing", RPR_ORDER, {"val": "200"})
    add_text_effects(rpr)

# center the title paragraph
ppr = get_ppr(title_p)
put(ppr, "jc", PPR_ORDER, {"val": "center"})
for r in title_p.findall(w("r")):
    txt = "".join(x.text or "" for x in r.findall(w("t")))
    if txt.startswith("太阳系"):
        style_title_run(r)

# ---------------------------------------------------------------- 3 body format
def style_body_run(r):
    rpr = get_rpr(r)
    drop(rpr, "rFonts")
    put(rpr, "rFonts", RPR_ORDER, {"ascii": "Arial", "hAnsi": "Arial",
                                   "eastAsia": "微软雅黑", "cs": "Arial", "hint": "eastAsia"})

def fmt_body_para(p, first_line=True):
    ppr = get_ppr(p)
    drop(ppr, "keepLines")
    put(ppr, "widowControl", PPR_ORDER, {"val": "0"})
    put(ppr, "spacing", PPR_ORDER, {"line": "400", "lineRule": "exact"})
    if first_line:
        put(ppr, "ind", PPR_ORDER, {"firstLineChars": "200", "firstLine": "420",
                                     "left": "0", "right": "0"})
    else:
        put(ppr, "ind", PPR_ORDER, {"firstLineChars": "0", "firstLine": "0",
                                     "left": "0", "right": "0"})
    for r in p.findall(w("r")):
        style_body_run(r)

for p in body_ps:
    fmt_body_para(p, first_line=True)

# first body paragraph: no indent + drop cap (2 lines, 0.2cm from text)
p1 = body_ps[0]
ppr1 = get_ppr(p1)
put(ppr1, "ind", PPR_ORDER, {"firstLineChars": "0", "firstLine": "0", "left": "0", "right": "0"})
put(ppr1, "framePr", PPR_ORDER, {"dropCap": "drop", "lines": "2", "wrap": "around",
                                  "vAnchor": "text", "hAnchor": "text",
                                  "hSpace": "113", "space": "0"})

# fourth to sixth body paragraphs: bullet "●"
for p in body_ps[3:6]:
    ppr = get_ppr(p)
    put(ppr, "numPr", PPR_ORDER, xml='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    put(ppr, "ind", PPR_ORDER, {"left": "420", "hanging": "420",
                                 "firstLineChars": "0", "firstLine": "0"})

# ---------------------------------------------------------------- 4b build table
rows_text = []
for p in data_ps:
    cells = para_text(p).split("\t")
    cells = [c.strip() for c in cells]
    while len(cells) < 8:
        cells.append("")
    rows_text.append(cells[:8])
assert len(rows_text) == 10

header_rows = rows_text[:2]
data_rows = rows_text[2:]
def vol(r):
    try:
        return float(r[3])
    except Exception:
        return -1.0
data_rows.sort(key=vol, reverse=True)

for p in data_ps:
    body.remove(p)

TBL_W = [964, 1134, 964, 964, 964, 964, 964, 964]

def tc_add_child(tcPr, el):
    tc_order = ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap",
                "tcMar","textDirection","tcFitText","vAlign","hideMark"]
    insert_ordered(tcPr, el, tc_order)

def make_p_in_tc(tc, text, jc):
    p = etree.SubElement(tc, w("p"))
    ppr = etree.SubElement(p, w("pPr"))
    spac = etree.SubElement(ppr, w("spacing"))
    spac.set(w("line"), "240"); spac.set(w("lineRule"), "auto")
    spac.set(w("before"), "0"); spac.set(w("after"), "0")
    j = etree.SubElement(ppr, w("jc")); j.set(w("val"), jc)
    if text:
        r = etree.SubElement(p, w("r"))
        rpr = etree.SubElement(r, w("rPr"))
        rf = etree.SubElement(rpr, w("rFonts"))
        rf.set(w("ascii"), "Arial"); rf.set(w("hAnsi"), "Arial")
        rf.set(w("eastAsia"), "宋体"); rf.set(w("hint"), "eastAsia")
        t = etree.SubElement(r, w("t"))
        t.set("{%s}space" % XML, "preserve")
        t.text = text

def make_tc(colidx, width, r_idx, texts, jc):
    tc = etree.Element(w("tc"))
    tcPr = etree.SubElement(tc, w("tcPr"))
    tcW = etree.Element(w("tcW")); tcW.set(w("w"), str(width)); tcW.set(w("type"), "dxa")
    tc_add_child(tcPr, tcW)
    # vertical merge
    if r_idx == 0:
        vm = etree.Element(w("vMerge")); vm.set(w("val"), "restart")
        tc_add_child(tcPr, vm)
    elif r_idx == 1:
        vm = etree.Element(w("vMerge"))
        tc_add_child(tcPr, vm)
    # borders override: boundary between merged header row and first data row
    if r_idx == 1 or r_idx == 2:
        tcb = etree.Element(w("tcBorders"))
        if r_idx == 1:
            b = etree.SubElement(tcb, w("bottom"))
            b.set(w("val"), "double"); b.set(w("sz"), "4"); b.set(w("space"), "0"); b.set(w("color"), "FF0000")
        if r_idx == 2:
            tp = etree.SubElement(tcb, w("top"))
            tp.set(w("val"), "double"); tp.set(w("sz"), "4"); tp.set(w("space"), "0"); tp.set(w("color"), "FF0000")
        tc_add_child(tcPr, tcb)
    # shading: 橙色, 个性色6, 淡色80%
    shd = etree.Element(w("shd"))
    shd.set(w("val"), "clear"); shd.set(w("color"), "auto"); shd.set(w("fill"), "FDEADA")
    shd.set(w("themeColor"), "accent6"); shd.set(w("themeTint"), "CC")
    tc_add_child(tcPr, shd)
    va = etree.Element(w("vAlign")); va.set(w("val"), "center")
    tc_add_child(tcPr, va)
    # content (both header rows keep their own text; the vertical merge
    # concatenates them into one cell, matching Word's merge behaviour)
    make_p_in_tc(tc, texts, jc)
    return tc

tbl = etree.Element(w("tbl"))
tblPr = etree.SubElement(tbl, w("tblPr"))
tw = etree.SubElement(tblPr, w("tblW")); tw.set(w("w"), "7882"); tw.set(w("type"), "dxa")
jc = etree.SubElement(tblPr, w("jc")); jc.set(w("val"), "center")
borders = etree.SubElement(tblPr, w("tblBorders"))
def border(parent, tag, val, sz):
    e = etree.SubElement(parent, w(tag))
    e.set(w("val"), val); e.set(w("sz"), sz); e.set(w("space"), "0"); e.set(w("color"), "FF0000")
border(borders, "top", "double", "4")
border(borders, "left", "double", "4")
border(borders, "bottom", "double", "4")
border(borders, "right", "double", "4")
border(borders, "insideH", "single", "6")
border(borders, "insideV", "single", "6")
layout = etree.SubElement(tblPr, w("tblLayout")); layout.set(w("type"), "fixed")
cellmar = etree.SubElement(tblPr, w("tblCellMar"))
for side in ["top", "left", "bottom", "right"]:
    e = etree.SubElement(cellmar, w(side))
    e.set(w("w"), ("57" if side in ("left", "right") else "0")); e.set(w("type"), "dxa")

tblGrid = etree.SubElement(tbl, w("tblGrid"))
for wd in TBL_W:
    g = etree.SubElement(tblGrid, w("gridCol")); g.set(w("w"), str(wd))

for r_idx in range(10):
    tr = etree.SubElement(tbl, w("tr"))
    trPr = etree.SubElement(tr, w("trPr"))
    etree.SubElement(trPr, w("cantSplit"))
    th = etree.SubElement(trPr, w("trHeight"))
    th.set(w("val"), "907" if r_idx == 0 else "397")
    th.set(w("hRule"), "atLeast")
    for c in range(8):
        if r_idx == 0:
            texts = header_rows[0][c]; jcval = "center"
        elif r_idx == 1:
            texts = header_rows[1][c]; jcval = "center"
        else:
            texts = data_rows[r_idx - 2][c]
            jcval = "center" if c == 0 else "right"
        tc = make_tc(c, TBL_W[c], r_idx, texts, jcval)
        tr.append(tc)

# insert table before final sectPr
final_sect = body.find(w("sectPr"))
final_sect.addprevious(tbl)

# ---------------------------------------------------------------- 4a footnote
fn_doc = etree.fromstring(parts["word/footnotes.xml"])
new_fn = frag('<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/>'
              '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
              '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
              '<w:r><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
              '<w:t xml:space="preserve"> 数据来源：百度百科</w:t></w:r></w:p></w:footnote>')
fn_doc.append(new_fn)
# footnote reference in table title paragraph
ref_run = frag('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
               '<w:footnoteReference w:id="1"/></w:r>')
table_title_p.append(ref_run)

# ---------------------------------------------------------------- 2 sections
def build_sectpr(num_cols=1, sep=False, continuous=True, start=None):
    xml = '<w:sectPr>'
    xml += '<w:headerReference w:type="default" r:id="rId20"/>'
    xml += '<w:headerReference w:type="even" r:id="rId21"/>'
    if continuous:
        xml += '<w:type w:val="continuous"/>'
    xml += '<w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>'
    xml += ('<w:pgMar w:top="1814" w:right="1814" w:bottom="1814" w:left="1814" '
            'w:header="720" w:footer="720" w:gutter="567"/>')
    xml += ('<w:pgBorders w:offsetFrom="page">'
            '<w:top w:val="apples" w:sz="20" w:space="24" w:color="auto"/>'
            '<w:left w:val="apples" w:sz="20" w:space="24" w:color="auto"/>'
            '<w:bottom w:val="apples" w:sz="20" w:space="24" w:color="auto"/>'
            '<w:right w:val="apples" w:sz="20" w:space="24" w:color="auto"/>'
            '</w:pgBorders>')
    if start is not None:
        xml += '<w:pgNumType w:fmt="decimal" w:start="%d"/>' % start
    if num_cols == 2:
        xml += '<w:cols w:num="2" w:sep="1" w:equalWidth="1" w:space="720"/>'
    else:
        xml += '<w:cols w:space="720"/>'
    xml += '<w:docGrid w:linePitch="312"/>'
    xml += '</w:sectPr>'
    return frag(xml)

# Section A = title + first body paragraph (+ an empty section-break
# paragraph, since a drop-cap paragraph must not itself carry a sectPr);
# Section B = second body paragraph (two equal columns with separator);
# Section C is the final body section.
E1 = etree.Element(w("p"))
E1_pPr = etree.SubElement(E1, w("pPr"))
E1_spc = etree.SubElement(E1_pPr, w("spacing"))
E1_spc.set(w("before"), "0"); E1_spc.set(w("after"), "0")
E1_spc.set(w("line"), "240"); E1_spc.set(w("lineRule"), "auto")
E1_pPr.append(build_sectpr(num_cols=1, continuous=False, start=3))
body_ps[0].addnext(E1)
# second body paragraph carries the two-column section break
pprB = get_ppr(body_ps[1])
pprB.append(build_sectpr(num_cols=2, sep=True, continuous=True))
# final section C
new_final = build_sectpr(num_cols=1, continuous=True)
for ch in list(final_sect):
    final_sect.remove(ch)
for ch in list(new_final):
    final_sect.append(ch)

# ---------------------------------------------------------------- headers
header_odd = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:hdr xmlns:w="%s" xmlns:r="%s">'
    '<w:p><w:pPr><w:pStyle w:val="a3"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:hint="eastAsia"/></w:rPr>'
    '<w:t>作者：赵雨洁；单位：NCRE</w:t></w:r></w:p></w:hdr>' % (W, R))

def field_runs(instr):
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>1</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % instr)

header_even = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:hdr xmlns:w="%s" xmlns:r="%s">'
    '<w:p><w:pPr><w:pStyle w:val="a3"/></w:pPr>'
    '<w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:hint="eastAsia"/></w:rPr><w:t>第</w:t></w:r>'
    '%s'
    '<w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:hint="eastAsia"/></w:rPr><w:t>页/共</w:t></w:r>'
    '%s'
    '<w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:hint="eastAsia"/></w:rPr><w:t>页</w:t></w:r>'
    '</w:p></w:hdr>' % (W, R, field_runs("PAGE"), field_runs("NUMPAGES")))

# ---------------------------------------------------------------- numbering part
numbering_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:numbering xmlns:w="%s">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u25cf"/>'
    '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:hint="eastAsia"/></w:rPr></w:lvl>'
    '</w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    '</w:numbering>' % W)

# ---------------------------------------------------------------- settings
settings = etree.fromstring(parts["word/settings.xml"])
if settings.find(w("evenAndOddHeaders")) is None:
    e = etree.Element(w("evenAndOddHeaders"))
    # insert near beginning, after zoom if present
    zoom = settings.find(w("zoom"))
    if zoom is not None:
        zoom.addnext(e)
    else:
        settings.insert(0, e)

# ---------------------------------------------------------------- styles
styles = etree.fromstring(parts["word/styles.xml"])
existing_ids = {s.get(w("styleId")) for s in styles.findall(w("style"))}
STYLE_XML = (
    '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/>'
    '<w:basedOn w:val="a"/><w:link w:val="FootnoteTextChar"/><w:uiPriority w:val="99"/>'
    '<w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '<w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
    '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>'
    '<w:basedOn w:val="a0"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>'
    '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
    '<w:style w:type="character" w:styleId="FootnoteTextChar"><w:name w:val="footnote text char"/>'
    '<w:basedOn w:val="a0"/><w:link w:val="FootnoteText"/><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
)
styles_frag_root = etree.fromstring(('<root xmlns:w="%s">%s</root>' % (W, STYLE_XML)).encode("utf-8"))
for s in list(styles_frag_root):
    sid = s.get(w("styleId"))
    if sid not in existing_ids:
        styles.append(s)

# ---------------------------------------------------------------- rels
rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
existing_rids = {r.get("Id") for r in rels}
new_rels = [
    ("rId20", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header_odd.xml"),
    ("rId21", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header_even.xml"),
    ("rId22", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", "numbering.xml"),
]
for rid, typ, target in new_rels:
    if rid not in existing_rids:
        e = etree.SubElement(rels, "{%s}Relationship" % PR)
        e.set("Id", rid); e.set("Type", typ); e.set("Target", target)

# ---------------------------------------------------------------- content types
ct = etree.fromstring(parts["[Content_Types].xml"])
existing_over = {o.get("PartName") for o in ct.findall("{%s}Override" % CT)}
ct_add = [
    ("/word/header_odd.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
    ("/word/header_even.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
    ("/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"),
]
for pn, ctype in ct_add:
    if pn not in existing_over:
        o = etree.SubElement(ct, "{%s}Override" % CT)
        o.set("PartName", pn); o.set("ContentType", ctype)

# ---------------------------------------------------------------- serialise
def toxml(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

repl = {
    "word/document.xml": toxml(doc),
    "word/footnotes.xml": toxml(fn_doc),
    "word/styles.xml": toxml(styles),
    "word/settings.xml": toxml(settings),
    "word/_rels/document.xml.rels": toxml(rels),
    "[Content_Types].xml": toxml(ct),
    "word/header_odd.xml": header_odd.encode("utf-8"),
    "word/header_even.xml": header_even.encode("utf-8"),
    "word/numbering.xml": numbering_xml.encode("utf-8"),
}

order = ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    written = set()
    for name in order:
        data = repl.get(name, parts[name])
        z.writestr(name, data)
        written.add(name)
    for name, data in repl.items():
        if name not in written:
            z.writestr(name, data)

print("built", OUT, os.path.getsize(OUT))
