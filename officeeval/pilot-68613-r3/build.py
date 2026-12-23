# -*- coding: utf-8 -*-
import copy, re, sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_HEADER_FOOTER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.opc.packuri import PackURI

SRC = sys.argv[1] if len(sys.argv)>1 else 'officeeval/pilot-68613-r3/input/WORD.docx'

def E(tag, **attrs):
    el = OxmlElement(tag)
    for k,v in attrs.items():
        el.set(qn(k if ':' in k else 'w:'+k), str(v))
    return el

FW = {}
for i in range(26):
    FW[chr(0xFF21+i)] = chr(ord('A')+i)
    FW[chr(0xFF41+i)] = chr(ord('a')+i)
def transpose(t):
    t = ''.join(FW.get(c,c) for c in t)
    t = t.replace('猩猩','行星')
    return t

def set_vanish(run_el):
    rPr = run_el.find(qn('w:rPr'))
    if rPr is None:
        rPr = E('w:rPr'); run_el.insert(0, rPr)
    # remove existing vanish
    for v in rPr.findall(qn('w:vanish')):
        rPr.remove(v)
    rPr.append(E('w:vanish'))

def rpr_fonts(east='微软雅黑', ascii_='Arial', cs='Arial'):
    rPr = E('w:rPr')
    rf = E('w:rFonts', **{'w:ascii':ascii_, 'w:hAnsi':ascii_, 'w:eastAsia':east, 'w:cs':cs})
    rPr.append(rf)
    return rPr

def add_sz(rPr, sz, szcs=None):
    rPr.append(E('w:sz', **{'w:val':sz}))
    rPr.append(E('w:szCs', **{'w:val':szcs if szcs is not None else sz}))

def make_text(text):
    t = E('w:t')
    t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    t.text = text
    return t

def rebuild_para(p, body_parts):
    """body_parts: list of dicts describing runs; plus props already appended by caller after? 
       Here we clear p and set pPr supplied separately."""
    for ch in list(p):
        p.remove(ch)

doc = Document(SRC)
body = doc.element.body
paras = list(doc.paragraphs)          # 20 paragraph objects
pel = [p._p for p in paras]
texts = [p.text for p in paras]
assert len(pel)==20, len(pel)

# ---------- transposition helpers on existing runs ----------
def transpose_para(p_el):
    for t in p_el.iter(qn('w:t')):
        if t.text:
            t.text = transpose(t.text)

# ---------- P0 title ----------
p0 = pel[0]
transpose_para(p0)
pPr0 = p0.find(qn('w:pPr'))
if pPr0 is None:
    pPr0 = E('w:pPr'); p0.insert(0,pPr0)
# center
for j in pPr0.findall(qn('w:jc')): pPr0.remove(j)
pPr0.insert(0, E('w:jc', **{'w:val':'center'}))
runs0 = p0.findall(qn('w:r'))
assert len(runs0)==2, len(runs0)
# hidden <标题>
set_vanish(runs0[1])
# title run rPr rebuild
tr = runs0[0]
old = tr.find(qn('w:rPr'))
if old is not None: tr.remove(old)
rPr = E('w:rPr')
rPr.append(E('w:rFonts', **{'w:ascii':'黑体','w:hAnsi':'黑体','w:eastAsia':'黑体','w:cs':'黑体'}))
rPr.append(E('w:b')); rPr.append(E('w:bCs'))
rPr.append(E('w:spacing', **{'w:val':'200'}))
rPr.append(E('w:sz', **{'w:val':'52'})); rPr.append(E('w:szCs', **{'w:val':'52'}))
# text effect: no fill
tf = E('w14:textFill'); tf.append(E('w14:noFill')); rPr.append(tf)
# text outline 1pt dark red C00000
to = E('w14:textOutline', **{'w14:w':'12700','w14:cap':'flat','w14:cmpd':'sng','w14:algn':'ctr'})
sf = E('w14:solidFill'); clr = E('w14:srgbClr', **{'w14:val':'C00000'}); sf.append(clr); to.append(sf)
to.append(E('w14:prstDash', **{'w14:val':'solid'}))
rPr.append(to)
# reflection half, 8pt offset
ref = E('w14:reflection', **{'w14:blurRad':'0','w14:stA':'50000','w14:endA':'300','w14:endPos':'23900',
                             'w14:dist':'101600','w14:dir':'5400000','w14:fadeDir':'5400000',
                             'w14:sy':'-50000','w14:algn':'bl','w14:rotWithShape':'0'})
rPr.append(ref)
tr.insert(0, rPr)

# ---------- body paragraphs P1..P8 ----------
for idx in range(1,9):
    p = pel[idx]
    t = texts[idx]
    if idx==1:
        vis = t.replace('<正文开始>','')
    elif idx==8:
        vis = t.replace('<正文结束>','')
    else:
        vis = t
    vis = transpose(vis)
    # pPr
    pPr = E('w:pPr')
    if idx==1:
        # drop cap frame
        pPr.append(E('w:framePr', **{'w:dropCap':'drop','w:lines':'2','w:hSpace':'113',
                                     'w:wrap':'around','w:vAnchor':'text','w:hAnchor':'text'}))
    if idx in (4,5,6):
        numPr = E('w:numPr'); numPr.append(E('w:ilvl', **{'w:val':'0'})); numPr.append(E('w:numId', **{'w:val':'1'}))
        pPr.append(numPr)
    # line spacing 20pt exact
    pPr.append(E('w:spacing', **{'w:line':'400','w:lineRule':'exact'}))
    if idx==1:
        # indent none
        pPr.append(E('w:ind', **{'w:firstLine':'0','w:firstLineChars':'0','w:left':'0','w:leftChars':'0'}))
    else:
        pPr.append(E('w:ind', **{'w:firstLine':'420','w:firstLineChars':'200'}))
    # para mark rPr
    pr_rpr = rpr_fonts(); add_sz(pr_rpr, 21)
    pPr.append(pr_rpr)
    # clear and attach pPr
    for ch in list(p): p.remove(ch)
    p.append(pPr)
    # runs
    if idx==1:
        first = vis[0]; rest = vis[1:]
        # drop cap char first (LO treats first run as drop-cap char)
        r1 = E('w:r'); r1r = rpr_fonts(); add_sz(r1r, 80); r1.append(r1r); r1.append(make_text(first)); p.append(r1)
        # rest of text
        r3 = E('w:r'); r3r = rpr_fonts(); add_sz(r3r, 21); r3.append(r3r); r3.append(make_text(rest)); p.append(r3)
        # hidden token last (kept, not deleted; hidden from display)
        r2 = E('w:r'); r2r = rpr_fonts(); add_sz(r2r, 21); r2.append(r2r); p.append(r2)
        set_vanish(r2)
        tt=E('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); tt.text='<正文开始>'; r2.append(tt)
    elif idx==8:
        r1 = E('w:r'); r1r = rpr_fonts(); add_sz(r1r, 21); r1.append(r1r); r1.append(make_text(vis)); p.append(r1)
        r2 = E('w:r'); r2r = rpr_fonts(); add_sz(r2r, 21); r2.append(r2r); p.append(r2); set_vanish(r2)
        tt=E('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); tt.text='<正文结束>'; r2.append(tt)
    else:
        r1 = E('w:r'); r1r = rpr_fonts(); add_sz(r1r, 21); r1.append(r1r); r1.append(make_text(vis)); p.append(r1)

# ---------- P9 caption: transpose + footnote ref ----------
p9 = pel[9]
transpose_para(p9)
fr = E('w:r')
frPr = E('w:rPr'); frPr.append(E('w:rStyle', **{'w:val':'ac'})); fr.append(frPr)
fr.append(E('w:footnoteReference', **{'w:id':'1'}))
p9.append(fr)

# ---------- Build table from P10..P19 ----------
rows_src = [texts[i] for i in range(10,20)]
grid = []
for s in rows_src:
    cells = s.split('\t')
    if len(cells) < 8:
        cells += ['']*(8-len(cells))
    cells = [transpose(c) for c in cells[:8]]
    grid.append(cells)
assert all(len(r)==8 for r in grid), [len(r) for r in grid]
header0 = grid[0]
header1 = grid[1]
data = grid[2:]   # 8 rows
# sort data by volume (col index 3) numeric desc
def volval(r):
    try: return float(r[3])
    except: return 0.0
data_sorted = sorted(data, key=volval, reverse=True)

CW = [964,1134,964,964,964,964,964,964]  # col widths twips (col index1 =2cm)
ROW_H0 = 907   # 1.6cm
ROW_H = 397    # 0.7cm

def cell_paragraphs(lines, jc, valign, extra_rpr=None):
    ps=[]
    for ln in lines:
        pp=E('w:p'); ppr=E('w:pPr'); ppr.append(E('w:jc', **{'w:val':jc})); pp.append(ppr)
        rr=E('w:r'); rpr=E('w:rPr'); rpr.append(E('w:sz', **{'w:val':'21'})); rpr.append(E('w:szCs', **{'w:val':'21'}))
        rpr.append(E('w:color', **{'w:val':'333333'}))
        rr.append(rpr)
        tt=E('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); tt.text=ln; rr.append(tt)
        pp.append(rr)
        ps.append(pp)
    if not ps:
        ps.append(E('w:p'))
    return ps

def make_tc(width, lines, jc, valign='center', vmerge=None, top_border_double=False):
    tc=E('w:tc'); tcPr=E('w:tcPr')
    tcPr.append(E('w:tcW', **{'w:w':width,'w:type':'dxa'}))
    if vmerge is not None:
        tcPr.append(E('w:vMerge', **{'w:val':vmerge}))
    if top_border_double:
        tb=E('w:tcBorders'); tb.append(E('w:top', **{'w:val':'double','w:sz':'4','w:space':'0','w:color':'FF0000'}))
        tcPr.append(tb)
    # shading
    tcPr.append(E('w:shd', **{'w:val':'clear','w:color':'auto','w:fill':'FCE4D6','w:themeFill':'accent6','w:themeFillTint':'CC'}))
    tcPr.append(E('w:vAlign', **{'w:val':valign}))
    tc.append(tcPr)
    for pp in cell_paragraphs(lines, jc, valign):
        tc.append(pp)
    return tc

tbl = E('w:tbl')
tblPr = E('w:tblPr')
tblPr.append(E('w:tblW', **{'w:w':'0','w:type':'auto'}))
tblPr.append(E('w:jc', **{'w:val':'center'}))
tblB = E('w:tblBorders')
for side in ['top','left','bottom','right']:
    tblB.append(E('w:'+side, **{'w:val':'double','w:sz':'4','w:space':'0','w:color':'FF0000'}))
for side in ['insideH','insideV']:
    tblB.append(E('w:'+side, **{'w:val':'single','w:sz':'6','w:space':'0','w:color':'FF0000'}))
tblPr.append(tblB)
tblPr.append(E('w:shd', **{'w:val':'clear','w:color':'auto','w:fill':'FCE4D6','w:themeFill':'accent6','w:themeFillTint':'CC'}))
tblPr.append(E('w:tblLayout', **{'w:type':'fixed'}))
tcm=E('w:tblCellMar')
tcm.append(E('w:top', **{'w:w':'0','w:type':'dxa'})); tcm.append(E('w:left', **{'w:w':'57','w:type':'dxa'}))
tcm.append(E('w:bottom', **{'w:w':'0','w:type':'dxa'})); tcm.append(E('w:right', **{'w:w':'57','w:type':'dxa'}))
tblPr.append(tcm)
tblPr.append(E('w:tblLook', **{'w:val':'04A0','w:firstRow':'1','w:lastRow':'0','w:firstColumn':'1','w:lastColumn':'0','w:noHBand':'0','w:noVBand':'1'}))
tbl.append(tblPr)
# grid
tg=E('w:tblGrid')
for w in CW: tg.append(E('w:gridCol', **{'w:w':w}))
tbl.append(tg)

# row0 header (vMerge restart) combined texts, and row1 merge continue
for r_i in range(10):
    tr=E('w:tr'); trPr=E('w:trPr'); trPr.append(E('w:trHeight', **{'w:val': ROW_H0 if r_i==0 else ROW_H,'w:hRule':'exact'})); tr.append(trPr)
    if r_i==0:
        for c in range(8):
            tc = make_tc(CW[c], [header0[c], header1[c]], jc='center', vmerge='restart')
            tr.append(tc)
    elif r_i==1:
        for c in range(8):
            tc = make_tc(CW[c], [], jc='center', vmerge='continue')
            tr.append(tc)
    else:
        rowdata = data_sorted[r_i-2]
        for c in range(8):
            jc = 'center' if c==0 else 'right'
            tc = make_tc(CW[c], [rowdata[c]], jc=jc, top_border_double=(r_i==2))
            tr.append(tc)
    tbl.append(tr)

# Insert table after P9, remove P10..P19, add trailing paragraph
parent = p9.getparent()
p9.addnext(tbl)
# trailing paragraph after table
trail = E('w:p'); tbl.addnext(trail)
for i in range(10,20):
    pp = pel[i]
    if pp.getparent() is not None:
        pp.getparent().remove(pp)

# ---------- Sections ----------
base = body.find(qn('w:sectPr'))
def build_sectpr(pgnum=None, cols_num=1, cols_sep=False):
    sp=E('w:sectPr')
    sp.append(E('w:type', **{'w:val':'continuous'}))
    sp.append(E('w:pgSz', **{'w:w':'12240','w:h':'15840','w:orient':'portrait'}))
    sp.append(E('w:pgMar', **{'w:top':'1814','w:right':'1814','w:bottom':'1814','w:left':'1814',
                              'w:header':'720','w:footer':'720','w:gutter':'567'}))
    pb=E('w:pgBorders', **{'w:offsetFrom':'page'})
    for side in ['top','left','bottom','right']:
        pb.append(E('w:'+side, **{'w:val':'apples','w:sz':'160','w:space':'24','w:color':'FF0000'}))
    sp.append(pb)
    if pgnum is not None:
        sp.append(E('w:pgNumType', **{'w:start':pgnum}))
    if cols_num>1:
        sp.append(E('w:cols', **{'w:num':cols_num,'w:sep':'true'}))
    else:
        sp.append(E('w:cols', **{'w:space':'720'}))
    sp.append(E('w:docGrid', **{'w:linePitch':'272'}))
    return sp

# section1 = P1 ; section2 = P2 ; section3 = body (base)
sect1 = build_sectpr(pgnum='3', cols_num=1)
sect2 = build_sectpr(cols_num=2, cols_sep=True)
# Section1 break carried by a tiny empty paragraph after P1 (avoids LO dropping framed drop-cap paragraph)
empty = E('w:p'); epPr = E('w:pPr')
er = E('w:rPr'); er.append(E('w:sz', **{'w:val':'21'})); er.append(E('w:szCs', **{'w:val':'21'})); epPr.append(er)
epPr.append(sect1)
empty.append(epPr)
pel[1].addnext(empty)
# P2 pPr append sect2
p2_pPr = pel[2].find(qn('w:pPr')); p2_pPr.append(sect2)
# replace body sectPr with section3
body.remove(base)
newbase = build_sectpr(cols_num=1)
body.append(newbase)

# ---------- Headers ----------
sections = list(doc.sections)
print('num sections after build:', len(sections))
sec0 = sections[0]
# odd/even headers
def clear_header(hdr):
    el = hdr._element
    for ch in list(el):
        el.remove(ch)
    p = E('w:p'); ppr=E('w:pPr'); ppr.append(E('w:pStyle', **{'w:val':'a3'})); p.append(ppr)
    el.append(p)
    return p

hdr = sec0.header
hdr.is_linked_to_previous = False
hp = clear_header(hdr)
r=E('w:r'); rpr=E('w:rPr'); rpr.append(E('w:rFonts', **{'w:hint':'eastAsia'})); r.append(rpr)
tt=E('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); tt.text='作者：赵雨洁；单位：NCRE'; r.append(tt)
hp.append(r)

even = sec0.even_page_header
even.is_linked_to_previous = False
ep = clear_header(even)
def txt_run(text):
    r=E('w:r'); tt=E('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); tt.text=text; r.append(tt); return r
def field_run(instr, placeholder):
    out=[]
    r=E('w:r'); r.append(E('w:fldChar', **{'w:fldCharType':'begin'})); out.append(r)
    r=E('w:r'); it=E('w:instrText'); it.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); it.text=instr; r.append(it); out.append(r)
    r=E('w:r'); r.append(E('w:fldChar', **{'w:fldCharType':'separate'})); out.append(r)
    r=E('w:r'); tt=E('w:t'); tt.text=placeholder; r.append(tt); out.append(r)
    r=E('w:r'); r.append(E('w:fldChar', **{'w:fldCharType':'end'})); out.append(r)
    return out
ep.append(txt_run('第'))
for x in field_run(' PAGE ', '3'): ep.append(x)
ep.append(txt_run('页/共'))
for x in field_run(' NUMPAGES ', '1'): ep.append(x)
ep.append(txt_run('页'))

# ---------- settings evenAndOddHeaders ----------
settings = doc.settings.element
if settings.find(qn('w:evenAndOddHeaders')) is None:
    ev = E('w:evenAndOddHeaders')
    # insert after defaultTabStop if present, else before drawingGrid..., else append
    anchor = settings.find(qn('w:defaultTabStop'))
    if anchor is not None:
        anchor.addnext(ev)
    else:
        settings.append(ev)

# ---------- footnotes part modify ----------
fn_part = doc.part.part_related_by(RT.FOOTNOTES)
fn_xml = fn_part.blob.decode('utf-8')
footnote = ('<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="aa"/>'
            '<w:rPr><w:rStyle w:val="ac"/></w:rPr></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="ac"/></w:rPr><w:footnoteRef/></w:r>'
            '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
            '<w:t xml:space="preserve"> 数据来源：百度百科</w:t></w:r></w:p></w:footnote>')
fn_xml2 = fn_xml.replace('</w:footnotes>', footnote+'</w:footnotes>')
fn_part._blob = fn_xml2.encode('utf-8')

# ---------- numbering part add ----------
numbering_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
'<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
'<w:abstractNum w:abstractNumId="0">'
'<w:multiLevelType w:val="singleLevel"/>'
'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="●"/>'
'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>'
'<w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:hint="eastAsia"/></w:rPr>'
'</w:lvl></w:abstractNum>'
'<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
'</w:numbering>')
num_content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'
num_part = Part(PackURI('/word/numbering.xml'), num_content_type, numbering_xml.encode('utf-8'), doc.part.package)
doc.part.relate_to(num_part, RT.NUMBERING)

doc.save(SRC)
print('SAVED', SRC)
