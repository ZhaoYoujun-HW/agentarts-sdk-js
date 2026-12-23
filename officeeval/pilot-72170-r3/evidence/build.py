#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build Word.docx for OfficeEval pilot-72170-r3.

Usage (from repository root):
    python3 officeeval/pilot-72170-r3/evidence/build.py \
        officeeval/pilot-72170-r3/input/Word.docx \
        /tmp/out/Word.docx \
        officeeval/pilot-72170-r3/input/图片1.jpg \
        officeeval/pilot-72170-r3/evidence/ctx.json
"""
import sys, os, re, copy, zipfile, shutil
from lxml import etree

W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14= "http://schemas.microsoft.com/office/word/2010/wordml"
R  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V  = "urn:schemas-microsoft-com:vml"
O  = "urn:schemas-microsoft-com:office:office"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
A  = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC= "http://schemas.openxmlformats.org/drawingml/2006/picture"
WPS= "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
PKG= "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NSDECL = ('xmlns:w="%s" xmlns:r="%s" xmlns:w14="%s" xmlns:wp="%s" xmlns:wp14="%s" '
          'xmlns:v="%s" xmlns:o="%s" xmlns:mc="%s" xmlns:a="%s" xmlns:pic="%s" '
          'xmlns:wps="%s" xmlns:w10="urn:schemas-microsoft-com:office:word" '
          'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
          % (W,R,W14,WP,WP14,V,O,MC,A,PIC,WPS))

def qn(t): return "{%s}%s" % (W,t)
def frag(xml):
    root = etree.fromstring(("<root %s>%s</root>" % (NSDECL, xml)).encode("utf-8"))
    return root[0]

def esc(t):
    return (t.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;'))

def load_parts(path):
    z = zipfile.ZipFile(path)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    return parts

def save_parts(parts, path):
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)

# ---------------- generic pPr helper ----------------
P_ORDER = ['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl',
 'numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens','kinsoku',
 'wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi',
 'adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents',
 'suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl',
 'divId','cnfStyle','rPr','sectPr','pPrChange']

def pPr_ensure(p):
    ppr = p.find(qn('pPr'))
    if ppr is None:
        ppr = etree.Element(qn('pPr'))
        p.insert(0, ppr)
    return ppr

def pPr_set(ppr, child):
    """Insert child into ppr in schema order, replacing existing same tag."""
    tag = etree.QName(child).localname
    for ex in ppr.findall(qn(tag)):
        ppr.remove(ex)
    idx = P_ORDER.index(tag) if tag in P_ORDER else len(P_ORDER)
    pos = len(ppr)
    for j, ex in enumerate(ppr):
        ln = etree.QName(ex).localname
        eidx = P_ORDER.index(ln) if ln in P_ORDER else len(P_ORDER)
        if eidx > idx:
            pos = j
            break
    ppr.insert(pos, child)

def set_pstyle(p, sid):
    ppr = pPr_ensure(p)
    e = etree.SubElement(ppr, qn('pStyle')); e.set(qn('val'), sid)
    pPr_set(ppr, e)

def get_text(p):
    out=[]
    for r in p.iter(qn('r')):
        for c in r:
            if c.tag == qn('t'): out.append(c.text or '')
            elif c.tag == qn('tab'): out.append('\t')
            elif c.tag == qn('br'): out.append('\n')
    return ''.join(out)

def clear_content(p):
    for c in list(p):
        if c.tag != qn('pPr'):
            p.remove(c)

def mkrun(text, rpr_xml=''):
    x = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (
        ('<w:rPr>%s</w:rPr>'%rpr_xml) if rpr_xml else '', esc(text))
    return frag(x)

def add_field_char_run(kind, dirty=False):
    d = ' w:dirty="true"' if dirty else ''
    return frag('<w:r><w:fldChar w:fldCharType="%s"%s/></w:r>' % (kind, d))

def add_instr(text):
    return frag('<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>' % esc(text))

def add_text_run(text, rpr_xml=''):
    return mkrun(text, rpr_xml)

# ---------------- phase helpers ----------------
def get_style(st, sid):
    for s in st.findall(qn('style')):
        if s.get(qn('styleId')) == sid:
            return s
    return None

def modify_styles(parts):
    st = etree.fromstring(parts['word/styles.xml'])
    ac = get_style(st, 'ac')
    ppr = ac.find(qn('pPr'))
    if ppr is None:
        ppr = etree.Element(qn('pPr')); ac.append(ppr)
    ind = frag('<w:ind w:firstLineChars="200" w:firstLine="420"/>')
    pPr_set(ppr, ind)
    sp = frag('<w:spacing w:beforeLines="50" w:before="50" w:afterLines="50" w:after="50"/>')
    pPr_set(ppr, sp)

    # 项目符号列表 style copied from 项目符号列表.docx (bullet list, target bullet numId=2)
    style = frag('<w:style w:type="paragraph" w:customStyle="1" w:styleId="a100">'
                 '<w:name w:val="项目符号列表"/><w:qFormat/>'
                 '<w:pPr><w:numPr><w:numId w:val="2"/></w:numPr>'
                 '<w:spacing w:beforeLines="50" w:before="50" w:afterLines="50" w:after="50"/>'
                 '<w:ind w:left="420" w:hanging="420"/></w:pPr></w:style>')
    st.append(style)
    # caption style
    cap = frag('<w:style w:type="paragraph" w:styleId="a101">'
               '<w:name w:val="caption"/><w:basedOn w:val="a"/><w:qFormat/>'
               '<w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>'
               '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>')
    st.append(cap)
    parts['word/styles.xml'] = etree.tostring(st, xml_declaration=True, encoding='UTF-8', standalone=True)

def modify_numbering(parts):
    nr = etree.fromstring(parts['word/numbering.xml'])
    # heading1 numbering -> 第%1章
    for a in nr.findall(qn('abstractNum')):
        if a.get(qn('abstractNumId')) == '0':
            lvl0 = None
            for lvl in a.findall(qn('lvl')):
                if lvl.get(qn('ilvl')) == '0':
                    lvl0 = lvl; break
            if lvl0 is not None:
                for ex in lvl0.findall(qn('suff')): lvl0.remove(ex)
                lt = lvl0.find(qn('lvlText'))
                lt.set(qn('val'), '第%1章')
                # insert suff space before lvlText
                suff = frag('<w:suff w:val="space"/>')
                lvl0.insert(list(lvl0).index(lt), suff)
    # new singleLevel decimal "1)" numbering
    new_abs = frag('<w:abstractNum w:abstractNumId="20">'
                   '<w:multiLevelType w:val="singleLevel"/>'
                   '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
                   '<w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/>'
                   '<w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr></w:lvl>'
                   '</w:abstractNum>')
    # insert after last abstractNum
    last_abs = nr.findall(qn('abstractNum'))[-1]
    last_abs.addnext(new_abs)
    new_num = frag('<w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num>')
    # insert after last num
    nums = nr.findall(qn('num'))
    if nums:
        nums[-1].addnext(new_num)
    else:
        nr.append(new_num)
    parts['word/numbering.xml'] = etree.tostring(nr, xml_declaration=True, encoding='UTF-8', standalone=True)

def add_cover_media(parts, img_path):
    parts['word/media/image_cover.jpg'] = open(img_path,'rb').read()
    rels = etree.fromstring(parts['word/_rels/document.xml.rels'])
    rel = etree.SubElement(rels, '{%s}Relationship' % PKG)
    rel.set('Id','rId100'); rel.set('Type', R+'/image'); rel.set('Target','media/image_cover.jpg')
    parts['word/_rels/document.xml.rels'] = etree.tostring(rels, xml_declaration=True, encoding='UTF-8', standalone=True)
    # content types default jpg
    ct = etree.fromstring(parts['[Content_Types].xml'])
    exts = set(d.get('Extension') for d in ct.findall('{%s}Default' % CT))
    if 'jpg' not in exts:
        d = etree.SubElement(ct, '{%s}Default' % CT); d.set('Extension','jpg'); d.set('ContentType','image/jpeg')
    parts['[Content_Types].xml'] = etree.tostring(ct, xml_declaration=True, encoding='UTF-8', standalone=True)

def cover_paras():
    title = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/><w:b/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr><w:t>供应链中的库存管理研究</w:t></w:r></w:p>'
    author = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="楷体"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>林楚楠</w:t></w:r></w:p>'
    major = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="楷体"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>企业管理</w:t></w:r></w:p>'
    box_xml = ('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
      '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658241" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
      '<wp:simplePos x="0" y="0"/>'
      '<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>'
      '<wp:positionV relativeFrom="page"><wp:posOffset>1400000</wp:posOffset></wp:positionV>'
      '<wp:extent cx="5486400" cy="1828800"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
      '<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="900" name="TextBox 900"/><wp:cNvGraphicFramePr/>'
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
      '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5486400" cy="1828800"/></a:xfrm>'
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>'
      '<wps:txbx><w:txbxContent>'+title+author+major+'</w:txbxContent></wps:txbx>'
      '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0" upright="1"><a:noAutofit/></wps:bodyPr>'
      '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>')
    img_xml = ('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
      '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658242" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
      '<wp:simplePos x="0" y="0"/>'
      '<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>'
      '<wp:positionV relativeFrom="page"><wp:posOffset>7600000</wp:posOffset></wp:positionV>'
      '<wp:extent cx="2340000" cy="1561000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
      '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>'
      '<wp:docPr id="901" name="图片 901"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
      '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="图片1"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>'
      '<pic:blipFill><a:blip r:embed="rId100"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2340000" cy="1561000"/></a:xfrm>'
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln><a:noFill/></a:ln>'
      '<a:effectLst><a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dist="38100" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>'
      '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>')
    return frag(box_xml), frag(img_xml)

def strip_fields(p, pred):
    children = list(p)
    i = 0
    while i < len(children):
        c = children[i]
        fc = c.find(qn('fldChar')) if c.tag == qn('r') else None
        if fc is not None and fc.get(qn('fldCharType')) == 'begin':
            depth = 0; j = i; instr = ''; seq = []
            while j < len(children):
                cc = children[j]; seq.append(cc)
                f2 = cc.find(qn('fldChar')) if cc.tag == qn('r') else None
                if f2 is not None and f2.get(qn('fldCharType')) == 'begin': depth += 1
                if f2 is not None and f2.get(qn('fldCharType')) == 'end':
                    depth -= 1
                    if depth == 0:
                        break
                for it in cc.iter(qn('instrText')): instr += (it.text or '')
                j += 1
            if pred(instr):
                for cc in seq: p.remove(cc)
                children = list(p); i = 0; continue
            i = j + 1; continue
        i += 1

def append_xe(p, term):
    p.append(add_field_char_run('begin'))
    p.append(add_instr(' XE "%s" ' % term))
    p.append(add_field_char_run('end'))

def pPr_rm(p, tag):
    ppr = p.find(qn('pPr'))
    if ppr is None: return
    for ex in ppr.findall(qn(tag)): ppr.remove(ex)

def make_sectpr(footer_rid, fmt, start):
    s = '<w:sectPr>'
    if footer_rid:
        s += '<w:footerReference w:type="default" r:id="%s"/>' % footer_rid
    s += '<w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr>'
    s += '<w:endnotePr><w:pos w:val="sectEnd"/><w:numFmt w:val="decimal"/></w:endnotePr>'
    s += '<w:type w:val="nextPage"/>'
    s += '<w:pgSz w:w="11906" w:h="16838"/>'
    s += '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>'
    if fmt:
        s += '<w:pgNumType w:fmt="%s"%s/>' % (fmt, (' w:start="%s"' % start) if start else '')
    s += '<w:cols w:space="720"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>'
    return frag(s)

def attach_sectpr(p, sect):
    ppr = pPr_ensure(p)
    for ex in ppr.findall(qn('sectPr')): ppr.remove(ex)
    ppr.append(sect)

def transform_content(parts, img_path, ctx=None):
    doc = etree.fromstring(parts['word/document.xml'])
    body = doc.find(qn('body'))
    orig_p = [c for c in body if c.tag == qn('p')]
    assert len(orig_p) == 175, len(orig_p)
    # strip all pre-existing section properties so sections are rebuilt cleanly
    for _p in orig_p:
        pPr_rm(_p, 'sectPr')

    # ---- cover ----
    box, imgp = cover_paras()
    body.insert(0, imgp)
    body.insert(0, box)

    # ---- TOC & 图表目录 ----
    def _toc_level(text):
        m = re.match(r'^(\d+(?:\.\d+)*)', text)
        if m:
            return text.count('.') + 1
        return 1

    def set_field_entries(p, instr, entries):
        clear_content(p)
        p.append(add_field_char_run('begin', dirty=True))
        p.append(add_instr(instr))
        p.append(add_field_char_run('separate'))
        if not entries:
            p.append(add_field_char_run('end'))
            return [p]
        created = [p]; prev = p
        for i,(text,page) in enumerate(entries):
            tp = prev if i == 0 else frag('<w:p/>')
            if i > 0:
                body.insert(body.index(prev)+1, tp); created.append(tp)
            lvl = _toc_level(str(text))
            ppr = pPr_ensure(tp)
            pPr_set(ppr, frag('<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8306"/></w:tabs>'))
            if lvl > 1:
                pPr_set(ppr, frag('<w:ind w:left="%d"/>' % (240*(lvl-1))))
            tp.append(mkrun(str(text)))
            tp.append(frag('<w:r><w:tab/></w:r>'))
            tp.append(mkrun(str(page)))
            prev = tp
        created[-1].append(add_field_char_run('end'))
        return created

    toc_entries = (ctx or {}).get('toc') or []
    fig_entries = (ctx or {}).get('fig') or []
    set_field_entries(orig_p[2], r' TOC \o "1-3" \h \z \u ', toc_entries)
    set_field_entries(orig_p[4], r' TOC \c "图" \h \z ', fig_entries)

    # ---- captions ----
    captions = {22:('库存的分类',1),52:('最优订货批量',2),56:('库存水平的周期性变动',3),
                61:('库存的ABC分类法',4),82:('供应链中的库存波动',5),91:('VMI管理模式',6),
                123:('JMI的管理模式',7)}
    for idx,(title,n) in captions.items():
        p = orig_p[idx]
        clear_content(p)
        set_pstyle(p, 'a101')
        pPr = pPr_ensure(p)
        pPr_set(pPr, frag('<w:jc w:val="center"/>'))
        bms = frag('<w:bookmarkStart w:id="%d" w:name="_RefFig%d"/>' % (500+n, n))
        p.append(bms)
        p.append(mkrun('图'))
        p.append(add_field_char_run('begin'))
        p.append(add_instr(' SEQ 图 \\* ARABIC '))
        p.append(add_field_char_run('separate'))
        p.append(mkrun(str(n)))
        p.append(add_field_char_run('end'))
        p.append(frag('<w:bookmarkEnd w:id="%d"/>' % (500+n)))
        p.append(frag('<w:r><w:tab/></w:r>'))
        p.append(mkrun(title))

    # ---- cross references ----
    refs = {19:1,50:2,54:3,59:4,80:5,89:6,121:7}
    for idx,n in refs.items():
        p = orig_p[idx]
        hl = [r for r in p if r.tag==qn('r') and r.find(qn('rPr')) is not None
              and r.find(qn('rPr')).find(qn('highlight')) is not None]
        if not hl:
            print('WARN no highlighted run in', idx); continue
        firstpos = list(p).index(hl[0])
        for r in hl: p.remove(r)
        seq = [add_field_char_run('begin'), add_instr(' REF _RefFig%d \\h ' % n),
               add_field_char_run('separate'), mkrun('图 %d' % n), add_field_char_run('end')]
        for k,e in enumerate(seq):
            p.insert(firstpos+k, e)

    # ---- index entries ----
    for p in orig_p:
        strip_fields(p, lambda ins: ('XE' in ins and '供应链' in ins))
    for p in orig_p:
        strip_fields(p, lambda ins: ('XE' in ins and 'ABC分类法' in ins))
    for idx in (58,59,61,62,138):
        append_xe(orig_p[idx], 'ABC分类法')

    # ---- rebuild index cached result ----
    if ctx and ctx.get('index'):
        for p in orig_p[152:172]:
            if p in body:
                body.remove(p)
        end_p = orig_p[173]
        prev = orig_p[151]
        for letter, items in ctx['index']:
            hp = frag('<w:p/>'); pPr_ensure(hp); set_pstyle(hp, 'ab')
            hp.append(mkrun(letter))
            body.insert(body.index(prev)+1, hp); prev = hp
            for term, pages in items:
                ep = frag('<w:p/>'); eppr = pPr_ensure(ep); set_pstyle(ep, '11')
                pPr_set(eppr, frag('<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="3700"/></w:tabs>'))
                pPr_set(eppr, frag('<w:ind w:left="0" w:right="0" w:hanging="0"/>'))
                ep.append(mkrun(term))
                ep.append(frag('<w:r><w:tab/></w:r>'))
                ep.append(mkrun(str(pages)))
                body.insert(body.index(prev)+1, ep); prev = ep

    # ---- 2.1.2 numbered list -> auto 1) 2) 3) ----
    for idx in range(25,31):
        p = orig_p[idx]
        ppr = pPr_ensure(p)
        pPr_set(ppr, frag('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="20"/></w:numPr>'))
        pPr_set(ppr, frag('<w:ind w:left="420" w:hanging="420" w:firstLine="0" w:firstLineChars="0"/>'))
        for r in p.findall(qn('r')):
            t = r.find(qn('t'))
            if t is not None and re.fullmatch(r'\(\d+\)', (t.text or '')):
                t.text = ''

    # ---- 项目符号列表 style on 2.2.1 list ----
    for idx in (47,48,49):
        set_pstyle(orig_p[idx], 'a100')

    # ---- outline levels for 摘要/参考书目/专业词汇索引 ----
    for idx in (5,141,150):
        ppr = pPr_ensure(orig_p[idx])
        pPr_set(ppr, frag('<w:outlineLvl w:val="0"/>'))
    for idx in (141,150):
        for r in orig_p[idx].findall(qn('r')):
            rpr = r.find(qn('rPr'))
            if rpr is None:
                rpr = etree.Element(qn('rPr')); r.insert(0, rpr)
            if rpr.find(qn('b')) is None: rpr.append(frag('<w:b/>'))
            if rpr.find(qn('sz')) is None: rpr.append(frag('<w:sz w:val="28"/>'))

    # ---- remove empty paragraphs ----
    def is_empty(p):
        if p is box or p is imgp: return False
        if p.find('.//'+qn('drawing')) is not None: return False
        if p.find('.//'+qn('pict')) is not None: return False
        if p.find('.//'+qn('AlternateContent')) is not None: return False
        if p.find('.//'+qn('instrText')) is not None: return False
        if p.find('.//'+qn('fldChar')) is not None: return False
        if p.find('.//'+qn('fldSimple')) is not None: return False
        if get_text(p).strip() != '': return False
        ppr = p.find(qn('pPr'))
        if ppr is not None and ppr.find(qn('sectPr')) is not None: return False
        return True
    for p in list(body):
        if p.tag == qn('p') and is_empty(p):
            body.remove(p)

    # ---- sections ----
    starts = [box, orig_p[1], orig_p[3], orig_p[5], orig_p[10], orig_p[15],
              orig_p[67], orig_p[83], orig_p[136], orig_p[141], orig_p[150]]
    plist = [c for c in body if c.tag == qn('p')]
    pos = [plist.index(el) for el in starts]
    assert pos == sorted(pos) and pos[0] == 0, pos
    cfg = [(None,None,None),          # cover
           ('rId101','upperRoman','1'),# 目录
           ('rId101','upperRoman',None),# 图表目录
           ('rId102','decimal','1'),    # 摘要
           ('rId102','decimal',None),   # 1.引言
           ('rId102','decimal',None),   # 2
           ('rId102','decimal',None),   # 3
           ('rId102','decimal',None),   # 4
           ('rId102','decimal',None),   # 5
           ('rId102','decimal',None),   # 参考书目
           ('rId102','decimal',None)]   # 专业词汇索引
    for i in range(10):
        last_el = plist[pos[i+1]-1]
        attach_sectpr(last_el, make_sectpr(*cfg[i]))
    # body final sectPr
    for ex in body.findall(qn('sectPr')): body.remove(ex)
    body.append(make_sectpr(*cfg[10]))

    return etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)

def add_footers(parts):
    ftr_tpl = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      '<w:ftr %s><w:p><w:pPr><w:pStyle w:val="a5"/><w:jc w:val="center"/></w:pPr>'
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
      '<w:r><w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
      '<w:r><w:rPr><w:noProof/></w:rPr><w:t>1</w:t></w:r>'
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>' % NSDECL)
    parts['word/footer2.xml'] = ftr_tpl.encode('utf-8')
    parts['word/footer3.xml'] = ftr_tpl.encode('utf-8')
    # relationships
    rels = etree.fromstring(parts['word/_rels/document.xml.rels'])
    for rid, tgt in (('rId101','footer2.xml'),('rId102','footer3.xml')):
        r = etree.SubElement(rels, '{%s}Relationship' % PKG)
        r.set('Id', rid); r.set('Type', R+'/footer'); r.set('Target', tgt)
    parts['word/_rels/document.xml.rels'] = etree.tostring(rels, xml_declaration=True, encoding='UTF-8', standalone=True)
    # content types
    ct = etree.fromstring(parts['[Content_Types].xml'])
    for pn in ('/word/footer2.xml','/word/footer3.xml'):
        o = etree.SubElement(ct, '{%s}Override' % CT)
        o.set('PartName', pn)
        o.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml')
    parts['[Content_Types].xml'] = etree.tostring(ct, xml_declaration=True, encoding='UTF-8', standalone=True)

def set_update_fields(parts):
    st = etree.fromstring(parts['word/settings.xml'])
    if st.find(qn('updateFields')) is None:
        e = etree.Element(qn('updateFields')); e.set(qn('val'), 'true')
        anchor = st.find(qn('hdrShapeDefaults'))
        if anchor is None: anchor = st.find(qn('footnotePr'))
        if anchor is None: anchor = st.find(qn('compat'))
        if anchor is not None:
            anchor.addprevious(e)
        else:
            st.append(e)
    parts['word/settings.xml'] = etree.tostring(st, xml_declaration=True, encoding='UTF-8', standalone=True)

def convert_footnotes_to_endnotes(parts):
    # document references footnote->endnote
    doc = etree.fromstring(parts['word/document.xml'])
    body = doc.find(qn('body'))
    for fr in list(body.iter(qn('footnoteReference'))):
        e = etree.Element(qn('endnoteReference'))
        for k,v in fr.attrib.items(): e.set(k,v)
        fr.getparent().replace(fr, e)
    parts['word/document.xml'] = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)
    # footnotes -> endnotes
    fn = etree.fromstring(parts['word/footnotes.xml'])
    en = etree.fromstring(parts['word/endnotes.xml'])
    moved = []
    for note in list(fn):
        if etree.QName(note).localname != 'footnote': continue
        if note.get(qn('id')) in ('-1','0'): continue
        new = etree.Element(qn('endnote'))
        for k,v in note.attrib.items(): new.set(k,v)
        for child in note: new.append(copy.deepcopy(child))
        en.append(new)
        moved.append(note.get(qn('id')))
    for note in list(fn):
        if etree.QName(note).localname == 'footnote' and note.get(qn('id')) not in ('-1','0'):
            fn.remove(note)
    parts['word/endnotes.xml'] = etree.tostring(en, xml_declaration=True, encoding='UTF-8', standalone=True)
    parts['word/footnotes.xml'] = etree.tostring(fn, xml_declaration=True, encoding='UTF-8', standalone=True)
    return moved

def build(src, out, img_path, ctx=None):
    parts = load_parts(src)
    add_cover_media(parts, img_path)
    modify_styles(parts)
    modify_numbering(parts)
    parts['word/document.xml'] = transform_content(parts, img_path, ctx)
    add_footers(parts)
    set_update_fields(parts)
    moved = convert_footnotes_to_endnotes(parts)
    save_parts(parts, out)
    print('built', out, 'moved endnotes:', len(moved))

if __name__ == '__main__':
    import json
    src = sys.argv[1] if len(sys.argv)>1 else 'officeeval/pilot-72170-r3/input/Word.docx'
    out = sys.argv[2] if len(sys.argv)>2 else '/tmp/build72170/Word.docx'
    img = sys.argv[3] if len(sys.argv)>3 else os.path.join(os.path.dirname(src),'图片1.jpg')
    ctx = None
    if len(sys.argv)>4 and sys.argv[4] not in ('','none','None'):
        ctx = json.load(open(sys.argv[4], encoding='utf-8'))
    elif os.path.exists(os.path.join(os.path.dirname(os.path.abspath(__file__)),'ctx.json')):
        ctx = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)),'ctx.json'), encoding='utf-8'))
    build(src, out, img, ctx)
