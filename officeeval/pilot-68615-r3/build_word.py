#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build WORD.docx for OfficeEval pilot-68615-r3 from input/WORD.docx.

python-docx cannot express the Word-specific text effects / built-in cover /
watermark / multicolumn / drop cap, so this script edits the OOXML package
directly with lxml.
"""
import copy, os, sys, zipfile
from lxml import etree

W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14= "http://schemas.microsoft.com/office/word/2010/wordml"
R  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V  = "urn:schemas-microsoft-com:vml"
O  = "urn:schemas-microsoft-com:office:office"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PKG= "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

def qn(t): return "{%s}%s" % (W, t)
def q14(t): return "{%s}%s" % (W14, t)

NSDECL = ('xmlns:w="%s" xmlns:r="%s" xmlns:w14="%s" xmlns:wp="%s" '
          'xmlns:v="%s" xmlns:o="%s" xmlns:mc="%s"' % (W,R,W14,WP,V,O,MC))

def frag(xml):
    root = etree.fromstring(("<root %s>%s</root>" % (NSDECL, xml)).encode("utf-8"))
    return root[0]

# ---------- reusable effect fragments (Word 2010 w14) ----------
OUTLINE = ('<w14:textOutline w14:w="8890" w14:cap="rnd" w14:cmpd="sng" w14:algn="ctr">'
           '<w14:solidFill><w14:schemeClr w14:val="bg2"><w14:lumMod w14:val="50000"/>'
           '</w14:schemeClr></w14:solidFill><w14:prstDash w14:val="solid"/><w14:bevel/>'
           '</w14:textOutline>')

GRADIENT = ('<w14:textFill><w14:gradFill><w14:gsLst>'
  '<w14:gs w14:pos="0"><w14:schemeClr w14:val="accent2"><w14:alpha w14:val="50000"/>'
  '<w14:lumMod w14:val="90000"/><w14:lumOff w14:val="10000"/></w14:schemeClr></w14:gs>'
  '<w14:gs w14:pos="23000"><w14:schemeClr w14:val="accent2"><w14:lumMod w14:val="89000"/>'
  '</w14:schemeClr></w14:gs>'
  '<w14:gs w14:pos="69000"><w14:schemeClr w14:val="accent2"><w14:lumMod w14:val="75000"/>'
  '</w14:schemeClr></w14:gs>'
  '<w14:gs w14:pos="97000"><w14:schemeClr w14:val="accent2"><w14:lumMod w14:val="70000"/>'
  '</w14:schemeClr></w14:gs></w14:gsLst>'
  '<w14:path w14:path="rect"><w14:fillToRect w14:l="50000" w14:t="50000" w14:r="50000" w14:b="50000"/>'
  '</w14:path></w14:gradFill></w14:textFill>')

SHADOW = ('<w14:shadow w14:blurRad="50800" w14:dist="254000" w14:dir="2700000" '
          'w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">'
          '<w14:srgbClr w14:val="FFFF00"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>')

REFLECTION = ('<w14:reflection w14:blurRad="6350" w14:stA="50000" w14:stPos="0" '
              'w14:endA="300" w14:endPos="50000" w14:dist="60007" w14:dir="5400000" '
              'w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" '
              'w14:ky="0" w14:algn="bl"/>')

PROPS3D = ('<w14:props3d w14:extrusionH="127000" w14:contourW="12700" '
           'w14:prstMaterial="legacyWireframe">'
           '<w14:bevelB w14:w="38100" w14:h="190500" w14:prst="relaxedInset"/>'
           '<w14:extrusionClr><w14:srgbClr w14:val="FF0000"/></w14:extrusionClr>'
           '<w14:contourClr><w14:srgbClr w14:val="7030A0"/></w14:contourClr></w14:props3d>')

GLOW = ('<w14:glow w14:rad="139700"><w14:schemeClr w14:val="accent5">'
        '<w14:alpha w14:val="60000"/><w14:satMod w14:val="175000"/></w14:schemeClr></w14:glow>')

BODY_RPR = ('<w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体"/><w:kern w:val="0"/>'
            '<w:sz w:val="21"/><w:szCs w:val="21"/>')
SHD = '<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>'

def body_ppr(first=False, pstyle=None, numid=None, ilvl=0, jc="left"):
    s = '<w:pPr>'
    if pstyle: s += '<w:pStyle w:val="%s"/>' % pstyle
    s += '<w:widowControl/>'
    if numid is not None:
        s += '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (ilvl, numid)
    s += SHD
    s += '<w:spacing w:afterLines="60" w:after="211" w:line="276" w:lineRule="auto"/>'
    ind = '<w:ind w:leftChars="30" w:left="66" w:rightChars="30" w:right="66"'
    if first: ind += ' w:firstLineChars="200" w:firstLine="441"'
    ind += '/>'
    s += ind
    s += '<w:jc w:val="%s"/>' % jc
    s += '</w:pPr>'
    return s

def run(text, outline=False, extra_rpr=""):
    rpr = '<w:rPr>' + BODY_RPR + extra_rpr + (OUTLINE if outline else '') + '</w:rPr>'
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, esc(text))

def esc(t):
    return (t.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;'))

def p_plain(text, first=False, outline=False):
    return '<w:p>%s%s</w:p>' % (body_ppr(first=first), run(text, outline=outline))

def p_style(text, pstyle, numid, ilvl, first=False):
    return '<w:p>%s%s</w:p>' % (body_ppr(first=first, pstyle=pstyle, numid=numid, ilvl=ilvl),
                                 run(text))


def list_para(text, numid, ilvl=0):
    ppr = ('<w:pPr><w:pStyle w:val="a8"/><w:widowControl/>'
           '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>%s'
           '<w:ind w:firstLineChars="0"/><w:jc w:val="left"/></w:pPr>'
           % (ilvl, numid, SHD))
    return '<w:p>%s%s</w:p>' % (ppr, run(text))

def p_empty(sect=None):
    ppr = '<w:pPr>' + '<w:widowControl/>' + SHD + '<w:jc w:val="left"/>' + (sect or '') + '</w:pPr>'
    return '<w:p>%s</w:p>' % ppr

def p_break():
    return ('<w:p><w:pPr><w:widowControl/>%s<w:jc w:val="center"/></w:pPr>'
            '<w:r><w:br w:type="page"/></w:r></w:p>' % SHD)

def title_para(text):
    rpr = ('<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/>'
           '<w:color w:val="C0504D" w:themeColor="accent2"/><w:sz w:val="30"/><w:szCs w:val="30"/>'
           + SHADOW + REFLECTION + GRADIENT + '</w:rPr>')
    ppr = ('<w:pPr><w:pStyle w:val="5"/>'
           '<w:spacing w:before="60" w:after="60" w:line="276" w:lineRule="auto"/>'
           '<w:jc w:val="center"/>' + rpr + '</w:pPr>')
    return '<w:p>%s<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (ppr, rpr, esc(text))

def dropchar_para(ch):
    rpr = ('<w:rPr><w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体"/><w:kern w:val="0"/>'
           '<w:position w:val="2"/><w:sz w:val="66"/><w:szCs w:val="21"/>' + OUTLINE + '</w:rPr>')
    ppr = ('<w:pPr><w:keepNext/>'
           '<w:framePr w:dropCap="drop" w:lines="2" w:hSpace="113" w:wrap="around" '
           'w:vAnchor="text" w:hAnchor="text"/>' + SHD +
           '<w:spacing w:line="811" w:lineRule="exact"/>'
           '<w:ind w:leftChars="30" w:left="66"/><w:jc w:val="left"/>'
           '<w:textAlignment w:val="baseline"/>' + rpr + '</w:pPr>')
    return '<w:p>%s<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (ppr, rpr, esc(ch))

def caption_para(text):
    inner = ('<w:rFonts w:asciiTheme="minorEastAsia" w:eastAsiaTheme="minorEastAsia" '
             'w:hAnsiTheme="minorEastAsia"/><w:b/><w:kern w:val="0"/><w:sz w:val="28"/>'
             '<w:szCs w:val="21"/>' + PROPS3D)
    rpr = '<w:rPr>' + inner + '</w:rPr>'
    ppr = '<w:pPr><w:widowControl/>' + SHD + '<w:jc w:val="center"/>' + rpr + '</w:pPr>'
    return '<w:p>%s<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (ppr, rpr, esc(text))

# ------------------------- cover page (SDT) -------------------------
def sdt_control(alias, text, size, color="4F81BD", theme="accent1", caps=False,
                pborder=None, after=0):
    cap = '<w:caps/>' if caps else ''
    pdr = ''
    if pborder:
        pdr = ('<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="4F81BD" '
               'w:themeColor="accent1"/><w:bottom w:val="single" w:sz="6" w:space="6" '
               'w:color="4F81BD" w:themeColor="accent1"/></w:pBdr>')
    rpr = ('<w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" '
           'w:hAnsiTheme="majorHAnsi"/>%s<w:color w:val="%s" w:themeColor="%s"/>'
           '<w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>' % (cap, color, theme, size, size))
    sdt = ('<w:sdt><w:sdtPr>%s<w:alias w:val="%s"/><w:tag w:val=""/><w:id w:val="%d"/><w:text/>'
           '</w:sdtPr><w:sdtContent><w:p><w:pPr>%s<w:spacing w:after="%d"/>'
           '<w:jc w:val="center"/>%s</w:pPr><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
           '</w:p></w:sdtContent></w:sdt>'
           % (rpr, alias, abs(hash(alias)) % 1000000000, pdr, after, rpr, rpr, esc(text)))
    return sdt

def cover_sdt():
    parts = []
    parts.append('<w:p><w:pPr><w:spacing w:after="600"/></w:pPr></w:p>')
    parts.append(sdt_control("标题", "大学智慧校园实践", 72, caps=True, pborder=True))
    parts.append(sdt_control("副标题", "智慧校园", 40, after=800))
    parts.append('<w:p><w:pPr><w:pBdr><w:bottom w:val="double" w:sz="6" w:space="1" '
                 'w:color="A6A6A6"/></w:pBdr><w:spacing w:after="600"/><w:jc w:val="center"/>'
                 '</w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r></w:p>')
    parts.append(sdt_control("日期", "2020-9-10", 28, after=200))
    parts.append(sdt_control("公司", "NCRE", 28, after=200))
    parts.append(sdt_control("地址", "北京市海淀区甲5号", 28, after=200))
    parts.append('<w:p><w:pPr><w:spacing w:before="600"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>')
    body = ''.join(parts)
    return ('<w:sdt><w:sdtPr/><w:sdtContent>%s</w:sdtContent></w:sdt>' % body)

# ------------------------- sections -------------------------
PGSZ = '<w:pgSz w:w="11906" w:h="16838"/>'
PGMAR= ('<w:pgMar w:top="1701" w:right="1418" w:bottom="1701" w:left="1418" '
        'w:header="1134" w:footer="1134" w:gutter="1134"/>')
GRID = '<w:docGrid w:type="linesAndChars" w:linePitch="353" w:charSpace="2139"/>'
HREF = '<w:headerReference w:type="default" r:id="rId50"/>'

def sect_normal():
    return '<w:sectPr>%s%s%s<w:cols w:space="425"/>%s</w:sectPr>' % (HREF,PGSZ,PGMAR,GRID)

def sect_2col():
    return ('<w:sectPr>%s<w:type w:val="continuous"/>%s%s'
            '<w:cols w:num="2" w:sep="1" w:space="676" w:equalWidth="0">'
            '<w:col w:w="3300" w:space="676"/><w:col w:w="3960"/></w:cols>%s</w:sectPr>'
            % (HREF,PGSZ,PGMAR,GRID))

def sect_final():
    return '<w:sectPr>%s<w:type w:val="continuous"/>%s%s<w:cols w:space="425"/>%s</w:sectPr>' % (HREF,PGSZ,PGMAR,GRID)

# ------------------------- table fix -------------------------
TCPR_ORDER = ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap",
              "tcMar","textDirection","tcFitText","vAlign","hideMark"]
def tc_set_shd(tc, attrs):
    tcPr = tc.find(qn('tcPr'))
    for e in tcPr.findall(qn('shd')): tcPr.remove(e)
    el = frag('<w:shd ' + ' '.join('w:%s="%s"'%(k,v) for k,v in attrs.items()) + '/>')
    # insert after tcBorders if present else after vMerge etc
    idx = len(tcPr)
    for j,ch in enumerate(tcPr):
        ln = etree.QName(ch).localname
        if ln in ('noWrap','tcMar','textDirection','tcFitText','vAlign','hideMark'):
            idx = j; break
    tcPr.insert(idx, el)

def tc_set_borders(tc, attrs):
    tcPr = tc.find(qn('tcPr'))
    for e in tcPr.findall(qn('tcBorders')): tcPr.remove(e)
    tb = frag('<w:tcBorders>' + ''.join('<w:%s %s/>'%(s,' '.join('w:%s="%s"'%(k,v) for k,v in attrs.items())) for s in ('top','left','bottom','right')) + '</w:tcBorders>')
    idx = len(tcPr)
    for j,ch in enumerate(tcPr):
        if etree.QName(ch).localname in ('shd','noWrap','tcMar','textDirection','tcFitText','vAlign','hideMark'):
            idx=j;break
    tcPr.insert(idx, tb)

def add_glow_runs(tc):
    for r in tc.iter(qn('r')):
        rPr = r.find(qn('rPr'))
        if rPr is None: continue
        col = rPr.find(qn('color'))
        if col is not None and col.get(qn('val')) == 'FF0000':
            if rPr.find(q14('glow')) is None:
                rPr.append(frag(GLOW))

def fix_table(tbl):
    rows = tbl.findall(qn('tr'))
    # content-cell shading per requirement
    content_shd = {
        0: {'val':'pct10','color':'auto','fill':'FFFFFF','themeFill':'background1'},
        1: {'val':'clear','color':'auto','fill':'FDE9D9','themeFill':'accent6','themeFillTint':'33'},
        2: {'val':'clear','color':'auto','fill':'F2F2F2','themeFill':'background1','themeFillShade':'F2'},
        4: {'val':'clear','color':'auto','fill':'EEECE1','themeFill':'background2'},
    }
    for ri,tr in enumerate(rows):
        tcs = tr.findall(qn('tc'))
        if ri in content_shd and len(tcs) >= 3:
            tc_set_shd(tcs[2], content_shd[ri])
        # side columns: 系统运维 tc1, 信息化标准 (tc3 or tc18), 信息安全 (tc4 or tc19)
        if ri == 3:
            side = [1, len(tcs)-2, len(tcs)-1]
        else:
            side = [1, len(tcs)-2, len(tcs)-1]
        for si in side:
            if 0 <= si < len(tcs):
                tc_set_borders(tcs[si], {'val':'single','sz':'4','space':'0','color':'auto'})
        # label column right border for separation
        if tcs:
            tc_set_borders(tcs[0], {'val':'single','sz':'4','space':'0','color':'auto'}) if False else None
        # glow on red label runs
        if tcs:
            add_glow_runs(tcs[0])
    return tbl

# ------------------------- numbering / styles / header -------------------------
def patch_numbering(parts):
    num = etree.fromstring(parts['word/numbering.xml'])
    # reuse existing numPicBullet 0 pict -> point to Tulips (rId2), small size
    npb = num.find(qn('numPicBullet'))
    if npb is not None:
        for shp in npb.iter('{%s}shape' % V):
            shp.set('style', 'width:12pt;height:9pt')
        for imd in npb.iter('{%s}imagedata' % V):
            imd.set('{%s}id' % R, 'rId2')
            imd.set('{%s}title' % O, 'Tulips')
    def absnum(aid, lvl_xml):
        a = frag(('<w:abstractNum w:abstractNumId="%s"><w:multiLevelType w:val="singleLevel"/>'
                  '<w:lvl w:ilvl="0">%s</w:lvl></w:abstractNum>') % (aid, lvl_xml))
        last = num.findall(qn('abstractNum'))[-1]
        idx = list(num).index(last) + 1
        num.insert(idx, a)
        return a
    # picture bullet abstract 10
    absnum('10', '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlPicBulletId w:val="0"/>'
                 '<w:lvlText w:val=""/><w:lvlJc w:val="left"/>'
                 '<w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>')
    # wingdings smiley abstract 11
    absnum('11', '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF04A"/>'
                 '<w:lvlJc w:val="left"/>'
                 '<w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>'
                 '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:hint="default"/></w:rPr>')
    for nid, aid in (('10','10'),('11','11')):
        num.append(frag('<w:num w:numId="%s"><w:abstractNumId w:val="%s"/></w:num>' % (nid, aid)))
    parts['word/numbering.xml'] = etree.tostring(num, xml_declaration=True, encoding='UTF-8', standalone=True)
    # rels
    nrels = etree.fromstring(parts['word/_rels/numbering.xml.rels'])
    if not any(r.get('Id')=='rId2' for r in nrels):
        rel = etree.SubElement(nrels, '{%s}Relationship' % PKG)
        rel.set('Id','rId2'); rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'); rel.set('Target','media/image2.jpeg')
    parts['word/_rels/numbering.xml.rels'] = etree.tostring(nrels, xml_declaration=True, encoding='UTF-8', standalone=True)

def patch_styles(parts):
    st = etree.fromstring(parts['word/styles.xml'])
    def has(sid): return st.find(".//{%s}style[@{%s}styleId='%s']" % (W,W,sid)) is not None
    if not has('5'):
        s = frag('<w:style w:type="paragraph" w:styleId="5"><w:name w:val="标题5"/>'
                 '<w:basedOn w:val="a"/><w:next w:val="a"/><w:uiPriority w:val="9"/><w:qFormat/>'
                 '<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="60" w:after="60" '
                 'w:line="276" w:lineRule="auto"/><w:outlineLvl w:val="4"/></w:pPr>'
                 '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体" w:hAnsi="黑体"/>'
                 '<w:b/><w:bCs/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>')
        st.append(s)
    if not has('a8'):
        s = frag('<w:style w:type="paragraph" w:styleId="a8"><w:name w:val="List Paragraph"/>'
                 '<w:basedOn w:val="a"/><w:uiPriority w:val="34"/><w:qFormat/>'
                 '<w:pPr><w:ind w:firstLineChars="200" w:firstLine="420"/></w:pPr>'
                 '<w:rPr><w:szCs w:val="21"/></w:rPr></w:style>')
        st.append(s)
    parts['word/styles.xml'] = etree.tostring(st, xml_declaration=True, encoding='UTF-8', standalone=True)

def make_header(parts):
    inner = ('<w:p><w:r><w:pict><v:shapetype id="_x0000_t75" coordsize="21600,21600" '
             'o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
             '<v:stroke joinstyle="miter"/><v:formulas>'
             '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
             '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>'
             '<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
             '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
             '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>'
             '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
             '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
             '<v:shape id="WordPictureWatermark19018394" o:spid="_x0000_s2057" type="#_x0000_t75" '
             'style="position:absolute;left:0;text-align:left;margin-left:0;margin-top:0;'
             'width:300pt;height:199.8pt;z-index:-251657216;mso-position-horizontal:center;'
             'mso-position-horizontal-relative:margin;mso-position-vertical:center;'
             'mso-position-vertical-relative:margin" o:allowincell="f">'
             '<v:imagedata r:id="rId1" o:title="picture1" gain="19661f" blacklevel="22938f"/>'
             '</v:shape></w:pict></w:r></w:p>')
    hdr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<w:hdr xmlns:w="%s" xmlns:r="%s" xmlns:v="%s" xmlns:o="%s" '
           'xmlns:mc="%s" mc:Ignorable="w14">%s</w:hdr>' % (W,R,V,O,MC,inner))
    parts['word/header1.xml'] = hdr.encode('utf-8')
    parts['word/_rels/header1.xml.rels'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="%s"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/image" Target="media/image5.jpeg"/></Relationships>' % PKG).encode('utf-8')

def patch_docprops(parts):
    core = etree.fromstring(parts['docProps/core.xml'])
    DC='http://purl.org/dc/elements/1.1/'
    def setdc(tag,val):
        e=core.find('{%s}%s'%(DC,tag))
        if e is None: e=etree.SubElement(core,'{%s}%s'%(DC,tag))
        e.text=val
    setdc('title','大学智慧校园实践'); setdc('subject','智慧校园'); setdc('creator','NCRER')
    parts['docProps/core.xml']=etree.tostring(core,xml_declaration=True,encoding='UTF-8',standalone=True)
    app = etree.fromstring(parts['docProps/app.xml'])
    APP='http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
    comp=app.find('{%s}Company'%APP)
    if comp is None: comp=etree.SubElement(app,'{%s}Company'%APP)
    comp.text='NCRE'
    parts['docProps/app.xml']=etree.tostring(app,xml_declaration=True,encoding='UTF-8',standalone=True)

def patch_rels_ct(parts):
    rels = etree.fromstring(parts['word/_rels/document.xml.rels'])
    if not any(r.get('Id')=='rId50' for r in rels):
        rel=etree.SubElement(rels,'{%s}Relationship'%PKG)
        rel.set('Id','rId50'); rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'); rel.set('Target','header1.xml')
    parts['word/_rels/document.xml.rels']=etree.tostring(rels,xml_declaration=True,encoding='UTF-8',standalone=True)
    ct=etree.fromstring(parts['[Content_Types].xml'])
    have={o.get('PartName') for o in ct.findall('{%s}Override'%CT)}
    if '/word/header1.xml' not in have:
        ov=etree.SubElement(ct,'{%s}Override'%CT); ov.set('PartName','/word/header1.xml')
        ov.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
    parts['[Content_Types].xml']=etree.tostring(ct,xml_declaration=True,encoding='UTF-8',standalone=True)

# ------------------------- main -------------------------
def para_text(p):
    out=[]
    for r in p.iter(qn('r')):
        for n in r.iter():
            ln=etree.QName(n).localname
            if ln=='t': out.append(n.text or '')
            elif ln=='tab': out.append('\t')
            elif ln=='br': out.append('\n')
    return ''.join(out)

def build(src, dst, here):
    zin=zipfile.ZipFile(src,'r'); parts={n:zin.read(n) for n in zin.namelist()}; zin.close()
    doc=etree.fromstring(parts['word/document.xml']); body=doc.find(qn('body'))
    children=list(body)
    orig_paras=[c for c in children if etree.QName(c).localname=='p']
    texts=[para_text(p) for p in orig_paras]
    tbl=copy.deepcopy([c for c in children if etree.QName(c).localname=='tbl'][0])
    for c in list(body): body.remove(c)

    T = texts
    # cover
    body.append(frag(cover_sdt()))
    body.append(frag(title_para(T[0].strip())))
    body.append(frag(dropchar_para(T[1][0])))
    # remainder of para 1 with outline
    body.append(frag('<w:p>%s%s</w:p>' % (body_ppr(first=False), run(T[1][1:], outline=True))))
    body.append(frag(p_empty(sect=sect_normal())))

    # body para 2 & 3 (two columns)
    body.append(frag(p_plain(T[2], first=True)))
    body.append(frag('<w:p>%s%s</w:p>' % (body_ppr(first=True), run(T[3]))))
    # attach 2-col sectPr to the para3 paragraph -> rebuild: put sectPr inside pPr
    p3 = body[-1]
    p3.find(qn('pPr')).append(frag(sect_2col()))

    # para 4
    body.append(frag(p_plain(T[4])))
    # subhead ① + picture bullets
    body.append(frag('<w:p>%s%s</w:p>' % (
        '<w:pPr><w:widowControl/>' + SHD + '<w:ind w:firstLineChars="200" w:firstLine="441"/><w:jc w:val="left"/></w:pPr>',
        run(T[5]))))
    body.append(frag(list_para(T[6], 10, 0)))
    body.append(frag(list_para(T[7], 10, 0)))
    # subhead ② + symbol bullets
    body.append(frag('<w:p>%s%s</w:p>' % (
        '<w:pPr><w:widowControl/>' + SHD + '<w:ind w:firstLineChars="200" w:firstLine="441"/><w:jc w:val="left"/></w:pPr>',
        run(T[8]))))
    body.append(frag(list_para(T[9], 11, 0)))
    body.append(frag(list_para(T[10], 11, 0)))
    body.append(frag(list_para(T[11], 11, 0)))
    body.append(frag(p_empty()))
    body.append(frag(p_break()))
    body.append(frag(caption_para(T[13].strip())))
    fix_table(tbl)
    body.append(tbl)
    body.append(frag(p_empty()))
    body.append(frag(sect_final()))

    # reorder: final sectPr must be last child of body (it already is appended last)
    parts['word/document.xml']=etree.tostring(doc,xml_declaration=True,encoding='UTF-8',standalone=True)

    patch_numbering(parts); patch_styles(parts); make_header(parts); patch_docprops(parts); patch_rels_ct(parts)
    with open(os.path.join(here,'input','Tulips.jpg'),'rb') as f: parts['word/media/image2.jpeg']=f.read()
    with open(os.path.join(here,'input','picture1.jpg'),'rb') as f: parts['word/media/image5.jpeg']=f.read()

    order=['[Content_Types].xml','_rels/.rels']
    names=order+[n for n in parts if n not in order]
    with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as z:
        for n in names: z.writestr(n,parts[n])
    print('wrote',dst)

if __name__=='__main__':
    here=os.path.dirname(os.path.abspath(__file__))
    src=sys.argv[1] if len(sys.argv)>1 else os.path.join(here,'input','WORD.docx')
    dst=sys.argv[2] if len(sys.argv)>2 else src
    build(src,dst,here)
