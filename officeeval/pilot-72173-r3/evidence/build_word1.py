#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os, sys, copy, zipfile
from lxml import etree
sys.path.insert(0, os.path.dirname(__file__))
from build_lib import (Pkg, qn, w, E, make_run, make_p, make_ruby, copy_styles,
                       spec_rstyle, spec_font, spec_sz, spec_color, spec_spacing,
                       spec_fittext, add_sectpr_to_ppr, cm2twip, cm2emu,
                       build_process_diagram, build_vml_textbox, build_fullpage_picture)

W = lambda t: w(t)

def ppr_of(p):
    ppr = p.find(w('pPr'))
    if ppr is None:
        ppr = etree.Element(w('pPr'))
        p.insert(0, ppr)
    return ppr

def set_pstyle(p, sid):
    ppr = ppr_of(p)
    for e in ppr.findall(w('pStyle')):
        ppr.remove(e)
    e = etree.Element(w('pStyle')); e.set(w('val'), sid)
    ppr.insert(0, e)

def clear_runs(p):
    for ch in list(p):
        if ch.tag != w('pPr'):
            p.remove(ch)

def set_jc(p, val):
    ppr = ppr_of(p)
    for e in ppr.findall(w('jc')):
        ppr.remove(e)
    e = etree.SubElement(ppr, w('jc')); e.set(w('val'), val)

def set_spacing(p, **kw):
    ppr = ppr_of(p)
    for e in ppr.findall(w('spacing')):
        ppr.remove(e)
    e = etree.SubElement(ppr, w('spacing'))
    for k, v in kw.items():
        e.set(w(k), str(v))

def valign_center(p):
    ppr = ppr_of(p)
    e = etree.SubElement(ppr, w('textAlignment')); e.set(w('val'), 'center')

def char_effect_rpr():
    """Build rPr for ⑤ white fill / orange outline / red shadow + font/size."""
    rpr = etree.Element(w('rPr'))
    spec_font('方正舒体')(rpr)
    e = etree.SubElement(rpr, w('color')); e.set(w('val'), 'FFFFFF')
    sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), '84')
    szcs = etree.SubElement(rpr, w('szCs')); szcs.set(w('val'), '84')
    # white text fill (w14)
    tf = etree.SubElement(rpr, qn('w14:textFill'))
    sf = etree.SubElement(tf, qn('w14:solidFill'))
    c = etree.SubElement(sf, qn('w14:srgbClr')); c.set(qn('w14:val'), 'FFFFFF')
    # orange outline
    to = etree.SubElement(rpr, qn('w14:textOutline'))
    to.set(qn('w14:w'), '9525'); to.set(qn('w14:cap'), 'flat')
    to.set(qn('w14:cmpd'), 'sng'); to.set(qn('w14:algn'), 'ctr')
    osf = etree.SubElement(to, qn('w14:solidFill'))
    oc = etree.SubElement(osf, qn('w14:srgbClr')); oc.set(qn('w14:val'), 'FFA500')
    pd = etree.SubElement(to, qn('w14:prstDash')); pd.set(qn('w14:val'), 'solid')
    etree.SubElement(to, qn('w14:round'))
    # red shadow
    sh = etree.SubElement(rpr, qn('w14:shadow'))
    sh.set(qn('w14:blurRad'), '40000'); sh.set(qn('w14:dist'), '20000')
    sh.set(qn('w14:dir'), '2700000'); sh.set(qn('w14:sx'), '100000')
    sh.set(qn('w14:sy'), '100000'); sh.set(qn('w14:kx'), '0'); sh.set(qn('w14:ky'), '0')
    sh.set(qn('w14:algn'), 'tl')
    sc = etree.SubElement(sh, qn('w14:srgbClr')); sc.set(qn('w14:val'), 'FF0000')
    return rpr

def build_table(rows, style_id='a7'):
    tbl = etree.Element(w('tbl'))
    tblPr = etree.SubElement(tbl, w('tblPr'))
    st = etree.SubElement(tblPr, w('tblStyle')); st.set(w('val'), style_id)
    tw = etree.SubElement(tblPr, w('tblW')); tw.set(w('w'), '5000'); tw.set(w('type'), 'pct')
    jc = etree.SubElement(tblPr, w('jc')); jc.set(w('val'), 'center')
    lay = etree.SubElement(tblPr, w('tblLayout')); lay.set(w('type'), 'autofit')
    look = etree.SubElement(tblPr, w('tblLook'))
    look.set(w('val'), '04A0'); look.set(w('firstRow'), '1'); look.set(w('lastRow'), '0')
    look.set(w('firstColumn'), '1'); look.set(w('lastColumn'), '0')
    grid = etree.SubElement(tbl, w('tblGrid'))
    for _ in range(len(rows[0])):
        gc = etree.SubElement(grid, w('gridCol')); gc.set(w('w'), '3000')
    for row in rows:
        tr = etree.SubElement(tbl, w('tr'))
        trPr = etree.SubElement(tr, w('trPr'))
        etree.SubElement(trPr, w('cantSplit'))
        for val in row:
            tc = etree.SubElement(tr, w('tc'))
            tcPr = etree.SubElement(tc, w('tcPr'))
            tcw = etree.SubElement(tcPr, w('tcW')); tcw.set(w('w'), '3000'); tcw.set(w('type'), 'dxa')
            va = etree.SubElement(tcPr, w('vAlign')); va.set(w('val'), 'center')
            p = etree.SubElement(tc, w('p'))
            ppr = etree.SubElement(p, w('pPr'))
            j = etree.SubElement(ppr, w('jc')); j.set(w('val'), 'center')
            r = etree.SubElement(p, w('r'))
            rpr = etree.SubElement(r, w('rPr'))
            rf = etree.SubElement(rpr, w('rFonts'))
            rf.set(w('ascii'), '微软雅黑'); rf.set(w('eastAsia'), '微软雅黑'); rf.set(w('hAnsi'), '微软雅黑')
            sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), '21')
            t = etree.SubElement(r, w('t')); t.text = val
    return tbl

def set_background(pkg, img_bytes, filename):
    rid = pkg.add_media(img_bytes, filename)
    doc = pkg.doc
    bg = etree.Element(w('background')); bg.set(w('color'), 'FFFFFF')
    vbg = etree.SubElement(bg, qn('v:background'))
    vbg.set('id', '_x0000_s1025'); vbg.set(qn('o:bwmode'), 'white')
    vbg.set(qn('o:targetscreensize'), '1040,1472')
    fill = etree.SubElement(vbg, qn('v:fill'))
    fill.set(qn('r:id'), rid)
    fill.set(qn('o:title'), 'W背景图片')
    fill.set('recalc', 't'); fill.set('rotate', 't'); fill.set('type', 'frame'); fill.set('size', '100%,100%')
    doc.insert(0, bg)
    # displayBackgroundShape in settings
    settings = etree.fromstring(pkg.parts['word/settings.xml'])
    if settings.find(w('displayBackgroundShape')) is None:
        db = etree.Element(w('displayBackgroundShape'))
        # insert near beginning after zoom ideally; append is acceptable
        settings.append(db)
    pkg.parts['word/settings.xml'] = etree.tostring(settings, xml_declaration=True,
                                                    encoding='UTF-8', standalone=True)
    return rid

def build_word1(src, dst, srcdir):
    pkg = Pkg(src)
    body = pkg.body()
    ps = body.findall(w('p'))
    # 0..18
    # ---- ② copy styles
    copy_styles(pkg, os.path.join(srcdir, '样式.docx'), [
        ('a8', 'Title'), ('1', 'heading 1'), ('2', 'heading 2'),
        ('11', '文字1'), ('21', '文字2'), ('a7', 'Table Grid')])

    # ---- ① page setup for section 1 (poster) put on P7, body sectPr = section 2
    # P0 title
    set_pstyle(ps[0], 'a8')

    # P1..P5 report info
    info = [
        ('报告题目：', '大学生人生规划'),
        ('报告人：', '赵蕈'),
        ('报告日期：', '2010年4月29日(星期五)'),
        ('报告时间：', '19:30-21:30'),
        ('报告地点：', '校国际会议中心'),
    ]
    for idx in range(1, 6):
        p = ps[idx]
        clear_runs(p)
        label, value = info[idx - 1]
        p.append(make_run(label, [spec_rstyle('11'), spec_fittext(3120, str(idx))]))
        if label == '报告人：':
            p.append(make_ruby('赵蕈', 'zhào xùn', base_hps=52, ruby_hps=20,
                               extra_base=[spec_rstyle('11'), spec_spacing(40)]))
        else:
            p.append(make_run(value, [spec_rstyle('11')]))

    # P6 ⑤ welcome text effects
    p6 = ps[6]
    clear_runs(p6)
    r = etree.SubElement(p6, w('r'))
    r.append(char_effect_rpr())
    t = etree.SubElement(r, w('t')); t.text = '欢迎大家踊跃参加！'
    set_spacing(p6, beforeLines=150, afterLines=150)
    set_jc(p6, 'center')

    # P7 主办 right align + char style 文字2 + section break (poster settings)
    p7 = ps[7]
    for run in p7.findall(w('r')):
        rpr = run.find(w('rPr'))
        if rpr is None:
            rpr = etree.Element(w('rPr')); run.insert(0, rpr)
        # remove existing rStyle
        for e in rpr.findall(w('rStyle')):
            rpr.remove(e)
        e = etree.Element(w('rStyle')); e.set(w('val'), '21'); rpr.insert(0, e)
    set_jc(p7, 'right')
    add_sectpr_to_ppr(ppr_of(p7), cm2twip(27), cm2twip(35), cm2twip(5), cm2twip(5),
                      cm2twip(3), cm2twip(3), 'nextPage')

    # body-level sectPr -> section 2 A4 landscape normal margins
    body_sect = body.find(w('sectPr'))
    if body_sect is None:
        body_sect = etree.SubElement(body, w('sectPr'))
    for ch in list(body_sect):
        body_sect.remove(ch)
    pgsz = etree.SubElement(body_sect, w('pgSz'))
    pgsz.set(w('w'), str(cm2twip(29.7))); pgsz.set(w('h'), str(cm2twip(21)))
    pgsz.set(w('orient'), 'landscape')
    pgmar = etree.SubElement(body_sect, w('pgMar'))
    for k, v in [('top', 1440), ('right', 1440), ('bottom', 1440), ('left', 1440),
                 ('header', 851), ('footer', 992), ('gutter', 0)]:
        pgmar.set(w(k), str(v))
    etree.SubElement(body_sect, w('cols')).set(w('space'), '425')
    dg = etree.SubElement(body_sect, w('docGrid')); dg.set(w('type'), 'lines'); dg.set(w('linePitch'), '312')

    # P8 heading1, P9 heading2
    set_pstyle(ps[8], '1')
    set_pstyle(ps[9], '2')

    # ⑦ table from P10..P14 -> replace
    data = [
        ['时间', '主题', '报告人'],
        ['18:30 - 19:00', '签到', '-'],
        ['19:00 - 19:20', '大学生职场定位和职业准备', '王老师'],
        ['19:20 - 21:10', '大学生人生规划', '特邀专家'],
        ['21:10 - 21:30', '现场提问', '王老师'],
    ]
    tbl = build_table(data, 'a7')
    # insert after P9
    ps[9].addnext(tbl)
    for idx in range(10, 15):
        body.remove(ps[idx])

    # P15 heading2
    set_pstyle(ps[15], '2')

    # P16 -> process diagram
    p16 = ps[16]
    diag = build_process_diagram(['学工处报名', '确认坐席', '领取资料', '领取门票'])
    idx16 = list(body).index(p16)
    body.remove(p16)
    body.insert(idx16, diag)

    # P17 heading2 + replace image blip
    set_pstyle(ps[17], '2')
    # add Wpic1 image and swap blip
    with open(os.path.join(srcdir, 'Wpic1.jpg'), 'rb') as f:
        wpic = f.read()
    new_rid = pkg.add_media(wpic, 'wpic1.jpg')
    blip = ps[17].find('.//' + qn('a:blip'))
    if blip is not None:
        blip.set(qn('r:embed'), new_rid)


    # reposition anchored picture to page bottom-right (page 2) so layout stays 2 pages
    anchor = ps[17].find('.//' + qn('wp:anchor'))
    if anchor is not None:
        ph = anchor.find(qn('wp:positionH'))
        pv = anchor.find(qn('wp:positionV'))
        if ph is not None:
            ph.set('relativeFrom', 'page')
            off = ph.find(qn('wp:posOffset'))
            if off is not None:
                off.text = str(cm2emu(24.2))
        if pv is not None:
            pv.set('relativeFrom', 'page')
            off = pv.find(qn('wp:posOffset'))
            if off is not None:
                off.text = str(cm2emu(15.3))

    # P18 ⑨ drop-cap textbox 赵先生 + rest
    if os.environ.get('RMIMG')=='1':
        for dr in ps[17].findall('.//'+w('drawing')):
            par=dr.getparent()
            par.remove(dr)
    p18 = ps[18]
    text = ''.join(t.text or '' for t in p18.iter(w('t')))
    rest = text[3:] if text.startswith('赵先生') else text
    clear_runs(p18)
    # pict run
    if os.environ.get('NOTB')!='1':
        pict_run = etree.SubElement(p18, w('r'))
        pict_run.append(build_vml_textbox('赵先生', 4.6, 1.5, 0, 0, dist_pt=7.2, font_pt=32))
    # body run
    br = etree.SubElement(p18, w('r'))
    brpr = etree.SubElement(br, w('rPr'))
    rf = etree.SubElement(brpr, w('rFonts'))
    rf.set(w('ascii'), '宋体'); rf.set(w('eastAsia'), '宋体'); rf.set(w('hAnsi'), '宋体')
    bt = etree.SubElement(br, w('t')); bt.text = rest

    # ① background
    with open(os.path.join(srcdir, 'W背景图片.jpg'), 'rb') as f:
        bgimg = f.read()
    bg_rid = set_background(pkg, bgimg, 'wbg.jpg')
    # visible full-page background picture (behind text) for reliable rendering
    bgp = build_fullpage_picture(bg_rid, cm2emu(27), cm2emu(35), pid='720')
    ps[0].insert(0, bgp)

    pkg.save(dst)
    print('Word1 written to', dst)

if __name__ == '__main__':
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    src = os.path.join(base, 'input', 'Word1.docx')
    dst = sys.argv[1] if len(sys.argv) > 1 else src
    build_word1(src, dst, os.path.join(base, 'input'))
