#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build Word2.docx (label main document) and 参会证.docx (merged badges)."""
import os, sys, copy, io
from lxml import etree
sys.path.insert(0, os.path.dirname(__file__))
from build_lib import (Pkg, qn, w, E, cm2twip, cm2emu, copy_styles)
from PIL import Image, ImageDraw

W = lambda t: w(t)

# ----------------------------------------------------------------------------
def make_icon_png():
    im = Image.new('RGB', (64, 64), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.rectangle([6, 4, 58, 60], outline=(60, 90, 150), width=2)
    d.rectangle([6, 4, 58, 16], fill=(60, 90, 150))
    for y in range(22, 56, 7):
        d.line([12, y, 52, y], fill=(120, 120, 120), width=2)
    buf = io.BytesIO(); im.save(buf, 'PNG')
    return buf.getvalue()

def add_ole_object(pkg, word1_bytes, icon_bytes):
    # media icon
    icon_rid = pkg.add_media(icon_bytes, 'doc_icon.png')
    pkg.ensure_default('png', 'image/png')
    # embedded docx part
    pkg.parts['word/embeddings/Word1.docx'] = word1_bytes
    ole_rid = pkg.new_rid()
    pkg.add_rel(ole_rid, 'oleObject', 'embeddings/Word1.docx')
    pkg.ensure_override('/word/embeddings/Word1.docx',
                        'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    return ole_rid, icon_rid

_OLE_SEQ = [1000]
def ole_runs(ole_rid, icon_rid, caption='日程安排'):
    _OLE_SEQ[0] += 1
    seq = _OLE_SEQ[0]
    """Return a w:r list representing an icon-style embedded object."""
    r = etree.Element(w('r'))
    obj = etree.SubElement(r, w('object'))
    obj.set(w('dxaOrig'), '1440'); obj.set(w('dyaOrig'), '1440')
    # shapetype
    st = etree.SubElement(obj, qn('v:shapetype'))
    st.set('id', '_x0000_t%d' % seq); st.set('coordsize', '21600,21600'); st.set(qn('o:spt'), '75')
    st.set(qn('o:preferrelative'), 't'); st.set('path', 'm@4@5l@4@11@9@11@9@5xe')
    st.set('filled', 'f'); st.set('stroked', 'f')
    shape = etree.SubElement(obj, qn('v:shape'))
    shape.set('id', '_x0000_i%d' % seq); shape.set('type', '#_x0000_t%d' % seq)
    shape.set('style', 'width:42pt;height:42pt')
    imd = etree.SubElement(shape, qn('v:imagedata'))
    imd.set(qn('r:id'), icon_rid); imd.set(qn('o:title'), caption)
    ole = etree.SubElement(obj, qn('o:OLEObject'))
    ole.set('Type', 'Embed'); ole.set('ProgID', 'Word.Document.12')
    ole.set('ShapeID', '_x0000_i%d' % seq); ole.set('DrawAspect', 'Icon')
    ole.set('ObjectID', '_72173%06d' % seq); ole.set(qn('r:id'), ole_rid)
    return [r]

# ----------------------------------------------------------------------------
def get_badge_tbl(ref_path):
    from zipfile import ZipFile
    with ZipFile(ref_path) as z:
        root = etree.fromstring(z.read('word/document.xml'))
    return root.find('.//' + w('tbl'))

def para_set_runs(p, runs):
    for ch in list(p):
        if ch.tag != w('pPr'):
            p.remove(ch)
    for r in runs:
        p.append(r)

def find_cell_paragraph(tc):
    return tc.find(w('p'))

def add_value_run(p, text, val_style=True):
    r = etree.SubElement(p, w('r'))
    rpr = etree.SubElement(r, w('rPr'))
    rf = etree.SubElement(rpr, w('rFonts'))
    rf.set(w('ascii'), '微软雅黑'); rf.set(w('eastAsia'), '微软雅黑'); rf.set(w('hAnsi'), '微软雅黑')
    c = etree.SubElement(rpr, w('color')); c.set(w('val'), '002060')
    sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), '28')
    szc = etree.SubElement(rpr, w('szCs')); szc.set(w('val'), '28')
    t = etree.SubElement(r, w('t')); t.text = text

def mergefield_runs(name):
    runs = []
    r1 = etree.Element(w('r')); fc = etree.SubElement(r1, w('fldChar')); fc.set(w('fldCharType'), 'begin')
    runs.append(r1)
    r2 = etree.Element(w('r')); it = etree.SubElement(r2, w('instrText'))
    it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    it.text = ' MERGEFIELD %s \\* MERGEFORMAT ' % name
    runs.append(r2)
    r3 = etree.Element(w('r')); fc = etree.SubElement(r3, w('fldChar')); fc.set(w('fldCharType'), 'separate')
    runs.append(r3)
    r4 = etree.Element(w('r'))
    rpr = etree.SubElement(r4, w('rPr'))
    rf = etree.SubElement(rpr, w('rFonts'))
    rf.set(w('ascii'), '微软雅黑'); rf.set(w('eastAsia'), '微软雅黑'); rf.set(w('hAnsi'), '微软雅黑')
    c = etree.SubElement(rpr, w('color')); c.set(w('val'), '002060')
    sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), '28')
    t = etree.SubElement(r4, w('t')); t.text = name
    runs.append(r4)
    r5 = etree.Element(w('r')); fc = etree.SubElement(r5, w('fldChar')); fc.set(w('fldCharType'), 'end')
    runs.append(r5)
    return runs

def insert_photo(pkg, cell_tc, img_bytes, fname):
    """Replace paragraph in merged photo cell with inline picture."""
    rid = pkg.add_media(img_bytes, fname)
    im = Image.open(io.BytesIO(img_bytes)); pw, ph = im.size
    maxw, maxh = cm2emu(4.6), cm2emu(4.8)
    scale = min(maxw / (pw * 9525), maxh / (ph * 9525))
    cx = int(pw * 9525 * scale); cy = int(ph * 9525 * scale)
    p = find_cell_paragraph(cell_tc)
    for ch in list(p):
        if ch.tag != w('pPr'):
            p.remove(ch)
    ppr = p.find(w('pPr'))
    if ppr is None:
        ppr = etree.Element(w('pPr')); p.insert(0, ppr)
    jc = etree.SubElement(ppr, w('jc')); jc.set(w('val'), 'center')
    r = etree.SubElement(p, w('r'))
    drawing = etree.SubElement(r, w('drawing'))
    inline = etree.SubElement(drawing, qn('wp:inline'))
    inline.set('distT', '0'); inline.set('distB', '0'); inline.set('distL', '0'); inline.set('distR', '0')
    ext = etree.SubElement(inline, qn('wp:extent')); ext.set('cx', str(cx)); ext.set('cy', str(cy))
    dp = etree.SubElement(inline, qn('wp:docPr'))
    dp.set('id', str(700 + abs(hash(fname)) % 500)); dp.set('name', fname)
    g = etree.SubElement(inline, qn('a:graphic'))
    gd = etree.SubElement(g, qn('a:graphicData'))
    gd.set('uri', 'http://schemas.openxmlformats.org/drawingml/2006/picture')
    pic = etree.SubElement(gd, qn('pic:pic'))
    nv = etree.SubElement(pic, qn('pic:nvPicPr'))
    cnv = etree.SubElement(nv, qn('pic:cNvPr')); cnv.set('id', '0'); cnv.set('name', fname)
    etree.SubElement(nv, qn('pic:cNvPicPr'))
    bf = etree.SubElement(pic, qn('pic:blipFill'))
    bl = etree.SubElement(bf, qn('a:blip')); bl.set(qn('r:embed'), rid)
    st = etree.SubElement(bf, qn('a:stretch')); etree.SubElement(st, qn('a:fillRect'))
    spPr = etree.SubElement(pic, qn('pic:spPr'))
    xf = etree.SubElement(spPr, qn('a:xfrm'))
    o = etree.SubElement(xf, qn('a:off')); o.set('x','0'); o.set('y','0')
    e = etree.SubElement(xf, qn('a:ext')); e.set('cx', str(cx)); e.set('cy', str(cy))
    pg = etree.SubElement(spPr, qn('a:prstGeom')); pg.set('prst','rect')
    etree.SubElement(pg, qn('a:avLst'))

def set_cell_text_with_value(tc, label, value=None, field=None):
    p = find_cell_paragraph(tc)
    # keep existing label run(s): clear then rebuild label
    for ch in list(p):
        if ch.tag != w('pPr'):
            p.remove(ch)
    add_value_run(p, label)
    if field:
        for r in mergefield_runs(field):
            p.append(r)
    elif value is not None:
        add_value_run(p, value)

def build_badge_table(ref_tbl, pkg, data=None, ole=None):
    """Deep copy badge template; fill data / fields / photo / OLE."""
    tbl = copy.deepcopy(ref_tbl)
    rows = tbl.findall(w('tr'))
    # rows: 0 title(merged), 1 姓名|photo, 2 单位|photo, 3 身份|photo, 4 具体日程安排(merged)
    r1, r2, r3, r4 = rows[1], rows[2], rows[3], rows[4]
    tc_name = r1.findall(w('tc'))[0]
    tc_unit = r2.findall(w('tc'))[0]
    tc_id = r3.findall(w('tc'))[0]
    tc_photo = r1.findall(w('tc'))[1]
    if data is None:
        set_cell_text_with_value(tc_name, '姓名：', field='姓名')
        set_cell_text_with_value(tc_unit, '单位：', field='单位')
        set_cell_text_with_value(tc_id, '身份：', field='身份')
    else:
        set_cell_text_with_value(tc_name, '姓名：', value=data['姓名'])
        set_cell_text_with_value(tc_unit, '单位：', value=data['单位'])
        set_cell_text_with_value(tc_id, '身份：', value=data['身份'])
        if data.get('photo') is not None:
            insert_photo(pkg, tc_photo, data['photo'], data['fname'])
    # OLE icon on 具体日程安排 row
    if ole is not None:
        p = find_cell_paragraph(r4.findall(w('tc'))[0])
        for r in ole_runs(ole[0], ole[1]):
            p.append(r)
    return tbl

def make_outer_table(pkg, badge_ref_tbl, records, ole, per_page_rows=2):
    """records: list of dicts (data) OR list of None for template placeholders.
    Build a table with 2 columns and as many rows as needed (len(records)/2)."""
    n = len(records)
    nrows = (n + 1) // 2
    tbl = etree.Element(w('tbl'))
    tblPr = etree.SubElement(tbl, w('tblPr'))
    tw = etree.SubElement(tblPr, w('tblW')); tw.set(w('w'), str(cm2twip(20))); tw.set(w('type'), 'dxa')
    jc = etree.SubElement(tblPr, w('jc')); jc.set(w('val'), 'center')
    lay = etree.SubElement(tblPr, w('tblLayout')); lay.set(w('type'), 'fixed')
    cm = etree.SubElement(tblPr, w('tblCellMar'))
    for side in ('top', 'left', 'bottom', 'right'):
        e = etree.SubElement(cm, w(side)); e.set(w('w'), '0'); e.set(w('type'), 'dxa')
    grid = etree.SubElement(tbl, w('tblGrid'))
    for _ in range(2):
        gc = etree.SubElement(grid, w('gridCol')); gc.set(w('w'), str(cm2twip(10)))
    for ri in range(nrows):
        tr = etree.SubElement(tbl, w('tr'))
        trPr = etree.SubElement(tr, w('trPr'))
        th = etree.SubElement(trPr, w('trHeight'))
        th.set(w('val'), str(cm2twip(14.3))); th.set(w('hRule'), 'exact')
        etree.SubElement(trPr, w('cantSplit'))
        for ci in range(2):
            idx = ri * 2 + ci
            tc = etree.SubElement(tr, w('tc'))
            tcPr = etree.SubElement(tc, w('tcPr'))
            tcw = etree.SubElement(tcw_node(tcPr), w('tcW'))
            tcw.set(w('w'), str(cm2twip(10))); tcw.set(w('type'), 'dxa')
            va = etree.SubElement(tcPr, w('vAlign')); va.set(w('val'), 'top')
            if idx < n:
                rec = records[idx]
                badge = build_badge_table(badge_ref_tbl, pkg, data=rec, ole=ole)
                tc.append(badge)
            # trailing paragraph required after nested table
            p = etree.SubElement(tc, w('p'))
            ppr = etree.SubElement(p, w('pPr'))
            sp = etree.SubElement(ppr, w('spacing'))
            sp.set(w('before'), '0'); sp.set(w('after'), '0'); sp.set(w('line'), '20'); sp.set(w('lineRule'), 'exact')
            rpr = etree.SubElement(ppr, w('rPr'))
            sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), '2')
    return tbl

def tcw_node(tcPr):
    return tcPr

def set_page_margins(pkg, cm):
    body = pkg.body()
    sect = body.find(w('sectPr'))
    if sect is None:
        sect = etree.SubElement(body, w('sectPr'))
    pgmar = sect.find(w('pgMar'))
    if pgmar is None:
        pgmar = etree.SubElement(sect, w('pgMar'))
    for k in ('top', 'bottom', 'left', 'right'):
        pgmar.set(w(k), str(cm2twip(cm)))
    pgsz = sect.find(w('pgSz'))
    pgsz.set(w('w'), str(cm2twip(21))); pgsz.set(w('h'), str(cm2twip(29.7)))

def build_doc(src_word2, dst, ref_path, srcdir, records, ole_info, word1_bytes):
    pkg = Pkg(src_word2)
    # copy Table Grid style from reference
    copy_styles(pkg, ref_path, [('a7', 'Table Grid')])
    ref_tbl = get_badge_tbl(ref_path)
    icon = make_icon_png()
    ole_rid, icon_rid = add_ole_object(pkg, word1_bytes, icon)
    ole = (ole_rid, icon_rid)
    body = pkg.body()
    # remove existing paragraphs (empty)
    for ch in list(body):
        if ch.tag != w('sectPr'):
            body.remove(ch)
    set_page_margins(pkg, 0.3)
    outer = make_outer_table(pkg, ref_tbl, records, ole)
    # insert before sectPr
    sect = body.find(w('sectPr'))
    body.insert(list(body).index(sect), outer)
    pkg.save(dst)
    print('written', dst)

def build_all(indir, outdir):
    import openpyxl
    wb = openpyxl.load_workbook(os.path.join(indir, 'W参会人员名单.xlsx'), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]
    people = []
    for row in rows[1:]:
        d = dict(zip(header, row))
        if not d.get('编号'):
            continue
        people.append(d)
    def load_photo(bianhao):
        fp = os.path.join(indir, bianhao + '.jpg')
        if os.path.exists(fp):
            return open(fp, 'rb').read()
        return None
    with open(os.path.join(outdir, 'Word1.docx'), 'rb') as f:
        word1_bytes = f.read()
    recs = []
    for d in people:
        recs.append({'姓名': d['姓名'], '单位': d['单位'], '身份': d['参会人身份'],
                     'photo': load_photo(d['编号']), 'fname': d['编号'] + '.jpg'})
    # build 参会证 first from the pristine Word2 template, then Word2 itself
    build_doc(os.path.join(indir, 'Word2.docx'), os.path.join(outdir, '参会证.docx'),
              os.path.join(indir, 'W参会证参考样例.docx'), indir, recs, None, word1_bytes)
    build_doc(os.path.join(indir, 'Word2.docx'), os.path.join(outdir, 'Word2.docx'),
              os.path.join(indir, 'W参会证参考样例.docx'), indir, [None, None, None, None], None, word1_bytes)

if __name__ == '__main__':
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    indir = os.path.join(base, 'input')
    outdir = sys.argv[1] if len(sys.argv) > 1 else indir
    build_all(indir, outdir)
