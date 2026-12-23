#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Rebuild Word1.docx (宣传海报) and Word2.docx (参会证) per pilot-72173-r1 task.
Operates on the source .docx packages directly (zip + lxml) and writes results
into the destination directory (defaults to in-place under input/).
"""
import os, sys, zipfile, shutil, copy
from lxml import etree

NS = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'wp':  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a':   'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'v':   'urn:schemas-microsoft-com:vml',
    'o':   'urn:schemas-microsoft-com:office:office',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'mc':  'http://schemas.openxmlformats.org/markup-compatibility/2006',
}

def qn(tag):
    p, t = tag.split(':')
    return '{%s}%s' % (NS[p], t)

def w(tag):
    return '{%s}%s' % (NS['w'], tag)

def E(parent, tag, attrs=None, text=None):
    el = etree.SubElement(parent, qn(tag))
    if attrs:
        for k, v in attrs.items():
            el.set(qn(k) if ':' in k else k, v)
    if text is not None:
        el.text = text
    return el

# ----------------------------------------------------------------------------
# docx package helpers
# ----------------------------------------------------------------------------
class Pkg:
    def __init__(self, path):
        self.path = path
        self.parts = {}
        with zipfile.ZipFile(path) as z:
            self.order = z.namelist()
            for n in self.order:
                self.parts[n] = z.read(n)
        self.ct = etree.fromstring(self.parts['[Content_Types].xml'])
        self.doc = etree.fromstring(self.parts['word/document.xml'])
        self.rels = etree.fromstring(self.parts['word/_rels/document.xml.rels'])
        self._relid = 0
        self.styles = etree.fromstring(self.parts['word/styles.xml'])

    def body(self):
        return self.doc.find(w('body'))

    def new_rid(self, prefix='rId'):
        ids = set()
        for rel in self.rels:
            ids.add(rel.get('Id'))
        i = 900
        while ('%s%d' % (prefix, i)) in ids:
            i += 1
        return '%s%d' % (prefix, i)

    def add_rel(self, rid, rtype, target):
        rel = etree.SubElement(self.rels, '{%s}Relationship' % ns_rel())
        rel.set('Id', rid)
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + rtype)
        rel.set('Target', target)
        return rid

    def add_media(self, data, filename):
        target = 'media/' + filename
        self.parts['word/' + target] = data
        ext = filename.rsplit('.', 1)[-1].lower()
        ctype = {'jpg': 'image/jpeg', 'jpeg': 'image/jpeg', 'png': 'image/png',
                 'gif': 'image/gif', 'bmp': 'image/bmp', 'emf': 'image/x-emf',
                 'wmf': 'image/x-wmf'}.get(ext)
        if ctype:
            self.ensure_default(ext, ctype)
        rid = self.new_rid()
        self.add_rel(rid, 'image', target)
        return rid

    def ensure_default(self, ext, ctype):
        for d in self.ct.findall('{%s}Default' % ns_ct()):
            if d.get('Extension') == ext:
                return
        d = etree.Element('{%s}Default' % ns_ct())
        d.set('Extension', ext)
        d.set('ContentType', ctype)
        self.ct.insert(0, d)

    def ensure_override(self, partname, ctype):
        for o in self.ct.findall('{%s}Override' % ns_ct()):
            if o.get('PartName') == partname:
                o.set('ContentType', ctype)
                return
        o = etree.SubElement(self.ct, '{%s}Override' % ns_ct())
        o.set('PartName', partname)
        o.set('ContentType', ctype)

    def save(self, path):
        self.parts['word/document.xml'] = etree.tostring(self.doc, xml_declaration=True,
                                                         encoding='UTF-8', standalone=True)
        self.parts['word/styles.xml'] = etree.tostring(self.styles, xml_declaration=True,
                                                       encoding='UTF-8', standalone=True)
        self.parts['word/_rels/document.xml.rels'] = etree.tostring(
            self.rels, xml_declaration=True, encoding='UTF-8', standalone=True)
        self.parts['[Content_Types].xml'] = etree.tostring(self.ct, xml_declaration=True,
                                                           encoding='UTF-8', standalone=True)
        names = [n for n in self.order if n in self.parts]
        for n in self.parts:
            if n not in names:
                names.append(n)
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            for n in names:
                z.writestr(n, self.parts[n])

def ns_rel():
    return 'http://schemas.openxmlformats.org/package/2006/relationships'
def ns_ct():
    return 'http://schemas.openxmlformats.org/package/2006/content-types'

# ----------------------------------------------------------------------------
# low level run / paragraph builders
# ----------------------------------------------------------------------------
def make_run(text, rpr_specs=None, extra=None):
    """rpr_specs: list of callables or tuples describing rPr children."""
    r = etree.Element(w('r'))
    if rpr_specs:
        rpr = etree.SubElement(r, w('rPr'))
        for spec in rpr_specs:
            spec(rpr)
    for ex in (extra or []):
        r.append(ex)
    if text is not None:
        t = etree.SubElement(r, w('t'))
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = text
    return r

def spec_rstyle(sid):
    def f(rpr):
        e = etree.SubElement(rpr, w('rStyle')); e.set(w('val'), sid)
    return f

def spec_font(name, eastasia=True):
    def f(rpr):
        e = etree.SubElement(rpr, w('rFonts'))
        e.set(w('ascii'), name); e.set(w('hAnsi'), name)
        if eastasia:
            e.set(w('eastAsia'), name); e.set(w('hint'), 'eastAsia')
    return f

def spec_sz(halfpt):
    def f(rpr):
        e = etree.SubElement(rpr, w('sz')); e.set(w('val'), str(halfpt))
        e2 = etree.SubElement(rpr, w('szCs')); e2.set(w('val'), str(halfpt))
    return f

def spec_color(hexval):
    def f(rpr):
        e = etree.SubElement(rpr, w('color')); e.set(w('val'), hexval)
    return f

def spec_bold(v=True):
    def f(rpr):
        etree.SubElement(rpr, w('b'))
        etree.SubElement(rpr, w('bCs'))
    return f

def spec_spacing(twips):
    def f(rpr):
        e = etree.SubElement(rpr, w('spacing')); e.set(w('val'), str(twips))
    return f

def spec_fittext(val_twips, _id='1'):
    def f(rpr):
        e = etree.SubElement(rpr, w('fitText'))
        e.set(w('val'), str(val_twips)); e.set(w('id'), _id)
    return f

def make_p(pstyle=None, jc=None, spacing=None, frame=None, indent=None):
    p = etree.Element(w('p'))
    ppr = etree.SubElement(p, w('pPr'))
    if pstyle:
        e = etree.SubElement(ppr, w('pStyle')); e.set(w('val'), pstyle)
    if frame is not None:
        fr = etree.SubElement(ppr, w('framePr'))
        for k, v in frame.items():
            fr.set(w(k), str(v))
    if spacing:
        sp = etree.SubElement(ppr, w('spacing'))
        for k, v in spacing.items():
            sp.set(w(k), str(v))
    if jc:
        e = etree.SubElement(ppr, w('jc')); e.set(w('val'), jc)
    if indent:
        ind = etree.SubElement(ppr, w('ind'))
        for k, v in indent.items():
            ind.set(w(k), str(v))
    return p, ppr

def add_sectpr_to_ppr(ppr, pgw, pgh, top, bottom, left, right, sect_type='nextPage'):
    sect = etree.SubElement(ppr, w('sectPr'))
    t = etree.SubElement(sect, w('type')); t.set(w('val'), sect_type)
    pgsz = etree.SubElement(sect, w('pgSz'))
    pgsz.set(w('w'), str(pgw)); pgsz.set(w('h'), str(pgh))
    pgmar = etree.SubElement(sect, w('pgMar'))
    pgmar.set(w('top'), str(top)); pgmar.set(w('bottom'), str(bottom))
    pgmar.set(w('left'), str(left)); pgmar.set(w('right'), str(right))
    pgmar.set(w('header'), '851'); pgmar.set(w('footer'), '992')
    pgmar.set(w('gutter'), '0')
    cols = etree.SubElement(sect, w('cols')); cols.set(w('space'), '425')
    dg = etree.SubElement(sect, w('docGrid')); dg.set(w('type'), 'lines'); dg.set(w('linePitch'), '312')
    return sect

def cm2twip(cm):
    return int(round(cm * 566.929))

def cm2emu(cm):
    return int(round(cm * 360000))

# ----------------------------------------------------------------------------
# Ruby
# ----------------------------------------------------------------------------
def make_ruby(base_text, ruby_text, base_hps=52, ruby_hps=20, raise_v=22, extra_base=None):
    r = etree.Element(w('r'))
    ruby = etree.SubElement(r, w('ruby'))
    rpr = etree.SubElement(ruby, w('rubyPr'))
    ra = etree.SubElement(rpr, w('rubyAlign')); ra.set(w('val'), 'distributeSpace')
    hps = etree.SubElement(rpr, w('hps')); hps.set(w('val'), str(ruby_hps))
    hr = etree.SubElement(rpr, w('hpsRaise')); hr.set(w('val'), str(raise_v))
    hb = etree.SubElement(rpr, w('hpsBaseText')); hb.set(w('val'), str(base_hps))
    lid = etree.SubElement(rpr, w('lid')); lid.set(w('val'), 'zh-CN')
    rt = etree.SubElement(ruby, w('rt'))
    rtr = etree.SubElement(rt, w('r'))
    rtrpr = etree.SubElement(rtr, w('rPr'))
    e = etree.SubElement(rtrpr, w('rFonts')); e.set(w('ascii'), 'Arial'); e.set(w('hAnsi'), 'Arial')
    ts = etree.SubElement(rtrpr, w('sz')); ts.set(w('val'), str(ruby_hps))
    t = etree.SubElement(rtr, w('t')); t.text = ruby_text
    base = etree.SubElement(ruby, w('rubyBase'))
    br = etree.SubElement(base, w('r'))
    if extra_base:
        brpr = etree.SubElement(br, w('rPr'))
        for spec in extra_base:
            spec(brpr)
    bt = etree.SubElement(br, w('t'))
    bt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    bt.text = base_text
    return r

# ----------------------------------------------------------------------------
# Styles copy
# ----------------------------------------------------------------------------
def copy_styles(pkg, src_docx, targets):
    """targets: list of (styleId, displayname). Copies matching by styleId and by name."""
    with zipfile.ZipFile(src_docx) as z:
        sroot = etree.fromstring(z.read('word/styles.xml'))
    src_by_id = {}
    src_by_name = {}
    for st in sroot.findall(w('style')):
        sid = st.get(w('styleId'))
        nm = st.find(w('name'))
        name = nm.get(w('val')) if nm is not None else None
        src_by_id[sid] = st
        if name:
            src_by_name[name] = st
    tgt_ids = {st.get(w('styleId')) for st in pkg.styles.findall(w('style'))}
    tgt_names = {}
    for st in pkg.styles.findall(w('style')):
        nm = st.find(w('name'))
        if nm is not None:
            tgt_names[nm.get(w('val'))] = st
    added = []
    for sid, name in targets:
        src = src_by_id.get(sid)
        if src is None:
            src = src_by_name.get(name)
        if src is None:
            raise RuntimeError('style not found: %s %s' % (sid, name))
        new = copy.deepcopy(src)
        # remove link to avoid dangling references
        for ln in new.findall(w('link')):
            new.remove(ln)
        new.set(w('styleId'), sid)
        # same-name replacement
        nm = new.find(w('name'))
        nmval = nm.get(w('val')) if nm is not None else name
        existing = None
        if sid in tgt_ids:
            existing = [st for st in pkg.styles.findall(w('style')) if st.get(w('styleId')) == sid][0]
        elif nmval in tgt_names:
            existing = tgt_names[nmval]
        if existing is not None:
            idx = list(pkg.styles).index(existing)
            pkg.styles.remove(existing)
            pkg.styles.insert(idx, new)
        else:
            pkg.styles.append(new)
        added.append(sid)
    return added

# ----------------------------------------------------------------------------
# DrawingML process diagram (SmartArt equivalent) for 报名流程
# ----------------------------------------------------------------------------

def build_fullpage_picture(rid, cx, cy, pid='720'):
    r = etree.Element(w('r'))
    drawing = etree.SubElement(r, w('drawing'))
    a = etree.SubElement(drawing, qn('wp:anchor'))
    for k, v in [('distT','0'),('distB','0'),('distL','0'),('distR','0'),('simplePos','0'),
                 ('relativeHeight','0'),('behindDoc','1'),('locked','0'),('layoutInCell','1'),('allowOverlap','1')]:
        a.set(k, v)
    sp = etree.SubElement(a, qn('wp:simplePos')); sp.set('x','0'); sp.set('y','0')
    ph = etree.SubElement(a, qn('wp:positionH')); ph.set('relativeFrom','page')
    etree.SubElement(ph, qn('wp:posOffset')).text = '0'
    pv = etree.SubElement(a, qn('wp:positionV')); pv.set('relativeFrom','page')
    etree.SubElement(pv, qn('wp:posOffset')).text = '0'
    ext = etree.SubElement(a, qn('wp:extent')); ext.set('cx', str(cx)); ext.set('cy', str(cy))
    ee = etree.SubElement(a, qn('wp:effectExtent'))
    for k in ('l','t','r','b'):
        ee.set(k, '0')
    etree.SubElement(a, qn('wp:wrapNone'))
    dp = etree.SubElement(a, qn('wp:docPr')); dp.set('id', pid); dp.set('name', '海报背景')
    etree.SubElement(a, qn('wp:cNvGraphicFramePr'))
    g = etree.SubElement(a, qn('a:graphic'))
    gd = etree.SubElement(g, qn('a:graphicData'))
    gd.set('uri', 'http://schemas.openxmlformats.org/drawingml/2006/picture')
    pic = etree.SubElement(gd, qn('pic:pic'))
    nv = etree.SubElement(pic, qn('pic:nvPicPr'))
    cnv = etree.SubElement(nv, qn('pic:cNvPr')); cnv.set('id','0'); cnv.set('name','bg.jpg')
    etree.SubElement(nv, qn('pic:cNvPicPr'))
    bf = etree.SubElement(pic, qn('pic:blipFill'))
    bl = etree.SubElement(bf, qn('a:blip')); bl.set(qn('r:embed'), rid)
    st = etree.SubElement(bf, qn('a:stretch'))
    etree.SubElement(st, qn('a:fillRect'))
    spPr = etree.SubElement(pic, qn('pic:spPr'))
    xf = etree.SubElement(spPr, qn('a:xfrm'))
    o = etree.SubElement(xf, qn('a:off')); o.set('x','0'); o.set('y','0')
    e = etree.SubElement(xf, qn('a:ext')); e.set('cx', str(cx)); e.set('cy', str(cy))
    pg = etree.SubElement(spPr, qn('a:prstGeom')); pg.set('prst','rect')
    etree.SubElement(pg, qn('a:avLst'))
    return r

def build_process_diagram(steps):
    total_w = cm2emu(19.0)
    box_w = cm2emu(3.6)
    box_h = cm2emu(2.0)
    gap_w = cm2emu(1.0)
    top = cm2emu(0.3)
    n = len(steps)
    used = n * box_w + (n - 1) * gap_w
    x0 = (total_w - used) // 2
    total_h = box_h + cm2emu(0.4)

    p = etree.Element(w('p'))
    ppr = etree.SubElement(p, w('pPr'))
    jc = etree.SubElement(ppr, w('jc')); jc.set(w('val'), 'center')
    r = etree.SubElement(p, w('r'))
    drawing = etree.SubElement(r, w('drawing'))
    inline = etree.SubElement(drawing, qn('wp:inline'))
    inline.set('distT', '0'); inline.set('distB', '0'); inline.set('distL', '0'); inline.set('distR', '0')
    ext = etree.SubElement(inline, qn('wp:extent'))
    ext.set('cx', str(total_w)); ext.set('cy', str(total_h))
    dp = etree.SubElement(inline, qn('wp:docPr'))
    dp.set('id', '721'); dp.set('name', '报名流程')
    graphic = etree.SubElement(inline, qn('a:graphic'))
    gd = etree.SubElement(graphic, qn('a:graphicData'))
    gd.set('uri', 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup')
    wgp = etree.SubElement(gd, qn('wpg:wgp'))
    etree.SubElement(wgp, qn('wpg:cNvGrpSpPr'))
    grpsp = etree.SubElement(wgp, qn('wpg:grpSpPr'))
    xf = etree.SubElement(grpsp, qn('a:xfrm'))
    off = etree.SubElement(xf, qn('a:off')); off.set('x', '0'); off.set('y', '0')
    ext2 = etree.SubElement(xf, qn('a:ext')); ext2.set('cx', str(total_w)); ext2.set('cy', str(total_h))
    choff = etree.SubElement(xf, qn('a:chOff')); choff.set('x', '0'); choff.set('y', '0')
    chext = etree.SubElement(xf, qn('a:chExt')); chext.set('cx', str(total_w)); chext.set('cy', str(total_h))

    colors = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000']
    for i, step in enumerate(steps):
        cx = x0 + i * (box_w + gap_w)
        wsp = etree.SubElement(wgp, qn('wps:wsp'))
        etree.SubElement(wsp, qn('wps:cNvSpPr'))
        spPr = etree.SubElement(wsp, qn('wps:spPr'))
        xfrm = etree.SubElement(spPr, qn('a:xfrm'))
        o = etree.SubElement(xfrm, qn('a:off')); o.set('x', str(cx)); o.set('y', str(top))
        e = etree.SubElement(xfrm, qn('a:ext')); e.set('cx', str(box_w)); e.set('cy', str(box_h))
        pg = etree.SubElement(spPr, qn('a:prstGeom')); pg.set('prst', 'roundRect')
        etree.SubElement(pg, qn('a:avLst'))
        sf = etree.SubElement(spPr, qn('a:solidFill'))
        c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', colors[i % 4])
        ln = etree.SubElement(spPr, qn('a:ln')); ln.set('w', '19050')
        lsf = etree.SubElement(ln, qn('a:solidFill'))
        lc = etree.SubElement(lsf, qn('a:srgbClr')); lc.set('val', '2F528F')
        tx = etree.SubElement(wsp, qn('wps:txbx'))
        txc = etree.SubElement(tx, w('txbxContent'))
        tp = etree.SubElement(txc, w('p'))
        tppr = etree.SubElement(tp, w('pPr'))
        tjc = etree.SubElement(tppr, w('jc')); tjc.set(w('val'), 'center')
        tr = etree.SubElement(tp, w('r'))
        trpr = etree.SubElement(tr, w('rPr'))
        rf = etree.SubElement(trpr, w('rFonts'))
        rf.set(w('ascii'), '微软雅黑'); rf.set(w('eastAsia'), '微软雅黑'); rf.set(w('hAnsi'), '微软雅黑')
        tc = etree.SubElement(trpr, w('color')); tc.set(w('val'), 'FFFFFF')
        ts = etree.SubElement(trpr, w('sz')); ts.set(w('val'), '28')
        tt = etree.SubElement(tr, w('t')); tt.text = step
        etree.SubElement(wsp, qn('wps:bodyPr'))
        # arrow between boxes
        if i < n - 1:
            ax = cx + box_w + (gap_w - cm2emu(0.7)) // 2
            ay = top + (box_h - cm2emu(0.6)) // 2
            aw = etree.SubElement(wgp, qn('wps:wsp'))
            etree.SubElement(aw, qn('wps:cNvSpPr'))
            asp = etree.SubElement(aw, qn('wps:spPr'))
            axf = etree.SubElement(asp, qn('a:xfrm'))
            ao = etree.SubElement(axf, qn('a:off')); ao.set('x', str(ax)); ao.set('y', str(ay))
            ae = etree.SubElement(axf, qn('a:ext')); ae.set('cx', str(cm2emu(0.7))); ae.set('cy', str(cm2emu(0.6)))
            apg = etree.SubElement(asp, qn('a:prstGeom')); apg.set('prst', 'rightArrow')
            etree.SubElement(apg, qn('a:avLst'))
            asf = etree.SubElement(asp, qn('a:solidFill'))
            ac = etree.SubElement(asf, qn('a:srgbClr')); ac.set('val', '808080')
            etree.SubElement(aw, qn('wps:bodyPr'))
    return p

# ----------------------------------------------------------------------------
# VML floating text box for drop-cap-like "赵先生"
# ----------------------------------------------------------------------------
def build_vml_textbox(text, w_cm, h_cm, x_pt, y_pt, dist_pt=7.2, font_pt=36, shape_id='dropcap1'):
    # returns a <w:pict> element to be placed in a run
    pict = etree.Element(w('pict'))
    stype = etree.SubElement(pict, qn('v:shapetype'))
    stype.set('id', '_x0000_t202'); stype.set('coordsize', '21600,21600')
    stype.set(qn('o:spt'), '202'); stype.set('path', 'm,l,21600r21600,l21600,xe')
    etree.SubElement(stype, qn('v:stroke')).set('joinstyle', 'miter')
    vpath = etree.SubElement(stype, qn('v:path'))
    vpath.set('gradientshapeok', 't'); vpath.set(qn('o:connecttype'), 'rect')
    shape = etree.SubElement(pict, qn('v:shape'))
    shape.set('id', shape_id)
    shape.set('type', '#_x0000_t202')
    style = ('position:absolute;margin-left:%.1fpt;margin-top:%.1fpt;'
             'width:%.2fcm;height:%.2fcm;z-index:251659264;'
             'mso-position-horizontal-relative:text;mso-position-vertical-relative:text;'
             'mso-wrap-style:square;mso-wrap-distance-left:%.1fpt;mso-wrap-distance-right:%.1fpt;'
             'mso-wrap-distance-top:0pt;mso-wrap-distance-bottom:0pt;'
             % (x_pt, y_pt, w_cm, h_cm, dist_pt, dist_pt))
    shape.set('style', style)
    shape.set('stroked', 'f'); shape.set('filled', 'f')
    fill = etree.SubElement(shape, qn('v:fill')); fill.set('on', 'f')
    tb = etree.SubElement(shape, qn('v:textbox'))
    tb.set('style', 'mso-fit-shape-to-text:t')
    tbc = etree.SubElement(tb, w('txbxContent'))
    p = etree.SubElement(tbc, w('p'))
    ppr = etree.SubElement(p, w('pPr'))
    sp = etree.SubElement(ppr, w('spacing'))
    sp.set(w('before'), '0'); sp.set(w('after'), '0'); sp.set(w('line'), '240'); sp.set(w('lineRule'), 'auto')
    jc = etree.SubElement(ppr, w('jc')); jc.set(w('val'), 'center')
    r = etree.SubElement(p, w('r'))
    rpr = etree.SubElement(r, w('rPr'))
    rf = etree.SubElement(rpr, w('rFonts'))
    rf.set(w('ascii'), '微软雅黑'); rf.set(w('eastAsia'), '微软雅黑'); rf.set(w('hAnsi'), '微软雅黑')
    etree.SubElement(rpr, w('b'))
    col = etree.SubElement(rpr, w('color')); col.set(w('val'), '1F3864')
    sz = etree.SubElement(rpr, w('sz')); sz.set(w('val'), str(int(font_pt * 2)))
    t = etree.SubElement(r, w('t')); t.text = text
    return pict
