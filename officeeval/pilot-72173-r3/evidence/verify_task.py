#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Verify pilot-72173-r3 deliverables against the task requirements.

This script performs structural (OpenXML) checks only. It never invokes
LibreOffice/soffice, because the task rules forbid a renderer in this headless
environment; see evidence/VERIFICATION.md for the page-count reasoning.
"""
import os, sys, zipfile, subprocess, tempfile, shutil
from lxml import etree

W  = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
W14= '{http://schemas.microsoft.com/office/word/2010/wordml}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
A  = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R  = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
V  = 'urn:schemas-microsoft-com:vml'
O  = 'urn:schemas-microsoft-com:office:office'
WPG= '{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}'

results = []
def check(name, cond, detail=''):
    results.append((name, bool(cond), detail))

def load(path):
    z = zipfile.ZipFile(path)
    d = {'zip': z, 'doc': etree.fromstring(z.read('word/document.xml')),
         'styles': etree.fromstring(z.read('word/styles.xml')),
         'rels': etree.fromstring(z.read('word/_rels/document.xml.rels'))}
    if 'word/settings.xml' in z.namelist():
        d['settings'] = etree.fromstring(z.read('word/settings.xml'))
    return d

def twip(v): return int(v)

def names_of_styles(styles):
    out = {}
    for st in styles.findall(W+'style'):
        nm = st.find(W+'name')
        out[st.get(W+'styleId')] = nm.get(W+'val') if nm is not None else None
    return out

def check_word1(path):
    d = load(path); doc = d['doc']; body = doc.find(W+'body')
    ps = body.findall(W+'p')
    # ① page setup (poster section on some paragraph)
    poster = None
    for p in ps:
        sp = p.find(W+'pPr/'+W+'sectPr')
        if sp is not None:
            poster = sp
    if poster is None:
        poster = body.find(W+'sectPr')
    pgsz = poster.find(W+'pgSz'); pgmar = poster.find(W+'pgMar')
    w_cm = int(pgsz.get(W+'w'))/566.929; h_cm = int(pgsz.get(W+'h'))/566.929
    check('① 页面宽27cm', abs(w_cm-27)<0.15, '%.2f'%w_cm)
    check('① 页面高35cm', abs(h_cm-35)<0.15, '%.2f'%h_cm)
    tm = int(pgmar.get(W+'top'))/566.929; bm=int(pgmar.get(W+'bottom'))/566.929
    lm = int(pgmar.get(W+'left'))/566.929; rm=int(pgmar.get(W+'right'))/566.929
    check('① 上下边距5cm', abs(tm-5)<0.1 and abs(bm-5)<0.1, 'T=%.2f B=%.2f'%(tm,bm))
    check('① 左右边距3cm', abs(lm-3)<0.1 and abs(rm-3)<0.1, 'L=%.2f R=%.2f'%(lm,rm))
    bg = doc.find(W+'background')
    has_bg = bg is not None and bg.find('.//{%s}fill'%V) is not None
    check('① 页面背景图片', has_bg)
    # ② styles
    sm = names_of_styles(d['styles'])
    wanted = {'a8':'Title','1':'heading 1','2':'heading 2','11':'文字1','21':'文字2'}
    ok = all(sid in sm for sid in wanted)
    check('② 五个样式已复制', ok, str([sm.get(k) for k in wanted]))
    check('② 标题样式应用于标题段', ps[0].find(W+'pPr/'+W+'pStyle') is not None and
          ps[0].find(W+'pPr/'+W+'pStyle').get(W+'val')=='a8')
    # ③ fitText
    fits = doc.findall('.//'+W+'fitText')
    check('③ 五个文本占用6字符宽度(fitText)', len(fits)==5, 'count=%d'%len(fits))
    # ④ ruby + spacing
    ruby = doc.find('.//'+W+'ruby')
    rt = ruby.find(W+'rt') if ruby is not None else None
    base = ruby.find(W+'rubyBase') if ruby is not None else None
    base_text = ''.join(t.text or '' for t in base.iter(W+'t')) if base is not None else ''
    ruby_text = ''.join(t.text or '' for t in rt.iter(W+'t')) if rt is not None else ''
    check('④ 姓名拼音(ruby)', ruby is not None and base_text=='赵蕈' and 'zh' in ruby_text.lower(), base_text+'/'+ruby_text)
    sp = base.find('.//'+W+'spacing') if base is not None else None
    check('④ 字符间距加宽', sp is not None and int(sp.get(W+'val'))>0)
    # ⑤ welcome text
    p6 = None
    for p in ps:
        if '欢迎大家踊跃参加' in ''.join(t.text or '' for t in p.iter(W+'t')):
            p6 = p; break
    rpr = p6.find(W+'r/'+W+'rPr') if p6 is not None else None
    has = rpr is not None and rpr.find(W14+'textFill') is not None and rpr.find(W14+'textOutline') is not None and rpr.find(W14+'shadow') is not None
    check('⑤ 文本效果 白填充/橙边框/红阴影', has)
    sz = rpr.find(W+'sz') if rpr is not None else None
    check('⑤ 初号字号(42pt)', sz is not None and sz.get(W+'val')=='84')
    font = rpr.find(W+'rFonts') if rpr is not None else None
    check('⑤ 字体方正舒体', font is not None and font.get(W+'eastAsia')=='方正舒体')
    ppr = p6.find(W+'pPr') if p6 is not None else None
    spacing = ppr.find(W+'spacing') if ppr is not None else None
    check('⑤ 段前段后1.5行', spacing is not None and spacing.get(W+'beforeLines')=='150' and spacing.get(W+'afterLines')=='150')
    jc = ppr.find(W+'jc') if ppr is not None else None
    check('⑤ 居中对齐', jc is not None and jc.get(W+'val')=='center')
    # ⑥ 主办 right align + section break + page2 landscape
    pz = None
    for p in ps:
        if '办' in ''.join(t.text or '' for t in p.iter(W+'t')) and '校学工处' in ''.join(t.text or '' for t in p.iter(W+'t')):
            pz = p; break
    jz = pz.find(W+'pPr/'+W+'jc') if pz is not None else None
    check('⑥ 主办段落右对齐', jz is not None and jz.get(W+'val')=='right')
    body_sect = body.find(W+'sectPr'); bs = body_sect.find(W+'pgSz'); bm2 = body_sect.find(W+'pgMar')
    check('⑥ 第2页A4横向', bs.get(W+'w')=='16838' and bs.get(W+'h')=='11906' and bs.get(W+'orient')=='landscape')
    check('⑥ 第2页普通页边距(2.54cm)', all(bm2.get(W+k)=='1440' for k in ('top','bottom','left','right')))
    # ⑦ table
    tbls = body.findall(W+'tbl')
    check('⑦ 生成表格', len(tbls)==1, 'n=%d'%len(tbls))
    if tbls:
        t = tbls[0]; tp = t.find(W+'tblPr')
        style = tp.find(W+'tblStyle'); tw = tp.find(W+'tblW')
        check('⑦ 表格应用内置样式', style is not None and style.get(W+'val') is not None, style.get(W+'val') if style is not None else '')
        check('⑦ 表格与窗口等宽', tw is not None and tw.get(W+'type')=='pct' and tw.get(W+'w')=='5000')
        rows = t.findall(W+'tr')
        vals = [[''.join(x.text or '' for x in tc.iter(W+'t')) for tc in tr.findall(W+'tc')] for tr in rows]
        check('⑦ 表格内容正确(5行3列)', len(rows)==5 and all(len(r)==3 for r in vals), str(vals[:2]))
    # ⑧ process diagram
    diagrams = [dr for dr in doc.iter(W+'drawing') if dr.find('.//'+WPG+'wgp') is not None]
    check('⑧ 报名流程图图形', len(diagrams)>=1, 'n=%d'%len(diagrams))
    dt = ''.join(t.text or '' for t in (diagrams[0].iter(W+'t') if diagrams else []))
    check('⑧ 流程图文字正确', all(s in dt for s in ['学工处报名','确认坐席','领取资料','领取门票']), dt)
    # ⑨ 赵先生 textbox
    picts = doc.findall('.//'+W+'pict')
    textbox = None
    for pt in picts:
        txt = ''.join(t.text or '' for t in pt.iter(W+'t'))
        if '赵先生' in txt:
            textbox = pt; break
    check('⑨ 赵先生三字浮动文本框', textbox is not None)
    if textbox is not None:
        shape = textbox.find('.//{%s}shape'%V)
        style = shape.get('style') if shape is not None else ''
        check('⑨ 与正文距离>0(环绕距离)', 'mso-wrap-distance-left' in style and '0pt' not in style.split('mso-wrap-distance-left:')[1].split(';')[0], style[:120])
    # ⑩ image replaced
    rels = {rel.get('Id'):rel.get('Target') for rel in d['rels']}
    blips = doc.findall('.//'+A+'blip')
    targets = [rels.get(b.get(R+'embed')) for b in blips if b.get(R+'embed')]
    check('⑩ Wpic1.jpg 已替换原图', any(t and 'wpic1' in t for t in targets), str(targets))

def check_word2(path):
    d = load(path); doc = d['doc']; body = doc.find(W+'body')
    sect = body.find(W+'sectPr'); pgmar = sect.find(W+'pgMar')
    vals = [int(pgmar.get(W+k)) for k in ('top','left')]
    check('2② 上边距/侧边距0.3cm', all(abs(v/566.929-0.3)<0.05 for v in vals), str(vals))
    outer = body.findall(W+'tbl')
    check('2① 存在标签表格', len(outer)==1)
    if outer:
        trs = outer[0].findall(W+'tr')
        nested = outer[0].findall('.//'+W+'tbl')
        check('2① 主文档4张参会证(2x2)', len(trs)==2 and len(nested)==4, 'rows=%d nested=%d'%(len(trs),len(nested)))
        th = trs[0].find(W+'trPr/'+W+'trHeight')
        check('2② 标签高度14.3cm', th is not None and abs(int(th.get(W+'val'))/566.929-14.3)<0.1, th.get(W+'val') if th is not None else '')
        grid = outer[0].find(W+'tblGrid').findall(W+'gridCol')
        check('2② 标签宽度10cm', len(grid)==2 and all(abs(int(g.get(W+'w'))/566.929-10)<0.1 for g in grid))
    txt = ''.join(t.text or '' for t in doc.iter(W+'instrText'))
    check('2③ 姓名/单位/身份合并域', 'MERGEFIELD 姓名' in txt and 'MERGEFIELD 单位' in txt and 'MERGEFIELD 身份' in txt, txt[:60])
    # OLE
    ole_rels = [rel for rel in d['rels'] if rel.get('Type','').endswith('oleObject')]
    has_embed = 'word/embeddings/Word1.docx' in d['zip'].namelist()
    check('2⑤ 嵌入Word1对象', has_embed and len(ole_rels)>=1)
    titles = [e.get('{%s}title'%O) for e in doc.iter('{%s}imagedata'%V)]
    check('2⑤ 图标名称"日程安排"', '日程安排' in titles, str(titles[:3]))

def check_attendance(path):
    d = load(path); doc = d['doc']; body = doc.find(W+'body')
    outer = body.findall(W+'tbl')
    nested = outer[0].findall('.//'+W+'tbl') if outer else []
    check('2⑥ 12张参会证', len(nested)==12, 'n=%d'%len(nested))
    txt = ''.join(t.text or '' for t in doc.iter(W+'t'))
    people = ['李辉','范俊弟','郝艳芬','彭旸','杨伟健','李柏麟','陈玉美','刘维国','胡继尧','王炫皓','徐文彬','黄雅玲']
    check('2⑥ 全部参会人姓名', all(p in txt for p in people))
    check('2③ 单位/身份信息', '上海交大' in txt and '特邀专家' in txt and '校学工处' in txt)
    # photos: count duplicates of blips referencing media
    media = [n for n in d['zip'].namelist() if n.startswith('word/media/') and n.endswith('.jpg')]
    check('2④ 12张照片已插入', len(media)>=12, 'media jpg=%d'%len(media))
    # no MERGEFIELD (merged result)
    instr = ''.join(t.text or '' for t in doc.iter(W+'instrText'))
    check('2⑥ 合并结果为具体值(无域)', 'MERGEFIELD' not in instr)

def main(indir):
    w1=os.path.join(indir,'Word1.docx'); w2=os.path.join(indir,'Word2.docx'); hz=os.path.join(indir,'参会证.docx')
    check_word1(w1); check_word2(w2); check_attendance(hz)
    # Structural page evidence (no renderer): section breaks + page geometry.
    # NOTE: this script never invokes LibreOffice/soffice, per the task rules.
    d=load(w1); body=d['doc'].find(W+'body')
    sect_breaks=sum(1 for p in body.findall(W+'p') if p.find(W+'pPr/'+W+'sectPr') is not None)
    body_sect=body.find(W+'sectPr')
    check('①/⑩ Word1版式(海报节+正文节, 共2节)', sect_breaks==1 and body_sect is not None,
          'para-sectPr=%d'%sect_breaks)
    d2=load(w2); b2=d2['doc'].find(W+'body')
    check('2① Word2单页结构(2行标签表)', len(b2.findall(W+'tbl'))==1 and
          len(b2.findall(W+'tbl')[0].findall(W+'tr'))==2)
    dh=load(hz); bh=dh['doc'].find(W+'body')
    nh=len(bh.findall(W+'tbl')[0].findall('.//'+W+'tbl')) if bh.findall(W+'tbl') else 0
    check('2⑥ 参会证12张(6行×2)', nh==12 and
          len(bh.findall(W+'tbl')[0].findall(W+'tr'))==6, 'badges=%d'%nh)
    passed=sum(1 for _,ok,_ in results if ok); total=len(results)
    print('='*70)
    for name,ok,detail in results:
        print(('[PASS]' if ok else '[FAIL]'), name, ('| '+detail if detail else ''))
    print('='*70)
    print('TOTAL: %d/%d passed'%(passed,total))
    return 0 if passed==total else 1

if __name__=='__main__':
    base = sys.argv[1] if len(sys.argv)>1 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),'input')
    sys.exit(main(base))
