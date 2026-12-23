# -*- coding: utf-8 -*-
import zipfile,sys,re
from lxml import etree
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
def q(t): return '{%s}%s'%(W,t)
def a(t): return '{%s}%s'%(A,t)
PATH=sys.argv[1]
Z=zipfile.ZipFile(PATH)
P={n:Z.read(n) for n in Z.namelist()}
doc=etree.fromstring(P['word/document.xml']); body=doc.find(q('body'))
def txt(p):
    out=[]
    for r in p.iter(q('r')):
        for c in r:
            if c.tag==q('t'): out.append(c.text or '')
            elif c.tag==q('tab'): out.append('\t')
    return ''.join(out)
paras=[c for c in body if c.tag==q('p')]
alltext=''.join(txt(p) for p in paras)
res=[]
def chk(name,cond,info=''):
    res.append((name,bool(cond),info))
# sections
sects=list(body.iter(q('sectPr')))
chk('11 sections', len(sects)==11, len(sects))
types=[s.find(q('type')) for s in sects]
chk('all nextPage', all(t is not None and t.get(q('val'))=='nextPage' for t in types), [t.get(q('val')) if t is not None else None for t in types])
# endnotes
xml=P['word/document.xml'].decode('utf-8')
chk('no footnoteReference', 'footnoteReference' not in xml, xml.count('footnoteReference'))
chk('15 endnoteReference', xml.count('endnoteReference')==15, xml.count('endnoteReference'))
en=etree.fromstring(P['word/endnotes.xml'])
real=[e for e in en.findall(q('endnote')) if e.get(q('id')) not in ('-1','0')]
chk('15 endnotes', len(real)>=15, len(real))
chk('endnote pos sectEnd', all((s.find(q('endnotePr')) is not None and s.find(q('endnotePr')).find(q('pos')) is not None and s.find(q('endnotePr')).find(q('pos')).get(q('val'))=='sectEnd') for s in sects), '')
# styles
st=etree.fromstring(P['word/styles.xml'])
def sid(s): return s.get(q('styleId'))
ac=[s for s in st.findall(q('style')) if sid(s)=='ac'][0]
ppr=ac.find(q('pPr'))
ind=ppr.find(q('ind')) if ppr is not None else None
sp=ppr.find(q('spacing')) if ppr is not None else None
chk('正文文字 firstLineChars200', ind is not None and ind.get(q('firstLineChars'))=='200', ind.attrib if ind is not None else None)
chk('正文文字 beforeLines50/afterLines50', sp is not None and sp.get(q('beforeLines'))=='50' and sp.get(q('afterLines'))=='50', sp.attrib if sp is not None else None)
# bullet style
bstyle=[s for s in st.findall(q('style')) if s.find(q('name')) is not None and s.find(q('name')).get(q('val'))=='项目符号列表']
chk('项目符号列表 style exists', len(bstyle)==1, [sid(s) for s in bstyle])
# numbering
nr=etree.fromstring(P['word/numbering.xml'])
h1txt=None
for ab in nr.findall(q('abstractNum')):
    if ab.get(q('abstractNumId'))=='0':
        for lvl in ab.findall(q('lvl')):
            if lvl.get(q('ilvl'))=='0':
                h1txt=lvl.find(q('lvlText')).get(q('val'))
chk('heading1 lvlText 第%1章', h1txt=='第%1章', h1txt)
has_1paren=False
for ab in nr.findall(q('abstractNum')):
    for lvl in ab.findall(q('lvl')):
        lt=lvl.find(q('lvlText'))
        if lt is not None and lt.get(q('val'))=='%1)': has_1paren=True
chk('decimal %1) numbering exists', has_1paren)
# 项目符号 applied to 2.2.1 list
bullets=[p for p in paras if p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('pStyle')) is not None and p.find(q('pPr')).find(q('pStyle')).get(q('val'))=='a100']
chk('3 paragraphs use 项目符号列表', len(bullets)==3, len(bullets))
# 2.1.2 list numId20 count
n20=[p for p in paras if p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('numPr')) is not None and p.find(q('pPr')).find(q('numPr')).find(q('numId')).get(q('val'))=='20']
chk('6 paragraphs numId20 (1) list', len(n20)==6, len(n20))
# TOC fields
instr=[ (i.text or '') for i in doc.iter(q('instrText'))]
chk('TOC \\o field', any('TOC' in x and '\\o' in x for x in instr), [x for x in instr if 'TOC' in x])
chk('TOC \\c 图 field', any('TOC' in x and '\\c' in x for x in instr), '')
# captions seq
seqs=[i.text for i in doc.iter(q('instrText')) if 'SEQ' in (i.text or '')]
chk('7 SEQ 图 fields', len([s for s in seqs if 'SEQ' in s])==7, len(seqs))
# ref fields
refs=[i.text for i in doc.iter(q('instrText')) if 'REF _RefFig' in (i.text or '')]
chk('7 REF fields', len(refs)==7, len(refs))
# XE
xe_abc=sum(1 for x in instr if 'XE' in x and 'ABC' in x)
xe_gyl=sum(1 for x in instr if 'XE' in x and '供应链' in x)
chk('XE ABC >=5', xe_abc>=5, xe_abc)
chk('XE 供应链 ==0', xe_gyl==0, xe_gyl)
chk('INDEX field', any('INDEX' in x for x in instr), '')
# pgNumType
pgns=[s.find(q('pgNumType')) for s in sects]
fmt=[(p.get(q('fmt')),p.get(q('start'))) for p in pgns if p is not None]
chk('upperRoman start1 present', ('upperRoman','1') in fmt, fmt)
chk('decimal start1 present', ('decimal','1') in fmt, fmt)
chk('upperRoman continue present', ('upperRoman',None) in fmt, fmt)
# footers page fields
ftrs=[n for n in P if re.match(r'word/footer\d+\.xml$',n)]
pagefoot=0
for n in ftrs:
    ft=etree.fromstring(P[n])
    if any('PAGE' in (i.text or '') for i in ft.iter(q('instrText'))): pagefoot+=1
chk('footer PAGE fields >=2 parts', pagefoot>=2, pagefoot)
# cover
chk('wrapSquare present', 'wrapSquare' in xml)
chk('wrapTight present', 'wrapTight' in xml)
chk('reflection present', 'reflection' in xml)
chk('cover title text', '供应链中的库存管理研究' in alltext)
chk('cover author', '林楚楠' in alltext)
chk('cover major', '企业管理' in alltext)
# updateFields
se=etree.fromstring(P['word/settings.xml'])
chk('updateFields true', se.find(q('updateFields')) is not None and se.find(q('updateFields')).get(q('val'))=='true')
# empty paragraphs
def is_empty(p):
    if p.find('.//'+q('drawing')) is not None or p.find('.//'+q('pict')) is not None: return False
    if p.find('.//'+q('fldChar')) is not None or p.find('.//'+q('instrText')) is not None: return False
    if txt(p).strip()!='': return False
    if p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('sectPr')) is not None: return False
    return True
empties=[p for p in paras if is_empty(p)]
chk('no empty paragraphs', len(empties)==0, len(empties))
# section part mapping (first paragraph text of each section)
starts=[]
for i,ch in enumerate(body):
    if ch.tag==q('p'):
        if ch.find(q('pPr')) is not None and ch.find(q('pPr')).find(q('sectPr')) is not None:
            pass
# print report
ok=0
for n,c,info in res:
    print(('PASS' if c else 'FAIL'), n, '' if c else ('-> '+repr(info)))
    ok+=c
print('SUMMARY %d/%d'%(ok,len(res)))
