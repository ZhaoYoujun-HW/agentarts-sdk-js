#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Structural verification of the produced PPT.pptx against pilot-72242-r3 requirements."""
import sys, re, zipfile, json
from pptx import Presentation
from pptx.oxml.ns import qn

REQ_BLUE='4F81BD'
RED='FF0000'

def texts_in_slide(xml):
    return re.findall(r'<a:t>([^<]*)</a:t>', xml)

def main(path):
    prs=Presentation(path)
    results=[]
    def ck(cond,msg,detail=''):
        results.append((bool(cond),msg,detail))
    # 1 slides / size
    ck(len(prs.slides)==8,'8 slides',f'{len(prs.slides)}')
    ck((prs.slide_width,prs.slide_height)==(9144000,6858000),'4:3 size')
    # 2 masters
    names=[m.name for m in prs.slide_masters]
    ck(len(prs.slide_masters)==2,'2 masters',names)
    ck(names[0]=='中国梦母版1','master1 renamed',names[0])
    ck(names[1]=='中国梦母版2','master2 renamed',names[1])
    # master bg via zip
    z=zipfile.ZipFile(path)
    m1=z.read('ppt/slideMasters/slideMaster1.xml').decode('utf-8')
    m2=z.read('ppt/slideMasters/slideMaster2.xml').decode('utf-8')
    ck('<p:bg>' in m1 and 'blipFill' in m1,'master1 background blip')
    ck('<p:bg>' in m2 and '<a:tile' in m2,'master2 background tiled')
    # title yellow
    ck('FFFF00' in re.search(r'<p:titleStyle>.*?</p:titleStyle>',m2,re.S).group(0),'master2 title yellow FFFF00')
    # map layout->master
    def layout_master(slide):
        lay=slide.slide_layout
        for mi,m in enumerate(prs.slide_masters):
            for l in m.slide_layouts:
                if l.part is lay.part: return mi,l.name
        return None,lay.name
    # slide1
    s1=prs.slides[0]
    mi,lname=layout_master(s1)
    ck(mi==0 and lname=='空白','slide1 空白 of master1',f'{mi},{lname}')
    x1=z.read('ppt/slides/slide1.xml').decode('utf-8')
    ck('p14:trim end="500"' in x1 or 'trim end="500"' in x1,'audio trim 0.5s')
    ck('repeatCount="indefinite"' in x1,'audio loop indefinite')
    ck('display="0"' in x1 or 'showWhenStopped="0"' in x1,'audio icon hidden')
    ck('a:audioFile' in x1,'audio file present')
    # slides2-8 on master2
    for i in range(1,8):
        mi,lname=layout_master(prs.slides[i])
        ck(mi==1,f'slide{i+1} on master2',f'{mi},{lname}')
    # slide2
    s2=prs.slides[1]
    t2=[sh.text_frame.text for sh in s2.shapes if sh.has_text_frame]
    ck(any('目录'==t.strip() for t in t2),'slide2 title 目录',t2)
    x2=z.read('ppt/slides/slide2.xml').decode('utf-8')
    d1=z.read('ppt/diagrams/data1.xml').decode('utf-8')
    lay1=z.read('ppt/diagrams/layout1.xml').decode('utf-8')
    ck('VerticalCurvedList' in lay1,'slide2 smartart VerticalCurvedList')
    d1txt=texts_in_slide(d1)
    titles=['一、时代解读','二、时代特征','三、动力来源','四、深刻内涵','五、富强三部曲']
    ck(all(t in d1txt for t in titles),'slide2 smartart lists slide3-7 titles',d1txt)
    ck(d1.count('hlinkClick')>=5,'slide2 smartart 5 hyperlinks',d1.count('hlinkClick'))
    ck(len(re.findall(r'presetID="2"[^>]*presetClass="entr"',x2))>=5,'slide2 fly-in animation >=5',len(re.findall(r'presetID="2"[^>]*presetClass="entr"',x2)))
    # quotes on slides3-7: gather body text and check quoted inner substrings appear as red bold runs
    def runs_with_fmt(slide):
        out=[]
        for sh in slide.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        out.append((r.text,r))
        return out
    quoted_ok=True; details=[]
    for i in range(2,7):
        s=prs.slides[i]
        # collect full text
        full=''.join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)
        # table text
        for sh in s.shapes:
            if sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells:
                        full+=c.text
        quotes=re.findall(r'“([^”]*)”',full)
        # find red bold runs
        redrun=[]
        xx=z.read(f'ppt/slides/slide{i+1}.xml').decode('utf-8')
        for m in re.finditer(r'<a:r>(.*?)</a:r>',xx,re.S):
            blk=m.group(1)
            if 'FF0000' in blk and ('b="1"' in blk or ' b="1"' in blk):
                t=re.search(r'<a:t>([^<]*)</a:t>',blk)
                if t: redrun.append(t.group(1))
        for q in quotes:
            if q not in ''.join(redrun):
                quoted_ok=False; details.append(f's{i+1}:{q}')
    ck(quoted_ok,'slides3-7 quoted text red+bold',details)
    # slide3 picture aspect and right side
    s3=prs.slides[2]
    pic=[sh for sh in s3.shapes if sh.shape_type==13]
    if pic:
        p=pic[0]; ratio=p.width/p.height
        ck(abs(ratio-400/254)<0.02,'slide3 picture aspect ~400:254',f'{ratio:.3f}')
        ck(p.left> prs.slide_width*0.4,'slide3 picture on right side',str(p.left))
    else:
        ck(False,'slide3 picture present')
    # slide4 buChar, slide5 buNone
    x4=z.read('ppt/slides/slide4.xml').decode('utf-8'); x5=z.read('ppt/slides/slide5.xml').decode('utf-8')
    ck(x4.count('buChar')>=1 and 'buNone' not in x4,'slide4 bullet changed')
    ck(x5.count('buNone')>=1 and 'buChar' not in x5,'slide5 bullets removed')
    # notes
    n4=prs.slides[3].notes_slide.notes_text_frame.text
    n5=prs.slides[4].notes_slide.notes_text_frame.text
    ck('中国梦' in n4 and len(n4)>20,'slide4 notes',n4[:30])
    ck('三大动力源' in n5 or '动力' in n5,'slide5 notes',n5[:30])
    # table
    s6=prs.slides[5]
    tbl=[sh for sh in s6.shapes if sh.has_table]
    if tbl:
        t=tbl[0].table
        ck(len(t.rows)==3 and len(t.columns)==2,'slide6 table 3x2',f'{len(t.rows)}x{len(t.columns)}')
        col1=[t.cell(r,0).text for r in range(3)]
        ck(col1==['强国','富民','世界梦'],'slide6 col1 values',col1)
        x6=z.read('ppt/slides/slide6.xml').decode('utf-8')
        ck('tableStyleId' in x6,'slide6 table style applied')
        ck('cell3D' in x6 and '<a:bevel' in x6,'slide6 cell bevel')
    else:
        ck(False,'slide6 table present')
    # slide7 smartart arrow
    d2=z.read('ppt/diagrams/data2.xml').decode('utf-8')
    lay2=z.read('ppt/diagrams/layout2.xml').decode('utf-8')
    ck('arrow' in lay2.lower(),'slide7 smartart arrow layout',re.findall(r'uniqueId="([^"]*)"',lay2))
    ck(len([t for t in texts_in_slide(d2) if t.strip()])>=3,'slide7 smartart has 3 steps',texts_in_slide(d2))
    # transitions distinct
    trans=[]
    for i in range(1,8):
        xx=z.read(f'ppt/slides/slide{i+1}.xml').decode('utf-8')
        m=re.search(r'<p:transition[^>]*>\s*<p:(\w+)',xx)
        trans.append(m.group(1) if m else None)
    x1t=z.read('ppt/slides/slide1.xml').decode('utf-8')
    ck('<p:transition' not in x1t,'slide1 no transition')
    ck(all(t is not None for t in trans) and len(set(trans))==7,'slides2-8 distinct transitions',trans)
    # blue absent
    bluefound=False
    for i in range(8):
        xx=z.read(f'ppt/slides/slide{i+1}.xml').decode('utf-8')
        if REQ_BLUE in xx: bluefound=True
    ck(not bluefound,'no blue 4F81BD text in slides')
    # report
    ok=sum(1 for r in results if r[0]); total=len(results)
    print(f'RESULT {ok}/{total} passed')
    for r in results:
        if not r[0]:
            print('  FAIL:',r[1],r[2])
    if '-v' in sys.argv:
        for r in results: print(('PASS' if r[0] else 'FAIL'),r[1],r[2])
    return 0 if ok==total else 1

if __name__=='__main__':
    sys.exit(main(sys.argv[1]))
