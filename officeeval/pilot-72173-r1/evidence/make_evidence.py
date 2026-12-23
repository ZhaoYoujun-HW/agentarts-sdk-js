#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render before/after evidence images for pilot-72173-r1."""
import os, sys, subprocess, tempfile, glob, shutil
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = HERE

def render_pdf(docx, tmp):
    subprocess.run(['soffice', '--headless', '-env:UserInstallation=file:///tmp/lo_prof_ev',
                    '--convert-to', 'pdf', '--outdir', tmp, docx],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
    pdf = os.path.join(tmp, os.path.splitext(os.path.basename(docx))[0] + '.pdf')
    return pdf

def pdf_to_pngs(pdf, tmp, tag, dpi=100):
    subprocess.run(['pdftoppm', '-r', str(dpi), '-png', pdf, os.path.join(tmp, tag)],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
    return sorted(glob.glob(os.path.join(tmp, tag + '-*.png')))

def font(size):
    for p in ['/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
              '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf']:
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()

def montage(paths, labels, out, width=760, title=None, title_color=(20, 20, 20)):
    imgs = [Image.open(p).convert('RGB') for p in paths]
    scaled = []
    for im in imgs:
        r = width / im.width
        scaled.append(im.resize((width, max(1, int(im.height * r)))))
    pad = 16; bar = 34; head = 44 if title else 0
    total_h = head + sum(s.height + bar for s in scaled) + pad * (len(scaled) + 1)
    canvas = Image.new('RGB', (width + pad * 2, total_h), (245, 245, 245))
    d = ImageDraw.Draw(canvas)
    f = font(18); ft = font(24)
    y = pad
    if title:
        d.text((pad, 8), title, fill=title_color, font=ft)
        y += head
    for s, lab in zip(scaled, labels):
        d.rectangle([pad, y, pad + width, y + bar], fill=(30, 60, 110))
        d.text((pad + 8, y + 7), lab, fill=(255, 255, 255), font=f)
        y += bar
        canvas.paste(s, (pad, y))
        y += s.height + pad
    canvas.save(out, quality=88)
    return out

def side_by_side(left, right, out, width=620, title=''):
    li = Image.open(left).convert('RGB'); ri = Image.open(right).convert('RGB')
    def sc(im):
        r = width / im.width
        return im.resize((width, max(1, int(im.height * r))))
    li, ri = sc(li), sc(ri)
    pad = 14; head = 40
    h = max(li.height, ri.height)
    canvas = Image.new('RGB', (width * 2 + pad * 3, head + h + pad * 2), (245, 245, 245))
    d = ImageDraw.Draw(canvas); f = font(20)
    d.text((pad, 8), title, fill=(20, 20, 20), font=f)
    canvas.paste(li, (pad, head)); canvas.paste(ri, (width + pad * 2, head))
    canvas.save(out, quality=88)

def main():
    base = os.path.dirname(HERE)          # pilot-72173-r1
    indir = os.path.join(base, 'input')
    tmp = tempfile.mkdtemp(prefix='ev72173_')
    try:
        # before
        b1 = pdf_to_pngs(render_pdf('/tmp/build/orig/Word1.docx', tmp), tmp, 'b1')
        b2 = pdf_to_pngs(render_pdf('/tmp/build/orig/Word2.docx', tmp), tmp, 'b2')
        # after
        a1 = pdf_to_pngs(render_pdf(os.path.join(indir, 'Word1.docx'), tmp), tmp, 'a1')
        a2 = pdf_to_pngs(render_pdf(os.path.join(indir, 'Word2.docx'), tmp), tmp, 'a2')
        ah = pdf_to_pngs(render_pdf(os.path.join(indir, '参会证.docx'), tmp), tmp, 'ah')
        print('pages before w1=%d w2=%d | after w1=%d w2=%d hz=%d' % (
            len(b1), len(b2), len(a1), len(a2), len(ah)))
        montage(b1, ['BEFORE - Word1 原始（%d 页）' % len(b1)], os.path.join(OUT, 'before_word1.png'),
                title='Word1 宣传海报 — BEFORE（基线：原始 input/Word1.docx）')
        montage(a1, ['AFTER - Word1 第 %d 页' % (i+1) for i in range(len(a1))],
                os.path.join(OUT, 'after_word1.png'),
                title='Word1 宣传海报 — AFTER（本提交成品，%d 页）' % len(a1))
        montage(b2, ['BEFORE - Word2 原始（%d 页）' % len(b2)], os.path.join(OUT, 'before_word2.png'),
                title='Word2 参会证主文档 — BEFORE（基线：原始 input/Word2.docx）')
        montage(a2, ['AFTER - Word2 主文档（%d 页）' % len(a2)], os.path.join(OUT, 'after_word2.png'),
                title='Word2 参会证主文档 — AFTER（4 张/页，2x2）')
        montage(ah, ['AFTER - 参会证 第 %d 页' % (i+1) for i in range(len(ah))],
                os.path.join(OUT, 'after_canzhengzheng.png'),
                title='参会证.docx — 12 张参会证（%d 页）' % len(ah))
        # combined before/after for Word1
        side_by_side(os.path.join(OUT, 'before_word1.png'), os.path.join(OUT, 'after_word1.png'),
                     os.path.join(OUT, 'word1_before_after.jpg'), title='Word1 宣传海报：BEFORE（左） / AFTER（右）')
        shutil.copy('/tmp/build/orig/Word1.docx', os.path.join(OUT, 'source_Word1.docx'))
        shutil.copy('/tmp/build/orig/Word2.docx', os.path.join(OUT, 'source_Word2.docx'))
        print('evidence images written')
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

if __name__ == '__main__':
    main()
