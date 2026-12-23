#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Entry point: rebuild all deliverables for pilot-72173-r1 under input/."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_word1, build_word2

def main(base=None, outdir=None):
    here = os.path.dirname(os.path.abspath(__file__))
    base = base or os.path.dirname(here)          # .../pilot-72173-r1
    indir = os.path.join(base, 'input')
    outdir = outdir or indir
    os.makedirs(outdir, exist_ok=True)
    build_word1.build_word1(os.path.join(indir, 'Word1.docx'),
                            os.path.join(outdir, 'Word1.docx'), indir)
    build_word2.build_all(indir, outdir)

if __name__ == '__main__':
    out = sys.argv[1] if len(sys.argv) > 1 else None
    main(outdir=out)
