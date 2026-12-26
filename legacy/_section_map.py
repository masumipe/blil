# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation

prs = Presentation('Budget.pptx')
for idx, slide in enumerate(prs.slides, start=1):
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                texts.append(t)
    # Find section header (contains SECTION) and title (first line)
    sec = ''
    title = ''
    for t in texts:
        if 'SECTION' in t.upper():
            sec = t.split('\n')[0]
            break
    if texts:
        title = texts[0].split('\n')[0][:70]
    ntab = sum(1 for sh in slide.shapes if getattr(sh, 'has_table', False) and sh.has_table)
    print(f'S{idx:02d} | tab={ntab} | SEC: {sec[:55]:55} | TITLE: {title}')