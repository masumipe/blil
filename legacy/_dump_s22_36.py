# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation

prs = Presentation('Budget.pptx')
targets = [2, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36]
for idx, slide in enumerate(prs.slides, start=1):
    if idx not in targets:
        continue
    print('=' * 28, f'SLIDE {idx}', '=' * 28)
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                print('[TXT]', repr(t))
        if getattr(sh, 'has_table', False) and sh.has_table:
            tbl = sh.table
            print('[TABLE]', len(tbl.rows), 'x', len(tbl.columns))
            for r in tbl.rows:
                print('   | ' + ' | '.join(c.text.replace('\n', ' / ') for c in r.cells))
    print()
