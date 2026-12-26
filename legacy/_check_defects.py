# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from pptx import Presentation
from pptx.util import Emu

prs = Presentation('Budget.pptx')
targets = [2, 10, 11, 13, 35]
for idx, slide in enumerate(prs.slides, start=1):
    if idx not in targets:
        continue
    print('=' * 30, f'SLIDE {idx}', '=' * 30)
    for sh_i, sh in enumerate(slide.shapes):
        kind = str(sh.shape_type)
        name = sh.name
        try:
            l, t, w, h = sh.left, sh.top, sh.width, sh.height
            pos = f'({Emu(l).inches:.2f},{Emu(t).inches:.2f}) {Emu(w).inches:.2f}x{Emu(h).inches:.2f}in'
        except Exception:
            pos = '(no pos)'
        if sh.has_text_frame:
            txt = sh.text_frame.text
            print(f'[{sh_i}] {kind} name={name!r} {pos}')
            print(repr(txt))
        if getattr(sh, 'has_table', False) and sh.has_table:
            tbl = sh.table
            print(f'[{sh_i}] TABLE name={name!r} {pos} rows={len(tbl.rows)} cols={len(tbl.columns)}')
            for r_i, row in enumerate(tbl.rows):
                cells = []
                for c in row.cells:
                    cells.append(c.text.replace('\n', '\\n'))
                print(f'  R{r_i}: ' + ' | '.join(cells))
        print('-' * 20)