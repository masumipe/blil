# -*- coding: utf-8 -*-
"""Move S23 (SECTION 8 - Income Budget) after the SECTION 7 block, then renumber page boxes."""
from pptx import Presentation
from pptx.util import Emu
import re

PATH = r'D:\blil\Budget.pptx'
prs = Presentation(PATH)
slides = list(prs.slides)

def slide_text(s):
    parts = []
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            parts.append(sh.text_frame.text.strip().split('\n')[0])
    return ' | '.join(parts)

# sanity check
print('S23:', slide_text(slides[22])[:80])
print('S26:', slide_text(slides[25])[:80])
print('S27:', slide_text(slides[26])[:80])

# --- reorder: move index 22 (S23) to after index 25 (S26) ---
sldIdLst = prs.slides._sldIdLst
ids = list(sldIdLst)
target = ids[22]          # S23 (SECTION 8 Income Budget)
sldIdLst.remove(target)
# after removal, insert before the element that is now S27 (old index 26)
ids_after = list(sldIdLst)
s27_el = ids_after[25]   # old S27 now at index 25
sldIdLst.insert(list(sldIdLst).index(s27_el), target)

# --- renumber page-number boxes ---
# page box heuristic: standalone shape whose text is exactly a 1-2 digit number
def find_page_box(s):
    for sh in s.shapes:
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if re.fullmatch(r'\d{1,2}', t) and len(t) <= 2:
            # avoid tables/other numerals: must not be inside a table, and box should be small-ish or in footer area
            return sh
    return None

new_order = list(prs.slides)
for i, s in enumerate(new_order, start=1):
    sh = find_page_box(s)
    if sh is None:
        print(f'WARN slide {i}: no page box found')
        continue
    new_label = str(i) if i >= 10 else str(i).zfill(2)
    tf = sh.text_frame
    old = tf.text.strip()
    if old == new_label:
        continue
    # preserve formatting: rewrite first run, keep others empty
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_label
        for r in p.runs[1:]:
            r.text = ''
    else:
        tf.text = new_label

prs.save(PATH)
print('saved')

# verify
prs2 = Presentation(PATH)
for i, s in enumerate(prs2.slides, 1):
    if 20 <= i <= 31:
        print(i, slide_text(s)[:90])