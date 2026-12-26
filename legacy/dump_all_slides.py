from pptx import Presentation
prs = Presentation(r'D:\blil\Budget.pptx')
print('total slides:', len(prs.slides))
for i, slide in enumerate(prs.slides, start=1):
    texts = []
    tables = []
    for sh in slide.shapes:
        if sh.has_table:
            tbl = sh.table
            tbl_data = [[c.text for c in row.cells] for row in tbl.rows]
            tables.append((len(tbl.rows), len(tbl.columns), tbl_data))
        elif sh.has_text_frame:
            parts = [''.join(r.text for r in para.runs).strip()
                     for para in sh.text_frame.paragraphs
                     if ''.join(r.text for r in para.runs).strip()]
            if parts:
                texts.extend(parts)
    print(f'\n========== SLIDE {i} ==========')
    for t in texts[:8]:
        print(t[:300])
    for tr, tc, td in tables:
        print(f'[TABLE {tr}x{tc}]')
        for r in td[:6]:
            print('  || '.join(r[:6])[:250])
