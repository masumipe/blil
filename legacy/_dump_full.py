import io, sys
from pptx import Presentation

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
prs = Presentation(r"D:\blil\Budget.pptx")
out = []
out.append(f"total slides: {len(prs.slides)}  size: {prs.slide_width}x{prs.slide_height}")
for i, slide in enumerate(prs.slides, start=1):
    out.append(f"\n========== SLIDE {i} ==========")
    for sh in slide.shapes:
        if sh.shape_type == 19 or getattr(sh, "has_table", False):
            try:
                tbl = sh.table
                rows = len(tbl.rows); cols = len(tbl.columns)
                out.append(f"[TABLE {rows}x{cols}]")
                for r in tbl.rows:
                    out.append("  | " + " | ".join(c.text.replace("\n", " / ")[:120] for c in r.cells))
            except Exception as e:
                out.append(f"[TABLE ERROR {e}]")
        elif sh.has_text_frame:
            txt = sh.text_frame.text.strip()
            if txt:
                out.append(f"[TEXT {sh.shape_type}] {txt}")
    try:
        if slide.has_notes_slide:
            nt = slide.notes_slide.notes_text_frame.text.strip()
            if nt:
                out.append(f"[NOTES] {nt}")
    except Exception:
        pass
open(r"D:\blil\_dump_full.txt", "w", encoding="utf-8").write("\n".join(out))
print("written", len(out), "lines")
