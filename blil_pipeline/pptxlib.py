# -*- coding: utf-8 -*-
"""Shared python-pptx helpers: UTF-8 setup, load and text extraction."""
import io
import re
import sys

from pptx import Presentation

PAGE_BOX_RE = re.compile(r"^\d{1,2}$")


def norm_para(t):
    """Normalise a paragraph for near-duplicate comparison.

    Strips trailing sentence punctuation and whitespace so that a repeat
    ending '...pipeline.' still matches the same text inside '...pipeline;'.
    """
    return re.sub(r"[\s.;:!?]+$", "", t.strip())


def setup_utf8():
    """Wrap stdout/stderr in UTF-8 so dumps never hit cp1252 errors."""
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name)
        enc = (getattr(stream, "encoding", "") or "").lower()
        if enc not in ("utf-8", "utf8"):
            setattr(sys, name,
                    io.TextIOWrapper(stream.buffer, encoding="utf-8",
                                     errors="replace"))


def load_deck(path):
    return Presentation(str(path))


def _is_table(sh):
    """True for a shape wrapping a table."""
    return getattr(sh, "has_table", False) and sh.has_table


def slide_texts(slide):
    """Yield (shape, text) for every shape with a non-empty text frame."""
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                yield sh, t


def slide_summary(slide):
    """(section_label, title, n_tables) for the section-map view."""
    texts = [t for _, t in slide_texts(slide)]
    sec = ""
    for t in texts:
        if "SECTION" in t.upper():
            sec = t.split("\n")[0]
            break
    title = texts[0].split("\n")[0][:70] if texts else ""
    ntab = sum(1 for sh in slide.shapes if _is_table(sh))
    return sec, title, ntab


def dump_slide(slide, idx, out):
    """Append a full text/table dump of one slide to ``out`` (list of lines)."""
    out.append(f"\n========== SLIDE {idx} ==========")
    for sh in slide.shapes:
        if _is_table(sh):
            tbl = sh.table
            out.append(f"[TABLE {len(tbl.rows)}x{len(tbl.columns)}]")
            for r in tbl.rows:
                out.append("  | " + " | ".join(
                    c.text.replace("\n", " / ")[:120] for c in r.cells))
        elif sh.has_text_frame:
            txt = sh.text_frame.text.strip()
            if txt:
                out.append(f"[TEXT] {txt}")
    try:
        if slide.has_notes_slide:
            nt = slide.notes_slide.notes_text_frame.text.strip()
            if nt:
                out.append(f"[NOTES] {nt}")
    except Exception:
        pass
