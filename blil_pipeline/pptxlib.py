# -*- coding: utf-8 -*-
"""Shared python-pptx helpers for the budget deck pipeline.

Consolidates the logic that was duplicated across the legacy _dump_*.py,
_reorder.py and _check_defects.py scripts:
  * UTF-8 stdout setup (cp1252 consoles break on \u2192 / \u2014)
  * text/table extraction
  * page-number box discovery and renumbering
  * run-preserving text replacement
  * slide reordering and backups
"""
import io
import re
import shutil
import sys
from copy import deepcopy
from datetime import datetime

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
    for stream in (sys.stdout, sys.stderr):
        if getattr(stream, "encoding", "").lower() not in ("utf-8", "utf8"):
            rewrapped = io.TextIOWrapper(stream.buffer, encoding="utf-8",
                                         errors="replace")
            if stream is sys.stdout:
                sys.stdout = rewrapped
            else:
                sys.stderr = rewrapped


def load_deck(path):
    return Presentation(str(path))


# ---------------------------------------------------------------- extraction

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
    ntab = sum(1 for sh in slide.shapes
               if getattr(sh, "has_table", False) and sh.has_table)
    return sec, title, ntab


def dump_slide(slide, idx, out):
    """Append a full text/table dump of one slide to ``out`` (list of lines)."""
    out.append(f"\n========== SLIDE {idx} ==========")
    for sh in slide.shapes:
        if getattr(sh, "has_table", False) and sh.has_table:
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


# ------------------------------------------------------------- page numbers

def find_page_box(slide):
    """The standalone 1-2 digit number box, or None.

    Heuristic (same as legacy _reorder.py): a text-frame shape whose entire
    text is a 1-2 digit number. Tables are GraphicFrames and never match.
    """
    for sh in slide.shapes:
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if PAGE_BOX_RE.match(t):
                return sh
    return None


def renumber_page_boxes(prs, first=1):
    """Set every page box to its 1-based slide number. Returns changes.

    Comparison is numeric, so an existing zero-padded label ('02') that
    already matches its slide number is left untouched; only genuinely
    wrong numbers are rewritten (as unpadded str).
    """
    changes = []
    for i, slide in enumerate(prs.slides, start=first):
        sh = find_page_box(slide)
        if sh is None:
            continue
        tf = sh.text_frame
        cur = tf.text.strip()
        if cur.isdigit() and int(cur) == i:
            continue
        label = str(i)
        p = tf.paragraphs[0]
        if p.runs:
            p.runs[0].text = label
            for r in p.runs[1:]:
                r.text = ""
        else:
            tf.text = label
        changes.append((i, label))
    return changes


def clone_page_box(src_slide, dst_slide, label):
    """Deep-copy the page box from src_slide into dst_slide with new text."""
    src = find_page_box(src_slide)
    if src is None:
        raise ValueError("source slide has no page box to clone")
    new_el = deepcopy(src._element)
    dst_slide.shapes._spTree.append(new_el)
    # locate the cloned shape (last text shape matching the old label)
    old = src.text_frame.text.strip()
    for sh in dst_slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == old \
                and sh._element is new_el:
            p = sh.text_frame.paragraphs[0]
            if p.runs:
                p.runs[0].text = label
                for r in p.runs[1:]:
                    r.text = ""
            else:
                sh.text_frame.text = label
            return sh
    raise RuntimeError("cloned page box not found after insert")


# ---------------------------------------------------------------- text edits

def set_first_line(shape, new_text):
    """Replace paragraph 0's text, preserving the first run's formatting."""
    tf = shape.text_frame
    p = tf.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        tf.text = new_text


def replace_in_frame(tf, old, new):
    """Run-aware find/replace inside one text frame. Returns replacements.

    Tries per-run replacement first (preserves all formatting); falls back to
    collapsing the paragraph into its first run when the phrase spans runs.
    """
    n = 0
    for p in tf.paragraphs:
        full = "".join(r.text for r in p.runs)
        if old not in full:
            continue
        replaced = 0
        for r in p.runs:
            if old in r.text:
                replaced += r.text.count(old)
                r.text = r.text.replace(old, new)
        if replaced:
            n += replaced
            continue
        # phrase spans runs: rewrite into first run
        p.runs[0].text = full.replace(old, new)
        for r in p.runs[1:]:
            r.text = ""
        n += full.count(old)
    return n


def _iter_text_shapes(shapes):
    """Yield every text-frame-bearing shape, recursing into groups."""
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from _iter_text_shapes(sh.shapes)
        elif sh.has_text_frame:
            yield sh


def _iter_table_cells(shapes):
    """Yield every table cell on a slide (recursing into groups)."""
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from _iter_table_cells(sh.shapes)
        elif getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell


def replace_in_slide(slide, old, new):
    """replace_in_frame across every shape and table cell of a slide.

    Returns count of replacements made.
    """
    n = 0
    for sh in _iter_text_shapes(slide.shapes):
        n += replace_in_frame(sh.text_frame, old, new)
    for cell in _iter_table_cells(slide.shapes):
        n += replace_in_frame(cell.text_frame, old, new)
    return n


def drop_duplicate_paragraphs(tf):
    """Remove paragraphs whose text duplicates an earlier paragraph.

    Returns the list of removed texts.
    """
    seen, removed = set(), []
    for p in list(tf.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        if t in seen:
            p._p.getparent().remove(p._p)
            removed.append(t)
        else:
            seen.add(t)
    return removed


def strip_numeric_paragraphs(tf):
    """Remove paragraphs whose entire text is a 1-2 digit number.

    Used to clean stray page numbers out of a title frame (S11 case);
    the remaining paragraphs keep their own formatting.
    Returns the list of removed texts.
    """
    removed = []
    for p in list(tf.paragraphs):
        if PAGE_BOX_RE.match(p.text.strip()):
            p._p.getparent().remove(p._p)
            removed.append(p.text.strip())
    return removed


# ------------------------------------------------------------- deck layout

def move_slide(prs, from_idx, to_idx):
    """Move slide (0-based) from_idx so it lands at to_idx (0-based)."""
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    el = ids[from_idx]
    sldIdLst.remove(el)
    ids_after = list(sldIdLst)
    sldIdLst.insert(ids_after.index(ids_after[to_idx]), el)


def backup(path, tag=None):
    """Copy path to <name>.bak-<tag>; skips if that backup already exists."""
    tag = tag or datetime.now().strftime("%Y%m%d-%H%M%S")
    bak = path.with_name(path.name + f".bak-{tag}")
    if not bak.exists():
        shutil.copy2(path, bak)
    return bak