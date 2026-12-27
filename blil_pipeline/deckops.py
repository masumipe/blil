# -*- coding: utf-8 -*-
"""Deck diagnostics: dump, section map and defect scan."""
from . import config
from .pptxlib import (PAGE_BOX_RE, dump_slide, load_deck, norm_para,
                      slide_summary, slide_texts)


# ------------------------------------------------------------------- dump

def dump_deck(path=config.DECK, out=None, slide_range=None):
    """Full text/table dump of the deck. Returns the list of lines."""
    prs = load_deck(path)
    lines = [f"total slides: {len(prs.slides)}  "
             f"size: {prs.slide_width}x{prs.slide_height}"]
    lo, hi = slide_range if slide_range else (1, len(prs.slides))
    for i, slide in enumerate(prs.slides, start=1):
        if lo <= i <= hi:
            dump_slide(slide, i, lines)
    if out:
        from . import write_lines
        write_lines(lines, out)
    return lines


# ------------------------------------------------------------- section map

def section_map(path=config.DECK, prs=None):
    """(slide_idx, n_tables, section_label, title) per slide."""
    prs = prs if prs is not None else load_deck(path)
    rows = []
    for idx, slide in enumerate(prs.slides, start=1):
        sec, title, ntab = slide_summary(slide)
        rows.append((idx, ntab, sec, title))
    return rows


def format_section_map(rows):
    out = []
    for idx, ntab, sec, title in rows:
        out.append(f"S{idx:02d} | tab={ntab} | SEC: {sec[:55]:55} | "
                   f"TITLE: {title}")
    return "\n".join(out)


# ---------------------------------------------------------- defect scanning

def scan_defects(path=config.DECK, prs=None):
    """Return a list of (slide_idx, defect_description) tuples.

    One pass over each slide's shapes; pass a pre-loaded ``prs`` to scan
    several views (defects + section map) without re-parsing the deck.
    """
    prs = prs if prs is not None else load_deck(path)
    defects = []
    n = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        shapes = list(slide_texts(slide))
        # 1. duplicated / near-duplicated lines inside any text frame
        for sh, _ in shapes:
            paras = [p.text.strip() for p in sh.text_frame.paragraphs
                     if p.text.strip()]
            seen = set()
            for p in paras:
                if p in seen:
                    defects.append((idx, f"duplicated paragraph in "
                                         f"{sh.name!r}: {p[:60]!r}"))
                    break
                seen.add(p)
            # near-duplicate: a later paragraph fully contained in the
            # first (punctuation-normalised), e.g. S35 item 01's repeat
            if paras:
                first_n = norm_para(paras[0])
                for p in paras[1:]:
                    pn = norm_para(p)
                    if len(pn) >= 30 and pn in first_n:
                        defects.append((idx, f"near-duplicate paragraph "
                                             f"in {sh.name!r}: {p[:60]!r}"))
                        break
        # 2. page-number box: exactly one on content slides (2..n-1)
        boxes = [sh for sh, t in shapes if PAGE_BOX_RE.match(t)]
        if 2 <= idx <= n - 1:
            if len(boxes) == 0:
                defects.append((idx, "no page-number box"))
            elif len(boxes) > 1:
                defects.append((idx, f"{len(boxes)} page-number boxes"))
            else:
                cur = boxes[0].text_frame.text.strip()
                # numeric compare: zero-padded labels ('02') are acceptable
                if not (cur.isdigit() and int(cur) == idx):
                    defects.append((idx, f"page box says {cur!r}, "
                                         f"expected {idx!r}"))
        # 3. sectioned slides (7..n-1) must carry a SECTION label
        if 7 <= idx <= n - 1:
            if not any("SECTION" in t.upper() for _, t in shapes):
                defects.append((idx, "missing SECTION header"))
        # 4. superseded borrower-count wording
        for _, t in shapes:
            for old in config.STALE_WORDING:
                if old in t:
                    defects.append((idx, f"stale wording {old!r}"))
    return defects


def format_defects(defects):
    if not defects:
        return "no defects found"
    return "\n".join(f"S{i:02d}: {d}" for i, d in defects)
