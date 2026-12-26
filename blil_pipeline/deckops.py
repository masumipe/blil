# -*- coding: utf-8 -*-
"""Deck operations: dump, section map, defect scan, content fixes.

Replaces the legacy scripts:
  dump_all_slides.py, _dump_full.py, _dump_s6_21.py, _dump_s22_36.py,
  _section_map.py, _check_defects.py  and the one-off header/wording patches.
"""
from . import config
from .pptxlib import (backup, clone_page_box, dump_slide, find_page_box,
                      load_deck, norm_para, renumber_page_boxes,
                      replace_in_slide, set_first_line, slide_summary,
                      slide_texts, strip_numeric_paragraphs)

MIDDLE_DOT = "\u00b7"
EM_DASH = "\u2014"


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
    text = "\n".join(lines)
    if out:
        with open(out, "w", encoding="utf-8") as fh:
            fh.write(text + "\n")
    return lines


# ------------------------------------------------------------- section map

def section_map(path=config.DECK):
    prs = load_deck(path)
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

def scan_defects(path=config.DECK):
    """Return a list of (slide_idx, defect_description) tuples."""
    prs = load_deck(path)
    defects = []
    n = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        # 1. duplicated / near-duplicated lines inside any text frame
        for sh, t in slide_texts(slide):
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
        boxes = [sh for sh, t in slide_texts(slide)
                 if t.isdigit() and len(t) <= 2]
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
            headers = [t for _, t in slide_texts(slide)]
            if not any("SECTION" in t.upper() for t in headers):
                defects.append((idx, "missing SECTION header"))
        # 4. superseded borrower-count wording
        for _, t in slide_texts(slide):
            for old, _new in config.WORDING_FIXES:
                if old in t:
                    defects.append((idx, f"stale wording {old!r}"))
    return defects


def format_defects(defects):
    if not defects:
        return "no defects found"
    return "\n".join(f"S{i:02d}: {d}" for i, d in defects)


# ------------------------------------------------------------------- fixes

def fix_section_headers(prs, dry_run=False):
    """Add/normalize the SECTION n header on slides 12-21."""
    report = []
    slides = list(prs.slides)
    for slide_no, (_sec, header) in config.CANONICAL_HEADERS.items():
        slide = slides[slide_no - 1]
        target = None
        for sh, t in slide_texts(slide):
            if t.split("\n")[0].strip():
                target = sh
                break
        if target is None:
            report.append(f"S{slide_no}: SKIP no header shape found")
            continue
        cur = target.text_frame.text.strip()
        if cur.startswith("SECTION"):
            report.append(f"S{slide_no}: OK already sectioned "
                          f"({cur[:50]!r})")
            continue
        report.append(f"S{slide_no}: {'WOULD SET' if dry_run else 'SET'} "
                      f"{header!r} (was {cur.splitlines()[0][:50]!r})")
        if not dry_run:
            set_first_line(target, header)
    return report


def fix_s11_pagebox(prs, dry_run=False):
    """S11: title box contains '11\\n11\\n<title>'; strip the stray numbers
    and give the slide a proper page-number box cloned from S13."""
    report = []
    slides = list(prs.slides)
    s11, s13 = slides[10], slides[12]

    title_shape = None
    for sh, t in slide_texts(s11):
        if t.startswith("11\n11\n") or "\n11\n" in t:
            title_shape = sh
            break
    if title_shape is None:
        report.append("S11: OK no duplicated page number in title")
    else:
        kept = [l for l in title_shape.text_frame.text.split("\n")
                if l.strip() and not l.strip().isdigit()]
        report.append(f"S11: {'WOULD STRIP' if dry_run else 'STRIPPED'} "
                      f"stray page-number paragraphs; title kept "
                      f"{kept[0][:50]!r}")
        if not dry_run:
            strip_numeric_paragraphs(title_shape.text_frame)

    if find_page_box(s11) is None:
        report.append(f"S11: {'WOULD ADD' if dry_run else 'ADDED'} page box "
                      f"(cloned from S13)")
        if not dry_run:
            clone_page_box(s13, s11, "11")
    else:
        report.append("S11: OK page box present")
    return report


def fix_s35_duplicate(prs, dry_run=False):
    """S35 item-01 box repeats its body as a second paragraph; drop the dup."""
    report = []
    slides = list(prs.slides)
    s35 = slides[34]
    for sh, t in slide_texts(s35):
        if t.startswith("01"):
            paras = [p for p in sh.text_frame.paragraphs if p.text.strip()]
            # the repeat ends '...pipeline.' while the kept paragraph has
            # '...pipeline; track ...', so compare punctuation-normalised
            p1n = norm_para(paras[1].text) if len(paras) >= 2 else ""
            if p1n and len(p1n) >= 30 and p1n in norm_para(paras[0].text):
                report.append(f"S35: {'WOULD DROP' if dry_run else 'DROPPED'} "
                              f"duplicate paragraph in {sh.name!r}: "
                              f"{paras[1].text[:50]!r}")
                if not dry_run:
                    # exact-dup helper won't match ('.' vs ';'), so remove
                    # the identified paragraph directly
                    paras[1]._p.getparent().remove(paras[1]._p)
            else:
                report.append("S35: OK no duplicate paragraph in item 01")
            break
    return report


def fix_wording(prs, dry_run=False):
    """Apply the borrower-count wording fixes deck-wide."""
    report = []
    for old, new in config.WORDING_FIXES:
        total = 0
        for idx, slide in enumerate(prs.slides, start=1):
            n = 0 if dry_run else replace_in_slide(slide, old, new)
            if dry_run:
                # count occurrences without editing (incl. table cells)
                from .pptxlib import _iter_table_cells, _iter_text_shapes
                for sh in _iter_text_shapes(slide.shapes):
                    n += sh.text_frame.text.count(old)
                for cell in _iter_table_cells(slide.shapes):
                    n += cell.text_frame.text.count(old)
            if n:
                report.append(f"S{idx:02d}: "
                              f"{'WOULD FIX' if dry_run else 'FIXED'} "
                              f"{n}x {old!r} -> {new!r}")
                total += n
        if not total:
            report.append(f"OK: {old!r} not present (already clean)")
    return report


def apply_fixes(path=config.DECK, dry_run=False):
    """Run every content fix in order. Returns (report_lines, backup_path)."""
    prs = load_deck(path)
    report = []
    report += ["--- section headers (S12-S21) ---"]
    report += fix_section_headers(prs, dry_run)
    report += ["--- S11 page box ---"]
    report += fix_s11_pagebox(prs, dry_run)
    report += ["--- S35 duplicate paragraph ---"]
    report += fix_s35_duplicate(prs, dry_run)
    report += ["--- borrower-count wording ---"]
    report += fix_wording(prs, dry_run)
    report += ["--- page-number renumber sanity ---"]
    if not dry_run:
        changes = renumber_page_boxes(prs)
        report.append(f"page boxes renumbered: {changes or 'none needed'}")
        bak = backup(path, tag="pre-pipeline-fixes")
        prs.save(path)
        report.append(f"saved {path} (backup: {bak.name})")
        return report, bak
    report.append("dry run: nothing saved")
    return report, None