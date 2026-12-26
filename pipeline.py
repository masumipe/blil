# -*- coding: utf-8 -*-
"""Single CLI entry point for the BLIL budget deck pipeline.

Usage:
  py pipeline.py <command> [options]

Commands:
  dump        full text/table dump of the deck        (--out, --slides A-B)
  sections    section map: slide, table count, SECTION label, title
  defects     defect scan (dup paragraphs, page boxes, section labels,
              stale borrower-count wording)
  wb          dump the consolidated workbook          (--out)
  build       apply content fixes to Budget.pptx     (--dry-run, --out)
              - SECTION 2-6 headers on S12-S21
              - S11 stray page numbers + missing page box
              - S35 duplicated paragraph
              - borrower-count wording (ten -> nine)
              - page-box renumber sanity pass
  verify      post-build check; exits 1 if any defect remains
  legacy      move superseded one-off scripts into legacy/

All commands print UTF-8; on a cp1252 console prefer
  py -X utf8 pipeline.py ...  or redirect to a file (--out / > file).
"""
import argparse
import shutil
import sys

sys.path.insert(0, str(__import__("pathlib").Path(__file__).parent))

from blil_pipeline import config, deckops, wbops
from blil_pipeline.pptxlib import setup_utf8


def cmd_dump(args):
    lines = deckops.dump_deck(out=args.out,
                              slide_range=parse_range(args.slides))
    if not args.out:
        print("\n".join(lines))
    else:
        print(f"wrote {args.out} ({len(lines)} lines)")


def parse_range(spec):
    if not spec:
        return None
    lo, _, hi = spec.partition("-")
    return (int(lo), int(hi) if hi else int(lo))


def cmd_sections(args):
    print(deckops.format_section_map(deckops.section_map()))


def cmd_defects(args):
    print(deckops.format_defects(deckops.scan_defects()))


def cmd_wb(args):
    wbops.dump_workbook(config.WORKBOOK, out=args.out)
    print(f"wrote {args.out}" if args.out else "wrote workbook dump")


def cmd_build(args):
    report, bak = deckops.apply_fixes(dry_run=args.dry_run)
    text = "\n".join(report)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as fh:
            fh.write(text + "\n")
        print(f"report -> {args.out}")
    else:
        print(text)
    if bak:
        print(f"backup: {bak}")


def cmd_verify(args):
    defects = deckops.scan_defects()
    print(deckops.format_defects(defects))
    rows = deckops.section_map()
    missing = [i for i, _, sec, _ in rows
               if 7 <= i <= len(rows) - 1 and not sec]
    if missing:
        print(f"FAIL: slides without SECTION label: {missing}")
        sys.exit(1)
    if defects:
        sys.exit(1)
    print(f"OK: {len(rows)} slides, no defects")


def cmd_legacy(args):
    config.LEGACY_DIR.mkdir(exist_ok=True)
    moved, missing = [], []
    for name in config.LEGACY_SCRIPTS:
        src = config.ROOT / name
        if src.exists():
            shutil.move(str(src), str(config.LEGACY_DIR / name))
            moved.append(name)
        else:
            missing.append(name)
    print(f"moved {len(moved)} scripts to legacy/: "
          + ", ".join(moved))
    if missing:
        print(f"not found (already moved?): " + ", ".join(missing))


def main(argv=None):
    setup_utf8()
    ap = argparse.ArgumentParser(prog="pipeline.py",
                                 description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("dump", help="full deck text/table dump")
    p.add_argument("--out", help="write dump to file instead of stdout")
    p.add_argument("--slides", help="slide range, e.g. 12-21")
    p.set_defaults(fn=cmd_dump)

    p = sub.add_parser("sections", help="section map")
    p.set_defaults(fn=cmd_sections)

    p = sub.add_parser("defects", help="defect scan")
    p.set_defaults(fn=cmd_defects)

    p = sub.add_parser("wb", help="dump consolidated workbook")
    p.add_argument("--out", default="_wb_dump_pipeline.txt")
    p.set_defaults(fn=cmd_wb)

    p = sub.add_parser("build", help="apply content fixes")
    p.add_argument("--dry-run", action="store_true",
                   help="report what would change, save nothing")
    p.add_argument("--out", help="write report to file instead of stdout")
    p.set_defaults(fn=cmd_build)

    p = sub.add_parser("verify", help="post-build verification")
    p.set_defaults(fn=cmd_verify)

    p = sub.add_parser("legacy", help="move superseded scripts to legacy/")
    p.set_defaults(fn=cmd_legacy)

    args = ap.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()