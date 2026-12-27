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
  regenerate  rebuild DOCX, PPTX, both workbooks and the analysis note from
              blil_drivers.json, then run the cross-file verifier
              (--set path=value repeatable, --skip-verify)
  verify      cross-file verification; exits 1 on any failure
  build       legacy incremental content fixes to Budget.pptx (--dry-run, --out)
  legacy      move superseded one-off scripts into legacy/

All commands print UTF-8; on a cp1252 console prefer
  py -X utf8 pipeline.py ...  or redirect to a file (--out / > file).
"""
import argparse
import shutil
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from blil_pipeline import config, deckops, wbops
from blil_pipeline import write_lines
from blil_pipeline.pptxlib import load_deck, setup_utf8


def emit(lines, out=None, out_label=None):
    """Write report lines to ``out`` (or stdout); print a short status."""
    if out:
        write_lines(lines, out)
        print(f"{out_label or 'report'} -> {out} ({len(lines)} lines)")
    else:
        print("\n".join(lines))


def parse_range(spec):
    if not spec:
        return None
    lo, _, hi = spec.partition("-")
    return (int(lo), int(hi) if hi else int(lo))


def cmd_dump(args):
    emit(deckops.dump_deck(slide_range=parse_range(args.slides)),
         args.out, out_label="dump")


def cmd_sections(args):
    print(deckops.format_section_map(deckops.section_map()))


def cmd_defects(args):
    print(deckops.format_defects(deckops.scan_defects()))


def cmd_wb(args):
    lines = wbops.dump_workbook(config.WORKBOOK)
    emit(lines, args.out, out_label="wb dump")


def cmd_build(args):
    report, bak = deckops.apply_fixes(dry_run=args.dry_run)
    emit(report, args.out, out_label="build report")
    if bak:
        print(f"backup: {bak}")


def cmd_verify(args):
    from blil_pipeline import verifier
    res = verifier.verify(verbose=True)
    if not res["ok"]:
        sys.exit(1)


def _backup_outputs():
    """Copy the current Board outputs and drivers into backups/<timestamp>/."""
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = config.BACKUP_DIR / stamp
    files = [config.PLAN, config.DECK, config.WORKBOOK_MAIN, config.WORKBOOK,
             config.ANALYSIS, config.DRIVERS]
    saved = []
    for src in files:
        if Path(src).exists():
            dest.mkdir(parents=True, exist_ok=True)
            shutil.copy2(str(src), str(dest / Path(src).name))
            saved.append(Path(src).name)
    return dest, saved


def cmd_regenerate(args):
    from blil_pipeline import analysisdoc, docxbuild, drivers, facts
    from blil_pipeline import pptxbuild, verifier, xlsxbuild

    backup_dir, saved = _backup_outputs()
    if saved:
        print(f"backup: {backup_dir} ({len(saved)} files)")

    drv = drivers.load_drivers(config.DRIVERS)
    if args.set:
        drv = drivers.apply_overrides(drv, args.set)
        drivers.save_drivers(drv, config.DRIVERS)
        print("drivers updated: " + "; ".join(args.set))

    m, a = facts.context(drv)
    print("building DOCX ...")
    plan = docxbuild.build(drv, out_path=config.PLAN)
    print(f"  {plan['path']}  ({plan['paras']} paragraphs, {plan['tables']} tables)")
    print("building PPTX ...")
    deck = pptxbuild.build(drv, out_path=config.DECK)
    print(f"  {deck['path']}  ({deck['slides']} slides)")
    print("building workbooks ...")
    wbs = xlsxbuild.build(drv)
    for p in wbs["paths"]:
        print(f"  {p}  ({wbs['sheets']} sheets)")
    print("building analysis note ...")
    p = analysisdoc.write(m, a, config.ANALYSIS)
    print(f"  {p}")

    if not args.skip_verify:
        print("\nverifying ...")
        res = verifier.verify(drivers=drv, verbose=True)
        if not res["ok"]:
            sys.exit(1)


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


def add_out(parser, default=None):
    parser.add_argument("--out", default=default,
                        help="write report to file instead of stdout")
    return parser


def main(argv=None):
    setup_utf8()
    ap = argparse.ArgumentParser(prog="pipeline.py",
                                 description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("dump", help="full deck text/table dump")
    add_out(p)
    p.add_argument("--slides", help="slide range, e.g. 12-21")
    p.set_defaults(fn=cmd_dump)

    p = sub.add_parser("sections", help="section map")
    p.set_defaults(fn=cmd_sections)

    p = sub.add_parser("defects", help="defect scan")
    p.set_defaults(fn=cmd_defects)

    p = sub.add_parser("wb", help="dump consolidated workbook")
    add_out(p, default="_wb_dump_pipeline.txt")
    p.set_defaults(fn=cmd_wb)

    p = sub.add_parser("build", help="apply content fixes")
    p.add_argument("--dry-run", action="store_true",
                   help="report what would change, save nothing")
    add_out(p)
    p.set_defaults(fn=cmd_build)

    p = sub.add_parser("regenerate",
                       help="rebuild DOCX, PPTX, both workbooks and analysis note")
    p.add_argument("--set", action="append", default=[], metavar="PATH=VALUE",
                   help="driver override, e.g. disbursement.total=800,1500,1700,2000,2300 "
                        "(persisted to blil_drivers.json)")
    p.add_argument("--skip-verify", action="store_true",
                   help="build only; do not run the verifier")
    p.set_defaults(fn=cmd_regenerate)

    p = sub.add_parser("verify", help="cross-file verification")
    p.set_defaults(fn=cmd_verify)

    p = sub.add_parser("legacy", help="move superseded scripts to legacy/")
    p.set_defaults(fn=cmd_legacy)

    args = ap.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()