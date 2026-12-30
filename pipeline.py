# -*- coding: utf-8 -*-
"""Single CLI entry point for the BLIL budget pack pipeline.

Usage:
  py pipeline.py <command> [options]

Commands:
  regenerate  import Input_Files into SQLite (blil.db), rebuild DOCX,
              PPTX, the workbook, the analysis note and README.MD from
              the SQLite drivers, then run the verifier
              (--set path=value repeatable, --skip-verify)
  verify      cross-file verification; exits 1 on any failure
  dump        full text/table dump of the deck        (--out, --slides A-B)
  sections    section map: slide, table count, SECTION label, title
  defects     defect scan (duplicate paragraphs, page boxes, section labels,
              stale borrower-count wording)
  budget      budget implementation monitor (list / add / actual / suggest)
  recovery    recovery action plan monitor (list / add / action / suggest)
  tasks       task scheduler (list / add / remind)
  case-status case status database (import / list / show)

All commands print UTF-8; on a cp1252 console prefer
  py -X utf8 pipeline.py ...  or redirect to a file (--out / > file).
"""
import argparse
import shutil
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from blil_pipeline import config, deckops
from blil_pipeline import write_lines
from blil_pipeline.pptxlib import setup_utf8
from blil_pipeline import budget_monitor, recovery_monitor, task_scheduler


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


# ════════════════════════════════════════════════════════════════════════════
# Monitoring commands (in-memory stores; pure functions from the monitor modules)
# ═════════════════════════════════════════════════════════════════════════════

_BUDGETS: list[dict] = []
_PLANS: list[dict] = []
_ACTIONS: list[dict] = []
_TASKS: list[dict] = []


def cmd_budget(args):
    if args.action == "list":
        details = budget_monitor.all_budgets_with_variance(_BUDGETS)
        lines = ["Budget implementation monitor"]
        if not details:
            lines.append("  (no budgets defined)")
        for d in details:
            lines.append(
                f"  #{d['id']} {d['name']} ({d['period']}, {d['category']}): "
                f"allocated={d['allocated']:.2f} actual={d['actual']:.2f} "
                f"variance={d['variance_abs']:+.2f} ({d['variance_pct']:+.1f}%) "
                f"[{d['status']}]"
            )
        s = budget_monitor.portfolio_summary(_BUDGETS)
        lines.append("")
        lines.append(f"Portfolio: {s['budget_count']} budget(s), "
                     f"allocated={s['total_allocated']:.2f}, actual={s['total_actual']:.2f}, "
                     f"variance={s['total_variance_abs']:+.2f} ({s['total_variance_pct']:+.1f}%), "
                     f"status={s['status']}")
        lines.append(f"Suggestion: {budget_monitor.portfolio_suggestion(_BUDGETS)}")
        print("\n".join(lines))

    elif args.action == "add":
        b = budget_monitor.create_budget(
            _BUDGETS, args.name, args.period, args.category,
            float(args.allocated), float(args.actual or 0),
        )
        print(f"Created budget #{b['id']}: {b['name']}")

    elif args.action == "actual":
        b = budget_monitor.set_actual(_BUDGETS, int(args.id), float(args.actual))
        if b:
            print(f"Set actual for budget #{args.id} to {args.actual}")
        else:
            print(f"Budget #{args.id} not found")

    elif args.action == "suggest":
        print(budget_monitor.portfolio_suggestion(_BUDGETS))


def cmd_recovery(args):
    if args.action == "list":
        details = recovery_monitor.all_plans_with_summary(_PLANS, _ACTIONS)
        lines = ["Recovery action plan monitor"]
        if not details:
            lines.append("  (no recovery plans defined)")
        for d in details:
            lines.append(
                f"  #{d['id']} {d['name']}: progress={d['progress']:.1f}% "
                f"({d['completed']}/{d['total_actions']} actions) "
                f"status={d['status']} "
                f"[overdue={d['overdue']} blocked={d['blocked']}]"
            )
        s = recovery_monitor.recovery_portfolio_summary(_PLANS, _ACTIONS)
        lines.append("")
        lines.append(f"Portfolio: {s['plan_count']} plan(s), "
                     f"{s['completed_actions']}/{s['total_actions']} actions, "
                     f"progress={s['overall_progress']:.1f}%, status={s['status']}")
        lines.append(f"Suggestion: {recovery_monitor.recovery_portfolio_suggestion(_PLANS, _ACTIONS)}")
        print("\n".join(lines))

    elif args.action == "add":
        p = recovery_monitor.create_recovery_plan(
            _PLANS, args.name, args.description or "", args.target_date,
        )
        print(f"Created recovery plan #{p['id']}: {p['name']}")

    elif args.action == "action":
        a = recovery_monitor.create_recovery_action(
            _ACTIONS, int(args.plan_id), args.description,
            args.owner or "", args.due_date, float(args.progress or 0), args.status,
        )
        print(f"Created action #{a['id']} for plan #{args.plan_id}: {a['description']}")

    elif args.action == "suggest":
        print(recovery_monitor.recovery_portfolio_suggestion(_PLANS, _ACTIONS))


def cmd_tasks(args):
    if args.action == "list":
        lines = ["Task scheduler"]
        pend = task_scheduler.pending_tasks(_TASKS)
        if not pend:
            lines.append("  (no pending tasks)")
        for t in pend:
            due = f"{t.get('due_date','?')} {t.get('due_time','')}".strip()
            mins = ", ".join(str(m) for m in t.get("reminders_minutes_before", [])) or "none"
            lines.append(
                f"  #{t['id']} {t['title']} [{t['priority']}] due={due} "
                f"reminders={mins} status={t['status']}"
            )
        print("\n".join(lines))

    elif args.action == "add":
        mins = []
        if args.minutes:
            mins = [int(m) for m in args.minutes.split(",")]
        t = task_scheduler.create_task(
            _TASKS, args.title, args.description or "",
            args.due_date, args.due_time, args.priority, mins,
        )
        print(f"Created task #{t['id']}: {t['title']}")

    elif args.action == "remind":
        ok = False
        for t in _TASKS:
            if t["id"] == int(args.id):
                mins = t.setdefault("reminders_minutes_before", [])
                if int(args.minutes) not in mins:
                    mins.append(int(args.minutes))
                    mins.sort()
                ok = True
                break
        print(f"Reminder added for task #{args.id}" if ok else f"Task #{args.id} not found")


def cmd_verify(args):
    from blil_pipeline import verifier
    import blil_db
    drv = blil_db.load_drivers_from_db(blil_db.DEFAULT_DB)
    res = verifier.verify(verbose=True, drivers=drv)
    if not res["ok"]:
        sys.exit(1)


def cmd_case_status(args):
    import blil_db

    action = getattr(args, "action", "list")
    if action == "import":
        path = args.path
        sheet = args.sheet or blil_db.CASE_STATUS_DEFAULT_SHEET
        res = blil_db.import_case_status_xlsb(path, sheet=sheet)
        print(f"case status imported from {Path(path).name if path else blil_db.CASE_STATUS_DEFAULT_FILE} "
              f"(sheet: {sheet})")
        print(f"  accounts updated: {res['accounts']}")
        print(f"  case rows stored: {res['cases']}")
        print("  accounts not in the file were left unchanged")
        return

    if action == "show":
        rows = blil_db.case_status_rows(account_number=args.account)
        if not rows:
            print(f"no case status rows for account {args.account}")
            return
        for r in rows:
            print(f"[{r['source_file']} / {r['source_sheet']}] account {r['account_number']}")
            print(f"  client:      {r['client_name'] or '-'}")
            print(f"  case:        {r['case_no'] or '-'}  (filed {r['filing_year'] or '-'})")
            print(f"  court:       {r['court_name'] or '-'}")
            print(f"  amount:      {r['case_amount'] if r['case_amount'] is not None else '-'}")
            print(f"  law firm:    {r['law_firm'] or '-'}")
            print(f"  next date:   {r['next_date'] or '-'}")
            print(f"  status:      {r['status'] or '-'}")
            print(f"  imported:    {r['imported_at']}")
        return

    # list
    import sqlite3
    con = sqlite3.connect(blil_db.DEFAULT_DB)
    try:
        rows = con.execute(
            "SELECT account_number, COUNT(*), "
            "       SUM(CASE WHEN status IS NOT NULL AND status <> '' THEN 1 ELSE 0 END), "
            "       MIN(imported_at) "
            "FROM case_status GROUP BY account_number ORDER BY account_number"
        ).fetchall()
    finally:
        con.close()
    if not rows:
        print("case_status table is empty — run: pipeline.py case-status import")
        return
    print(f"{'ACCOUNT':<20} {'CASES':>6} {'WITH STATUS':>12}  IMPORTED")
    for acct, n, with_status, imported in rows:
        print(f"{acct:<20} {n:>6} {with_status:>12}  {imported}")
    print(f"\n{len(rows)} accounts, {sum(r[1] for r in rows)} case rows")


def _backup_outputs():
    """Copy the current Board outputs and drivers into backups/<timestamp>/."""
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = config.BACKUP_DIR / stamp
    files = [config.PLAN, config.DECK, config.WORKBOOK_MAIN,
             config.ANALYSIS, config.README, config.DRIVERS]
    saved = []
    for src in files:
        if Path(src).exists():
            dest.mkdir(parents=True, exist_ok=True)
            shutil.copy2(str(src), str(dest / Path(src).name))
            saved.append(Path(src).name)
    return dest, saved


def cmd_regenerate(args):
    from blil_pipeline import analysisdoc, docxbuild, facts
    from blil_pipeline import pptxbuild, readmedoc, verifier, xlsxbuild
    import blil_db

    backup_dir, saved = _backup_outputs()
    if saved:
        print(f"backup: {backup_dir} ({len(saved)} files)")

    # Step 1: import input files (DEPOSIT.xls, etc.) into SQL — inputs come from
    # Input_Files/ and are updated periodically; calculations are SQL-driven.
    imp = blil_db.import_input_files(blil_db.DEFAULT_DB)
    for table, count in imp.items():
        print(f"imported {table}: {count} rows")

    # Step 2: load drivers from SQL (not from blil_drivers.json). All model
    # inputs now come from the database.
    drv = blil_db.load_drivers_from_db(blil_db.DEFAULT_DB)
    if args.set:
        from blil_pipeline import drivers as drv_mod
        drv = drv_mod.apply_overrides(drv, args.set)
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
    print("building developer README ...")
    p = readmedoc.write(m, a, config.README)
    print(f"  {p}")

    if not args.skip_verify:
        print("\nverifying ...")
        res = verifier.verify(drivers=drv, verbose=True)
        if not res["ok"]:
            sys.exit(1)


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

    p = sub.add_parser("regenerate",
                       help="rebuild DOCX, PPTX, the workbook and analysis note")
    p.add_argument("--set", action="append", default=[], metavar="PATH=VALUE",
                   help="driver override, e.g. disbursement.total=800,1500,1700,2000,2300 "
                        "(persisted to blil_drivers.json)")
    p.add_argument("--skip-verify", action="store_true",
                   help="build only; do not run the verifier")
    p.set_defaults(fn=cmd_regenerate)

    p = sub.add_parser("verify", help="cross-file verification")
    p.set_defaults(fn=cmd_verify)

    p = sub.add_parser("dump", help="full deck text/table dump")
    add_out(p)
    p.add_argument("--slides", help="slide range, e.g. 12-21")
    p.set_defaults(fn=cmd_dump)

    p = sub.add_parser("sections", help="section map")
    p.set_defaults(fn=cmd_sections)

    p = sub.add_parser("defects", help="defect scan")
    p.set_defaults(fn=cmd_defects)

    # ══════════════════════════════════════════════════════════════════════════
    # Monitoring subcommands
    # ═══════════════════════════════════════════════════════════════════════════

    p = sub.add_parser("budget", help="budget implementation monitor")
    bsub = p.add_subparsers(dest="action", required=True)
    b = bsub.add_parser("list", help="list all budgets with variance")
    b.set_defaults(fn=cmd_budget)
    b = bsub.add_parser("add", help="add a budget")
    b.add_argument("name"); b.add_argument("period"); b.add_argument("category")
    b.add_argument("allocated"); b.add_argument("actual", nargs="?", default=0)
    b.set_defaults(fn=cmd_budget)
    b = bsub.add_parser("actual", help="set actual spend for a budget")
    b.add_argument("id"); b.add_argument("actual")
    b.set_defaults(fn=cmd_budget)
    b = bsub.add_parser("suggest", help="portfolio improvement suggestion")
    b.set_defaults(fn=cmd_budget)

    p = sub.add_parser("recovery", help="recovery action plan monitor")
    rsub = p.add_subparsers(dest="action", required=True)
    r = rsub.add_parser("list", help="list all plans with progress")
    r.set_defaults(fn=cmd_recovery)
    r = rsub.add_parser("add", help="add a recovery plan")
    r.add_argument("name"); r.add_argument("description", nargs="?", default="")
    r.add_argument("target_date", nargs="?", default=None)
    r.set_defaults(fn=cmd_recovery)
    r = rsub.add_parser("action", help="add a recovery action to a plan")
    r.add_argument("plan_id"); r.add_argument("description")
    r.add_argument("owner", nargs="?", default=""); r.add_argument("due_date", nargs="?", default=None)
    r.add_argument("progress", nargs="?", default=0); r.add_argument("status", nargs="?", default="pending")
    r.set_defaults(fn=cmd_recovery)
    r = rsub.add_parser("suggest", help="portfolio improvement suggestion")
    r.set_defaults(fn=cmd_recovery)

    p = sub.add_parser("tasks", help="task scheduler")
    tsub = p.add_subparsers(dest="action", required=True)
    t = tsub.add_parser("list", help="list pending tasks")
    t.set_defaults(fn=cmd_tasks)
    t = tsub.add_parser("add", help="add a task")
    t.add_argument("title"); t.add_argument("description", nargs="?", default="")
    t.add_argument("due_date", nargs="?", default=None); t.add_argument("due_time", nargs="?", default=None)
    t.add_argument("priority", nargs="?", default="medium")
    t.add_argument("minutes", nargs="?", default="", help="comma-separated minutes-before reminders")
    t.set_defaults(fn=cmd_tasks)
    t = tsub.add_parser("remind", help="add a reminder to a task")
    t.add_argument("id"); t.add_argument("minutes")
    t.set_defaults(fn=cmd_tasks)

    # ══════════════════════════════════════════════════════════════════════════
    # Case status subcommands
    # ══════════════════════════════════════════════════════════════════════════

    p = sub.add_parser("case-status", help="case status database (import / list / show)")
    csub = p.add_subparsers(dest="action", required=True)
    c = csub.add_parser("import", help="import a case-status .xlsb into blil.db")
    c.add_argument("path", nargs="?", default=None,
                   help="xlsb path (default: latest December 2026 case status file)")
    c.add_argument("--sheet", default=None, help="sheet name (default: Mamun Only)")
    c.set_defaults(fn=cmd_case_status)
    c = csub.add_parser("list", help="list accounts with case status")
    c.set_defaults(fn=cmd_case_status)
    c = csub.add_parser("show", help="show case rows for one account")
    c.add_argument("account")
    c.set_defaults(fn=cmd_case_status)

    args = ap.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()
