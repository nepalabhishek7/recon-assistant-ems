"""Command line for the exception ledger.  Run ``python ems.py --help``."""
from __future__ import annotations

import argparse
import os
import sys
from datetime import date

from .ems import ACTIONS, Ledger, default_ledger_dir, sync_run
from .ems_report import build_report
from .exceptions import KIND_LABELS


def _ledger(args) -> Ledger:
    return Ledger(args.ledger or None)


def cmd_sync(args):
    if not os.path.isdir(args.folder):
        sys.exit(f"Not a folder: {args.folder}")
    stats = sync_run(args.folder, run_date=args.date, ledger_dir=args.ledger or None, progress=print)
    if not stats.accounts:
        print("No *_exceptions.json files in that folder (results from before exception tracking can't be synced).")
    print(stats.headline())
    if stats.report:
        print(f"Report: {stats.report}")


def cmd_report(args):
    run_date = args.date or date.today().isoformat()
    with _ledger(args) as ledger:
        ledger.recalculate_aging(run_date)
        ledger.conn.commit()
        out = args.out or os.path.join(str(ledger.folder), f"Exception_Report_{run_date}.xlsx")
        print(build_report(ledger, run_date, out))


def cmd_list(args):
    state = {"open": "OPEN", "hold": "HOLD", "resolved": "RESOLVED", "active": "ACTIVE", "all": None}[args.state]
    with _ledger(args) as ledger:
        ledger.recalculate_aging(date.today().isoformat())
        ledger.conn.commit()
        rows = ledger.query(state=state, account=args.account, search=args.search or "", limit=args.limit)
        print(f"{'ID':<19} {'Account':<14} {'Type':<16} {'Reference':<20} {'Amount':>12} {'Age':>4}  {'Tier':<9} State")
        for r in rows:
            amount = r["difference"] if r["kind"] == "AMOUNT_MISMATCH" else r["amount"]
            print(f"{r['id']:<19} {r['account'][:14]:<14} {KIND_LABELS.get(r['kind'], r['kind']):<16} "
                  f"{(r['raw_ref'] or r['ref'])[:20]:<20} {'' if amount is None else f'{amount:,.2f}':>12} "
                  f"{r['age_days']:>4}  {(r['tier'] or '-'):<9} {r['state']}")
        t = ledger.totals()
        print(f"\n{len(rows)} shown | open {t['open']} | critical {t['critical']} | value at risk {t['open_amount']:,.2f}")


def cmd_show(args):
    with _ledger(args) as ledger:
        r = ledger.get(args.id)
        if not r:
            sys.exit(f"{args.id} not found")
        for k, v in r.items():
            if k != "raw" and v not in (None, ""):
                print(f"{k:>13}: {v}")
        print("\nHistory:")
        for e in ledger.history(args.id):
            print(f"  {e['at'].replace('T', ' ')}  {e['actor']:<10} {e['action']:<16} {e['detail'] or ''}")


def cmd_act(args):
    with _ledger(args) as ledger:
        try:
            done, problems = ledger.act(args.ids, args.action, args.by, args.note or "", owner=args.owner)
        except ValueError as exc:
            sys.exit(str(exc))
    print(f"{done} updated")
    for p in problems:
        print(f"  ! {p}")


def cmd_import(args):
    with _ledger(args) as ledger:
        try:
            done, problems = ledger.import_updates(args.file)
        except ValueError as exc:
            sys.exit(str(exc))
    print(f"{done} update(s) applied")
    for p in problems:
        print(f"  ! {p}")


def cmd_worklist(args):
    with _ledger(args) as ledger:
        n = ledger.export_worklist(args.out)
    print(f"{n} open exception(s) written to {args.out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="ems.py", description="Exception ledger for the Reconciliation Assistant. "
                                f"Default ledger: {default_ledger_dir()}")
    p.add_argument("--ledger", help="ledger folder (default: from your settings)")
    sub = p.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("sync", help="feed a results folder into the ledger (runs automatically after every run)")
    s.add_argument("folder")
    s.add_argument("--date", help="business date YYYY-MM-DD (default: today)")
    s.set_defaults(func=cmd_sync)

    s = sub.add_parser("report", help="write Exception_Report_<date>.xlsx")
    s.add_argument("--date")
    s.add_argument("--out")
    s.set_defaults(func=cmd_report)

    s = sub.add_parser("list", help="list exceptions")
    s.add_argument("--state", choices=["open", "hold", "resolved", "active", "all"], default="active")
    s.add_argument("--account")
    s.add_argument("--search")
    s.add_argument("--limit", type=int, default=200)
    s.set_defaults(func=cmd_list)

    s = sub.add_parser("show", help="one exception with its full history")
    s.add_argument("id")
    s.set_defaults(func=cmd_show)

    s = sub.add_parser("act", help="resolve / waive / hold … one or more exceptions")
    s.add_argument("action", choices=sorted(ACTIONS))
    s.add_argument("ids", nargs="+")
    s.add_argument("--note", help="required for resolve, waive, false_positive, hold, reopen, note")
    s.add_argument("--by", help="your name for the audit trail")
    s.add_argument("--owner", help="for assign")
    s.set_defaults(func=cmd_act)

    s = sub.add_parser("import", help="apply a manual_updates.csv / filled-in worklist")
    s.add_argument("file")
    s.set_defaults(func=cmd_import)

    s = sub.add_parser("worklist", help="export open exceptions to a CSV you can fill in and import")
    s.add_argument("out")
    s.set_defaults(func=cmd_worklist)

    args = p.parse_args(argv)
    args.func(args)
