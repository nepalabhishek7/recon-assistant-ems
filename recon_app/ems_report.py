"""Exception_Report_<date>.xlsx: the daily view of the exception ledger.

Sheets: Dashboard (per account), Open Exceptions, Resolved (on the report
date), Aging (buckets per account) and Run History. Styled to match
Reconciliation_Summary.xlsx (same palette and helpers).
"""
from __future__ import annotations

import json
import os
from collections import defaultdict
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Font

from .ems import RESOLUTION_LABELS
from .exceptions import AMOUNT_MISMATCH, KIND_LABELS
from .summary import (ALIGN_CENTER, ALIGN_RIGHT, FILL_HEADER, FILL_OK, FILL_TOTAL, FILL_WHITE, FONT_HEADER,
                      FONT_TOTAL, auto_width, make_fill, write_cell, write_section, write_title_row)

FILL_ESCALATED = make_fill("FFF2CC")
FILL_CRITICAL = make_fill("FCE4D6")
FILL_HOLD = make_fill("EBF3FB")
FILL_ALT = make_fill("F2F7FC")
MONEY = "#,##0.00"


def _row_fill(r, i):
    if r["state"] == "HOLD":
        return FILL_HOLD
    if r["tier"] == "CRITICAL":
        return FILL_CRITICAL
    if r["tier"] == "ESCALATED":
        return FILL_ESCALATED
    return FILL_ALT if i % 2 else FILL_WHITE


def _value_at_risk(r) -> float:
    if r["kind"] == AMOUNT_MISMATCH:
        return abs(r["difference"] or 0.0)
    return abs(r["amount"] or 0.0)


def _table(ws, row, headers, records, fill_for=None, money=()):
    for c, h in enumerate(headers, 1):
        write_cell(ws, row, c, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
    row += 1
    for i, rec in enumerate(records):
        fill = fill_for(i) if fill_for else (FILL_ALT if i % 2 else FILL_WHITE)
        for c, value in enumerate(rec, 1):
            cell = write_cell(ws, row, c, value, fill=fill,
                              align=ALIGN_RIGHT if isinstance(value, (int, float)) else None)
            if c - 1 in money and isinstance(value, (int, float)):
                cell.number_format = MONEY
        row += 1
    return row


def _dashboard(wb, ledger, run_date):
    ws = wb.create_sheet("Dashboard")
    headers = ["Account", "New today", "Resolved today", "Open", "Escalated", "Critical", "On hold",
               "Value at risk", "Oldest (days)"]
    write_title_row(ws, 1, f"Exception Management Dashboard — {run_date}", len(headers))
    t = ledger.totals()
    write_cell(ws, 2, 1, f"Open {t['open']:,}  ·  escalated {t['escalated']:,}  ·  critical {t['critical']:,}  ·  "
                         f"on hold {t['hold']:,}  ·  value at risk {t['open_amount']:,.2f}  ·  "
                         f"tiers: escalated from day {ledger.escalate_days}, critical from day {ledger.critical_days}",
               font=Font(italic=True, size=9, color="555555"), border=False)

    acc = defaultdict(lambda: {"new": 0, "resolved": 0, "open": 0, "ESCALATED": 0, "CRITICAL": 0, "hold": 0,
                               "amt": 0.0, "oldest": 0})
    for r in ledger.query():
        a = acc[r["account"]]
        if r["first_seen"] == run_date and not (r["state"] == "RESOLVED" and r["resolved_on"] == run_date
                                                 and r["resolution"] == "AUTO_MATCHED" and r["first_seen"] == r["resolved_on"]):
            a["new"] += 1
        if r["state"] == "RESOLVED":
            if r["resolved_on"] == run_date:
                a["resolved"] += 1
            continue
        a["open"] += 1
        a["amt"] += _value_at_risk(r)
        a["oldest"] = max(a["oldest"], r["age_days"] or 0)
        if r["state"] == "HOLD":
            a["hold"] += 1
        elif r["tier"] in ("ESCALATED", "CRITICAL"):
            a[r["tier"]] += 1

    records, totals = [], [0, 0, 0, 0, 0, 0, 0.0, 0]
    for name in sorted(acc):
        a = acc[name]
        rec = [a["new"], a["resolved"], a["open"], a["ESCALATED"], a["CRITICAL"], a["hold"], round(a["amt"], 2), a["oldest"]]
        records.append([name] + rec)
        totals = [x + y for x, y in zip(totals[:7], rec[:7])] + [max(totals[7], rec[7])]
    fills = [FILL_CRITICAL if r[5] else FILL_ESCALATED if r[4] else FILL_WHITE for r in records]
    row = _table(ws, 4, headers, records, fill_for=lambda i: fills[i], money=(7,))
    write_cell(ws, row, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL)
    for c, v in enumerate(totals, 2):
        cell = write_cell(ws, row, c, round(v, 2) if c == 8 else v, font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
        if c == 8:
            cell.number_format = MONEY
    if not records:
        write_cell(ws, 5, 1, "No exceptions recorded yet.", border=False)

    # by type
    row += 2
    kinds = defaultdict(lambda: [0, 0.0])
    for r in ledger.query(state="ACTIVE"):
        kinds[r["kind"]][0] += 1
        kinds[r["kind"]][1] += _value_at_risk(r)
    write_section(ws, row, "Open exceptions by type", 3)
    _table(ws, row + 1, ["Type", "Open", "Value at risk"],
           [[KIND_LABELS.get(k, k), v[0], round(v[1], 2)] for k, v in sorted(kinds.items())], money=(2,))
    auto_width(ws, 14, 34)
    ws.freeze_panes = "A5"


_OPEN_COLS = ["ID", "Account", "Type", "Reference", "Our amount", "Their amount", "Difference", "Our status",
              "Their status", "Txn date", "First seen", "Last seen", "Seen", "Age (days)", "Tier", "State", "Owner", "Note"]


def _open_sheet(wb, ledger):
    ws = wb.create_sheet("Open Exceptions")
    write_title_row(ws, 1, "Open exceptions (incl. on hold), oldest first", len(_OPEN_COLS))
    rows = ledger.query(state="ACTIVE")
    recs = [[r["id"], r["account"], KIND_LABELS.get(r["kind"], r["kind"]), r["raw_ref"] or r["ref"],
             r["amount"] if r["side"] != "theirs" else None,
             r["their_amount"] if r["side"] == "both" else (r["amount"] if r["side"] == "theirs" else None),
             r["difference"], r["our_status"] or "", r["their_status"] or "", r["txn_date"] or "", r["first_seen"],
             r["last_seen"], r["times_seen"], r["age_days"], (r["tier"] or "").title(),
             "On hold" if r["state"] == "HOLD" else "Open", r["owner"] or "", r["note"] or ""] for r in rows]
    if not recs:
        write_cell(ws, 3, 1, "No open exceptions.", border=False)
        return
    _table(ws, 3, _OPEN_COLS, recs, fill_for=lambda i: _row_fill(rows[i], i), money=(4, 5, 6))
    auto_width(ws, 10, 40)
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:{chr(64 + len(_OPEN_COLS))}{3 + len(recs)}"


def _resolved_sheet(wb, ledger, run_date):
    ws = wb.create_sheet("Resolved")
    cols = ["ID", "Account", "Type", "Reference", "Amount", "Txn date", "First seen", "Resolved on", "Days open",
            "Resolution", "By", "Note"]
    write_title_row(ws, 1, f"Exceptions resolved on {run_date}", len(cols))
    rows = [r for r in ledger.query(state="RESOLVED") if r["resolved_on"] == run_date]
    recs = []
    for r in rows:
        try:
            days = (date.fromisoformat(r["resolved_on"]) - date.fromisoformat(r["first_seen"])).days
        except (TypeError, ValueError):
            days = None
        amount = r["difference"] if r["kind"] == AMOUNT_MISMATCH else r["amount"]
        recs.append([r["id"], r["account"], KIND_LABELS.get(r["kind"], r["kind"]), r["raw_ref"] or r["ref"], amount,
                     r["txn_date"] or "", r["first_seen"], r["resolved_on"], days,
                     RESOLUTION_LABELS.get(r["resolution"], r["resolution"] or ""), r["resolved_by"] or "", r["note"] or ""])
    if not recs:
        write_cell(ws, 3, 1, "Nothing was resolved on this date.", border=False)
        return
    _table(ws, 3, cols, recs, fill_for=lambda i: FILL_OK, money=(4,))
    auto_width(ws, 10, 40)
    ws.freeze_panes = "B4"


def _aging_sheet(wb, ledger):
    ws = wb.create_sheet("Aging")
    e, c = ledger.escalate_days, ledger.critical_days
    buckets = [f"0–{e - 1} days", f"{e}–{c - 1} days", f"{c}+ days"]
    headers = ["Account"] + buckets + ["Total", "Value at risk"]
    write_title_row(ws, 1, "Aging of open exceptions", len(headers))
    acc = defaultdict(lambda: [0, 0, 0, 0.0])
    for r in ledger.query(state="ACTIVE"):
        age = r["age_days"] or 0
        b = 2 if age >= c else 1 if age >= e else 0
        acc[r["account"]][b] += 1
        acc[r["account"]][3] += _value_at_risk(r)
    recs = [[name, *v[:3], sum(v[:3]), round(v[3], 2)] for name, v in sorted(acc.items())]
    if not recs:
        write_cell(ws, 3, 1, "No open exceptions.", border=False)
        return
    fills = [FILL_CRITICAL if r[3] else FILL_ESCALATED if r[2] else FILL_WHITE for r in recs]
    row = _table(ws, 3, headers, recs, fill_for=lambda i: fills[i], money=(5,))
    tot = [sum(r[i] for r in recs) for i in range(1, 6)]
    write_cell(ws, row, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL)
    for i, v in enumerate(tot, 2):
        cell = write_cell(ws, row, i, round(v, 2), font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
        if i == 6:
            cell.number_format = MONEY
    auto_width(ws, 12, 30)


def _runs_sheet(wb, ledger):
    ws = wb.create_sheet("Run History")
    cols = ["Run date", "When", "Accounts", "New", "Seen again", "Auto-resolved", "Open after", "Escalated",
            "Critical", "Value at risk", "Results folder"]
    write_title_row(ws, 1, "Reconciliation runs fed into the ledger (latest first)", len(cols))
    recs = []
    for r in ledger.runs():
        try:
            accounts = ", ".join(json.loads(r["accounts"] or "[]"))
        except ValueError:
            accounts = ""
        recs.append([r["run_date"], r["at"].replace("T", " "), accounts, r["new"], r["seen_again"], r["auto_resolved"],
                     r["open_after"], r["escalated"], r["critical"], r["open_amount"], os.path.basename(r["output_dir"] or "")])
    if not recs:
        write_cell(ws, 3, 1, "This is the first run.", border=False)
        return
    _table(ws, 3, cols, recs, money=(9,))
    auto_width(ws, 10, 45)


def build_report(ledger, run_date: str, path: str) -> str:
    """Write the workbook to `path` (atomically) and return the path."""
    wb = Workbook()
    wb.remove(wb.active)
    _dashboard(wb, ledger, run_date)
    _open_sheet(wb, ledger)
    _resolved_sheet(wb, ledger, run_date)
    _aging_sheet(wb, ledger)
    _runs_sheet(wb, ledger)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
    tmp = f"{path}.tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, path)
    return path

