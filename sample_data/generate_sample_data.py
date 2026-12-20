"""Generate fictional demo reports for the Reconciliation Assistant.

Every value here is made up. The script writes one folder per account under
sample_data/reports/, each holding an "our_report" and a "their_report" file,
and deliberately plants the kinds of problems the app is built to catch:

  * transactions that only one side recorded
  * status disagreements (we say Success, they say Failed, ...)
  * legitimately repeated reference numbers
  * reference numbers that differ only in format (leading zeros, prefixes,
    references embedded in a longer request ID)
  * rows that must be filtered out first (test transactions, other clients)
  * title rows above the real header row, in CSV and Excel files

Run it again at any time; the fixed seed makes the output identical.

    python sample_data/generate_sample_data.py
"""
from __future__ import annotations

import csv
import random
import shutil
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent / "reports"
DAY = datetime(2026, 11, 30)
rng = random.Random(42)


# ── helpers ──────────────────────────────────────────────────────────────────

def stamp() -> str:
    return (DAY + timedelta(seconds=rng.randint(0, 86_399))).strftime("%Y-%m-%d %H:%M:%S")


def amount() -> float:
    return rng.choice([50, 100, 200, 250, 500, 1000, 1500, 2000]) + rng.choice([0, 0, 0, 0.5, 0.75, 0.25])


def write_csv(path: Path, header: list, rows: list, preamble: list | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        for line in preamble or []:
            w.writerow(line)
        w.writerow(header)
        w.writerows(rows)


def write_xlsx(path: Path, header: list, rows: list, preamble: list | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    for line in preamble or []:
        ws.append(line)
    ws.append(header)
    for row in rows:
        ws.append(row)
    wb.save(path)


def base_transactions(n: int, start_ref: int):
    """Shared truth: what really happened, before each side records it."""
    txns, ref = [], start_ref
    for _ in range(n):
        ref += rng.randint(1, 3)           # unique, increasing, with gaps
        roll = rng.random()
        # Most succeed; some fail, some time out on our side.
        status = "success" if roll < 0.86 else ("failed" if roll < 0.95 else "timeout")
        txns.append({"ref": ref, "amount": amount(), "status": status, "time": stamp()})
    return txns


def plan(txns, only_ours=0.03, only_theirs=0.02, mismatch=0.03):
    """Decide which transactions appear on which side and where statuses disagree."""
    ours, theirs = [], []
    for t in txns:
        r = rng.random()
        if r < only_ours:
            ours.append(dict(t))                       # partner never recorded it
        elif r < only_ours + only_theirs:
            theirs.append(dict(t))                     # we never recorded it
        else:
            ours.append(dict(t))
            other = dict(t)
            if rng.random() < mismatch:
                other["status"] = {"success": "failed", "failed": "success", "timeout": "success"}[t["status"]]
            theirs.append(other)
    return ours, theirs


def shuffled(rows):
    rows = list(rows)
    rng.shuffle(rows)
    return rows


def skew_amounts(ours, theirs, deltas):
    """Change the partner's amount on some matched transactions (fees, typos...)."""
    our_refs = {t["ref"] for t in ours}
    candidates = [t for t in theirs if t["ref"] in our_refs and t["status"] == "success"]
    for t, delta in zip(rng.sample(candidates, len(deltas)), deltas):
        t["amount"] = round(t["amount"] + delta, 2)


# ── Account A: plain CSVs, repeated reference, amount mismatches, a broken row ─

def account_a():
    txns = base_transactions(320, 7_100_000)
    ours, theirs = plan(txns)
    # The same reference genuinely used twice (e.g. a retried payment): both
    # sides have it twice, so both copies should match.
    dup = dict(txns[10], time=stamp())
    ours.append(dup)
    theirs.append(dict(dup))
    skew_amounts(ours, theirs, [-2.50, -2.50, 100.00, -0.75])
    our_status = {"success": "SUCCESS", "failed": "FAILED", "timeout": "TIME OUT"}
    their_status = {"success": "complete", "failed": "failed", "timeout": "pending"}
    write_csv(OUT / "Account A" / "our_report.csv",
              ["reference", "created_at", "channel", "amount", "status"],
              [[t["ref"], t["time"], rng.choice(["app", "web", "agent"]), f"{t['amount']:.2f}", our_status[t["status"]]]
               for t in shuffled(ours)])
    their_path = OUT / "Account A" / "their_report.csv"
    write_csv(their_path,
              ["txn_ref", "txn_date", "txn_amount", "state"],
              [[t["ref"], t["time"][:10], f"{t['amount']:,.2f}", their_status[t["status"]]] for t in shuffled(theirs)])
    # A row the partner's system wrote without quoting the thousands separator:
    # 5 cells under a 4-column header. It must be set aside, not guessed at.
    with open(their_path, "a", encoding="utf-8", newline="") as fh:
        fh.write("7199999,2026-11-30,1,250.00,complete\r\n")


# ── Account B: Excel, title rows, reference embedded in a request ID ─────────

def account_b():
    txns = base_transactions(260, 400_000)
    ours, theirs = plan(txns, mismatch=0.05)
    # 0.25 is inside this account's 0.50 tolerance; 5.00 is not.
    skew_amounts(ours, theirs, [0.25, 5.00])
    our_rows = []
    for t in shuffled(ours):
        status = {"success": "Success", "failed": "Failure", "timeout": "Processing"}[t["status"]]
        our_rows.append([f"REQ-ACCTB-{t['ref']}", "account b", t["amount"], status, t["time"]])
    # Noise our filters must remove: test transactions and another client's rows.
    for i in range(12):
        our_rows.append([f"TEST_{900 + i}", "account b", 1.0, "Success", stamp()])
    for i in range(25):
        our_rows.append([f"REQ-OTHER-{rng.randint(10_000, 99_999)}", "other client", amount(), "Success", stamp()])
    rng.shuffle(our_rows)
    write_xlsx(OUT / "Account B" / "our_report.xlsx",
               ["Request ID", "Client", "Amount", "Status", "Created At"], our_rows,
               preamble=[["Transaction export (demo data)"], [f"Period: {DAY:%Y-%m-%d}"], []])
    their_status = {"success": "complete", "failed": "failed", "timeout": "processing"}
    write_xlsx(OUT / "Account B" / "their_report.xlsx",
               ["Unique ID", "Txn Amount", "Status", "Date"],
               [[str(t["ref"]), t["amount"], their_status[t["status"]], t["time"][:10]] for t in shuffled(theirs)],
               preamble=[["Partner settlement report (demo data)"]])


# ── Account C: reference inside a bank narration, leading zeros, no status ───

def account_c():
    txns = base_transactions(240, 12_000)
    ours, theirs = plan(txns, mismatch=0)
    # Partner only reports what it settled, so no status column on their side.
    theirs = [t for t in theirs if t["status"] == "success"]
    write_csv(OUT / "Account C" / "our_report.csv",
              ["vendor_ref", "created", "amount", "status"],
              # Our system pads references to 8 digits: 00012345
              [[f"{t['ref']:08d}", t["time"], f"{t['amount']:.2f}", t["status"]] for t in shuffled(ours)])
    # The bank statement only has free text; the reference is buried inside it.
    templates = ["POS SETTLEMENT REF TX-{ref} VAL {date}", "SETTLEMENT TX-{ref}/{date}", "CR TX-{ref} MERCHANT PAYOUT"]
    their_rows = [[rng.choice(templates).format(ref=t["ref"], date=t["time"][:10]), "sale",
                   f"{t['amount']:.2f}", t["time"][:10]] for t in theirs]
    # Reversal lines the filter must drop.
    their_rows += [[f"REVERSAL TX-{rng.choice(txns)['ref']}", "reversal", f"{-amount():.2f}", DAY.strftime("%Y-%m-%d")]
                   for _ in range(6)]
    write_csv(OUT / "Account C" / "their_report.csv",
              ["Narration", "Type", "Settled Amount", "Value Date"], shuffled(their_rows),
              preamble=[["Settlement statement (demo data)"], [f"Generated {DAY:%Y-%m-%d}"]])


# ── Account D: header on row 3, HTML table saved as .xls, long references ────

def account_d():
    txns = base_transactions(180, 4_000_123_400_055_000)
    ours, theirs = plan(txns, only_ours=0.05, mismatch=0.06)
    skew_amounts(ours, theirs, [12.00])
    write_csv(OUT / "Account D" / "our_report.csv",
              ["order_id", "placed_at", "order_amount", "result"],
              [[str(t["ref"]), t["time"], f"{t['amount']:.2f}",
                {"success": "ok", "failed": "declined", "timeout": "timeout"}[t["status"]]] for t in shuffled(ours)],
              preamble=[["Orders (demo data)"], []])
    # Many partner portals export an HTML table and name it .xls.
    status = {"success": "PAID", "failed": "DECLINED", "timeout": "PENDING"}
    rows = "".join(f"<tr><td>ORD|{t['ref']}|WEB</td><td>{t['amount']:.2f}</td><td>{status[t['status']]}</td></tr>"
                   for t in shuffled(theirs))
    path = OUT / "Account D" / "their_report.xls"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("<html><body><table><tr><th>Reference</th><th>paid_amount</th><th>payment_status</th></tr>"
                    + rows + "</table></body></html>", encoding="utf-8")


if __name__ == "__main__":
    if OUT.exists():
        shutil.rmtree(OUT)          # only ever holds files this script wrote
    account_a()
    account_b()
    account_c()
    account_d()
    print(f"Demo reports written to {OUT}")