"""Generate a large, fictional, multi-account dataset as CSV files (default: 10 million rows).

Ten accounts, each shaped like a different kind of counterparty report, and each
exercising a different part of the engine (leading zeros, regex / marker / split
extraction, prefix and suffix stripping, digits-only, first-non-empty, filters,
title rows above the header, partners without a status column, dd/mm/yyyy dates,
amount tolerance, repeated references). Every name and value is made up.

Planted problems, per account and day (rates are of the account's transactions):

    ~0.30 %  successful on our side, missing on theirs      -> Only in ours
    ~0.20 %  on their side only                              -> Only in theirs
    ~0.20 %  status flips (we say Success, they say Failed)  -> Status conflict
    ~0.10 %  amounts that differ beyond the tolerance       -> Amount mismatch
    ~0.05 %  legitimately repeated references (must pair 1:1, no exception)
    noise rows that the account's filters must remove (test rows, other clients, fees)
    failed / timed-out payments the partner never saw (expected, counted, not tracked)

With --days N, day d+1's partner files also contain ~70 % of day d's
"only in ours" transactions (late settlement), so the exception ledger closes them
by net-zero on the next run.

    python sample_data/generate_bulk_data.py                    # 10 accounts, ~10M rows, 1 day
    python sample_data/generate_bulk_data.py --rows 1000000     # total rows across all files
    python sample_data/generate_bulk_data.py --days 3           # three consecutive days
    python sample_data/generate_bulk_data.py --config-only      # just (re)write the accounts into accounts.yaml

Output: sample_data/bulk_reports/<date>/<Account>/{our_report,their_report}.csv
Choose sample_data/bulk_reports/<date> as the Reports folder in the app, or:

    python runner.py --yes --reports sample_data/bulk_reports/2026-12-01 --date 2026-12-01
"""
from __future__ import annotations

import argparse
import json
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parent
OUT = HERE / "bulk_reports"
CONFIG = PROJECT / "accounts.yaml"
SEED = 20261201

RATE_MISSING_THEIRS = 0.003
RATE_THEIRS_ONLY = 0.002
RATE_STATUS_FLIP = 0.002
RATE_AMOUNT_DIFF = 0.001
RATE_REPEAT = 0.0005
LATE_SETTLE = 0.7

LEVELS = np.array([10, 25, 50, 100, 150, 200, 250, 500, 750, 1000, 1500, 2000, 5000, 10000], dtype=float)
LEVEL_P = np.array([8, 10, 14, 16, 8, 10, 8, 9, 4, 6, 3, 2, 1, 1], dtype=float)
CENTS = np.array([0, 0, 0, 0.25, 0.5, 0.75, 0.99], dtype=float)


# ── account definitions (config + report layout) ─────────────────────────────

def _rules(success, failure, timeout=()):
    groups = {"Success": list(success), "Failure": list(failure)}
    if timeout:
        groups["Timeout"] = list(timeout)
    return {"groups": groups, "default": "Failure"}


def _side(label, key, amount, status=None, rules=None, date_col=None, header_row=1, transforms=None, filters=None):
    side = {"label": label, "file": "our_report" if label == "Our side" else "their_report",
            "header_row": header_row, "key_col": key, "amount_col": amount}
    if status:
        side["status_col"] = status
        side["status_rules"] = rules
    if date_col:
        side["date_col"] = date_col
    if transforms:
        side["transforms"] = transforms
    if filters:
        side["filters"] = filters
    return side


OUR_RULES = _rules(["success"], ["failed"], ["time out"])

ACCOUNTS = [
    {   # 12-digit references: we keep leading zeros, the acquirer's export drops them
        "name": "Card Acquirer", "partner": "Acquirer", "id_base": 10_000_000, "lists_failures": True,
        "left": _side("Our side", "reference", "amount", "status", OUR_RULES, "created_at"),
        "right": _side("Acquirer", "Reference", "Txn Amount", "Status", _rules(["success"], ["failed", "declined"], ["time out"]), "Txn Date"),
    },
    {   # bank statement: reference buried in a narration, fee lines, two title rows
        "name": "Bank Statement", "partner": "Bank", "id_base": 20_000_000, "lists_failures": False,
        "left": _side("Our side", "reference", "amount", "status", OUR_RULES, "value_date"),
        "right": _side("Bank", "match_ref", "Credit", date_col="Value Date", header_row=3,
                       transforms=[{"action": "regex_extract", "source": "Narration", "target": "match_ref",
                                    "pattern": "TX-(\\d+)"}],
                       filters=[{"action": "equals", "column": "Type", "value": "credit"}]),
    },
    {   # wallet: pipe-delimited reference; our order number sometimes blank (alt_ref holds it)
        "name": "Wallet Provider", "partner": "Wallet", "id_base": 30_000_000, "lists_failures": True,
        "left": _side("Our side", "match_ref", "amount", "status", OUR_RULES, "created",
                      transforms=[{"action": "first_non_empty", "sources": ["order_no", "alt_ref"], "target": "match_ref"}]),
        "right": _side("Wallet", "match_ref", "amount", "state", _rules(["completed"], ["failed"], ["pending"]), "txn_time",
                       transforms=[{"action": "split_part", "source": "wallet_txn", "target": "match_ref",
                                    "delimiter": "|", "index": 2}]),
    },
    {   # biller: reference after a marker in our request ID; test rows and another client's rows
        "name": "Utility Biller", "partner": "Biller", "id_base": 40_000_000, "lists_failures": True,
        "left": _side("Our side", "match_ref", "Amount", "Status", _rules(["success"], ["failure"], ["processing"]), "Created",
                      transforms=[{"action": "extract_after_marker", "source": "Request ID", "target": "match_ref", "marker": "UTL-"}],
                      filters=[{"action": "equals", "column": "Client", "value": "utility"},
                               {"action": "not_prefix", "column": "Request ID", "prefix": "TEST_"},
                               {"action": "non_empty", "column": "match_ref"}]),
        "right": _side("Biller", "Partner Txn ID", "Bill Amount", "Payment Status",
                       _rules(["paid"], ["reversed"], ["pending"]), "Paid At"),
    },
    {   # telecom: the partner sends successful top-ups only, and no status column
        "name": "Telecom Topup", "partner": "Telecom", "id_base": 50_000_000, "lists_failures": False,
        "left": _side("Our side", "topup_ref", "amount", "status", OUR_RULES, "created_at"),
        "right": _side("Telecom", "TransactionID", "Amount", date_col="Date"),
    },
    {   # gateway: ORD- prefix on our side, rounding differences inside a 0.50 tolerance
        "name": "Payment Gateway", "partner": "Gateway", "id_base": 60_000_000, "lists_failures": True,
        "amount_tolerance": 0.5, "rounding": True,
        "left": _side("Our side", "order_ref", "amount", "status", OUR_RULES, "created_at",
                      transforms=[{"action": "strip_prefix", "source": "merchant_order", "target": "order_ref", "prefix": "ORD-"}]),
        "right": _side("Gateway", "gateway_ref", "gross_amount", "status", _rules(["captured"], ["declined"], ["timeout"]), "settled_at"),
    },
    {   # insurer: digits-only extraction ("INS-00-123" -> "00123" -> 123), dd/mm/yyyy dates
        "name": "Insurance Premiums", "partner": "Insurer", "id_base": 70_000_000, "lists_failures": True,
        "left": _side("Our side", "pay_ref", "premium", "status", OUR_RULES, "payment_date",
                      transforms=[{"action": "digits_only", "source": "policy_payment_ref", "target": "pay_ref"}]),
        "right": _side("Insurer", "Payment Ref", "Premium", "Status", _rules(["Success"], ["Failed"], ["Pending"]), "Paid On"),
    },
    {   # marketplace: more repeated references, internal transfers to filter out
        "name": "Marketplace Payouts", "partner": "Marketplace", "id_base": 80_000_000, "lists_failures": True,
        "repeat_rate": 0.003,
        "left": _side("Our side", "payout_id", "amount", "status", OUR_RULES, "created",
                      filters=[{"action": "not_in", "column": "channel", "values": ["internal"]}]),
        "right": _side("Marketplace", "payout_reference", "amount", "result", _rules(["ok"], ["error"], ["queued"]), "date"),
    },
    {   # remittance: RMT prefix on their control number, a title row, a richer status vocabulary
        "name": "Remittance Partner", "partner": "Remitter", "id_base": 90_000_000, "lists_failures": True,
        "left": _side("Our side", "remit_no", "send_amount", "status",
                      _rules(["success", "paid"], ["failed", "cancelled"], ["time out", "in transit"]), "sent_at"),
        "right": _side("Remitter", "control_no", "Payout Amount", "Status", _rules(["PAID"], ["CANCELLED"], ["IN TRANSIT"]),
                       "Payout Date", header_row=2,
                       transforms=[{"action": "strip_prefix", "source": "Control Number", "target": "control_no", "prefix": "RMT"}]),
    },
    {   # subscriptions: SUB- prefix and -01 suffix, chained transforms
        "name": "Subscription Billing", "partner": "Billing", "id_base": 95_000_000, "lists_failures": True,
        "left": _side("Our side", "inv", "amount", "status", OUR_RULES, "billed_at",
                      transforms=[{"action": "strip_prefix", "source": "invoice_ref", "target": "inv", "prefix": "SUB-"},
                                  {"action": "strip_suffix", "source": "inv", "suffix": "-01"}]),
        "right": _side("Billing", "charge_id", "amount", "outcome",
                       _rules(["succeeded"], ["failed"], ["requires_action"]), "charged_at"),
    },
]


def account_config(spec: dict) -> dict:
    acc = {"name": spec["name"], "folder": spec["name"], "output_prefix": spec["name"],
           "summary_date_offset_days": 1, "amount_tolerance": spec.get("amount_tolerance", 0),
           "left": spec["left"], "right": spec["right"]}
    return acc


def write_config(path: Path = CONFIG) -> int:
    """Add (or refresh) the bulk accounts in accounts.yaml; other accounts are kept."""
    sys.path.insert(0, str(PROJECT))
    from recon_app.config import AppConfig, load_config, save_config
    config = load_config(str(path))
    names = {a["name"] for a in ACCOUNTS}
    accounts = [a for a in config.accounts if a.get("name") not in names] + [account_config(s) for s in ACCOUNTS]
    save_config(AppConfig(accounts=accounts), str(path))
    return len(ACCOUNTS)


# ── ground truth ─────────────────────────────────────────────────────────────

class Truth:
    """One account-day of transactions as numpy arrays (vectorised, no Python loops)."""

    def __init__(self, rng, n, spec, day: date, day_index: int):
        self.day = day
        base = spec["id_base"] * 10 + day_index * 20_000_000
        ids = base + rng.permutation(n).astype(np.int64) * 3 + rng.integers(0, 3)
        repeat = rng.random(n) < spec.get("repeat_rate", RATE_REPEAT)
        repeat[0] = False
        ids[repeat] = ids[np.flatnonzero(repeat) - 1]           # same reference twice, both sides
        self.ids = ids
        self.amount = rng.choice(LEVELS, n, p=LEVEL_P / LEVEL_P.sum()) + rng.choice(CENTS, n)
        self.amount[repeat] = self.amount[np.flatnonzero(repeat) - 1]   # a genuine repeat has the same amount
        self.secs = rng.integers(0, 86_400, n)
        self.status = rng.choice(np.array(["S", "F", "T"]), n, p=[0.90, 0.07, 0.03])

        success = self.status == "S"
        present = np.where(success, rng.random(n) >= RATE_MISSING_THEIRS,
                           spec["lists_failures"] & (rng.random(n) >= RATE_MISSING_THEIRS))
        self.present = present
        flip = present & (rng.random(n) < RATE_STATUS_FLIP)
        self.their_status = self.status.copy()
        self.their_status[flip & success] = "F"
        self.their_status[flip & ~success] = "S"
        if not spec["lists_failures"]:                         # a success-only partner can't say Failed
            self.their_status[:] = "S"
        diff = present & (rng.random(n) < RATE_AMOUNT_DIFF)
        delta = rng.choice(np.array([1, 5, 10, 50, 100], dtype=float), n) * rng.choice(np.array([-1.0, 1.0]), n)
        self.their_amount = np.where(diff, np.maximum(self.amount + delta, 1.0), self.amount)
        if spec.get("rounding"):
            small = present & ~diff & (rng.random(n) < 0.01)
            self.their_amount = np.where(small, self.amount + rng.choice(np.array([-0.3, -0.01, 0.01, 0.2]), n),
                                         self.their_amount)
        self.their_secs = np.minimum(self.secs + rng.integers(0, 900, n), 86_399)

        m = max(1, int(n * RATE_THEIRS_ONLY))
        self.extra_ids = base + 10_000_000 + rng.permutation(m).astype(np.int64) * 3
        self.extra_amount = rng.choice(LEVELS, m, p=LEVEL_P / LEVEL_P.sum()) + rng.choice(CENTS, m)
        self.extra_secs = rng.integers(0, 86_400, m)

    def stamps(self, secs, fmt="%Y-%m-%d %H:%M:%S"):
        start = np.datetime64(self.day.isoformat())
        ts = pd.to_datetime(start + secs.astype("timedelta64[s]"))
        return pd.Series(ts).dt.strftime(fmt).to_numpy()

    def missing_ours_only(self):
        """Successful on our side, absent on theirs: candidates for late settlement tomorrow."""
        mask = (self.status == "S") & ~self.present
        return {"ids": self.ids[mask], "amount": self.amount[mask], "secs": self.secs[mask], "day": self.day}


# ── report layouts ───────────────────────────────────────────────────────────

WORD = {
    "Our side": {"S": "success", "F": "failed", "T": "time out"},
    "Card Acquirer": {"S": "success", "F": "failed", "T": "time out"},
    "Wallet Provider": {"S": "COMPLETED", "F": "FAILED", "T": "PENDING"},
    "Utility Biller": {"S": "PAID", "F": "REVERSED", "T": "PENDING"},
    "Utility Biller ours": {"S": "Success", "F": "Failure", "T": "Processing"},
    "Payment Gateway": {"S": "captured", "F": "declined", "T": "timeout"},
    "Insurance Premiums": {"S": "Success", "F": "Failed", "T": "Pending"},
    "Marketplace Payouts": {"S": "ok", "F": "error", "T": "queued"},
    "Remittance Partner": {"S": "PAID", "F": "CANCELLED", "T": "IN TRANSIT"},
    "Remittance ours": {"S": "paid", "F": "cancelled", "T": "in transit"},
    "Subscription Billing": {"S": "succeeded", "F": "failed", "T": "requires_action"},
}


def words(codes, table):
    out = np.empty(len(codes), dtype=object)
    for k, v in table.items():
        out[codes == k] = v
    return out


def money(a):
    return np.char.mod("%.2f", np.round(a, 2))


def their_rows(t: Truth, late: dict | None):
    """Partner-side arrays: present rows + partner-only rows + yesterday's late settlements."""
    ids = [t.ids[t.present], t.extra_ids]
    amt = [t.their_amount[t.present], t.extra_amount]
    st = [t.their_status[t.present], np.full(len(t.extra_ids), "S")]
    stamps = [t.stamps(t.their_secs[t.present]), t.stamps(t.extra_secs)]
    if late is not None and len(late["ids"]):
        ids.append(late["ids"])
        amt.append(late["amount"])
        st.append(np.full(len(late["ids"]), "S"))
        start = np.datetime64(late["day"].isoformat())
        stamps.append(pd.Series(pd.to_datetime(start + late["secs"].astype("timedelta64[s]")))
                      .dt.strftime("%Y-%m-%d %H:%M:%S").to_numpy())
    ids, amt, st, stamps = (np.concatenate(x) for x in (ids, amt, st, stamps))
    order = np.argsort(stamps, kind="stable")
    return ids[order], amt[order], st[order], stamps[order]


def build(name, t: Truth, rng, late) -> tuple[pd.DataFrame, pd.DataFrame, list, list]:
    n = len(t.ids)
    ref = t.ids.astype(str)
    ours_status = words(t.status, WORD["Our side"])
    ts = t.stamps(t.secs)
    tid, tamt, tst, tts = their_rows(t, late)
    tref = tid.astype(str)
    pre_l, pre_r = [], []

    if name == "Card Acquirer":
        ours = pd.DataFrame({"reference": np.char.zfill(ref, 12), "terminal": np.char.add("T", (t.ids % 900 + 100).astype(str)),
                             "amount": money(t.amount), "created_at": ts, "status": ours_status})
        theirs = pd.DataFrame({"Reference": tref, "Auth Code": (tid % 1_000_000).astype(str), "Txn Amount": money(tamt),
                               "Txn Date": tts, "Status": words(tst, WORD[name])})
    elif name == "Bank Statement":
        ours = pd.DataFrame({"reference": ref, "value_date": ts, "amount": money(t.amount), "status": ours_status})
        day = t.day.strftime("%d%m%y")
        narr = np.char.add(np.char.add("POS SETTLEMENT REF TX-", tref), f" VAL {day}")
        credit = pd.Series(tamt).map("{:,.2f}".format).to_numpy()
        theirs = pd.DataFrame({"Narration": narr, "Value Date": pd.to_datetime(pd.Series(tts)).dt.strftime("%d/%m/%Y").to_numpy(),
                               "Credit": credit, "Type": "credit"})
        fees = max(1, len(theirs) // 100)
        fee_rows = pd.DataFrame({"Narration": np.char.add("MONTHLY SERVICE FEE ", np.arange(fees).astype(str)),
                                 "Value Date": theirs["Value Date"].iloc[:fees].to_numpy(),
                                 "Credit": "0.00", "Type": "fee"})
        theirs = pd.concat([theirs, fee_rows]).sample(frac=1, random_state=int(rng.integers(1 << 30))).reset_index(drop=True)
        pre_r = [["Account statement (demo data)"], [f"Generated {t.day.isoformat()}"]]
    elif name == "Wallet Provider":
        blank = rng.random(n) < 0.01
        ours = pd.DataFrame({"order_no": np.where(blank, "", ref), "alt_ref": np.where(blank, ref, ""),
                             "amount": money(t.amount), "created": ts, "status": ours_status})
        theirs = pd.DataFrame({"wallet_txn": np.char.add(np.char.add("WLT|", tref), "|IN"), "amount": money(tamt),
                               "txn_time": tts, "state": words(tst, WORD[name])})
    elif name == "Utility Biller":
        req = np.char.add("REQ-UTL-", ref)
        ours = pd.DataFrame({"Request ID": req, "Client": "utility", "Amount": money(t.amount), "Created": ts,
                             "Status": words(t.status, WORD["Utility Biller ours"])})
        k = max(1, n // 100)
        noise = pd.DataFrame({"Request ID": np.char.add("REQ-OTH-", np.arange(k).astype(str)), "Client": "other",
                              "Amount": "100.00", "Created": ts[:k], "Status": "Success"})
        k2 = max(1, n // 200)
        tests = pd.DataFrame({"Request ID": np.char.add("TEST_UTL-", np.arange(k2).astype(str)), "Client": "utility",
                              "Amount": "1.00", "Created": ts[:k2], "Status": "Success"})
        ours = pd.concat([ours, noise, tests]).sample(frac=1, random_state=int(rng.integers(1 << 30))).reset_index(drop=True)
        theirs = pd.DataFrame({"Partner Txn ID": tref, "Bill Amount": money(tamt), "Paid At": tts,
                               "Payment Status": words(tst, WORD[name])})
    elif name == "Telecom Topup":
        ours = pd.DataFrame({"topup_ref": ref, "amount": money(t.amount), "created_at": ts, "status": ours_status})
        theirs = pd.DataFrame({"TransactionID": tref, "Amount": money(tamt), "Date": tts})
    elif name == "Payment Gateway":
        ours = pd.DataFrame({"merchant_order": np.char.add("ORD-", ref), "amount": money(t.amount),
                             "created_at": ts, "status": ours_status})
        theirs = pd.DataFrame({"gateway_ref": tref, "gross_amount": money(tamt), "fee": money(tamt * 0.015),
                               "settled_at": tts, "status": words(tst, WORD[name])})
    elif name == "Insurance Premiums":
        ours = pd.DataFrame({"policy_payment_ref": np.char.add("INS-00-", ref), "premium": money(t.amount),
                             "payment_date": ts, "status": ours_status})
        theirs = pd.DataFrame({"Payment Ref": tref, "Premium": money(tamt),
                               "Paid On": pd.to_datetime(pd.Series(tts)).dt.strftime("%d/%m/%Y").to_numpy(),
                               "Status": words(tst, WORD[name])})
    elif name == "Marketplace Payouts":
        channel = rng.choice(np.array(["web", "app", "api"]), n)
        ours = pd.DataFrame({"payout_id": ref, "seller": np.char.add("S", (t.ids % 5000).astype(str)),
                             "amount": money(t.amount), "created": ts, "status": ours_status, "channel": channel})
        k = max(1, n // 100)
        internal = pd.DataFrame({"payout_id": (t.ids[:k] + 7_777_777).astype(str), "seller": "INTERNAL",
                                 "amount": "0.00", "created": ts[:k], "status": "success", "channel": "internal"})
        ours = pd.concat([ours, internal]).sample(frac=1, random_state=int(rng.integers(1 << 30))).reset_index(drop=True)
        theirs = pd.DataFrame({"payout_reference": tref, "amount": money(tamt), "date": tts,
                               "result": words(tst, WORD[name])})
    elif name == "Remittance Partner":
        ours = pd.DataFrame({"remit_no": ref, "send_amount": money(t.amount), "sent_at": ts,
                             "status": words(t.status, WORD["Remittance ours"])})
        theirs = pd.DataFrame({"Control Number": np.char.add("RMT", tref), "Payout Amount": money(tamt),
                               "Payout Date": tts, "Status": words(tst, WORD[name])})
        pre_r = [[f"Remittance payout report {t.day.isoformat()} (demo data)"]]
    elif name == "Subscription Billing":
        ours = pd.DataFrame({"invoice_ref": np.char.add(np.char.add("SUB-", ref), "-01"), "amount": money(t.amount),
                             "billed_at": ts, "status": ours_status})
        theirs = pd.DataFrame({"charge_id": tref, "amount": money(tamt), "charged_at": tts,
                               "outcome": words(tst, WORD[name])})
    else:
        raise ValueError(name)
    return ours, theirs, pre_l, pre_r


def write(path: Path, df: pd.DataFrame, preamble: list) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as fh:
        for line in preamble:
            fh.write(",".join(line) + "\n")
        df.to_csv(fh, index=False, lineterminator="\n")
    tmp.replace(path)


# ── main ─────────────────────────────────────────────────────────────────────

def generate(total_rows: int, days: int, start: date, out: Path, seed: int = SEED, quiet: bool = False) -> dict:
    """Write the CSVs; returns {date: {account: (our_rows, their_rows)}}."""
    per_side = max(50, total_rows // (2 * len(ACCOUNTS)))
    # two partners send successful rows only (~90 % of ours), so size up a little to reach at least the total
    n = int(per_side * 1.025) + 1
    stats: dict = {}
    late: dict[str, dict | None] = {a["name"]: None for a in ACCOUNTS}
    for d in range(days):
        day = start + timedelta(days=d)
        stats[day.isoformat()] = {}
        for i, spec in enumerate(ACCOUNTS):
            t0 = time.perf_counter()
            rng = np.random.default_rng([seed, d, i])
            truth = Truth(rng, n, spec, day, d)
            carry = late[spec["name"]]
            if carry is not None:
                keep = rng.random(len(carry["ids"])) < LATE_SETTLE
                carry = {k: (v[keep] if isinstance(v, np.ndarray) else v) for k, v in carry.items()}
            ours, theirs, pre_l, pre_r = build(spec["name"], truth, rng, carry)
            folder = out / day.isoformat() / spec["name"]
            write(folder / "our_report.csv", ours, pre_l)
            write(folder / "their_report.csv", theirs, pre_r)
            late[spec["name"]] = truth.missing_ours_only()
            stats[day.isoformat()][spec["name"]] = (len(ours), len(theirs))
            if not quiet:
                print(f"  {day}  {spec['name']:<22} ours {len(ours):>9,}  theirs {len(theirs):>9,}  "
                      f"({time.perf_counter() - t0:.1f}s)", flush=True)
    return stats


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    p.add_argument("--rows", type=int, default=10_000_000, help="total rows per day across all 20 files (default 10,000,000)")
    p.add_argument("--days", type=int, default=1, help="consecutive business days to generate (default 1)")
    p.add_argument("--date", default="2026-12-01", help="first business date (default 2026-12-01)")
    p.add_argument("--out", default=str(OUT), help=f"output folder (default {OUT})")
    p.add_argument("--seed", type=int, default=SEED)
    p.add_argument("--config-only", action="store_true", help="only add the 10 accounts to accounts.yaml")
    p.add_argument("--no-config", action="store_true", help="don't touch accounts.yaml")
    p.add_argument("--user-config", action="store_true",
                   help="also add the accounts to the desktop app's own settings (%%APPDATA%%\\ReconAssistant\\accounts.yaml; "
                        "a backup is kept as accounts.before-bulk.yaml)")
    args = p.parse_args(argv)

    if not args.no_config:
        print(f"accounts.yaml: {write_config()} bulk accounts added/refreshed")
    if args.user_config:
        import shutil
        sys.path.insert(0, str(PROJECT))
        from recon_app.settings import config_path
        target = config_path()
        shutil.copyfile(target, target.with_name("accounts.before-bulk.yaml"))
        print(f"{target}: {write_config(target)} bulk accounts added/refreshed (backup: accounts.before-bulk.yaml)")
    if args.config_only:
        return
    start = datetime.strptime(args.date, "%Y-%m-%d").date()
    t0 = time.perf_counter()
    stats = generate(args.rows, args.days, start, Path(args.out), args.seed)
    rows = sum(a + b for day in stats.values() for a, b in day.values())
    size = sum(f.stat().st_size for f in Path(args.out).rglob("*.csv")) / 1e9
    print(f"\n{rows:,} rows in {len(stats) * len(ACCOUNTS) * 2} files, {size:.2f} GB on disk under {args.out}, "
          f"{time.perf_counter() - t0:.0f}s")
    print(f"Reports folder to choose in the app: {Path(args.out) / start.isoformat()}")


if __name__ == "__main__":
    main()
