"""Exception Management System: a persistent ledger of reconciliation exceptions.

Every reconciliation run writes ``<Account>_exceptions.json`` (see
``exceptions.py``). ``sync_run`` feeds those files into a SQLite ledger that
remembers each exception across days:

* **Identity.** An exception is (account, kind, normalised reference,
  occurrence), so the same unmatched transaction seen again tomorrow updates
  the existing entry instead of creating a duplicate.
* **Net-zero auto-resolve.** When the missing half of a one-sided exception
  turns up later (yesterday "only in ours", today "only in theirs", same
  reference), both halves are closed automatically. If the two amounts
  disagree, an amount-mismatch exception is raised for the pair instead of it
  being quietly closed.
* **Auto-close on match.** An open one-sided exception whose reference is
  matched in a later run (for example after a corrected file was re-run) is
  closed as AUTO_MATCHED.
* **Aging tiers.** Age is counted from the transaction date (or the day the
  exception was first seen): PENDING, then ESCALATED, then CRITICAL.
  Thresholds are settings.
* **Manual work.** Resolve, waive, mark false positive, hold, release,
  reopen, assign an owner, add a note: from the Exceptions page, from the
  command line, or in bulk from a ``manual_updates.csv`` file.
* **Audit trail.** Every change is an append-only row in ``events``.

Resolved exceptions are never reopened by a later run. Re-running the same
day's files is therefore safe: closed items stay closed.
"""
from __future__ import annotations

import csv
import json
import os
import sqlite3
from contextlib import closing
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Iterable

from .exceptions import (AMOUNT_MISMATCH, KIND_LABELS, OURS_ONLY, STATUS_CONFLICT, THEIRS_ONLY, load_exceptions,
                         parse_date)

SCHEMA_VERSION = 1
DB_NAME = "exceptions.db"

OPEN, HOLD, RESOLVED = "OPEN", "HOLD", "RESOLVED"
PENDING, ESCALATED, CRITICAL = "PENDING", "ESCALATED", "CRITICAL"
AUTO_MATCHED = "AUTO_MATCHED"
MANUAL_RESOLVED, WAIVED, FALSE_POSITIVE = "MANUAL_RESOLVED", "WAIVED", "FALSE_POSITIVE"
RESOLUTIONS = (MANUAL_RESOLVED, WAIVED, FALSE_POSITIVE)
RESOLUTION_LABELS = {AUTO_MATCHED: "Auto-matched", MANUAL_RESOLVED: "Resolved", WAIVED: "Waived",
                     FALSE_POSITIVE: "False positive"}

DEFAULT_ESCALATE_DAYS = 3
DEFAULT_CRITICAL_DAYS = 6
SYSTEM = "system"

# action name -> (allowed current states, needs a note)
ACTIONS = {
    "resolve": ({OPEN, HOLD}, True),
    "waive": ({OPEN, HOLD}, True),
    "false_positive": ({OPEN, HOLD}, True),
    "hold": ({OPEN}, True),
    "release": ({HOLD}, False),
    "reopen": ({RESOLVED}, True),
    "assign": ({OPEN, HOLD, RESOLVED}, False),
    "note": ({OPEN, HOLD, RESOLVED}, True),
}
_ACTION_RESOLUTION = {"resolve": MANUAL_RESOLVED, "waive": WAIVED, "false_positive": FALSE_POSITIVE}
# legacy manual_updates.csv actions -> actions above
LEGACY_ACTIONS = {"MANUAL_RESOLVED": "resolve", "RESOLVED": "resolve", "RESOLVE": "resolve", "WAIVED": "waive",
                  "WAIVE": "waive", "FALSE_POSITIVE": "false_positive", "HOLD": "hold", "RELEASE": "release",
                  "REOPEN": "reopen", "ASSIGN": "assign", "NOTE": "note"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);

CREATE TABLE IF NOT EXISTS exceptions (
    id            TEXT PRIMARY KEY,          -- EXC-YYYYMMDD-NNNN
    account       TEXT NOT NULL,
    kind          TEXT NOT NULL,             -- OURS_ONLY | THEIRS_ONLY | AMOUNT_MISMATCH | STATUS_CONFLICT
    side          TEXT NOT NULL,             -- ours | theirs | both
    ref           TEXT NOT NULL,             -- normalised match key
    occ           INTEGER NOT NULL DEFAULT 0,-- 0 for the first row with this key, 1 for a repeat…
    raw_ref       TEXT,
    amount        REAL,
    their_amount  REAL,
    difference    REAL,
    our_status    TEXT,
    their_status  TEXT,
    raw_status    TEXT,
    txn_date      TEXT,
    first_seen    TEXT NOT NULL,             -- run date it first appeared
    last_seen     TEXT NOT NULL,
    times_seen    INTEGER NOT NULL DEFAULT 1,
    last_output   TEXT,                      -- results folder of the last run that saw it
    state         TEXT NOT NULL,             -- OPEN | HOLD | RESOLVED
    tier          TEXT,                      -- PENDING | ESCALATED | CRITICAL
    age_days      INTEGER NOT NULL DEFAULT 0,
    owner         TEXT,
    note          TEXT,
    resolution    TEXT,
    resolved_on   TEXT,
    resolved_by   TEXT,
    raw           TEXT,
    UNIQUE (account, kind, ref, occ)
);
CREATE INDEX IF NOT EXISTS ix_exc_state ON exceptions(state, account);
CREATE INDEX IF NOT EXISTS ix_exc_ref ON exceptions(account, ref);

CREATE TABLE IF NOT EXISTS events (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    exception_id TEXT NOT NULL,
    at           TEXT NOT NULL,
    run_date     TEXT,
    actor        TEXT NOT NULL,
    action       TEXT NOT NULL,
    detail       TEXT
);
CREATE INDEX IF NOT EXISTS ix_events_exc ON events(exception_id);

CREATE TABLE IF NOT EXISTS runs (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    run_date      TEXT NOT NULL,
    at            TEXT NOT NULL,
    output_dir    TEXT,
    accounts      TEXT,
    new           INTEGER NOT NULL DEFAULT 0,
    seen_again    INTEGER NOT NULL DEFAULT 0,
    auto_resolved INTEGER NOT NULL DEFAULT 0,
    skipped_closed INTEGER NOT NULL DEFAULT 0,
    open_after    INTEGER NOT NULL DEFAULT 0,
    escalated     INTEGER NOT NULL DEFAULT 0,
    critical      INTEGER NOT NULL DEFAULT 0,
    open_amount   REAL NOT NULL DEFAULT 0,
    report        TEXT
);

CREATE TABLE IF NOT EXISTS imported_updates (
    exception_id TEXT NOT NULL,
    action       TEXT NOT NULL,
    updated_date TEXT NOT NULL,
    imported_at  TEXT NOT NULL,
    PRIMARY KEY (exception_id, action, updated_date)
);
"""

COLUMNS = ["id", "account", "kind", "side", "ref", "occ", "raw_ref", "amount", "their_amount", "difference",
           "our_status", "their_status", "raw_status", "txn_date", "first_seen", "last_seen", "times_seen",
           "last_output", "state", "tier", "age_days", "owner", "note", "resolution", "resolved_on",
           "resolved_by", "raw"]


# ── ledger location & connection ─────────────────────────────────────────────

def default_ledger_dir() -> Path:
    from .settings import load_settings, user_dir
    folder = (load_settings().get("ledger_folder") or "").strip()
    return Path(folder) if folder else user_dir() / "Exceptions"


def tier_settings() -> tuple[int, int]:
    from .settings import load_settings
    s = load_settings()
    try:
        esc = max(1, int(s.get("ems_escalate_days", DEFAULT_ESCALATE_DAYS)))
        crit = max(esc + 1, int(s.get("ems_critical_days", DEFAULT_CRITICAL_DAYS)))
    except (TypeError, ValueError):
        esc, crit = DEFAULT_ESCALATE_DAYS, DEFAULT_CRITICAL_DAYS
    return esc, crit


def default_actor() -> str:
    from .settings import load_settings
    return (load_settings().get("ems_user") or os.environ.get("USERNAME") or os.environ.get("USER") or "operator").strip()


class Ledger:
    """The exception ledger in ``<folder>/exceptions.db``. Use as a context manager."""

    def __init__(self, folder: str | os.PathLike | None = None, escalate_days: int | None = None,
                 critical_days: int | None = None):
        self.folder = Path(folder) if folder else default_ledger_dir()
        self.folder.mkdir(parents=True, exist_ok=True)
        self.path = self.folder / DB_NAME
        if escalate_days is None or critical_days is None:
            esc, crit = tier_settings()
            escalate_days = esc if escalate_days is None else escalate_days
            critical_days = crit if critical_days is None else critical_days
        self.escalate_days, self.critical_days = int(escalate_days), int(critical_days)
        self.conn = sqlite3.connect(str(self.path), timeout=30)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys = ON")
        self.conn.executescript(SCHEMA)
        self.conn.execute("INSERT OR IGNORE INTO meta(key, value) VALUES ('schema_version', ?)", (str(SCHEMA_VERSION),))
        self.conn.commit()

    def close(self):
        self.conn.close()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    # ── low-level helpers ─────────────────────────────────────────────────────
    def _event(self, exc_id: str, action: str, detail: str = "", actor: str = SYSTEM, run_date: str | None = None):
        self.conn.execute("INSERT INTO events(exception_id, at, run_date, actor, action, detail) VALUES (?,?,?,?,?,?)",
                          (exc_id, datetime.now().isoformat(timespec="seconds"), run_date, actor, action, detail))

    def _next_id(self, run_date: str) -> Callable[[], str]:
        prefix = f"EXC-{run_date.replace('-', '')}-"
        row = self.conn.execute("SELECT MAX(id) FROM exceptions WHERE id LIKE ?", (prefix + "%",)).fetchone()
        seq = int(row[0].rsplit("-", 1)[1]) if row and row[0] else 0

        def nxt():
            nonlocal seq
            seq += 1
            return f"{prefix}{seq:04d}"
        return nxt

    def _tier(self, age: int) -> str:
        if age >= self.critical_days:
            return CRITICAL
        if age >= self.escalate_days:
            return ESCALATED
        return PENDING

    @staticmethod
    def _age(run_date: str, txn_date: str | None, first_seen: str) -> int:
        start = parse_date(txn_date) or first_seen
        try:
            return max((date.fromisoformat(run_date) - date.fromisoformat(start)).days, 0)
        except ValueError:
            return 0

    def _resolve(self, row: sqlite3.Row | dict, resolution: str, run_date: str, actor: str, detail: str):
        self.conn.execute("UPDATE exceptions SET state=?, resolution=?, resolved_on=?, resolved_by=?, tier=NULL "
                          "WHERE id=?", (RESOLVED, resolution, run_date, actor, row["id"]))
        self._event(row["id"], resolution.lower(), detail, actor, run_date)

    def _insert(self, item: dict, account: str, run_date: str, output_dir: str, new_id: Callable[[], str]) -> str:
        exc_id = new_id()
        age = self._age(run_date, item.get("txn_date"), run_date)
        values = {
            "id": exc_id, "account": account, "kind": item["kind"], "side": item["side"], "ref": item["ref"],
            "occ": int(item.get("occ", 0)), "raw_ref": item.get("raw_ref"), "amount": item.get("amount"),
            "their_amount": item.get("their_amount"), "difference": item.get("difference"),
            "our_status": item.get("our_status"), "their_status": item.get("their_status"),
            "raw_status": item.get("raw_status"), "txn_date": item.get("txn_date"),
            "first_seen": run_date, "last_seen": run_date, "times_seen": 1, "last_output": output_dir,
            "state": OPEN, "tier": self._tier(age), "age_days": age, "owner": None, "note": None,
            "resolution": None, "resolved_on": None, "resolved_by": None, "raw": item.get("raw"),
        }
        cols = ", ".join(values)
        self.conn.execute(f"INSERT INTO exceptions ({cols}) VALUES ({', '.join('?' * len(values))})", list(values.values()))
        self._event(exc_id, "created", f"{KIND_LABELS.get(item['kind'], item['kind'])}, ref {item.get('raw_ref') or item['ref']}",
                    SYSTEM, run_date)
        return exc_id

    # ── the daily sync ────────────────────────────────────────────────────────
    def sync_account(self, payload: dict, run_date: str, output_dir: str = "", stats: "SyncStats | None" = None,
                     new_id: Callable[[], str] | None = None) -> "SyncStats":
        stats = stats or SyncStats(run_date=run_date)
        new_id = new_id or self._next_id(run_date)
        account = payload["account"]
        tolerance = float(payload.get("tolerance") or 0)
        rows: dict[tuple, dict] = {}
        by_ref: dict[tuple, list[dict]] = {}

        def remember(row):
            rows[(row["kind"], row["ref"], int(row["occ"]))] = row
            by_ref.setdefault((row["kind"], row["ref"]), []).append(row)

        for r in self.conn.execute("SELECT * FROM exceptions WHERE account=?", (account,)):
            remember(dict(r))

        def open_one_sided(side_kind, ref):
            """Open/held exceptions of side_kind for ref, oldest occurrence first."""
            return sorted((r for r in by_ref.get((side_kind, ref), []) if r["state"] != RESOLVED), key=lambda r: r["occ"])

        # 1. anything still open whose reference has now been matched is done
        # (a reference that is matched once but still has an unmatched extra occurrence
        # today is a genuine leftover, so it is not closed)
        matched = set(payload.get("matched_keys") or [])
        still_unmatched = {(i["kind"], i["ref"]) for i in payload.get("items", [])}
        if matched:
            for r in list(rows.values()):
                if r["kind"] in (OURS_ONLY, THEIRS_ONLY) and r["state"] != RESOLVED and r["ref"] in matched \
                        and (r["kind"], r["ref"]) not in still_unmatched:
                    self._resolve(r, AUTO_MATCHED, run_date, SYSTEM, "Matched in a later reconciliation run")
                    r["state"] = RESOLVED
                    stats.auto_resolved += 1
                    stats.bump(account, "auto_resolved")

        # 2. today's exceptions
        for item in payload.get("items", []):
            key = (item["kind"], item["ref"], int(item.get("occ", 0)))
            existing = rows.get(key)
            if existing is not None:
                if existing["state"] == RESOLVED:
                    stats.skipped_closed += 1
                    continue
                if existing["last_seen"] != run_date:
                    self.conn.execute("UPDATE exceptions SET last_seen=?, times_seen=times_seen+1, last_output=? WHERE id=?",
                                      (run_date, output_dir, existing["id"]))
                    existing["last_seen"] = run_date
                    stats.seen_again += 1
                    stats.bump(account, "seen_again")
                continue

            if item["kind"] in (OURS_ONLY, THEIRS_ONLY):
                opposite = THEIRS_ONLY if item["kind"] == OURS_ONLY else OURS_ONLY
                partners = open_one_sided(opposite, item["ref"])
                if partners:
                    other = partners[0]
                    self._resolve(other, AUTO_MATCHED, run_date, SYSTEM,
                                  f"Counterpart appeared on the {'our' if item['side'] == 'ours' else 'their'} side "
                                  f"in the run of {run_date} (net-zero)")
                    other["state"] = RESOLVED
                    stats.auto_resolved += 1
                    stats.bump(account, "auto_resolved")
                    # Keep the closing half too (already resolved), so re-running the same
                    # day's files can never raise it again as a new exception.
                    half = self._insert(item, account, run_date, output_dir, new_id)
                    self._resolve({"id": half}, AUTO_MATCHED, run_date, SYSTEM, f"Closed {other['id']} (net-zero)")
                    remember({**item, "id": half, "state": RESOLVED, "last_seen": run_date, "occ": key[2]})
                    ours_amt = item.get("amount") if item["kind"] == OURS_ONLY else other.get("amount")
                    theirs_amt = other.get("amount") if item["kind"] == OURS_ONLY else item.get("amount")
                    if ours_amt is not None and theirs_amt is not None and abs(ours_amt - theirs_amt) > tolerance + 1e-9:
                        mkey = (AMOUNT_MISMATCH, item["ref"], int(item.get("occ", 0)))
                        if mkey not in rows:
                            mismatch = {
                                "kind": AMOUNT_MISMATCH, "side": "both", "ref": item["ref"], "occ": mkey[2],
                                "raw_ref": item.get("raw_ref"), "amount": ours_amt, "their_amount": theirs_amt,
                                "difference": round(ours_amt - theirs_amt, 2),
                                "our_status": item.get("our_status") or other.get("our_status"),
                                "their_status": item.get("their_status") or other.get("their_status"),
                                "raw_status": "", "txn_date": other.get("txn_date") or item.get("txn_date"),
                                "raw": item.get("raw"),
                            }
                            new = self._insert(mismatch, account, run_date, output_dir, new_id)
                            self._event(new, "linked", f"Raised when {other['id']} was closed by its counterpart",
                                        SYSTEM, run_date)
                            remember({**mismatch, "id": new, "state": OPEN, "last_seen": run_date})
                            stats.new += 1
                            stats.bump(account, "new")
                    continue

            new = self._insert(item, account, run_date, output_dir, new_id)
            remember({**item, "id": new, "state": OPEN, "last_seen": run_date, "occ": key[2]})
            stats.new += 1
            stats.bump(account, "new")

        stats.accounts.append(account)
        for kind, n in (payload.get("skipped") or {}).items():
            for group, count in n.items():
                stats.expected[f"{account}: {kind} {group}"] = count
        return stats

    def recalculate_aging(self, run_date: str) -> int:
        """Refresh age and tier of every open/held exception. Returns how many moved up a tier."""
        moved = 0
        order = {PENDING: 0, ESCALATED: 1, CRITICAL: 2}
        for r in self.conn.execute("SELECT id, txn_date, first_seen, tier, state FROM exceptions WHERE state != ?",
                                   (RESOLVED,)).fetchall():
            age = self._age(run_date, r["txn_date"], r["first_seen"])
            tier = self._tier(age)
            if tier != r["tier"]:
                self.conn.execute("UPDATE exceptions SET age_days=?, tier=? WHERE id=?", (age, tier, r["id"]))
                if order.get(tier, 0) > order.get(r["tier"] or PENDING, 0) and r["state"] == OPEN:
                    self._event(r["id"], "escalated", f"Now {tier.title()} ({age} days old)", SYSTEM, run_date)
                    moved += 1
            else:
                self.conn.execute("UPDATE exceptions SET age_days=? WHERE id=?", (age, r["id"]))
        return moved

    def sync_files(self, paths: Iterable[str | os.PathLike], run_date: str | None = None, output_dir: str = "",
                   progress: Callable[[str], None] | None = None) -> "SyncStats":
        """Feed one run's ``*_exceptions.json`` files into the ledger, in one transaction."""
        run_date = run_date or date.today().isoformat()
        stats = SyncStats(run_date=run_date)
        new_id = self._next_id(run_date)
        try:
            for path in paths:
                payload = load_exceptions(str(path))
                if progress:
                    progress(f"Exceptions: {payload['account']}")
                self.sync_account(payload, run_date, output_dir, stats, new_id)
            stats.escalated_now = self.recalculate_aging(run_date)
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        totals = self.totals()
        stats.open_after, stats.escalated, stats.critical = totals["open"], totals["escalated"], totals["critical"]
        stats.open_amount = totals["open_amount"]
        return stats

    def log_run(self, stats: "SyncStats", output_dir: str = "", report: str = "") -> None:
        self.conn.execute(
            "INSERT INTO runs(run_date, at, output_dir, accounts, new, seen_again, auto_resolved, skipped_closed, "
            "open_after, escalated, critical, open_amount, report) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (stats.run_date, datetime.now().isoformat(timespec="seconds"), output_dir, json.dumps(stats.accounts),
             stats.new, stats.seen_again, stats.auto_resolved, stats.skipped_closed, stats.open_after,
             stats.escalated, stats.critical, stats.open_amount, report))
        self.conn.commit()

    # ── manual actions ────────────────────────────────────────────────────────
    def act(self, ids: Iterable[str], action: str, actor: str | None = None, note: str = "",
            owner: str | None = None, on_date: str | None = None) -> tuple[int, list[str]]:
        """Apply an operator action. Returns (changed, problems)."""
        action = action.lower()
        if action not in ACTIONS:
            raise ValueError(f"Unknown action '{action}'. Use one of: {', '.join(ACTIONS)}")
        allowed, needs_note = ACTIONS[action]
        note = (note or "").strip()
        actor = (actor or default_actor()).strip() or "operator"
        on_date = on_date or date.today().isoformat()
        if needs_note and not note:
            raise ValueError("Please add a note explaining the action — it goes into the audit trail.")
        if action == "assign" and owner is None:
            raise ValueError("Say who the exception is assigned to.")
        changed, problems = 0, []
        for exc_id in ids:
            row = self.conn.execute("SELECT * FROM exceptions WHERE id=?", (exc_id,)).fetchone()
            if row is None:
                problems.append(f"{exc_id}: not found")
                continue
            if row["state"] not in allowed:
                problems.append(f"{exc_id}: is {row['state'].lower()}, can't {action.replace('_', ' ')}")
                continue
            if action in _ACTION_RESOLUTION:
                self._resolve(row, _ACTION_RESOLUTION[action], on_date, actor, note)
            elif action == "hold":
                self.conn.execute("UPDATE exceptions SET state=? WHERE id=?", (HOLD, exc_id))
                self._event(exc_id, "hold", note, actor, on_date)
            elif action == "release":
                self.conn.execute("UPDATE exceptions SET state=? WHERE id=?", (OPEN, exc_id))
                self._event(exc_id, "released", note, actor, on_date)
            elif action == "reopen":
                age = self._age(on_date, row["txn_date"], row["first_seen"])
                self.conn.execute("UPDATE exceptions SET state=?, resolution=NULL, resolved_on=NULL, resolved_by=NULL, "
                                  "tier=?, age_days=? WHERE id=?", (OPEN, self._tier(age), age, exc_id))
                self._event(exc_id, "reopened", note, actor, on_date)
            elif action == "assign":
                self.conn.execute("UPDATE exceptions SET owner=? WHERE id=?", (owner.strip() or None, exc_id))
                self._event(exc_id, "assigned", f"Owner: {owner.strip() or '(nobody)'}" + (f" — {note}" if note else ""),
                            actor, on_date)
            if note:
                self.conn.execute("UPDATE exceptions SET note=? WHERE id=?", (note, exc_id))
                if action == "note":
                    self._event(exc_id, "note", note, actor, on_date)
            changed += 1
        self.conn.commit()
        return changed, problems

    def import_updates(self, path: str | os.PathLike) -> tuple[int, list[str]]:
        """Apply a manual_updates.csv (exception_id, action, remarks, updated_by, updated_date[, owner]).

        Lines starting with # are ignored. Each (exception_id, action, updated_date) row
        is applied at most once, so the same file can be imported again safely."""
        applied, problems = 0, []
        with open(path, "r", encoding="utf-8-sig", newline="") as fh:
            lines = [ln for ln in fh if ln.strip() and not ln.lstrip().startswith("#")]
        reader = csv.DictReader(lines)
        need = {"exception_id", "action"}
        if not reader.fieldnames or not need.issubset({f.strip().lower() for f in reader.fieldnames}):
            raise ValueError("The file needs at least the columns exception_id and action "
                             "(also remarks, updated_by, updated_date; optional owner).")
        for n, raw in enumerate(reader, 2):
            row = {(k or "").strip().lower(): (v or "").strip() for k, v in raw.items()}
            exc_id, action_word = row.get("exception_id", ""), row.get("action", "").upper()
            if not action_word:
                continue                      # worklist rows left blank mean "no change"
            action = LEGACY_ACTIONS.get(action_word)
            if not exc_id or not action:
                problems.append(f"line {n}: needs an exception_id and a valid action (got '{action_word}')")
                continue
            when = parse_date(row.get("updated_date")) or date.today().isoformat()
            seen = self.conn.execute("SELECT 1 FROM imported_updates WHERE exception_id=? AND action=? AND updated_date=?",
                                     (exc_id, action, when)).fetchone()
            if seen:
                continue
            note = row.get("remarks", "") or (f"Imported {action_word}" if action in ("release", "assign") else "")
            if ACTIONS[action][1] and not note:
                note = f"{action_word} (imported, no remarks given)"
            try:
                done, issues = self.act([exc_id], action, row.get("updated_by") or None, note,
                                        owner=(row.get("owner") or row.get("updated_by") or "") if action == "assign" else None,
                                        on_date=when)
            except ValueError as exc:
                problems.append(f"line {n}: {exc}")
                continue
            problems.extend(f"line {n}: {p}" for p in issues)
            self.conn.execute("INSERT OR IGNORE INTO imported_updates VALUES (?,?,?,?)",
                              (exc_id, action, when, datetime.now().isoformat(timespec="seconds")))
            self.conn.commit()
            applied += done
        return applied, problems

    # ── queries ───────────────────────────────────────────────────────────────
    def query(self, state: str | None = None, account: str | None = None, kind: str | None = None,
              tier: str | None = None, search: str = "", limit: int | None = None) -> list[dict]:
        """state: OPEN, HOLD, RESOLVED, ACTIVE (open + hold) or None for all."""
        sql, args = "SELECT * FROM exceptions WHERE 1=1", []
        if state == "ACTIVE":
            sql += " AND state != ?"
            args.append(RESOLVED)
        elif state:
            sql += " AND state = ?"
            args.append(state)
        for col, val in (("account", account), ("kind", kind), ("tier", tier)):
            if val:
                sql += f" AND {col} = ?"
                args.append(val)
        if search:
            like = f"%{search.strip()}%"
            sql += " AND (id LIKE ? OR ref LIKE ? OR raw_ref LIKE ? OR owner LIKE ? OR note LIKE ?)"
            args += [like] * 5
        sql += " ORDER BY CASE state WHEN 'RESOLVED' THEN 1 ELSE 0 END, age_days DESC, account, id"
        if limit:
            sql += f" LIMIT {int(limit)}"
        return [dict(r) for r in self.conn.execute(sql, args)]

    def get(self, exc_id: str) -> dict | None:
        row = self.conn.execute("SELECT * FROM exceptions WHERE id=?", (exc_id,)).fetchone()
        return dict(row) if row else None

    def history(self, exc_id: str) -> list[dict]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM events WHERE exception_id=? ORDER BY id", (exc_id,))]

    def accounts(self) -> list[str]:
        return [r[0] for r in self.conn.execute("SELECT DISTINCT account FROM exceptions ORDER BY account")]

    def runs(self, limit: int = 60) -> list[dict]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM runs ORDER BY id DESC LIMIT ?", (limit,))]

    def totals(self) -> dict[str, Any]:
        r = self.conn.execute(
            "SELECT SUM(state='OPEN') AS open_only, SUM(state='HOLD') AS hold, "
            "SUM(state!='RESOLVED' AND tier='ESCALATED') AS escalated, SUM(state!='RESOLVED' AND tier='CRITICAL') AS critical, "
            "SUM(CASE WHEN state='RESOLVED' THEN 0 WHEN kind='AMOUNT_MISMATCH' THEN ABS(COALESCE(difference, 0)) "
            "ELSE ABS(COALESCE(amount, 0)) END) AS open_amount, "
            "SUM(state='RESOLVED') AS resolved FROM exceptions").fetchone()
        return {"open": (r["open_only"] or 0) + (r["hold"] or 0), "open_only": r["open_only"] or 0, "hold": r["hold"] or 0,
                "escalated": r["escalated"] or 0, "critical": r["critical"] or 0,
                "open_amount": round(r["open_amount"] or 0.0, 2), "resolved": r["resolved"] or 0}

    def export_worklist(self, path: str | os.PathLike) -> int:
        """Open + held exceptions as a CSV that can be filled in and imported back."""
        rows = self.query(state="ACTIVE")
        cols = ["exception_id", "account", "type", "reference", "amount", "their_amount", "difference", "txn_date",
                "age_days", "tier", "state", "owner", "note", "action", "remarks", "updated_by", "updated_date"]
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            fh.write("# Fill in action (RESOLVED, WAIVED, FALSE_POSITIVE, HOLD, RELEASE, ASSIGN, NOTE), remarks and "
                     "updated_by, then import this file on the Exceptions page.\n")
            w = csv.writer(fh)
            w.writerow(cols)
            for r in rows:
                w.writerow([r["id"], r["account"], KIND_LABELS.get(r["kind"], r["kind"]), r["raw_ref"] or r["ref"],
                            _fmt(r["amount"]), _fmt(r["their_amount"]), _fmt(r["difference"]), r["txn_date"] or "",
                            r["age_days"], r["tier"] or "", r["state"], r["owner"] or "", r["note"] or "",
                            "", "", "", ""])
        return len(rows)


def _fmt(v) -> str:
    return "" if v is None else f"{float(v):.2f}"


@dataclass
class SyncStats:
    run_date: str
    new: int = 0
    seen_again: int = 0
    auto_resolved: int = 0
    skipped_closed: int = 0
    escalated_now: int = 0
    open_after: int = 0
    escalated: int = 0
    critical: int = 0
    open_amount: float = 0.0
    accounts: list[str] = field(default_factory=list)
    per_account: dict[str, dict[str, int]] = field(default_factory=dict)
    expected: dict[str, int] = field(default_factory=dict)
    report: str = ""

    def bump(self, account: str, key: str):
        acc = self.per_account.setdefault(account, {"new": 0, "seen_again": 0, "auto_resolved": 0})
        acc[key] = acc.get(key, 0) + 1

    def as_dict(self) -> dict:
        return dict(self.__dict__)

    def headline(self) -> str:
        return (f"{self.new:,} new exception{'s' if self.new != 1 else ''}, {self.auto_resolved:,} auto-resolved, "
                f"{self.open_after:,} open ({self.critical:,} critical)")


# ── one call for the whole flow ──────────────────────────────────────────────

def exception_files(output_dir: str | os.PathLike, results: list[dict] | None = None) -> list[str]:
    if results:
        return [r["exceptions_json"] for r in results if r.get("exceptions_json") and os.path.exists(r["exceptions_json"])]
    return sorted(str(p) for p in Path(output_dir).glob("*_exceptions.json"))


def sync_run(output_dir: str | os.PathLike, results: list[dict] | None = None, run_date: str | None = None,
             ledger_dir: str | os.PathLike | None = None, progress: Callable[[str], None] | None = None,
             write_report: bool = True) -> SyncStats:
    """Reconciliation run -> ledger -> Exception_Report_<date>.xlsx in the run folder.

    Called automatically after every run (desktop app and command line)."""
    files = exception_files(output_dir, results)
    with Ledger(ledger_dir) as ledger:
        stats = ledger.sync_files(files, run_date, str(output_dir), progress)
        if write_report:
            from .ems_report import build_report
            if progress:
                progress("Exceptions: building the exception report")
            stats.report = build_report(ledger, stats.run_date, os.path.join(str(output_dir), f"Exception_Report_{stats.run_date}.xlsx"))
        ledger.log_run(stats, str(output_dir), stats.report)
    with open(os.path.join(str(output_dir), "exceptions_sync.json"), "w", encoding="utf-8") as fh:
        json.dump(stats.as_dict(), fh, indent=1)
    return stats
