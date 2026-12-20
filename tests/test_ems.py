"""Tests for the exception flow: recon result -> exceptions file -> ledger -> report."""
from __future__ import annotations

import csv
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from recon_app.config import load_config, validate_accounts
from recon_app.ems import (AUTO_MATCHED, CRITICAL, ESCALATED, HOLD, OPEN, PENDING, RESOLVED, Ledger, sync_run)
from recon_app.exceptions import (AMOUNT_MISMATCH, OURS_ONLY, STATUS_CONFLICT, THEIRS_ONLY, extract_exceptions,
                                  parse_date, write_exceptions)
from recon_app.matching import first_occurrence_match
from recon_app.reports import run_account

ROOT = Path(__file__).resolve().parent.parent
REPORTS = ROOT / "sample_data" / "reports"

ACCOUNT = {
    "name": "Acme", "amount_tolerance": 0.5,
    "left": {"label": "Ours", "file": "o", "key_col": "ref", "amount_col": "amt", "status_col": "st",
             "status_rules": {"groups": {"Success": ["ok"], "Failure": ["fail"]}, "default": "Failure"}},
    "right": {"label": "Theirs", "file": "t", "key_col": "ref", "amount_col": "amt", "status_col": "st",
              "status_rules": {"groups": {"Success": ["done"], "Failure": ["rejected"]}, "default": "Failure"}},
}


def _df(rows):
    return pd.DataFrame(rows, columns=["ref", "amt", "st", "txn_date"]).astype(str)


def _extract(left_rows, right_rows, account=ACCOUNT):
    left, right = _df(left_rows), _df(right_rows)
    ml, mr, ul, ur = first_occurrence_match(left, right, "ref", "ref")
    return extract_exceptions(account, ml, mr, ul, ur)


def _item(kind, ref, amount=10.0, occ=0, txn_date="2026-12-01", their_amount=None):
    side = {"OURS_ONLY": "ours", "THEIRS_ONLY": "theirs"}.get(kind, "both")
    return {"kind": kind, "side": side, "ref": ref, "occ": occ, "raw_ref": ref, "amount": amount,
            "their_amount": their_amount, "difference": None if their_amount is None else round(amount - their_amount, 2),
            "our_status": "Success", "their_status": "", "raw_status": "ok", "txn_date": txn_date, "raw": "{}"}


def _payload(items, matched=(), account="Acme", tolerance=0.0):
    return {"format": 1, "account": account, "prefix": account, "tolerance": tolerance, "items": list(items),
            "skipped": {}, "matched_keys": list(matched)}


def _sync(ledger, tmp_path, payloads, run_date):
    paths = []
    for n, p in enumerate(payloads):
        path = tmp_path / f"{run_date}_{n}_exceptions.json"
        write_exceptions(str(path), p)
        paths.append(path)
    return ledger.sync_files(paths, run_date)


@pytest.fixture
def ledger(tmp_path):
    with Ledger(tmp_path / "ledger", escalate_days=3, critical_days=6) as led:
        yield led


# ── extraction from a reconciliation result ─────────────────────────────────

def test_extract_tracks_success_only_and_counts_expected_differences():
    data = _extract(
        [["1", "10", "ok", "2026-12-01"], ["2", "20", "fail", "2026-12-01"], ["3", "30", "ok", "2026-12-01"]],
        [["3", "30", "done", "2026-12-01"], ["9", "90", "done", "2026-12-02"], ["8", "80", "rejected", "2026-12-02"]])
    kinds = sorted((i["kind"], i["ref"]) for i in data["items"])
    assert kinds == [(OURS_ONLY, "1"), (THEIRS_ONLY, "9")]
    assert data["skipped"] == {"ours": {"Failure": 1}, "theirs": {"Failure": 1}}
    assert data["matched_keys"] == ["3"]
    first = next(i for i in data["items"] if i["ref"] == "1")
    assert first["amount"] == 10.0 and first["txn_date"] == "2026-12-01" and first["our_status"] == "Success"


def test_extract_flags_amount_mismatch_beyond_tolerance_and_status_conflicts():
    data = _extract(
        [["1", "100.00", "ok", "x"], ["2", "50", "ok", "x"], ["3", "70", "ok", "x"]],
        [["1", "100.40", "done", "x"], ["2", "55", "done", "x"], ["3", "70", "rejected", "x"]])
    by_ref = {i["ref"]: i for i in data["items"]}
    assert set(by_ref) == {"2", "3"}                       # 0.40 is within the 0.5 tolerance
    assert by_ref["2"]["kind"] == AMOUNT_MISMATCH and by_ref["2"]["difference"] == -5.0
    assert by_ref["3"]["kind"] == STATUS_CONFLICT and by_ref["3"]["their_status"] == "Failure"


def test_extract_status_conflicts_can_be_switched_off_and_statuses_widened():
    account = dict(ACCOUNT, ems_status_conflicts=False, ems_track_statuses=["Success", "Failure"])
    data = _extract([["1", "5", "fail", ""], ["3", "70", "ok", ""]], [["3", "70", "rejected", ""]], account)
    assert [(i["kind"], i["ref"]) for i in data["items"]] == [(OURS_ONLY, "1")]


def test_extract_normalises_leading_zeros_and_numbers_repeats():
    data = _extract([["0042", "1", "ok", ""], ["42", "1", "ok", ""]], [])
    assert [(i["ref"], i["occ"]) for i in data["items"]] == [("42", 0), ("42", 1)]


def test_parse_date_formats():
    assert parse_date("2026-11-30 20:48:48") == "2026-11-30"
    assert parse_date("30/11/2026") == "2026-11-30"
    assert parse_date("not a date") is None and parse_date("") is None


# ── the ledger across days ───────────────────────────────────────────────────

def test_new_exceptions_then_same_day_rerun_adds_nothing(ledger, tmp_path):
    items = [_item(OURS_ONLY, "A"), _item(THEIRS_ONLY, "B")]
    s1 = _sync(ledger, tmp_path, [_payload(items)], "2026-12-02")
    assert (s1.new, s1.open_after) == (2, 2)
    s2 = _sync(ledger, tmp_path, [_payload(items)], "2026-12-02")
    assert (s2.new, s2.seen_again, s2.open_after) == (0, 0, 2)
    s3 = _sync(ledger, tmp_path, [_payload(items)], "2026-12-03")
    assert (s3.new, s3.seen_again) == (0, 2)
    assert ledger.query(state=OPEN)[0]["times_seen"] == 2


def test_net_zero_when_the_missing_half_arrives_later(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A", 25.0)])], "2026-12-02")
    s = _sync(ledger, tmp_path, [_payload([_item(THEIRS_ONLY, "A", 25.0)])], "2026-12-03")
    assert (s.new, s.auto_resolved, s.open_after) == (0, 1, 0)
    rows = ledger.query()
    assert {r["resolution"] for r in rows} == {AUTO_MATCHED} and len(rows) == 2
    # re-running day 2 must not resurrect the closing half
    s = _sync(ledger, tmp_path, [_payload([_item(THEIRS_ONLY, "A", 25.0)])], "2026-12-03")
    assert (s.new, s.open_after, s.skipped_closed) == (0, 0, 1)


def test_net_zero_with_different_amounts_raises_an_amount_mismatch(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A", 25.0)])], "2026-12-02")
    s = _sync(ledger, tmp_path, [_payload([_item(THEIRS_ONLY, "A", 20.0)], tolerance=1.0)], "2026-12-03")
    assert s.auto_resolved == 1 and s.new == 1
    (mismatch,) = ledger.query(state=OPEN)
    assert mismatch["kind"] == AMOUNT_MISMATCH and mismatch["difference"] == 5.0
    assert mismatch["txn_date"] == "2026-12-01"
    assert any(e["action"] == "linked" for e in ledger.history(mismatch["id"]))


def test_open_exception_closes_when_matched_in_a_later_run_but_leftover_repeat_stays(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A"), _item(OURS_ONLY, "B")])], "2026-12-02")
    # corrected files re-run: A now matched; B matched once but an extra B is still unmatched
    s = _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "B")], matched=["A", "B"])], "2026-12-02")
    assert s.auto_resolved == 1
    assert [r["ref"] for r in ledger.query(state=OPEN)] == ["B"]


def test_accounts_are_kept_apart(ledger, tmp_path):
    s = _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A")], account="One"),
                                 _payload([_item(THEIRS_ONLY, "A")], account="Two")], "2026-12-02")
    assert (s.new, s.auto_resolved) == (2, 0)


def test_aging_tiers_and_escalation_events(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A", txn_date="2026-12-01"),
                                       _item(OURS_ONLY, "B", txn_date=None)])], "2026-12-02")
    tiers = {r["ref"]: (r["tier"], r["age_days"]) for r in ledger.query()}
    assert tiers == {"A": (PENDING, 1), "B": (PENDING, 0)}
    ledger.act([ledger.query(search="B")[0]["id"]], "hold", "me", "waiting for partner")
    s = _sync(ledger, tmp_path, [], "2026-12-05")
    assert s.escalated_now == 1                            # held items age but raise no escalation event
    tiers = {r["ref"]: (r["tier"], r["age_days"], r["state"]) for r in ledger.query()}
    assert tiers == {"A": (ESCALATED, 4, OPEN), "B": (ESCALATED, 3, HOLD)}
    _sync(ledger, tmp_path, [], "2026-12-08")
    assert ledger.totals()["critical"] == 2


def test_manual_actions_need_notes_follow_states_and_are_audited(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A"), _item(OURS_ONLY, "B")])], "2026-12-02")
    a, b = (r["id"] for r in sorted(ledger.query(), key=lambda r: r["ref"]))
    with pytest.raises(ValueError):
        ledger.act([a], "resolve", "me", "")
    assert ledger.act([a], "resolve", "me", "Settled by bank") == (1, [])
    done, problems = ledger.act([a, b], "hold", "me", "check")
    assert done == 1 and "resolved" in problems[0]
    assert ledger.act([b], "assign", "lead", owner="Sam") == (1, [])
    assert ledger.get(b)["owner"] == "Sam"
    assert ledger.act([a], "reopen", "me", "Bank reversed it") == (1, [])
    assert ledger.get(a)["state"] == OPEN and ledger.get(a)["resolution"] is None
    actions = [e["action"] for e in ledger.history(a)]
    assert actions == ["created", "manual_resolved", "reopened"]
    assert ledger.history(a)[1]["actor"] == "me"


def test_manual_update_import_is_idempotent_and_understands_legacy_actions(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A"), _item(OURS_ONLY, "B"), _item(OURS_ONLY, "C")])], "2026-12-02")
    ids = sorted(r["id"] for r in ledger.query())
    f = tmp_path / "manual_updates.csv"
    f.write_text("# comment line\nexception_id,action,remarks,updated_by,updated_date\n"
                 f"{ids[0]},MANUAL_RESOLVED,Settled by bank,ops,2026-12-03\n"
                 f"{ids[1]},WAIVED,Below threshold,ops,2026-12-03\n"
                 f"{ids[2]},HOLD,Waiting,ops,2026-12-03\n"
                 "EXC-NOPE,FROBNICATE,,ops,2026-12-03\n", encoding="utf-8")
    done, problems = ledger.import_updates(f)
    assert done == 3 and len(problems) == 1
    assert ledger.get(ids[0])["resolved_on"] == "2026-12-03" and ledger.get(ids[0])["resolved_by"] == "ops"
    assert ledger.get(ids[2])["state"] == HOLD
    assert ledger.import_updates(f)[0] == 0                # second import changes nothing


def test_worklist_round_trip(ledger, tmp_path):
    _sync(ledger, tmp_path, [_payload([_item(OURS_ONLY, "A"), _item(THEIRS_ONLY, "B")])], "2026-12-02")
    path = tmp_path / "worklist.csv"
    assert ledger.export_worklist(path) == 2
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    rows = list(csv.DictReader(lines[1:]))
    rows[0].update(action="RESOLVED", remarks="Found it", updated_by="me", updated_date="2026-12-04")
    with open(path, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)
    assert ledger.import_updates(path) == (1, [])
    assert ledger.totals()["open"] == 1


def test_failed_sync_leaves_ledger_unchanged(ledger, tmp_path):
    good = tmp_path / "good_exceptions.json"
    write_exceptions(str(good), _payload([_item(OURS_ONLY, "A")]))
    bad = tmp_path / "bad_exceptions.json"
    bad.write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError):
        ledger.sync_files([good, bad], "2026-12-02")
    assert ledger.query() == []


def test_config_validates_exception_settings():
    acc = dict(ACCOUNT, ems_track_statuses="Success")
    with pytest.raises(ValueError, match="ems_track_statuses"):
        validate_accounts([acc])
    acc = dict(ACCOUNT, left=dict(ACCOUNT["left"], date_col=5))
    with pytest.raises(ValueError, match="date_col"):
        validate_accounts([acc])
    validate_accounts([dict(ACCOUNT, ems_track_statuses=["Success", "Timeout"])])


# ── end to end on the demo data ──────────────────────────────────────────────

def test_demo_run_feeds_ledger_and_writes_exception_report(tmp_path):
    accounts = [a for a in load_config(str(ROOT / "accounts.yaml")).accounts if (REPORTS / a["folder"]).is_dir()]
    out = tmp_path / "run"
    out.mkdir()
    results = [run_account(a, str(REPORTS), str(out)) for a in accounts]
    assert all(Path(r["exceptions_json"]).exists() for r in results)
    stats = sync_run(out, results, run_date="2026-12-01", ledger_dir=tmp_path / "ledger")
    assert stats.new == sum(r["exceptions"] for r in results) > 0
    assert stats.open_after == stats.new and stats.critical == 0
    # Account C's partner only lists settled rows: its failed/timed-out rows are expected, not tracked
    c = next(r for r in results if r["account"] == "Account C")
    assert c["left_unmatched"] > c["exceptions_by_kind"].get(OURS_ONLY, 0)
    wb = load_workbook(stats.report, read_only=True)
    assert wb.sheetnames == ["Dashboard", "Open Exceptions", "Resolved", "Aging", "Run History"]
    assert (out / "exceptions_sync.json").exists()
    # a week later nothing new arrived: everything has aged into Critical
    later = sync_run(out, results, run_date="2026-12-08", ledger_dir=tmp_path / "ledger", write_report=False)
    assert later.new == 0 and later.critical == later.open_after


def test_cli_lists_and_acts(tmp_path, capsys):
    from recon_app.ems_cli import main
    with Ledger(tmp_path / "L") as led:
        _sync(led, tmp_path, [_payload([_item(OURS_ONLY, "A")])], "2026-12-02")
        exc_id = led.query()[0]["id"]
    main(["--ledger", str(tmp_path / "L"), "list"])
    assert exc_id in capsys.readouterr().out
    main(["--ledger", str(tmp_path / "L"), "act", "resolve", exc_id, "--note", "done", "--by", "me"])
    assert "1 updated" in capsys.readouterr().out
    with Ledger(tmp_path / "L") as led:
        assert led.get(exc_id)["state"] == RESOLVED
    main(["--ledger", str(tmp_path / "L"), "report", "--out", str(tmp_path / "r.xlsx"), "--date", "2026-12-02"])
    assert (tmp_path / "r.xlsx").exists()
