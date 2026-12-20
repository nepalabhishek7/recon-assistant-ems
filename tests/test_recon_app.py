"""Tests for the reconciliation engine: key normalisation, matching, rules,
config validation, and a full run over the bundled demo data."""
from __future__ import annotations

import csv
import os
from pathlib import Path

import pandas as pd
import pytest

from recon_app.config import load_config, validate_accounts
from recon_app.io import read_table, read_table_report
from recon_app.matching import amount_mismatches, first_occurrence_match, normalize_key, recon_summary
from recon_app.preview import preview_account
from recon_app.reports import run_account
from recon_app.rules import (apply_filters, apply_transforms, check_transform, key_origin, normalize_status,
                             required_source_columns)
from recon_app.summary import main as build_summary

ROOT = Path(__file__).resolve().parent.parent
REPORTS = ROOT / "sample_data" / "reports"


# ── key normalisation ────────────────────────────────────────────────────────

def test_normalize_key_strips_leading_zeros_from_numeric_keys_only():
    s = pd.Series(["00012345", " 12345 ", "ABC00123", "000", "0A1"])
    assert normalize_key(s).tolist() == ["12345", "12345", "ABC00123", "0", "0A1"]


# ── matching ─────────────────────────────────────────────────────────────────

def _frame(col, keys, amounts=None):
    amounts = amounts or [10] * len(keys)
    return pd.DataFrame({col: keys, "amt": [str(a) for a in amounts]})


def test_match_pairs_repeated_keys_occurrence_by_occurrence():
    left = _frame("k", ["A", "A", "B", "C"])
    right = _frame("ref", ["A", "B", "B", "D"])
    ml, mr, ul, ur = first_occurrence_match(left, right, "k", "ref")
    assert ml["k"].tolist() == ["A", "B"]
    assert mr["ref"].tolist() == ["A", "B"]
    # The second A only exists on our side; the second B only on theirs.
    assert sorted(ul["k"]) == ["A", "C"]
    assert sorted(ur["ref"]) == ["B", "D"]


def test_match_ignores_leading_zero_differences():
    left = _frame("k", ["0007", "8"])
    right = _frame("ref", ["7", "0008"])
    ml, mr, ul, ur = first_occurrence_match(left, right, "k", "ref")
    assert len(ml) == 2 and ul.empty and ur.empty


def test_matched_rows_stay_aligned_for_side_by_side_output():
    left = _frame("k", ["3", "1", "2"], [30, 10, 20])
    right = _frame("ref", ["2", "3", "1"], [20, 30, 10])
    ml, mr, _, _ = first_occurrence_match(left, right, "k", "ref")
    assert ml["amt"].tolist() == mr["amt"].tolist()


def test_recon_summary_totals_both_sides():
    left = pd.DataFrame({"k": ["1", "2"], "amt": ["10", "1,000.50"], "st": ["ok", "bad"]})
    right = pd.DataFrame({"r": ["1", "2"], "amt": ["10", "1000.50"], "st": ["PAID", "PAID"]})
    side_l = {"amount_col": "amt", "status_col": "st", "status_rules": {"success_values": ["ok"], "default": "Failure"}}
    side_r = {"amount_col": "amt", "status_col": "st", "status_rules": {"success_values": ["paid"], "default": "Failure"}}
    table = recon_summary(left, right, side_l, side_r)
    total = table[table["Our Status"] == "TOTAL"].iloc[0]
    assert total["Count"] == 2
    assert total["Our_Amount"] == total["Their_Amount"] == "1,010.50"


# ── rules ────────────────────────────────────────────────────────────────────

def test_normalize_status_groups_lists_and_default():
    rules = {"groups": {"Processing": ["in progress"]}, "success_values": ["ok"],
             "timeout_values": ["pending"], "default": "Failure"}
    assert normalize_status("OK", rules) == "Success"
    assert normalize_status("Pending", rules) == "Timeout"
    assert normalize_status("in progress", rules) == "Processing"
    assert normalize_status("weird", rules) == "Failure"
    assert normalize_status("", rules) == "Not Found"


def test_transforms_extract_reference_and_strip_prefix():
    df = pd.DataFrame({"Request ID": ["REQ-ACCTB-123", "nothing"], "Ref": ["TX-9", "9"]})
    out = apply_transforms(df, [
        {"action": "extract_after_marker", "source": "Request ID", "target": "match_ref", "marker": "acctb-"},
        {"action": "strip_prefix", "source": "Ref", "target": "ref2", "prefix": "TX-"},
    ])
    assert out["match_ref"].tolist() == ["123", ""]
    assert out["ref2"].tolist() == ["9", "9"]


def test_filters_each_action():
    df = pd.DataFrame({"c": ["a", "b", "TEST_1", "", "a"], "n": ["5", "50", "1", "2", "500"]})
    assert len(apply_filters(df, [{"action": "equals", "column": "c", "value": "A"}])) == 2
    assert len(apply_filters(df, [{"action": "not_prefix", "column": "c", "prefix": "test_"}])) == 4
    assert len(apply_filters(df, [{"action": "not_in", "column": "c", "values": ["a", ""]}])) == 2
    assert len(apply_filters(df, [{"action": "amount_lt", "column": "n", "value": 100}])) == 4
    assert len(apply_filters(df, [{"action": "regex", "column": "c", "pattern": r"^[ab]$"}])) == 3
    assert len(apply_filters(df, [{"action": "non_empty", "column": "c"}])) == 4


def test_required_columns_skip_columns_created_by_transforms():
    side = {"key_col": "match_ref", "amount_col": "amt",
            "transforms": [{"action": "strip_prefix", "source": "Ref", "target": "match_ref", "prefix": "X"}]}
    assert required_source_columns(side) == ["Ref", "amt"]


# ── config validation ────────────────────────────────────────────────────────

def _account(**over):
    acc = {"name": "X", "folder": "X",
           "left": {"file": "a", "key_col": "k", "amount_col": "m"},
           "right": {"file": "b", "key_col": "k", "amount_col": "m"}}
    acc.update(over)
    return acc


def test_config_rejects_unknown_filter_and_duplicate_names():
    bad = _account()
    bad["left"]["filters"] = [{"action": "explode", "column": "k"}]
    with pytest.raises(ValueError, match="unknown filter action"):
        validate_accounts([bad])
    with pytest.raises(ValueError, match="more than once"):
        validate_accounts([_account(), _account()])


def demo_accounts():
    """The four small demo accounts (accounts.yaml also holds the bulk-data accounts)."""
    return [a for a in load_config(str(ROOT / "accounts.yaml")).accounts if (REPORTS / a["folder"]).is_dir()]


def test_bundled_demo_config_is_valid():
    assert [a["name"] for a in demo_accounts()] == ["Account A", "Account B", "Account C", "Account D"]


# ── end to end on the demo data ──────────────────────────────────────────────

@pytest.fixture(scope="module")
def demo_run(tmp_path_factory):
    out = tmp_path_factory.mktemp("results")
    accounts = demo_accounts()
    results = {r["name"]: r for r in (run_account(a, str(REPORTS), str(out)) for a in accounts)}
    return out, accounts, results


def test_demo_accounts_reconcile_with_planted_exceptions(demo_run):
    _, _, results = demo_run
    assert set(results) == {"Account A", "Account B", "Account C", "Account D"}
    for r in results.values():
        assert r["matched"] > 100
        assert r["left_unmatched"] + r["right_unmatched"] > 0   # exceptions were planted
        assert os.path.exists(r["recon_csv"]) and os.path.exists(r["unrecon_csv"])


def test_demo_filters_remove_noise_rows(demo_run):
    _, _, results = demo_run
    b = results["Account B"]
    # Account B's report holds 37 test / other-client rows that must never appear.
    with open(b["unrecon_csv"], encoding="utf-8-sig") as fh:
        text = fh.read()
    assert "TEST_" not in text and "other client" not in text


def test_demo_summary_workbook(demo_run):
    out, accounts, _ = demo_run
    path = build_summary(str(out), account_configs=accounts)
    from openpyxl import load_workbook
    wb = load_workbook(path)
    assert wb.sheetnames[0] == "Overview"
    assert {"Account A", "Account B", "Account C", "Account D", "Unreconciled Details"} <= set(wb.sheetnames)
    overview = {r[0]: r for r in wb["Overview"].iter_rows(min_row=4, values_only=True) if r[0]}
    assert overview["Account A"][5] == 4 and overview["Account B"][5] == 1
    sheet_a = [c for row in wb["Account A"].iter_rows(values_only=True) for c in row if isinstance(c, str)]
    assert any(c.startswith("4. AMOUNT MISMATCHES") for c in sheet_a)
    assert any("malformed row" in c for c in sheet_a)


def test_summary_falls_back_to_csv_blocks_without_json(demo_run, tmp_path):
    out, accounts, results = demo_run
    import shutil
    for key in ("recon_csv", "unrecon_csv"):
        shutil.copy(results["Account A"][key], tmp_path)
    path = build_summary(str(tmp_path), account_configs=accounts)
    from openpyxl import load_workbook
    rows = list(load_workbook(path)["Overview"].iter_rows(min_row=4, values_only=True))
    assert rows[0][0] == "Account A" and rows[0][5] == 4   # mismatches read from the CSV block


def test_unreconciled_details_use_configured_amount_columns(demo_run):
    out, accounts, results = demo_run
    from openpyxl import load_workbook
    ws = load_workbook(os.path.join(out, "Reconciliation_Summary.xlsx"))["Unrecon Summary"]
    rows = {r[0]: r for r in ws.iter_rows(min_row=3, values_only=True) if r[0]}
    # Account D's amounts live in "order_amount" / "paid_amount": neither says "amount" alone.
    assert rows["Account D"][2] > 0 and rows["Account D"][4] > 0
    # Account C's partner has no status column: its unmatched rows still count.
    assert rows["Account C"][3] == results["Account C"]["right_unmatched"]


# ── reference extraction ─────────────────────────────────────────────────────

def test_new_transforms():
    df = pd.DataFrame({"narr": ["POS REF TX-123 OK", "no ref here"], "id": ["ORD|55|WEB", "ORD|66"],
                       "rrn": ["RRN: 00-12 34", "x"], "a": ["", "B2"], "b": ["A1", "B1"], "s": ["900-01", "901"]})
    out = apply_transforms(df, [
        {"action": "regex_extract", "source": "narr", "target": "r", "pattern": r"TX-(\d+)"},
        {"action": "split_part", "source": "id", "target": "second", "delimiter": "|", "index": 2},
        {"action": "split_part", "source": "id", "target": "last", "delimiter": "|", "index": -1},
        {"action": "digits_only", "source": "rrn", "target": "d"},
        {"action": "first_non_empty", "sources": ["a", "b"], "target": "f"},
        {"action": "strip_suffix", "source": "s", "target": "s2", "suffix": "-01"},
        {"action": "replace_text", "source": "s", "target": "s3", "find": "-"},
        {"action": "upper", "source": "b"},
    ])
    assert out["r"].tolist() == ["123", ""]
    assert out["second"].tolist() == ["55", "66"]
    assert out["last"].tolist() == ["WEB", "66"]
    assert out["d"].tolist() == ["001234", ""]
    assert out["f"].tolist() == ["A1", "B2"]
    assert out["s2"].tolist() == ["900", "901"]
    assert out["s3"].tolist() == ["90001", "901"]
    assert out["b"].tolist() == ["A1", "B1"]


def test_regex_without_group_returns_whole_match():
    out = apply_transforms(pd.DataFrame({"c": ["ab 12345 cd"]}),
                           [{"action": "regex_extract", "source": "c", "target": "k", "pattern": r"\d{5}"}])
    assert out["k"].tolist() == ["12345"]


@pytest.mark.parametrize("rule, problem", [
    ({"action": "regex_extract", "source": "c", "pattern": "TX-("}, "not valid"),
    ({"action": "regex_extract", "source": "c", "pattern": "(a)", "group": 3}, "group"),
    ({"action": "split_part", "source": "c", "delimiter": "|", "index": 0}, "index"),
    ({"action": "strip_prefix", "source": "c"}, "missing: prefix"),
    ({"action": "first_non_empty", "sources": "a", "target": "t"}, "list"),
    ({"action": "teleport", "source": "c"}, "unknown"),
])
def test_check_transform_reports_problems(rule, problem):
    assert problem in check_transform(rule)


def test_config_rejects_bad_transform_and_tolerance():
    bad = _account()
    bad["right"]["transforms"] = [{"action": "regex_extract", "source": "k", "pattern": "("}]
    with pytest.raises(ValueError, match="not valid"):
        validate_accounts([bad])
    with pytest.raises(ValueError, match="amount_tolerance"):
        validate_accounts([_account(amount_tolerance=-1)])


def test_key_origin_and_required_columns_follow_chained_transforms():
    side = {"key_col": "k", "amount_col": "amt", "transforms": [
        {"action": "first_non_empty", "sources": ["A", "B"], "target": "tmp"},
        {"action": "digits_only", "source": "tmp", "target": "k"},
    ]}
    assert required_source_columns(side) == ["A", "B", "amt"]
    assert key_origin(side) == ["tmp"]
    assert key_origin({"key_col": "ref"}) == ["ref"]


# ── reading files ────────────────────────────────────────────────────────────

def test_csv_rows_with_extra_cells_are_set_aside_not_dropped(tmp_path):
    f = tmp_path / "r.csv"
    f.write_text("ref,amount\n1,10\n2,1,000.00\n\n3,30\n4\n", encoding="utf-8")
    df, rep = read_table_report(str(f))
    assert df["ref"].tolist() == ["1", "3", "4"]
    assert df["amount"].tolist() == ["10", "30", ""]      # short rows are padded, not lost
    assert rep.rejected_count == 1 and rep.rejected[0][0] == 3
    assert rep.blank_rows == 1


def test_html_xls_keeps_long_references_and_honours_header_row(tmp_path):
    pytest.importorskip("lxml")
    f = tmp_path / "export.xls"
    f.write_text("<table><tr><td>Report title</td></tr><tr><th>Ref</th><th>Amt</th></tr>"
                 "<tr><td>0004000123400055132</td><td>1,000.50</td></tr></table>", encoding="utf-8")
    df = read_table(str(f), header_row=2)
    assert list(df.columns) == ["Ref", "Amt"]
    assert df["Ref"].tolist() == ["0004000123400055132"]


def test_header_row_beyond_the_file_is_a_clear_error(tmp_path):
    f = tmp_path / "short.csv"
    f.write_text("a,b\n1,2\n", encoding="utf-8")
    with pytest.raises(ValueError, match="row 9"):
        read_table(str(f), header_row=9)


# ── amount mismatches ────────────────────────────────────────────────────────

def test_amount_mismatches_respect_tolerance_and_sort_largest_first():
    left = pd.DataFrame({"k": ["1", "2", "3"], "amt": ["10.00", "20.00", "1,000.00"], "st": ["ok"] * 3})
    right = pd.DataFrame({"r": ["1", "2", "3"], "amt": ["10.00", "20.40", "990"], "st": ["ok"] * 3})
    side = {"amount_col": "amt", "status_col": "st", "status_rules": {"success_values": ["ok"]}}
    exact = amount_mismatches(left, right, "k", side, side, 0)
    assert exact["Reference"].tolist() == ["3", "2"]
    assert exact["Difference"].tolist() == [10.0, -0.4]
    assert amount_mismatches(left, right, "k", side, side, 0.5)["Reference"].tolist() == ["3"]


def test_demo_results_report_mismatches_and_rejected_rows(demo_run):
    out, _, results = demo_run
    a, b = results["Account A"], results["Account B"]
    assert a["amount_mismatches"] == 4 and a["rejected"] == 1
    assert os.path.exists(a["rejected_csv"])
    assert b["amount_mismatches"] == 1          # the 0.25 difference is inside the 0.50 tolerance
    assert not os.path.exists(os.path.join(out, "Account B_Rejected.csv"))
    import json
    with open(a["summary_json"], encoding="utf-8") as fh:
        payload = json.load(fh)
    assert len(payload["tables"]["mismatches"]["data"]) == 4


def test_demo_long_references_from_html_report_match_exactly(demo_run):
    pytest.importorskip("lxml")
    _, _, results = demo_run
    d = results["Account D"]
    with open(d["recon_csv"], encoding="utf-8-sig") as fh:
        text = fh.read()
    assert "4000123400055" in text and "E+" not in text


def test_preview_reports_match_rate_and_samples():
    acc = next(a for a in load_config(str(ROOT / "accounts.yaml")).accounts if a["name"] == "Account C")
    p = preview_account(acc, str(REPORTS / "Account C" / "our_report.csv"), str(REPORTS / "Account C" / "their_report.csv"))
    assert p.left.ok and p.right.ok
    assert 80 < p.rate < 90
    original, key = p.right.samples[0]
    assert "TX-" in original and key.isdigit()


@pytest.mark.parametrize("name, header_row", [
    ("Account A/our_report.csv", 1), ("Account C/their_report.csv", 3), ("Account D/our_report.csv", 3),
    ("tricky", 2),
])
def test_fast_csv_reader_matches_careful_reader(name, header_row, tmp_path, monkeypatch):
    import recon_app.io as rio
    if name == "tricky":
        path = tmp_path / "tricky.csv"
        path.write_bytes("Export title,,\nRef,Amount,,Ref,Note\n"
                         "0001,\"1,000.00\",x,7,\"line one\nline two\"\n"
                         "\n"
                         "\t0002 ,5,,8,\" spaced \"\n"
                         "0003\n".encode("utf-8-sig"))
    else:
        path = REPORTS / name
    fast_df, fast_rep = rio.read_table_report(str(path), header_row)
    monkeypatch.setattr(rio, "_fast_csv", lambda *a: None)
    slow_df, slow_rep = rio.read_table_report(str(path), header_row)
    pd.testing.assert_frame_equal(fast_df, slow_df)
    assert fast_rep.as_dict() == slow_rep.as_dict()
