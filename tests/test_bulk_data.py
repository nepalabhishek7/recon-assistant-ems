"""The bulk-data generator, at a small scale: every account reconciles as planted,
and a second day's late settlements close yesterday's exceptions by net-zero."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

from recon_app.config import load_config, validate_accounts
from recon_app.ems import sync_run
from recon_app.reports import run_account

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "sample_data"))
import generate_bulk_data as gen  # noqa: E402


def test_bulk_accounts_are_in_the_bundled_config_and_valid():
    names = {a["name"] for a in load_config(str(ROOT / "accounts.yaml")).accounts}
    assert {s["name"] for s in gen.ACCOUNTS} <= names
    validate_accounts([gen.account_config(s) for s in gen.ACCOUNTS])


@pytest.fixture(scope="module")
def bulk(tmp_path_factory):
    out = tmp_path_factory.mktemp("bulk")
    stats = gen.generate(40_000, 2, gen.date(2026, 12, 1), out, quiet=True)
    return out, stats


def test_generator_reaches_the_requested_size_and_is_reproducible(bulk, tmp_path):
    out, stats = bulk
    assert sum(a + b for a, b in stats["2026-12-01"].values()) >= 40_000
    again = gen.generate(40_000, 1, gen.date(2026, 12, 1), tmp_path, quiet=True)
    a = (out / "2026-12-01" / "Card Acquirer" / "their_report.csv").read_bytes()
    b = (tmp_path / "2026-12-01" / "Card Acquirer" / "their_report.csv").read_bytes()
    assert a == b and again["2026-12-01"] == stats["2026-12-01"]


def test_every_bulk_account_reconciles_with_planted_exceptions(bulk, tmp_path):
    out, _ = bulk
    ledger = tmp_path / "ledger"
    accounts = [gen.account_config(s) for s in gen.ACCOUNTS]
    day1, day2 = tmp_path / "d1", tmp_path / "d2"
    day1.mkdir()
    day2.mkdir()
    results = [run_account(a, str(out / "2026-12-01"), str(day1)) for a in accounts]
    for r in results:
        assert r["rejected"] == 0, r["account"]
        assert r["matched"] / r["right_total"] > 0.99, r["account"]     # every extraction rule worked
        assert r["right_unmatched"] < r["right_total"] * 0.01, r["account"]
        assert r["exceptions_by_kind"].get("OURS_ONLY", 0) > 0, r["account"]
    first = sync_run(day1, results, "2026-12-01", ledger, write_report=False)
    results2 = [run_account(a, str(out / "2026-12-02"), str(day2)) for a in accounts]
    second = sync_run(day2, results2, "2026-12-02", ledger, write_report=False)
    assert first.new > 0 and second.auto_resolved > 0             # late settlements closed by net-zero
