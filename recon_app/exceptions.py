"""Turn one account's reconciliation result into a list of trackable exceptions.

This is the bridge between the reconciliation engine and the Exception
Management System (``ems.py``). It runs inside ``run_account`` on the
DataFrames the matcher already produced, so nothing has to be re-read or
re-parsed from the Unrecon CSV afterwards, and it uses the account's own
settings (match column, amount column, status mapping) instead of a separate,
hard-coded list of partner column names.

Exception kinds:

    OURS_ONLY        on our side, not found on theirs
    THEIRS_ONLY      on their side, not found on ours
    AMOUNT_MISMATCH  matched pair whose amounts differ by more than the tolerance
    STATUS_CONFLICT  matched pair where one side says Success and the other doesn't

One-sided rows whose status is not in the account's ``ems_track_statuses``
(default: Success) are *expected* differences (a failed payment the partner
never saw) and are counted, not tracked. The counts are written into the file
so nothing disappears silently.
"""
from __future__ import annotations

import json
import os
import re
from datetime import datetime
from typing import Any

import numpy as np
import pandas as pd

from .io import find_col
from .matching import normalize_key
from .rules import has_status_mapping, normalize_status_series

EXCEPTIONS_FORMAT = 1
OURS_ONLY, THEIRS_ONLY = "OURS_ONLY", "THEIRS_ONLY"
AMOUNT_MISMATCH, STATUS_CONFLICT = "AMOUNT_MISMATCH", "STATUS_CONFLICT"
KIND_LABELS = {
    OURS_ONLY: "Only in ours",
    THEIRS_ONLY: "Only in theirs",
    AMOUNT_MISMATCH: "Amount mismatch",
    STATUS_CONFLICT: "Status conflict",
}
DEFAULT_TRACK_STATUSES = ["Success"]
DEFAULT_SUCCESS_WORDS = ["success", "complete", "0", "completed", "successful"]
MAX_RAW_COLUMNS = 40

_DATE_HINTS = ("date", "created", "time", "stamp", "posted", "settled")
_DATE_FORMATS = (
    "%Y-%m-%d %H:%M:%S.%f", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
    "%Y/%m/%d %H:%M:%S", "%Y/%m/%d",
    "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
    "%d-%m-%Y %H:%M:%S", "%d-%m-%Y", "%d-%b-%Y", "%d %b %Y",
    "%m/%d/%Y %H:%M:%S", "%m/%d/%Y",
)


# ── small helpers ────────────────────────────────────────────────────────────

def parse_date(value: Any) -> str | None:
    """Return YYYY-MM-DD for a date/datetime string, or None if it isn't one."""
    text = "" if value is None else str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return None
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}T.*", text):
        try:
            return datetime.fromisoformat(text.replace("Z", "+00:00")).strftime("%Y-%m-%d")
        except ValueError:
            return None
    return None


def amounts(series: pd.Series) -> pd.Series:
    """Amounts as floats; values that aren't numbers become NaN (not 0)."""
    text = series.astype(str).str.strip().str.replace(",", "", regex=False)
    negative = text.str.fullmatch(r"\(.*\)")
    text = text.str.strip("()")
    out = pd.to_numeric(text, errors="coerce")
    return out.where(~negative, -out)


def _num(value) -> float | None:
    return None if value is None or pd.isna(value) else round(float(value), 2)


def date_column(df: pd.DataFrame, side: dict[str, Any]) -> str | None:
    """The configured ``date_col``, else the first column that looks like and
    parses as a date. None when the report has no usable date."""
    configured = side.get("date_col")
    if configured:
        try:
            return find_col(df, configured)
        except KeyError:
            pass
    sample = df.head(20)
    for col in df.columns:
        name = str(col).strip().lower()
        if not any(h in name for h in _DATE_HINTS):
            continue
        values = [v for v in sample[col].tolist() if str(v).strip()]
        if values and sum(parse_date(v) is not None for v in values) >= max(1, len(values) // 2):
            return col
    return None


def status_groups(df: pd.DataFrame, side: dict[str, Any], account: dict[str, Any]) -> pd.Series | None:
    """Each row's status group (Success / Failure / …), or None if the side has no status."""
    if not side.get("status_col") or df.empty:
        return None
    col = find_col(df, side["status_col"])
    rules = side.get("status_rules")
    if has_status_mapping(rules):
        return normalize_status_series(df[col], rules).reset_index(drop=True)
    words = {str(w).strip().lower() for w in account.get("summary_success_values", DEFAULT_SUCCESS_WORDS)}
    raw = df[col].astype(str).str.strip()
    return raw.where(~raw.str.lower().isin(words), "Success").reset_index(drop=True)


def _raw_rows(df: pd.DataFrame) -> list[str]:
    cols = list(df.columns)[:MAX_RAW_COLUMNS]
    names = [str(c) for c in cols]
    return [json.dumps(dict(zip(names, ["" if v is None else str(v) for v in row])), ensure_ascii=False)
            for row in df[cols].fillna("").astype(object).to_numpy().tolist()]


def _blank(n):
    return pd.Series([None] * n, dtype=object)


# ── extraction ───────────────────────────────────────────────────────────────

def _one_sided(df, side, account, kind, side_name, track) -> tuple[list[dict], dict[str, int]]:
    if df.empty:
        return [], {}
    df = df.reset_index(drop=True)
    key_col = find_col(df, side["key_col"])
    refs = normalize_key(df[key_col])
    occ = refs.groupby(refs).cumcount()
    amt = amounts(df[find_col(df, side["amount_col"])])
    groups = status_groups(df, side, account)
    raw_status = df[find_col(df, side["status_col"])].astype(str) if side.get("status_col") else _blank(len(df))
    dcol = date_column(df, side)
    dates = df[dcol].map(parse_date) if dcol else _blank(len(df))
    raws = _raw_rows(df)

    items, skipped = [], {}
    for i in range(len(df)):
        group = None if groups is None else str(groups.iloc[i])
        if group is not None and group.lower() not in track:
            skipped[group] = skipped.get(group, 0) + 1
            continue
        ref = str(refs.iloc[i])
        if not ref or ref.lower() in ("nan", "none"):
            skipped["(blank reference)"] = skipped.get("(blank reference)", 0) + 1
            continue
        status = group if group is not None else ""
        items.append({
            "kind": kind, "side": side_name, "ref": ref, "occ": int(occ.iloc[i]),
            "raw_ref": str(df[key_col].iloc[i]),
            "amount": _num(amt.iloc[i]), "their_amount": None, "difference": None,
            "our_status": status if side_name == "ours" else "",
            "their_status": status if side_name == "theirs" else "",
            "raw_status": "" if raw_status.iloc[i] is None else str(raw_status.iloc[i]),
            "txn_date": dates.iloc[i],
            "raw": raws[i],
        })
    return items, skipped


def _paired(matched_left, matched_right, left, right, account, tolerance, conflicts, refs) -> list[dict]:
    """Amount mismatches and status conflicts among matched pairs (rows are aligned).
    `refs` is the normalised key of each matched_left row."""
    if matched_left.empty:
        return []
    ml, mr = matched_left.reset_index(drop=True), matched_right.reset_index(drop=True)
    left_key = find_col(ml, left["key_col"])
    lcol, rcol = find_col(ml, left["amount_col"]), find_col(mr, right["amount_col"])
    # Most pairs carry the identical amount text: only parse the ones that differ.
    differs = (ml[lcol].astype(str).str.strip() != mr[rcol].astype(str).str.strip()).to_numpy()
    amount_bad = pd.Series(False, index=ml.index)
    if differs.any():
        pos = np.flatnonzero(differs)
        d = (amounts(ml[lcol].iloc[pos]).fillna(0).to_numpy() - amounts(mr[rcol].iloc[pos]).fillna(0).to_numpy()).round(2)
        amount_bad.iloc[pos] = np.abs(d) > float(tolerance) + 1e-9

    og, tg = status_groups(ml, left, account), status_groups(mr, right, account)
    if conflicts and og is not None and tg is not None:
        status_bad = (og == "Success") != (tg == "Success")
    else:
        status_bad = pd.Series(False, index=ml.index)
    pick = amount_bad | status_bad
    if not pick.any():
        return []
    occ = refs.groupby(refs).cumcount()
    dcol = date_column(ml, left)
    idx = list(pick[pick].index)
    raws = _raw_rows(ml.loc[idx])
    ours = pd.Series(float("nan"), index=ml.index)
    theirs = pd.Series(float("nan"), index=ml.index)
    ours.loc[idx] = amounts(ml[lcol].loc[idx])
    theirs.loc[idx] = amounts(mr[rcol].loc[idx])
    diff = (ours.fillna(0) - theirs.fillna(0)).round(2)
    items = []
    for n, i in enumerate(idx):
        kind = AMOUNT_MISMATCH if amount_bad.iloc[i] else STATUS_CONFLICT
        items.append({
            "kind": kind, "side": "both", "ref": str(refs.iloc[i]), "occ": int(occ.iloc[i]),
            "raw_ref": str(ml[left_key].iloc[i]),
            "amount": _num(ours.iloc[i]), "their_amount": _num(theirs.iloc[i]),
            "difference": _num(diff.iloc[i]),
            "our_status": "" if og is None else str(og.iloc[i]),
            "their_status": "" if tg is None else str(tg.iloc[i]),
            "raw_status": "",
            "txn_date": parse_date(ml[dcol].iloc[i]) if dcol else None,
            "raw": raws[n],
        })
    return items


def extract_exceptions(account: dict[str, Any], matched_left: pd.DataFrame, matched_right: pd.DataFrame,
                       unmatched_left: pd.DataFrame, unmatched_right: pd.DataFrame) -> dict[str, Any]:
    """Everything the exception ledger needs from one account's run, as plain data."""
    from .config import account_name, output_prefix, side_label
    left, right = account["left"], account["right"]
    tolerance = float(account.get("amount_tolerance", 0) or 0)
    track = {str(s).strip().lower() for s in (account.get("ems_track_statuses") or DEFAULT_TRACK_STATUSES)}
    conflicts = bool(account.get("ems_status_conflicts", True))

    ours, skipped_ours = _one_sided(unmatched_left, left, account, OURS_ONLY, "ours", track)
    theirs, skipped_theirs = _one_sided(unmatched_right, right, account, THEIRS_ONLY, "theirs", track)
    refs = normalize_key(matched_left[find_col(matched_left, left["key_col"])]).reset_index(drop=True) \
        if not matched_left.empty else pd.Series([], dtype=object)
    paired = _paired(matched_left, matched_right, left, right, account, tolerance, conflicts, refs)
    matched_keys = sorted(set(refs.tolist()))
    return {
        "format": EXCEPTIONS_FORMAT,
        "account": account_name(account),
        "prefix": output_prefix(account),
        "left_label": side_label(left, "Our side"),
        "right_label": side_label(right, "Their side"),
        "generated": datetime.now().isoformat(timespec="seconds"),
        "tolerance": tolerance,
        "tracked_statuses": sorted(track),
        "items": ours + theirs + paired,
        "skipped": {"ours": skipped_ours, "theirs": skipped_theirs},
        "matched_keys": matched_keys,
    }


def write_exceptions(path: str, payload: dict[str, Any]) -> None:
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False)
    os.replace(tmp, path)


def load_exceptions(path: str) -> dict[str, Any]:
    with open(path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    if not isinstance(data, dict) or data.get("format") != EXCEPTIONS_FORMAT:
        raise ValueError(f"{os.path.basename(path)} is not an exceptions file this version understands.")
    return data
