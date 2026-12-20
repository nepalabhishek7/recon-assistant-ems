from __future__ import annotations

from typing import Any

import pandas as pd

from .io import find_col
from .rules import normalize_status_series


def to_amount(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0)


def side_totals(df: pd.DataFrame, side: dict[str, Any]) -> pd.DataFrame:
    amount_col = find_col(df, side["amount_col"])
    amount = to_amount(df[amount_col])
    status_col_name = side.get("status_col")
    if not status_col_name:
        return pd.DataFrame(
            [["All Transactions", len(df), f"{amount.sum():,.2f}"], ["TOTAL", len(df), f"{amount.sum():,.2f}"]],
            columns=["Status", "Count", "Amount"],
        )
    status_col = find_col(df, status_col_name)
    data = pd.DataFrame({
        "Status": normalize_status_series(df[status_col], side.get("status_rules")),
        "Amount": amount,
    })
    grouped = data.groupby("Status").agg(Count=("Status", "count"), Amount=("Amount", "sum")).reset_index()
    order = {"Success": 0, "Failure": 1, "Timeout": 2, "Not Found": 3}
    grouped["_order"] = grouped["Status"].map(order).fillna(9)
    grouped = grouped.sort_values("_order").drop(columns="_order").reset_index(drop=True)
    total = pd.DataFrame([["TOTAL", grouped["Count"].sum(), grouped["Amount"].sum()]], columns=grouped.columns)
    result = pd.concat([grouped, total], ignore_index=True)
    result["Amount"] = result["Amount"].map(lambda value: f"{float(value):,.2f}")
    return result


def recon_summary(matched_left: pd.DataFrame, matched_right: pd.DataFrame, left: dict[str, Any], right: dict[str, Any]) -> pd.DataFrame:
    left_status_col = find_col(matched_left, left["status_col"]) if left.get("status_col") else None
    left_amount_col = find_col(matched_left, left["amount_col"])
    right_amount_col = find_col(matched_right, right["amount_col"])
    right_status_col = find_col(matched_right, right["status_col"]) if right.get("status_col") else None

    left_status = (
        normalize_status_series(matched_left[left_status_col], left.get("status_rules"))
        if left_status_col else pd.Series(["Success"] * len(matched_left))
    )

    # NOTE: "Row" is a counting helper column (always 1 per row), used purely so
    # we have something to .count() in the groupby below. It is NOT a duplicate
    # of the amount columns — kept separate and clearly named to avoid confusion.
    data = {
        "Our Status": left_status,
        "Row": 1,
        "Our Amount": to_amount(matched_left[left_amount_col]),
        "Their Amount": to_amount(matched_right[right_amount_col]),
    }
    if right_status_col:
        data["Their Status"] = normalize_status_series(matched_right[right_status_col], right.get("status_rules"))
        df = pd.DataFrame(data)
        grouped = df.groupby(["Our Status", "Their Status"]).agg(
            Count=("Row", "count"),
            Our_Amount=("Our Amount", "sum"),
            Their_Amount=("Their Amount", "sum"),
        ).reset_index()
        total = pd.DataFrame([["TOTAL", "", grouped["Count"].sum(), grouped["Our_Amount"].sum(), grouped["Their_Amount"].sum()]], columns=grouped.columns)
    else:
        df = pd.DataFrame(data)
        grouped = df.groupby("Our Status").agg(
            Count=("Row", "count"),
            Our_Amount=("Our Amount", "sum"),
            Their_Amount=("Their Amount", "sum"),
        ).reset_index()
        total = pd.DataFrame([["TOTAL", grouped["Count"].sum(), grouped["Our_Amount"].sum(), grouped["Their_Amount"].sum()]], columns=grouped.columns)

    for col in grouped.columns:
        if "Amount" in col:
            grouped[col] = grouped[col].map(lambda value: f"{float(value):,.2f}")
            total[col] = total[col].map(lambda value: f"{float(value):,.2f}")
    return pd.concat([grouped, total], ignore_index=True)


MISMATCH_COLUMNS = ["Reference", "Our Amount", "Their Amount", "Difference", "Our Status", "Their Status"]


def amount_mismatches(matched_left: pd.DataFrame, matched_right: pd.DataFrame, left_key: str,
                      left: dict[str, Any], right: dict[str, Any], tolerance: float = 0.0) -> pd.DataFrame:
    """Matched pairs whose amounts differ by more than `tolerance`.

    The rows of matched_left and matched_right are aligned pair by pair (see
    first_occurrence_match), so the comparison is a plain vectorised subtraction.
    Amounts are compared in cents to avoid floating-point noise."""
    if matched_left.empty:
        return pd.DataFrame(columns=MISMATCH_COLUMNS)
    ours = to_amount(matched_left[find_col(matched_left, left["amount_col"])]).reset_index(drop=True)
    theirs = to_amount(matched_right[find_col(matched_right, right["amount_col"])]).reset_index(drop=True)
    diff = (ours - theirs).round(2)
    mask = diff.abs() > float(tolerance) + 1e-9
    if not mask.any():
        return pd.DataFrame(columns=MISMATCH_COLUMNS)

    def status(df, side):
        if not side.get("status_col"):
            return pd.Series([""] * len(df))
        col = find_col(df, side["status_col"])
        return normalize_status_series(df[col], side.get("status_rules")).reset_index(drop=True)

    out = pd.DataFrame({
        "Reference": matched_left[left_key].reset_index(drop=True),
        "Our Amount": ours,
        "Their Amount": theirs,
        "Difference": diff,
        "Our Status": status(matched_left, left),
        "Their Status": status(matched_right, right),
    })[mask.to_numpy()]
    return out.sort_values("Difference", key=lambda s: s.abs(), ascending=False).reset_index(drop=True)


def normalize_key(series: pd.Series) -> pd.Series:
    """Strip surrounding whitespace, and strip ANY number of leading zeros
    from keys that are purely numeric.

    FIX: reference keys sometimes differ only by leading zeros between the
    two sides -- e.g. one side keeps "021203341484" (from a text/transform
    pipeline) while the other side stores "21203341484" (leading zeros lost
    because the value passed through a numeric cell/column upstream, e.g.
    in Excel). Since matching is exact-string, these were never equal and
    silently landed in Unrecon even though they refer to the same
    transaction. Only purely-numeric keys are touched -- alphanumeric keys
    (e.g. containing letters) are left completely untouched, so this can't
    accidentally merge unrelated non-numeric reference formats.
    """
    stripped = series.astype(str).str.strip()
    is_numeric = stripped.str.fullmatch(r"0*\d+")
    normalized = stripped.where(~is_numeric, stripped.str.lstrip("0"))
    # A value that was ALL zeros (e.g. "000") would lstrip to "" -- restore
    # a single "0" in that edge case instead of losing the key entirely.
    normalized = normalized.mask(is_numeric & (normalized == ""), "0")
    return normalized


def first_occurrence_match(
    left_df: pd.DataFrame, right_df: pd.DataFrame, left_key: str, right_key: str
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Match rows between left and right by key, including legitimate duplicate keys.

    FIX (replaces old "first occurrence only" behaviour):
    If a key value appears more than once on a side (e.g. a genuinely repeated
    transaction reference), the old version matched only the *first* occurrence
    of that key and treated every additional occurrence as unreconciled — even
    when a real counterpart existed for it. That silently inflated the
    "unmatched" exception list for any account with legitimate duplicate keys.

    This version matches occurrence-by-occurrence: the 1st left row with a given
    key pairs with the 1st right row with that key, the 2nd with the 2nd, and so
    on. If one side has more occurrences of a key than the other, only the extra
    occurrences are left unmatched — which correctly reflects a real quantity
    mismatch instead of an artificial one.

    Returns (matched_left, matched_right, unmatched_left, unmatched_right),
    same shape/contract as before — existing callers do not need to change.
    """
    left = left_df.copy().reset_index(drop=True)
    right = right_df.copy().reset_index(drop=True)
    left["_key"] = normalize_key(left[left_key])
    right["_key"] = normalize_key(right[right_key])

    # Occurrence index per key, per side (0, 1, 2, ... for repeats of the same key)
    left["_occ"] = left.groupby("_key").cumcount()
    right["_occ"] = right.groupby("_key").cumcount()

    # Pair (key, occurrence) on both sides. MultiIndex.isin is vectorised; the old
    # version built Python tuples for every row, which was slow on big reports.
    left_pairs = pd.MultiIndex.from_arrays([left["_key"], left["_occ"]])
    right_pairs = pd.MultiIndex.from_arrays([right["_key"], right["_occ"]])
    is_matched_left = left_pairs.isin(right_pairs)
    is_matched_right = right_pairs.isin(left_pairs)

    helper_cols = {"_key", "_occ"}
    left_cols = [c for c in left.columns if c not in helper_cols]
    right_cols = [c for c in right.columns if c not in helper_cols]

    # Preserve a stable, sensible row order on the matched side: order matched
    # pairs by (key, occurrence) so left/right line up correctly when later
    # written side-by-side in the report.
    matched_left_sorted = left[is_matched_left].sort_values(["_key", "_occ"])
    matched_right_sorted = right[is_matched_right].sort_values(["_key", "_occ"])

    matched_left = matched_left_sorted[left_cols].reset_index(drop=True)
    matched_right = matched_right_sorted[right_cols].reset_index(drop=True)
    unmatched_left = left[~is_matched_left][left_cols].reset_index(drop=True)
    unmatched_right = right[~is_matched_right][right_cols].reset_index(drop=True)
    return matched_left, matched_right, unmatched_left, unmatched_right
