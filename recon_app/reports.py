from __future__ import annotations

import json
import os
import time
from typing import Any

import pandas as pd

from .config import account_name, output_prefix, side_label
from .exceptions import extract_exceptions, write_exceptions
from .io import ReadReport, find_col, read_table_report, resolve_file, write_block_csv
from .matching import amount_mismatches, first_occurrence_match, recon_summary, side_totals
from .rules import apply_filters, apply_transforms

SUMMARY_FORMAT = 1


def _cells(df):
    """DataFrame -> list of row lists (fast; replaces per-cell df.at lookups)."""
    return df.fillna("").astype(object).to_numpy().tolist()


def append_two_tables(rows, title_left, left_df, title_right, right_df):
    left_cols = list(left_df.columns)
    right_cols = list(right_df.columns)
    rows.append([title_left] + [""] * max(len(left_cols) - 1, 0) + ["---"] + [title_right] + [""] * max(len(right_cols) - 1, 0))
    rows.append(left_cols + ["---"] + right_cols)
    left_rows, right_rows = _cells(left_df), _cells(right_df)
    left_blank, right_blank = [""] * len(left_cols), [""] * len(right_cols)
    for idx in range(max(len(left_rows), len(right_rows))):
        rows.append((left_rows[idx] if idx < len(left_rows) else left_blank) + [""]
                    + (right_rows[idx] if idx < len(right_rows) else right_blank))
    rows.append([])


def append_side_by_side(rows, left_df, right_df, left_label, right_label):
    # Same layout as append_two_tables; argument order kept for existing callers.
    append_two_tables(rows, left_label, left_df, right_label, right_df)


def append_table(rows, title, df):
    rows.append([title] + [""] * max(len(df.columns) - 1, 0))
    rows.append(list(df.columns))
    rows.extend(_cells(df))
    rows.append([])


class Cancelled(Exception):
    """Raised when the operator cancels a run."""


def _step(progress, should_cancel, text):
    if should_cancel is not None and should_cancel():
        raise Cancelled()
    if progress is not None:
        progress(text)


def load_side(account_dir, side, file_path=None) -> tuple[pd.DataFrame, ReadReport]:
    source_path = file_path or resolve_file(side["file"], account_dir)
    df, report = read_table_report(source_path, int(side.get("header_row", 1)))
    df = apply_transforms(df, side.get("transforms"))
    df = apply_filters(df, side.get("filters"))
    return df, report


def validate_side(df, side, label):
    required = [side["key_col"], side["amount_col"]]
    if side.get("status_col"):
        required.append(side["status_col"])
    for col in required:
        try:
            find_col(df, col)
        except KeyError as exc:
            raise KeyError(f"{label}: {exc}") from exc


def _table(df: pd.DataFrame) -> dict:
    return {"columns": [str(c) for c in df.columns], "data": _cells(df)}


def _side_info(side: dict) -> dict:
    """What the summary needs to know about a side, saved with the results so a
    later summary rebuild doesn't depend on the settings still being the same."""
    return {k: side[k] for k in ("label", "key_col", "amount_col", "status_col", "status_rules") if k in side}


def write_rejected(path: str, reports: list[tuple[str, ReadReport]]) -> int:
    rows, total = [["Side", "Row in file", "Reason", "Cells…"]], 0
    for label, rep in reports:
        for line, reason, cells in rep.rejected:
            rows.append([label, line, reason] + list(cells))
            total += 1
    if total:
        write_block_csv(path, rows)
    return total


def run_account(account, root, output_dir=None, input_paths=None, progress=None, should_cancel=None):
    folder = account["folder"]
    account_dir = folder if os.path.isabs(folder) else os.path.join(root, folder)
    left = account["left"]
    right = account["right"]
    left_label = side_label(left, "Our side")
    right_label = side_label(right, "Their side")
    prefix = output_prefix(account)
    tolerance = float(account.get("amount_tolerance", 0) or 0)

    started = time.perf_counter()
    input_paths = input_paths or {}
    _step(progress, should_cancel, f"Reading {left_label} report (1/2)")
    left_df, left_rep = load_side(account_dir, left, input_paths.get("left"))
    _step(progress, should_cancel, f"Reading {right_label} report (2/2)")
    right_df, right_rep = load_side(account_dir, right, input_paths.get("right"))
    validate_side(left_df, left, left_label)
    validate_side(right_df, right, right_label)
    _step(progress, should_cancel, "Matching transactions")

    left_key = find_col(left_df, left["key_col"])
    right_key = find_col(right_df, right["key_col"])
    matched_left, matched_right, unmatched_left, unmatched_right = first_occurrence_match(left_df, right_df, left_key, right_key)

    left_summary = side_totals(left_df, left)
    right_summary = side_totals(right_df, right)
    matched_summary = recon_summary(matched_left, matched_right, left, right)
    left_unrecon = side_totals(unmatched_left, left)
    right_unrecon = side_totals(unmatched_right, right)
    mismatches = amount_mismatches(matched_left, matched_right, left_key, left, right, tolerance)

    _step(progress, should_cancel, "Writing reports")
    target_dir = output_dir or account_dir
    recon_path = os.path.join(target_dir, f"{prefix}_Recon.csv")
    unrecon_path = os.path.join(target_dir, f"{prefix}_Unrecon.csv")
    rejected_path = os.path.join(target_dir, f"{prefix}_Rejected.csv")
    summary_path = os.path.join(target_dir, f"{prefix}_summary.json")
    exceptions_path = os.path.join(target_dir, f"{prefix}_exceptions.json")

    mismatch_view = mismatches.copy()
    for col in ("Our Amount", "Their Amount", "Difference"):
        mismatch_view[col] = mismatch_view[col].map(lambda v: f"{float(v):,.2f}")

    recon_rows = []
    append_side_by_side(recon_rows, matched_left, matched_right, left_label, right_label)
    append_two_tables(recon_rows, "OUR SIDE SUMMARY", left_summary, f"{right_label.upper()} SUMMARY", right_summary)
    append_table(recon_rows, "RECON MATRIX", matched_summary)
    if not mismatches.empty:
        append_table(recon_rows, "AMOUNT MISMATCHES", mismatch_view)
    write_block_csv(recon_path, recon_rows)

    unrecon_rows = []
    append_side_by_side(unrecon_rows, unmatched_left, unmatched_right, f"{left_label} Exclusive", f"{right_label} Exclusive")
    append_two_tables(unrecon_rows, "OUR SIDE UNRECON", left_unrecon, f"{right_label.upper()} UNRECON", right_unrecon)
    write_block_csv(unrecon_path, unrecon_rows)

    rejected = write_rejected(rejected_path, [(left_label, left_rep), (right_label, right_rep)])
    if not rejected and os.path.exists(rejected_path):
        os.remove(rejected_path)          # stale file from an earlier run into the same folder
    notes = [f"{left_label}: {n}" for n in left_rep.notes()] + [f"{right_label}: {n}" for n in right_rep.notes()]

    # Hand-off to the exception ledger: every exception as structured data.
    exc_payload = extract_exceptions(account, matched_left, matched_right, unmatched_left, unmatched_right)
    write_exceptions(exceptions_path, exc_payload)
    by_kind: dict[str, int] = {}
    for item in exc_payload["items"]:
        by_kind[item["kind"]] = by_kind.get(item["kind"], 0) + 1

    result = {
        "name": prefix,
        "account": account_name(account),
        "matched": len(matched_left),
        "left_unmatched": len(unmatched_left),
        "right_unmatched": len(unmatched_right),
        "left_total": len(left_df),
        "right_total": len(right_df),
        "amount_mismatches": len(mismatches),
        "mismatch_amount": round(float(mismatches["Difference"].abs().sum()), 2) if len(mismatches) else 0.0,
        "rejected": rejected,
        "notes": notes,
        "recon_csv": recon_path,
        "unrecon_csv": unrecon_path,
        "rejected_csv": rejected_path if rejected else "",
        "summary_json": summary_path,
        "exceptions_json": exceptions_path,
        "exceptions": len(exc_payload["items"]),
        "exceptions_by_kind": by_kind,
        "seconds": round(time.perf_counter() - started, 1),
    }

    # Structured copy of every summary table: the Excel summary reads this
    # instead of re-reading and re-parsing the (potentially huge) Recon CSV.
    payload = {
        "format": SUMMARY_FORMAT,
        "account": account_name(account),
        "prefix": prefix,
        "left_label": left_label,
        "right_label": right_label,
        "date_offset_days": account.get("summary_date_offset_days"),
        "success_values": account.get("summary_success_values"),
        "left": _side_info(left),
        "right": _side_info(right),
        "tables": {
            "left_summary": _table(left_summary),
            "right_summary": _table(right_summary),
            "matrix": _table(matched_summary),
            "left_unrecon": _table(left_unrecon),
            "right_unrecon": _table(right_unrecon),
            "mismatches": _table(mismatches),
        },
        "result": {k: v for k, v in result.items() if k not in ("recon_csv", "unrecon_csv", "rejected_csv", "summary_json", "exceptions_json")},
        "read": {"left": left_rep.as_dict(), "right": right_rep.as_dict()},
    }
    with open(summary_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=1, default=str)
    return result
