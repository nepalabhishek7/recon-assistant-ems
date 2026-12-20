"""'Test matching': run one account's extraction on its real files and report
how well the two sides' references line up, without writing any results.

Used by the Accounts page so a rule can be checked before it is saved."""
from __future__ import annotations

import os
from dataclasses import dataclass, field

import pandas as pd

from .config import side_label
from .io import find_col, read_table_report
from .matching import normalize_key
from .rules import apply_filters, apply_transforms, key_origin

SAMPLE_ROWS = 12


@dataclass
class SidePreview:
    label: str
    path: str = ""
    error: str = ""
    rows_read: int = 0
    rows_kept: int = 0             # after filters
    rejected: int = 0
    empty_keys: int = 0
    duplicate_keys: int = 0
    origin: list = field(default_factory=list)      # raw column(s) the key is built from
    samples: list = field(default_factory=list)     # [(original, match key)]
    keys: pd.Series | None = None                   # normalised keys of kept rows

    @property
    def ok(self) -> bool:
        return not self.error


@dataclass
class AccountPreview:
    left: SidePreview
    right: SidePreview
    matched_keys: int = 0
    left_only: list = field(default_factory=list)   # example keys only on our side
    right_only: list = field(default_factory=list)

    @property
    def rate(self) -> float:
        n = self.left.keys.nunique() if self.left.keys is not None else 0
        return self.matched_keys / n * 100 if n else 0.0


def preview_side(side: dict, path: str, fallback_label: str) -> SidePreview:
    out = SidePreview(label=side_label(side, fallback_label), path=path)
    if not path or not os.path.isfile(path):
        out.error = "Report file not found."
        return out
    try:
        raw, rep = read_table_report(path, int(side.get("header_row", 1)))
        out.rows_read, out.rejected = rep.rows_read, rep.rejected_count
        out.origin = key_origin(side)
        df = raw.copy()
        origin_cols = [find_col(df, c) for c in out.origin if c.strip().lower() in {x.lower() for x in df.columns}]
        if origin_cols:
            df["__original__"] = df[origin_cols].astype(str).agg(" | ".join, axis=1)
        df = apply_transforms(df, side.get("transforms"))
        df = apply_filters(df, side.get("filters"))
        key_col = find_col(df, side["key_col"])
    except (KeyError, ValueError) as exc:
        out.error = str(exc).strip("'\"")
        return out
    out.rows_kept = len(df)
    keys = df[key_col].astype(str).str.strip()
    out.empty_keys = int((keys == "").sum())
    norm = normalize_key(keys[keys != ""])
    out.duplicate_keys = int(norm.duplicated().sum())
    out.keys = norm
    original = df["__original__"] if "__original__" in df.columns else keys
    # Show rows where the rule changed something first, then the rest.
    pairs = list(zip(original.astype(str), keys))
    changed = [p for p in pairs if p[0] != p[1]]
    out.samples = (changed + [p for p in pairs if p[0] == p[1]])[:SAMPLE_ROWS]
    return out


def preview_account(account: dict, left_path: str, right_path: str) -> AccountPreview:
    left = preview_side(account["left"], left_path, "Our side")
    right = preview_side(account["right"], right_path, "Their side")
    result = AccountPreview(left, right)
    if left.ok and right.ok and left.keys is not None and right.keys is not None:
        ours, theirs = set(left.keys), set(right.keys)
        result.matched_keys = len(ours & theirs)
        result.left_only = sorted(ours - theirs)[:8]
        result.right_only = sorted(theirs - ours)[:8]
    return result
