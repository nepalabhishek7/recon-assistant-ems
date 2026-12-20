from __future__ import annotations

import re
from typing import Any, Callable

import numpy as np
import pandas as pd

from .io import find_col


# ── status ───────────────────────────────────────────────────────────────────

def normalize_status(value: object, rules: dict[str, Any] | None) -> str:
    if value is None or pd.isna(value) or str(value).strip() == "":
        return "Not Found"
    if not rules:
        return str(value).strip()
    text = str(value).strip()
    low = text.lower()
    for group, values in (rules.get("groups") or {}).items():
        if low in {str(v).lower() for v in values}:
            return str(group)
    if low in {str(v).lower() for v in rules.get("success_values", [])}:
        return "Success"
    if low in {str(v).lower() for v in rules.get("timeout_values", [])}:
        return "Timeout"
    if low in {str(v).lower() for v in rules.get("failure_values", [])}:
        return "Failure"
    return str(rules.get("default", "Failure"))


def normalize_status_series(values: pd.Series, rules: dict[str, Any] | None) -> pd.Series:
    """normalize_status for a whole column, worked out once per distinct value.

    Reports have a handful of status words across many rows, so this is far
    cheaper than calling normalize_status row by row."""
    if values.empty:
        return pd.Series([], index=values.index, dtype=object)
    codes, uniques = pd.factorize(values, use_na_sentinel=True)
    mapped = np.array([normalize_status(v, rules) for v in uniques] + ["Not Found"], dtype=object)
    return pd.Series(mapped[codes], index=values.index, dtype=object)   # code -1 (missing) -> last slot


def has_status_mapping(rules: dict[str, Any] | None) -> bool:
    """True when the rules actually map some words (not just a default)."""
    if not rules:
        return False
    return bool(rules.get("groups") or rules.get("success_values")
                or rules.get("timeout_values") or rules.get("failure_values"))


# ── transforms (preparing the match column) ──────────────────────────────────
#
# "Source" transforms read one column and write the result to `target`
# (default: the same column). They are the reference-extraction toolkit:
#
#   extract_after_marker  REQ-ACCTB-400123      marker "ACCTB-"     -> 400123
#   strip_prefix          TX-12000              prefix "TX-"        -> 12000
#   strip_suffix          12000-01              suffix "-01"        -> 12000
#   regex_extract         POS REF TX-12000 OK   pattern TX-(\d+)    -> 12000
#   split_part            ORD|5512|WEB          "|", part 2         -> 5512
#   digits_only           RRN: 0012-3456        (no options)        -> 00123456
#   replace_text          12 000                find " " replace "" -> 12000
#   upper                 ab12                  (no options)        -> AB12
#
# first_non_empty takes the first non-blank value across several columns, and
# clean_spaces removes non-breaking / zero-width spaces in place.

SOURCE_TRANSFORMS = ("extract_after_marker", "strip_prefix", "strip_suffix", "regex_extract",
                     "split_part", "digits_only", "replace_text", "upper")
TRANSFORM_ACTIONS = SOURCE_TRANSFORMS + ("first_non_empty", "clean_spaces")

# required fields per action (target is always optional)
TRANSFORM_FIELDS = {
    "extract_after_marker": ("source", "marker"),
    "strip_prefix": ("source", "prefix"),
    "strip_suffix": ("source", "suffix"),
    "regex_extract": ("source", "pattern"),
    "split_part": ("source", "delimiter", "index"),
    "digits_only": ("source",),
    "replace_text": ("source", "find"),
    "upper": ("source",),
    "first_non_empty": ("sources", "target"),
    "clean_spaces": ("column",),
}

FILTER_ACTIONS = ("equals", "not_prefix", "not_in", "amount_lt", "regex", "non_empty")


def check_transform(rule: dict[str, Any]) -> str:
    """'' if the rule is usable, otherwise a plain-language problem."""
    action = rule.get("action")
    if action not in TRANSFORM_FIELDS:
        return f"unknown transform action '{action}'"
    missing = [f for f in TRANSFORM_FIELDS[action] if rule.get(f) in (None, "", [])]
    if missing:
        return f"transform '{action}' is missing: {', '.join(missing)}"
    if action == "regex_extract":
        try:
            compiled = re.compile(str(rule["pattern"]))
        except re.error as exc:
            return f"regex_extract pattern is not valid: {exc}"
        group = rule.get("group")
        if group not in (None, ""):
            if not isinstance(group, int) or group < 0 or group > compiled.groups:
                return f"regex_extract group must be a whole number from 0 to {compiled.groups}"
    if action == "split_part":
        idx = rule.get("index")
        if not isinstance(idx, int) or idx == 0:
            return "split_part index must be a whole number other than 0 (1 = first part, -1 = last)"
    if action == "first_non_empty" and not isinstance(rule.get("sources"), list):
        return "first_non_empty 'sources' must be a list of columns"
    return ""


def value_function(rule: dict[str, Any]) -> Callable[[str], str]:
    """The per-value function of a source transform (input already stripped)."""
    action = rule["action"]
    if action == "extract_after_marker":
        marker = str(rule["marker"])
        up = marker.upper()
        return lambda t: t[t.upper().find(up) + len(marker):] if up in t.upper() else ""
    if action == "strip_prefix":
        prefix = str(rule["prefix"])
        return lambda t: t[len(prefix):] if t.upper().startswith(prefix.upper()) else t
    if action == "strip_suffix":
        suffix = str(rule["suffix"])
        return lambda t: t[:-len(suffix)] if suffix and t.upper().endswith(suffix.upper()) else t
    if action == "regex_extract":
        pattern = re.compile(str(rule["pattern"]))
        group = rule.get("group")
        group = (1 if pattern.groups else 0) if group in (None, "") else int(group)

        def extract(t, _p=pattern, _g=group):
            m = _p.search(t)
            return (m.group(_g) or "") if m else ""
        return extract
    if action == "split_part":
        delim, idx = str(rule["delimiter"]), int(rule["index"])
        pos = idx - 1 if idx > 0 else idx

        def part(t, _d=delim, _i=pos):
            parts = t.split(_d)
            try:
                return parts[_i].strip()
            except IndexError:
                return ""
        return part
    if action == "digits_only":
        return lambda t: "".join(ch for ch in t if ch.isdigit())
    if action == "replace_text":
        find, repl = str(rule["find"]), str(rule.get("replace", "") or "")
        return lambda t: t.replace(find, repl)
    if action == "upper":
        return lambda t: t.upper()
    raise ValueError(f"Not a single-column transform: {action}")


def _text(value) -> str:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    return str(value).strip()


def transform_inputs(rule: dict[str, Any]) -> list[str]:
    action = rule.get("action")
    if action in SOURCE_TRANSFORMS:
        return [str(rule.get("source", ""))]
    if action == "first_non_empty":
        return [str(s) for s in rule.get("sources") or []]
    if action == "clean_spaces":
        return [str(rule.get("column", ""))]
    return []


def transform_output(rule: dict[str, Any]) -> str:
    action = rule.get("action")
    if action in SOURCE_TRANSFORMS:
        return str(rule.get("target") or rule.get("source") or "")
    if action == "first_non_empty":
        return str(rule.get("target") or "")
    return ""


def apply_transforms(df: pd.DataFrame, transforms: list[dict[str, Any]] | None) -> pd.DataFrame:
    out = df.copy()
    for rule in transforms or []:
        problem = check_transform(rule)
        if problem:
            raise ValueError(problem[0].upper() + problem[1:])
        action = rule["action"]
        if action in SOURCE_TRANSFORMS:
            source = find_col(out, rule["source"])
            target = rule.get("target") or source
            fn = value_function(rule)
            out[target] = out[source].map(lambda v, _f=fn: _f(_text(v)))
        elif action == "first_non_empty":
            cols = [find_col(out, s) for s in rule["sources"]]
            result = out[cols[0]].map(_text)
            for col in cols[1:]:
                nxt = out[col].map(_text)
                result = result.where(result != "", nxt)
            out[rule["target"]] = result
        elif action == "clean_spaces":
            col = find_col(out, rule["column"])
            out[col] = out[col].astype(str).str.replace("\xa0", " ", regex=False).str.replace("​", "", regex=False).str.strip()
    return out


# ── filters ──────────────────────────────────────────────────────────────────

def apply_filters(df: pd.DataFrame, filters: list[dict[str, Any]] | None) -> pd.DataFrame:
    out = df.copy()
    for rule in filters or []:
        action = rule.get("action")
        col = find_col(out, rule["column"])
        series = out[col].astype(str).str.strip()
        if action == "equals":
            out = out[series.str.lower() == str(rule["value"]).lower()]
        elif action == "not_prefix":
            out = out[~series.str.upper().str.startswith(str(rule["prefix"]).upper())]
        elif action == "not_in":
            values = [str(v).lower() for v in rule.get("values", [])]
            out = out[~series.str.lower().isin(values) & out[col].notna()]
        elif action == "amount_lt":
            out = out[pd.to_numeric(out[col], errors="coerce").fillna(0) < float(rule["value"])]
        elif action == "regex":
            out = out[series.str.match(str(rule["pattern"]), na=False)]
        elif action == "non_empty":
            out = out[series.ne("") & out[col].notna()]
        else:
            raise ValueError(f"Unknown filter action: {action}")
    return out.reset_index(drop=True)


def required_source_columns(side: dict[str, Any]) -> list[str]:
    """Columns that must exist in the raw report for this side. A column that an
    earlier transform creates (e.g. match_ref) is not expected in the file."""
    created: set[str] = set()
    needed: list[str] = []

    def need(col):
        if col and str(col).strip() and str(col).strip().lower() not in created:
            needed.append(str(col))

    for t in side.get("transforms") or []:
        for col in transform_inputs(t):
            need(col)
        out = transform_output(t)
        if out:
            created.add(out.strip().lower())
    for f in side.get("filters") or []:
        need(f.get("column"))
    for key in ("key_col", "amount_col", "status_col"):
        need(side.get(key))
    result, seen = [], set()
    for col in needed:
        low = col.strip().lower()
        if low not in seen:
            seen.add(low)
            result.append(col)
    return result


def key_origin(side: dict[str, Any]) -> list[str]:
    """The raw column(s) the match column is built from (for previews)."""
    key = str(side.get("key_col", "")).strip().lower()
    origin = [side.get("key_col", "")]
    for t in side.get("transforms") or []:
        if transform_output(t).strip().lower() == key and key:
            inputs = transform_inputs(t)
            if not (len(inputs) == 1 and inputs[0].strip().lower() == key):
                origin = inputs
    return [str(c) for c in origin if c]
