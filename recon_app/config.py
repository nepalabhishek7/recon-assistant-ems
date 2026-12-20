from __future__ import annotations

import os
import json
import re
from dataclasses import dataclass
from typing import Any

from .rules import FILTER_ACTIONS, check_transform

try:
    import yaml
except ImportError:
    yaml = None


CONFIG_FILE = "accounts.yaml"

REQUIRED_SIDE_FIELDS = ("file", "key_col", "amount_col")


@dataclass
class AppConfig:
    accounts: list[dict[str, Any]]


def _require(d: dict[str, Any], path: str, *fields: str) -> None:
    missing = [f for f in fields if not d.get(f)]
    if missing:
        raise ValueError(f"{path}: missing required field(s): {', '.join(missing)}")


def validate_account(account: dict[str, Any], index: int) -> None:
    """Validate a single account entry from accounts.yaml.

    Raises ValueError with a specific, human-readable message identifying
    exactly which account and which field is wrong, so a config mistake is
    caught immediately at startup instead of failing deep inside reports.py
    with a confusing pandas/KeyError traceback.
    """
    label = account.get("name") or account.get("folder") or f"accounts[{index}]"

    if not account.get("folder") and not account.get("name"):
        raise ValueError(f"Account at position {index}: must have at least 'name' or 'folder'.")

    date_offset = account.get("summary_date_offset_days", 1)
    if not isinstance(date_offset, int) or date_offset < 0:
        raise ValueError(f"Account '{label}': 'summary_date_offset_days' must be a whole number of days, zero or greater.")
    tolerance = account.get("amount_tolerance", 0)
    if isinstance(tolerance, bool) or not isinstance(tolerance, (int, float)) or tolerance < 0:
        raise ValueError(f"Account '{label}': 'amount_tolerance' must be a number, zero or greater.")
    success_values = account.get("summary_success_values", ["success", "complete", "0", "completed", "successful"])
    if not isinstance(success_values, list) or any(not isinstance(v, str) or not v.strip() for v in success_values):
        raise ValueError(f"Account '{label}': 'summary_success_values' must be a list of non-empty words/statuses.")

    track = account.get("ems_track_statuses", ["Success"])
    if not isinstance(track, list) or not track or any(not isinstance(v, str) or not v.strip() for v in track):
        raise ValueError(f"Account '{label}': 'ems_track_statuses' must be a list of status groups, e.g. [\"Success\"].")
    if not isinstance(account.get("ems_status_conflicts", True), bool):
        raise ValueError(f"Account '{label}': 'ems_status_conflicts' must be true or false.")

    for side_name in ("left", "right"):
        side = account.get(side_name)
        if not isinstance(side, dict):
            raise ValueError(f"Account '{label}': missing or invalid '{side_name}' section.")
        _require(side, f"Account '{label}' -> {side_name}", *REQUIRED_SIDE_FIELDS)

        date_col = side.get("date_col")
        if date_col is not None and not isinstance(date_col, str):
            raise ValueError(f"Account '{label}' -> {side_name}: 'date_col' must be a column name.")

        header_row = side.get("header_row", 1)
        if not isinstance(header_row, int) or header_row < 1:
            raise ValueError(
                f"Account '{label}' -> {side_name}: 'header_row' must be a positive integer, got {header_row!r}."
            )

        for rule in side.get("filters") or []:
            if "action" not in rule:
                raise ValueError(f"Account '{label}' -> {side_name}: filter is missing 'action': {rule}")
            if rule["action"] not in FILTER_ACTIONS:
                raise ValueError(
                    f"Account '{label}' -> {side_name}: unknown filter action '{rule['action']}'."
                )
            if "column" not in rule:
                raise ValueError(f"Account '{label}' -> {side_name}: filter is missing 'column': {rule}")
            if rule["action"] == "regex":
                try:
                    re.compile(str(rule.get("pattern", "")))
                except re.error as exc:
                    raise ValueError(f"Account '{label}' -> {side_name}: filter pattern is not valid: {exc}") from None

        for rule in side.get("transforms") or []:
            if "action" not in rule:
                raise ValueError(f"Account '{label}' -> {side_name}: transform is missing 'action': {rule}")
            problem = check_transform(rule)
            if problem:
                raise ValueError(f"Account '{label}' -> {side_name}: {problem}.")

        status_rules = side.get("status_rules")
        if status_rules is not None and not isinstance(status_rules, dict):
            raise ValueError(f"Account '{label}' -> {side_name}: 'status_rules' must be a mapping.")


def parse_config_text(text: str) -> dict[str, Any]:
    """Parse config text. JSON first (what the app writes), YAML if available."""
    try:
        raw = json.loads(text)
    except ValueError as json_error:
        if yaml is None:
            raise ValueError(f"The configuration is not valid JSON: {json_error}") from None
        try:
            raw = yaml.safe_load(text)
        except Exception as yaml_error:  # pragma: no cover - depends on PyYAML
            raise ValueError(f"The configuration could not be read: {yaml_error}") from None
    raw = raw or {}
    if not isinstance(raw, dict):
        raise ValueError("The configuration must contain an 'accounts' list.")
    return raw


def validate_accounts(accounts: Any) -> None:
    if not isinstance(accounts, list):
        raise ValueError("The configuration must contain an 'accounts' list.")
    errors: list[str] = []
    names: dict[str, int] = {}
    for idx, account in enumerate(accounts):
        try:
            if not isinstance(account, dict):
                raise ValueError(f"Account at position {idx}: must be a mapping.")
            validate_account(account, idx)
            key = account_name(account).strip().lower()
            if key in names:
                raise ValueError(f"Account name '{account_name(account)}' is used more than once.")
            names[key] = idx
        except ValueError as exc:
            errors.append(str(exc))
    if errors:
        raise ValueError(f"{len(errors)} problem(s) in the account settings:\n  - " + "\n  - ".join(errors))


def load_config(path: str = CONFIG_FILE) -> AppConfig:
    if not os.path.exists(path):
        return AppConfig(accounts=[])
    with open(path, "r", encoding="utf-8-sig") as fh:
        text = fh.read()
    raw = parse_config_text(text)
    accounts = raw.get("accounts", [])
    validate_accounts(accounts)
    return AppConfig(accounts=accounts)


def save_config(config: AppConfig, path: str = CONFIG_FILE) -> None:
    """Write the config as JSON (valid YAML too) via a temp file, so a crash
    mid-save can never leave a half-written settings file behind."""
    validate_accounts(config.accounts)
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump({"accounts": config.accounts}, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def account_name(account: dict[str, Any]) -> str:
    return str(account.get("name") or account.get("folder") or account.get("output_prefix") or "Account")


def output_prefix(account: dict[str, Any]) -> str:
    return str(account.get("output_prefix") or account_name(account))


def side_label(side: dict[str, Any], fallback: str) -> str:
    return str(side.get("label") or fallback)
