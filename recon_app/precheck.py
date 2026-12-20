"""Pre-run check: are the reports there, readable, and do they have the columns the account needs?"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from .config import account_name, side_label
from .io import read_header, resolve_file
from .rules import required_source_columns

OK, WARN, ERROR = "ok", "warn", "error"


@dataclass
class SideCheck:
    path: str = ""
    problem: str = ""        # blank when fine
    note: str = ""           # non-blocking remark


@dataclass
class AccountCheck:
    level: str = OK
    message: str = "Ready"
    left: SideCheck = field(default_factory=SideCheck)
    right: SideCheck = field(default_factory=SideCheck)


def account_dir(account: dict, reports_root: str) -> str:
    folder = str(account.get("folder", ""))
    return folder if os.path.isabs(folder) else os.path.join(reports_root, folder)


def find_files(account: dict, reports_root: str) -> tuple[str, str]:
    """Locate both report files in the account folder. '' if not found."""
    base = account_dir(account, reports_root)
    found = []
    for key in ("left", "right"):
        try:
            found.append(resolve_file(account[key]["file"], base))
        except (FileNotFoundError, OSError):
            found.append("")
    return found[0], found[1]


def quick_check(account: dict, left_path: str, right_path: str) -> AccountCheck:
    """Instant checks only (file exists, not empty, supported type)."""
    result = AccountCheck()
    problems = []
    for key, path, fallback in (("left", left_path, "Our side"), ("right", right_path, "Their side")):
        side = getattr(result, key)
        label = side_label(account[key], fallback)
        side.path = path
        if not path:
            side.problem = f"{label} report not found"
        elif not Path(path).is_file():
            side.problem = f"{label} report not found"
        elif Path(path).suffix.lower() not in (".csv", ".xlsx", ".xls"):
            side.problem = f"{label} report must be CSV or Excel"
        elif Path(path).stat().st_size == 0:
            side.problem = f"{label} report is empty"
        if side.problem:
            problems.append(side.problem)
    if problems:
        result.level, result.message = ERROR, "; ".join(problems)
    return result


def column_check(account: dict, result: AccountCheck) -> AccountCheck:
    """Reads only the header row of each report and compares it with what the account needs."""
    if result.level == ERROR:
        return result
    problems, notes = [], []
    for key, fallback in (("left", "Our side"), ("right", "Their side")):
        side, cfg = getattr(result, key), account[key]
        label = side_label(cfg, fallback)
        try:
            header = read_header(side.path, int(cfg.get("header_row", 1)))
        except ValueError as exc:  # our own plain-language reading errors
            side.problem = f"{label} report: {exc}"
            problems.append(side.problem)
            continue
        except Exception as exc:  # unreadable / corrupt
            side.problem = f"{label} report could not be read ({type(exc).__name__})"
            problems.append(side.problem)
            continue
        if header is None:
            side.note = "columns not checked for this file type"
            notes.append(f"{label}: columns not checked")
            continue
        have = {h.strip().lower() for h in header}
        missing = [c for c in required_source_columns(cfg) if c.strip().lower() not in have]
        if missing:
            side.problem = f"{label} report is missing column(s): " + ", ".join(missing)
            problems.append(side.problem)
    if problems:
        result.level, result.message = ERROR, "; ".join(problems)
    elif notes:
        result.level, result.message = WARN, "Ready (" + "; ".join(notes) + ")"
    else:
        result.level, result.message = OK, "Ready"
    return result


def full_check(account: dict, left_path: str, right_path: str) -> AccountCheck:
    return column_check(account, quick_check(account, left_path, right_path))
