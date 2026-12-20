"""Per-user settings and config location.

The editable account config lives in the user's profile (not in the install
folder) so a re-install or upgrade never overwrites the user's changes.
The config bundled with the app is only used to seed it on first run.
"""
from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path

APP_DIR_NAME = "ReconAssistant"
BUNDLED_CONFIG = Path(__file__).resolve().parent.parent / "accounts.yaml"


def user_dir() -> Path:
    if os.name == "nt":
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config")
    path = base / APP_DIR_NAME
    path.mkdir(parents=True, exist_ok=True)
    return path


def config_path() -> Path:
    """Path of the user's editable accounts file (seeded from the bundled one)."""
    target = user_dir() / "accounts.yaml"
    if not target.exists() and BUNDLED_CONFIG.exists():
        shutil.copyfile(BUNDLED_CONFIG, target)
    return target


def reset_config_to_default() -> Path:
    target = user_dir() / "accounts.yaml"
    if target.exists():
        shutil.copyfile(target, user_dir() / "accounts.backup.yaml")
    shutil.copyfile(BUNDLED_CONFIG, target)
    return target


_SETTINGS_FILE = "settings.json"
DEFAULTS = {
    "reports_folder": "",
    "results_folder": "",
    "parallel": True,
    "unchecked_accounts": [],
    # Exception management
    "ledger_folder": "",          # blank = <user settings folder>/Exceptions
    "ems_enabled": True,          # feed every run into the exception ledger
    "ems_escalate_days": 3,       # open this many days -> Escalated
    "ems_critical_days": 6,       # open this many days -> Critical
    "ems_user": "",               # name recorded in the audit trail (blank = Windows user)
}


def load_settings() -> dict:
    data = dict(DEFAULTS)
    try:
        with open(user_dir() / _SETTINGS_FILE, "r", encoding="utf-8") as fh:
            data.update(json.load(fh))
    except (OSError, ValueError):
        pass
    return data


def save_settings(data: dict) -> None:
    try:
        with open(user_dir() / _SETTINGS_FILE, "w", encoding="utf-8") as fh:
            json.dump(data, fh, indent=2)
    except OSError:
        pass
