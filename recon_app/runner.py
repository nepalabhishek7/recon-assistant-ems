from __future__ import annotations

import logging
import os
import sys
import traceback
from datetime import datetime

from .config import AppConfig, account_name, load_config, save_config
from .console import ask, confirm, print_error, print_info, print_ok, print_warn
from .reports import run_account
from .summary import main as build_summary


def init_logging(output_dir: str) -> None:
    os.makedirs(output_dir, exist_ok=True)
    logging.basicConfig(
        filename=os.path.join(output_dir, "run.log"),
        level=logging.INFO,
        format="%(asctime)s %(levelname)-8s %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        encoding="utf-8",
        force=True,
    )


def scan_account_folders(root: str) -> list[str]:
    skip = {"__pycache__", ".git", "recon_app"}
    return [
        entry.name for entry in sorted(os.scandir(root), key=lambda e: e.name)
        if entry.is_dir() and not entry.name.startswith(".") and not entry.name.startswith("Summary") and entry.name not in skip
    ]


def setup(root: str) -> AppConfig:
    folders = scan_account_folders(root)
    accounts = []
    print_warn("Setup now creates a generic template. Fill in columns/rules in accounts.yaml for new accounts.")
    for folder in folders:
        if not confirm(f"Add folder '{folder}' to config?", default=True):
            continue
        name = ask("Account display name", default=folder)
        right_label = ask("Their side label", default="Their side")
        accounts.append({
            "name": name,
            "folder": folder,
            "output_prefix": name,
            "left": {
                "label": "Our side",
                "file": ask("Our report file", default="our_report"),
                "header_row": int(ask("Our report header row", default="1")),
                "key_col": ask("Our key column"),
                "status_col": ask("Our status column", default="status"),
                "amount_col": ask("Our amount column", default="AMOUNT"),
                "status_rules": {
                    "groups": {"Success": ["success"], "Timeout": ["time out"], "Failure": ["topup failure", "txn reversed"]},
                    "default": "Failure",
                },
            },
            "right": {
                "label": right_label,
                "file": ask("Their report file", default="their_report"),
                "header_row": int(ask("Their report header row", default="1")),
                "key_col": ask("Their key column"),
                "status_col": ask("Their status column, blank if none", default=""),
                "amount_col": ask("Their amount column"),
                "status_rules": {"success_values": [ask("Success value", default="success")], "default": "Failure"},
            },
        })
        if not accounts[-1]["right"]["status_col"]:
            accounts[-1]["right"].pop("status_col")
            accounts[-1]["right"].pop("status_rules")
    config = AppConfig(accounts=accounts)
    save_config(config)
    print_ok("Config saved to accounts.yaml")
    return config


def reports_root(project_root: str, args: list[str]) -> str:
    """Folder holding one sub-folder per account: --reports <folder>, else the demo data."""
    folder = arg_value(args, "--reports")
    return os.path.abspath(folder) if folder else os.path.join(project_root, "sample_data", "reports")


def main() -> None:
    project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    args = sys.argv[1:]
    root = reports_root(project_root, args)
    if "--setup" in args:
        config = setup(root)
    else:
        try:
            config = load_config(os.path.join(project_root, "accounts.yaml"))
        except ValueError as exc:
            print_error("accounts.yaml is invalid -- fix it before running:")
            print_error(str(exc))
            return

    if not config.accounts:
        print_error("No accounts configured. Run: python runner.py --setup --reports <folder>")
        return

    print_info("Configured accounts:")
    for account in config.accounts:
        print_info(f"{account_name(account)} -> {account.get('folder')}")
    if "--yes" not in args and not confirm("Run reconciliation for all accounts?", default=True):
        print_info("Aborted.")
        return

    output_dir = os.path.join(project_root, "results", f"Summary {datetime.now().strftime('%Y-%m-%d_%H%M%S')}")
    init_logging(output_dir)
    print_ok(f"Output folder: {os.path.basename(output_dir)}")

    successes = 0
    results = []
    for idx, account in enumerate(config.accounts, 1):
        name = account_name(account)
        try:
            print_info(f"[{idx}/{len(config.accounts)}] {name}")
            result = run_account(account, root, output_dir)
            results.append(result)
            print_ok(
                f"{name}: matched {result['matched']}, "
                f"only ours {result['left_unmatched']}, only theirs {result['right_unmatched']}"
            )
            successes += 1
        except Exception as exc:
            logging.error("Account failed: %s\n%s", name, traceback.format_exc())
            print_error(f"{name} failed: {exc}")
            if not confirm("Continue with remaining accounts?", default=False):
                return

    if successes == 0:
        print_error("No accounts completed; summary skipped.")
        return

    old_cwd = os.getcwd()
    try:
        os.chdir(output_dir)
        build_summary()
        print_ok("Summary complete.")
    finally:
        os.chdir(old_cwd)

    feed_ledger(output_dir, results, args)
    print_ok(f"Done. Accounts completed: {successes}/{len(config.accounts)}")


def arg_value(args: list[str], flag: str) -> str | None:
    if flag in args:
        idx = args.index(flag)
        if idx + 1 < len(args):
            return args[idx + 1]
    return None


def feed_ledger(output_dir: str, results: list[dict], args: list[str]) -> None:
    """Hand the run's exceptions to the exception ledger (skip with --no-ems)."""
    if "--no-ems" in args or not results:
        return
    from .ems import sync_run
    try:
        stats = sync_run(output_dir, results, run_date=arg_value(args, "--date"), ledger_dir=arg_value(args, "--ledger"))
    except Exception as exc:
        logging.error("Exception ledger update failed\n%s", traceback.format_exc())
        print_error(f"Exception ledger was not updated: {exc}")
        return
    print_ok(f"Exceptions: {stats.headline()}")
    if stats.report:
        print_info(f"Exception report: {os.path.basename(stats.report)}")
    if stats.critical:
        print_warn(f"{stats.critical} exception(s) are critical — see the Exceptions page or the report.")
