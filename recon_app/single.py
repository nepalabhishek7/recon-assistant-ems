from __future__ import annotations

import os
import sys

from .config import account_name, load_config
from .console import print_error, print_info, print_ok
from .reports import run_account
from .runner import feed_ledger, reports_root


def main() -> None:
    project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    try:
        config = load_config(os.path.join(project_root, "accounts.yaml"))
    except ValueError as exc:
        print_error("accounts.yaml is invalid:")
        print_error(str(exc))
        return

    all_args = sys.argv[1:]
    root = reports_root(project_root, all_args)
    args = list(all_args)
    for flag in ("--reports", "--date", "--ledger"):
        if flag in args:
            idx = args.index(flag)
            args = args[:idx] + args[idx + 2:]
    args = [a for a in args if a != "--no-ems"]

    if not args:
        print_error("Usage: python recoall.py <account-name-or-folder> [--reports <folder>] [--date YYYY-MM-DD] [--no-ems]")
        print_info("Available accounts:")
        for account in config.accounts:
            print_info(account_name(account))
        return
    target = " ".join(args).lower()
    account = next((a for a in config.accounts if account_name(a).lower() == target or str(a.get("folder", "")).lower() == target), None)
    if account is None:
        print_error(f"Account not found: {target}")
        return
    output_dir = os.path.join(project_root, "results")
    os.makedirs(output_dir, exist_ok=True)
    try:
        result = run_account(account, root, output_dir)
    except (FileNotFoundError, KeyError) as exc:
        print_error(f"{account_name(account)} failed: {exc}")
        return
    print_ok(
        f"{account_name(account)} complete: matched {result['matched']}, "
        f"only ours {result['left_unmatched']}, only theirs {result['right_unmatched']}"
    )
    print_info(f"Results: {output_dir}")
    feed_ledger(output_dir, [result], all_args)
