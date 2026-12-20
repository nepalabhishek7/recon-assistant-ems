"""Batch reconciliation runner.

Usage:
    python runner.py [--reports <folder>] [--yes]
    python runner.py --setup

After the run, the exceptions are fed into the exception ledger and
Exception_Report_<date>.xlsx is written next to the summary.
    --date YYYY-MM-DD   business date for the ledger (default: today)
    --ledger <folder>   use this ledger instead of the one in your settings
    --no-ems            skip the exception ledger for this run
"""

from recon_app.runner import main


if __name__ == "__main__":
    main()
