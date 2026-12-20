"""Exception ledger command line.

Usage:
    python ems.py list                       open exceptions
    python ems.py show EXC-20261201-0004     one exception and its history
    python ems.py act resolve EXC-… --note "Settled by partner"
    python ems.py worklist open.csv          export, fill in, then:
    python ems.py import open.csv
    python ems.py report                     Exception_Report_<today>.xlsx
    python ems.py sync "<results folder>"    (done automatically after every run)
"""

from recon_app.ems_cli import main


if __name__ == "__main__":
    main()
