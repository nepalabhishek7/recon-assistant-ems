"""Command-line file merger. Uses the same engine as the app's "Merge Files" page.

    python merge_files.py [FOLDER] [--header N] [--name Merged] [--xlsx]
                          [--first-columns] [--all-sheets] [--recurse]
                          [--drop-totals] [--drop-duplicates] [--source-column] [--yes]

Run with no arguments to be asked for the folder. Results go to FOLDER\\Merged
(the merged file plus a *_report.txt that accounts for every input row).
"""
import argparse
import os
import sys

from recon_app import merge_engine as me


def main():
    ap = argparse.ArgumentParser(description="Merge Excel / CSV reports into one file.")
    ap.add_argument("folder", nargs="?", help="folder containing the files")
    ap.add_argument("--header", type=int, default=None, help="header row for every file (default: detect)")
    ap.add_argument("--name", default="Merged", help="output file name without extension")
    ap.add_argument("--out", default=None, help="results folder (default: FOLDER/Merged)")
    ap.add_argument("--xlsx", action="store_true", help="write Excel instead of CSV")
    ap.add_argument("--first-columns", action="store_true", help="keep only the main layout's columns")
    ap.add_argument("--all-sheets", action="store_true", help="merge every visible sheet of each workbook")
    ap.add_argument("--recurse", action="store_true", help="include sub-folders")
    ap.add_argument("--drop-totals", action="store_true", help="remove rows that only say Total")
    ap.add_argument("--drop-duplicates", action="store_true", help="remove exact duplicate rows")
    ap.add_argument("--source-column", action="store_true", help="add a Source File column")
    ap.add_argument("--yes", action="store_true", help="do not ask before leaving out problem files")
    a = ap.parse_args()

    folder = a.folder or input("Folder with the files (Enter = current folder): ").strip() or "."
    if not os.path.isdir(folder):
        sys.exit(f"Folder not found: {folder}")
    opts = me.MergeOptions(
        header_row=a.header, column_mode="first" if a.first_columns else "union",
        sheets="all" if a.all_sheets else "first", recurse=a.recurse, drop_total_rows=a.drop_totals,
        drop_duplicate_rows=a.drop_duplicates, add_source_column=a.source_column,
        output_format="xlsx" if a.xlsx else "csv")
    out = a.out or os.path.join(folder, "Merged")
    paths = me.discover(folder, a.recurse, exclude=[os.path.join(out, n) for n in os.listdir(out)] if os.path.isdir(out) else ())
    if not paths:
        sys.exit("No Excel or CSV files found.")
    sources = me.scan(paths, opts, progress=lambda f, t, r: print(f"  {t}", end="\r"))
    print(" " * 70)
    for s in sources:
        mark = {"ok": "OK  ", "warn": "WARN", "error": "FAIL"}[s.level] if s.include else "SKIP"
        print(f"[{mark}] {s.name}  (header row {s.header_row})  {s.message}")
    bad = [s for s in sources if s.include and s.level == "error"]
    if bad and not a.yes and input(f"\n{len(bad)} file(s) cannot be merged. Merge the rest? (y/n): ").strip().lower() != "y":
        sys.exit("Stopped. Nothing was written.")
    result = me.merge(sources, opts, out, a.name,
                      progress=lambda f, t, r: print(f"  {f * 100:5.1f}%  {r:,} rows  {t}"[:110], end="\r"))
    print(" " * 110)
    if not result.ok:
        sys.exit(f"Merge failed, nothing saved: {result.error}")
    print(f"Done: {result.rows_written:,} rows -> {result.outputs[0]}")
    print(f"Report: {result.report_path}")
    for w in result.warnings[:10]:
        print(f"  check: {w}")


if __name__ == "__main__":
    main()
