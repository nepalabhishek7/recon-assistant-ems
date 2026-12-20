"""Reading report files as tables of text.

All formats go through the Merge Files engine's RowReader, which decides the
real format from the file's content (an .xls that is really an HTML table, a
.csv that is really an .xlsx, ...), detects CSV encodings and delimiters, and
returns every cell as text. So long reference numbers and leading zeros are
never turned into numbers.

Nothing is dropped silently. A CSV row with more cells than the header (usually
an unquoted comma that shifted the columns) is set aside in the ReadReport,
and the run writes it to a "_Rejected.csv" file.
"""
from __future__ import annotations

import csv
import os
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from . import merge_engine as me

SUPPORTED_EXTENSIONS = (".xlsx", ".xls", ".csv")


@dataclass
class ReadReport:
    """What happened while reading one report."""
    path: str = ""
    kind: str = ""                 # csv | xlsx | xls | html (by content, not extension)
    encoding: str = ""
    delimiter: str = ""
    rows_read: int = 0             # data rows kept (below the header, not blank)
    blank_rows: int = 0
    rejected: list = field(default_factory=list)   # [(row number in file, reason, cells)]
    ignored_cells: int = 0         # values in columns that have no title

    @property
    def rejected_count(self) -> int:
        return len(self.rejected)

    def notes(self) -> list[str]:
        out = []
        if self.rejected:
            out.append(f"{len(self.rejected)} malformed row(s) set aside")
        if self.ignored_cells:
            out.append(f"{self.ignored_cells} value(s) in untitled columns ignored")
        return out

    def as_dict(self) -> dict:
        return {"kind": self.kind, "encoding": self.encoding, "delimiter": self.delimiter,
                "rows_read": self.rows_read, "blank_rows": self.blank_rows,
                "rejected": len(self.rejected), "ignored_cells": self.ignored_cells}


def resolve_file(base_name: str, cwd) -> str:
    path = Path(cwd) / base_name
    if path.suffix.lower() in SUPPORTED_EXTENSIONS and path.exists():
        return str(path)
    for ext in SUPPORTED_EXTENSIONS:
        candidate = Path(cwd) / f"{base_name}{ext}"
        if candidate.exists():
            return str(candidate)
    raise FileNotFoundError(f"Missing file in {cwd}: {base_name}.xlsx/.xls/.csv")


def _source(path: str) -> me.Source:
    try:
        kind = me.sniff_kind(path)
    except me.MergeError as exc:
        raise ValueError(f"{os.path.basename(path)}: {exc}") from None
    src = me.Source(path=path, kind=kind, size=os.path.getsize(path))
    if kind == "csv":
        src.encoding = me.detect_encoding(path)
        src.delimiter = me.sniff_delimiter(path, src.encoding)
    return src


def _rows(src: me.Source):
    """Iterate the file's rows, turning a missing optional library into a clear message."""
    try:
        with me.RowReader(src) as reader:
            yield from reader
    except ImportError as exc:
        if src.kind == "html":
            raise ValueError(f"{os.path.basename(src.path)} is an HTML table saved as .xls; "
                             "reading it needs the 'lxml' package (pip install lxml).") from exc
        raise


def _clean(cell) -> str:
    return "" if cell is None else str(cell).replace("\t", "").strip()


def _header_names(raw: list) -> tuple[list[int], list[str]]:
    """Indices and unique names of the titled columns."""
    keep, names, seen = [], [], {}
    for idx, cell in enumerate(raw):
        name = _clean(cell)
        if not name or name.lower().startswith("unnamed"):
            continue
        key = name.lower()
        seen[key] = seen.get(key, 0) + 1
        keep.append(idx)
        names.append(name if seen[key] == 1 else f"{name} ({seen[key]})")
    return keep, names


def _fast_csv(src: me.Source, header_idx: int, rep: ReadReport) -> pd.DataFrame | None:
    """Well-formed CSVs, parsed by pandas' C reader. Returns None (use the careful
    row-by-row reader) whenever the result might differ from it: quotes above the
    header (a quoted line break would shift rows), or any row wider than the
    header (which the careful reader inspects and may set aside)."""
    encoding = src.encoding or "utf-8-sig"
    try:
        with open(src.path, "r", encoding=encoding, newline="") as fh:
            for _ in range(header_idx):
                line = fh.readline()
                if '"' in line:
                    return None
        df = pd.read_csv(src.path, sep=src.delimiter, encoding=encoding, header=None, skiprows=header_idx,
                         dtype=str, keep_default_na=False, na_filter=False, skip_blank_lines=False, engine="c")
    except (pd.errors.ParserError, pd.errors.EmptyDataError, UnicodeDecodeError, ValueError, OSError):
        return None
    if df.empty:
        return None
    df = df.fillna("")
    keep, names = _header_names(df.iloc[0].tolist())
    width = df.shape[1]
    body = df.iloc[1:]
    cleaned = body.apply(lambda s: s.str.replace("\t", "", regex=False).str.strip())
    filled = cleaned.ne("")
    blank = ~filled.any(axis=1)
    rep.blank_rows = int(blank.sum())
    dropped = [j for j in range(width) if j not in set(keep)]
    if dropped:
        rep.ignored_cells = int(filled.loc[~blank, dropped].to_numpy().sum())
    out = cleaned.loc[~blank, keep]
    out.columns = names
    return out.reset_index(drop=True).astype(object)


def read_table_report(path: str, header_row: int = 1) -> tuple[pd.DataFrame, ReadReport]:
    """Read a report as text. Returns (table, report of anything unusual)."""
    src = _source(path)
    rep = ReadReport(path=path, kind=src.kind, encoding=src.encoding,
                     delimiter=src.delimiter if src.kind == "csv" else "")
    header_idx = max(int(header_row), 1) - 1
    if src.kind == "csv":
        fast = _fast_csv(src, header_idx, rep)
        if fast is not None:
            rep.rows_read = len(fast)
            return fast, rep
        rep.blank_rows = rep.ignored_cells = 0     # start the careful read from a clean slate
    width, keep, names, data = 0, [], [], []
    keep_set: set[int] = set()
    seen_header = False
    for i, row in enumerate(_rows(src)):
        if i < header_idx:
            continue
        if i == header_idx:
            width = len(row)
            keep, names = _header_names(row)
            keep_set = set(keep)
            seen_header = True
            continue
        cells = [_clean(c) for c in row]
        if not any(cells):
            rep.blank_rows += 1
            continue
        if len(cells) > width and any(cells[width:]):
            if src.kind == "csv":
                # More fields than titles: the columns of this row can't be trusted.
                rep.rejected.append((i + 1, f"{len(cells)} cells but the header has {width} columns", cells))
                continue
            rep.ignored_cells += sum(1 for c in cells[width:] if c)
        rep.ignored_cells += sum(1 for j, c in enumerate(cells[:width]) if c and j not in keep_set)
        data.append([cells[j] if j < len(cells) else "" for j in keep])
    if not seen_header:
        raise ValueError(f"{os.path.basename(path)} has fewer than {header_row} rows, "
                         f"so row {header_row} can't be the header row.")
    rep.rows_read = len(data)
    return pd.DataFrame(data, columns=names, dtype=object), rep


def read_table(path: str, header_row: int = 1) -> pd.DataFrame:
    return read_table_report(path, header_row)[0]


def read_header(path: str, header_row: int = 1) -> list[str]:
    """Column titles of a report, reading only up to the header row."""
    src = _source(path)
    header_idx = max(int(header_row), 1) - 1
    gen = _rows(src)
    try:
        for i, row in enumerate(gen):
            if i == header_idx:
                return _header_names(row)[1]
    finally:
        gen.close()
    raise ValueError(f"{os.path.basename(path)} has fewer than {header_row} rows.")


def find_col(df: pd.DataFrame, target: str) -> str:
    for col in df.columns:
        if str(col).strip().lower() == str(target).strip().lower():
            return col
    available = ", ".join(map(str, df.columns))
    raise KeyError(f"Column '{target}' not found. Available columns: {available}")


def write_block_csv(path: str, rows: list) -> None:
    """Write ragged rows as a rectangular CSV (streamed, no DataFrame copy)."""
    width = max((len(row) for row in rows), default=0)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        for row in rows:
            if len(row) < width:
                row = list(row) + [""] * (width - len(row))
            writer.writerow(row)
