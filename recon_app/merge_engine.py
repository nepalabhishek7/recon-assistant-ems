"""File merger engine: combine many Excel / CSV reports into one clean file.

No UI and no prompts here, so it can be tested and reused (GUI page, CLI).

Design rules (a merge tool must never lose or change data silently):
  * Every cell is handled as TEXT, so leading zeros and long reference numbers
    survive ("0977..." stays "0977...", 1.2E+15 never appears).
  * A file's type is decided by its content, not its extension.
  * Columns are matched by NAME (not position) and the mapping is reported.
  * Every input row is accounted for:
        rows read = rows written + blank + repeated headers + totals dropped
                    + duplicates dropped
  * Output is written to a temp file and moved into place only when complete,
    so a failed or cancelled run never leaves a half-written result.
"""
from __future__ import annotations

import codecs
import csv
import hashlib
import itertools
import os
import re
import shutil
import sys
import time
import traceback
import unicodedata
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time as dtime, timedelta
from typing import Callable, Iterator

SUPPORTED_EXTENSIONS = (".csv", ".tsv", ".txt", ".xlsx", ".xlsm", ".xls")
XLSX_MAX_ROWS = 1_048_576          # Excel sheet limit (includes the header row)
XLSX_MAX_COLS = 16_384
XLSX_MAX_CELL = 32_767
SAMPLE_ROWS = 60                   # rows read per file when checking it
TOTAL_WORDS = {"total", "totals", "grand total", "sub total", "subtotal", "sum", "grand totals"}

try:  # very wide cells are legal in CSV
    csv.field_size_limit(min(sys.maxsize, 2**31 - 1))
except (OverflowError, ValueError):
    pass


class MergeError(Exception):
    """A problem the operator can understand and fix."""


class Cancelled(Exception):
    """Raised inside the engine when the operator cancels."""


# ── data classes ────────────────────────────────────────────────────────────────
@dataclass
class MergeOptions:
    header_row: int | None = None        # 1-based; None = auto-detect per file
    overrides: dict = field(default_factory=dict)   # Source.key or path -> header row
    column_mode: str = "union"           # "union" keep every column | "first" reference layout only
    sheets: str = "first"                # "first" visible sheet | "all" visible sheets
    recurse: bool = False
    trim: bool = True                    # strip spaces / tabs in every cell
    drop_repeated_headers: bool = True
    drop_total_rows: bool = False        # rows that only say "Total": always reported
    drop_duplicate_rows: bool = False    # exact duplicate rows across all files
    skip_duplicate_files: bool = True    # byte-identical copies of the same file
    add_source_column: bool = False
    match_by_position: bool = False      # files with different headers but the same width
    output_format: str = "csv"           # "csv" | "xlsx"
    max_rows_per_file: int = 0           # 0 = no splitting (xlsx always splits at the Excel limit)
    verify: bool = True                  # re-read CSV output and confirm the row count


@dataclass
class Source:
    path: str
    sheet: str | None = None
    kind: str = ""                       # csv | xlsx | xls | html
    size: int = 0
    encoding: str = ""
    delimiter: str = ","
    header_row: int = 1
    header_auto: bool = True
    columns: list = field(default_factory=list)      # raw header cells (padded to data width)
    specs: list = field(default_factory=list)        # [(key, display, source_index)]
    sample: list = field(default_factory=list)       # first raw rows (for previews)
    include: bool = True                 # the operator's tick box
    level: str = "ok"                    # ok | warn | error (after the column plan)
    message: str = ""
    base_level: str = "ok"               # result of scanning the file alone
    base_message: str = ""
    layout_skip: bool = False            # a sheet whose layout differs (sheets="all")
    colmap: list = field(default_factory=list)       # per output column: source index or -1
    missing: list = field(default_factory=list)
    extra: list = field(default_factory=list)
    # run statistics
    rows_read: int = 0
    rows_written: int = 0
    blank: int = 0
    repeated_headers: int = 0
    total_like: int = 0
    total_dropped: int = 0
    dup_dropped: int = 0
    short_rows: int = 0
    extra_cell_rows: int = 0
    unmapped_cells: int = 0

    @property
    def key(self) -> str:
        return f"{self.path}|{self.sheet}" if self.sheet is not None else self.path

    @property
    def name(self) -> str:
        base = os.path.basename(self.path)
        return f"{base} › {self.sheet}" if self.sheet is not None else base

    @property
    def usable(self) -> bool:
        return self.include and not self.layout_skip and self.level != "error"


@dataclass
class MergeResult:
    ok: bool = False
    cancelled: bool = False
    outputs: list = field(default_factory=list)
    report_path: str = ""
    columns: list = field(default_factory=list)
    sources: list = field(default_factory=list)
    rows_written: int = 0
    seconds: float = 0.0
    warnings: list = field(default_factory=list)
    verified: bool | None = None
    error: str = ""
    detail: str = ""


# ── small helpers ───────────────────────────────────────────────────────────────
_INVISIBLE = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")
_NUMBER = re.compile(r"^[+-]?[\d,]*\.?\d+%?$")


def _lp(path: str) -> str:
    """Long-path safe form on Windows (paths over 260 characters)."""
    p = os.path.abspath(path)
    if os.name == "nt" and len(p) >= 248 and not p.startswith("\\\\?\\"):
        return "\\\\?\\UNC\\" + p[2:] if p.startswith("\\\\") else "\\\\?\\" + p
    return p


def clean_name(value) -> str:
    s = unicodedata.normalize("NFKC", "" if value is None else str(value))
    return " ".join(_INVISIBLE.sub("", s).split())


def column_key(name: str) -> str:
    """Matching key: ignores case, spaces, underscores and punctuation."""
    return re.sub(r"[\W_]+", "", name.casefold()) or name.casefold()


def letters(index: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA"""
    out, n = "", index
    while True:
        out = chr(65 + n % 26) + out
        n = n // 26 - 1
        if n < 0:
            return out


def natural_key(text: str):
    return [int(t) if t.isdigit() else t.casefold() for t in re.split(r"(\d+)", text)]


def _check(cancelled):
    if cancelled and cancelled():
        raise Cancelled()


def human_size(n: float) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


# ── file discovery ──────────────────────────────────────────────────────────────
def discover(folder: str, recurse: bool = False, exclude: tuple = ()) -> list[str]:
    """Supported files in natural order (file2 before file10).

    Skips Excel lock files (~$x.xlsx), hidden files and anything in `exclude`
    (e.g. the previous merge output)."""
    skip = {os.path.normcase(os.path.abspath(p)) for p in exclude}
    found = []
    walker = os.walk(folder) if recurse else [(folder, [], os.listdir(folder))]
    for root, dirs, files in walker:
        dirs[:] = [d for d in dirs if not d.startswith((".", "~"))]
        for name in files:
            if name.startswith(("~$", ".")) or name.lower() in ("thumbs.db", "desktop.ini") \
                    or name.lower().endswith("_report.txt"):
                continue
            if os.path.splitext(name)[1].lower() not in SUPPORTED_EXTENSIONS:
                continue
            full = os.path.join(root, name)
            if os.path.normcase(os.path.abspath(full)) in skip or not os.path.isfile(full):
                continue
            found.append(full)
    found.sort(key=lambda p: natural_key(os.path.relpath(p, folder)))
    return found


# ── content sniffing ────────────────────────────────────────────────────────────
def sniff_kind(path: str) -> str:
    """Decide the real format from the file's first bytes (not the extension).

    Returns csv | xlsx | xls | html. Raises MergeError for formats we cannot read."""
    with open(_lp(path), "rb") as fh:
        head = fh.read(4096)
    if not head:
        raise MergeError("The file is empty")
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(_lp(path)) as zf:
                names = set(zf.namelist())
        except zipfile.BadZipFile:
            raise MergeError("The file is damaged (not a valid Excel/zip file)")
        if "xl/workbook.xml" in names:
            return "xlsx"
        if "xl/workbook.bin" in names:
            raise MergeError("Binary Excel (.xlsb) is not supported. Open it in Excel and save as .xlsx")
        raise MergeError("This is a compressed (zip) file, not a report. Extract it first")
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "xls"
    probe = head.lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if probe.startswith(b"<?xml") and b"urn:schemas-microsoft-com:office:spreadsheet" in head.lower():
        raise MergeError("XML Spreadsheet 2003 is not supported. Open it in Excel and save as .xlsx")
    if probe.startswith((b"<html", b"<!doctype html", b"<table", b"<?xml", b"<head", b"<body")) or b"<table" in head.lower():
        return "html"
    if head.startswith(b"%PDF"):
        raise MergeError("This is a PDF, not a spreadsheet")
    return "csv"


def detect_encoding(path: str) -> str:
    """utf-8-sig / utf-16 / utf-8 / cp1252 / latin-1 (full scan, runs at C speed)."""
    with open(_lp(path), "rb") as fh:
        head = fh.read(4096)
    if head.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return "utf-32"
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    if head.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if len(head) >= 8 and head.count(b"\x00") > len(head) // 4:      # UTF-16 without a BOM
        even = head[0::2].count(b"\x00")
        return "utf-16-be" if even > len(head) // 8 else "utf-16-le"
    for enc in ("utf-8", "cp1252"):
        decoder = codecs.getincrementaldecoder(enc)()
        try:
            with open(_lp(path), "rb") as fh:
                while True:
                    chunk = fh.read(1 << 20)
                    if not chunk:
                        break
                    decoder.decode(chunk)
            decoder.decode(b"", final=True)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"                                    # never fails


def sniff_delimiter(path: str, encoding: str, hint: str = "") -> str:
    """Pick , ; tab or | by how consistently it splits the first records."""
    try:
        with open(_lp(path), "r", encoding=encoding, newline="", errors="replace") as fh:
            text = fh.read(256 * 1024)
    except OSError:
        return ","
    best, best_score = ",", 0.0
    lines = text.splitlines()[:300]
    for cand in (",", ";", "\t", "|"):
        try:
            counts = [len(r) for r in csv.reader(lines, delimiter=cand) if r]
        except csv.Error:
            continue
        multi = [c for c in counts if c > 1]
        if not multi:
            continue
        modal = max(set(multi), key=multi.count)
        score = modal * (multi.count(modal) / max(len(counts), 1))
        if cand == hint:
            score *= 1.15
        if score > best_score:
            best, best_score = cand, score
    return best


# ── cell conversion ─────────────────────────────────────────────────────────────
def _num_str(v: float) -> str:
    if v != v:
        return ""
    if v.is_integer() and abs(v) < 1e18:
        return str(int(v))
    return repr(v)


def _cell_str(v) -> str:
    if v is None:
        return ""
    t = type(v)
    if t is str:
        return v
    if t is int:
        return str(v)
    if t is float:
        return _num_str(v)
    if t is bool:
        return "TRUE" if v else "FALSE"
    if isinstance(v, datetime):
        return v.isoformat(sep=" ") if v.microsecond else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, dtime):
        return v.strftime("%H:%M:%S")
    if isinstance(v, timedelta):
        secs = int(v.total_seconds())
        return f"{secs // 3600}:{secs % 3600 // 60:02d}:{secs % 60:02d}"
    return str(v)


# ── readers ─────────────────────────────────────────────────────────────────────
def _open_xlsx(path: str):
    """(workbook, file handle). Goes through a handle because openpyxl refuses
    a real workbook whose extension is wrong (e.g. an .xlsx saved as .csv)."""
    import openpyxl
    fh = open(_lp(path), "rb")
    try:
        return openpyxl.load_workbook(fh, read_only=True, data_only=True), fh
    except BaseException:
        fh.close()
        raise


def list_sheets(path: str, kind: str) -> list[tuple[str, bool]]:
    """[(sheet name, visible)] in workbook order."""
    if kind == "xlsx":
        wb, fh = _open_xlsx(path)
        try:
            return [(ws.title, ws.sheet_state == "visible") for ws in wb.worksheets]
        finally:
            wb.close()
            fh.close()
    import xlrd
    book = xlrd.open_workbook(_lp(path), on_demand=True)
    try:
        return [(book.sheet_by_index(i).name, book.sheet_by_index(i).visibility == 0) for i in range(book.nsheets)]
    finally:
        book.release_resources()


class RowReader:
    """Iterate a file's rows as lists of text. Always call close() (or use `with`)."""

    def __init__(self, src: Source):
        self.src = src
        self._frac: float | None = 0.0
        self._it = self._generate()

    def __iter__(self):
        return self._it

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        self._it.close()

    @property
    def fraction(self) -> float | None:
        return self._frac

    def _generate(self) -> Iterator[list]:
        kind = self.src.kind
        if kind == "csv":
            yield from self._csv()
        elif kind == "xlsx":
            yield from self._xlsx()
        elif kind == "xls":
            yield from self._xls()
        elif kind == "html":
            yield from self._html()
        else:
            raise MergeError(f"Unsupported file type: {kind}")

    def _csv(self):
        s = self.src
        size = max(s.size, 1)
        with open(_lp(s.path), "r", encoding=s.encoding or "utf-8-sig", newline="") as fh:
            for i, row in enumerate(csv.reader(fh, delimiter=s.delimiter)):
                if i % 2000 == 0:
                    try:
                        self._frac = min(fh.buffer.tell() / size, 1.0)
                    except (OSError, ValueError, AttributeError):
                        self._frac = None
                yield row
        self._frac = 1.0

    def _xlsx(self):
        wb, fh = _open_xlsx(self.src.path)
        try:
            ws = wb[self.src.sheet] if self.src.sheet is not None else wb.worksheets[0]
            try:
                ws.reset_dimensions()    # some tools write a wrong <dimension>, hiding rows
            except Exception:
                pass
            total = ws.max_row if isinstance(getattr(ws, "max_row", None), int) else None
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if total and i % 2000 == 0:
                    self._frac = min(i / total, 1.0)
                yield [_cell_str(v) for v in row]
        finally:
            wb.close()
            fh.close()
        self._frac = 1.0

    def _xls(self):
        import xlrd
        book = xlrd.open_workbook(_lp(self.src.path), on_demand=True)
        try:
            sh = book.sheet_by_name(self.src.sheet) if self.src.sheet is not None else book.sheet_by_index(0)
            total = max(sh.nrows, 1)
            for r in range(sh.nrows):
                if r % 2000 == 0:
                    self._frac = r / total
                out = []
                for c in sh.row(r):
                    t, v = c.ctype, c.value
                    if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        out.append("")
                    elif t == xlrd.XL_CELL_TEXT:
                        out.append(v)
                    elif t == xlrd.XL_CELL_NUMBER:
                        out.append(_num_str(float(v)))
                    elif t == xlrd.XL_CELL_DATE:
                        try:
                            out.append(_cell_str(xlrd.xldate.xldate_as_datetime(v, book.datemode)))
                        except Exception:
                            out.append(_num_str(float(v)))
                    elif t == xlrd.XL_CELL_BOOLEAN:
                        out.append("TRUE" if v else "FALSE")
                    else:
                        out.append(xlrd.error_text_from_code.get(v, "#ERR"))
                yield out
        finally:
            book.release_resources()
        self._frac = 1.0

    def _html(self):
        """Partner portals often export an HTML table named .xls. Read it as text."""
        from lxml import html as lh
        with open(_lp(self.src.path), "rb") as fh:
            doc = lh.fromstring(fh.read())
        tables = doc.xpath("//table")
        inner = [t for t in tables if not t.xpath(".//table")] or tables
        if not inner:
            raise MergeError("No table found in this HTML file")
        best = max(inner, key=lambda t: len(t.xpath(".//tr")))
        for tr in best.xpath(".//tr"):
            yield [" ".join(c.text_content().split()) for c in tr.xpath("./th|./td")]
        self._frac = 1.0


# ── header detection ────────────────────────────────────────────────────────────
def _keys_of(row) -> set:
    return {column_key(n) for n in (clean_name(c) for c in row) if n}


def detect_header_row(sample: list, ref_keys: set | None = None) -> int:
    """Best guess (1-based) of which row holds the column names."""
    rows = sample[:40]
    if ref_keys:
        for i, r in enumerate(rows):
            ks = _keys_of(r)
            if ks and len(ks & ref_keys) / max(1, min(len(ks), len(ref_keys))) >= 0.6:
                return i + 1
    counts = [sum(1 for c in r if str(c).strip()) for r in rows]
    if not counts or max(counts) == 0:
        return 1
    maxn = max(counts)
    for i, r in enumerate(rows):
        n = counts[i]
        if n == 0:
            continue
        following = sorted(c for c in counts[i + 1:i + 11] if c > 0)
        typical = following[len(following) // 2] if following else n
        # a header may have a few blank cells, but a title or note line has far fewer cells than the table
        if n < max(1 if typical == 1 else 2, 0.5 * typical, 0.6 * maxn):
            continue
        cells = [str(c).strip() for c in r if str(c).strip()]
        texty = sum(1 for c in cells if not _NUMBER.match(c)) / len(cells)
        unique = len({c.casefold() for c in cells}) / len(cells)
        if texty >= 0.6 and unique >= 0.9:
            return i + 1
    for i, n in enumerate(counts):
        if n >= max(1, 0.6 * maxn):
            return i + 1
    return 1


# ── scanning ────────────────────────────────────────────────────────────────────
def _read_sample(src: Source, n: int) -> list:
    with RowReader(src) as rd:
        return [list(r) for r in itertools.islice(rd, n)]


def _resolve_header(src: Source, sample: list, options: MergeOptions, ref_keys: set | None):
    ov = options.overrides.get(src.key) or options.overrides.get(src.path)
    if ov:
        hr, src.header_auto = int(ov), False
    elif options.header_row:
        hr, src.header_auto = int(options.header_row), False
    else:
        hr, src.header_auto = detect_header_row(sample, ref_keys), True
    src.header_row = hr
    src.sample = sample
    if hr > len(sample):
        src.level, src.message = "error", f"Only {len(sample)} rows found, so header row {hr} does not exist"
        return
    header = list(sample[hr - 1])
    data = sample[hr:]
    if not any(clean_name(c) for c in header):
        src.level, src.message = "error", f"Row {hr} is blank. Check the header row number"
        return
    # data sticking out to the right of the header still belongs to a column
    width = len(header)
    for r in data:
        last = max((i for i, c in enumerate(r) if str(c).strip()), default=-1)
        width = max(width, last + 1)
    header += [""] * (width - len(header))
    src.columns = header
    keep_blank = {i for i, h in enumerate(header) if not clean_name(h)
                  and any(i < len(r) and str(r[i]).strip() for r in data)}
    specs, seen = [], {}
    for i, raw in enumerate(header):
        name = clean_name(raw)
        if not name:
            if i not in keep_blank:
                continue                                  # blank header and no data: ignore
            name = f"Column {letters(i)}"
        k = column_key(name)
        seen[k] = seen.get(k, 0) + 1
        occ = seen[k]
        specs.append((k if occ == 1 else f"{k}#{occ}", name if occ == 1 else f"{name} ({occ})", i))
    src.specs = specs
    if len(sample) < SAMPLE_ROWS and not any(any(str(c).strip() for c in r) for r in data):
        src.level, src.message = "warn", "Header found but no data rows"


def _scan_path(path: str, options: MergeOptions, ref_keys: set | None) -> list[Source]:
    base = Source(path=path)
    try:
        base.size = os.path.getsize(_lp(path))
        base.kind = sniff_kind(path)
        if base.kind == "csv":
            base.encoding = detect_encoding(path)
            base.delimiter = sniff_delimiter(path, base.encoding, "\t" if path.lower().endswith(".tsv") else "")
        targets = [base]
        if base.kind in ("xlsx", "xls"):
            sheets = list_sheets(path, base.kind)
            visible = [n for n, v in sheets if v] or [n for n, _ in sheets]
            if not visible:
                raise MergeError("The workbook has no sheets")
            chosen = visible if options.sheets == "all" else visible[:1]
            targets = []
            for name in chosen:
                s = Source(path=path, sheet=name, kind=base.kind, size=base.size)
                targets.append(s)
            if options.sheets != "all" and len(visible) > 1:
                base_note = f"Reading sheet '{visible[0]}' only ({len(visible)} visible sheets)"
            else:
                base_note = ""
        else:
            base_note = ""
    except MergeError as exc:
        base.level, base.message = "error", str(exc)
        return [base]
    except Exception as exc:
        base.level, base.message = "error", f"Cannot open ({_friendly(exc)})"
        return [base]
    out = []
    for src in targets:
        try:
            hint = options.overrides.get(src.key) or options.overrides.get(src.path) or options.header_row or 0
            sample = _read_sample(src, max(SAMPLE_ROWS, int(hint) + 30))
            if not any(any(str(c).strip() for c in r) for r in sample):
                src.level, src.message = "error", "The file has no data"
            else:
                _resolve_header(src, sample, options, ref_keys)
                if base_note and src.level == "ok":
                    src.level, src.message = "warn", base_note
        except MergeError as exc:
            src.level, src.message = "error", str(exc)
        except Exception as exc:
            src.level, src.message = "error", f"Cannot read ({_friendly(exc)})"
        out.append(src)
    return out


def _friendly(exc: Exception) -> str:
    text = str(exc) or type(exc).__name__
    low = text.lower()
    if "password" in low or "encrypt" in low:
        return "password-protected: remove the password first"
    if isinstance(exc, PermissionError):
        return "permission denied or the file is open in another program"
    if isinstance(exc, FileNotFoundError):
        return "file not found"
    if "xlrd" in low and "no module" in low:
        return "the .xls reader is not installed"
    return text[:160]


def _mark_duplicate_files(sources: list[Source]):
    """Byte-identical copies of a file (e.g. 'report (1).csv') must not be merged twice."""
    by_size: dict[int, list[Source]] = {}
    for s in sources:
        by_size.setdefault(s.size, []).append(s)
    for size, group in by_size.items():
        paths = list(dict.fromkeys(s.path for s in group))
        if size == 0 or len(paths) < 2:
            continue
        first_for: dict[str, str] = {}
        for p in paths:
            h = hashlib.sha256()
            try:
                with open(_lp(p), "rb") as fh:
                    for chunk in iter(lambda: fh.read(1 << 20), b""):
                        h.update(chunk)
            except OSError:
                continue
            d = h.hexdigest()
            if d in first_for:
                for s in group:
                    if s.path == p:
                        s.include, s.level = False, "warn"
                        s.message = f"Identical copy of {os.path.basename(first_for[d])}, not merged twice"
            else:
                first_for[d] = p


def scan(paths: list[str], options: MergeOptions, progress=None, cancelled=None) -> list[Source]:
    """Inspect every file (type, encoding, header row, columns) without merging."""
    sources: list[Source] = []
    ref_keys: set | None = None
    for k, p in enumerate(paths):
        _check(cancelled)
        if progress:
            progress(k / max(len(paths), 1), f"Checking {os.path.basename(p)}", 0)
        found = _scan_path(p, options, ref_keys)
        sources.extend(found)
        if ref_keys is None:
            for s in found:
                if s.level != "error" and s.specs:
                    ref_keys = {sp[0].split("#")[0] for sp in s.specs}
                    break
    if options.skip_duplicate_files:
        _mark_duplicate_files(sources)
    for s in sources:
        s.base_level, s.base_message = s.level, s.message
    plan_columns(sources, options)
    return sources


# ── column plan ─────────────────────────────────────────────────────────────────
@dataclass
class Plan:
    columns: list
    active: list
    warnings: list


def _ratio(a: set, b: set) -> float:
    return len(a & b) / max(1, min(len(a), len(b)))


def plan_columns(sources: list[Source], options: MergeOptions) -> Plan:
    """Decide the output columns and map each file's columns onto them."""
    for s in sources:
        s.colmap, s.missing, s.extra = [], [], []
        s.level, s.message, s.layout_skip = s.base_level, s.base_message, False
    active = [s for s in sources if s.usable and s.specs]
    warnings: list[str] = []
    if not active:
        return Plan([], [], warnings)

    keysets = [{sp[0] for sp in s.specs} for s in active]
    # reference layout = the layout most other files agree with (usually the first file)
    ref_i = 0
    if 1 < len(active) <= 300:
        agree = [sum(1 for j in range(len(active)) if _ratio(keysets[i], keysets[j]) >= 0.5) for i in range(len(active))]
        ref_i = max(range(len(active)), key=lambda i: (agree[i], -i))
    ref = active[ref_i]
    out_keys = [sp[0] for sp in ref.specs]
    out_names = [sp[1] for sp in ref.specs]
    index = {k: j for j, k in enumerate(out_keys)}
    maps: dict[str, dict] = {ref.key: {index[sp[0]]: sp[2] for sp in ref.specs}}

    for s in active:
        if s is ref:
            continue
        mine = {sp[0]: sp for sp in s.specs}
        ratio = _ratio(set(mine), set(out_keys))
        if ratio < 0.5:
            if options.match_by_position and len(s.columns) == len(ref.columns):
                maps[s.key] = {j: j for j in range(len(ref.specs))}
                s.level, s.message = "warn", "Matched to the first file by column POSITION (names differ)"
                continue
            overlap = len(set(mine) & set(out_keys))
            if s.sheet is not None and options.sheets == "all":
                s.layout_skip, s.level, s.message = True, "warn", "Different layout, not merged"
            else:
                s.level = "error"
                s.message = (f"Columns don't match the other files ({overlap} of {len(mine)} found). "
                             "Is the header row right, or is this a different report?")
            continue
        cmap = {}
        for k, (_, display, idx) in mine.items():
            if k in index:
                cmap[index[k]] = idx
            elif options.column_mode == "union":
                index[k] = len(out_keys)
                out_keys.append(k)
                out_names.append(display)
                cmap[index[k]] = idx
                warnings.append(f"{s.name}: adds column '{display}'")
            else:
                s.extra.append(display)
        maps[s.key] = cmap

    width = len(out_keys)
    final_active = []
    for s in active:
        cmap = maps.get(s.key)
        if cmap is None:
            continue
        s.colmap = [cmap.get(j, -1) for j in range(width)]
        s.missing = [out_names[j] for j in range(width) if j not in cmap]
        notes = []
        if s.missing:
            notes.append("Blank (not in this file): " + ", ".join(s.missing[:4]) + ("…" if len(s.missing) > 4 else ""))
        if s.extra:
            notes.append("Not in output: " + ", ".join(s.extra[:4]) + ("…" if len(s.extra) > 4 else ""))
        if notes:
            s.message = "; ".join(filter(None, [s.message, "; ".join(notes)]))
            s.level = "warn"
        final_active.append(s)
    return Plan(list(out_names), final_active, warnings)


# ── output ──────────────────────────────────────────────────────────────────────
def unique_path(folder: str, base: str, ext: str) -> str:
    p = os.path.join(folder, base + ext)
    n = 2
    while os.path.exists(p):
        p = os.path.join(folder, f"{base} ({n}){ext}")
        n += 1
    return p


class _Sink:
    """Writes rows to temp part files; finish() renames them into place."""

    def __init__(self, folder, base, fmt, columns, max_rows):
        self.folder, self.base, self.fmt, self.columns = folder, base, fmt, columns
        self.ext = ".xlsx" if fmt == "xlsx" else ".csv"
        limit = XLSX_MAX_ROWS - 1 if fmt == "xlsx" else 0
        if max_rows:
            limit = min(limit, max_rows) if limit else max_rows
        self.limit = limit
        self.parts: list[tuple[str, int]] = []   # (temp path, data rows)
        self._tag = f"{os.getpid()}-{int(time.time())}"
        self._fh = self._writer = self._wb = self._ws = None
        self._path = None
        self._count = 0
        self.truncated_cells = 0
        self.total = 0

    def _tmp(self):
        return os.path.join(self.folder, f".{self.base}.part{len(self.parts) + 1}.{self._tag}.tmp")

    def _open(self):
        path = self._tmp()
        if self.fmt == "xlsx":
            import openpyxl
            self._wb = openpyxl.Workbook(write_only=True)
            self._ws = self._wb.create_sheet("Merged")
            self._ws.append(self._xl(self.columns))
        else:
            self._fh = open(_lp(path), "w", encoding="utf-8-sig", newline="")
            self._writer = csv.writer(self._fh)
            self._writer.writerow(self.columns)
        self._path, self._count = path, 0

    def _xl(self, row):
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
        out = []
        for c in row:
            if len(c) > XLSX_MAX_CELL:
                c = c[:XLSX_MAX_CELL]
                self.truncated_cells += 1
            out.append(ILLEGAL_CHARACTERS_RE.sub("", c) if c else c)
        return out

    def _close_part(self):
        if self._path is None:
            return
        if self.fmt == "xlsx":
            self._wb.save(_lp(self._path))
            self._wb.close()
            self._wb = self._ws = None
        else:
            self._fh.close()
            self._fh = self._writer = None
        self.parts.append((self._path, self._count))
        self._path = None

    def write(self, row):
        if self._path is None:
            self._open()
        elif self.limit and self._count >= self.limit:
            self._close_part()
            self._open()
        if self.fmt == "xlsx":
            self._ws.append(self._xl(row))
        else:
            self._writer.writerow(row)
        self._count += 1
        self.total += 1

    def finish(self) -> list[tuple[str, int]]:
        if self._path is None and not self.parts:
            self._open()                       # header-only output
        self._close_part()
        finals = []
        multi = len(self.parts) > 1
        for i, (tmp, rows) in enumerate(self.parts, 1):
            target = unique_path(self.folder, f"{self.base}_part{i}" if multi else self.base, self.ext)
            try:
                os.replace(_lp(tmp), _lp(target))
            except PermissionError:
                raise MergeError(f"Cannot save '{os.path.basename(target)}'. It may be open in another program")
            finals.append((target, rows))
        self.parts = []
        return finals

    def abort(self):
        try:
            if self._fh:
                self._fh.close()
            if self._wb:
                self._wb.close()
        except Exception:
            pass
        paths = [p for p, _ in self.parts] + ([self._path] if self._path else [])
        for p in paths:
            try:
                os.remove(_lp(p))
            except OSError:
                pass


def _verify_csv(path: str, expected: int, cancelled) -> bool:
    n = -1                                    # minus the header record
    with open(_lp(path), "r", encoding="utf-8-sig", newline="") as fh:
        for i, _ in enumerate(csv.reader(fh)):
            n += 1
            if i % 50000 == 0:
                _check(cancelled)
    return n == expected


# ── the merge ───────────────────────────────────────────────────────────────────
def merge(sources: list[Source], options: MergeOptions, out_dir: str, out_name: str = "Merged",
          progress: Callable | None = None, cancelled: Callable | None = None) -> MergeResult:
    """Merge the usable sources. Never raises: problems come back in the result."""
    t0 = time.perf_counter()
    result = MergeResult(sources=sources)
    sink = None
    try:
        for s in sources:                      # a second run must not add to the first run's counts
            for stat in ("rows_read", "rows_written", "blank", "repeated_headers", "total_like",
                         "total_dropped", "dup_dropped", "short_rows", "extra_cell_rows", "unmapped_cells"):
                setattr(s, stat, 0)
        plan = plan_columns(sources, options)
        active, columns = plan.active, list(plan.columns)
        result.warnings = list(plan.warnings)
        if not active:
            raise MergeError("There are no readable files to merge.")
        add_sheet = options.add_source_column and any(s.sheet is not None for s in active)
        if options.add_source_column:
            columns += ["Source File"] + (["Source Sheet"] if add_sheet else [])
        result.columns = columns
        if options.output_format == "xlsx" and len(columns) > XLSX_MAX_COLS:
            raise MergeError(f"{len(columns)} columns is more than Excel allows ({XLSX_MAX_COLS}). Use CSV output.")
        os.makedirs(out_dir, exist_ok=True)
        # Excel files are zipped: their text form is several times larger
        need = sum(s.size * (6 if s.kind in ("xlsx", "xls") else 1.2) for s in {s.path: s for s in active}.values())
        free = shutil.disk_usage(out_dir).free
        if free < need:
            raise MergeError(f"Not enough free disk space in the results folder "
                             f"({human_size(free)} free, about {human_size(need)} needed).")
        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", out_name.strip() or "Merged").rstrip(" .") or "Merged"
        sink = _Sink(out_dir, name, options.output_format, columns, options.max_rows_per_file)
        seen: set[int] = set()
        for k, src in enumerate(active):
            _check(cancelled)
            _merge_one(src, k, len(active), options, sink, add_sheet, seen, progress, cancelled)
        outputs = sink.finish()
        result.outputs = [p for p, _ in outputs]
        result.rows_written = sink.total
        if sink.truncated_cells:
            result.warnings.append(f"{sink.truncated_cells:,} cell(s) were longer than Excel's 32,767 character limit and were cut. Use CSV to keep them whole.")
        if options.verify and options.output_format == "csv":
            if progress:
                progress(0.99, "Verifying the saved file", sink.total)
            result.verified = all(_verify_csv(p, n, cancelled) for p, n in outputs)
            if not result.verified:
                raise MergeError("Verification failed: the saved file does not contain the expected number of rows. Do not use it.")
        _collect_warnings(active, result)
        result.ok = True
    except Cancelled:
        result.cancelled = True
        if sink:
            sink.abort()
    except MergeError as exc:
        result.error = str(exc)
        if sink:
            sink.abort()
    except BaseException as exc:                      # noqa: BLE001 - report everything as text
        result.error = f"Unexpected problem: {type(exc).__name__}: {exc}"
        result.detail = traceback.format_exc()
        if sink:
            sink.abort()
    result.seconds = time.perf_counter() - t0
    if result.outputs and not result.cancelled:
        try:
            base = os.path.splitext(result.outputs[0])[0]
            result.report_path = base + "_report.txt"
            with open(_lp(result.report_path), "w", encoding="utf-8") as fh:
                fh.write(build_report(result, options))
        except OSError:
            result.report_path = ""
    return result


def _merge_one(src, k, n, options, sink, add_sheet, seen, progress, cancelled):
    width = len(src.columns)
    cmap = src.colmap
    identity = (len(cmap) == width and cmap == list(range(width)))
    hdr_norm = tuple(clean_name(c).casefold() for c in src.columns)
    hdr_first = next((h for h in hdr_norm if h), "")
    first_idx = next((i for i, h in enumerate(hdr_norm) if h), 0)
    trim, dedupe = options.trim, options.drop_duplicate_rows
    extra_cols = ([os.path.basename(src.path)] + ([src.sheet or ""] if add_sheet else [])) if options.add_source_column else []
    mapped = {i for i in cmap if i >= 0}
    unmapped_idx = [i for i in range(width) if i not in mapped]
    label = src.name
    with RowReader(src) as rd:
        it = iter(rd)
        try:
            for _ in range(src.header_row):
                next(it)
        except StopIteration:
            return
        for count, row in enumerate(it, 1):
            if count % 2000 == 0:
                _check(cancelled)
                if progress:
                    frac = rd.fraction
                    inner = frac if frac is not None else 0.0
                    progress((k + inner) / n, f"{label}  ({k + 1} of {n})", sink.total)
            src.rows_read += 1
            if trim:
                row = [c.replace("\t", "").strip() if c else c for c in row]
            if not any(row):
                src.blank += 1
                continue
            nrow = len(row)
            if nrow > width and any(row[width:]):
                src.extra_cell_rows += 1
            if nrow < width:
                src.short_rows += 1
                row = row + [""] * (width - nrow)
            if options.drop_repeated_headers and row[first_idx].strip().casefold() == hdr_first \
                    and tuple(clean_name(c).casefold() for c in row[:width]) == hdr_norm:
                src.repeated_headers += 1
                continue
            lead = next((c for c in row[:3] if c), "")
            if lead and len(lead) < 20 and lead.casefold().strip(" :") in TOTAL_WORDS:
                src.total_like += 1
                if options.drop_total_rows:
                    src.total_dropped += 1
                    continue
            if identity:
                out = row[:width] if len(row) > width else row
            else:
                out = [row[i] if i >= 0 else "" for i in cmap]
                if unmapped_idx and any(row[i] for i in unmapped_idx):
                    src.unmapped_cells += 1
            if dedupe:
                h = hash(tuple(out))
                if h in seen:
                    src.dup_dropped += 1
                    continue
                seen.add(h)
            if extra_cols:
                out = list(out) + extra_cols
            sink.write(out)
            src.rows_written += 1


def _collect_warnings(active, result):
    w = result.warnings
    for s in active:
        if s.total_like and not s.total_dropped:
            w.append(f"{s.name}: {s.total_like} row(s) look like totals and were kept. Check amounts are not double counted, or tick 'Drop total rows'.")
        if s.extra_cell_rows:
            w.append(f"{s.name}: {s.extra_cell_rows} row(s) had data to the right of the header that could not be placed in a column.")
        if s.unmapped_cells:
            w.append(f"{s.name}: {s.unmapped_cells} row(s) had data in columns that are not in the output.")
        if s.short_rows:
            w.append(f"{s.name}: {s.short_rows} row(s) were shorter than the header and were padded with blanks.")


def build_report(result: MergeResult, options: MergeOptions) -> str:
    L = []
    add = L.append
    add("FILE MERGE REPORT")
    add("=" * 70)
    add(f"Created        : {datetime.now():%Y-%m-%d %H:%M:%S}")
    for p in result.outputs:
        add(f"Output         : {p}")
    add(f"Rows written   : {result.rows_written:,}")
    add(f"Columns        : {len(result.columns)}")
    add(f"Time           : {result.seconds:.1f}s")
    if result.verified is not None:
        add(f"Verified       : {'yes, the saved file was re-read and the row count matches' if result.verified else 'NO'}")
    add("")
    add("EVERY INPUT ROW IS ACCOUNTED FOR")
    add("-" * 70)
    head = f"{'File':<38}{'Read':>9}{'Written':>9}{'Blank':>7}{'Hdr':>5}{'Total':>6}{'Dup':>5}"
    add(head)
    tr = tw = 0
    for s in result.sources:
        if not s.include or s.level == "error" or not s.colmap:
            continue
        name = s.name if len(s.name) <= 37 else s.name[:34] + "..."
        add(f"{name:<38}{s.rows_read:>9,}{s.rows_written:>9,}{s.blank:>7,}{s.repeated_headers:>5,}{s.total_dropped:>6,}{s.dup_dropped:>5,}")
        tr += s.rows_read
        tw += s.rows_written
        if s.rows_read != s.rows_written + s.blank + s.repeated_headers + s.total_dropped + s.dup_dropped:
            add("   !! row count mismatch for this file")
    add(f"{'TOTAL':<38}{tr:>9,}{tw:>9,}")
    add("")
    add("FILES")
    add("-" * 70)
    for s in result.sources:
        state = "merged" if (s.include and s.level != "error" and s.colmap) else ("NOT MERGED" if s.level == "error" else "skipped")
        add(f"[{state}] {s.name}")
        if s.kind:
            enc = f", {s.encoding}, delimiter {s.delimiter!r}" if s.kind == "csv" else ""
            add(f"    {s.kind}{enc}, header row {s.header_row}{' (auto)' if s.header_auto else ''}, {human_size(s.size)}")
        if s.message:
            add(f"    {s.message}")
    add("")
    add("OUTPUT COLUMNS")
    add("-" * 70)
    for i, c in enumerate(result.columns, 1):
        add(f"{i:>3}. {c}")
    if result.warnings:
        add("")
        add("THINGS TO CHECK")
        add("-" * 70)
        for w in result.warnings:
            add(f"- {w}")
    return "\n".join(L) + "\n"
