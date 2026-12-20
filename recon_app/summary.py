"""
generate_summary.py
-------------------
Reads the recon and unrecon CSV outputs for all accounts
and generates a clean management summary Excel file.

One sheet per account. Each sheet has:
  1. Volume comparison  (our side vs their side + Difference row)
  2. Matched breakdown  (recon combination — our status vs their status)
  3. Unmatched breakdown (each side independently - ALL STATUSES)

Plus:
  - An Unrecon Summary sheet with aggregate totals and hyperlinks.
  - A master Unreconciled Details sheet (SUCCESS ONLY).

Usage:
    python generate_summary.py

Output:
    Reconciliation_Summary.xlsx
"""

import json
import os
from copy import copy

import pandas as pd
import csv
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .rules import has_status_mapping, normalize_status_series

# ── Auto-discovery ───────────────────────────────────────────────────────────

def discover_accounts(folder="."):
    """
    Scan a folder for *_Recon.csv / *_Unrecon.csv pairs.
    Account name is derived from the filename prefix.
    """
    import glob
    accounts = []
    for recon_f in sorted(glob.glob(os.path.join(folder, "*_Recon.csv"))):
        name      = os.path.basename(recon_f)[:-len("_Recon.csv")]
        unrecon_f = os.path.join(folder, f"{name}_Unrecon.csv")
        if os.path.exists(unrecon_f):
            accounts.append({"name": name, "recon_csv": recon_f, "unrecon_csv": unrecon_f})
        else:
            print(f"  ⚠  Found {recon_f} but no matching {unrecon_f} — skipping")
    return accounts

OUTPUT_FILE = "Reconciliation_Summary.xlsx"

# ── Date logic ────────────────────────────────────────────────────────────────
def get_account_date(account_name, offset_days=None):
    """Return the report date using an account's configured offset."""
    from datetime import date as _date, timedelta
    # Reports usually cover the previous day; accounts can override this.
    offset = offset_days if offset_days is not None else 1
    return (_date.today() - timedelta(days=offset)).strftime("%B %d, %Y")

# ── Styles ────────────────────────────────────────────────────────────────────
def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def make_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

FILL_TITLE     = make_fill("1F4E79")   # dark blue  — account title
FILL_SECTION   = make_fill("2E75B6")   # mid blue   — section headers
FILL_HEADER    = make_fill("D6E4F0")   # light blue — column headers
FILL_TOTAL     = make_fill("FFF2CC")   # yellow     — total rows
FILL_DIFF      = make_fill("FCE4D6")   # orange     — difference row
FILL_OK        = make_fill("E2EFDA")   # green      — success-success
FILL_WARN      = make_fill("FFF2CC")   # yellow     — mixed combos
FILL_WHITE     = make_fill("FFFFFF")
FILL_MISSING   = make_fill("FCE4D6")   # red-ish    — unmatched

FONT_TITLE   = Font(bold=True, color="FFFFFF", size=12)
FONT_SECTION = Font(bold=True, color="FFFFFF", size=11)
FONT_HEADER  = Font(bold=True, size=10)
FONT_TOTAL   = Font(bold=True, size=10)
FONT_NORMAL  = Font(size=10)
FONT_LINK    = Font(color="0563C1", underline="single", size=10) # Standard link style

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT   = Alignment(horizontal="left",   vertical="center")
ALIGN_RIGHT  = Alignment(horizontal="right",  vertical="center")

BORDER = make_border()

# ── CSV block reader ──────────────────────────────────────────────────────────

LEFT_SUMMARY = "OUR SIDE SUMMARY"
LEFT_UNRECON = "OUR SIDE UNRECON"

FIXED_LABELS = {
    LEFT_SUMMARY,
    LEFT_UNRECON,
    "RECON MATRIX",
    "AMOUNT MISMATCHES",
}
MAX_MISMATCH_ROWS = 500

_dynamic_labels = set()

def register_label(label):
    _dynamic_labels.add(label.upper().strip())

def is_known_label(row_vals):
    non_empty = [str(v).strip() for v in row_vals if str(v).strip() not in ("", "---", "nan")]
    if not non_empty:
        return False
    first = non_empty[0].upper().strip()
    return first in FIXED_LABELS or first in _dynamic_labels

def parse_blocks(csv_path):
    if not os.path.exists(csv_path):
        return {}

    raw = pd.read_csv(csv_path, header=None, dtype=str,
                      encoding="utf-8-sig", on_bad_lines="skip")
    raw = raw.fillna("")

    blocks = {}
    all_rows = raw.values.tolist()   # one conversion instead of raw.iloc[i] for every row

    for i in range(len(all_rows)):
        # Cheap pre-check: a label row is recognised by its first non-empty cell, so
        # most (data) rows are skipped here without building the full stripped list.
        first_cell = next((c for c in (str(v).strip() for v in all_rows[i]) if c not in ("", "---", "nan")), None)
        if first_cell is None or (first_cell.upper() not in FIXED_LABELS and first_cell.upper() not in _dynamic_labels):
            continue
        row_vals = [str(v).strip() for v in all_rows[i]]

        if not is_known_label(row_vals):
            continue

        non_empty = [v for v in row_vals if v not in ("", "---", "nan")]
        label = non_empty[0].upper()

        # A two-table title row (e.g. "OUR SIDE SUMMARY --- THEIR SIDE SUMMARY")
        # carries the real right-hand label in the row itself. Capture it so
        # the right-hand block is stored under its own name rather than a
        # generic f"{label}_RIGHT" key.
        title_divider_idx = next((ci for ci, v in enumerate(row_vals) if v == "---"), None)
        right_title_label = None
        if title_divider_idx is not None:
            right_title_candidates = [v for v in row_vals[title_divider_idx + 1:] if v not in ("", "nan")]
            if right_title_candidates:
                right_title_label = right_title_candidates[0].upper()

        if i + 1 >= len(raw):
            continue

        header_row = raw.iloc[i + 1].tolist()
        
        # FIX: Filter out empty/NaN columns to prevent Excel formatting bleeding to Column Z
        keep_cols = [ci for ci, v in enumerate(header_row) if str(v).strip() not in ("---", "", "nan")]
        headers   = [str(header_row[ci]).strip() for ci in keep_cols]

        if not any(headers):
            continue

        data = []
        j = i + 2
        while j < len(raw):
            drow = raw.iloc[j].tolist()
            drow_keep = [str(drow[ci]).strip() if ci < len(drow) else "" for ci in keep_cols]
            if not any(v not in ("", "nan") for v in drow_keep):
                break
            data.append(drow_keep)
            j += 1

        if data:
            full_header = [str(header_row[ci]).strip() for ci in range(len(header_row))]
            divider_pos = [ci for ci, v in enumerate(full_header) if v == "---"]

            if divider_pos:
                div = divider_pos[0]
                left_cols  = [ci for ci in keep_cols if ci < div]
                right_cols = [ci for ci in keep_cols if ci > div]
                left_hdrs  = [str(header_row[ci]).strip() for ci in left_cols]
                right_hdrs = [str(header_row[ci]).strip() for ci in right_cols]

                left_data  = []
                right_data = []
                for k2 in range(i + 2, j):
                    drow = raw.iloc[k2].tolist()
                    lv = [str(drow[ci]).strip() if ci < len(drow) else "" for ci in left_cols]
                    rv = [str(drow[ci]).strip() if ci < len(drow) else "" for ci in right_cols]
                    if any(v not in ("", "nan") for v in lv):
                        left_data.append(lv)
                    if any(v not in ("", "nan") for v in rv):
                        right_data.append(rv)

                # Use the real right-hand label captured above when there is
                # one; fall back to f"{label}_RIGHT" otherwise.
                right_key = right_title_label if right_title_label else label + "_RIGHT"

                if left_data and left_hdrs:
                    df_l = pd.DataFrame(left_data, columns=left_hdrs)
                    df_l = df_l[df_l.apply(lambda r: any(str(v).strip() not in ("", "nan") for v in r), axis=1)]
                    blocks[label] = df_l.reset_index(drop=True)

                if right_data and right_hdrs:
                    df_r = pd.DataFrame(right_data, columns=right_hdrs)
                    df_r = df_r[df_r.apply(lambda r: any(str(v).strip() not in ("", "nan") for v in r), axis=1)]
                    blocks[right_key] = df_r.reset_index(drop=True)
            else:
                df = pd.DataFrame(data, columns=headers)
                df = df[df.apply(lambda r: any(str(v).strip() not in ("", "nan") for v in r), axis=1)]
                df = df.reset_index(drop=True)
                blocks[label] = df

    return blocks

def to_num(val):
    try:
        return float(str(val).replace(",", "").strip())
    except:
        return 0.0

# ── Excel writer helpers ──────────────────────────────────────────────────────

def write_cell(ws, row, col, value, font=None, fill=None, align=None, border=True):
    font, fill, align = font or FONT_NORMAL, fill or FILL_WHITE, align or ALIGN_LEFT
    cell = ws.cell(row=row, column=col, value=value)
    # Assigning a style makes openpyxl hash it and look it up in the workbook's
    # style tables, which dominates large sheets. The result is a small array of
    # indices into those tables, so work it out once per combination and copy it.
    # The cache lives on the workbook (indices are per workbook) and keeps the
    # style objects alive, so their id()s cannot be reused while cached.
    cache = ws.parent.__dict__.setdefault("_recon_style_cache", {})
    key = (id(font), id(fill), id(align), bool(border))
    hit = cache.get(key)
    if hit is not None:
        cell._style = copy(hit[0])
        return cell
    cell.font, cell.fill, cell.alignment = font, fill, align
    if border:
        cell.border = BORDER
    cache[key] = (copy(cell._style), (font, fill, align))
    return cell

def write_title_row(ws, row, text, n_cols, fill=FILL_TITLE, font=FONT_TITLE):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font      = font
    cell.fill      = fill
    cell.alignment = ALIGN_CENTER
    cell.border    = BORDER
    for c in range(2, n_cols + 1):
        ws.cell(row=row, column=c).fill   = fill
        ws.cell(row=row, column=c).border = BORDER

def write_section(ws, row, text, n_cols):
    write_title_row(ws, row, text, n_cols, fill=FILL_SECTION, font=FONT_SECTION)

def auto_width(ws, min_w=12, max_w=35):
    for col_cells in ws.columns:
        width = max(
            len(str(c.value)) if c.value is not None else 0
            for c in col_cells
        )
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = (
            min(max(width + 2, min_w), max_w)
        )

# ── Table writers ─────────────────────────────────────────────────────────────

def write_volume_table(ws, row, cnp_summary, cpt_summary, cpt_name, left_name="Our side"):
    N_COLS = 3
    write_section(ws, row, "1. VOLUME COMPARISON", N_COLS)
    row += 1

    for ci, h in enumerate(["", "Count", "Amount"], start=1):
        write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
    row += 1

    cnp_count,  cnp_amount  = get_total(cnp_summary)
    cpt_count,  cpt_amount  = get_total(cpt_summary)
    diff_count  = cnp_count  - cpt_count
    diff_amount = cnp_amount - cpt_amount

    for label, count, amount, fill in [
        (left_name,      cnp_count, cnp_amount, FILL_WHITE),
        (cpt_name,      cpt_count, cpt_amount, FILL_WHITE),
        ("Difference",  diff_count, diff_amount, FILL_DIFF),
    ]:
        fnt = FONT_TOTAL if label == "Difference" else FONT_NORMAL
        write_cell(ws, row, 1, label, font=fnt, fill=fill)
        write_cell(ws, row, 2, int(count),  font=fnt, fill=fill, align=ALIGN_RIGHT)
        write_cell(ws, row, 3, round(amount, 2), font=fnt, fill=fill, align=ALIGN_RIGHT)
        ws.cell(row=row, column=3).number_format = "#,##0.00"
        row += 1

    return row + 1

def write_recon_table(ws, row, recon_combo, cpt_name):
    recon_combo = recon_combo.loc[:, [c for c in recon_combo.columns
                                      if str(c).strip() not in ("", "nan")]]
    cols   = list(recon_combo.columns)
    N_COLS = len(cols)

    amount_cols = [c for c in cols if "amount" in str(c).lower().replace("_", " ")]
    count_cols  = [c for c in cols if "count"  in str(c).lower().replace("_", " ")]

    write_section(ws, row, "2. MATCHED BREAKDOWN", N_COLS)
    row += 1

    for ci, h in enumerate(cols, start=1):
        write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
    row += 1

    for _, r in recon_combo.iterrows():
        is_total = str(r.iloc[0]).upper() == "TOTAL"

        if is_total:
            fill = FILL_TOTAL
            fnt  = FONT_TOTAL
        elif "Success" in str(r.iloc[0]) and (N_COLS < 3 or "Success" in str(r.iloc[1])):
            fill = FILL_OK
            fnt  = FONT_NORMAL
        else:
            fill = FILL_WARN
            fnt  = FONT_NORMAL

        for ci, col in enumerate(cols, start=1):
            val      = r[col]
            is_amt   = col in amount_cols
            is_count = col in count_cols
            if is_amt or is_count:
                try:
                    val  = to_num(val)
                    cell = write_cell(ws, row, ci, val, font=fnt, fill=fill, align=ALIGN_RIGHT)
                    cell.number_format = "#,##0.00" if is_amt else "#,##0"
                    continue
                except:
                    pass
            write_cell(ws, row, ci, val, font=fnt, fill=fill)
        row += 1

    return row + 1

def write_unrecon_table(ws, row, cnp_unrecon, cpt_unrecon, cpt_name, left_name="Our side"):
    N_COLS = 3
    write_section(ws, row, "3. UNMATCHED BREAKDOWN", N_COLS)
    row += 1

    for df, label in [(cnp_unrecon, left_name), (cpt_unrecon, cpt_name)]:
        if df.empty:
            continue

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=N_COLS)
        cell = ws.cell(row=row, column=1, value=label)
        cell.font      = FONT_HEADER
        cell.fill      = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border    = BORDER
        for c in range(2, N_COLS + 1):
            ws.cell(row=row, column=c).fill   = FILL_HEADER
            ws.cell(row=row, column=c).border = BORDER
        row += 1

        cols = list(df.columns)
        for ci, h in enumerate(cols, start=1):
            write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
        row += 1

        for _, r in df.iterrows():
            is_total = str(r.iloc[0]).upper() == "TOTAL"
            fill = FILL_TOTAL if is_total else FILL_WHITE
            fnt  = FONT_TOTAL if is_total else FONT_NORMAL

            for ci, col in enumerate(cols, start=1):
                val = r[col]
                if ci >= 2:
                    try:
                        val = to_num(val)
                        cell = write_cell(ws, row, ci, val, font=fnt, fill=fill, align=ALIGN_RIGHT)
                        cell.number_format = "#,##0.00" if ci == 3 else "#,##0"
                        continue
                    except:
                        pass
                write_cell(ws, row, ci, val, font=fnt, fill=fill)
            row += 1
        row += 1

    return row + 1

def detect_cpt_name(recon_blocks, unrecon_blocks, account_name):
    skip = FIXED_LABELS | {"OUR SIDE"}

    # The right-hand block is stored under its own title (e.g. "THEIR SIDE
    # SUMMARY"), so the partner's display name can be read back from it.
    for key in list(recon_blocks) + list(unrecon_blocks):
        if "_RIGHT" in key:
            continue
        clean = (key.replace(" UNRECON SUMMARY", "").replace(" UNRECON", "")
                    .replace(" SUMMARY", "").strip())
        if clean and clean not in skip:
            return clean.title()

    # No named right-hand block: fall back to the account name.
    return account_name

# ── Unreconciled details & Master Summary ─────────────────────────────────────

def _find(df, name):
    if not name:
        return None
    return next((c for c in df.columns if c.strip().lower() == str(name).strip().lower()), None)


def success_rows(df, side_cfg, success_values):
    """Rows whose status counts as Success for this side.

    Uses the side's own status mapping when it has one (the same rule as the
    matched breakdown), otherwise the account's list of success words. A side
    without a status column keeps every row."""
    if df.empty:
        return df
    status_col = (side_cfg or {}).get("status_col")
    col = _find(df, status_col) if status_col else (None if side_cfg else _find(df, "status"))
    if col is None:
        return df
    rules = (side_cfg or {}).get("status_rules")
    if has_status_mapping(rules):
        mask = normalize_status_series(df[col], rules) == "Success"
    else:
        mask = df[col].astype(str).str.strip().str.lower().isin({str(v).lower() for v in success_values})
    return df[mask].reset_index(drop=True)


def extract_both_sides(csv_path, success_values=None, left_display=None, right_display=None,
                       left_side=None, right_side=None):
    empty = pd.DataFrame(), pd.DataFrame(), "Our side", "Their side"
    if not os.path.exists(csv_path):
        return empty

    raw  = pd.read_csv(csv_path, header=None, dtype=str,
                       encoding="utf-8-sig", on_bad_lines="skip").fillna("")
    rows = [[str(v).strip() for v in r] for r in raw.values.tolist()]

    data_start  = None
    left_hdrs   = None
    right_hdrs  = None
    div_col     = None
    left_label  = "Our side"
    right_label = "Their side"

    for i, row in enumerate(rows):
        non_empty = [v for v in row if v not in ("", "nan")]
        if not non_empty:
            continue
        first = non_empty[0].upper()
        if any(k in first for k in ("SUMMARY","UNRECON","RECON","MATRIX","TOTAL")):
            continue
        if "---" in row and i + 1 < len(rows):
            labels = [v for v in non_empty if v != "---"]
            if len(labels) >= 1: left_label  = labels[0]
            if len(labels) >= 2: right_label = labels[1]
            hdr_row = rows[i + 1]
            div = next((ci for ci, v in enumerate(hdr_row) if v == "---"), None)
            if div is not None:
                div_col    = div
                left_hdrs  = [h for h in hdr_row[:div]      if h not in ("","nan","---")]
                right_hdrs = [h for h in hdr_row[div + 1:]  if h not in ("","nan","---")]
                data_start = i + 2
                break

    if data_start is None or not left_hdrs:
        return empty

    left_recs  = []
    right_recs = []

    for row in rows[data_start:]:
        non_empty = [v for v in row if v not in ("", "nan")]
        if not non_empty:
            break
        first = non_empty[0].upper()
        if any(k in first for k in ("SUMMARY","UNRECON","RECON","MATRIX","TOTAL")):
            break

        lv = (row[:div_col]      + [""] * len(left_hdrs))[:len(left_hdrs)]
        rv = (row[div_col + 1:]  + [""] * len(right_hdrs))[:len(right_hdrs)] if right_hdrs else []

        left_recs.append(lv)
        right_recs.append(rv if rv else [""] * len(right_hdrs))

    def to_df_filtered(recs, hdrs, side_cfg):
        if not recs or not hdrs:
            return pd.DataFrame()
        df = pd.DataFrame(recs, columns=hdrs)
        df = df[df.apply(
            lambda r: any(v not in ("","nan","None","") for v in r), axis=1
        )].reset_index(drop=True)
        return success_rows(df, side_cfg, ALL_SUCCESS)

    # Fallback success words when a side has no status mapping: partners spell
    # success differently ("success", "complete", "0", ...). Accounts can override it.
    ALL_SUCCESS = success_values or ["success", "complete", "0", "completed", "successful"]

    left_df  = to_df_filtered(left_recs,  left_hdrs,  left_side)
    right_df = to_df_filtered(right_recs, right_hdrs, right_side)

    return left_df, right_df, left_display or left_label, right_display or right_label


def amount_column(df, configured=None):
    """The amount column: the one configured for the side, else a column whose
    name mentions an amount."""
    col = _find(df, configured)
    if col is not None:
        return col
    return next((c for c in df.columns if any(k in str(c).lower() for k in ("amount", "amt"))), None)


def get_total_amount(df, configured=None):
    if df.empty:
        return 0.0
    col = amount_column(df, configured)
    return float(sum(to_num(v) for v in df[col])) if col is not None else 0.0

def build_unreconciled_details(wb, accounts):
    ws = wb.create_sheet(title="Unreconciled Details")
    summary_stats = []
    max_total_w = 1

    def write_side(ws, row, vals, cols, start, fill, amt_col=None):
        for ci, col in enumerate(cols, start):
            val = vals.get(col, "")
            if val in ("", "nan"): val = ""
            if col == amt_col or any(k in col.lower() for k in ("amount","amt")):
                try:
                    v    = to_num(val)
                    cell = write_cell(ws, row, ci, v, font=FONT_NORMAL,
                                      fill=fill, align=ALIGN_RIGHT)
                    cell.number_format = "#,##0.00"; continue
                except: pass
            write_cell(ws, row, ci, val, font=FONT_NORMAL, fill=fill)

    row      = 3
    any_data = False

    for acc in accounts:
        name   = acc["name"]
        blocks = acc.get("blocks")
        if not blocks:
            continue
        left_side, right_side = blocks["left_side"], blocks["right_side"]
        success_values = blocks.get("success_values") or ["success", "complete", "0", "completed", "successful"]
        left_df, right_df, left_label, right_label = extract_both_sides(
            acc["unrecon_csv"], success_values, blocks["left_display"], blocks["partner_display"],
            left_side, right_side,
        )

        if left_df.empty and right_df.empty:
            continue

        left_amt = amount_column(left_df, left_side.get("amount_col")) if not left_df.empty else None
        right_amt = amount_column(right_df, right_side.get("amount_col")) if not right_df.empty else None
        target_row = row
        summary_stats.append({
            "account": name,
            "cnp_count": len(left_df),
            "cnp_amount": get_total_amount(left_df, left_amt),
            "cpt_count": len(right_df),
            "cpt_amount": get_total_amount(right_df, right_amt),
            "target_row": target_row
        })

        any_data  = True
        lcols     = list(left_df.columns) if not left_df.empty else []
        rcols     = list(right_df.columns) if not right_df.empty else []
        
        L         = len(lcols)
        R         = len(rcols)
        div_col   = L + 1
        rstart    = L + 2
        total_w   = rstart + R - 1 if R else div_col
        
        if total_w > max_total_w:
            max_total_w = total_w

        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_w)
        cell = ws.cell(row=row, column=1, value=name)
        cell.font = FONT_SECTION; cell.fill = FILL_SECTION
        cell.alignment = ALIGN_LEFT; cell.border = BORDER
        for c in range(2, total_w + 1):
            ws.cell(row=row, column=c).fill = FILL_SECTION
            ws.cell(row=row, column=c).border = BORDER
        row += 1

        if lcols:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=L)
            cell = ws.cell(row=row, column=1, value=left_label)
            cell.font = FONT_HEADER; cell.fill = FILL_HEADER
            cell.alignment = ALIGN_CENTER; cell.border = BORDER
            for c in range(2, L + 1):
                ws.cell(row=row, column=c).fill = FILL_HEADER
                ws.cell(row=row, column=c).border = BORDER
        ws.cell(row=row, column=div_col).fill = PatternFill(fill_type=None)
        if rcols:
            ws.merge_cells(start_row=row, start_column=rstart,
                           end_row=row, end_column=rstart + R - 1)
            cell = ws.cell(row=row, column=rstart, value=right_label)
            cell.font = FONT_HEADER; cell.fill = FILL_HEADER
            cell.alignment = ALIGN_CENTER; cell.border = BORDER
            for c in range(rstart + 1, rstart + R):
                ws.cell(row=row, column=c).fill = FILL_HEADER
                ws.cell(row=row, column=c).border = BORDER
        row += 1

        for ci, h in enumerate(lcols, 1):
            write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
        ws.cell(row=row, column=div_col).fill = PatternFill(fill_type=None)
        for ci, h in enumerate(rcols, rstart):
            write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
        row += 1

        n = max(len(left_df), len(right_df))
        for ri in range(n):
            fill = make_fill("F2F7FC") if ri % 2 == 0 else FILL_WHITE
            if lcols:
                if ri < len(left_df):
                    write_side(ws, row, left_df.iloc[ri], lcols, 1, fill, left_amt)
                else:
                    for ci in range(1, L + 1):
                        write_cell(ws, row, ci, "", font=FONT_NORMAL, fill=fill)
            ws.cell(row=row, column=div_col).fill = PatternFill(fill_type=None)
            if rcols:
                if ri < len(right_df):
                    write_side(ws, row, right_df.iloc[ri], rcols, rstart, fill, right_amt)
                else:
                    for ci in range(rstart, rstart + R):
                        write_cell(ws, row, ci, "", font=FONT_NORMAL, fill=fill)
            row += 1

        summary = f"{left_label}: {len(left_df)} txn(s)   {right_label}: {len(right_df)} txn(s)"
        write_cell(ws, row, 1, summary, font=FONT_TOTAL, fill=FILL_TOTAL)
        for c in range(2, total_w + 1):
            write_cell(ws, row, c, "", font=FONT_TOTAL, fill=FILL_TOTAL)
        row += 2

    if not any_data:
        ws.cell(row=3, column=1,
                value="No unreconciled SUCCESS transactions found today.").font = \
            Font(italic=True, size=10, color="375623")
    else:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_total_w)
        cell = ws.cell(row=1, column=1, value="Unreconciled Transactions — Success Only")
        cell.font = FONT_TITLE; cell.fill = FILL_TITLE
        cell.alignment = ALIGN_CENTER; cell.border = BORDER
        for c in range(2, max_total_w + 1):
            ws.cell(row=1, column=c).fill   = FILL_TITLE
            ws.cell(row=1, column=c).border = BORDER
        
        ws.row_dimensions[1].height = 22
        ws.row_dimensions[2].height = 6

        auto_width(ws, min_w=14, max_w=28)

    ws.freeze_panes = "A3"
    return summary_stats

def build_unrecon_master_summary(wb, summary_data):
    ws = wb.create_sheet(title="Unrecon Summary", index=len(wb.sheetnames)-1)

    write_title_row(ws, 1, "Unreconciled Transactions Summary", 7)
    ws.row_dimensions[1].height = 22

    headers = ["Account", "Our Count", "Our Amount", "Their Count", "Their Amount", "Remarks", "Link"]
    for ci, h in enumerate(headers, 1):
        write_cell(ws, 3, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)

    row = 4
    tot_cnp_c = tot_cnp_a = tot_cpt_c = tot_cpt_a = 0

    for data in summary_data:
        write_cell(ws, row, 1, data["account"])
        write_cell(ws, row, 2, data["cnp_count"], align=ALIGN_RIGHT).number_format = "#,##0"
        write_cell(ws, row, 3, data["cnp_amount"], align=ALIGN_RIGHT).number_format = "#,##0.00"
        write_cell(ws, row, 4, data["cpt_count"], align=ALIGN_RIGHT).number_format = "#,##0"
        write_cell(ws, row, 5, data["cpt_amount"], align=ALIGN_RIGHT).number_format = "#,##0.00"
        write_cell(ws, row, 6, "") # Blank Remarks column

        link_formula = f'=HYPERLINK("#\'Unreconciled Details\'!A{data["target_row"]}", "View Details")'
        write_cell(ws, row, 7, link_formula, font=FONT_LINK, align=ALIGN_CENTER)

        tot_cnp_c += data["cnp_count"]
        tot_cnp_a += data["cnp_amount"]
        tot_cpt_c += data["cpt_count"]
        tot_cpt_a += data["cpt_amount"]
        
        row += 1

    write_cell(ws, row, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL)
    write_cell(ws, row, 2, tot_cnp_c, font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT).number_format = "#,##0"
    write_cell(ws, row, 3, tot_cnp_a, font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT).number_format = "#,##0.00"
    write_cell(ws, row, 4, tot_cpt_c, font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT).number_format = "#,##0"
    write_cell(ws, row, 5, tot_cpt_a, font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT).number_format = "#,##0.00"
    write_cell(ws, row, 6, "", fill=FILL_TOTAL)
    write_cell(ws, row, 7, "", fill=FILL_TOTAL)

    auto_width(ws, min_w=12, max_w=25)
    ws.column_dimensions['F'].width = 30 # Wider Remarks column
    ws.column_dimensions['G'].width = 15 # Link column
    ws.freeze_panes = "A4"

# ── Main ──────────────────────────────────────────────────────────────────────

def get_total(df):
    """Extract (count, amount) from a summary table's TOTAL row (or last row)."""
    total_row = df[df.iloc[:, 0].astype(str).str.upper() == "TOTAL"]
    if total_row.empty:
        total_row = df.iloc[[-1]]
    count  = to_num(total_row.iloc[0, 1])
    amount = to_num(total_row.iloc[0, 2])
    return count, amount


def get_matched_count(recon_combo):
    """Extract the matched Count total from the RECON MATRIX / matched-breakdown table."""
    cols = list(recon_combo.columns)
    count_col = next((c for c in cols if str(c).strip().lower() == "count"), None)
    if count_col is None:
        return 0
    total_row = recon_combo[recon_combo.iloc[:, 0].astype(str).str.upper() == "TOTAL"]
    if total_row.empty:
        total_row = recon_combo.iloc[[-1]]
    return to_num(total_row.iloc[0][count_col])


def write_overview_sheet(wb, overview_rows):
    """
    Account-wise reconciliation overview — one row per account:
        Account | Our Side Count | Their Side Count | Reconciled Count | Recon Rate % | Amount Mismatches

    Placed as the FIRST sheet so it's the landing view when the workbook opens.
    """
    ws = wb.create_sheet(title="Overview", index=0)
    headers = ["Account", "Our Side Count", "Their Side Count", "Reconciled Count", "Recon Rate %", "Amount Mismatches"]

    write_title_row(ws, 1, "ACCOUNT-WISE RECONCILIATION OVERVIEW", len(headers))
    row = 3
    for ci, h in enumerate(headers, start=1):
        write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
    row += 1

    total_our = total_their = total_recon = total_mm = 0
    for r in overview_rows:
        rate = (r["reconciled"] / r["our_count"] * 100) if r["our_count"] else 0.0
        # Flag anything that needs attention so it's visually obvious
        fill = FILL_WHITE if rate >= 99.995 and not r["mismatches"] else FILL_WARN

        write_cell(ws, row, 1, r["account"], font=FONT_NORMAL, fill=fill)
        write_cell(ws, row, 2, int(r["our_count"]),   font=FONT_NORMAL, fill=fill, align=ALIGN_RIGHT)
        write_cell(ws, row, 3, int(r["their_count"]), font=FONT_NORMAL, fill=fill, align=ALIGN_RIGHT)
        write_cell(ws, row, 4, int(r["reconciled"]),  font=FONT_NORMAL, fill=fill, align=ALIGN_RIGHT)
        c = write_cell(ws, row, 5, round(rate, 2), font=FONT_NORMAL, fill=fill, align=ALIGN_RIGHT)
        c.number_format = "0.00\"%\""
        write_cell(ws, row, 6, int(r["mismatches"]), font=FONT_NORMAL, fill=fill, align=ALIGN_RIGHT)

        total_our   += r["our_count"]
        total_their += r["their_count"]
        total_recon += r["reconciled"]
        total_mm    += r["mismatches"]
        row += 1

    overall_rate = (total_recon / total_our * 100) if total_our else 0.0
    write_cell(ws, row, 1, "TOTAL", font=FONT_TOTAL, fill=FILL_TOTAL)
    write_cell(ws, row, 2, int(total_our),   font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
    write_cell(ws, row, 3, int(total_their), font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
    write_cell(ws, row, 4, int(total_recon), font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
    c = write_cell(ws, row, 5, round(overall_rate, 2), font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)
    c.number_format = "0.00\"%\""
    write_cell(ws, row, 6, int(total_mm), font=FONT_TOTAL, fill=FILL_TOTAL, align=ALIGN_RIGHT)

    auto_width(ws)
    ws.freeze_panes = "A4"


def write_mismatch_table(ws, row, mismatches):
    """4. AMOUNT MISMATCHES: matched pairs whose amounts disagree, largest first."""
    cols = list(mismatches.columns)
    n_cols = max(len(cols), 3)
    write_section(ws, row, f"4. AMOUNT MISMATCHES ({len(mismatches):,})", n_cols)
    row += 1
    for ci, h in enumerate(cols, start=1):
        write_cell(ws, row, ci, h, font=FONT_HEADER, fill=FILL_HEADER, align=ALIGN_CENTER)
    row += 1
    numeric = {"Our Amount", "Their Amount", "Difference"}
    for values in mismatches.head(MAX_MISMATCH_ROWS).itertuples(index=False):
        for ci, (col, val) in enumerate(zip(cols, values), start=1):
            if col in numeric:
                cell = write_cell(ws, row, ci, to_num(val), fill=FILL_DIFF if col == "Difference" else FILL_WHITE,
                                  align=ALIGN_RIGHT)
                cell.number_format = "#,##0.00"
            else:
                write_cell(ws, row, ci, "" if val is None else str(val))
        row += 1
    if len(mismatches) > MAX_MISMATCH_ROWS:
        write_cell(ws, row, 1, f"…and {len(mismatches) - MAX_MISMATCH_ROWS:,} more in the Recon CSV",
                   font=Font(italic=True, size=10), border=False)
        row += 1
    return row + 1


# ── Loading one account's results ─────────────────────────────────────────────

def _json_table(t):
    t = t or {}
    return pd.DataFrame(t.get("data") or [], columns=t.get("columns") or [])


def load_json_blocks(path):
    """Summary tables saved by reports.run_account (fast path: no CSV parsing)."""
    try:
        with open(path, encoding="utf-8") as fh:
            p = json.load(fh)
    except (OSError, ValueError):
        return None
    tables = p.get("tables") or {}
    if p.get("format") != 1 or any(k not in tables for k in
                                   ("left_summary", "right_summary", "matrix", "left_unrecon", "right_unrecon")):
        return None
    return {
        "left_summary": _json_table(tables["left_summary"]),
        "right_summary": _json_table(tables["right_summary"]),
        "matrix": _json_table(tables["matrix"]),
        "left_unrecon": _json_table(tables["left_unrecon"]),
        "right_unrecon": _json_table(tables["right_unrecon"]),
        "mismatches": _json_table(tables.get("mismatches")),
        "left_display": p.get("left_label") or "Our side",
        "partner_display": p.get("right_label") or "Their side",
        "left_side": p.get("left") or {},
        "right_side": p.get("right") or {},
        "offset": p.get("date_offset_days"),
        "success_values": p.get("success_values"),
        "rejected": int((p.get("result") or {}).get("rejected") or 0),
    }


def load_csv_blocks(name, recon_f, unrecon_f, account_settings):
    """Fallback for result folders without a _summary.json: parse the CSV blocks."""
    from .config import side_label
    left_display = side_label(account_settings.get("left") or {}, "Our side")
    right_display = side_label(account_settings.get("right") or {}, "")

    register_label(f"{name.upper()} SUMMARY")
    register_label(f"{name.upper()} UNRECON SUMMARY")
    if right_display:
        register_label(f"{right_display.upper()} SUMMARY")
        register_label(f"{right_display.upper()} UNRECON")

    recon_blocks   = parse_blocks(recon_f)
    unrecon_blocks = parse_blocks(unrecon_f)

    cpt_name = detect_cpt_name(recon_blocks, unrecon_blocks, name)
    partner_display = right_display or cpt_name

    def first_found(d, *keys):
        for k in keys:
            v = d.get(k)
            if v is not None:
                return v
        return None

    cnp_summary = first_found(recon_blocks,   LEFT_SUMMARY)
    cpt_summary = first_found(recon_blocks,   f"{partner_display.upper()} SUMMARY", f"{cpt_name.upper()} SUMMARY",
                                              f"{LEFT_SUMMARY}_RIGHT")
    recon_combo = first_found(recon_blocks,   "RECON MATRIX")
    cnp_unrecon = first_found(unrecon_blocks, LEFT_UNRECON)
    cpt_unrecon = first_found(unrecon_blocks, f"{partner_display.upper()} UNRECON", f"{cpt_name.upper()} UNRECON",
                                              f"{LEFT_UNRECON}_RIGHT")

    if any(x is None for x in [cnp_summary, recon_combo, cnp_unrecon]):
        return None

    if cpt_summary is None:
        cpt_summary = pd.DataFrame([
            ["All Transactions", cnp_summary.iloc[-1, 1], cnp_summary.iloc[-1, 2]],
            ["TOTAL",            cnp_summary.iloc[-1, 1], cnp_summary.iloc[-1, 2]],
        ], columns=["Status", "Count", "Amount"])
    if cpt_unrecon is None:
        cpt_unrecon = pd.DataFrame([["No Status", 0, "0.00"]], columns=["Status", "Count", "Amount"])

    return {
        "left_summary": cnp_summary, "right_summary": cpt_summary, "matrix": recon_combo,
        "left_unrecon": cnp_unrecon, "right_unrecon": cpt_unrecon,
        "mismatches": recon_blocks.get("AMOUNT MISMATCHES", pd.DataFrame()),
        "left_display": left_display, "partner_display": partner_display,
        "left_side": account_settings.get("left") or {},
        "right_side": account_settings.get("right") or {},
        "offset": account_settings.get("summary_date_offset_days"),
        "success_values": account_settings.get("summary_success_values"),
        "rejected": 0,
    }


def main(folder=None, progress=None, account_configs=None):
    """Build Reconciliation_Summary.xlsx from the per-account results in `folder`
    (default: current folder). Returns the workbook path, or None if nothing was built."""
    folder = folder or "."
    say = progress or (lambda text: None)

    if account_configs is None:
        try:
            from .config import load_config
            from .settings import config_path
            account_configs = load_config(config_path()).accounts
        except Exception:
            account_configs = []
    from .config import output_prefix
    settings_by_prefix = {output_prefix(a).strip().lower(): a for a in account_configs}

    print("Scanning for recon output files...")
    accounts = discover_accounts(folder)

    if not accounts:
        print("  No *_Recon.csv / *_Unrecon.csv pairs found in current folder.")
        return None

    print(f"  Found {len(accounts)} account(s): {[a['name'] for a in accounts]}")
    print()

    wb = Workbook()
    wb.remove(wb.active)

    processed = 0
    overview_rows = []

    for acc in accounts:
        name = acc["name"]
        print(f"  Processing {name}...")
        say(f"Summary: {name}")

        blocks = load_json_blocks(os.path.join(folder, f"{name}_summary.json"))
        if blocks is None:
            blocks = load_csv_blocks(name, acc["recon_csv"], acc["unrecon_csv"],
                                     settings_by_prefix.get(name.strip().lower(), {}))
        if blocks is None:
            print(f"  ⚠  Could not read the results for {name} — skipping")
            continue
        acc["blocks"] = blocks
        left_display, partner_display = blocks["left_display"], blocks["partner_display"]

        ws = wb.create_sheet(title=name[:31])
        row = 1
        recon_date_str = get_account_date(name, blocks["offset"])
        write_title_row(ws, row, f"{left_display} vs {partner_display}  —  {recon_date_str}", 3)
        row += 1
        if blocks["rejected"]:
            write_cell(ws, row, 1, f"⚠ {blocks['rejected']} malformed row(s) were set aside — see {name}_Rejected.csv",
                       font=Font(bold=True, color="B45309", size=10), border=False)
        row += 1
        row = write_volume_table(ws, row, blocks["left_summary"], blocks["right_summary"], partner_display, left_display)
        row = write_recon_table(ws, row, blocks["matrix"], partner_display)
        row = write_unrecon_table(ws, row, blocks["left_unrecon"], blocks["right_unrecon"], partner_display, left_display)
        if not blocks["mismatches"].empty:
            row = write_mismatch_table(ws, row, blocks["mismatches"])
        auto_width(ws)
        ws.freeze_panes = "A3"
        processed += 1

        # Collect totals for the account-wise Overview sheet
        our_count,   _ = get_total(blocks["left_summary"])
        their_count, _ = get_total(blocks["right_summary"])
        overview_rows.append({
            "account":     name,
            "our_count":   our_count,
            "their_count": their_count,
            "reconciled":  get_matched_count(blocks["matrix"]),
            "mismatches":  len(blocks["mismatches"]),
        })

    if processed == 0:
        print("  No accounts could be processed.")
        return None

    say("Summary: unreconciled details")
    print("  Building unreconciled details sheet...")
    summary_data = build_unreconciled_details(wb, accounts)

    print("  Building unrecon master summary sheet...")
    if summary_data:
        build_unrecon_master_summary(wb, summary_data)

    print("  Building account-wise overview sheet...")
    write_overview_sheet(wb, overview_rows)

    out_path = os.path.join(folder, OUTPUT_FILE)
    say("Summary: saving workbook")
    wb.save(out_path)
    print(f"\nDone! Saved: {out_path}  ({processed} account(s))")
    return out_path

if __name__ == "__main__":
    print("Generating management summary...")
    main()
