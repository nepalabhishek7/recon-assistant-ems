"""Edge-case tests for recon_app.merge_engine.  Run: python -m pytest tests/ -v"""
import csv
import os
import shutil
import sys
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from recon_app import merge_engine as me  # noqa: E402


# ── helpers ─────────────────────────────────────────────────────────────────────
def write_csv(path, rows, encoding="utf-8", delimiter=",", newline=""):
    with open(path, "w", encoding=encoding, newline=newline) as fh:
        csv.writer(fh, delimiter=delimiter).writerows(rows)
    return str(path)


def write_xlsx(path, rows, sheet="Sheet1", extra_sheets=None, hidden=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    for name, data in (extra_sheets or {}).items():
        w = wb.create_sheet(name)
        for r in data:
            w.append(r)
        if name in hidden:
            w.sheet_state = "hidden"
    wb.save(path)
    return str(path)


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        return list(csv.reader(fh))


def run(tmp_path, files, **opts):
    options = me.MergeOptions(**opts)
    sources = me.scan([str(f) for f in files], options)
    out = tmp_path / "out"
    result = me.merge(sources, options, str(out), "Merged")
    return result, sources, options


HDR = ["Ref", "Amount", "Status"]


# ── encodings, delimiters, BOM ──────────────────────────────────────────────────
def test_utf8_bom_does_not_pollute_first_header(tmp_path):
    f = tmp_path / "a.csv"
    f.write_bytes(b"\xef\xbb\xbfRef,Amount\r\n1,10\r\n")
    result, *_ = run(tmp_path, [f])
    assert result.ok and read_csv(result.outputs[0])[0] == ["Ref", "Amount"]


def test_cp1252_accents_kept(tmp_path):
    f = write_csv(tmp_path / "a.csv", [["Name", "Amt"], ["Café Zürich", "5"]], encoding="cp1252")
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].encoding == "cp1252"
    assert read_csv(result.outputs[0])[1][0] == "Café Zürich"


def test_utf16_and_nepali_text(tmp_path):
    f = write_csv(tmp_path / "a.csv", [["Name", "Amt"], ["काठमाडौं", "5"]], encoding="utf-16")
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0])[1][0] == "काठमाडौं"


def test_mixed_encodings_in_one_merge(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]], encoding="utf-8")
    b = write_csv(tmp_path / "b.csv", [HDR, ["é", "2", "ok"]], encoding="cp1252")
    result, *_ = run(tmp_path, [a, b])
    assert [r[0] for r in read_csv(result.outputs[0])[1:]] == ["1", "é"]


@pytest.mark.parametrize("delim", [";", "\t", "|"])
def test_other_delimiters(tmp_path, delim):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"], ["2", "20", "ok"]], delimiter=delim)
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0]) == [HDR, ["1", "10", "ok"], ["2", "20", "ok"]]


# ── text integrity ──────────────────────────────────────────────────────────────
def test_leading_zeros_and_long_refs_survive_csv_and_xlsx(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["0097798123456", "10", "ok"], ["000123", "5", "ok"]])
    b = write_xlsx(tmp_path / "b.xlsx", [HDR, ["00555", 9779812345678, "ok"], [7, 12.5, "ok"]])
    result, *_ = run(tmp_path, [a, b])
    rows = read_csv(result.outputs[0])
    assert [r[0] for r in rows[1:]] == ["0097798123456", "000123", "00555", "7"]
    assert rows[3][1] == "9779812345678" and rows[4][1] == "12.5"


def test_empty_cells_stay_empty_not_nan(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "", "ok"], ["2", "5", ""]])
    result, *_ = run(tmp_path, [f])
    text = Path(result.outputs[0]).read_text(encoding="utf-8-sig").lower()
    assert "nan" not in text and "none" not in text


def test_excel_dates_and_booleans_as_text(tmp_path):
    import datetime as dt
    f = write_xlsx(tmp_path / "a.xlsx", [["When", "Flag"], [dt.datetime(2026, 1, 5, 14, 30, 1), True], [dt.date(2026, 2, 1), False]])
    result, *_ = run(tmp_path, [f])
    rows = read_csv(result.outputs[0])
    assert rows[1] == ["2026-01-05 14:30:01", "TRUE"] and rows[2][1] == "FALSE"


def test_tabs_and_spaces_trimmed(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["\t123 ", " 10", "o\tk"]])
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0])[1] == ["123", "10", "ok"]


def test_multiline_cell_survives(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "line1\nline2"], ["2", "20", "ok"]])
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0])[1][2] == "line1\nline2" and len(read_csv(result.outputs[0])) == 3


# ── header rows ─────────────────────────────────────────────────────────────────
def test_auto_detects_header_below_junk(tmp_path):
    f = write_csv(tmp_path / "a.csv", [["Partner report"], ["Generated 2026-11-01"], [], HDR, ["1", "10", "ok"]])
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].header_row == 4
    assert read_csv(result.outputs[0]) == [HDR, ["1", "10", "ok"]]


def test_junk_with_multiline_quoted_title_counts_records_not_lines(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text('"Title\nspanning\nlines"\n' + ",".join(HDR) + "\n1,10,ok\n", encoding="utf-8")
    result, sources, _ = run(tmp_path, [f], header_row=2)
    assert read_csv(result.outputs[0]) == [HDR, ["1", "10", "ok"]]


def test_different_header_rows_per_file_autodetected_from_first_file(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]])
    b = write_csv(tmp_path / "b.csv", [["junk"], ["more junk"], HDR, ["2", "2", "ok"]])
    result, sources, _ = run(tmp_path, [a, b])
    assert [s.header_row for s in sources] == [1, 3]
    assert len(read_csv(result.outputs[0])) == 3


def test_header_override_far_down(tmp_path):
    rows = [["x"]] * 80 + [HDR, ["1", "10", "ok"]]
    f = write_csv(tmp_path / "a.csv", rows)
    result, *_ = run(tmp_path, [f], overrides={str(f): 81})
    assert read_csv(result.outputs[0]) == [HDR, ["1", "10", "ok"]]


def test_header_row_past_end_is_an_error(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]])
    sources = me.scan([str(f)], me.MergeOptions(header_row=9))
    assert sources[0].level == "error"


# ── row hygiene and accounting ──────────────────────────────────────────────────
def test_blank_and_repeated_header_rows_dropped_and_counted(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"], ["", "", ""], HDR, ["2", "2", "ok"], [" ", "", ""]])
    result, sources, _ = run(tmp_path, [f])
    s = sources[0]
    assert (s.rows_written, s.blank, s.repeated_headers) == (2, 2, 1)
    assert s.rows_read == s.rows_written + s.blank + s.repeated_headers


def test_every_file_row_accounted_across_many_files(tmp_path):
    files = []
    for i in range(4):
        rows = [HDR] + [[str(i * 100 + j), "1", "ok"] for j in range(25)] + [["", "", ""], HDR]
        files.append(write_csv(tmp_path / f"f{i}.csv", rows))
    result, sources, _ = run(tmp_path, files, drop_total_rows=True)
    for s in sources:
        assert s.rows_read == s.rows_written + s.blank + s.repeated_headers + s.total_dropped + s.dup_dropped
    assert result.rows_written == 100 and len(read_csv(result.outputs[0])) == 101
    assert "EVERY INPUT ROW IS ACCOUNTED FOR" in Path(result.report_path).read_text(encoding="utf-8")


def test_total_rows_flagged_then_dropped_on_request(tmp_path):
    f = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"], ["Total", "10", ""]])
    (tmp_path / "k").mkdir()
    keep, *_ = run(tmp_path / "k", [f])
    assert any("look like totals" in w for w in keep.warnings) and keep.rows_written == 2
    (tmp_path / "d").mkdir()
    drop, *_ = run(tmp_path / "d", [f], drop_total_rows=True)
    assert drop.rows_written == 1


def test_exact_duplicate_rows_removed_across_files(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"], ["2", "20", "ok"]])
    b = write_csv(tmp_path / "b.csv", [HDR, ["2", "20", "ok"], ["3", "30", "ok"]])
    result, sources, _ = run(tmp_path, [a, b], drop_duplicate_rows=True)
    assert result.rows_written == 3 and sources[1].dup_dropped == 1


def test_short_rows_are_padded_and_counted(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,Amount,Status\n1,10\n2,20,ok\n", encoding="utf-8")
    result, sources, _ = run(tmp_path, [f])
    assert read_csv(result.outputs[0])[1] == ["1", "10", ""]
    assert sources[0].short_rows == 1 and any("padded" in w for w in result.warnings)


def test_data_right_of_header_near_the_top_gets_its_own_column(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,Amount,Status\n1,10,ok\n2,20,ok,SURPRISE\n", encoding="utf-8")
    result, *_ = run(tmp_path, [f])
    rows = read_csv(result.outputs[0])
    assert rows[0] == ["Ref", "Amount", "Status", "Column D"] and rows[2][3] == "SURPRISE"


def test_data_right_of_header_deep_in_the_file_is_reported_not_silent(tmp_path):
    lines = ["Ref,Amount,Status"] + [f"{i},1,ok" for i in range(200)] + ["x,1,ok,HIDDEN"]
    f = tmp_path / "a.csv"
    f.write_text("\n".join(lines) + "\n", encoding="utf-8")
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].extra_cell_rows == 1
    assert any("could not be placed" in w for w in result.warnings)


def test_trailing_comma_does_not_create_a_column(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,Amount,\n1,10,\n2,20,\n", encoding="utf-8")
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0])[0] == ["Ref", "Amount"]


def test_blank_header_with_data_is_kept_not_lost(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,,Status\n1,secret,ok\n", encoding="utf-8")
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0]) == [["Ref", "Column B", "Status"], ["1", "secret", "ok"]]


# ── column matching ─────────────────────────────────────────────────────────────
def test_columns_matched_by_name_not_position(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref", "Amount", "Status"], ["1", "10", "ok"]])
    b = write_csv(tmp_path / "b.csv", [["Status", "Ref", "Amount"], ["bad", "2", "20"]])
    result, *_ = run(tmp_path, [a, b])
    assert read_csv(result.outputs[0])[2] == ["2", "20", "bad"]


def test_names_match_ignoring_case_spacing_and_underscores(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Txn Amount", "Ref ID"], ["10", "1"]])
    b = write_csv(tmp_path / "b.csv", [["txn_amount", " REF  ID "], ["20", "2"]])
    result, *_ = run(tmp_path, [a, b])
    assert read_csv(result.outputs[0]) == [["Txn Amount", "Ref ID"], ["10", "1"], ["20", "2"]]


def test_invisible_characters_in_header_ignored(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref", "Amount"], ["1", "10"]])
    b = write_csv(tmp_path / "b.csv", [["\u200bRef", "Amount\u00a0"], ["2", "20"]])
    result, *_ = run(tmp_path, [a, b])
    assert len(read_csv(result.outputs[0])[0]) == 2


def test_union_mode_keeps_extra_columns_and_blanks_missing(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref", "Amount"], ["1", "10"]])
    b = write_csv(tmp_path / "b.csv", [["Ref", "Amount", "Remark"], ["2", "20", "late"]])
    result, sources, _ = run(tmp_path, [a, b])
    rows = read_csv(result.outputs[0])
    assert rows == [["Ref", "Amount", "Remark"], ["1", "10", ""], ["2", "20", "late"]]
    assert sources[0].level == "warn" and "Remark" in sources[0].message


def test_first_mode_drops_extras_but_says_so(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref", "Amount"], ["1", "10"]])
    b = write_csv(tmp_path / "b.csv", [["Ref", "Amount", "Remark"], ["2", "20", "late"]])
    result, sources, _ = run(tmp_path, [a, b], column_mode="first")
    assert read_csv(result.outputs[0])[0] == ["Ref", "Amount"]
    assert sources[1].extra == ["Remark"] and "Not in output" in sources[1].message
    assert sources[1].unmapped_cells == 1


def test_unrelated_file_is_refused_not_merged(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"]])
    b = write_csv(tmp_path / "b.csv", [["Name", "City", "Phone"], ["Sita", "KTM", "98"]])
    c = write_csv(tmp_path / "c.csv", [HDR, ["3", "30", "ok"]])
    result, sources, _ = run(tmp_path, [a, b, c])
    assert sources[1].level == "error" and "don't match" in sources[1].message
    assert result.ok and result.rows_written == 2
    assert "NOT MERGED" in Path(result.report_path).read_text(encoding="utf-8")


def test_reference_layout_is_the_majority_even_if_first_file_is_odd(tmp_path):
    odd = write_csv(tmp_path / "a.csv", [["Name", "City"], ["Sita", "KTM"]])
    b = write_csv(tmp_path / "b.csv", [HDR, ["1", "1", "ok"]])
    c = write_csv(tmp_path / "c.csv", [HDR, ["2", "2", "ok"]])
    result, sources, _ = run(tmp_path, [odd, b, c])
    assert read_csv(result.outputs[0])[0] == HDR and sources[0].level == "error"


def test_match_by_position_is_opt_in(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref", "Amount"], ["1", "10"]])
    b = write_csv(tmp_path / "b.csv", [["Id", "Value"], ["2", "20"]])
    off, s_off, _ = run(tmp_path, [a, b])
    assert s_off[1].level == "error"
    (tmp_path / "on").mkdir()
    on, s_on, _ = run(tmp_path / "on", [a, b], match_by_position=True)
    assert read_csv(on.outputs[0])[2] == ["2", "20"] and s_on[1].level == "warn"


def test_duplicate_column_names_inside_a_file_are_both_kept(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,Amount,Amount\n1,10,11\n", encoding="utf-8")
    result, *_ = run(tmp_path, [f])
    assert read_csv(result.outputs[0]) == [["Ref", "Amount", "Amount (2)"], ["1", "10", "11"]]


# ── file discovery and handling ─────────────────────────────────────────────────
def test_natural_order_and_ignored_files(tmp_path):
    for name in ["report10.csv", "report2.csv", "report1.csv", "~$report3.csv", ".hidden.csv", "notes.docx", "Thumbs.db"]:
        (tmp_path / name).write_text("Ref,Amount\n1,1\n", encoding="utf-8")
    names = [os.path.basename(p) for p in me.discover(str(tmp_path))]
    assert names == ["report1.csv", "report2.csv", "report10.csv"]


def test_uppercase_extension_and_subfolders(tmp_path):
    (tmp_path / "sub").mkdir()
    write_csv(tmp_path / "A.CSV", [["Ref"], ["1"]])
    write_csv(tmp_path / "sub" / "b.csv", [["Ref"], ["2"]])
    assert len(me.discover(str(tmp_path))) == 1
    assert len(me.discover(str(tmp_path), recurse=True)) == 2


def test_exclude_previous_output(tmp_path):
    a = write_csv(tmp_path / "a.csv", [["Ref"], ["1"]])
    old = write_csv(tmp_path / "Merged.csv", [["Ref"], ["1"]])
    assert me.discover(str(tmp_path), exclude=(old,)) == [a]


def test_identical_copy_of_a_file_not_merged_twice(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"]])
    shutil.copy(a, tmp_path / "a (1).csv")
    result, sources, _ = run(tmp_path, [a, tmp_path / "a (1).csv"])
    assert result.rows_written == 1 and "Identical copy" in sources[1].message


def test_empty_file_and_header_only_file(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"]])
    (tmp_path / "b.csv").write_bytes(b"")
    c = write_csv(tmp_path / "c.csv", [HDR])
    result, sources, _ = run(tmp_path, [a, tmp_path / "b.csv", c])
    assert sources[1].level == "error" and sources[2].level == "warn"
    assert result.ok and result.rows_written == 1


# ── real format detection ───────────────────────────────────────────────────────
def test_csv_text_saved_with_xls_extension(tmp_path):
    f = tmp_path / "a.xls"
    f.write_text("Ref,Amount\n0012,10\n", encoding="utf-8")
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].kind == "csv" and read_csv(result.outputs[0])[1] == ["0012", "10"]


def test_xlsx_saved_with_csv_extension(tmp_path):
    real = write_xlsx(tmp_path / "x.xlsx", [["Ref", "Amount"], ["0012", 10]])
    f = tmp_path / "a.csv"
    shutil.move(real, f)
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].kind == "xlsx" and read_csv(result.outputs[0])[1] == ["0012", "10"]


def test_html_table_named_xls_keeps_leading_zeros(tmp_path):
    f = tmp_path / "a.xls"
    f.write_text("<html><body><table><tr><th>Ref</th><th>Amount</th></tr>"
                 "<tr><td>00123</td><td>1,000.50</td></tr></table></body></html>", encoding="utf-8")
    result, sources, _ = run(tmp_path, [f])
    assert sources[0].kind == "html" and read_csv(result.outputs[0])[1] == ["00123", "1,000.50"]


def test_real_xls_file(tmp_path):
    xlwt = pytest.importorskip("xlwt")
    wb = xlwt.Workbook()
    ws = wb.add_sheet("S")
    for c, h in enumerate(["Ref", "Amount", "When"]):
        ws.write(0, c, h)
    ws.write(1, 0, "00123")
    ws.write(1, 1, 250.0)
    style = xlwt.easyxf(num_format_str="YYYY-MM-DD HH:MM:SS")
    import datetime as dt
    ws.write(1, 2, dt.datetime(2026, 3, 4, 5, 6, 7), style)
    wb.save(str(tmp_path / "a.xls"))
    result, sources, _ = run(tmp_path, [tmp_path / "a.xls"])
    assert sources[0].kind == "xls"
    assert read_csv(result.outputs[0])[1] == ["00123", "250", "2026-03-04 05:06:07"]


def test_damaged_and_unsupported_files_reported_not_crashing(tmp_path):
    good = write_csv(tmp_path / "good.csv", [HDR, ["1", "10", "ok"]])
    (tmp_path / "bad.xlsx").write_bytes(b"PK\x03\x04 this is not really a zip")
    (tmp_path / "doc.pdf.csv").write_bytes(b"%PDF-1.7 ....")
    with zipfile.ZipFile(tmp_path / "zipped.csv", "w") as z:
        z.writestr("a.txt", "hello")
    sources = me.scan([str(good), str(tmp_path / "bad.xlsx"), str(tmp_path / "doc.pdf.csv"), str(tmp_path / "zipped.csv")], me.MergeOptions())
    assert [s.level for s in sources] == ["ok", "error", "error", "error"]
    assert "PDF" in sources[2].message and "zip" in sources[3].message.lower()


def test_xlsx_with_wrong_dimension_still_reads_every_row(tmp_path):
    src = write_xlsx(tmp_path / "x.xlsx", [HDR] + [[str(i), "1", "ok"] for i in range(50)])
    broken = tmp_path / "broken.xlsx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(broken, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                import re
                data = re.sub(rb'<dimension ref="[^"]*"\s*/>', b'<dimension ref="A1"/>', data)
            zout.writestr(item, data)
    result, *_ = run(tmp_path, [broken])
    assert result.rows_written == 50


# ── sheets ──────────────────────────────────────────────────────────────────────
def test_first_sheet_only_warns_when_workbook_has_more(tmp_path):
    f = write_xlsx(tmp_path / "a.xlsx", [HDR, ["1", "1", "ok"]], extra_sheets={"Feb": [HDR, ["2", "2", "ok"]]})
    result, sources, _ = run(tmp_path, [f])
    assert result.rows_written == 1 and "2 visible sheets" in sources[0].message


def test_all_sheets_merges_visible_matching_sheets_only(tmp_path):
    f = write_xlsx(tmp_path / "a.xlsx", [HDR, ["1", "1", "ok"]],
                   extra_sheets={"Feb": [HDR, ["2", "2", "ok"]], "Summary": [["Total", "x"], ["a", "b"]], "Secret": [HDR, ["9", "9", "no"]]},
                   hidden=("Secret",))
    result, sources, _ = run(tmp_path, [f], sheets="all", add_source_column=True)
    rows = read_csv(result.outputs[0])
    assert rows[0] == HDR + ["Source File", "Source Sheet"]
    assert [r[0] for r in rows[1:]] == ["1", "2"] and rows[2][-1] == "Feb"
    assert any(s.name.endswith("Summary") and s.layout_skip for s in sources)


# ── output safety ───────────────────────────────────────────────────────────────
def test_never_overwrites_an_existing_result(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "10", "ok"]])
    opts = me.MergeOptions()
    out = tmp_path / "out"
    r1 = me.merge(me.scan([a], opts), opts, str(out), "Merged")
    r2 = me.merge(me.scan([a], opts), opts, str(out), "Merged")
    assert r1.outputs[0] != r2.outputs[0] and os.path.exists(r1.outputs[0]) and os.path.exists(r2.outputs[0])


def test_csv_split_into_parts_each_with_header(tmp_path):
    rows = [HDR] + [[str(i), "1", "ok"] for i in range(10)]
    f = write_csv(tmp_path / "a.csv", rows)
    result, *_ = run(tmp_path, [f], max_rows_per_file=4)
    assert len(result.outputs) == 3
    parts = [read_csv(p) for p in result.outputs]
    assert [len(p) - 1 for p in parts] == [4, 4, 2] and all(p[0] == HDR for p in parts)


def test_xlsx_output_splits_and_keeps_text(tmp_path):
    rows = [HDR] + [[f"{i:05d}", "1", "ok"] for i in range(7)]
    f = write_csv(tmp_path / "a.csv", rows)
    result, *_ = run(tmp_path, [f], output_format="xlsx", max_rows_per_file=3)
    assert len(result.outputs) == 3
    wb = openpyxl.load_workbook(result.outputs[0])
    vals = [r[0].value for r in wb.active.iter_rows(min_row=2)]
    assert vals == ["00000", "00001", "00002"]


def test_xlsx_output_survives_illegal_control_characters(tmp_path):
    f = tmp_path / "a.csv"
    f.write_text("Ref,Note\n1,bad\x07char\n", encoding="utf-8")
    result, *_ = run(tmp_path, [f], output_format="xlsx")
    assert result.ok


def test_cancel_leaves_no_output_and_no_temp_files(tmp_path):
    files = [write_csv(tmp_path / f"f{i}.csv", [HDR] + [[str(i * 5000 + j), "1", "ok"] for j in range(5000)]) for i in range(3)]
    opts = me.MergeOptions()
    sources = me.scan(files, opts)
    calls = {"n": 0}

    def cancelled():
        calls["n"] += 1
        return calls["n"] > 4

    out = tmp_path / "out"
    result = me.merge(sources, opts, str(out), "Merged", cancelled=cancelled)
    assert result.cancelled and not result.ok
    assert not list(out.glob("*"))


def test_read_failure_mid_file_aborts_cleanly(tmp_path, monkeypatch):
    a = write_csv(tmp_path / "a.csv", [HDR] + [[str(i), "1", "ok"] for i in range(5000)])
    opts = me.MergeOptions()
    sources = me.scan([a], opts)
    original = me.RowReader._csv

    def exploding(self):
        for i, row in enumerate(original(self)):
            if i == 3000:
                raise OSError("disk went away")
            yield row

    monkeypatch.setattr(me.RowReader, "_csv", exploding)
    out = tmp_path / "out"
    result = me.merge(sources, opts, str(out), "Merged")
    assert not result.ok and "disk went away" in result.error
    assert not list(out.glob("*"))


def test_output_name_is_sanitised(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]])
    opts = me.MergeOptions()
    result = me.merge(me.scan([a], opts), opts, str(tmp_path / "out"), 'bad:name/with*chars?')
    assert result.ok and os.path.basename(result.outputs[0]).startswith("bad_name_with_chars_")


def test_verification_runs_and_reports(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]])
    result, *_ = run(tmp_path, [a])
    assert result.verified is True
    assert "Verified" in Path(result.report_path).read_text(encoding="utf-8")


def test_nothing_usable_gives_a_clear_error(tmp_path):
    (tmp_path / "a.csv").write_bytes(b"")
    result, *_ = run(tmp_path, [tmp_path / "a.csv"])
    assert not result.ok and "no readable files" in result.error


# ── detect_header_row unit tests ────────────────────────────────────────────────
def test_header_detection_prefers_text_row_over_numeric_rows():
    sample = [["Report"], ["From", "To"], ["Ref", "Amount", "Status", "Date"], ["1", "10", "ok", "2026-01-01"]]
    assert me.detect_header_row(sample) == 3


def test_header_detection_single_column_file():
    assert me.detect_header_row([["Ref"], ["1"], ["2"]]) == 1


# ── performance sanity ──────────────────────────────────────────────────────────
def test_throughput_300k_rows(tmp_path):
    files = [write_csv(tmp_path / f"f{k}.csv", [HDR] + [[f"{k * 100_000 + i:012d}", str(i % 997), "Success"] for i in range(100_000)])
             for k in range(3)]
    t = time.perf_counter()
    result, *_ = run(tmp_path, files)
    took = time.perf_counter() - t
    assert result.ok and result.rows_written == 300_000
    assert took < 60, f"too slow: {took:.1f}s"


def test_running_twice_does_not_double_the_counts(tmp_path):
    a = write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"], ["2", "2", "ok"]])
    opts = me.MergeOptions()
    sources = me.scan([a], opts)
    me.merge(sources, opts, str(tmp_path / "o1"), "M")
    me.merge(sources, opts, str(tmp_path / "o2"), "M")
    assert sources[0].rows_read == 2 and sources[0].rows_written == 2


def test_own_report_files_never_picked_up_as_input(tmp_path):
    write_csv(tmp_path / "a.csv", [HDR, ["1", "1", "ok"]])
    (tmp_path / "Merged_report.txt").write_text("FILE MERGE REPORT", encoding="utf-8")
    assert [os.path.basename(p) for p in me.discover(str(tmp_path))] == ["a.csv"]
