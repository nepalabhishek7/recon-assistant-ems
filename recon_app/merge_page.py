"""Merge Files page: combine many Excel / CSV reports into one clean file.

All the work happens in merge_engine (no UI there). This page only collects the
choices, shows what was found in each file, and reports the outcome.
"""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import merge_engine as me
from .settings import save_settings
from .theme import C, Btn, Card, font, label

CHECK, BOX = "☑", "☐"
FORMATS = {"CSV (recommended)": "csv", "Excel (.xlsx)": "xlsx"}


def _open(path):
    from .ui import open_path          # imported late: ui imports this module
    open_path(path)


class MergePage(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self.settings = app.settings
        self.events: queue.Queue = queue.Queue()
        self.sources: list[me.Source] = []
        self.overrides: dict[str, int] = {}
        self.manual: dict[str, bool] = {}          # tick boxes the operator changed by hand
        self.running = False
        self.scanning = False
        self.scan_id = 0
        self.cancel_flag = threading.Event()
        self.worker: threading.Thread | None = None
        self.result: me.MergeResult | None = None

        s = self.settings
        o = s.get("merge_options") or {}
        default_out = Path.home() / "Documents" / "Reconciliation Results" / "Merged"
        self.in_dir = tk.StringVar(value=s.get("merge_input_folder", ""))
        self.out_dir = tk.StringVar(value=s.get("merge_results_folder") or str(default_out))
        self.out_name = tk.StringVar(value=s.get("merge_name") or "Merged")
        self.fmt = tk.StringVar(value="Excel (.xlsx)" if s.get("merge_format") == "xlsx" else "CSV (recommended)")
        self.v_recurse = tk.BooleanVar(value=bool(o.get("recurse", False)))
        self.v_header_mode = tk.StringVar(value="fixed" if o.get("header_row") else "auto")
        self.v_header_row = tk.IntVar(value=int(o.get("header_row") or 1))
        self.v_columns = tk.StringVar(value=o.get("column_mode", "union"))
        self.v_sheets = tk.StringVar(value=o.get("sheets", "first"))
        self.v_rep_headers = tk.BooleanVar(value=bool(o.get("drop_repeated_headers", True)))
        self.v_totals = tk.BooleanVar(value=bool(o.get("drop_total_rows", False)))
        self.v_dups = tk.BooleanVar(value=bool(o.get("drop_duplicate_rows", False)))
        self.v_dup_files = tk.BooleanVar(value=bool(o.get("skip_duplicate_files", True)))
        self.v_source_col = tk.BooleanVar(value=bool(o.get("add_source_column", False)))
        self.v_position = tk.BooleanVar(value=bool(o.get("match_by_position", False)))
        self._style()
        self._build()
        self.after(100, self._poll)
        if self.in_dir.get().strip():
            self.after(300, self.rescan)

    # ── layout ────────────────────────────────────────────────────────────────
    def _style(self):
        st = ttk.Style(self)
        st.configure("Card.TRadiobutton", background=C["card"], font=font(10))
        st.map("Card.TRadiobutton", background=[("active", C["card"])])

    def _build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        head = Card(self, padx=20, pady=13)
        head.grid(row=0, column=0, sticky="ew", padx=24, pady=(18, 10))
        Btn(head, "Home", self.app.show_home, "ghost", padx=12, pady=6).pack(side="left", padx=(0, 12))
        titles = tk.Frame(head, bg=C["card"])
        titles.pack(side="left", fill="x", expand=True)
        label(titles, "Merge Files", 15, True).pack(anchor="w")
        label(titles, "Combine many Excel and CSV reports into one clean file", 9, color=C["muted"]).pack(anchor="w")

        folders = Card(self, padx=18, pady=14)
        folders.grid(row=1, column=0, sticky="ew", padx=24, pady=(0, 10))
        folders.columnconfigure(1, weight=1)
        label(folders, "1   Choose the files", 12, True).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
        label(folders, "Folder with the files").grid(row=1, column=0, sticky="w", padx=(0, 14), pady=4)
        e = ttk.Entry(folders, textvariable=self.in_dir)
        e.grid(row=1, column=1, sticky="ew", pady=4)
        e.bind("<Return>", lambda _e: self.rescan())
        e.bind("<FocusOut>", lambda _e: self._folder_edited())
        Btn(folders, "Browse…", self._browse_in, padx=14, pady=6).grid(row=1, column=2, padx=(8, 0))
        ttk.Checkbutton(folders, text="Include sub-folders", variable=self.v_recurse, style="Bar.TCheckbutton",
                        command=self.rescan).grid(row=1, column=3, padx=(14, 0))
        label(folders, "Save merged file in").grid(row=2, column=0, sticky="w", padx=(0, 14), pady=4)
        ttk.Entry(folders, textvariable=self.out_dir).grid(row=2, column=1, sticky="ew", pady=4)
        Btn(folders, "Browse…", self._browse_out, padx=14, pady=6).grid(row=2, column=2, padx=(8, 0))
        row = tk.Frame(folders, bg=C["card"])
        row.grid(row=3, column=1, sticky="w", pady=(4, 0))
        label(row, "File name").pack(side="left", padx=(0, 8))
        ttk.Entry(row, textvariable=self.out_name, width=26).pack(side="left")
        label(row, "Format").pack(side="left", padx=(16, 8))
        box = ttk.Combobox(row, textvariable=self.fmt, values=list(FORMATS), state="readonly", width=18)
        box.pack(side="left")
        box.bind("<<ComboboxSelected>>", lambda _e: self._save())

        table = Card(self, padx=18, pady=14)
        table.grid(row=2, column=0, sticky="nsew", padx=24, pady=(0, 10))
        table.columnconfigure(0, weight=1)
        table.rowconfigure(2, weight=1)
        top = tk.Frame(table, bg=C["card"])
        top.grid(row=0, column=0, sticky="ew")
        label(top, "2   Check what was found", 12, True).pack(side="left")
        self.count_label = label(top, "", 10, color=C["muted"])
        self.count_label.pack(side="right")
        tools = tk.Frame(table, bg=C["card"])
        tools.grid(row=1, column=0, sticky="ew", pady=(8, 8))
        Btn(tools, "Select all", lambda: self._select(True), "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "Select none", lambda: self._select(False), "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "↻ Check again", self.rescan, "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "Preview / set header row…", self._preview_selected, "ghost", padx=10, pady=5).pack(side="right")

        holder = tk.Frame(table, bg=C["border"], padx=1, pady=1)
        holder.grid(row=2, column=0, sticky="nsew")
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        cols = ("sel", "file", "type", "header", "cols", "size", "status")
        self.tree = ttk.Treeview(holder, columns=cols, show="headings", selectmode="browse")
        for col, text, width, stretch in (("sel", "", 46, False), ("file", "FILE", 230, False), ("type", "TYPE", 120, False),
                                          ("header", "HEADER", 100, False), ("cols", "COLUMNS", 80, False),
                                          ("size", "SIZE", 80, False), ("status", "STATUS", 330, True)):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=width, stretch=stretch, anchor="center" if col == "sel" else "w")
        sb = ttk.Scrollbar(holder, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.tag_configure("odd", background=C["row_alt"])
        for tag, colour in (("ok", C["text"]), ("warn", C["warn"]), ("error", C["err"]), ("off", "#9AA5B8")):
            self.tree.tag_configure(tag, foreground=colour)
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", lambda _e: self._preview_selected())
        self.tree.bind("<space>", self._on_space)
        label(table, "Tick the files to merge. Double-click a file to see its first rows and choose the header row yourself.",
              9, color=C["muted"]).grid(row=3, column=0, sticky="w", pady=(8, 0))

        # options (collapsed by default)
        self.opt_card = Card(self, padx=18, pady=10)
        self.opt_card.grid(row=3, column=0, sticky="ew", padx=24, pady=(0, 10))
        self.opt_card.columnconfigure(0, weight=1)
        bar = tk.Frame(self.opt_card, bg=C["card"])
        bar.grid(row=0, column=0, sticky="ew")
        self.opt_btn = Btn(bar, "Options  ▸", self._toggle_options, "ghost", padx=8, pady=4)
        self.opt_btn.pack(side="left")
        self.opt_hint = label(bar, "Defaults suit most reports: keep every column, remove blank and repeated header rows.", 9, color=C["muted"])
        self.opt_hint.pack(side="left", padx=10)
        self.opt_body = tk.Frame(self.opt_card, bg=C["card"])
        self.opt_body.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self._build_options(self.opt_body)
        self.opt_body.grid_remove()

        # result tiles + run bar
        self.tiles = tk.Frame(self, bg=C["bg"])
        self.tiles.grid(row=4, column=0, sticky="ew", padx=24, pady=(0, 10))
        self.tiles.grid_remove()
        self.tile_labels = {}
        for i, (key, caption) in enumerate((("rows", "Rows merged"), ("files", "Files merged"), ("attn", "Need a look"), ("time", "Time"))):
            self.tiles.columnconfigure(i, weight=1, uniform="t")
            card = Card(self.tiles, padx=16, pady=10)
            card.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))
            big = label(card, "–", 20, True)
            big.pack(anchor="w")
            label(card, caption, 9, color=C["muted"]).pack(anchor="w")
            self.tile_labels[key] = big
        self.notes = label(self.tiles, "", 9, color=C["warn"], justify="left", wraplength=900)
        self.notes.grid(row=1, column=0, columnspan=4, sticky="w", pady=(8, 0))

        run = Card(self, padx=18, pady=14)
        run.grid(row=5, column=0, sticky="ew", padx=24, pady=(0, 18))
        run.columnconfigure(0, weight=1)
        left = tk.Frame(run, bg=C["card"])
        left.grid(row=0, column=0, sticky="ew", padx=(0, 18))
        left.columnconfigure(0, weight=1)
        self.status = label(left, "Choose the folder that contains the files to merge.", 10, color=C["muted"], justify="left", wraplength=650)
        self.status.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(left, mode="determinate", maximum=100)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        buttons = tk.Frame(run, bg=C["card"])
        buttons.grid(row=0, column=1, sticky="e")
        self.open_file_btn = Btn(buttons, "Open file", self._open_file, "secondary")
        self.open_folder_btn = Btn(buttons, "Open folder", self._open_folder, "secondary")
        self.open_report_btn = Btn(buttons, "Open report", self._open_report, "secondary")
        self.cancel_btn = Btn(buttons, "Cancel", self.cancel, "danger")
        self.run_btn = Btn(buttons, "Merge files", self.start, "primary", padx=26, pady=11, size=11)
        self.run_btn.pack(side="right")
        self.run_btn.set_enabled(False)

    def _build_options(self, p):
        p.columnconfigure(0, weight=1, uniform="o")
        p.columnconfigure(1, weight=1, uniform="o")
        left = tk.Frame(p, bg=C["card"])
        left.grid(row=0, column=0, sticky="nw")
        right = tk.Frame(p, bg=C["card"])
        right.grid(row=0, column=1, sticky="nw")

        label(left, "Header row", 10, True).pack(anchor="w")
        ttk.Radiobutton(left, text="Find it automatically in each file", value="auto", variable=self.v_header_mode,
                        style="Card.TRadiobutton", command=self._scan_option).pack(anchor="w", pady=(2, 0))
        fx = tk.Frame(left, bg=C["card"])
        fx.pack(anchor="w")
        ttk.Radiobutton(fx, text="Always row", value="fixed", variable=self.v_header_mode,
                        style="Card.TRadiobutton", command=self._scan_option).pack(side="left")
        sp = ttk.Spinbox(fx, from_=1, to=500, width=5, textvariable=self.v_header_row, command=self._scan_option)
        sp.pack(side="left", padx=6)
        sp.bind("<Return>", lambda _e: self._scan_option())
        sp.bind("<FocusOut>", lambda _e: self._scan_option())

        label(left, "Columns", 10, True).pack(anchor="w", pady=(12, 0))
        ttk.Radiobutton(left, text="Keep every column from every file", value="union", variable=self.v_columns,
                        style="Card.TRadiobutton", command=self._plan_option).pack(anchor="w", pady=(2, 0))
        ttk.Radiobutton(left, text="Only the columns of the main layout", value="first", variable=self.v_columns,
                        style="Card.TRadiobutton", command=self._plan_option).pack(anchor="w")

        label(left, "Excel workbooks", 10, True).pack(anchor="w", pady=(12, 0))
        ttk.Radiobutton(left, text="First sheet only", value="first", variable=self.v_sheets,
                        style="Card.TRadiobutton", command=self._scan_option).pack(anchor="w", pady=(2, 0))
        ttk.Radiobutton(left, text="Every visible sheet with the same columns", value="all", variable=self.v_sheets,
                        style="Card.TRadiobutton", command=self._scan_option).pack(anchor="w")

        label(right, "Clean-up", 10, True).pack(anchor="w")
        for text, var, cmd in (
            ("Remove repeated header rows inside a file", self.v_rep_headers, self._save),
            ("Remove rows that only say “Total”", self.v_totals, self._save),
            ("Remove exact duplicate rows (uses more memory)", self.v_dups, self._save),
            ("Skip a file that is an identical copy of another", self.v_dup_files, self._scan_option),
            ("Add a “Source File” column", self.v_source_col, self._save),
            ("If column names differ, match files by position", self.v_position, self._plan_option),
        ):
            ttk.Checkbutton(right, text=text, variable=var, style="Bar.TCheckbutton", command=cmd).pack(anchor="w", pady=2)

    def _toggle_options(self):
        if self.opt_body.winfo_ismapped():
            self.opt_body.grid_remove()
            self.opt_btn.configure(text="Options  ▸")
            self.opt_hint.pack(side="left", padx=10)
        else:
            self.opt_body.grid()
            self.opt_btn.configure(text="Options  ▾")
            self.opt_hint.pack_forget()

    # ── settings ──────────────────────────────────────────────────────────────
    def _merge_options(self) -> me.MergeOptions:
        try:
            hdr = max(int(self.v_header_row.get()), 1)
        except (tk.TclError, ValueError):
            hdr = 1
        return me.MergeOptions(
            header_row=hdr if self.v_header_mode.get() == "fixed" else None,
            overrides=dict(self.overrides),
            column_mode=self.v_columns.get(),
            sheets=self.v_sheets.get(),
            recurse=bool(self.v_recurse.get()),
            drop_repeated_headers=bool(self.v_rep_headers.get()),
            drop_total_rows=bool(self.v_totals.get()),
            drop_duplicate_rows=bool(self.v_dups.get()),
            skip_duplicate_files=bool(self.v_dup_files.get()),
            add_source_column=bool(self.v_source_col.get()),
            match_by_position=bool(self.v_position.get()),
            output_format=FORMATS.get(self.fmt.get(), "csv"),
        )

    def _save(self):
        o = self._merge_options()
        self.settings.update({
            "merge_input_folder": self.in_dir.get().strip(),
            "merge_results_folder": self.out_dir.get().strip(),
            "merge_name": self.out_name.get().strip() or "Merged",
            "merge_format": o.output_format,
            "merge_options": {k: getattr(o, k) for k in (
                "header_row", "column_mode", "sheets", "recurse", "drop_repeated_headers", "drop_total_rows",
                "drop_duplicate_rows", "skip_duplicate_files", "add_source_column", "match_by_position")},
        })
        save_settings(self.settings)

    def _scan_option(self):
        self._save()
        self.rescan()

    def _plan_option(self):
        self._save()
        if self.sources:
            me.plan_columns(self.sources, self._merge_options())
            self._refresh()

    # ── folders ───────────────────────────────────────────────────────────────
    def _browse_in(self):
        path = filedialog.askdirectory(parent=self, title="Folder with the files to merge", initialdir=self.in_dir.get() or None)
        if path:
            self.in_dir.set(path)
            self.overrides.clear()
            self.manual.clear()
            self.rescan()

    def _browse_out(self):
        path = filedialog.askdirectory(parent=self, title="Where to save the merged file", initialdir=self.out_dir.get() or None)
        if path:
            self.out_dir.set(path)
            self._save()

    def _folder_edited(self):
        if self.in_dir.get().strip() != self.settings.get("merge_input_folder", ""):
            self.overrides.clear()
            self.manual.clear()
            self.rescan()

    # ── scanning ──────────────────────────────────────────────────────────────
    def _exclude(self, folder):
        """Never read our own earlier results if they were saved next to the source files."""
        out = self.out_dir.get().strip()
        if not out or not os.path.isdir(out):
            return ()
        try:
            same = os.path.samefile(out, folder)
        except OSError:
            same = False
        if not same and not (self.v_recurse.get() and os.path.abspath(out).startswith(os.path.abspath(folder))):
            return ()
        base = (self.out_name.get().strip() or "Merged").lower()
        return tuple(str(Path(out) / n) for n in os.listdir(out) if n.lower().startswith(base))

    def rescan(self):
        if self.running:
            return
        folder = self.in_dir.get().strip()
        self._save()
        self.scan_id += 1
        sid = self.scan_id
        if not folder or not os.path.isdir(folder):
            self.scanning = False
            self.sources = []
            self._refresh()
            self._set_status("Choose the folder that contains the files to merge." if not folder
                             else "That folder was not found.", error=bool(folder))
            return
        self.scanning = True
        self.run_btn.set_enabled(False)
        self.progress.configure(value=0)
        self._set_status("Checking the files…")
        opts = self._merge_options()
        keep = dict(self.manual)
        threading.Thread(target=self._scan_worker, args=(sid, folder, opts, keep, self._exclude(folder)), daemon=True).start()

    def _scan_worker(self, sid, folder, opts, keep, exclude):
        try:
            paths = me.discover(folder, opts.recurse, exclude)
            if not paths:
                self.events.put(("scanned", sid, [], keep))
                return

            def prog(frac, text, _rows):
                self.events.put(("scanprog", sid, frac, text))

            sources = me.scan(paths, opts, progress=prog, cancelled=lambda: sid != self.scan_id)
            self.events.put(("scanned", sid, sources, keep))
        except me.Cancelled:
            pass
        except Exception as exc:                       # noqa: BLE001
            self.events.put(("scanfail", sid, f"{type(exc).__name__}: {exc}"))

    # ── table ─────────────────────────────────────────────────────────────────
    def _refresh(self):
        self.tree.delete(*self.tree.get_children())
        ready = problems = 0
        for i, s in enumerate(self.sources):
            if not s.include or s.layout_skip:
                state, icon, tag = "off", "–", "off"
            elif s.level == "error":
                state, icon, tag = "error", "✖", "error"
            elif s.level == "warn":
                state, icon, tag = "warn", "⚠", "warn"
            else:
                state, icon, tag = "ok", "✔", "ok"
            usable = s.usable and bool(s.colmap)
            ready += 1 if usable else 0
            problems += 1 if (s.include and s.level == "error") else 0
            text = s.message or ("Ready" if state == "ok" else "Skipped")
            if state == "off" and not s.message:
                text = "Not selected"
            kind = {"csv": f"CSV · {s.encoding}" if s.encoding else "CSV", "xlsx": "Excel", "xls": "Excel (old)", "html": "Web-table .xls"}.get(s.kind, "?")
            header = f"Row {s.header_row}" + (" · auto" if s.header_auto else "") if s.specs else "–"
            tags = (tag, "odd") if i % 2 else (tag,)
            self.tree.insert("", "end", iid=str(i), tags=tags, values=(
                CHECK if (s.include and not s.layout_skip) else BOX, s.name, kind, header,
                len(s.specs) if s.specs else "–", me.human_size(s.size), f"{icon}  {text}"))
        total = len(self.sources)
        self.count_label.configure(text=(f"{total} file{'s' if total != 1 else ''}  ·  {ready} will be merged"
                                         + (f"  ·  {problems} need attention" if problems else "")) if total else "")
        self.run_btn.set_enabled(bool(ready) and not self.running and not self.scanning)

    def _row_source(self, iid):
        try:
            return self.sources[int(iid)]
        except (ValueError, IndexError):
            return None

    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell" or self.tree.identify_column(event.x) != "#1":
            return
        src = self._row_source(self.tree.identify_row(event.y))
        if src and not self.running:
            self._toggle(src)
        return "break"

    def _on_space(self, _event):
        sel = self.tree.selection()
        src = self._row_source(sel[0]) if sel else None
        if src and not self.running:
            self._toggle(src)
        return "break"

    def _toggle(self, src):
        src.include = not src.include
        self.manual[src.key] = src.include
        me.plan_columns(self.sources, self._merge_options())
        self._refresh()

    def _select(self, flag):
        if self.running:
            return
        for s in self.sources:
            s.include = flag
            self.manual[s.key] = flag
        me.plan_columns(self.sources, self._merge_options())
        self._refresh()

    # ── preview / header row ──────────────────────────────────────────────────
    def _preview_selected(self):
        sel = self.tree.selection()
        src = self._row_source(sel[0]) if sel else None
        if not src:
            messagebox.showinfo("Choose a file", "Click a file in the list first.", parent=self)
            return
        if not src.sample:
            messagebox.showinfo("Nothing to preview", src.message or "This file could not be read.", parent=self)
            return
        self._preview(src)

    def _preview(self, src):
        win = tk.Toplevel(self)
        win.title(f"Preview: {src.name}")
        win.configure(bg=C["bg"])
        win.transient(self.winfo_toplevel())
        win.geometry("940x520")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(1, weight=1)
        label(win, "Pick the row that holds the column names, then press “Use this row as the header”.",
              10, color=C["muted"]).grid(row=0, column=0, sticky="w", padx=18, pady=(14, 8))
        width = min(max((len(r) for r in src.sample), default=1), 14)
        holder = tk.Frame(win, bg=C["border"], padx=1, pady=1)
        holder.grid(row=1, column=0, sticky="nsew", padx=18)
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        cols = ["row"] + [f"c{i}" for i in range(width)]
        tree = ttk.Treeview(holder, columns=cols, show="headings", selectmode="browse")
        tree.heading("row", text="ROW")
        tree.column("row", width=52, stretch=False, anchor="center")
        for i in range(width):
            tree.heading(f"c{i}", text=me.letters(i), anchor="w")
            tree.column(f"c{i}", width=110, stretch=False, anchor="w")
        xs = ttk.Scrollbar(holder, orient="horizontal", command=tree.xview)
        ys = ttk.Scrollbar(holder, orient="vertical", command=tree.yview)
        tree.configure(xscrollcommand=xs.set, yscrollcommand=ys.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        tree.tag_configure("hdr", background=C["primary_soft"], foreground=C["primary"])
        for n, r in enumerate(src.sample[:60], 1):
            vals = [n] + [(str(c)[:40]) for c in r[:width]] + [""] * (width - len(r[:width]))
            tree.insert("", "end", iid=str(n), values=vals, tags=("hdr",) if n == src.header_row else ())
        if 1 <= src.header_row <= len(src.sample):
            tree.selection_set(str(src.header_row))
            tree.see(str(src.header_row))
        bar = tk.Frame(win, bg=C["bg"])
        bar.grid(row=2, column=0, sticky="ew", padx=18, pady=14)

        def use():
            sel = tree.selection()
            if not sel:
                return
            self.overrides[src.key] = int(sel[0])
            win.destroy()
            self._rescan_one(src)

        def auto():
            self.overrides.pop(src.key, None)
            win.destroy()
            self._rescan_one(src)

        Btn(bar, "Use this row as the header", use, "primary", padx=16, pady=8).pack(side="left")
        Btn(bar, "Detect automatically", auto, "secondary", padx=14, pady=8).pack(side="left", padx=8)
        Btn(bar, "Close", win.destroy, "ghost", padx=14, pady=8).pack(side="right")
        label(bar, f"Highlighted = current header (row {src.header_row}). Showing the first {min(len(src.sample), 60)} rows.",
              9, color=C["muted"]).pack(side="right", padx=12)

    def _rescan_one(self, src):
        opts = self._merge_options()
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            fresh = me.scan([src.path], opts)
        except Exception as exc:                       # noqa: BLE001
            messagebox.showerror("Could not check the file", str(exc), parent=self)
            return
        finally:
            self.configure(cursor="")
        old = {s.key: s.include for s in self.sources if s.path == src.path}
        for s in fresh:
            s.include = old.get(s.key, True)
        idx = [i for i, s in enumerate(self.sources) if s.path == src.path]
        if idx:
            self.sources[idx[0]:idx[-1] + 1] = fresh
        me.plan_columns(self.sources, opts)
        self._refresh()

    # ── running ───────────────────────────────────────────────────────────────
    def start(self):
        if self.running or self.scanning:
            return
        opts = self._merge_options()
        plan = me.plan_columns(self.sources, opts)
        bad = [s for s in self.sources if s.include and s.level == "error"]
        if not plan.active:
            messagebox.showerror("Nothing to merge", "None of the ticked files can be merged. Check the status column for each file.", parent=self)
            return
        if bad:
            lines = "\n".join(f"•  {s.name}: {s.message}" for s in bad[:8]) + (f"\n…and {len(bad) - 8} more" if len(bad) > 8 else "")
            if not messagebox.askyesno("Some files can’t be merged",
                                       f"{len(bad)} file(s) will be left out:\n\n{lines}\n\nMerge the other {len(plan.active)} now?", parent=self):
                return
        out = self.out_dir.get().strip()
        if not out:
            messagebox.showerror("Choose a results folder", "Choose where the merged file should be saved.", parent=self)
            return
        self._save()
        name = self.out_name.get().strip() or "Merged"
        self.running = True
        self.result = None
        self.cancel_flag.clear()
        self.tiles.grid_remove()
        for b in (self.open_file_btn, self.open_folder_btn, self.open_report_btn, self.run_btn):
            b.pack_forget()
        self.cancel_btn.set_enabled(True)
        self.cancel_btn.pack(side="right")
        self.progress.configure(value=0)
        self._set_status("Starting…")
        self.worker = threading.Thread(target=self._work, args=(list(self.sources), opts, out, name), daemon=True)
        self.worker.start()

    def _work(self, sources, opts, out, name):
        def prog(frac, text, rows):
            self.events.put(("prog", frac, text, rows))
        result = me.merge(sources, opts, out, name, progress=prog, cancelled=self.cancel_flag.is_set)
        self.events.put(("done", result))

    def cancel(self):
        if self.running and not self.cancel_flag.is_set():
            self.cancel_flag.set()
            self.cancel_btn.set_enabled(False)
            self._set_status("Cancelling… nothing will be saved.")

    # ── events ────────────────────────────────────────────────────────────────
    def _poll(self):
        while True:
            try:
                ev = self.events.get_nowait()
            except queue.Empty:
                break
            try:
                getattr(self, "_ev_" + ev[0])(*ev[1:])
            except Exception:                          # noqa: BLE001 - one bad event must not stop the screen updating
                import traceback
                traceback.print_exc()
        self.after(100, self._poll)

    def _ev_scanprog(self, sid, frac, text):
        if sid == self.scan_id:
            self._set_status(text)
            self.progress.configure(value=frac * 100)

    def _ev_scanned(self, sid, sources, keep):
        if sid != self.scan_id:
            return
        self.scanning = False
        for s in sources:
            if s.key in keep:
                s.include = keep[s.key]
        self.sources = sources
        me.plan_columns(self.sources, self._merge_options())
        self.progress.configure(value=0)
        self._refresh()
        if not sources:
            self._set_status("No Excel or CSV files were found in that folder.", error=True)
            return
        errors = sum(1 for s in sources if s.include and s.level == "error")
        ready = sum(1 for s in sources if s.usable and s.colmap)
        if ready:
            self._set_status(f"{ready} file{'s' if ready != 1 else ''} ready to merge."
                             + (f"  {errors} can’t be merged, see the status column." if errors else "  Press “Merge files”."))
        else:
            self._set_status("None of these files can be merged yet. Check the status column.", error=True)

    def _ev_scanfail(self, sid, text):
        if sid == self.scan_id:
            self.scanning = False
            self._set_status(f"Could not check the folder: {text}", error=True)

    def _ev_prog(self, frac, text, rows):
        self.progress.configure(value=max(0, min(frac, 1)) * 100)
        self._set_status(f"{text}  ·  {rows:,} rows saved")

    def _ev_done(self, r: me.MergeResult):
        self.running = False
        self.result = r
        self.cancel_btn.pack_forget()
        self.run_btn.pack(side="right")
        self._refresh()
        if r.cancelled:
            self.progress.configure(value=0)
            self._set_status("Cancelled. Nothing was saved.")
            return
        if not r.ok:
            self.progress.configure(value=0)
            self._set_status("The merge did not finish. No file was saved.", error=True)
            messagebox.showerror("Merge failed", r.error or "Unknown problem.", parent=self)
            return
        self.progress.configure(value=100)
        merged = [s for s in r.sources if s.usable and s.colmap]
        left_out = [s for s in r.sources if not (s.usable and s.colmap)]
        errors = [s for s in left_out if s.include and s.level == "error"]
        self.tile_labels["rows"].configure(text=f"{r.rows_written:,}")
        self.tile_labels["files"].configure(text=str(len(merged)))
        attn = len(errors) + len(r.warnings)
        self.tile_labels["attn"].configure(text=str(attn), fg=C["warn"] if attn else C["ok"])
        self.tile_labels["time"].configure(text=f"{r.seconds:.0f}s" if r.seconds >= 10 else f"{r.seconds:.1f}s")
        lines = [f"•  {s.name} was left out: {s.message}" for s in errors[:4]] + [f"•  {w}" for w in r.warnings[:5]]
        more = attn - len(lines)
        if more > 0:
            lines.append(f"…and {more} more, see the report.")
        self.notes.configure(text="\n".join(lines))
        self.tiles.grid()
        where = r.outputs[0] if len(r.outputs) == 1 else f"{len(r.outputs)} files in {os.path.dirname(r.outputs[0])}"
        self._set_status(f"Done. {r.rows_written:,} rows saved to {where}" + ("  ·  verified" if r.verified else ""))
        if r.report_path:
            self.open_report_btn.pack(side="right", padx=(0, 10))
        self.open_folder_btn.pack(side="right", padx=(0, 10))
        self.open_file_btn.pack(side="right", padx=(0, 10))

    # ── helpers ───────────────────────────────────────────────────────────────
    def _set_status(self, text, error=False):
        self.status.configure(text=text, fg=C["err"] if error else C["muted"])

    def _open_file(self):
        if self.result and self.result.outputs:
            _open(self.result.outputs[0])

    def _open_folder(self):
        if self.result and self.result.outputs:
            _open(os.path.dirname(self.result.outputs[0]))

    def _open_report(self):
        if self.result and self.result.report_path:
            _open(self.result.report_path)
