"""Reconciliation Assistant: modern desktop interface."""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
import traceback
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import precheck
from .config import account_name, load_config, side_label
from .config_editor import AccountsPage
from .ems_page import ExceptionsPage, ledger_folder
from .engine import default_workers, run_batch
from .merge_page import MergePage
from .settings import config_path, load_settings, save_settings, user_dir
from .summary import main as build_summary
from .theme import C, Btn, Card, Segmented, apply_theme, enable_dpi_awareness, font, label, ui_scale

SUPPORTED = (".csv", ".xlsx", ".xls")
# how far through an account each stage is (for a smooth progress bar)
STAGE_FRACTION = {"Reading": 0.15, "Matching": 0.65, "Writing": 0.85}
CHECK, BOX = "☑", "☐"


class Row:
    """State of one account in the run list."""

    def __init__(self, account: dict, checked: bool):
        self.account = account
        self.checked = checked
        self.left = self.right = ""
        self.custom = False
        self.check = precheck.AccountCheck(precheck.WARN, "Choose a reports folder")
        self.state = "idle"        # idle | queued | running | done | failed | cancelled
        self.text = ""
        self.fraction = 0.0
        self.result: dict | None = None   # run_account() result after a run

    @property
    def needs_attention(self) -> bool:
        r = self.result or {}
        return bool(r.get("left_unmatched") or r.get("right_unmatched") or r.get("amount_mismatches") or r.get("rejected"))


class FilesDialog(tk.Toplevel):
    """Pick the two report files for one account by hand."""

    def __init__(self, parent, row: Row):
        super().__init__(parent)
        self.title(f"Choose reports: {account_name(row.account)}")
        self.configure(bg=C["card"])
        self.transient(parent.winfo_toplevel())
        self.resizable(False, False)
        self.result = None
        body = tk.Frame(self, bg=C["card"], padx=22, pady=18)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        self.vars = {"left": tk.StringVar(value=row.left), "right": tk.StringVar(value=row.right)}
        for i, (key, fallback) in enumerate((("left", "Our side"), ("right", "Their side"))):
            label(body, f"{side_label(row.account[key], fallback)} report", 10, True).grid(row=i * 2, column=0, sticky="w", pady=(0 if i == 0 else 12, 4))
            ttk.Entry(body, textvariable=self.vars[key], width=64).grid(row=i * 2 + 1, column=0, sticky="ew", padx=(0, 8))
            Btn(body, "Browse…", lambda k=key: self._browse(k), padx=12, pady=6).grid(row=i * 2 + 1, column=1)
        bar = tk.Frame(body, bg=C["card"])
        bar.grid(row=4, column=0, columnspan=2, sticky="e", pady=(18, 0))
        Btn(bar, "Use folder files", self._reset, "ghost").pack(side="left")
        Btn(bar, "Cancel", self.destroy).pack(side="left", padx=8)
        Btn(bar, "Use these files", self._ok, "primary").pack(side="left")
        self.update_idletasks()
        x = parent.winfo_toplevel().winfo_rootx() + 80
        y = parent.winfo_toplevel().winfo_rooty() + 120
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.wait_window(self)

    def _browse(self, key):
        chosen = filedialog.askopenfilename(parent=self, title="Choose a report file",
                                            filetypes=[("Reports", "*.csv *.xlsx *.xls"), ("All files", "*.*")])
        if chosen:
            self.vars[key].set(chosen)

    def _reset(self):
        self.result = "reset"
        self.destroy()

    def _ok(self):
        left, right = self.vars["left"].get().strip(), self.vars["right"].get().strip()
        if not left or not right:
            messagebox.showwarning("Two files needed", "Choose both report files.", parent=self)
            return
        self.result = (left, right)
        self.destroy()


class RunPage(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self.settings = app.settings
        self.rows: dict[str, Row] = {}
        self.events: queue.Queue = queue.Queue()
        self.running = False
        self.cancel_flag = threading.Event()
        self.worker: threading.Thread | None = None
        self.scan_id = 0
        self.last_output = ""
        self.last_summary = ""
        self.last_exception_report = ""
        self.reports_dir = tk.StringVar(value=self.settings.get("reports_folder", ""))
        default_results = Path.home() / "Documents" / "Reconciliation Results"
        self.results_dir = tk.StringVar(value=self.settings.get("results_folder") or str(default_results))
        self.parallel = tk.BooleanVar(value=bool(self.settings.get("parallel", True)))
        self._build()
        self.reload_accounts()
        self.after(100, self._poll)

    # ── layout ────────────────────────────────────────────────────────────────
    def _build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        folders = Card(self, padx=18, pady=14)
        folders.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 12))
        folders.columnconfigure(1, weight=1)
        label(folders, "1   Where are your files?", 12, True).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        label(folders, "Reports folder").grid(row=1, column=0, sticky="w", padx=(0, 14), pady=4)
        e1 = ttk.Entry(folders, textvariable=self.reports_dir)
        e1.grid(row=1, column=1, sticky="ew", pady=4)
        e1.bind("<Return>", lambda e: self._folder_changed())
        e1.bind("<FocusOut>", lambda e: self._folder_changed())
        Btn(folders, "Browse…", self._browse_reports, padx=14, pady=6).grid(row=1, column=2, padx=(8, 0))
        label(folders, "The folder that contains one sub-folder per account (Account A, Account B…)", 9, color=C["muted"]).grid(row=2, column=1, sticky="w")
        label(folders, "Save results to").grid(row=3, column=0, sticky="w", padx=(0, 14), pady=(10, 4))
        ttk.Entry(folders, textvariable=self.results_dir).grid(row=3, column=1, sticky="ew", pady=(10, 4))
        Btn(folders, "Browse…", self._browse_results, padx=14, pady=6).grid(row=3, column=2, padx=(8, 0), pady=(10, 0))

        accounts = Card(self, padx=18, pady=14)
        accounts.grid(row=1, column=0, sticky="nsew", padx=24, pady=(0, 12))
        accounts.columnconfigure(0, weight=1)
        accounts.rowconfigure(2, weight=1)
        head = tk.Frame(accounts, bg=C["card"])
        head.grid(row=0, column=0, sticky="ew")
        label(head, "2   Choose what to run", 12, True).pack(side="left")
        self.summary_label = label(head, "", 10, color=C["muted"])
        self.summary_label.pack(side="right")
        tools = tk.Frame(accounts, bg=C["card"])
        tools.grid(row=1, column=0, sticky="ew", pady=(8, 8))
        Btn(tools, "Select all", lambda: self._select_all(True), "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "Select none", lambda: self._select_all(False), "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "Select ready only", self._select_ready, "ghost", padx=10, pady=5).pack(side="left")
        Btn(tools, "↻ Check again", self.rescan, "ghost", padx=10, pady=5).pack(side="left")
        self.choose_btn = Btn(tools, "Choose files for selected…", self._choose_files, "ghost", padx=10, pady=5)
        self.choose_btn.pack(side="right")

        holder = tk.Frame(accounts, bg=C["border"], padx=1, pady=1)
        holder.grid(row=2, column=0, sticky="nsew")
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        cols = ("sel", "account", "left", "right", "status")
        self.tree = ttk.Treeview(holder, columns=cols, show="headings", selectmode="browse")
        for col, text, width, stretch in (("sel", "", 46, False), ("account", "ACCOUNT", 150, False),
                                          ("left", "OUR REPORT", 170, False), ("right", "THEIR REPORT", 170, False),
                                          ("status", "STATUS", 380, True)):
            self.tree.heading(col, text=text, anchor="w")
            self.tree.column(col, width=width, stretch=stretch, anchor="center" if col == "sel" else "w")
        sb = ttk.Scrollbar(holder, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.tag_configure("odd", background=C["row_alt"])
        for tag, colour in (("ok", C["text"]), ("warn", C["warn"]), ("error", C["err"]), ("running", C["primary"]),
                            ("done", C["ok"]), ("attention", C["warn"]), ("off", "#9AA5B8"), ("cancelled", C["muted"])):
            self.tree.tag_configure(tag, foreground=colour)
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", self._on_double)
        self.tree.bind("<space>", self._on_space)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Button-2>", self._on_right_click)   # macOS
        label(accounts, "Tick the accounts to run. Double-click an account to pick its two report files by hand; "
                        "right-click it after a run to open its results.", 9, color=C["muted"]).grid(row=3, column=0, sticky="w", pady=(8, 0))
        # Results of the last run (hidden until there is one)
        self.results_strip = tk.Frame(accounts, bg=C["card"])
        self.results_strip.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        self.results_strip.grid_remove()

        bar = Card(self, padx=18, pady=14)
        bar.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 18))
        bar.columnconfigure(0, weight=1)
        left = tk.Frame(bar, bg=C["card"])
        left.grid(row=0, column=0, sticky="ew", padx=(0, 18))
        left.columnconfigure(0, weight=1)
        self.status = label(left, "Choose your reports folder to begin.", 10, color=C["muted"], justify="left")
        self.status.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(left, mode="determinate", maximum=100)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        ttk.Checkbutton(left, text="Run several accounts at the same time (faster)", variable=self.parallel,
                        style="Bar.TCheckbutton", command=self._save_settings).grid(row=2, column=0, sticky="w", pady=(8, 0))
        label(left, "Ctrl+Enter  run   ·   F5  check again   ·   Esc  cancel   ·   Ctrl+O  choose reports folder",
              8, color=C["muted"]).grid(row=3, column=0, sticky="w", pady=(6, 0))
        buttons = tk.Frame(bar, bg=C["card"])
        buttons.grid(row=0, column=1, sticky="e")
        self.open_summary_btn = Btn(buttons, "Open summary", self._open_summary, "secondary")
        self.open_exceptions_btn = Btn(buttons, "Review exceptions", self._open_exceptions, "secondary")
        self.open_folder_btn = Btn(buttons, "Open results folder", self._open_results, "secondary")
        self.cancel_btn = Btn(buttons, "Cancel", self.cancel, "danger")
        self.run_btn = Btn(buttons, "Run reconciliation", self.start, "primary", padx=26, pady=11, size=11)
        self.run_btn.pack(side="right")

    # ── settings helpers ────────────────────────────────────────────────────────
    def _save_settings(self):
        self.settings.update({
            "reports_folder": self.reports_dir.get().strip(),
            "results_folder": self.results_dir.get().strip(),
            "parallel": bool(self.parallel.get()),
            "unchecked_accounts": [account_name(r.account) for r in self.rows.values() if not r.checked],
        })
        save_settings(self.settings)

    def _browse_reports(self):
        chosen = filedialog.askdirectory(title="Choose the folder that contains the account folders",
                                         initialdir=self.reports_dir.get() or str(Path.home()))
        if chosen:
            self.reports_dir.set(chosen)
            self._folder_changed()

    def _browse_results(self):
        chosen = filedialog.askdirectory(title="Choose where results should be saved",
                                         initialdir=self.results_dir.get() or str(Path.home()))
        if chosen:
            self.results_dir.set(chosen)
            self._save_settings()

    def _folder_changed(self):
        value = self.reports_dir.get().strip()
        if value != getattr(self, "_last_folder", None):
            self._last_folder = value
            self._save_settings()
            self.rescan()

    # ── list building ────────────────────────────────────────────────────────────
    def reload_accounts(self):
        """Load accounts from the user's settings file (called at start and after saving on the Accounts page)."""
        self.tree.delete(*self.tree.get_children())
        self.rows.clear()
        try:
            accounts = load_config(str(config_path())).accounts
        except ValueError as exc:
            accounts = []
            self._set_status("The accounts settings have a problem. Open the Accounts page to fix it.\n" + str(exc).split("\n")[0], error=True)
        off = set(self.settings.get("unchecked_accounts") or [])
        for i, account in enumerate(accounts):
            row = Row(account, account_name(account) not in off)
            self.rows[str(i)] = row
            self.tree.insert("", "end", iid=str(i), values=("", "", "", "", ""))
        self._last_folder = self.reports_dir.get().strip()
        self.rescan()

    def rescan(self):
        """Find each account's files, run instant checks now and the column check in the background."""
        if self.running:
            return
        self.scan_id += 1
        root = self.reports_dir.get().strip()
        pending = []
        for iid, row in self.rows.items():
            if row.custom:
                row.check = precheck.quick_check(row.account, row.left, row.right)
            elif root and os.path.isdir(root):
                row.left, row.right = precheck.find_files(row.account, root)
                row.check = precheck.quick_check(row.account, row.left, row.right)
            else:
                row.left = row.right = ""
                row.check = precheck.AccountCheck(precheck.WARN, "Choose your reports folder first")
            row.state, row.text = "idle", ""
            if row.check.level == precheck.OK:
                row.check.message = "Checking columns…"
                pending.append(iid)
            self._paint(iid)
        self._update_summary()
        self._refresh_status()
        if pending:
            threading.Thread(target=self._column_scan, args=(self.scan_id, pending), daemon=True).start()

    def _column_scan(self, scan_id, iids):
        for iid in iids:
            row = self.rows.get(iid)
            if row is None or scan_id != self.scan_id:
                return
            try:
                result = precheck.full_check(row.account, row.left, row.right)
            except Exception as exc:  # never let the checker break the app
                result = precheck.AccountCheck(precheck.WARN, f"Could not check columns ({type(exc).__name__})")
            self.events.put(("checked", scan_id, iid, result))

    # ── painting ─────────────────────────────────────────────────────────────────
    def _paint(self, iid):
        row = self.rows[iid]
        name = account_name(row.account) + ("  ✎" if row.custom else "")
        left = os.path.basename(row.left) if row.left else "—"
        right = os.path.basename(row.right) if row.right else "—"
        if row.state in ("queued", "running", "done", "failed", "cancelled"):
            icon = {"queued": "…", "running": "⏳", "done": "✔", "failed": "✖", "cancelled": "—"}[row.state]
            text, tag = f"{icon}  {row.text}", {"queued": "off", "running": "running", "done": "done", "failed": "error", "cancelled": "cancelled"}[row.state]
            if row.state == "done" and row.needs_attention:
                text, tag = f"⚠  {row.text}", "attention"
        else:
            icon = {precheck.OK: "✔", precheck.WARN: "⚠", precheck.ERROR: "✖"}[row.check.level]
            text = f"{icon}  {row.check.message}"
            tag = {precheck.OK: "ok", precheck.WARN: "warn", precheck.ERROR: "error"}[row.check.level]
            if not row.checked:
                tag = "off"
        tags = (tag, "odd") if int(iid) % 2 else (tag,)
        self.tree.item(iid, values=(CHECK if row.checked else BOX, name, left, right, text), tags=tags)

    def _update_summary(self):
        total = len(self.rows)
        ready = sum(1 for r in self.rows.values() if r.checked and r.check.level in (precheck.OK, precheck.WARN) and r.left and r.right)
        picked = sum(1 for r in self.rows.values() if r.checked)
        self.summary_label.configure(text=f"{picked} of {total} selected  ·  {ready} ready")
        self.run_btn.set_enabled(picked > 0 and not self.running)
        self.run_btn.configure(text=f"Run {picked} account{'s' if picked != 1 else ''}" if picked else "Run reconciliation")

    # ── interaction ──────────────────────────────────────────────────────────────
    def _row_at(self, event):
        iid = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        return iid, col

    def _on_click(self, event):
        if self.running:
            return "break"
        iid, col = self._row_at(event)
        if iid and col == "#1":
            row = self.rows[iid]
            row.checked = not row.checked
            self._paint(iid)
            self._selection_changed()
            return "break"

    def _on_space(self, _event):
        sel = self.tree.selection()
        if sel and not self.running:
            row = self.rows[sel[0]]
            row.checked = not row.checked
            self._paint(sel[0])
            self._selection_changed()

    def _on_double(self, event):
        iid, col = self._row_at(event)
        if iid and col != "#1":
            self._choose_files(iid)

    def _select_all(self, flag):
        if self.running:
            return
        for iid, row in self.rows.items():
            row.checked = flag
            self._paint(iid)
        self._selection_changed()

    def _select_ready(self):
        if self.running:
            return
        for iid, row in self.rows.items():
            row.checked = row.check.level in (precheck.OK, precheck.WARN) and bool(row.left and row.right)
            self._paint(iid)
        self._selection_changed()

    def _choose_files(self, iid=None):
        if self.running:
            return
        iid = iid if isinstance(iid, str) else (self.tree.selection() or [None])[0]
        if not iid:
            messagebox.showinfo("Select an account", "Click an account in the list first.", parent=self)
            return
        row = self.rows[iid]
        dlg = FilesDialog(self, row)
        if dlg.result == "reset":
            row.custom = False
            self.rescan()
        elif dlg.result:
            row.left, row.right = dlg.result
            row.custom = True
            self.rescan()

    # ── status line ───────────────────────────────────────────────────────────────
    def _set_status(self, text, error=False):
        self.status.configure(text=text, fg=C["err"] if error else C["muted"])

    def _refresh_status(self):
        """One-line guidance that always matches what is ticked right now."""
        if self.running:
            return
        root = self.reports_dir.get().strip()
        if not root:
            return self._set_status("Choose your reports folder to begin.")
        if not os.path.isdir(root):
            return self._set_status("That reports folder doesn’t exist. Choose it again.", error=True)
        if any(r.check.message == "Checking columns…" for r in self.rows.values()):
            return self._set_status("Checking your reports…")
        picked = [r for r in self.rows.values() if r.checked]
        if not picked:
            return self._set_status("Tick at least one account to run.")
        bad = [r for r in picked if r.check.level == precheck.ERROR or not (r.left and r.right)]
        if bad:
            return self._set_status(f"{len(bad)} of {len(picked)} selected accounts have a problem. Fix them, untick them, or run the rest.", error=True)
        self._set_status("Everything looks good. Ready to run.")

    def _selection_changed(self):
        self._update_summary()
        self._refresh_status()
        self._save_settings()

    # ── running ───────────────────────────────────────────────────────────────────
    def start(self):
        if self.running:
            return
        picked = [(iid, r) for iid, r in self.rows.items() if r.checked]
        if not picked:
            self._set_status("Tick at least one account to run.", error=True)
            return
        # wait for the background check to finish so we never run on stale information
        if any(r.check.message == "Checking columns…" for _, r in picked):
            self._set_status("Still checking the reports — try again in a moment.")
            return
        bad = [(i, r) for i, r in picked if r.check.level == precheck.ERROR or not (r.left and r.right)]
        if bad:
            lines = "\n".join(f"•  {account_name(r.account)}: {r.check.message}" for _, r in bad[:10])
            if len(bad) > 10:
                lines += f"\n…and {len(bad) - 10} more"
            good = len(picked) - len(bad)
            if good == 0:
                messagebox.showerror("Can’t run yet", "None of the selected accounts are ready:\n\n" + lines, parent=self)
                return
            if not messagebox.askyesno("Some accounts have problems",
                                       f"{len(bad)} of {len(picked)} selected accounts can’t run:\n\n{lines}\n\nRun the other {good} now?", parent=self):
                return
            bad_ids = {i for i, _ in bad}
            picked = [(i, r) for i, r in picked if i not in bad_ids]
        results_root = self.results_dir.get().strip()
        if not results_root:
            messagebox.showerror("Choose a results folder", "Choose where the results should be saved.", parent=self)
            return
        stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        title = account_name(picked[0][1].account) if len(picked) == 1 else f"{len(picked)} accounts"
        output = Path(results_root) / f"Reconciliation {title} {stamp}"
        try:
            output.mkdir(parents=True, exist_ok=False)
        except OSError as exc:
            messagebox.showerror("Can’t create the results folder", str(exc), parent=self)
            return

        self._save_settings()
        self.running = True
        self.cancel_flag.clear()
        self.last_output, self.last_summary = str(output), ""
        self._run_ids = [i for i, _ in picked]
        self.results_strip.grid_remove()
        for iid, row in self.rows.items():
            row.fraction, row.result = 0.0, None
            row.state, row.text = ("queued", "Waiting…") if iid in self._run_ids else ("idle", "")
            self._paint(iid)
        self.progress.configure(value=0)
        self.open_summary_btn.pack_forget()
        self.open_exceptions_btn.pack_forget()
        self.open_folder_btn.pack_forget()
        self.run_btn.pack_forget()
        self.cancel_btn.pack(side="right")
        self._started = time.perf_counter()
        workers = default_workers() if self.parallel.get() else 1
        jobs = [{"account": r.account, "root": self.reports_dir.get().strip(), "output_dir": str(output),
                 "inputs": {"left": r.left, "right": r.right}} for _, r in picked]
        self._name_to_iid = {account_name(r.account): i for i, r in picked}
        self._set_status(f"Running {len(jobs)} account{'s' if len(jobs) != 1 else ''}"
                         + (f" ({min(workers, len(jobs))} at a time)…" if min(workers, len(jobs)) > 1 else "…"))
        self.worker = threading.Thread(target=self._work, args=(jobs, workers, str(output)), daemon=True)
        self.worker.start()

    def cancel(self):
        if self.running and not self.cancel_flag.is_set():
            self.cancel_flag.set()
            self.cancel_btn.set_enabled(False)
            self._set_status("Cancelling…")

    def _work(self, jobs, workers, output):
        try:
            out = run_batch(jobs, lambda ev: self.events.put(("batch",) + ev), self.cancel_flag, workers)
            summary = ""
            if out["failures"]:
                text = "\n\n".join(f"{n}: {m}\n{t}" for n, m, t in out["failures"])
                (Path(output) / "run-errors.txt").write_text(text, encoding="utf-8")
            if out["results"] and not out["cancelled"]:
                self.events.put(("summary_start",))
                try:
                    summary = build_summary(
                        output,
                        progress=lambda t: self.events.put(("summary_step", t)),
                        account_configs=[job["account"] for job in jobs],
                    ) or ""
                except Exception:
                    (Path(output) / "summary-error.txt").write_text(traceback.format_exc(), encoding="utf-8")
                    out["summary_failed"] = True
            if out["results"] and self.settings.get("ems_enabled", True):
                # Hand every exception of this run to the exception ledger. Cancelled runs
                # included: the accounts that finished are complete and safe to track.
                self.events.put(("summary_step", "Updating the exception ledger…"))
                try:
                    from .ems import sync_run
                    stats = sync_run(output, out["results"], ledger_dir=ledger_folder(self.settings),
                                     progress=lambda t: self.events.put(("summary_step", t)))
                    out["ems"] = stats.as_dict()
                except Exception:
                    (Path(output) / "exceptions-error.txt").write_text(traceback.format_exc(), encoding="utf-8")
                    out["ems_failed"] = True
            self.events.put(("finished", out, summary, output))
        except Exception:
            self.events.put(("crashed", traceback.format_exc(), output))

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                getattr(self, "_ev_" + ev[0])(*ev[1:])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    # ── event handlers (UI thread) ──────────────────────────────────────────────
    def _ev_checked(self, scan_id, iid, result):
        row = self.rows.get(iid)
        if row is None or scan_id != self.scan_id or self.running:
            return
        row.check = result
        self._paint(iid)
        self._update_summary()
        self._refresh_status()

    def _overall(self):
        ids = self._run_ids
        return sum(self.rows[i].fraction for i in ids) / max(len(ids), 1)

    def _ev_batch(self, kind, name, *rest):
        iid = self._name_to_iid.get(name)
        if iid is None:
            return
        row = self.rows[iid]
        if kind == "stage":
            text = rest[0]
            row.state, row.text = "running", text + "…"
            for key, frac in STAGE_FRACTION.items():
                if text.startswith(key):
                    row.fraction = max(row.fraction, frac + (0.15 if "(2/2)" in text else 0))
        elif kind == "result":
            r = rest[0]
            row.state, row.fraction, row.result = "done", 1.0, r
            row.text = describe_result(r)
        elif kind == "error":
            row.state, row.fraction = "failed", 1.0
            msg = rest[0]
            row.text = "Failed: " + (msg if len(msg) < 110 else msg[:107] + "…")
        self._paint(iid)
        if kind == "stage" and row.fraction <= 0.3:
            self.tree.see(iid)
        self.progress.configure(value=95 * self._overall())

    def _ev_summary_start(self):
        self.progress.configure(value=96)
        self._set_status("Building the summary workbook…")

    def _ev_summary_step(self, text):
        self._set_status(text)

    def _ev_finished(self, out, summary, output):
        self.running = False
        took = time.perf_counter() - self._started
        self.cancel_btn.pack_forget()
        self.run_btn.pack(side="right")
        self.open_folder_btn.pack(side="right", padx=(0, 10))
        self.last_summary = summary
        ems = out.get("ems") or {}
        self.last_exception_report = ems.get("report", "")
        if ems:
            self.open_exceptions_btn.pack(side="right", padx=(0, 10))
        if summary:
            self.open_summary_btn.pack(side="right", padx=(0, 10))
        self.app.exceptions_changed()
        ok, failed = len(out["results"]), len(out["failures"])
        if out["cancelled"]:
            for iid in self._run_ids:
                row = self.rows[iid]
                if row.state in ("queued", "running"):
                    row.state, row.text = "cancelled", "Cancelled"
                    self._paint(iid)
            self.progress.configure(value=0)
            self._set_status(f"Cancelled. {ok} account{'s' if ok != 1 else ''} finished before you stopped; no summary workbook was built."
                             + (f"  Their exceptions were added to the ledger ({ems['new']:,} new)." if ems else ""))
        else:
            self.progress.configure(value=100)
            matched = sum(r["matched"] for r in out["results"])
            self._show_results(out["results"], failed, ems)
            msg = f"Finished {ok} of {ok + failed} accounts in {took:.0f}s  ·  {matched:,} matched."
            if ems:
                msg += f"  ·  exceptions: {ems['new']:,} new, {ems['auto_resolved']:,} auto-resolved, {ems['open_after']:,} open."
            if failed:
                msg += f"  {failed} failed — details are in run-errors.txt."
            if out.get("summary_failed"):
                msg += "  The summary workbook could not be built (see summary-error.txt)."
            if out.get("ems_failed"):
                msg += "  The exception ledger was not updated (see exceptions-error.txt)."
            self._set_status(msg, error=bool(failed or out.get("summary_failed") or out.get("ems_failed")))
        self._update_summary()

    def _ev_crashed(self, trace, output):
        self.running = False
        try:
            (Path(output) / "error-details.txt").write_text(trace, encoding="utf-8")
        except OSError:
            pass
        self.cancel_btn.pack_forget()
        self.run_btn.pack(side="right")
        self.open_folder_btn.pack(side="right", padx=(0, 10))
        self._set_status("The run stopped unexpectedly. Details were saved in the results folder.", error=True)
        for iid in self._run_ids:
            if self.rows[iid].state in ("queued", "running"):
                self.rows[iid].state, self.rows[iid].text = "failed", "Stopped"
                self._paint(iid)
        self._update_summary()

    # ── results of the last run ──────────────────────────────────────────────────
    def _show_results(self, results, failed, ems=None):
        for w in self.results_strip.winfo_children():
            w.destroy()
        if not results:
            return
        ours = sum(r.get("left_total", 0) for r in results)
        matched = sum(r["matched"] for r in results)
        only_ours = sum(r["left_unmatched"] for r in results)
        only_theirs = sum(r["right_unmatched"] for r in results)
        mismatches = sum(r.get("amount_mismatches", 0) for r in results)
        rejected = sum(r.get("rejected", 0) for r in results)
        rate = matched / ours * 100 if ours else 0.0
        tiles = [
            (f"{rate:.1f}%", "match rate", C["ok"] if rate >= 99.995 else C["warn"]),
            (f"{matched:,}", "matched", C["text"]),
            (f"{only_ours:,}", "only in ours", C["warn"] if only_ours else C["text"]),
            (f"{only_theirs:,}", "only in theirs", C["warn"] if only_theirs else C["text"]),
            (f"{mismatches:,}", "amount mismatches", C["err"] if mismatches else C["text"]),
        ]
        if rejected:
            tiles.append((f"{rejected:,}", "malformed rows set aside", C["err"]))
        if failed:
            tiles.append((f"{failed:,}", "accounts failed", C["err"]))
        if ems:
            tiles.append((f"{ems['new']:,}", "new exceptions", C["warn"] if ems["new"] else C["text"]))
            tiles.append((f"{ems['auto_resolved']:,}", "auto-resolved", C["ok"] if ems["auto_resolved"] else C["text"]))
            tiles.append((f"{ems['critical']:,}", "critical open", C["err"] if ems["critical"] else C["text"]))
        for value, caption, colour in tiles:
            tile = tk.Frame(self.results_strip, bg=C["bg"], padx=14, pady=8)
            tile.pack(side="left", padx=(0, 8))
            label(tile, value, 15, True, color=colour).pack(anchor="w")
            label(tile, caption, 9, color=C["muted"]).pack(anchor="w")
        self.results_strip.grid()

    def _on_right_click(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid or self.running:
            return
        self.tree.selection_set(iid)
        row = self.rows[iid]
        menu = tk.Menu(self, tearoff=False, font=font(10))
        r = row.result or {}
        for text, key in (("Open matched transactions (Recon)", "recon_csv"),
                          ("Open exceptions (Unrecon)", "unrecon_csv"),
                          ("Open malformed rows set aside", "rejected_csv")):
            path = r.get(key)
            if path and os.path.exists(path):
                menu.add_command(label=text, command=lambda p=path: open_path(p))
        if r and self.last_exception_report and os.path.exists(self.last_exception_report):
            menu.add_command(label="Open exception report", command=lambda: open_path(self.last_exception_report))
        if r:
            menu.add_command(label="Review this account’s exceptions",
                             command=lambda: self.app.show_exceptions(account=account_name(row.account)))
            menu.add_separator()
        menu.add_command(label="Choose report files…", command=lambda: self._choose_files(iid))
        if row.left:
            menu.add_command(label="Open our report", command=lambda: open_path(row.left))
        if row.right:
            menu.add_command(label="Open their report", command=lambda: open_path(row.right))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    # ── keyboard shortcuts (bound by the app window) ─────────────────────────────
    def shortcut(self, action):
        if action == "run" and not self.running:
            self.start()
        elif action == "cancel":
            self.cancel()
        elif action == "rescan" and not self.running:
            self.rescan()
        elif action == "folder" and not self.running:
            self._browse_reports()

    # ── open helpers ─────────────────────────────────────────────────────────────
    def _open_results(self):
        open_path(self.last_output)

    def _open_summary(self):
        open_path(self.last_summary or self.last_output)

    def _open_exceptions(self):
        self.app.show_exceptions()


def describe_result(r: dict) -> str:
    total = r.get("left_total") or 0
    rate = r["matched"] / total * 100 if total else 0.0
    parts = [f"{rate:.1f}% matched", f"{r['left_unmatched']:,} only ours", f"{r['right_unmatched']:,} only theirs"]
    if r.get("amount_mismatches"):
        parts.append(f"{r['amount_mismatches']:,} amount mismatch{'es' if r['amount_mismatches'] != 1 else ''}")
    if r.get("rejected"):
        parts.append(f"{r['rejected']:,} row{'s' if r['rejected'] != 1 else ''} set aside")
    if r.get("exceptions") is not None:
        parts.append(f"{r['exceptions']:,} to track")
    parts.append(f"{r['seconds']}s")
    return "  ·  ".join(parts)


def open_path(path):
    if not path:
        return
    try:
        if os.name == "nt":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as exc:
        messagebox.showerror("Can’t open", str(exc))


class HomePage(tk.Frame):
    """Top-level workflow chooser."""

    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        center = tk.Frame(self, bg=C["bg"])
        center.place(relx=0.5, rely=0.48, anchor="center")
        label(center, "Reconciliation Assistant", 23, True).pack(anchor="center")
        label(center, "Reconcile, then work the exceptions — every run feeds the exception ledger", 11, color=C["muted"]).pack(anchor="center", pady=(6, 24))

        cards = tk.Frame(center, bg=C["bg"])
        cards.pack()
        self._choice(cards, "Merchant Recon", "Compare our records with each\npartner's report, one account\nor many at a time.", app.show_merchant).grid(row=0, column=0, padx=8)
        self._choice(cards, "Exceptions", "Track every unmatched item\nacross days: aging, auto-\nresolve, owners, audit trail.", app.show_exceptions).grid(row=0, column=1, padx=8)
        self._choice(cards, "Merge Files", "Combine many Excel or CSV\nreports into one clean file,\nready for reconciliation.", app.show_merge).grid(row=0, column=2, padx=8)
        label(center, "Your reports stay on this computer. Choose a workflow to continue.", 9, color=C["muted"]).pack(anchor="center", pady=(22, 0))

    @staticmethod
    def _choice(parent, title, description, command):
        card = Card(parent, padx=24, pady=24, width=270, height=215)
        card.grid_propagate(False)
        label(card, title, 16, True).pack(anchor="w")
        label(card, description, 10, color=C["muted"], justify="left").pack(anchor="w", pady=(10, 20))
        Btn(card, f"Open {title}", command, "primary", padx=18, pady=10).pack(anchor="w")
        return card


class ReconciliationApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.settings = load_settings()
        root.title("Reconciliation Assistant")
        scale = ui_scale(root)
        width = min(int(1120 * scale), max(root.winfo_screenwidth() - 60, 900))
        height = min(int(860 * scale), max(root.winfo_screenheight() - 100, 600))
        root.geometry(f"{width}x{height}+{max((root.winfo_screenwidth() - width) // 2, 0)}+{max((root.winfo_screenheight() - height) // 3, 0)}")
        root.minsize(900, 600)
        apply_theme(root)

        self.top = tk.Frame(root, bg=C["card"], highlightbackground=C["border"], highlightthickness=1)
        inner = tk.Frame(self.top, bg=C["card"], padx=24, pady=12)
        inner.pack(fill="x")
        tk.Label(inner, text="◆", font=font(18, True), fg=C["primary"], bg=C["card"]).pack(side="left")
        titles = tk.Frame(inner, bg=C["card"])
        titles.pack(side="left", padx=10)
        label(titles, "Reconciliation Assistant", 15, True).pack(anchor="w")
        label(titles, "Reconciliation & exception management", 9, color=C["muted"]).pack(anchor="w")
        self.nav = Segmented(inner, ["Run", "Exceptions", "Accounts"], self._navigate, bg=C["card"])
        self.nav.pack(side="right")
        Btn(inner, "Home", self.show_home, "ghost", padx=10, pady=6).pack(side="right", padx=(0, 12))

        self.body = tk.Frame(root, bg=C["bg"])
        self.run_page = RunPage(self.body, self)
        self.accounts_page = AccountsPage(self.body, on_saved=self.run_page.reload_accounts)
        self.exceptions_page = ExceptionsPage(self.body, self)
        self._exceptions_stale = True
        self.run_page.pack(fill="both", expand=True)
        self.home_page = HomePage(root, self)
        self.merge_page = MergePage(root, self)
        self.home_page.pack(fill="both", expand=True)
        self.view = "home"
        root.protocol("WM_DELETE_WINDOW", self._close)
        for seq, action in (("<Control-Return>", "run"), ("<Escape>", "cancel"), ("<F5>", "rescan"),
                            ("<Control-o>", "folder"), ("<Control-O>", "folder")):
            root.bind(seq, lambda e, a=action: self._shortcut(a))

    def _shortcut(self, action):
        """Run-page shortcuts; ignored on other pages."""
        if self.view == "merchant" and self.nav.value == "Run":
            self.run_page.shortcut(action)
            return "break"

    def show_home(self):
        if self.view == "merchant":
            if self.run_page.running:
                messagebox.showinfo("Run in progress", "Let the merchant run finish or cancel it before returning Home.", parent=self.root)
                return
            if self.nav.value == "Accounts" and not self.accounts_page.confirm_leave():
                self.nav.select("Accounts", notify=False)
                return
        elif self.view == "merge" and self.merge_page.running:
            messagebox.showinfo("Merge in progress", "Let the merge finish or cancel it before returning Home.", parent=self.root)
            return
        self.top.pack_forget()
        self.body.pack_forget()
        self.merge_page.pack_forget()
        self.home_page.pack(fill="both", expand=True)
        self.view = "home"

    def show_merchant(self, page: str | None = None):
        if self.view == "merge" and self.merge_page.running:
            messagebox.showinfo("Merge in progress", "Wait for the merge to finish before switching workflows.", parent=self.root)
            return
        self.home_page.pack_forget()
        self.merge_page.pack_forget()
        self.top.pack(fill="x")
        self.body.pack(fill="both", expand=True)
        self.view = "merchant"
        if page and page != self.nav.value:
            self.nav.select(page)          # goes through _navigate (keeps its checks)
            return
        self._show_page(self.nav.value)

    def show_exceptions(self, account: str | None = None):
        if self.view == "merchant" and self.nav.value == "Accounts" and not self.accounts_page.confirm_leave():
            return
        if self.view == "merchant" and self.run_page.running:
            messagebox.showinfo("Run in progress", "The exceptions will be ready when the run finishes.", parent=self.root)
            return
        self.show_merchant("Exceptions")
        if self.nav.value == "Exceptions":
            if account:
                self.exceptions_page.show_filtered(account=account)
            self._exceptions_stale = False

    def exceptions_changed(self):
        """A run fed the ledger: refresh the Exceptions page now or when it is next shown."""
        self._exceptions_stale = True
        if self.view == "merchant" and self.nav.value == "Exceptions":
            self.exceptions_page.refresh()
            self._exceptions_stale = False

    def _show_page(self, name):
        pages = {"Run": self.run_page, "Exceptions": self.exceptions_page, "Accounts": self.accounts_page}
        for key, page in pages.items():
            if key != name:
                page.pack_forget()
        pages[name].pack(fill="both", expand=True)
        if name == "Exceptions":
            self.exceptions_page.refresh()
            self._exceptions_stale = False

    def show_merge(self):
        if self.view == "merchant":
            if self.run_page.running:
                messagebox.showinfo("Run in progress", "Wait for the merchant run to finish before switching workflows.", parent=self.root)
                return
            if self.nav.value == "Accounts" and not self.accounts_page.confirm_leave():
                self.nav.select("Accounts", notify=False)
                return
        self.top.pack_forget()
        self.body.pack_forget()
        self.home_page.pack_forget()
        self.merge_page.pack(fill="both", expand=True)
        self.view = "merge"

    def _navigate(self, name):
        previous = getattr(self, "_page", "Run")
        if name != "Run" and self.run_page.running:
            messagebox.showinfo("A run is in progress", "Wait for the run to finish (or cancel it) before leaving the Run page.")
            self.nav.select("Run", notify=False)
            return
        if previous == "Accounts" and name != "Accounts" and not self.accounts_page.confirm_leave():
            self.nav.select("Accounts", notify=False)
            return
        self._page = name
        self._show_page(name)

    def _close(self):
        page = self.run_page
        if page.running:
            if not messagebox.askyesno("Run in progress", "A reconciliation is still running. Stop it and close the app?"):
                return
            page.cancel_flag.set()
            if page.worker:
                page.worker.join(timeout=4)
        elif self.view == "merge" and self.merge_page.running:
            if not messagebox.askyesno("Merge in progress", "A merge is still running. Stop it and close the app? Nothing will be saved.", parent=self.root):
                return
            self.merge_page.cancel_flag.set()
            if self.merge_page.worker:
                self.merge_page.worker.join(timeout=6)
        elif self.view == "merchant" and self.nav.value == "Accounts" and not self.accounts_page.confirm_leave():
            return
        page._save_settings()
        self.root.destroy()


def main():
    enable_dpi_awareness()
    root = tk.Tk()
    try:
        ReconciliationApp(root)
    except Exception as exc:
        messagebox.showerror("Could not start", f"The app could not start.\n\n{exc}")
        root.destroy()
        return
    root.mainloop()


if __name__ == "__main__":
    main()
