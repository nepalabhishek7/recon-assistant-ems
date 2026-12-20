"""Exceptions page: work the exception ledger (the queue that every run feeds)."""
from __future__ import annotations

import json
import os
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .ems import ACTIONS, DEFAULT_CRITICAL_DAYS, DEFAULT_ESCALATE_DAYS, RESOLUTION_LABELS, Ledger
from .ems_report import build_report
from .exceptions import AMOUNT_MISMATCH, KIND_LABELS
from .settings import save_settings, user_dir
from .theme import C, Btn, Card, font, label

VIEWS = {"Open & on hold": "ACTIVE", "Open": "OPEN", "On hold": "HOLD", "Resolved": "RESOLVED", "Everything": None}
ALL = "All"
TIERS = [ALL, "PENDING", "ESCALATED", "CRITICAL"]
MAX_ROWS = 5000
ACTION_TITLES = {
    "resolve": "Resolve", "waive": "Waive", "false_positive": "Mark as false positive", "hold": "Put on hold",
    "release": "Release from hold", "reopen": "Reopen", "assign": "Assign owner", "note": "Add a note",
}


def open_path(path):
    from .ui import open_path as _open
    _open(path)


def ledger_folder(settings: dict) -> Path:
    folder = (settings.get("ledger_folder") or "").strip()
    return Path(folder) if folder else user_dir() / "Exceptions"


def tiers(settings: dict) -> tuple[int, int]:
    try:
        esc = max(1, int(settings.get("ems_escalate_days", DEFAULT_ESCALATE_DAYS)))
        crit = max(esc + 1, int(settings.get("ems_critical_days", DEFAULT_CRITICAL_DAYS)))
    except (TypeError, ValueError):
        return DEFAULT_ESCALATE_DAYS, DEFAULT_CRITICAL_DAYS
    return esc, crit


def _money(v):
    return "" if v is None else f"{v:,.2f}"


class _Dialog(tk.Toplevel):
    def __init__(self, parent, title, width=480):
        super().__init__(parent)
        self.title(title)
        self.configure(bg=C["card"])
        self.transient(parent.winfo_toplevel())
        self.resizable(True, False)
        self.result = None
        self.body = tk.Frame(self, bg=C["card"], padx=20, pady=16)
        self.body.pack(fill="both", expand=True)
        self.body.columnconfigure(1, weight=1)
        self.minsize(width, 10)
        self.bind("<Escape>", lambda e: self.destroy())

    def buttons(self, ok_text, on_ok):
        bar = tk.Frame(self, bg=C["card"], padx=20, pady=12)
        bar.pack(fill="x")
        Btn(bar, ok_text, on_ok, "primary").pack(side="right")
        Btn(bar, "Cancel", self.destroy, "secondary").pack(side="right", padx=8)

    def show(self):
        self.update_idletasks()
        p = self.master.winfo_toplevel()
        x = p.winfo_rootx() + (p.winfo_width() - self.winfo_width()) // 2
        y = p.winfo_rooty() + (p.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()
        self.wait_window()
        return self.result


class ActionDialog(_Dialog):
    def __init__(self, parent, action, count, actor):
        super().__init__(parent, ACTION_TITLES[action])
        needs_note = ACTIONS[action][1]
        label(self.body, f"{ACTION_TITLES[action]} — {count} exception{'s' if count != 1 else ''}", 12, True) \
            .grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
        r = 1
        self.owner = tk.StringVar()
        if action == "assign":
            label(self.body, "Owner").grid(row=r, column=0, sticky="w", padx=(0, 12), pady=4)
            e = ttk.Entry(self.body, textvariable=self.owner)
            e.grid(row=r, column=1, sticky="ew", pady=4)
            e.focus_set()
            r += 1
        label(self.body, "Note" + (" (required)" if needs_note else " (optional)")).grid(row=r, column=0, sticky="nw", padx=(0, 12), pady=4)
        self.note = tk.Text(self.body, height=4, width=46, font=font(10), relief="solid", bd=1, wrap="word")
        self.note.grid(row=r, column=1, sticky="ew", pady=4)
        if action != "assign":
            self.note.focus_set()
        r += 1
        self.actor = tk.StringVar(value=actor)
        label(self.body, "Your name").grid(row=r, column=0, sticky="w", padx=(0, 12), pady=4)
        ttk.Entry(self.body, textvariable=self.actor).grid(row=r, column=1, sticky="ew", pady=4)
        label(self.body, "Recorded in each exception's history.", 9, color=C["muted"]).grid(row=r + 1, column=1, sticky="w")
        self.action, self.needs_note = action, needs_note
        self.buttons(ACTION_TITLES[action], self._ok)

    def _ok(self):
        note = self.note.get("1.0", "end").strip()
        if self.needs_note and not note:
            messagebox.showinfo("Add a note", "Please say why — the note goes into the audit trail.", parent=self)
            return
        if self.action == "assign" and not self.owner.get().strip():
            messagebox.showinfo("Owner", "Type who should own these exceptions.", parent=self)
            return
        self.result = {"note": note, "actor": self.actor.get().strip(), "owner": self.owner.get().strip()}
        self.destroy()


class SettingsDialog(_Dialog):
    def __init__(self, parent, settings):
        super().__init__(parent, "Exception settings", 560)
        self.vars = {
            "ledger_folder": tk.StringVar(value=settings.get("ledger_folder", "")),
            "ems_escalate_days": tk.StringVar(value=str(tiers(settings)[0])),
            "ems_critical_days": tk.StringVar(value=str(tiers(settings)[1])),
            "ems_user": tk.StringVar(value=settings.get("ems_user", "")),
        }
        self.enabled = tk.BooleanVar(value=bool(settings.get("ems_enabled", True)))
        label(self.body, "Exception settings", 12, True).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
        rows = [("Ledger folder", "ledger_folder", f"Blank = {user_dir() / 'Exceptions'}"),
                ("Escalate after (days)", "ems_escalate_days", "Open this long → Escalated"),
                ("Critical after (days)", "ems_critical_days", "Open this long → Critical"),
                ("Your name", "ems_user", "Blank = your Windows user name")]
        for i, (text, key, hint) in enumerate(rows, 1):
            label(self.body, text).grid(row=2 * i - 1, column=0, sticky="w", padx=(0, 12), pady=(6, 0))
            ttk.Entry(self.body, textvariable=self.vars[key]).grid(row=2 * i - 1, column=1, sticky="ew", pady=(6, 0))
            label(self.body, hint, 9, color=C["muted"]).grid(row=2 * i, column=1, sticky="w")
        Btn(self.body, "Browse…", self._browse, padx=10, pady=5).grid(row=1, column=2, padx=(8, 0), pady=(6, 0))
        ttk.Checkbutton(self.body, text="Add every reconciliation run to the ledger", variable=self.enabled,
                        style="Card.TCheckbutton").grid(row=9, column=0, columnspan=3, sticky="w", pady=(12, 0))
        self.buttons("Save", self._ok)

    def _browse(self):
        folder = filedialog.askdirectory(parent=self, title="Folder for the exception ledger")
        if folder:
            self.vars["ledger_folder"].set(folder)

    def _ok(self):
        try:
            esc, crit = int(self.vars["ems_escalate_days"].get()), int(self.vars["ems_critical_days"].get())
        except ValueError:
            messagebox.showerror("Days", "The day thresholds must be whole numbers.", parent=self)
            return
        if esc < 1 or crit <= esc:
            messagebox.showerror("Days", "Escalate after at least 1 day, and Critical must come after Escalated.", parent=self)
            return
        self.result = {"ledger_folder": self.vars["ledger_folder"].get().strip(), "ems_escalate_days": esc,
                       "ems_critical_days": crit, "ems_user": self.vars["ems_user"].get().strip(),
                       "ems_enabled": bool(self.enabled.get())}
        self.destroy()


class DetailsDialog(tk.Toplevel):
    def __init__(self, parent, row: dict, history: list[dict]):
        super().__init__(parent)
        self.title(row["id"])
        self.configure(bg=C["bg"])
        self.transient(parent.winfo_toplevel())
        self.geometry("760x620")
        self.bind("<Escape>", lambda e: self.destroy())
        top = Card(self, padx=18, pady=14)
        top.pack(fill="x", padx=16, pady=(16, 10))
        label(top, f"{row['id']}  ·  {KIND_LABELS.get(row['kind'], row['kind'])}", 13, True).pack(anchor="w")
        state = RESOLUTION_LABELS.get(row["resolution"], "") if row["state"] == "RESOLVED" else \
            ("On hold" if row["state"] == "HOLD" else f"Open · {(row['tier'] or '').title()}")
        label(top, f"{row['account']}  ·  {state}  ·  {row['age_days']} days old", 10, color=C["muted"]).pack(anchor="w", pady=(2, 8))
        grid = tk.Frame(top, bg=C["card"])
        grid.pack(fill="x")
        fields = [("Reference", row["raw_ref"] or row["ref"]), ("Match key", row["ref"]),
                  ("Our amount", _money(row["amount"]) if row["side"] != "theirs" else ""),
                  ("Their amount", _money(row["their_amount"] if row["side"] == "both" else row["amount"] if row["side"] == "theirs" else None)),
                  ("Difference", _money(row["difference"])), ("Our status", row["our_status"] or ""),
                  ("Their status", row["their_status"] or ""), ("Status as written", row["raw_status"] or ""),
                  ("Transaction date", row["txn_date"] or "unknown"), ("First / last seen", f"{row['first_seen']} / {row['last_seen']} ({row['times_seen']}×)"),
                  ("Owner", row["owner"] or ""), ("Note", row["note"] or ""),
                  ("Resolved", f"{row['resolved_on']} by {row['resolved_by']}" if row["resolved_on"] else "")]
        fields = [f for f in fields if f[1]]
        for i, (k, v) in enumerate(fields):
            label(grid, k, 9, color=C["muted"]).grid(row=i // 2, column=(i % 2) * 2, sticky="w", padx=(0, 10), pady=1)
            label(grid, v, 10, wraplength=250, justify="left").grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="w", padx=(0, 24), pady=1)

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        hist = ttk.Treeview(nb, columns=("at", "who", "what", "detail"), show="headings", style="Compact.Treeview")
        for c, t, w in (("at", "WHEN", 140), ("who", "WHO", 90), ("what", "WHAT", 120), ("detail", "DETAIL", 360)):
            hist.heading(c, text=t, anchor="w")
            hist.column(c, width=w, anchor="w", stretch=c == "detail")
        for e in history:
            hist.insert("", "end", values=(e["at"].replace("T", " "), e["actor"], e["action"].replace("_", " "), e["detail"] or ""))
        nb.add(hist, text="  History  ")
        raw = ttk.Treeview(nb, columns=("col", "val"), show="headings", style="Compact.Treeview")
        raw.heading("col", text="COLUMN", anchor="w")
        raw.heading("val", text="VALUE IN THE REPORT", anchor="w")
        raw.column("col", width=200, anchor="w", stretch=False)
        raw.column("val", width=480, anchor="w")
        try:
            for k, v in json.loads(row["raw"] or "{}").items():
                raw.insert("", "end", values=(k, v))
        except ValueError:
            pass
        nb.add(raw, text="  Original row  ")
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=16, pady=(0, 14))
        Btn(bar, "Close", self.destroy, "secondary").pack(side="right")
        if row.get("last_output") and os.path.isdir(row["last_output"]):
            Btn(bar, "Open its results folder", lambda: open_path(row["last_output"]), "ghost").pack(side="left")


class ExceptionsPage(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self.settings = app.settings
        self.rows: dict[str, dict] = {}
        self._build()

    # ── layout ────────────────────────────────────────────────────────────────
    def _build(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        head = Card(self, padx=18, pady=12)
        head.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 12))
        top = tk.Frame(head, bg=C["card"])
        top.pack(fill="x")
        label(top, "Exception ledger", 12, True).pack(side="left")
        self.where = label(top, "", 9, color=C["muted"])
        self.where.pack(side="left", padx=(12, 0))
        Btn(top, "Settings…", self._settings, "ghost", padx=10, pady=5).pack(side="right")
        Btn(top, "↻ Refresh", self.refresh, "ghost", padx=10, pady=5).pack(side="right")
        self.tiles = tk.Frame(head, bg=C["card"])
        self.tiles.pack(fill="x", pady=(10, 0))

        body = Card(self, padx=18, pady=14)
        body.grid(row=1, column=0, sticky="nsew", padx=24, pady=(0, 12))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        filters = tk.Frame(body, bg=C["card"])
        filters.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.view = tk.StringVar(value="Open & on hold")
        self.account = tk.StringVar(value=ALL)
        self.kind = tk.StringVar(value=ALL)
        self.tier = tk.StringVar(value=ALL)
        self.search = tk.StringVar()
        for text, var, values, width in (("Show", self.view, list(VIEWS), 15), ("Account", self.account, [ALL], 16),
                                         ("Type", self.kind, [ALL] + list(KIND_LABELS.values()), 15),
                                         ("Tier", self.tier, TIERS, 11)):
            label(filters, text, 9, color=C["muted"]).pack(side="left", padx=(0, 4))
            cb = ttk.Combobox(filters, textvariable=var, values=values, state="readonly", width=width)
            cb.pack(side="left", padx=(0, 12))
            cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
            if var is self.account:
                self.account_cb = cb
        label(filters, "Search", 9, color=C["muted"]).pack(side="left", padx=(0, 4))
        s = ttk.Entry(filters, textvariable=self.search, width=22)
        s.pack(side="left", fill="x", expand=True)
        s.bind("<Return>", lambda e: self.refresh())
        s.bind("<KeyRelease>", lambda e: self._debounced_refresh())

        holder = tk.Frame(body, bg=C["border"], padx=1, pady=1)
        holder.grid(row=1, column=0, sticky="nsew")
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        cols = (("id", "ID", 150, False), ("account", "ACCOUNT", 110, False), ("kind", "TYPE", 120, False),
                ("ref", "REFERENCE", 150, False), ("amount", "AMOUNT", 95, False), ("txn", "TXN DATE", 90, False),
                ("age", "AGE", 50, False), ("tier", "TIER", 90, False), ("owner", "OWNER", 90, False),
                ("note", "NOTE", 200, True))
        self.tree = ttk.Treeview(holder, columns=[c[0] for c in cols], show="headings", selectmode="extended")
        for key, text, width, stretch in cols:
            self.tree.heading(key, text=text, anchor="w", command=lambda k=key: self._sort(k))
            self.tree.column(key, width=width, stretch=stretch, anchor="e" if key in ("amount", "age") else "w")
        sb = ttk.Scrollbar(holder, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.tag_configure("odd", background=C["row_alt"])
        self.tree.tag_configure("ESCALATED", foreground=C["warn"])
        self.tree.tag_configure("CRITICAL", foreground=C["err"])
        self.tree.tag_configure("HOLD", foreground="#3B6FB6")
        self.tree.tag_configure("RESOLVED", foreground=C["ok"])
        self.tree.bind("<Double-1>", lambda e: self.details())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._selection_changed())
        self.tree.bind("<Button-3>", self._menu)
        self.tree.bind("<Control-a>", lambda e: self.tree.selection_set(self.tree.get_children()))
        self.count_label = label(body, "", 9, color=C["muted"])
        self.count_label.grid(row=2, column=0, sticky="w", pady=(6, 0))

        actions = tk.Frame(body, bg=C["card"])
        actions.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        self.action_btns = {}
        for action, kind in (("resolve", "primary"), ("waive", "secondary"), ("false_positive", "secondary"),
                             ("hold", "secondary"), ("release", "secondary"), ("reopen", "secondary"),
                             ("assign", "secondary"), ("note", "secondary")):
            text = {"false_positive": "False positive", "note": "Add note"}.get(action, action.title())
            b = Btn(actions, text + ("…" if ACTIONS[action][1] or action == "assign" else ""),
                    lambda a=action: self.do(a), kind, padx=12, pady=6)
            b.pack(side="left", padx=(0, 6))
            self.action_btns[action] = b
        Btn(actions, "Details…", self.details, "ghost", padx=12, pady=6).pack(side="right")

        foot = Card(self, padx=18, pady=12)
        foot.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 18))
        self.status = label(foot, "", 10, color=C["muted"])
        self.status.pack(side="left")
        Btn(foot, "Exception report", self.export_report, "primary").pack(side="right")
        Btn(foot, "Export worklist…", self.export_worklist, "secondary").pack(side="right", padx=(0, 8))
        Btn(foot, "Import updates…", self.import_updates, "secondary").pack(side="right", padx=(0, 8))
        Btn(foot, "Open ledger folder", lambda: open_path(str(ledger_folder(self.settings))), "ghost").pack(side="right", padx=(0, 8))
        self._sort_key, self._sort_rev, self._after = None, False, None
        self._selection_changed()

    # ── data ──────────────────────────────────────────────────────────────────
    def ledger(self) -> Ledger:
        esc, crit = tiers(self.settings)
        return Ledger(ledger_folder(self.settings), esc, crit)

    def actor(self) -> str:
        from .ems import default_actor
        return (self.settings.get("ems_user") or "").strip() or default_actor()

    def _debounced_refresh(self):
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(350, self.refresh)

    def refresh(self):
        self._after = None
        kind_code = {v: k for k, v in KIND_LABELS.items()}.get(self.kind.get())
        try:
            with self.ledger() as ledger:
                ledger.recalculate_aging(date.today().isoformat())
                ledger.conn.commit()
                accounts = ledger.accounts()
                rows = ledger.query(state=VIEWS.get(self.view.get(), "ACTIVE"),
                                    account=None if self.account.get() == ALL else self.account.get(),
                                    kind=kind_code, tier=None if self.tier.get() == ALL else self.tier.get(),
                                    search=self.search.get(), limit=MAX_ROWS + 1)
                totals = ledger.totals()
                resolved_today = ledger.conn.execute(
                    "SELECT COUNT(*) FROM exceptions WHERE state='RESOLVED' AND resolved_on=?",
                    (date.today().isoformat(),)).fetchone()[0]
                runs = ledger.runs(1)
                path = ledger.path
        except Exception as exc:
            self._set_status(f"Can’t open the ledger: {exc}", error=True)
            return
        self.account_cb.configure(values=[ALL] + accounts)
        self.where.configure(text=str(path) + (f"   ·   last run fed in: {runs[0]['at'].replace('T', ' ')}" if runs else ""))
        self._tiles(totals, resolved_today)
        if self._sort_key:
            rows = self._sorted(rows)
        self._fill(rows)

    def _tiles(self, t, resolved_today):
        for w in self.tiles.winfo_children():
            w.destroy()
        esc, crit = tiers(self.settings)
        for value, caption, colour in (
            (f"{t['open']:,}", "open (incl. on hold)", C["warn"] if t["open"] else C["ok"]),
            (f"{t['escalated']:,}", f"escalated ({esc}+ days)", C["warn"] if t["escalated"] else C["text"]),
            (f"{t['critical']:,}", f"critical ({crit}+ days)", C["err"] if t["critical"] else C["text"]),
            (f"{t['hold']:,}", "on hold", C["text"]),
            (f"{t['open_amount']:,.2f}", "value at risk", C["err"] if t["open_amount"] else C["text"]),
            (f"{resolved_today:,}", "resolved today", C["ok"] if resolved_today else C["text"]),
        ):
            tile = tk.Frame(self.tiles, bg=C["bg"], padx=14, pady=8)
            tile.pack(side="left", padx=(0, 8))
            label(tile, value, 15, True, color=colour).pack(anchor="w")
            label(tile, caption, 9, color=C["muted"]).pack(anchor="w")

    def _fill(self, rows):
        keep = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        self.rows = {}
        for i, r in enumerate(rows[:MAX_ROWS]):
            amount = r["difference"] if r["kind"] == AMOUNT_MISMATCH else r["amount"]
            if r["state"] == "RESOLVED":
                tier, tag = RESOLUTION_LABELS.get(r["resolution"], "Resolved"), "RESOLVED"
            elif r["state"] == "HOLD":
                tier, tag = "On hold", "HOLD"
            else:
                tier, tag = (r["tier"] or "").title(), r["tier"] or ""
            tags = [tag] + (["odd"] if i % 2 else [])
            self.tree.insert("", "end", iid=r["id"], tags=tags, values=(
                r["id"], r["account"], KIND_LABELS.get(r["kind"], r["kind"]), r["raw_ref"] or r["ref"], _money(amount),
                r["txn_date"] or "", r["age_days"], tier, r["owner"] or "", (r["note"] or "").replace("\n", " ")))
            self.rows[r["id"]] = r
        still = [i for i in keep if i in self.rows]
        if still:
            self.tree.selection_set(still)
        more = f" (showing the first {MAX_ROWS:,}; narrow the filters to see the rest)" if len(rows) > MAX_ROWS else ""
        self.count_label.configure(text=f"{min(len(rows), MAX_ROWS):,} exception{'s' if len(rows) != 1 else ''}{more}. "
                                        "Select several with Ctrl/Shift-click; double-click for history and the original row.")
        self._selection_changed()

    def _sorted(self, rows):
        k = self._sort_key
        field = {"amount": lambda r: abs((r["difference"] if r["kind"] == AMOUNT_MISMATCH else r["amount"]) or 0),
                 "age": lambda r: r["age_days"] or 0, "id": lambda r: r["id"], "account": lambda r: r["account"],
                 "kind": lambda r: r["kind"], "ref": lambda r: r["raw_ref"] or r["ref"], "txn": lambda r: r["txn_date"] or "",
                 "tier": lambda r: {"PENDING": 0, "ESCALATED": 1, "CRITICAL": 2}.get(r["tier"] or "", -1),
                 "owner": lambda r: r["owner"] or "", "note": lambda r: r["note"] or ""}[k]
        return sorted(rows, key=field, reverse=self._sort_rev)

    def _sort(self, key):
        self._sort_rev = not self._sort_rev if self._sort_key == key else key in ("amount", "age", "tier")
        self._sort_key = key
        self._fill(self._sorted(list(self.rows.values())))

    def _selected(self) -> list[dict]:
        return [self.rows[i] for i in self.tree.selection() if i in self.rows]

    def _selection_changed(self):
        states = {r["state"] for r in self._selected()}
        for action, btn in self.action_btns.items():
            btn.set_enabled(bool(states) and bool(states & ACTIONS[action][0]))

    def _set_status(self, text, error=False):
        self.status.configure(text=text, fg=C["err"] if error else C["muted"])

    # ── actions ───────────────────────────────────────────────────────────────
    def do(self, action):
        rows = [r for r in self._selected() if r["state"] in ACTIONS[action][0]]
        if not rows:
            return
        answer = ActionDialog(self, action, len(rows), self.actor()).show()
        if not answer:
            return
        if answer["actor"] and answer["actor"] != self.settings.get("ems_user"):
            self.settings["ems_user"] = answer["actor"]
            save_settings(self.settings)
        try:
            with self.ledger() as ledger:
                done, problems = ledger.act([r["id"] for r in rows], action, answer["actor"] or None, answer["note"],
                                            owner=answer["owner"] if action == "assign" else None)
        except ValueError as exc:
            messagebox.showerror("Not done", str(exc), parent=self)
            return
        self.refresh()
        msg = f"{ACTION_TITLES[action]}: {done} exception{'s' if done != 1 else ''} updated."
        if problems:
            msg += f"  {len(problems)} skipped."
            messagebox.showinfo("Some were skipped", "\n".join(problems[:15]), parent=self)
        self._set_status(msg)

    def details(self):
        sel = self._selected()
        if not sel:
            return
        with self.ledger() as ledger:
            row, history = ledger.get(sel[0]["id"]), ledger.history(sel[0]["id"])
        if row:
            DetailsDialog(self, row, history)

    def _menu(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        states = {r["state"] for r in self._selected()}
        menu = tk.Menu(self, tearoff=False, font=font(10))
        menu.add_command(label="Details…", command=self.details)
        menu.add_separator()
        for action in ACTIONS:
            if states & ACTIONS[action][0]:
                menu.add_command(label=ACTION_TITLES[action] + "…", command=lambda a=action: self.do(a))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def export_report(self):
        today = date.today().isoformat()
        path = filedialog.asksaveasfilename(parent=self, title="Save exception report", defaultextension=".xlsx",
                                            initialfile=f"Exception_Report_{today}.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            with self.ledger() as ledger:
                build_report(ledger, today, path)
        except Exception as exc:
            messagebox.showerror("Report not saved", str(exc), parent=self)
            return
        self._set_status(f"Saved {os.path.basename(path)}")
        open_path(path)

    def export_worklist(self):
        path = filedialog.asksaveasfilename(parent=self, title="Export open exceptions", defaultextension=".csv",
                                            initialfile=f"Exceptions_worklist_{date.today().isoformat()}.csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with self.ledger() as ledger:
            n = ledger.export_worklist(path)
        self._set_status(f"{n:,} open exceptions exported. Fill in action / remarks / updated_by, then use Import updates.")

    def import_updates(self):
        path = filedialog.askopenfilename(parent=self, title="Import exception updates", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        try:
            with self.ledger() as ledger:
                done, problems = ledger.import_updates(path)
        except (ValueError, OSError) as exc:
            messagebox.showerror("Can’t import", str(exc), parent=self)
            return
        self.refresh()
        self._set_status(f"Imported: {done} update{'s' if done != 1 else ''} applied"
                         + (f", {len(problems)} line(s) skipped." if problems else "."))
        if problems:
            messagebox.showinfo("Some lines were skipped", "\n".join(problems[:20]), parent=self)

    def _settings(self):
        answer = SettingsDialog(self, self.settings).show()
        if answer:
            self.settings.update(answer)
            save_settings(self.settings)
            self.refresh()
            self._set_status("Settings saved.")

    def show_filtered(self, view="Open & on hold", account=ALL):
        self.view.set(view)
        self.account.set(account)
        self.kind.set(ALL)
        self.tier.set(ALL)
        self.search.set("")
        self.refresh()
