"""The 'Accounts' page: edit accounts, columns, filters and status mapping without touching files."""
from __future__ import annotations

import copy
import json
import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any

from . import precheck
from .preview import preview_account

from .config import AppConfig, account_name, parse_config_text, save_config, validate_accounts
from .rules import SOURCE_TRANSFORMS, TRANSFORM_FIELDS, check_transform, value_function
from .settings import config_path, load_settings, reset_config_to_default, user_dir
from .theme import C, Btn, Card, font, label

# ── plain-language rule descriptions ────────────────────────────────────────────
FILTERS = {
    "equals": ("Keep only rows where a column equals…", [("column", "Column", "text"), ("value", "Value", "text")]),
    "not_prefix": ("Remove rows where a column starts with…", [("column", "Column", "text"), ("prefix", "Prefix", "text")]),
    "not_in": ("Remove rows where a column is one of…", [("column", "Column", "text"), ("values", "Values (comma separated)", "list")]),
    "amount_lt": ("Keep only rows where a number is below…", [("column", "Column", "text"), ("value", "Below", "number")]),
    "regex": ("Keep only rows matching a pattern…", [("column", "Column", "text"), ("pattern", "Pattern (regex)", "text")]),
    "non_empty": ("Keep only rows where a column is not empty", [("column", "Column", "text")]),
}
_SRC = ("source", "From column", "text")
_TGT = ("target", "Save into column (blank = same column)", "text?")
TRANSFORMS = {
    "regex_extract": ("Pull a reference out with a pattern…", [_SRC, _TGT, ("pattern", "Pattern (regex)", "text"), ("group", "Group number (blank = first group)", "int?")],
                      "POS REF TX-12000 OK  with  TX-(\\d+)  →  12000"),
    "extract_after_marker": ("Take the text after a marker…", [_SRC, _TGT, ("marker", "Text after", "text")],
                             "REQ-ACCTB-400123  after  ACCTB-  →  400123"),
    "split_part": ("Take one part of a split value…", [_SRC, _TGT, ("delimiter", "Split on", "text"), ("index", "Part number (1 = first, -1 = last)", "int")],
                   "ORD|5512|WEB  split on |  part 2  →  5512"),
    "strip_prefix": ("Remove a prefix…", [_SRC, _TGT, ("prefix", "Prefix to remove", "text")],
                     "TX-12000  remove  TX-  →  12000"),
    "strip_suffix": ("Remove a suffix…", [_SRC, _TGT, ("suffix", "Suffix to remove", "text")],
                     "12000-01  remove  -01  →  12000"),
    "digits_only": ("Keep only the digits", [_SRC, _TGT], "RRN: 0012-3456  →  00123456"),
    "replace_text": ("Replace text…", [_SRC, _TGT, ("find", "Find", "text"), ("replace", "Replace with (blank = remove)", "text?")],
                     "12 000  find a space, replace with nothing  →  12000"),
    "upper": ("Make upper case", [_SRC, _TGT], "ab12  →  AB12"),
    "first_non_empty": ("Use the first non-empty of several columns…", [("sources", "Columns, in order (comma separated)", "list"), ("target", "Save into column", "text")],
                        "order_no is blank  →  use alt_ref instead"),
    "clean_spaces": ("Clean stray spaces in a column", [("column", "Column", "text")], "non-breaking and zero-width spaces removed"),
}


def describe_filter(r: dict) -> str:
    a, col = r.get("action"), r.get("column", "?")
    return {
        "equals": f"Keep only rows where “{col}” equals “{r.get('value', '')}”",
        "not_prefix": f"Remove rows where “{col}” starts with “{r.get('prefix', '')}”",
        "not_in": f"Remove rows where “{col}” is one of: {', '.join(map(str, r.get('values', [])))}",
        "amount_lt": f"Keep only rows where “{col}” is below {r.get('value', '')}",
        "regex": f"Keep only rows where “{col}” matches {r.get('pattern', '')}",
        "non_empty": f"Keep only rows where “{col}” is not empty",
    }.get(a, str(r))


def describe_transform(r: dict) -> str:
    a = r.get("action")
    src = r.get("source", "?")
    tgt = r.get("target") or src
    return {
        "extract_after_marker": f"Take text after “{r.get('marker', '')}” in “{src}” → “{tgt}”",
        "strip_prefix": f"Remove prefix “{r.get('prefix', '')}” from “{src}” → “{tgt}”",
        "strip_suffix": f"Remove suffix “{r.get('suffix', '')}” from “{src}” → “{tgt}”",
        "regex_extract": f"Pull “{r.get('pattern', '')}” out of “{src}” → “{tgt}”",
        "split_part": f"Split “{src}” on “{r.get('delimiter', '')}”, keep part {r.get('index', '')} → “{tgt}”",
        "digits_only": f"Keep only digits of “{src}” → “{tgt}”",
        "replace_text": f"Replace “{r.get('find', '')}” with “{r.get('replace', '')}” in “{src}” → “{tgt}”",
        "upper": f"Upper-case “{src}” → “{tgt}”",
        "first_non_empty": f"First non-empty of {', '.join(map(str, r.get('sources', [])))} → “{r.get('target', '?')}”",
        "clean_spaces": f"Clean spaces in “{r.get('column', '?')}”",
    }.get(a, str(r))


def _center(win: tk.Toplevel, parent: tk.Misc):
    win.update_idletasks()
    x = parent.winfo_rootx() + (parent.winfo_width() - win.winfo_width()) // 2
    y = parent.winfo_rooty() + max((parent.winfo_height() - win.winfo_height()) // 3, 20)
    win.geometry(f"+{max(x, 0)}+{max(y, 0)}")


class Dialog(tk.Toplevel):
    def __init__(self, parent, title, width=520):
        super().__init__(parent)
        self.title(title)
        self.configure(bg=C["card"])
        self.transient(parent.winfo_toplevel())
        self.resizable(False, False)
        self.result = None
        self.body = tk.Frame(self, bg=C["card"], padx=22, pady=18)
        self.body.pack(fill="both", expand=True)
        self.body.columnconfigure(1, weight=1)
        self._width = width

    def finish(self, parent):
        self.update_idletasks()
        self.geometry(f"{max(self._width, self.winfo_reqwidth())}x{self.winfo_reqheight()}")
        _center(self, parent.winfo_toplevel())
        self.grab_set()
        self.bind("<Escape>", lambda e: self.destroy())
        self.wait_window(self)


class RuleDialog(Dialog):
    """Add/edit one filter or transform from a schema."""

    def __init__(self, parent, title, schema: dict, initial: dict | None):
        super().__init__(parent, title)
        self.schema = schema
        self.names = {v[0]: k for k, v in schema.items()}
        self.action = tk.StringVar()
        initial = initial or {}
        first = initial.get("action") or next(iter(schema))
        label(self.body, "What should happen?", 10, True).grid(row=0, column=0, columnspan=2, sticky="w")
        combo = ttk.Combobox(self.body, textvariable=self.action, state="readonly", values=list(self.names), width=48)
        combo.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 12))
        combo.bind("<<ComboboxSelected>>", lambda e: self._build_fields({}))
        self.action.set(schema[first][0])
        self.example = label(self.body, "", 9, color=C["muted"])
        self.example.grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 8))
        self.fields_frame = tk.Frame(self.body, bg=C["card"])
        self.fields_frame.grid(row=3, column=0, columnspan=2, sticky="ew")
        self.fields_frame.columnconfigure(1, weight=1)
        # Live "try it" box for single-column transforms
        self.try_frame = tk.Frame(self.body, bg=C["primary_soft"], padx=12, pady=10)
        self.try_frame.columnconfigure(1, weight=1)
        label(self.try_frame, "Try it", 10, True).grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.sample = tk.StringVar()
        ttk.Entry(self.try_frame, textvariable=self.sample).grid(row=0, column=1, sticky="ew")
        self.try_result = label(self.try_frame, "Type a sample value from the report", 10, color=C["muted"])
        self.try_result.grid(row=1, column=1, sticky="w", pady=(6, 0))
        self.sample.trace_add("write", lambda *a: self._try())
        self.error = label(self.body, "", 9, color=C["err"])
        self.error.grid(row=5, column=0, columnspan=2, sticky="w", pady=(8, 0))
        bar = tk.Frame(self.body, bg=C["card"])
        bar.grid(row=6, column=0, columnspan=2, sticky="e", pady=(14, 0))
        Btn(bar, "Cancel", self.destroy).pack(side="left", padx=(0, 8))
        Btn(bar, "Save", self._save, "primary").pack(side="left")
        self._build_fields(initial)
        self.finish(parent)

    def _build_fields(self, initial):
        for w in self.fields_frame.winfo_children():
            w.destroy()
        key = self.names[self.action.get()]
        spec = self.schema[key]
        self.example.configure(text=("Example:  " + spec[2]) if len(spec) > 2 else "")
        self.vars = {}
        for r, (field, text, kind) in enumerate(spec[1]):
            label(self.fields_frame, text).grid(row=r, column=0, sticky="w", pady=5, padx=(0, 14))
            var = tk.StringVar()
            val = initial.get(field, "")
            var.set(", ".join(map(str, val)) if isinstance(val, list) else str(val))
            ttk.Entry(self.fields_frame, textvariable=var, width=40).grid(row=r, column=1, sticky="ew", pady=5)
            var.trace_add("write", lambda *a: self._try())
            self.vars[field] = (var, kind, text)
        if key in SOURCE_TRANSFORMS:
            self.try_frame.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        else:
            self.try_frame.grid_forget()
        self._try()
        if self.winfo_ismapped():   # the action changed while open: fit the new fields
            self.update_idletasks()
            self.geometry(f"{max(self._width, self.winfo_reqwidth())}x{self.winfo_reqheight()}")

    def _collect(self, strict=True):
        """Form -> rule dict. Returns (rule, problem)."""
        out = {"action": self.names[self.action.get()]}
        for field, (var, kind, text) in self.vars.items():
            raw = var.get().strip()
            optional = kind.endswith("?")
            kind = kind.rstrip("?")
            if not raw:
                if optional:
                    continue
                return None, f"“{text}” cannot be empty."
            if kind == "list":
                out[field] = [v.strip() for v in raw.split(",") if v.strip()]
            elif kind in ("number", "int"):
                try:
                    out[field] = int(raw) if kind == "int" or "." not in raw else float(raw)
                except ValueError:
                    return None, f"“{text}” must be a {'whole ' if kind == 'int' else ''}number."
            else:
                out[field] = raw
        if out["action"] in TRANSFORM_FIELDS:
            problem = check_transform(out)
            if problem:
                return None, problem[0].upper() + problem[1:] + "."
        return out, ""

    def _try(self):
        if not hasattr(self, "try_result") or not hasattr(self, "vars"):
            return
        sample = self.sample.get().strip()
        if not sample:
            self.try_result.configure(text="Type a sample value from the report", fg=C["muted"])
            return
        rule, problem = self._collect()
        if rule is None or rule["action"] not in SOURCE_TRANSFORMS:
            self.try_result.configure(text=problem or "", fg=C["warn"])
            return
        value = value_function(rule)(sample)
        if value:
            self.try_result.configure(text=f"→  {value}", fg=C["ok"])
        else:
            self.try_result.configure(text="→  (empty: no match in this sample)", fg=C["warn"])

    def _save(self):
        rule, problem = self._collect()
        if rule is None:
            self.error.configure(text=problem)
            return
        self.result = rule
        self.destroy()


class GroupDialog(Dialog):
    def __init__(self, parent, group="", values=None):
        super().__init__(parent, "Status group", 480)
        self.group, self.values = tk.StringVar(value=group), tk.StringVar(value=", ".join(values or []))
        label(self.body, "Group name", 10, True).grid(row=0, column=0, sticky="w")
        ttk.Entry(self.body, textvariable=self.group).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 2))
        label(self.body, "For example Success, Failure, Timeout", 9, color=C["muted"]).grid(row=2, column=0, sticky="w", pady=(0, 10))
        label(self.body, "Status values that belong to it (comma separated)", 10, True).grid(row=3, column=0, sticky="w")
        ttk.Entry(self.body, textvariable=self.values).grid(row=4, column=0, columnspan=2, sticky="ew", pady=(4, 2))
        label(self.body, "Not case-sensitive. Example: success, completed", 9, color=C["muted"]).grid(row=5, column=0, sticky="w")
        self.error = label(self.body, "", 9, color=C["err"])
        self.error.grid(row=6, column=0, sticky="w", pady=(6, 0))
        bar = tk.Frame(self.body, bg=C["card"])
        bar.grid(row=7, column=0, columnspan=2, sticky="e", pady=(12, 0))
        Btn(bar, "Cancel", self.destroy).pack(side="left", padx=(0, 8))
        Btn(bar, "Save", self._save, "primary").pack(side="left")
        self.finish(parent)

    def _save(self):
        name = self.group.get().strip()
        vals = [v.strip() for v in self.values.get().split(",") if v.strip()]
        if not name or not vals:
            self.error.configure(text="Enter a group name and at least one status value.")
            return
        self.result = (name, vals)
        self.destroy()


class RawDialog(Dialog):
    """Advanced: edit the whole settings file as text."""

    def __init__(self, parent, path):
        super().__init__(parent, "Advanced: settings file", 820)
        self.path = path
        label(self.body, "This is the full settings file. Most people never need this; use it for bulk edits or to repair a broken file.", 9, color=C["muted"], wraplength=760, justify="left").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        wrap = tk.Frame(self.body, bg=C["border"], padx=1, pady=1)
        wrap.grid(row=1, column=0, columnspan=2, sticky="nsew")
        self.text = tk.Text(wrap, width=100, height=26, font=("Consolas", 10), wrap="none", bd=0, padx=8, pady=6, undo=True)
        sb = ttk.Scrollbar(wrap, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)
        try:
            with open(path, "r", encoding="utf-8-sig") as fh:
                self.text.insert("1.0", fh.read())
        except OSError:
            pass
        self.error = label(self.body, "", 9, color=C["err"], wraplength=760, justify="left")
        self.error.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        bar = tk.Frame(self.body, bg=C["card"])
        bar.grid(row=3, column=0, columnspan=2, sticky="e", pady=(12, 0))
        Btn(bar, "Cancel", self.destroy).pack(side="left", padx=(0, 8))
        Btn(bar, "Check & save", self._save, "primary").pack(side="left")
        self.finish(parent)

    def _save(self):
        try:
            raw = parse_config_text(self.text.get("1.0", "end"))
            accounts = raw.get("accounts", [])
            validate_accounts(accounts)
            save_config(AppConfig(accounts), str(self.path))
        except ValueError as exc:
            self.error.configure(text=str(exc))
            return
        self.result = True
        self.destroy()


class PreviewDialog(tk.Toplevel):
    """Shows how the match column comes out of each real report, and how many
    references line up, before anything is saved or run."""

    def __init__(self, parent, account: dict, left_path: str, right_path: str):
        super().__init__(parent)
        self.title(f"Test matching: {account_name(account)}")
        self.configure(bg=C["bg"])
        self.transient(parent.winfo_toplevel())
        self.minsize(900, 560)
        self.events: queue.Queue = queue.Queue()
        self.body = tk.Frame(self, bg=C["bg"], padx=18, pady=16)
        self.body.pack(fill="both", expand=True)
        self.loading = label(self.body, "Reading both reports…", 11, color=C["muted"])
        self.loading.pack(pady=40)
        threading.Thread(target=self._work, args=(copy.deepcopy(account), left_path, right_path), daemon=True).start()
        self.bind("<Escape>", lambda e: self.destroy())
        _center(self, parent.winfo_toplevel())
        self.after(80, self._poll)

    def _work(self, account, left_path, right_path):
        try:
            self.events.put(("done", preview_account(account, left_path, right_path)))
        except Exception as exc:  # never let a preview crash the editor
            self.events.put(("error", f"{type(exc).__name__}: {exc}"))

    def _poll(self):
        try:
            kind, payload = self.events.get_nowait()
        except queue.Empty:
            if self.winfo_exists():
                self.after(80, self._poll)
            return
        self.loading.destroy()
        if kind == "error":
            label(self.body, payload, 10, color=C["err"], wraplength=820, justify="left").pack(anchor="w")
        else:
            self._show(payload)

    def _show(self, p):
        headline = Card(self.body, padx=18, pady=14)
        headline.pack(fill="x", pady=(0, 12))
        if p.left.ok and p.right.ok:
            rate = p.rate
            colour = C["ok"] if rate >= 95 else C["warn"] if rate >= 50 else C["err"]
            label(headline, f"{rate:.1f}%", 22, True, color=colour).pack(side="left", padx=(0, 16))
            ours = p.left.keys.nunique() if p.left.keys is not None else 0
            label(headline, f"of our {ours:,} references are also in their report ({p.matched_keys:,} found).\n"
                            "A low number usually means the match column needs a different extraction rule.",
                  10, color=C["text"], justify="left").pack(side="left")
        else:
            label(headline, "One of the reports could not be prepared. See below.", 11, True, color=C["err"]).pack(anchor="w")

        sides = tk.Frame(self.body, bg=C["bg"])
        sides.pack(fill="both", expand=True)
        sides.columnconfigure((0, 1), weight=1, uniform="side")
        sides.rowconfigure(0, weight=1)
        for col, (sp, only) in enumerate(((p.left, p.left_only), (p.right, p.right_only))):
            self._side_card(sides, sp, only).grid(row=0, column=col, sticky="nsew",
                                                  padx=(0, 6) if col == 0 else (6, 0))
        Btn(self.body, "Close", self.destroy, "primary").pack(anchor="e", pady=(12, 0))

    def _side_card(self, parent, sp, only):
        card = Card(parent, padx=14, pady=12)
        label(card, sp.label, 12, True).pack(anchor="w")
        label(card, os.path.basename(sp.path) or "—", 9, color=C["muted"]).pack(anchor="w")
        if sp.error:
            label(card, sp.error, 10, color=C["err"], wraplength=400, justify="left").pack(anchor="w", pady=(10, 0))
            return card
        facts = [f"{sp.rows_read:,} rows read", f"{sp.rows_kept:,} kept after filters"]
        if sp.empty_keys:
            facts.append(f"{sp.empty_keys:,} with an empty match key")
        if sp.duplicate_keys:
            facts.append(f"{sp.duplicate_keys:,} repeated keys")
        if sp.rejected:
            facts.append(f"{sp.rejected:,} malformed rows set aside")
        label(card, "  ·  ".join(facts), 9, color=C["text"], wraplength=420, justify="left").pack(anchor="w", pady=(8, 8))
        src = " + ".join(sp.origin) or "match column"
        tv = ttk.Treeview(card, columns=("orig", "key"), show="headings", height=min(len(sp.samples), 12) or 1,
                          style="Compact.Treeview")
        tv.heading("orig", text=f"In the report ({src})", anchor="w")
        tv.heading("key", text="Match key", anchor="w")
        tv.column("orig", width=250)
        tv.column("key", width=150)
        for orig, key in sp.samples:
            tv.insert("", "end", values=(orig, key or "(empty)"))
        tv.pack(fill="x")
        if only:
            label(card, "Examples found only in this report:", 9, True, color=C["muted"]).pack(anchor="w", pady=(10, 2))
            label(card, ",  ".join(only), 9, color=C["text"], wraplength=420, justify="left").pack(anchor="w")
        return card


class SideEditor(tk.Frame):
    """Editor for one side (your report or the partner's report) of an account."""

    def __init__(self, parent, mark_dirty):
        super().__init__(parent, bg=C["bg"])
        self.mark_dirty = mark_dirty
        self.side: dict[str, Any] | None = None
        self.vars = {k: tk.StringVar() for k in ("label", "file", "header_row", "key_col", "amount_col", "status_col", "date_col", "default")}
        for v in self.vars.values():
            v.trace_add("write", lambda *a: self.mark_dirty())

        basics = Card(self, padx=18, pady=14)
        basics.pack(fill="x", pady=(0, 12))
        label(basics, "The report file", 11, True).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
        rows = [
            ("Display name", "label", "Name shown in results and summary, e.g. Our side or Their side"),
            ("File name", "file", "Name of the report, without .csv/.xlsx/.xls"),
            ("Header row", "header_row", "Row number that holds the column titles"),
            ("Match column", "key_col", "Unique transaction reference used to pair both sides"),
            ("Amount column", "amount_col", "Column holding the transaction amount"),
            ("Status column", "status_col", "Optional. Leave blank if this report has no status"),
            ("Date column", "date_col", "Optional. Ages exceptions from this date; blank = found automatically"),
        ]
        basics.columnconfigure(1, weight=1)
        for i, (text, key, hint) in enumerate(rows, 1):
            label(basics, text).grid(row=i, column=0, sticky="w", padx=(0, 16), pady=4)
            if key == "header_row":
                w = ttk.Spinbox(basics, from_=1, to=100, textvariable=self.vars[key], width=6)
            else:
                w = ttk.Entry(basics, textvariable=self.vars[key])
            w.grid(row=i, column=1, sticky="ew" if key != "header_row" else "w", pady=4)
            label(basics, hint, 9, color=C["muted"]).grid(row=i, column=2, sticky="w", padx=(14, 0))

        self.filters = self._rule_card("Keep or remove rows (filters)", "Rules are applied top to bottom.", FILTERS, describe_filter)
        self.transforms = self._rule_card("Prepare columns (cleanup)", "Create or clean the match column before comparing. Applied top to bottom.", TRANSFORMS, describe_transform)
        self._status_card()

    # generic list editor card
    def _rule_card(self, title, hint, schema, describe):
        card = Card(self, padx=18, pady=14)
        card.pack(fill="x", pady=(0, 12))
        head = tk.Frame(card, bg=C["card"])
        head.pack(fill="x")
        label(head, title, 11, True).pack(side="left")
        label(card, hint, 9, color=C["muted"]).pack(anchor="w", pady=(0, 6))
        tv = ttk.Treeview(card, columns=("rule",), show="", height=3, style="Compact.Treeview", selectmode="browse")
        tv.column("rule", anchor="w", width=600)
        tv.pack(fill="x")
        bar = tk.Frame(card, bg=C["card"])
        bar.pack(fill="x", pady=(8, 0))
        ctl = {"tv": tv, "schema": schema, "describe": describe, "key": None}
        Btn(bar, "+ Add", lambda: self._rule_edit(ctl, None), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "Edit", lambda: self._rule_edit(ctl, True), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "Remove", lambda: self._rule_remove(ctl), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "↑", lambda: self._rule_move(ctl, -1), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "↓", lambda: self._rule_move(ctl, 1), "ghost", padx=10, pady=5).pack(side="left")
        tv.bind("<Double-1>", lambda e: self._rule_edit(ctl, True))
        return ctl

    def _rules(self, ctl):
        return self.side.setdefault(ctl["key"], [])

    def _refresh_rules(self, ctl):
        tv = ctl["tv"]
        tv.delete(*tv.get_children())
        rules = (self.side or {}).get(ctl["key"]) or []
        for i, r in enumerate(rules):
            tv.insert("", "end", iid=str(i), values=(ctl["describe"](r),))
        tv.configure(height=max(2, min(len(rules), 6)))

    def _rule_edit(self, ctl, editing):
        sel = ctl["tv"].selection()
        rules = self._rules(ctl)
        if editing and not sel:
            messagebox.showinfo("Select a rule", "Click a rule in the list first.", parent=self)
            return
        idx = int(sel[0]) if editing else None
        dlg = RuleDialog(self, "Edit rule" if editing else "Add rule", ctl["schema"], rules[idx] if editing else None)
        if dlg.result:
            if editing:
                rules[idx] = dlg.result
            else:
                rules.append(dlg.result)
            self.mark_dirty()
            self._refresh_rules(ctl)

    def _rule_remove(self, ctl):
        sel = ctl["tv"].selection()
        if sel:
            del self._rules(ctl)[int(sel[0])]
            self.mark_dirty()
            self._refresh_rules(ctl)

    def _rule_move(self, ctl, step):
        sel = ctl["tv"].selection()
        rules = self._rules(ctl)
        if not sel:
            return
        i = int(sel[0])
        j = i + step
        if 0 <= j < len(rules):
            rules[i], rules[j] = rules[j], rules[i]
            self.mark_dirty()
            self._refresh_rules(ctl)
            ctl["tv"].selection_set(str(j))

    def _status_card(self):
        card = Card(self, padx=18, pady=14)
        card.pack(fill="x", pady=(0, 12))
        label(card, "Status mapping", 11, True).pack(anchor="w")
        label(card, "Group the report’s own status words into Success / Failure / Timeout (or any names you like).", 9, color=C["muted"]).pack(anchor="w", pady=(0, 6))
        self.groups = ttk.Treeview(card, columns=("group", "values"), show="headings", height=3, style="Compact.Treeview", selectmode="browse")
        self.groups.heading("group", text="Group", anchor="w")
        self.groups.heading("values", text="Status values in the report", anchor="w")
        self.groups.column("group", width=150, stretch=False)
        self.groups.column("values", width=450)
        self.groups.pack(fill="x")
        self.groups.bind("<Double-1>", lambda e: self._group_edit(True))
        bar = tk.Frame(card, bg=C["card"])
        bar.pack(fill="x", pady=(8, 0))
        Btn(bar, "+ Add", lambda: self._group_edit(False), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "Edit", lambda: self._group_edit(True), "ghost", padx=10, pady=5).pack(side="left")
        Btn(bar, "Remove", self._group_remove, "ghost", padx=10, pady=5).pack(side="left")
        row = tk.Frame(card, bg=C["card"])
        row.pack(fill="x", pady=(10, 0))
        label(row, "Any status not listed counts as").pack(side="left")
        ttk.Entry(row, textvariable=self.vars["default"], width=16).pack(side="left", padx=10)

    def _groups(self):
        rules = self.side.setdefault("status_rules", {})
        return rules.setdefault("groups", {})

    def _refresh_groups(self):
        self.groups.delete(*self.groups.get_children())
        for g, vals in ((self.side or {}).get("status_rules", {}).get("groups") or {}).items():
            self.groups.insert("", "end", iid=g, values=(g, ", ".join(map(str, vals))))
        self.groups.configure(height=max(2, min(len(self.groups.get_children()), 6)))

    def _group_edit(self, editing):
        sel = self.groups.selection()
        groups = self._groups()
        if editing and not sel:
            messagebox.showinfo("Select a group", "Click a group in the list first.", parent=self)
            return
        old = sel[0] if editing else ""
        dlg = GroupDialog(self, old, groups.get(old, []))
        if dlg.result:
            name, vals = dlg.result
            if editing and name != old:
                # keep the order when renaming
                self.side["status_rules"]["groups"] = {(name if k == old else k): v for k, v in groups.items()}
                groups = self._groups()
            groups[name] = vals
            self.mark_dirty()
            self._refresh_groups()

    def _group_remove(self):
        sel = self.groups.selection()
        if sel:
            self._groups().pop(sel[0], None)
            self.mark_dirty()
            self._refresh_groups()

    # data in/out ---------------------------------------------------------------
    def load(self, side: dict):
        self.side = side
        self._loading = True
        # legacy success/timeout/failure lists become ordinary groups (same matching result)
        rules = side.get("status_rules")
        if isinstance(rules, dict):
            for legacy, group in (("success_values", "Success"), ("timeout_values", "Timeout"), ("failure_values", "Failure")):
                if rules.get(legacy):
                    groups = rules.setdefault("groups", {})
                    groups[group] = list(dict.fromkeys(list(groups.get(group, [])) + list(rules.pop(legacy))))
                elif legacy in rules:
                    rules.pop(legacy)
        v = self.vars
        v["label"].set(side.get("label", ""))
        v["file"].set(side.get("file", ""))
        v["header_row"].set(str(side.get("header_row", 1)))
        v["key_col"].set(side.get("key_col", ""))
        v["amount_col"].set(side.get("amount_col", ""))
        v["status_col"].set(side.get("status_col", ""))
        v["date_col"].set(side.get("date_col", ""))
        v["default"].set(str((rules or {}).get("default", "Failure")))
        self.filters["key"], self.transforms["key"] = "filters", "transforms"
        self._refresh_rules(self.filters)
        self._refresh_rules(self.transforms)
        self._refresh_groups()
        self._loading = False

    def commit(self):
        """Write the form fields back into the side dict."""
        if self.side is None:
            return
        v, s = self.vars, self.side
        s["label"] = v["label"].get().strip()
        s["file"] = v["file"].get().strip()
        try:
            s["header_row"] = int(str(v["header_row"].get()).strip())
        except ValueError:
            s["header_row"] = 0          # caught by validation with a clear message
        s["key_col"] = v["key_col"].get().strip()
        s["amount_col"] = v["amount_col"].get().strip()
        status = v["status_col"].get().strip()
        if status:
            s["status_col"] = status
        else:
            s.pop("status_col", None)
        date_col = v["date_col"].get().strip()
        if date_col:
            s["date_col"] = date_col
        else:
            s.pop("date_col", None)
        if "status_rules" in s or status:
            rules = s.setdefault("status_rules", {})
            rules["default"] = v["default"].get().strip() or "Failure"
        for key in ("filters", "transforms"):
            if not s.get(key):
                s.pop(key, None)


class AccountsPage(tk.Frame):
    def __init__(self, parent, on_saved):
        super().__init__(parent, bg=C["bg"])
        self.on_saved = on_saved
        self.path = config_path()
        self.accounts: list[dict] = []
        self.current = -1
        self.dirty = False
        self._build()
        self.reload()

    # layout ----------------------------------------------------------------------
    def _build(self):
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        left = Card(self, padx=14, pady=14, width=250)
        left.grid(row=0, column=0, sticky="ns", padx=(24, 12), pady=(20, 12))
        left.grid_propagate(False)
        label(left, "Accounts", 12, True).pack(anchor="w")
        label(left, "One per payment partner", 9, color=C["muted"]).pack(anchor="w", pady=(0, 8))
        self.listbox = ttk.Treeview(left, columns=("n",), show="", selectmode="browse")
        self.listbox.column("n", width=200)
        self.listbox.pack(fill="both", expand=True)
        self.listbox.bind("<<TreeviewSelect>>", self._on_select)
        bar = tk.Frame(left, bg=C["card"])
        bar.pack(fill="x", pady=(10, 0))
        Btn(bar, "+ New", self.add_account, "primary", padx=12, pady=6).pack(side="left")
        Btn(bar, "Copy", self.duplicate_account, "ghost", padx=10, pady=6).pack(side="left", padx=4)
        Btn(bar, "Delete", self.delete_account, "ghost", padx=10, pady=6).pack(side="left")

        right = tk.Frame(self, bg=C["bg"])
        right.grid(row=0, column=1, sticky="nsew", padx=(0, 24), pady=(20, 12))
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(right, bg=C["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(right, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.form = tk.Frame(self.canvas, bg=C["bg"])
        self.win = self.canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.form.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.win, width=e.width))
        self.canvas.bind("<Enter>", lambda e: self._bind_wheel(True))
        self.canvas.bind("<Leave>", lambda e: self._bind_wheel(False))

        general = Card(self.form, padx=18, pady=14)
        general.pack(fill="x", pady=(0, 12))
        general.columnconfigure(1, weight=1)
        label(general, "About this account", 11, True).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        self.g_vars = {k: tk.StringVar() for k in (
            "name", "folder", "output_prefix", "summary_date_offset_days", "amount_tolerance", "summary_success_values",
            "ems_track_statuses"
        )}
        for v in self.g_vars.values():
            v.trace_add("write", lambda *a: self._touch())
        self.g_vars["name"].trace_add("write", lambda *a: self._live_name())
        for i, (text, key, hint) in enumerate([
            ("Account name", "name", "Shown in the list and in the summary"),
            ("Folder name", "folder", "Sub-folder inside your reports folder that holds both reports"),
            ("Result file prefix", "output_prefix", "Used for the result files, e.g. Account_A_Recon.csv"),
            ("Summary date offset (days)", "summary_date_offset_days", "1 means yesterday; 2 means two days ago"),
            ("Amount tolerance", "amount_tolerance", "Matched pairs differing by more than this are flagged. 0 = exact"),
            ("Success statuses for summary", "summary_success_values", "Used only when a side has no status mapping"),
            ("Track exceptions for", "ems_track_statuses", "Status groups worth chasing when one-sided, e.g. Success. Others are expected"),
        ], 1):
            label(general, text).grid(row=i, column=0, sticky="w", padx=(0, 16), pady=4)
            ttk.Entry(general, textvariable=self.g_vars[key]).grid(row=i, column=1, sticky="ew", pady=4)
            label(general, hint, 9, color=C["muted"]).grid(row=i, column=2, sticky="w", padx=(14, 0))

        from .theme import Segmented
        self.switch_row = tk.Frame(self.form, bg=C["bg"])
        self.switch = Segmented(self.switch_row, ["Our side", "Their side"], self._switch_side, bg=C["bg"])
        self.switch.pack(side="left")
        Btn(self.switch_row, "🔍  Test matching on real files…", self.test_matching, "secondary", padx=12, pady=6).pack(side="right")
        self.switch_row.pack(fill="x", pady=(0, 8))
        self.editors = {"left": SideEditor(self.form, self._touch), "right": SideEditor(self.form, self._touch)}
        self.editors["left"].pack(fill="x")

        self.empty = label(self.form, "No accounts yet. Click “+ New” to create one.", 11, color=C["muted"])

        # footer
        foot = Card(self, padx=16, pady=10)
        foot.grid(row=1, column=0, columnspan=2, sticky="ew", padx=24, pady=(0, 18))
        self.dirty_label = label(foot, "", 10, color=C["warn"])
        self.dirty_label.pack(side="left")
        Btn(foot, "Save changes", self.save, "primary").pack(side="right")
        self.discard_btn = Btn(foot, "Discard changes", self.reload, "secondary")
        self.discard_btn.pack(side="right", padx=8)
        Btn(foot, "Advanced…", self.open_raw, "ghost").pack(side="right")
        Btn(foot, "Reset to defaults…", self.reset_defaults, "ghost").pack(side="right")

    def _bind_wheel(self, on):
        if on:
            self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-e.delta / 120), "units"))
            self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-2, "units"))
            self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(2, "units"))
        else:
            for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                self.canvas.unbind_all(ev)

    # state -------------------------------------------------------------------------
    def _touch(self):
        if getattr(self, "_filling", False):
            return
        self._set_dirty(True)

    def _live_name(self):
        if getattr(self, "_filling", False) or not (0 <= self.current < len(self.accounts)):
            return
        shown = self.g_vars["name"].get().strip() or "(unnamed)"
        if self.listbox.exists(str(self.current)):
            self.listbox.item(str(self.current), values=(shown,))

    def _set_dirty(self, flag):
        self.dirty = flag
        self.dirty_label.configure(text="● You have unsaved changes" if flag else "")

    def reload(self):
        """(Re)load the account list from disk, dropping unsaved edits."""
        try:
            with open(self.path, "r", encoding="utf-8-sig") as fh:
                raw = parse_config_text(fh.read())
            self.accounts = copy.deepcopy(raw.get("accounts", []))
            self.load_error = ""
        except FileNotFoundError:
            self.accounts, self.load_error = [], ""
        except (OSError, ValueError) as exc:
            self.accounts, self.load_error = [], str(exc)
        self.current = -1
        self._refresh_list()
        self._set_dirty(False)
        if self.accounts:
            self.listbox.selection_set("0")
        else:
            self._show_form(False)
            if self.load_error:
                messagebox.showwarning("Settings problem", f"The settings file could not be read:\n\n{self.load_error}\n\nUse “Advanced…” to repair it, or “Reset to defaults…”.", parent=self)

    def _refresh_list(self, keep=None):
        self.listbox.delete(*self.listbox.get_children())
        for i, a in enumerate(self.accounts):
            self.listbox.insert("", "end", iid=str(i), values=(account_name(a),))
        if keep is not None and 0 <= keep < len(self.accounts):
            self._selecting = True
            self.listbox.selection_set(str(keep))
            self._selecting = False

    def _show_form(self, visible):
        general = self.form.winfo_children()[0]
        for w in (general, self.switch_row, *self.editors.values()):
            w.pack_forget()
        self.empty.pack_forget()
        if visible:
            general.pack(fill="x", pady=(0, 12))
            self.switch_row.pack(fill="x", pady=(0, 8))
            self._switch_side(self.switch.value)
        else:
            self.empty.pack(pady=40)

    def _switch_side(self, name):
        key = "left" if name == "Our side" else "right"
        for k, e in self.editors.items():
            e.pack_forget()
        self.editors[key].pack(fill="x")
        self.canvas.yview_moveto(0)

    def _commit(self):
        """Copy the form into the selected account dict."""
        if not (0 <= self.current < len(self.accounts)):
            return
        acc = self.accounts[self.current]
        for k, var in self.g_vars.items():
            val = var.get().strip()
            if k == "summary_date_offset_days":
                try:
                    acc[k] = int(val)
                except ValueError:
                    acc[k] = -1  # validation will show a clear error on Save
                continue
            if k == "amount_tolerance":
                if not val:
                    acc.pop(k, None)
                    continue
                try:
                    acc[k] = float(val) if "." in val else int(val)
                except ValueError:
                    acc[k] = -1  # validation will show a clear error on Save
                continue
            if k == "summary_success_values":
                values = [item.strip() for item in val.split(",") if item.strip()]
                if values:
                    acc[k] = values
                else:
                    acc.pop(k, None)
                continue
            if k == "ems_track_statuses":
                values = [item.strip() for item in val.split(",") if item.strip()]
                if values and [v.lower() for v in values] != ["success"]:
                    acc[k] = values
                else:
                    acc.pop(k, None)
                continue
            if val:
                acc[k] = val
            else:
                acc.pop(k, None)
        for e in self.editors.values():
            e.commit()

    def _on_select(self, _event=None):
        if getattr(self, "_selecting", False):
            return
        sel = self.listbox.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx == self.current:
            return
        self._commit()
        self.current = idx
        self._fill(idx)

    def _fill(self, idx):
        self._filling = True
        acc = self.accounts[idx]
        for k, var in self.g_vars.items():
            if k == "summary_date_offset_days":
                var.set(str(acc.get(k, 1)))
            elif k == "amount_tolerance":
                var.set(str(acc.get(k, 0)))
            elif k == "summary_success_values":
                defaults = ["success", "complete", "0", "completed", "successful"]
                var.set(", ".join(map(str, acc.get(k, defaults))))
            elif k == "ems_track_statuses":
                var.set(", ".join(map(str, acc.get(k, ["Success"]))))
            else:
                var.set(str(acc.get(k, "")))
        for key in ("left", "right"):
            self.editors[key].load(acc.setdefault(key, {"label": "", "file": "", "header_row": 1, "key_col": "", "amount_col": ""}))
        self._filling = False
        self._show_form(True)

    # account list actions -----------------------------------------------------------
    def _new_account(self, name="New account"):
        return {
            "name": name, "folder": name, "output_prefix": name,
            "summary_date_offset_days": 1,
            "summary_success_values": ["success", "complete", "0", "completed", "successful"],
            "left": {"label": "Our side", "file": "our_report", "header_row": 1, "key_col": "", "amount_col": "AMOUNT", "status_col": "status",
                     "status_rules": {"groups": {"Success": ["success"], "Timeout": ["time out"], "Failure": ["failure"]}, "default": "Failure"}},
            "right": {"label": "Their side", "file": "their_report", "header_row": 1, "key_col": "", "amount_col": ""},
        }

    def _unique_name(self, base):
        names = {account_name(a).lower() for a in self.accounts}
        name, n = base, 2
        while name.lower() in names:
            name, n = f"{base} {n}", n + 1
        return name

    def add_account(self):
        self._commit()
        self.accounts.append(self._new_account(self._unique_name("New account")))
        self.current = -1
        self._refresh_list()
        self.listbox.selection_set(str(len(self.accounts) - 1))
        self._set_dirty(True)

    def duplicate_account(self):
        self._commit()
        if not (0 <= self.current < len(self.accounts)):
            return
        clone = copy.deepcopy(self.accounts[self.current])
        name = self._unique_name(account_name(clone) + " copy")
        clone["name"] = clone["output_prefix"] = name
        self.accounts.append(clone)
        self.current = -1
        self._refresh_list()
        self.listbox.selection_set(str(len(self.accounts) - 1))
        self._set_dirty(True)

    def delete_account(self):
        if not (0 <= self.current < len(self.accounts)):
            return
        name = account_name(self.accounts[self.current])
        if not messagebox.askyesno("Delete account", f"Delete “{name}” from the settings?\n\nYour report files are not touched.", parent=self):
            return
        del self.accounts[self.current]
        self.current = -1
        self._refresh_list()
        self._set_dirty(True)
        if self.accounts:
            self.listbox.selection_set("0")
        else:
            self._show_form(False)

    def test_matching(self):
        """Run the current (unsaved) settings against the real report files."""
        self._commit()
        if not (0 <= self.current < len(self.accounts)):
            return
        account = self.accounts[self.current]
        root = (load_settings().get("reports_folder") or "").strip()
        left, right = precheck.find_files(account, root) if root and os.path.isdir(root) else ("", "")
        for key, current in (("left", left), ("right", right)):
            if current:
                continue
            which = "our" if key == "left" else "their"
            chosen = filedialog.askopenfilename(
                parent=self, title=f"Choose {which} report for {account_name(account)}",
                filetypes=[("Reports", "*.csv *.xlsx *.xls"), ("All files", "*.*")])
            if not chosen:
                return
            if key == "left":
                left = chosen
            else:
                right = chosen
        PreviewDialog(self, account, left, right)

    # save / advanced -----------------------------------------------------------------
    def save(self) -> bool:
        self._commit()
        try:
            validate_accounts(self.accounts)
        except ValueError as exc:
            messagebox.showerror("Please fix these first", str(exc), parent=self)
            return False
        try:
            save_config(AppConfig(self.accounts), str(self.path))
        except OSError as exc:
            messagebox.showerror("Could not save", str(exc), parent=self)
            return False
        self._refresh_list(self.current)
        self._set_dirty(False)
        self.on_saved()
        return True

    def open_raw(self):
        if self.dirty and not self.save():
            return
        if RawDialog(self, self.path).result:
            self.reload()
            self.on_saved()

    def reset_defaults(self):
        if messagebox.askyesno("Reset to defaults", "Replace all accounts with the ones that came with the app?\n\nYour current settings are kept as a backup file in the settings folder.", parent=self):
            reset_config_to_default()
            self.reload()
            self.on_saved()

    def confirm_leave(self) -> bool:
        """Return True if it is fine to leave this page."""
        if not self.dirty:
            return True
        answer = messagebox.askyesnocancel("Unsaved changes", "Save your changes to the accounts first?", parent=self)
        if answer is None:
            return False
        if answer:
            return self.save()
        self.reload()
        return True
