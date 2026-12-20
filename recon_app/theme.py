"""Look and feel: colours, fonts and small flat widgets (pure Tk, no extra packages)."""
from __future__ import annotations

import sys
import tkinter as tk
from tkinter import ttk

C = {
    "bg": "#F3F5F9", "card": "#FFFFFF", "border": "#E1E6EF", "text": "#1B2433", "muted": "#667085",
    "primary": "#2563EB", "primary_hover": "#1D4ED8", "primary_soft": "#E8EFFE",
    "ok": "#15803D", "ok_soft": "#E7F6EC", "warn": "#B45309", "warn_soft": "#FEF3C7",
    "err": "#B91C1C", "err_soft": "#FDECEC", "row_alt": "#F8FAFD", "sel": "#E8EFFE",
}
FONT = "Segoe UI" if sys.platform.startswith("win") else "Helvetica"


def font(size=10, bold=False):
    return (FONT, size, "bold" if bold else "normal")


def enable_dpi_awareness():
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


def ui_scale(root: tk.Misc) -> float:
    """Display scaling relative to 96 DPI (1.0, 1.25, 1.5 ...)."""
    try:
        return max(root.winfo_fpixels("1i") / 96.0, 1.0)
    except tk.TclError:
        return 1.0


def apply_theme(root: tk.Misc):
    style = ttk.Style(root)
    scale = ui_scale(root)
    style.theme_use("clam")
    root.configure(bg=C["bg"])
    style.configure(".", font=font(10), background=C["bg"], foreground=C["text"])
    style.configure("TEntry", fieldbackground="#FFFFFF", bordercolor=C["border"], lightcolor=C["border"],
                    darkcolor=C["border"], padding=(8, 6), foreground=C["text"])
    style.map("TEntry", bordercolor=[("focus", C["primary"])], lightcolor=[("focus", C["primary"])],
              darkcolor=[("focus", C["primary"])])
    style.configure("TCombobox", fieldbackground="#FFFFFF", bordercolor=C["border"], lightcolor=C["border"],
                    darkcolor=C["border"], padding=(8, 5), arrowsize=14)
    style.map("TCombobox", fieldbackground=[("readonly", "#FFFFFF")], bordercolor=[("focus", C["primary"])])
    style.configure("TSpinbox", fieldbackground="#FFFFFF", bordercolor=C["border"], lightcolor=C["border"],
                    darkcolor=C["border"], padding=(8, 5), arrowsize=12)
    style.configure("Treeview", background="#FFFFFF", fieldbackground="#FFFFFF", foreground=C["text"],
                    rowheight=int(32 * scale), borderwidth=0, font=font(10))
    style.configure("Treeview.Heading", background="#F3F5F9", foreground=C["muted"], font=font(9, True),
                    relief="flat", padding=(8, 8), borderwidth=0)
    style.map("Treeview.Heading", background=[("active", "#F3F5F9")])
    style.map("Treeview", background=[("selected", C["sel"])], foreground=[("selected", C["text"])])
    style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    style.configure("Compact.Treeview", rowheight=int(30 * scale))
    style.configure("Horizontal.TProgressbar", troughcolor="#E6EAF2", background=C["primary"],
                    bordercolor="#E6EAF2", lightcolor=C["primary"], darkcolor=C["primary"], thickness=10)
    style.configure("Vertical.TScrollbar", troughcolor=C["bg"], background="#CBD2E0", bordercolor=C["bg"],
                    arrowcolor=C["bg"], relief="flat", arrowsize=10)
    style.map("Vertical.TScrollbar", background=[("active", "#AEB8CC")])
    style.configure("Card.TCheckbutton", background=C["card"], font=font(10))
    style.configure("Bar.TCheckbutton", background=C["card"], font=font(10), foreground=C["text"])
    style.map("Bar.TCheckbutton", background=[("active", C["card"])],
              indicatorbackground=[("selected", C["primary"]), ("!selected", "#FFFFFF")],
              indicatorforeground=[("selected", "#FFFFFF")])
    style.configure("Bar.TCheckbutton", indicatorsize=16, indicatormargin=(0, 0, 8, 0))
    root.option_add("*TCombobox*Listbox.font", font(10))
    root.option_add("*TCombobox*Listbox.selectBackground", C["primary"])


class Card(tk.Frame):
    """White rounded-look panel with a hairline border."""

    def __init__(self, parent, **kw):
        kw.setdefault("bg", C["card"])
        super().__init__(parent, highlightbackground=C["border"], highlightthickness=1, bd=0, **kw)


def label(parent, text="", size=10, bold=False, color=None, **kw):
    kw.setdefault("bg", parent.cget("bg"))
    return tk.Label(parent, text=text, font=font(size, bold), fg=color or C["text"], anchor=kw.pop("anchor", "w"), **kw)


class Btn(tk.Label):
    """Flat button. kind: primary | secondary | ghost | danger."""
    KINDS = {
        "primary": ("#FFFFFF", C["primary"], C["primary_hover"]),
        "secondary": (C["text"], "#FFFFFF", "#EEF1F7"),
        "ghost": (C["primary"], None, C["primary_soft"]),
        "danger": ("#FFFFFF", C["err"], "#991B1B"),
    }

    def __init__(self, parent, text, command=None, kind="secondary", width=None, size=10, padx=16, pady=8):
        self.kind, self.command, self.enabled = kind, command, True
        fg, bg, self._hover = self.KINDS[kind]
        self._fg, self._bg = fg, bg or parent.cget("bg")
        super().__init__(parent, text=text, font=font(size, True if kind in ("primary", "danger") else False),
                         fg=fg, bg=self._bg, padx=padx, pady=pady, cursor="hand2", takefocus=True,
                         highlightthickness=1, highlightbackground=C["border"] if kind == "secondary" else self._bg,
                         highlightcolor=C["primary"], width=width or 0)
        self.bind("<Enter>", lambda e: self.enabled and self.configure(bg=self._hover))
        self.bind("<Leave>", lambda e: self.configure(bg=self._bg if self.enabled else self._disabled_bg()))
        self.bind("<ButtonRelease-1>", self._click)
        self.bind("<Return>", self._click)
        self.bind("<space>", self._click)

    def _disabled_bg(self):
        return "#E6EAF2" if self.kind in ("primary", "danger") else self._bg

    def _click(self, _event=None):
        if self.enabled and self.command:
            self.command()

    def set_enabled(self, enabled: bool):
        self.enabled = enabled
        if enabled:
            self.configure(fg=self._fg, bg=self._bg, cursor="hand2")
        else:
            self.configure(fg="#9AA5B8", bg=self._disabled_bg(), cursor="arrow")


class Segmented(tk.Frame):
    """Pill-style switcher: Segmented(parent, ["Run", "Accounts"], on_change)."""

    def __init__(self, parent, options, on_change, bg=None):
        super().__init__(parent, bg=bg or parent.cget("bg"))
        self.on_change, self.buttons, self.value = on_change, {}, None
        for name in options:
            b = tk.Label(self, text=name, font=font(10, True), padx=18, pady=7, cursor="hand2")
            b.pack(side="left", padx=2)
            b.bind("<Button-1>", lambda e, n=name: self.select(n))
            self.buttons[name] = b
        self.select(options[0], notify=False)

    def select(self, name, notify=True):
        self.value = name
        for n, b in self.buttons.items():
            if n == name:
                b.configure(bg=C["primary_soft"], fg=C["primary"])
            else:
                b.configure(bg=self.cget("bg"), fg=C["muted"])
        if notify:
            self.on_change(name)
