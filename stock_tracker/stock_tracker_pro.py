"""
Stock Portfolio Tracker PRO  (v2)
---------------------------------
Needs these files in the SAME folder:  stock_tracker_pro.py, tracker_core.py, report_pdf.py
Reads/writes the same portfolio.xlsx as before (old data works; new columns/sheets are added automatically).

Install once (Command Prompt):
    py -m pip install customtkinter openpyxl
Optional:
    py -m pip install reportlab      (PDF statements)
    py -m pip install yfinance       (online price fetch)

Run:  py stock_tracker_pro.py     (rename to .pyw to hide the console window)
"""
import os
import sys
import csv
import math
import calendar
import subprocess
import threading
import webbrowser
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime

try:
    import customtkinter as ctk
    import tracker_core as core
    import sitefinder
    import syncer
    from tracker_core import (APP_DIR, EXCEL_FILE, DATE_FMT, TYPES, FLOW_TYPES, CF_HEADERS, CLOUDS_HEADERS,
                              num, fmt_qty, fmt_num, date_ok)
except Exception as import_error:  # pragma: no cover
    try:
        _r = tk.Tk()
        _r.withdraw()
        messagebox.showerror(
            "Stock Tracker - Startup Error",
            "A required library or file is missing.\n\n"
            f"Details: {import_error}\n\n"
            "Make sure tracker_core.py and report_pdf.py are in the same folder, then run:\n"
            "py -m pip install customtkinter openpyxl")
        _r.destroy()
    except Exception:
        pass
    raise

TYPE_HINTS = {
    "BUY": "Shares bought. Invoice total = qty × price + fees.",
    "SELL": "Shares sold. Invoice total = qty × price − fees. Realized P/L uses the average cost.",
    "BONUS": "Free bonus shares – enter the number of free shares in Quantity.",
    "STOCK DIVIDEND": "Free dividend shares – enter the number of free shares in Quantity.",
    "CASH DIVIDEND": "Cash received – enter it as Invoice Total (or Quantity × Price).",
    "RIGHTS": "Rights subscription – shares added and cost increased by the invoice.",
    "SPLIT": "Enter Action Ratio, e.g. 2:1 doubles your shares, 1:2 halves them.",
}

# ═══════════════════════════════════════════════════════════════════════
#  THEME
# ═══════════════════════════════════════════════════════════════════════
FONT = "Segoe UI"
PALETTE = {
    "bg": ("#F3F5F9", "#0D1117"), "surface": ("#FFFFFF", "#161B22"), "surface2": ("#F1F4F9", "#1C232D"),
    "border": ("#E2E8F0", "#2A3340"), "text": ("#0F172A", "#E6EDF3"), "muted": ("#64748B", "#8B98A9"),
    "accent": ("#4F46E5", "#6366F1"), "accent_hover": ("#4338CA", "#818CF8"),
    "accent_soft": ("#E0E7FF", "#272F5A"), "green": ("#15803D", "#4ADE80"), "red": ("#B91C1C", "#F87171"),
    "amber": ("#B45309", "#FBBF24"), "sidebar": ("#0F172A", "#0A0E14"), "sidebar_hover": ("#1E293B", "#161D27"),
    "sidebar_text": ("#CBD5E1", "#9AA7B8"), "danger_soft": ("#FEE2E2", "#3B1D22"),
    "warn_soft": ("#FEF3C7", "#3A2F12"),
}
CHART_COLORS = ["#6366F1", "#22C55E", "#F59E0B", "#EC4899", "#06B6D4", "#A855F7", "#EF4444", "#84CC16"]
C_GREEN, C_RED, C_BLUE = "#22C55E", "#EF4444", "#6366F1"

PRIV = {"on": False}          # privacy mode: hide amounts on screen


def C(name):
    return PALETTE[name]


def pc(name):
    return PALETTE[name][1 if ctk.get_appearance_mode() == "Dark" else 0]


def F(size=12, weight="normal"):
    return ctk.CTkFont(family=FONT, size=size, weight=weight)


# amounts respect privacy mode
def money(v):
    return "••••" if PRIV["on"] else core.money(v)


def pct(v):
    return "••" if PRIV["on"] else core.pct(v)


def short(v):
    return "" if PRIV["on"] else core.short(v)


def mv(v):
    return "••••" if PRIV["on"] else f"{v:,.2f}"


def pl_tag(v):
    v = num(v)
    return "profit" if v > 0 else ("loss" if v < 0 else "")


def open_path(p):
    try:
        if hasattr(os, "startfile"):
            os.startfile(p)
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception as e:
        messagebox.showerror("Open", str(e))


def merge_months(*dicts):
    out = {}
    for d in dicts:
        for k, m in d.items():
            t = out.setdefault(k, {"buy": 0.0, "sell": 0.0, "realized": 0.0, "dividends": 0.0, "profit": 0.0})
            for f in t:
                t[f] += m.get(f, 0.0)
    return out


# ═══════════════════════════════════════════════════════════════════════
#  UI COMPONENTS
# ═══════════════════════════════════════════════════════════════════════
def apply_tree_style():
    s = ttk.Style()
    try:
        s.theme_use("clam")
    except Exception:
        pass
    s.configure("Pro.Treeview", background=pc("surface"), fieldbackground=pc("surface"),
                foreground=pc("text"), rowheight=32, borderwidth=0, font=(FONT, 10))
    s.configure("Pro.Treeview.Heading", background=pc("surface2"), foreground=pc("muted"),
                font=(FONT, 9, "bold"), relief="flat", padding=(8, 9), borderwidth=0)
    s.map("Pro.Treeview", background=[("selected", pc("accent_soft"))], foreground=[("selected", pc("text"))])
    s.map("Pro.Treeview.Heading", background=[("active", pc("border"))])
    try:
        s.layout("Pro.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    except Exception:
        pass


def sort_value(v):
    if isinstance(v, (bool, int, float)):
        return (0, float(v))
    if v in (None, ""):
        return (-1, 0.0)
    return (1, str(v).casefold())


def cell_text(kind, v):
    if kind == "money":
        return "—" if v in (None, "") else money(v)
    if kind == "pct":
        return "—" if v in (None, "") else pct(v)
    if kind == "qty":
        return fmt_qty(v) if v not in (None, "") else ""
    if kind == "price":
        return "—" if v in (None, "") else fmt_num(v, 4)
    if kind == "int":
        return "" if v in (None, "") else f"{int(num(v))}"
    return "" if v is None else str(v)


class DataTable(ctk.CTkFrame):
    """Sortable / filterable table, zebra rows, totals row, column chooser, CSV export."""

    def __init__(self, master, columns, tag_fn=None, on_open=None, on_delete=None, height=14,
                 table_id=None, prefs=None):
        super().__init__(master, fg_color=C("surface"), corner_radius=14, border_width=1, border_color=C("border"))
        self.columns = columns  # (key, label, width, kind)
        self.tag_fn, self.on_open = tag_fn, on_open
        self.rows, self.footer = [], None
        self.filter_fn = None
        self.sort_key, self.sort_desc = None, False
        self.table_id, self.prefs = table_id, prefs
        self.hidden = set()
        self._map = {}
        keys = [c[0] for c in columns]
        self.tree = ttk.Treeview(self, columns=keys, show="headings", style="Pro.Treeview",
                                 height=height, selectmode="browse")
        for key, label, width, kind in columns:
            self.tree.heading(key, text=label, command=lambda k=key: self.sort_by(k))
            self.tree.column(key, width=width, minwidth=40, anchor="w" if kind == "text" else "e", stretch=True)
        vs = ctk.CTkScrollbar(self, command=self.tree.yview)
        hs = ctk.CTkScrollbar(self, orientation="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        hs.pack(side="bottom", fill="x", padx=8, pady=(0, 6))
        vs.pack(side="right", fill="y", pady=8, padx=(0, 4))
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        self.tree.tag_configure("odd", background=pc("surface2"))
        self.tree.tag_configure("profit", foreground=pc("green"))
        self.tree.tag_configure("loss", foreground=pc("red"))
        self.tree.tag_configure("warn", foreground=pc("amber"))
        self.tree.tag_configure("total", background=pc("accent_soft"), font=(FONT, 10, "bold"))
        self.tree.bind("<Double-1>", lambda e: self._open())
        self.tree.bind("<Return>", lambda e: self._open())
        if on_delete:
            self.tree.bind("<Delete>", lambda e: on_delete())
        if table_id and prefs is not None:
            self.set_hidden(prefs.get("hidden_cols", {}).get(table_id, []))

    def set_hidden(self, hidden):
        self.hidden = {h for h in hidden if h in [c[0] for c in self.columns]}
        vis = [c[0] for c in self.columns if c[0] not in self.hidden] or [self.columns[0][0]]
        try:
            self.tree.configure(displaycolumns=vis)
        except Exception:
            pass

    def choose_columns(self):
        ColumnsDialog(self.winfo_toplevel(), self)

    def _open(self):
        if self.on_open and self.selected():
            self.on_open()

    def set_rows(self, rows, footer=None):
        self.rows, self.footer = rows, footer
        self.render()

    def sort_by(self, key):
        if self.sort_key == key:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_key, self.sort_desc = key, False
        for k, label, _w, _kind in self.columns:
            arrow = (" ▼" if self.sort_desc else " ▲") if k == key else ""
            self.tree.heading(k, text=label + arrow)
        self.render()

    def _visible(self):
        rows = [r for r in self.rows if self.filter_fn is None or self.filter_fn(r)]
        if self.sort_key:
            rows.sort(key=lambda r: sort_value(r.get(self.sort_key)), reverse=self.sort_desc)
        return rows

    def render(self):
        self.tree.delete(*self.tree.get_children())
        self._map = {}
        for i, r in enumerate(self._visible()):
            vals = [cell_text(kind, r.get(key)) for key, _l, _w, kind in self.columns]
            tags = []
            if i % 2:
                tags.append("odd")
            if self.tag_fn:
                t = self.tag_fn(r)
                if t:
                    tags.append(t)
            iid = str(i)
            self._map[iid] = r
            self.tree.insert("", "end", iid=iid, values=vals, tags=tuple(tags))
        if self.footer:
            self.tree.insert("", "end", iid="footer", values=self.footer, tags=("total",))

    def selected(self):
        sel = self.tree.selection()
        return self._map.get(sel[0]) if sel else None

    def export_csv(self, filename):
        path = filedialog.asksaveasfilename(title="Export as CSV", defaultextension=".csv", initialfile=filename,
                                            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if not path:
            return False
        try:
            cols = [c for c in self.columns if c[0] not in self.hidden]
            with open(path, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh)
                w.writerow([c[1] for c in cols])
                for r in self._visible():
                    w.writerow([cell_text(k, r.get(key)) for key, _l, _w, k in cols])
                if self.footer:
                    w.writerow(self.footer)
            return path
        except Exception as e:
            messagebox.showerror("Export CSV", str(e))
            return False


class ColumnsDialog(ctk.CTkToplevel):
    def __init__(self, master, table):
        super().__init__(master)
        self.title("Choose columns")
        self.configure(fg_color=C("bg"))
        self.resizable(False, False)
        self.table = table
        self.vars = {}
        wrap = ctk.CTkFrame(self, fg_color=C("surface"), corner_radius=16, border_width=1, border_color=C("border"))
        wrap.pack(fill="both", expand=True, padx=14, pady=14)
        ctk.CTkLabel(wrap, text="Visible columns", font=F(16, "bold"), text_color=C("text")).pack(
            anchor="w", padx=18, pady=(16, 6))
        grid = ctk.CTkFrame(wrap, fg_color="transparent")
        grid.pack(padx=18, pady=4)
        for i, (key, label, _w, _k) in enumerate(table.columns):
            var = tk.BooleanVar(value=key not in table.hidden)
            self.vars[key] = var
            ctk.CTkCheckBox(grid, text=label, variable=var, font=F(12)).grid(row=i // 2, column=i % 2, sticky="w",
                                                                              padx=10, pady=4)
        bar = ctk.CTkFrame(wrap, fg_color="transparent")
        bar.pack(anchor="e", padx=18, pady=(10, 16))
        ctk.CTkButton(bar, text="Cancel", width=90, fg_color=C("surface2"), hover_color=C("border"),
                      text_color=C("text"), command=self.destroy).pack(side="left", padx=6)
        ctk.CTkButton(bar, text="Apply", width=100, fg_color=C("accent"), hover_color=C("accent_hover"),
                      command=self.apply).pack(side="left")
        self.transient(master)
        self.after(120, lambda: (self.grab_set(), self.lift()))

    def apply(self):
        hidden = [k for k, v in self.vars.items() if not v.get()]
        self.table.set_hidden(hidden)
        t = self.table
        if t.table_id and t.prefs is not None:
            t.prefs.setdefault("hidden_cols", {})[t.table_id] = hidden
            core.save_settings(t.prefs)
        self.destroy()


class DatePicker(ctk.CTkToplevel):
    """Small month calendar. Click a day to fill the date field."""

    def __init__(self, master, var):
        super().__init__(master)
        self.title("Pick a date")
        self.configure(fg_color=C("bg"))
        self.resizable(False, False)
        self.var, self.parent = var, master
        try:
            d = datetime.strptime(var.get().strip(), DATE_FMT)
        except Exception:
            d = datetime.now()
        self.year, self.month, self.sel = d.year, d.month, d.day
        self.body = ctk.CTkFrame(self, fg_color=C("surface"), corner_radius=14, border_width=1,
                                 border_color=C("border"))
        self.body.pack(padx=10, pady=10)
        self.draw()
        self.transient(master)
        self.after(100, self._modal)

    def _modal(self):
        try:
            self.grab_set()
            self.lift()
        except Exception:
            pass

    def shift(self, delta):
        m = self.month - 1 + delta
        self.year += m // 12
        self.month = m % 12 + 1
        self.draw()

    def draw(self):
        for w in self.body.winfo_children():
            w.destroy()
        head = ctk.CTkFrame(self.body, fg_color="transparent")
        head.grid(row=0, column=0, columnspan=7, pady=(10, 4), padx=8, sticky="ew")
        ctk.CTkButton(head, text="◀", width=34, height=30, fg_color=C("surface2"), text_color=C("text"),
                      hover_color=C("border"), command=lambda: self.shift(-1)).pack(side="left")
        ctk.CTkLabel(head, text=f"{calendar.month_name[self.month]} {self.year}", font=F(13, "bold"),
                     text_color=C("text"), width=170).pack(side="left", padx=6)
        ctk.CTkButton(head, text="▶", width=34, height=30, fg_color=C("surface2"), text_color=C("text"),
                      hover_color=C("border"), command=lambda: self.shift(1)).pack(side="left")
        for i, name in enumerate(("Mo", "Tu", "We", "Th", "Fr", "Sa", "Su")):
            ctk.CTkLabel(self.body, text=name, font=F(10, "bold"), text_color=C("muted")).grid(row=1, column=i, pady=2)
        for r, week in enumerate(calendar.monthcalendar(self.year, self.month), start=2):
            for c, day in enumerate(week):
                if day:
                    ctk.CTkButton(self.body, text=str(day), width=38, height=30, corner_radius=8,
                                  fg_color=C("accent") if day == self.sel else "transparent",
                                  text_color="#FFFFFF" if day == self.sel else C("text"),
                                  hover_color=C("accent_soft"),
                                  command=lambda d=day: self.pick(d)).grid(row=r, column=c, padx=2, pady=2)
        ctk.CTkButton(self.body, text="Today", height=28, fg_color=C("surface2"), text_color=C("text"),
                      hover_color=C("border"), command=self.today).grid(row=9, column=0, columnspan=7, pady=(4, 10))

    def today(self):
        t = datetime.now()
        self.finish(t.strftime(DATE_FMT))

    def pick(self, day):
        self.finish(f"{self.year}-{self.month:02d}-{day:02d}")

    def finish(self, value):
        self.var.set(value)
        self.destroy()
        try:
            self.parent.grab_set()
        except Exception:
            pass


class FormDialog(ctk.CTkToplevel):
    """Modal form. fields: dict(name,label,kind=entry|combo|readonly|date,values,span,placeholder)."""

    def __init__(self, master, title, fields, initial, on_submit, live=None, submit_text="Save",
                 again_text=None, on_again=None):
        super().__init__(master)
        self.title(title)
        self.configure(fg_color=C("bg"))
        self.resizable(False, False)
        self.on_submit, self.live, self.on_again = on_submit, live, on_again
        self.vars, self.widgets, self._busy = {}, {}, False
        wrap = ctk.CTkFrame(self, fg_color=C("surface"), corner_radius=16, border_width=1, border_color=C("border"))
        wrap.pack(fill="both", expand=True, padx=14, pady=14)
        ctk.CTkLabel(wrap, text=title, font=F(18, "bold"), text_color=C("text")).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=20, pady=(18, 4))
        self.hint = ctk.CTkLabel(wrap, text="", font=F(11), text_color=C("muted"), wraplength=470, justify="left")
        self.hint.grid(row=1, column=0, columnspan=2, sticky="w", padx=20, pady=(0, 8))
        row, colidx = 2, 0
        for f in fields:
            name = f["name"]
            var = tk.StringVar(value=str(initial.get(name, "") if initial.get(name) is not None else ""))
            self.vars[name] = var
            span = f.get("span", 1)
            if span == 2 and colidx == 1:
                row += 1
                colidx = 0
            cell = ctk.CTkFrame(wrap, fg_color="transparent")
            cell.grid(row=row, column=colidx, columnspan=span, sticky="ew", padx=20, pady=5)
            ctk.CTkLabel(cell, text=f["label"], font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
            width = 470 if span == 2 else 225
            kind = f.get("kind", "entry")
            if kind == "combo":
                w = ctk.CTkComboBox(cell, values=f.get("values", []), variable=var, width=width, height=36,
                                    state=f.get("state", "readonly"), font=F(12), fg_color=C("surface2"),
                                    border_color=C("border"), button_color=C("border"), dropdown_font=F(12))
                w.pack(anchor="w", pady=(2, 0))
            elif kind == "date":
                line = ctk.CTkFrame(cell, fg_color="transparent")
                line.pack(anchor="w", pady=(2, 0))
                w = ctk.CTkEntry(line, textvariable=var, width=width - 44, height=36, font=F(12),
                                 fg_color=C("surface2"), border_color=C("border"))
                w.pack(side="left")
                ctk.CTkButton(line, text="📅", width=38, height=36, fg_color=C("surface2"), hover_color=C("border"),
                              text_color=C("text"), command=lambda v=var: DatePicker(self, v)).pack(
                    side="left", padx=(6, 0))
            else:
                w = ctk.CTkEntry(cell, textvariable=var, width=width, height=36, font=F(12),
                                 fg_color=C("surface2"), border_color=C("border"),
                                 placeholder_text=f.get("placeholder", ""),
                                 state="readonly" if kind == "readonly" else "normal")
                w.pack(anchor="w", pady=(2, 0))
            self.widgets[name] = w
            colidx += span
            if colidx >= 2:
                colidx, row = 0, row + 1
        if colidx:
            row += 1
        self.err = ctk.CTkLabel(wrap, text="", font=F(11, "bold"), text_color=C("red"), wraplength=470,
                                justify="left")
        self.err.grid(row=row, column=0, columnspan=2, sticky="w", padx=20, pady=(6, 0))
        bar = ctk.CTkFrame(wrap, fg_color="transparent")
        bar.grid(row=row + 1, column=0, columnspan=2, sticky="e", padx=20, pady=(8, 18))
        ctk.CTkButton(bar, text="Cancel", width=90, height=36, fg_color=C("surface2"), hover_color=C("border"),
                      text_color=C("text"), command=self.destroy).pack(side="left", padx=6)
        if again_text and on_again:
            ctk.CTkButton(bar, text=again_text, width=150, height=36, fg_color=C("accent_soft"),
                          hover_color=C("border"), text_color=C("text"), font=F(12, "bold"),
                          command=lambda: self.submit(again=True)).pack(side="left", padx=6)
        ctk.CTkButton(bar, text=submit_text, width=120, height=36, fg_color=C("accent"),
                      hover_color=C("accent_hover"), font=F(12, "bold"), command=self.submit).pack(side="left")
        if live:
            for var in self.vars.values():
                var.trace_add("write", lambda *a: self._on_change())
            self._on_change()
        self.bind("<Return>", lambda e: self.submit())
        self.bind("<Escape>", lambda e: self.destroy())
        self.transient(master)
        self.after(120, self._modal)

    def _modal(self):
        try:
            self.grab_set()
            self.lift()
            self.focus_force()
        except Exception:
            pass

    def _on_change(self):
        if self._busy:
            return
        self._busy = True
        try:
            self.live(self)
        finally:
            self._busy = False

    def get(self):
        return {k: v.get() for k, v in self.vars.items()}

    def set(self, name, value):
        self.vars[name].set(value)

    def set_state(self, name, state):
        try:
            self.widgets[name].configure(state=state)
        except Exception:
            pass

    def submit(self, again=False):
        try:
            err = self.on_submit(self.get())
        except Exception as e:
            err = str(e)
        if err:
            self.err.configure(text=err)
        elif again and self.on_again:
            self.err.configure(text="")
            self.on_again(self)
        else:
            self.destroy()


class BulkPricesDialog(ctk.CTkToplevel):
    """One row per stock, type the latest prices, Save."""

    def __init__(self, master, symbols, current, on_save):
        super().__init__(master)
        self.title("Update prices")
        self.configure(fg_color=C("bg"))
        self.geometry("420x560")
        self.on_save = on_save
        self.vars = {}
        wrap = ctk.CTkFrame(self, fg_color=C("surface"), corner_radius=16, border_width=1, border_color=C("border"))
        wrap.pack(fill="both", expand=True, padx=14, pady=14)
        ctk.CTkLabel(wrap, text="Latest prices", font=F(18, "bold"), text_color=C("text")).pack(
            anchor="w", padx=20, pady=(16, 2))
        ctk.CTkLabel(wrap, text="Leave a box empty to keep its current price.", font=F(11),
                     text_color=C("muted")).pack(anchor="w", padx=20, pady=(0, 6))
        scroll = ctk.CTkScrollableFrame(wrap, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=10)
        first = None
        for sym in symbols:
            row = ctk.CTkFrame(scroll, fg_color="transparent")
            row.pack(fill="x", pady=3, padx=8)
            ctk.CTkLabel(row, text=sym, font=F(12, "bold"), text_color=C("text"), width=100, anchor="w").pack(side="left")
            cur = current.get(sym)
            var = tk.StringVar()
            self.vars[sym] = var
            e = ctk.CTkEntry(row, textvariable=var, width=130, height=34, fg_color=C("surface2"),
                             border_color=C("border"),
                             placeholder_text="" if cur is None else fmt_num(cur, 4))
            e.pack(side="left")
            ctk.CTkLabel(row, text="" if cur is None else f"now {fmt_num(cur, 4)}", font=F(10),
                         text_color=C("muted")).pack(side="left", padx=8)
            first = first or e
        self.err = ctk.CTkLabel(wrap, text="", font=F(11, "bold"), text_color=C("red"))
        self.err.pack(anchor="w", padx=20)
        bar = ctk.CTkFrame(wrap, fg_color="transparent")
        bar.pack(anchor="e", padx=20, pady=(6, 16))
        ctk.CTkButton(bar, text="Cancel", width=90, fg_color=C("surface2"), hover_color=C("border"),
                      text_color=C("text"), command=self.destroy).pack(side="left", padx=6)
        ctk.CTkButton(bar, text="Save prices", width=120, fg_color=C("accent"), hover_color=C("accent_hover"),
                      command=self.save).pack(side="left")
        self.transient(master)
        self.after(120, lambda: (self.grab_set(), self.lift()))

    def save(self):
        out = {}
        for sym, var in self.vars.items():
            t = var.get().strip()
            if not t:
                continue
            v = core.num_or_none(t)
            if v is None or v <= 0:
                self.err.configure(text=f"{sym}: enter a positive number.")
                return
            out[sym] = {"price": v}
        err = self.on_save(out) if out else None
        if err:
            self.err.configure(text=err)
        else:
            self.destroy()


# ── Charts (pure Canvas, theme aware) ───────────────────────────────
class Chart(tk.Canvas):
    def __init__(self, master, height=240):
        super().__init__(master, height=height, highlightthickness=0, bd=0, bg=pc("surface"))
        self.bind("<Configure>", lambda e: self.redraw())

    def redraw(self):
        self.delete("all")
        self.configure(bg=pc("surface"))
        w, h = self.winfo_width(), self.winfo_height()
        if w < 60 or h < 60:
            return
        self.draw(w, h)

    def empty(self, w, h, msg="No data yet"):
        self.create_text(w / 2, h / 2, text=msg, fill=pc("muted"), font=(FONT, 11))

    def tooltip(self, text):
        self.itemconfigure("tip", text=text)

    def _tip(self, x=8, y=4):
        self.create_text(x, y, text="", anchor="nw", fill=pc("text"), font=(FONT, 9, "bold"), tags="tip")


class BarChart(Chart):
    def __init__(self, master, cats, series, height=240):
        super().__init__(master, height)
        self.cats, self.series = cats, series  # series: [(name, color, [values])]

    def draw(self, w, h):
        cats, series = self.cats, self.series
        if not cats:
            return self.empty(w, h)
        vals = [v for s in series for v in s[2]] or [0]
        lo, hi = min(0, min(vals)), max(0, max(vals))
        if hi == lo:
            hi = lo + 1
        left, right, top, bottom = 58, 12, 30, 28
        pw, ph = w - left - right, h - top - bottom

        def y(v):
            return top + ph * (hi - v) / (hi - lo)
        for i in range(5):
            v = lo + (hi - lo) * i / 4
            yy = y(v)
            self.create_line(left, yy, w - right, yy, fill=pc("border"))
            self.create_text(left - 8, yy, text=short(v), anchor="e", fill=pc("muted"), font=(FONT, 8))
        n, k = len(cats), len(series)
        gw = pw / n
        bw = max(3, min(34, gw * 0.75 / k))
        step = max(1, math.ceil(n / max(1, pw / 62)))
        for i, cat in enumerate(cats):
            cx = left + gw * (i + 0.5)
            x_start = cx - bw * k / 2
            for j, (name, color, vs) in enumerate(series):
                v = vs[i]
                x0 = x_start + bw * j
                y0, y1 = y(max(v, 0)), y(min(v, 0))
                if abs(y1 - y0) < 1:
                    y1 = y0 + 1
                rid = self.create_rectangle(x0, y0, x0 + bw - 2, y1, fill=color, outline="")
                self.tag_bind(rid, "<Enter>", lambda e, t=f"{cat} · {name}: {mv(v)}": self.tooltip(t))
                self.tag_bind(rid, "<Leave>", lambda e: self.tooltip(""))
            if i % step == 0:
                self.create_text(cx, h - bottom + 14, text=str(cat), fill=pc("muted"), font=(FONT, 8))
        self.create_line(left, y(0), w - right, y(0), fill=pc("muted"))
        if k > 1:
            lx = w - right
            for name, color, _ in reversed(series):
                self.create_text(lx, 14, text=name, anchor="e", fill=pc("muted"), font=(FONT, 9))
                lx -= len(name) * 6 + 16
                self.create_rectangle(lx, 9, lx + 9, 18, fill=color, outline="")
                lx -= 14
        self._tip()


class LineChart(Chart):
    def __init__(self, master, points, color=C_BLUE, height=240, empty_msg="Add movements to see the growth curve"):
        super().__init__(master, height)
        self.points, self.color, self.empty_msg = points, color, empty_msg  # [(label, value)]

    def draw(self, w, h):
        pts = self.points
        if len(pts) < 2:
            return self.empty(w, h, self.empty_msg)
        vals = [p[1] for p in pts]
        lo, hi = min(0, min(vals)), max(0, max(vals))
        if hi == lo:
            hi = lo + 1
        left, right, top, bottom = 58, 14, 26, 28
        pw, ph = w - left - right, h - top - bottom

        def y(v):
            return top + ph * (hi - v) / (hi - lo)

        def x(i):
            return left + pw * i / (len(pts) - 1)
        for i in range(5):
            v = lo + (hi - lo) * i / 4
            self.create_line(left, y(v), w - right, y(v), fill=pc("border"))
            self.create_text(left - 8, y(v), text=short(v), anchor="e", fill=pc("muted"), font=(FONT, 8))
        coords = []
        for i, (_l, v) in enumerate(pts):
            coords += [x(i), y(v)]
        self.create_line(*coords, fill=self.color, width=2.5, smooth=len(pts) > 2)
        step = max(1, math.ceil(len(pts) / max(1, pw / 70)))
        for i, (lab, v) in enumerate(pts):
            if i % step == 0:
                self.create_text(x(i), h - bottom + 14, text=lab, fill=pc("muted"), font=(FONT, 8))
            dot = self.create_oval(x(i) - 3, y(v) - 3, x(i) + 3, y(v) + 3, fill=self.color, outline="")
            self.tag_bind(dot, "<Enter>", lambda e, t=f"{lab}: {mv(v)}": self.tooltip(t))
            self.tag_bind(dot, "<Leave>", lambda e: self.tooltip(""))
        self._tip()


class DonutChart(Chart):
    def __init__(self, master, data, center_label="Invested", height=240):
        super().__init__(master, height)
        self.data, self.center_label = [d for d in data if d[1] > 0], center_label

    def draw(self, w, h):
        if not self.data:
            return self.empty(w, h, "No open positions")
        total = sum(v for _l, v in self.data)
        size = min(h - 30, w * 0.45)
        cx, cy = 20 + size / 2, h / 2
        thick = size * 0.2
        r = size / 2 - thick / 2
        box = (cx - r, cy - r, cx + r, cy + r)
        cum = 0.0
        for i, (lab, v) in enumerate(self.data):
            ext = v / total * 360
            color = CHART_COLORS[i % len(CHART_COLORS)]
            arc = self.create_arc(*box, start=90 - cum - ext, extent=min(ext, 359.99), style="arc",
                                  width=thick, outline=color)
            self.tag_bind(arc, "<Enter>", lambda e, t=f"{lab}: {mv(v)} ({v / total:.1%})": self.tooltip(t))
            self.tag_bind(arc, "<Leave>", lambda e: self.tooltip(""))
            cum += ext
        self.create_text(cx, cy - 8, text=short(total) or "••••", fill=pc("text"), font=(FONT, 16, "bold"))
        self.create_text(cx, cy + 14, text=self.center_label, fill=pc("muted"), font=(FONT, 9))
        lx, ly = cx + size / 2 + 36, max(14, cy - min(len(self.data), 8) * 13)
        for i, (lab, v) in enumerate(self.data[:8]):
            color = CHART_COLORS[i % len(CHART_COLORS)]
            self.create_rectangle(lx, ly + 3, lx + 10, ly + 13, fill=color, outline="")
            self.create_text(lx + 18, ly + 8, text=f"{lab}  {v / total:.0%}", anchor="w", fill=pc("text"),
                             font=(FONT, 10))
            ly += 26
        self._tip(w - 8, 4)
        self.itemconfigure("tip", anchor="ne")


# ═══════════════════════════════════════════════════════════════════════
#  MAIN APPLICATION
# ═══════════════════════════════════════════════════════════════════════
NAV = [
    ("OVERVIEW", [("dashboard", "▦", "Dashboard"), ("portfolio", "◔", "Portfolio"),
                  ("prices", "＄", "Prices & Watchlist"), ("news", "✉", "News"),
                  ("securities", "☷", "Securities list")]),
    ("RECORD", [("stocks", "↕", "Stock Transactions"), ("cashbox", "▣", "Cash Box"),
                ("cashflows", "⇄", "Money In / Out"), ("clouds", "☁", "Clouds Savings"),
                ("gold", "◈", "Gold")]),
    ("ANALYZE", [("alltx", "☰", "All Transactions"), ("analytics", "↗", "Analytics"),
                 ("reports", "▤", "Reports"), ("calc", "∑", "Calculators")]),
    ("SYSTEM", [("settings", "⚙", "Settings")]),
]


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        settings = core.load_settings()
        self.mode = settings.get("theme", "light")
        PRIV["on"] = bool(settings.get("privacy", False))
        ctk.set_appearance_mode("dark" if self.mode == "dark" else "light")
        ctk.set_default_color_theme("blue")
        self.title("Stock Portfolio Tracker PRO")
        self.geometry("1366x820")
        self.minsize(1100, 680)
        self.configure(fg_color=C("bg"))
        try:
            self.state("zoomed")
        except Exception:
            pass
        try:
            ico = os.path.join(APP_DIR, "icon.ico")
            if os.path.exists(ico):
                self.iconbitmap(ico)
        except Exception:
            pass
        core.ensure_file()
        apply_tree_style()
        self.store = core.Store()
        self.page_key, self.history = "dashboard", []
        self.nav_buttons = {}
        self.current_table = None
        self.report_kind = "yearly"
        self.portfolio_source = "Stocks"
        self.analytics_source = "Stocks"
        self.last_tx_defaults = {"Date": datetime.now().strftime(DATE_FMT), "Type": "BUY", "Stock": ""}
        self.search_entry = None
        self.search_var = tk.StringVar()
        self.filter_var = tk.StringVar(value="ALL")
        self.from_var, self.to_var = tk.StringVar(), tk.StringVar()
        self._syncing, self._sync_pending = False, False
        self._build_shell()
        self.navigate("dashboard")
        self._bind_shortcuts()
        self.after(900, lambda: self.do_sync(False))           # on start: combine with the iPad data
        if self.store.settings.get("auto_update_on_start"):
            self.after(2500, self.update_all)
        self.after(120000, self._sync_tick)

    @property
    def cur(self):
        return self.store.settings.get("currency", "EGP")

    # ── shell ───────────────────────────────────────────────────────
    def _build_shell(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        side = ctk.CTkScrollableFrame(self, width=206, corner_radius=0, fg_color=C("sidebar"))
        side.grid(row=0, column=0, sticky="nsw")
        ctk.CTkLabel(side, text="◆  Portfolio PRO", font=F(18, "bold"), text_color="#FFFFFF").pack(
            anchor="w", padx=10, pady=(16, 10))
        for section, items in NAV:
            ctk.CTkLabel(side, text=section, font=F(10, "bold"), text_color=("#64748B", "#64748B")).pack(
                anchor="w", padx=12, pady=(10, 2))
            for key, icon, label in items:
                b = ctk.CTkButton(side, text=f"  {icon}   {label}", anchor="w", height=34, corner_radius=10,
                                  fg_color="transparent", hover_color=C("sidebar_hover"),
                                  text_color=C("sidebar_text"), font=F(13),
                                  command=lambda k=key: self.navigate(k))
                b.pack(fill="x", padx=4, pady=1)
                self.nav_buttons[key] = b
        ctk.CTkLabel(side, text="TOOLS", font=F(10, "bold"), text_color=("#64748B", "#64748B")).pack(
            anchor="w", padx=12, pady=(12, 2))
        self.undo_btn = self._side_btn(side, "  ↶   Undo last change", self.do_undo)
        self.priv_btn = self._side_btn(side, self._priv_label(), self.toggle_privacy)
        self.theme_btn = self._side_btn(side, self._theme_label(), self.toggle_theme)
        self.sync_btn = self._side_btn(side, "  ⇄   Sync with iPad", lambda: self.do_sync(True))
        self._side_btn(side, "  ⟳   Update all prices", self.update_all)

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_rowconfigure(1, weight=1)
        main.grid_columnconfigure(0, weight=1)
        self.banner = ctk.CTkLabel(main, text="", height=34, fg_color=C("danger_soft"), text_color=C("red"),
                                   font=F(12, "bold"), anchor="w", wraplength=1000, justify="left")
        self.banner.grid(row=0, column=0, sticky="ew")
        self.banner.grid_remove()
        self.page_host = ctk.CTkFrame(main, fg_color="transparent")
        self.page_host.grid(row=1, column=0, sticky="nsew")

    def _side_btn(self, parent, text, cmd):
        b = ctk.CTkButton(parent, text=text, anchor="w", height=32, corner_radius=10, fg_color="transparent",
                          hover_color=C("sidebar_hover"), text_color=C("sidebar_text"), command=cmd)
        b.pack(fill="x", padx=4, pady=1)
        return b

    def _theme_label(self):
        return "  ☀   Light mode" if self.mode == "dark" else "  🌙   Dark mode"

    def _priv_label(self):
        return "  👁   Show amounts" if PRIV["on"] else "  🙈   Hide amounts"

    def toggle_theme(self):
        self.mode = "dark" if self.mode == "light" else "light"
        ctk.set_appearance_mode(self.mode)
        apply_tree_style()
        self.theme_btn.configure(text=self._theme_label())
        self.store.settings["theme"] = self.mode
        self.store.save_settings()
        self.navigate(self.page_key, record=False)

    def toggle_privacy(self):
        PRIV["on"] = not PRIV["on"]
        self.store.settings["privacy"] = PRIV["on"]
        self.store.save_settings()
        self.priv_btn.configure(text=self._priv_label())
        self.navigate(self.page_key, record=False)

    def do_undo(self):
        if not self.store.can_undo():
            return self.toast("Nothing to undo", "info")
        try:
            self.store.undo()
        except PermissionError:
            return self.toast("Close portfolio.xlsx in Excel first", "err")
        except Exception as e:
            return messagebox.showerror("Undo", str(e))
        self.navigate(self.page_key, record=False)
        self.toast("Last change undone")

    def _bind_shortcuts(self):
        self.bind_all("<Control-r>", lambda e: self.refresh())
        self.bind_all("<Control-d>", lambda e: self.navigate("dashboard"))
        self.bind_all("<Control-b>", lambda e: self.go_back())
        self.bind_all("<Control-n>", lambda e: self.new_for_page())
        self.bind_all("<Control-f>", lambda e: self.focus_search())
        self.bind_all("<Control-z>", lambda e: self.do_undo())

    def focus_search(self):
        w = self.search_entry
        if w is not None:
            try:
                w.focus_set()
            except Exception:
                pass

    def new_for_page(self):
        k = self.page_key
        if k == "stocks":
            self.tx_dialog("Transactions")
        elif k == "cashbox":
            self.tx_dialog("CashBox")
        elif k == "cashflows":
            self.cf_dialog()
        elif k == "clouds":
            self.cl_dialog()
        elif k == "gold":
            self.gold_dialog()

    # ── navigation ──────────────────────────────────────────────────
    def navigate(self, key, record=True):
        if record and (not self.history or self.history[-1] != key):
            self.history.append(key)
        self.page_key = key
        self.search_entry = None
        self.current_table = None
        self.search_var.set("")
        self.filter_var.set("ALL")
        self.from_var.set("")
        self.to_var.set("")
        for k, b in self.nav_buttons.items():
            if k == key:
                b.configure(fg_color=C("accent"), text_color="#FFFFFF")
            else:
                b.configure(fg_color="transparent", text_color=C("sidebar_text"))
        self._sync_banner()
        self.undo_btn.configure(text="  ↶   Undo last change" + ("" if self.store.can_undo() else "  (none)"))
        builder = getattr(self, f"page_{key}", self.page_dashboard)
        builder()

    def _sync_banner(self):
        err = self.store.error
        if err:
            self.banner.configure(text=f"   ⚠  {err}")
            self.banner.grid()
        else:
            self.banner.grid_remove()

    def go_back(self):
        if len(self.history) > 1:
            self.history.pop()
            self.navigate(self.history[-1], record=False)

    def refresh(self, recalc=True):
        if recalc:
            self.store.recalc()
        self.navigate(self.page_key, record=False)

    def toast(self, msg, kind="ok"):
        color = {"ok": "#16A34A", "err": "#DC2626", "info": "#4F46E5"}[kind]
        t = ctk.CTkLabel(self, text=f"  {msg}  ", fg_color=color, text_color="#FFFFFF", corner_radius=10,
                         font=F(12, "bold"), height=38)
        t.place(relx=1.0, rely=1.0, x=-24, y=-24, anchor="se")
        self.after(2600, t.destroy)

    # ── iPad sync ───────────────────────────────────────────────────
    def schedule_sync(self):
        """After a change, send it to the iPad file a moment later (one sync even if several changes)."""
        if not self.store.settings.get("sync_file") or self._sync_pending:
            return
        self._sync_pending = True

        def go():
            self._sync_pending = False
            self.do_sync(False)
        self.after(2500, go)

    def _sync_tick(self):
        self.do_sync(False)
        self.after(120000, self._sync_tick)

    def do_sync(self, manual=False):
        """Combine portfolio.xlsx with the iPad sync file. Quiet when automatic, explains problems when manual."""
        path = self.store.settings.get("sync_file", "")
        if not path:
            if manual:
                self.navigate("settings")
                messagebox.showinfo("Sync with iPad", "Choose the sync file first (Settings > iPad sync).")
            return
        if self._syncing:
            return
        self._syncing = True
        try:
            res = syncer.sync(path, before_write=self.store._snapshot)
        except syncer.SyncError as e:
            self._syncing = False
            self._sync_state_label("Sync problem")
            if manual:
                messagebox.showerror("Sync with iPad", str(e))
            else:
                self.toast("iPad sync problem - open Sync with iPad for details", "err")
            return
        except PermissionError:
            self._syncing = False
            if manual:
                messagebox.showerror("Sync with iPad", "portfolio.xlsx is open in Excel. Close it and try again.")
            return
        except Exception as e:
            self._syncing = False
            if manual:
                messagebox.showerror("Sync with iPad", str(e))
            return
        self._syncing = False
        if res["excel_changed"]:
            self.store.settings = core.load_settings()
            self.store.recalc()
            self.navigate(self.page_key, record=False)
            self.toast("Synced with iPad: " + res["message"].replace("Synced: ", ""))
        elif manual:
            self.toast(res["message"], "info")
        self._sync_state_label("Synced " + datetime.now().strftime("%H:%M"))

    def _sync_state_label(self, text):
        try:
            self.sync_btn.configure(text=f"  ⇄   Sync with iPad  ({text})")
        except Exception:
            pass

    # ── layout helpers ──────────────────────────────────────────────
    def new_page(self, title, subtitle="", scroll=False):
        for w in self.page_host.winfo_children():
            w.destroy()
        cls = ctk.CTkScrollableFrame if scroll else ctk.CTkFrame
        page = cls(self.page_host, fg_color="transparent")
        page.pack(fill="both", expand=True)
        head = ctk.CTkFrame(page, fg_color="transparent")
        head.pack(fill="x", padx=24, pady=(20, 10))
        left = ctk.CTkFrame(head, fg_color="transparent")
        left.pack(side="left")
        ctk.CTkLabel(left, text=title, font=F(26, "bold"), text_color=C("text")).pack(anchor="w")
        if subtitle:
            ctk.CTkLabel(left, text=subtitle, font=F(12), text_color=C("muted")).pack(anchor="w")
        actions = ctk.CTkFrame(head, fg_color="transparent")
        actions.pack(side="right")
        self.btn(actions, "⟳  Refresh", self.refresh, "ghost").pack(side="left", padx=4)
        return page, actions

    def btn(self, parent, text, command, kind="primary", width=None):
        styles = {
            "primary": dict(fg_color=C("accent"), hover_color=C("accent_hover"), text_color="#FFFFFF"),
            "ghost": dict(fg_color=C("surface"), hover_color=C("border"), text_color=C("text"),
                          border_width=1, border_color=C("border")),
            "danger": dict(fg_color=C("danger_soft"), hover_color=C("red"), text_color=C("red")),
        }[kind]
        kw = dict(text=text, command=command, height=36, corner_radius=10, font=F(12, "bold"), **styles)
        if width:
            kw["width"] = width
        return ctk.CTkButton(parent, **kw)

    def card(self, parent, **kw):
        return ctk.CTkFrame(parent, fg_color=C("surface"), corner_radius=14, border_width=1,
                            border_color=C("border"), **kw)

    def kpi(self, parent, label, value, sub="", color=None, accent="accent"):
        card = self.card(parent)
        strip = ctk.CTkFrame(card, width=5, corner_radius=3, fg_color=C(accent))
        strip.pack(side="left", fill="y", padx=(10, 0), pady=14)
        body = ctk.CTkFrame(card, fg_color="transparent")
        body.pack(side="left", fill="both", expand=True, padx=14, pady=12)
        ctk.CTkLabel(body, text=label, font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
        ctk.CTkLabel(body, text=value, font=F(24, "bold"), text_color=color or C("text")).pack(anchor="w")
        if sub:
            ctk.CTkLabel(body, text=sub, font=F(11), text_color=C("muted")).pack(anchor="w")
        return card

    def kpi_row(self, parent, items):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=18, pady=6)
        for i, it in enumerate(items):
            row.grid_columnconfigure(i, weight=1, uniform="k")
            self.kpi(row, *it).grid(row=0, column=i, sticky="nsew", padx=6)
        return row

    def pn(self, v):
        return None if v is None else (C("green") if v > 0 else (C("red") if v < 0 else C("text")))

    def section(self, parent, title, pady=(10, 4)):
        ctk.CTkLabel(parent, text=title, font=F(15, "bold"), text_color=C("text")).pack(
            anchor="w", padx=26, pady=pady)

    def toolbar(self, parent, search=True, filter_values=None, dates=False):
        bar = ctk.CTkFrame(parent, fg_color="transparent")
        bar.pack(fill="x", padx=24, pady=(4, 8))
        if search:
            e = ctk.CTkEntry(bar, textvariable=self.search_var, width=230, height=36,
                             placeholder_text="🔎  Search stock…  (Ctrl+F)", fg_color=C("surface"),
                             border_color=C("border"), font=F(12))
            e.pack(side="left")
            self.search_entry = e
        if filter_values:
            ctk.CTkSegmentedButton(bar, values=filter_values, variable=self.filter_var, height=34,
                                   selected_color=C("accent"), selected_hover_color=C("accent_hover"),
                                   unselected_color=C("surface2"), font=F(12)).pack(side="left", padx=12)
        if dates:
            for var, ph in ((self.from_var, "From YYYY-MM-DD"), (self.to_var, "To YYYY-MM-DD")):
                ctk.CTkEntry(bar, textvariable=var, width=130, height=36, placeholder_text=ph,
                             fg_color=C("surface"), border_color=C("border"), font=F(11)).pack(side="left", padx=3)
        return bar

    def in_range(self, r):
        d = str(r.get("Date", ""))
        lo, hi = self.from_var.get().strip(), self.to_var.get().strip()
        return (not lo or d >= lo) and (not hi or d <= hi)

    def bind_filters(self, tbl, *extra):
        for var in (self.search_var, self.filter_var, self.from_var, self.to_var, *extra):
            var.trace_add("write", lambda *a: tbl.render())

    def table_box(self, parent, table):
        table.pack(fill="both", expand=True, padx=24, pady=(0, 20))
        self.current_table = table

    def run_write(self, fn, ok_msg):
        """Run a store change (the store saves once, atomically). Returns error text or None."""
        try:
            fn()
        except PermissionError:
            return "portfolio.xlsx is open in Excel. Close it and try again."
        except Exception as e:
            return str(e)
        self.navigate(self.page_key, record=False)
        self.toast(ok_msg)
        self.schedule_sync()
        return None

    # ═════════════════════════ DASHBOARD ═════════════════════════════
    def alerts(self):
        """[(severity, text)] shown on the dashboard."""
        s = self.store
        out = []
        holds = s.hold_rows()
        limit = num(s.settings.get("concentration_pct", 30))
        if limit > 0:
            for sym, share in core.concentration(holds, limit):
                out.append(("warn", f"Concentration: {sym} is {share:.0f}% of your open positions (limit {limit:g}%)."))
        for sym, kind, price, level in core.price_alerts(s.prices, s.open_symbols()):
            if kind == "TARGET":
                out.append(("ok", f"Target reached: {sym} at {fmt_num(price, 4)} (target {fmt_num(level, 4)})."))
            else:
                out.append(("bad", f"Stop-loss hit: {sym} at {fmt_num(price, 4)} (stop {fmt_num(level, 4)})."))
        _mv, _c, _u, missing = core.market_summary(holds)
        if missing:
            out.append(("warn", "No price entered for: " + ", ".join(missing) +
                        " — market value excludes them. Open Prices & Watchlist."))
        today = datetime.now()
        stale = []
        for sym in s.open_symbols():
            p = s.prices.get(sym, {})
            try:
                if p.get("price") and (today - date_ok(p["updated"])).days > 7:
                    stale.append(sym)
            except Exception:
                pass
        if stale:
            out.append(("warn", "Prices older than 7 days: " + ", ".join(sorted(stale)) + "."))
        if s.broker_cash() < -0.005:
            out.append(("bad", "Broker cash is negative — a deposit may be missing in Money In / Out."))
        return out

    def page_dashboard(self):
        s = self.store
        page, actions = self.new_page("Dashboard", f"Everything at a glance · {datetime.now():%A, %d %B %Y}",
                                      scroll=True)
        s_in, s_rea, s_div, s_ret = core.sums(s.state)
        c_in, c_rea, c_div, c_ret = core.sums(s.cb_state)
        cl_dep, cl_wd, cl_net = s.clouds_tot
        holds = s.hold_rows()
        roll = core.portfolio_rollup(s)
        gold = roll["gold"]
        xr = s.xirr()

        # row 1 - linked portfolios
        self.kpi_row(page, [
            ("STOCKS PORTFOLIO (A)", money(roll["A"]["value"]), "stocks + cash box + clouds", None, "accent"),
            ("PORTFOLIO PROFIT (A)", money(roll["A"]["profit"]), "realized + dividends + unrealized + interest",
             self.pn(roll["A"]["profit"]), "green"),
            ("GRAND TOTAL (B)", money(roll["B"]["value"]), "A + Gold market value", None, "accent"),
            ("GRAND PROFIT (B)", money(roll["B"]["profit"]), "A profit + gold P/L (realized + unrealized)",
             self.pn(roll["B"]["profit"]), "green"),
        ])
        # row 2 - true profit against Money In / Out
        tp = roll["true_pct"]
        self.kpi_row(page, [
            ("NET MONEY DEPOSITED", money(roll["net_deposited"]), "deposits − withdrawals (Money In / Out)", None, "accent"),
            ("TRUE PROFIT", money(roll["true_profit"]), "Grand Total − net deposited",
             self.pn(roll["true_profit"]), "green"),
            ("TRUE RETURN %", "n/a" if tp is None else pct(tp),
             "true profit ÷ net deposited" if tp is not None else "add deposits in Money In / Out",
             self.pn(tp), "amber"),
            ("XIRR (ANNUAL)", "n/a" if xr is None else (f"{xr:.2%}" if not PRIV["on"] else "••"),
             "money-weighted, uses your dated deposits", self.pn(xr), "amber"),
        ])
        # row 3 - components
        self.kpi_row(page, [
            ("STOCKS RETURN", money(s_ret), f"realized + dividends · paid in {money(s_in)}", self.pn(s_ret), "green"),
            ("CASH BOX RETURN", money(c_ret), f"realized + dividends · paid in {money(c_in)}", self.pn(c_ret), "green"),
            ("CLOUDS INTEREST", money(s.clouds_interest),
             f"rate {s.clouds_rate:g}%/yr · daily compound · {s.clouds_months} mo", self.pn(s.clouds_interest), "amber"),
            ("GOLD VALUE", money(gold["value"]), f"{fmt_qty(gold['grams'])} g · cost {money(gold['cost'])}",
             self.pn(gold["unreal"]), "amber"),
        ])

        # row 4 - what the shares/grams you still hold cost you
        hs, hc = core.held_cost(s.state, "Stocks"), core.held_cost(s.cb_state, "Cash Box")
        self.kpi_row(page, [
            ("PAID FOR HELD STOCKS", money(hs), "cost of the shares you still hold", None, "accent"),
            ("PAID FOR HELD CASH BOX", money(hc), "cost of the cash-box shares you still hold", None, "accent"),
            ("PAID FOR HELD GOLD", money(gold["cost"]), "cost of the grams you still hold", None, "amber"),
            ("TOTAL PAID FOR HELD", money(hs + hc + gold["cost"]), "stocks + cash box + gold", None, "green"),
        ])

        al = self.alerts()
        if al:
            box = self.card(page)
            box.pack(fill="x", padx=24, pady=6)
            ctk.CTkLabel(box, text="Alerts", font=F(14, "bold"), text_color=C("text")).pack(
                anchor="w", padx=16, pady=(12, 2))
            colors = {"warn": C("amber"), "bad": C("red"), "ok": C("green")}
            marks = {"warn": "⚠", "bad": "⛔", "ok": "✔"}
            for kind, text in al:
                ctk.CTkLabel(box, text=f"{marks[kind]}  {text}", font=F(12), text_color=colors[kind],
                             anchor="w", justify="left", wraplength=1000).pack(anchor="w", padx=16, pady=2)
            ctk.CTkFrame(box, height=8, fg_color="transparent").pack()

        row = ctk.CTkFrame(page, fg_color="transparent")
        row.pack(fill="x", padx=18, pady=6)
        row.grid_columnconfigure(0, weight=5, uniform="c")
        row.grid_columnconfigure(1, weight=6, uniform="c")
        left, right = self.card(row), self.card(row)
        left.grid(row=0, column=0, sticky="nsew", padx=6)
        right.grid(row=0, column=1, sticky="nsew", padx=6)
        ctk.CTkLabel(left, text="Allocation · market value (cost if no price)", font=F(14, "bold"),
                     text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 0))
        alloc = {}
        for h in holds:
            if h["Open"]:
                alloc[h["Stock"]] = alloc.get(h["Stock"], 0.0) + (h["Value"] if h["Value"] is not None else h["Cost"])
        DonutChart(left, sorted(alloc.items(), key=lambda x: -x[1]), center_label="Value").pack(
            fill="both", expand=True, padx=10, pady=(0, 10))
        ctk.CTkLabel(right, text="Yearly profit · realized + dividends", font=F(14, "bold"),
                     text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 0))
        years = sorted(set(s.stock_years) | set(s.cb_years))
        BarChart(right, [str(y) for y in years], [
            ("Stocks", C_BLUE, [s.stock_years.get(y, {}).get("profit", 0.0) for y in years]),
            ("Cash Box", "#F59E0B", [s.cb_years.get(y, {}).get("profit", 0.0) for y in years]),
        ]).pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.section(page, "Breakdown by source")
        t = DataTable(page, [("src", "Source", 200, "text"), ("dep", "Paid in (gross)", 150, "money"),
                             ("ret", "Realized + Dividends", 190, "money"), ("pct", "Return %", 110, "pct"),
                             ("status", "Status", 140, "text")],
                      tag_fn=lambda r: pl_tag(r["ret"]), height=3)
        rows = []
        for name, dep, ret in (("Stocks", s_in, s_ret), ("Cash Box", c_in, c_ret), ("Clouds", cl_net, s.clouds_interest)):
            rows.append({"src": name, "dep": dep, "ret": ret, "pct": ret / dep if dep else 0.0,
                         "status": "● Profitable" if ret > 0 else ("● Loss" if ret < 0 else "—")})
        tot_dep = s_in + c_in + cl_net
        tot_ret = s_ret + c_ret + s.clouds_interest
        t.set_rows(rows, footer=("TOTAL", money(tot_dep), money(tot_ret), pct(tot_ret / tot_dep if tot_dep else 0.0), ""))
        t.pack(fill="x", padx=24, pady=(0, 6))

        self.section(page, "Holdings  (double-click a row for the stock page)")
        t2 = self.holdings_table(page, 10)
        t2.set_rows(self._named(holds))
        t2.pack(fill="x", padx=24, pady=(0, 24))

    def pick_symbols(self, sheet):
        """Symbols offered in the trade form: yours + the Securities list of the right kind."""
        s = self.store
        want = "fund" if sheet == "CashBox" else "stock"
        cat = s.settings.get("catalog") or {}
        extra = [k for k in (cat if want == "fund" else set(cat) | set(core.SEED_CATALOG))
                 if core.catalog_type(s.settings, k) == want]
        return sorted(set(s.symbols()) | set(extra)) or [""]

    def _named(self, rows):
        for r in rows:
            r["Name"] = core.catalog_name(self.store.settings, r["Stock"])
        return rows

    def holdings_table(self, parent, height=16):
        tbl = DataTable(parent, [
            ("Source", "Source", 80, "text"), ("Stock", "Stock", 90, "text"), ("Name", "Full name", 190, "text"),
            ("Shares", "Shares", 90, "qty"), ("Avg", "Avg Cost", 90, "price"), ("Cost", "Paid for held", 120, "money"),
            ("Price", "Last Price", 90, "price"), ("Value", "Market Value", 120, "money"),
            ("Unreal", "Unrealized", 110, "money"), ("UnrealPct", "Unreal %", 80, "pct"),
            ("Realized", "Realized P/L", 110, "money"), ("Dividends", "Dividends", 100, "money"),
            ("Grand", "Total P/L", 110, "money")],
            tag_fn=lambda r: pl_tag(r["Grand"]), height=height,
            on_open=lambda: self._open_detail(tbl), table_id="holdings", prefs=self.store.settings)
        return tbl

    def _open_detail(self, tbl):
        r = tbl.selected()
        if r:
            self.stock_detail(r["Stock"])

    # ═════════════════════════ PORTFOLIO ═════════════════════════════
    def page_portfolio(self):
        page, actions = self.new_page("Portfolio", "Current holdings and closed positions · double-click for details")
        s = self.store
        bar = self.toolbar(page, filter_values=["Stocks", "Cash Box", "Both"])
        self.filter_var.set(self.portfolio_source)
        hide_closed = tk.BooleanVar(value=False)
        hs, hc = core.held_cost(s.state, "Stocks"), core.held_cost(s.cb_state, "Cash Box")
        self.kpi_row(page, [
            ("PAID FOR HELD STOCKS", money(hs), "what you paid for the shares you still hold", None, "accent"),
            ("PAID FOR HELD CASH BOX", money(hc), "same, for the Cash Box", None, "accent"),
            ("PAID FOR HELD GOLD", money(s.gold()["cost"]), "same, for gold (all karats)", None, "amber"),
            ("TOTAL PAID FOR HELD", money(hs + hc + s.gold()["cost"]), "stocks + cash box + gold", None, "green")])
        tbl = self.holdings_table(page, 20)
        ctk.CTkSwitch(bar, text="Hide closed positions", variable=hide_closed, font=F(12),
                      progress_color=C("accent"), command=tbl.render).pack(side="left", padx=10)

        def load(*_):
            src = self.filter_var.get()
            self.portfolio_source = src
            rows = []
            if src in ("Stocks", "Both"):
                rows += core.holdings(s.state, "Stocks", s.prices)
            if src in ("Cash Box", "Both"):
                rows += core.holdings(s.cb_state, "Cash Box", s.prices)
            rows = self._named(rows)
            tbl.rows = rows
            op_ = [r for r in rows if r["Open"]]
            tbl.footer = ("TOTAL (open)", "", "", "", "", money(sum(r["Cost"] for r in op_)), "",
                          money(sum(r["Value"] for r in op_ if r["Value"] is not None)),
                          money(sum(r["Unreal"] for r in op_ if r["Unreal"] is not None)), "",
                          money(sum(r["Realized"] for r in rows)), money(sum(r["Dividends"] for r in rows)),
                          money(sum(r["Grand"] for r in rows)))
            tbl.render()
        tbl.filter_fn = lambda r: (self.search_var.get().strip().upper() in r["Stock"].upper()
                                   and (not hide_closed.get() or r["Open"]))
        self.search_var.trace_add("write", lambda *a: tbl.render())
        self.filter_var.trace_add("write", load)
        self.btn(actions, "▦  Columns", tbl.choose_columns, "ghost").pack(side="left", padx=4)
        self.btn(actions, "⭳  Export CSV", lambda: tbl.export_csv("portfolio.csv"), "ghost").pack(side="left", padx=4)
        self.table_box(page, tbl)
        load()

    # ═════════════════════ STOCK DETAIL (per stock) ══════════════════
    def stock_detail(self, symbol):
        s = self.store
        sym = symbol.upper()
        win = ctk.CTkToplevel(self)
        win.title(f"{sym} — details")
        win.geometry("1060x720")
        win.configure(fg_color=C("bg"))
        body = ctk.CTkScrollableFrame(win, fg_color="transparent")
        body.pack(fill="both", expand=True)
        ctk.CTkLabel(body, text=sym, font=F(26, "bold"), text_color=C("text")).pack(anchor="w", padx=24, pady=(18, 0))
        own = [h for h in s.hold_rows() if h["Stock"] == sym]
        shares = sum(h["Shares"] for h in own)
        cost = sum(h["Cost"] for h in own)
        value = sum(h["Value"] for h in own if h["Value"] is not None)
        priced = any(h["Value"] is not None for h in own)
        unreal = sum(h["Unreal"] for h in own if h["Unreal"] is not None)
        rea = sum(h["Realized"] for h in own)
        div = sum(h["Dividends"] for h in own)
        p = s.prices.get(sym, {})
        txs = []
        for src, rows in (("Stocks", s.tx), ("Cash Box", s.cb)):
            for r in rows:
                if str(r.get("Stock", "")).upper() == sym:
                    d = dict(r)
                    d["Source"] = src
                    txs.append(d)
        txs.sort(key=lambda r: (r["Date"], r["_row"]))
        fees = sum(num(r.get("Fees")) for r in txs)
        self.kpi_row(body, [
            ("SHARES HELD", fmt_qty(shares), f"avg cost {fmt_num(cost / shares, 4) if shares else '—'}", None, "accent"),
            ("LAST PRICE", fmt_num(p["price"], 4) if p.get("price") else "—",
             f"updated {p.get('updated') or '—'}", None, "amber"),
            ("MARKET VALUE", money(value) if priced else "—", f"remaining cost {money(cost)}", None, "green"),
            ("UNREALIZED P/L", money(unreal) if priced else "—", "", self.pn(unreal) if priced else None, "green"),
        ])
        self.kpi_row(body, [
            ("REALIZED P/L", money(rea), "from SELL", self.pn(rea), "green"),
            ("DIVIDENDS", money(div), "cash received", None, "amber"),
            ("FEES PAID", money(fees), "this stock", None, "red"),
            ("TOTAL P/L", money(rea + div + unreal), "realized + dividends + unrealized",
             self.pn(rea + div + unreal), "green"),
        ])
        if p.get("target") or p.get("stop"):
            ctk.CTkLabel(body, text=f"Target {fmt_num(p['target'], 4) if p.get('target') else '—'}   ·   "
                                    f"Stop-loss {fmt_num(p['stop'], 4) if p.get('stop') else '—'}",
                         font=F(12), text_color=C("muted")).pack(anchor="w", padx=26, pady=2)
        pts = [(r["Date"], num(r.get("Avg Cost After"))) for r in txs if num(r.get("Shares After")) > 0]
        box = self.card(body)
        box.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(box, text="Average cost over time", font=F(14, "bold"), text_color=C("text")).pack(
            anchor="w", padx=16, pady=(12, 0))
        LineChart(box, pts, height=190, empty_msg="Not enough history yet").pack(fill="x", padx=10, pady=(0, 10))
        self.section(body, "Transactions")
        tbl = DataTable(body, [
            ("Date", "Date", 90, "text"), ("Source", "Source", 80, "text"), ("Type", "Type", 110, "text"),
            ("Quantity", "Qty", 80, "qty"), ("Price", "Price", 80, "price"), ("Fees", "Fees", 70, "money"),
            ("Invoice Total", "Invoice", 100, "money"), ("Shares After", "Shares After", 100, "qty"),
            ("Avg Cost After", "Avg Cost After", 110, "price"), ("Realized Gain/Loss", "Realized", 100, "money"),
            ("Notes", "Notes", 200, "text")],
            tag_fn=lambda r: pl_tag(r.get("Realized Gain/Loss")), height=min(12, max(4, len(txs))))
        tbl.set_rows(txs)
        tbl.pack(fill="x", padx=24, pady=(0, 24))
        win.after(150, lambda: (win.lift(), win.focus_force()))

    # ═════════════════════ TRANSACTION PAGES ═════════════════════════
    def page_stocks(self):
        self._tx_page("Transactions")

    def page_cashbox(self):
        self._tx_page("CashBox")

    def _tx_page(self, sheet):
        s = self.store
        is_cb = sheet == "CashBox"
        title = "Cash Box" if is_cb else "Stock Transactions"
        page, actions = self.new_page(title, "Double-click a row to edit · Delete key removes it · Ctrl+N adds new · Ctrl+Z undoes")
        state = s.cb_state if is_cb else s.state
        rows = s.cb if is_cb else s.tx
        inp, rea, div, ret = core.sums(state)
        edit = lambda: self.tx_dialog(sheet, tbl.selected())
        delete = lambda: self.delete_selected(tbl, sheet)
        self.btn(actions, "＋  New transaction", lambda: self.tx_dialog(sheet), "primary").pack(side="left", padx=4)
        self.btn(actions, "✎  Edit", edit, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Delete", delete, "danger").pack(side="left", padx=4)
        self.btn(actions, "⭱  Import CSV", lambda: self.import_csv(sheet), "ghost").pack(side="left", padx=4)
        self.btn(actions, "⭳  CSV", lambda: tbl.export_csv(f"{sheet.lower()}.csv"), "ghost").pack(side="left", padx=4)
        self.btn(actions, "▦  Columns", lambda: tbl.choose_columns(), "ghost").pack(side="left", padx=4)
        self.kpi_row(page, [
            ("PAID IN", money(inp), "gross BUY / RIGHTS", None, "accent"),
            ("REALIZED P/L", money(rea), "from SELL", self.pn(rea), "green"),
            ("DIVIDENDS", money(div), "cash received", None, "amber"),
            ("FEES PAID", money(core.total_fees(rows)), "all transactions", None, "red"),
            ("TOTAL RETURN", money(ret), pct(ret / inp if inp else 0.0), self.pn(ret), "green"),
        ])
        self.toolbar(page, filter_values=["ALL", "BUY", "SELL", "DIVIDEND", "OTHER"], dates=True)
        cols = [("_row", "Row", 50, "int"), ("Date", "Date", 90, "text"), ("Stock", "Stock", 80, "text"),
                ("Type", "Type", 110, "text"), ("Quantity", "Qty", 80, "qty"), ("Price", "Price", 80, "price"),
                ("Fees", "Fees", 70, "money"), ("Invoice Total", "Invoice", 100, "money"),
                ("Shares Before", "Shares Before", 100, "qty"), ("Avg Cost Before", "Avg Cost Before", 110, "price"),
                ("Shares After", "Shares After", 100, "qty"), ("Avg Cost After", "Avg Cost After", 110, "price"),
                ("Realized Gain/Loss", "Realized", 100, "money"), ("Transaction P/L %", "Tx P/L %", 80, "pct"),
                ("Cumulative Realized P/L", "Cum. Realized", 110, "money"), ("Total Return", "Total Return", 105, "money"),
                ("Total Return %", "Total %", 80, "pct"), ("Notes", "Notes", 200, "text")]
        tbl = DataTable(page, cols, on_open=edit, on_delete=delete, height=16,
                        tag_fn=lambda r: pl_tag(r.get("Realized Gain/Loss")),
                        table_id="tx_" + sheet, prefs=s.settings)

        def type_ok(r):
            f = self.filter_var.get()
            t = str(r.get("Type", "")).upper()
            if f == "ALL":
                return True
            if f == "DIVIDEND":
                return t in ("CASH DIVIDEND", "STOCK DIVIDEND")
            if f == "OTHER":
                return t in ("RIGHTS", "SPLIT", "BONUS")
            return t == f
        tbl.filter_fn = lambda r: (self.search_var.get().strip().upper() in str(r.get("Stock", "")).upper()
                                   and type_ok(r) and self.in_range(r))
        self.bind_filters(tbl)
        tbl.set_rows(rows)
        self.table_box(page, tbl)

    def delete_selected(self, tbl, sheet):
        r = tbl.selected()
        if not r:
            return messagebox.showinfo("Select", "Select a row first.")
        if sheet in ("Transactions", "CashBox", core.GOLD_FILE_SHEET):
            try:
                self.store.check_delete(sheet, r["_row"])
            except ValueError as e:
                return messagebox.showerror("Can't delete this row",
                                            f"Deleting it would make another transaction invalid:\n\n{e}")
        if messagebox.askyesno("Confirm delete",
                               f"Delete this {sheet} row?\n\n{r.get('Date')}  {r.get('Stock', r.get('Type', ''))}"):
            err = self.run_write(lambda: self.store.delete_row(sheet, r["_row"]), "Row deleted  (Ctrl+Z to undo)")
            if err:
                messagebox.showerror("Delete", err)

    def import_csv(self, sheet):
        path = filedialog.askopenfilename(title="Import broker statement (CSV)",
                                          filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if not path:
            return
        try:
            rows, dups, errors = core.parse_broker_csv(path, self.store.rows_for(sheet))
        except Exception as e:
            return messagebox.showerror("Import CSV", str(e))
        if not rows:
            return messagebox.showinfo("Import CSV", f"Nothing new to import.\n{dups} duplicate(s) skipped, "
                                                     f"{len(errors)} problem line(s)." +
                                       ("\n\n" + "\n".join(errors[:8]) if errors else ""))
        msg = f"{len(rows)} new transaction(s) found.\n{dups} duplicate(s) skipped.\n{len(errors)} problem line(s)."
        if errors:
            msg += "\n\n" + "\n".join(errors[:6]) + ("\n…" if len(errors) > 6 else "")
        if messagebox.askyesno("Import CSV", msg + "\n\nImport them now?"):
            err = self.run_write(lambda: self.store.import_rows(sheet, rows), f"{len(rows)} transactions imported")
            if err:
                messagebox.showerror("Import CSV", err)

    def tx_dialog(self, sheet, row=None):
        s = self.store
        presets = s.settings.get("fee_presets", [])
        preset_names = [p["name"] for p in presets] or ["Manual"]
        init = dict(row) if row else dict(self.last_tx_defaults)
        if row:
            typ0 = str(init.get("Type", "")).upper()
            q0, p0, inv0 = num(init.get("Quantity")), num(init.get("Price")), num(init.get("Invoice Total"))
            if init.get("Fees") in (None, "") and typ0 in ("BUY", "SELL") and inv0:
                implied = (inv0 - q0 * p0) if typ0 == "BUY" else (q0 * p0 - inv0)
                if implied > 0.005:
                    init["Fees"] = round(implied, 2)
            if "Invoice Total" in init:
                init["Invoice Total"] = fmt_num(init["Invoice Total"], 4).replace(",", "")
        for k in ("Quantity", "Price", "Fees"):
            if init.get(k) not in (None, ""):
                init[k] = fmt_num(init[k], 6).replace(",", "")
        init["Name"] = core.catalog_name(s.settings, init.get("Stock", ""))
        default_preset = s.settings.get("default_fee_preset", "Manual")
        init["Fee preset"] = "Manual" if row else (default_preset if default_preset in preset_names else preset_names[0])
        fields = [
            {"name": "Date", "label": "Date (YYYY-MM-DD)", "kind": "date"},
            {"name": "Stock", "label": "Stock", "kind": "combo", "values": self.pick_symbols(sheet), "state": "normal"},
            {"name": "Name", "label": "Full name (fills in by itself; type it once if it is new)", "span": 2},
            {"name": "Type", "label": "Type", "kind": "combo", "values": TYPES},
            {"name": "Quantity", "label": "Shares / Quantity"},
            {"name": "Price", "label": "Price / Share"},
            {"name": "Fee preset", "label": "Broker fees preset", "kind": "combo", "values": preset_names},
            {"name": "Fees", "label": "Fees (auto from preset, or type)"},
            {"name": "Invoice Total", "label": "Invoice Total (auto for BUY / SELL)"},
            {"name": "Action Ratio", "label": "Action Ratio (SPLIT only, e.g. 2:1)"},
            {"name": "Notes", "label": "Notes", "span": 2},
        ]
        memo = {"key": (init["Fee preset"], str(init.get("Type", "")).upper(),
                        str(init.get("Quantity", "")), str(init.get("Price", "")))}
        state = s.cb_state if sheet == "CashBox" else s.state

        def live(dlg):
            v = dlg.get()
            sym0 = v["Stock"].strip().upper()
            if sym0 != memo.get("sym"):                       # symbol changed -> fill in its full name
                memo["sym"] = sym0
                cur_name = v.get("Name", "").strip()
                if not cur_name or cur_name == memo.get("auto", ""):
                    memo["auto"] = core.catalog_name(s.settings, sym0)
                    dlg.set("Name", memo["auto"])
            typ = v["Type"].upper()
            hint = TYPE_HINTS.get(typ, "")
            held = state.get(v["Stock"].strip().upper())
            if held is not None and typ in ("BUY", "SELL"):
                hint += f"   ·   Currently held: {fmt_qty(held['shares'])}"
            dlg.hint.configure(text=hint)
            dlg.set_state("Action Ratio", "normal" if typ == "SPLIT" else "disabled")
            auto = typ in ("BUY", "SELL")
            dlg.set_state("Invoice Total", "readonly" if auto else "normal")
            key = (v["Fee preset"], typ, v["Quantity"], v["Price"])
            if key != memo["key"]:
                memo["key"] = key
                preset = next((p for p in presets if p["name"] == v["Fee preset"]), None)
                fee = core.calc_fee(preset, typ, num(v["Quantity"]), num(v["Price"]))
                if fee is not None:
                    dlg.set("Fees", fmt_num(fee, 2).replace(",", ""))
            if auto:
                q, p, f = num(v["Quantity"]), num(v["Price"]), num(dlg.vars["Fees"].get())
                inv = q * p - f if typ == "SELL" else q * p + f
                dlg.set("Invoice Total", fmt_num(inv, 2).replace(",", ""))
            msg = ""
            try:
                data = core.validate_tx(dlg.get())
            except Exception:
                data = None            # incomplete form – stay quiet while typing
            if data:
                try:
                    s.check_tx(sheet, row["_row"] if row else None, data)
                except ValueError as e:
                    msg = str(e)
            dlg.err.configure(text=msg)

        def submit(v):
            data = core.validate_tx(v)
            s.check_tx(sheet, row["_row"] if row else None, data)     # reject BEFORE touching Excel
            err = self.run_write(lambda: s.write_tx(sheet, row["_row"] if row else None, data),
                                 "Transaction updated" if row else "Transaction saved")
            if not err:
                self.last_tx_defaults.update(Date=data["Date"], Type=data["Type"], Stock=data["Stock"])
                nm = str(v.get("Name", "")).strip()
                if nm and nm != core.catalog_name(s.settings, data["Stock"]):
                    if core.catalog_set(s.settings, data["Stock"], nm, "fund" if sheet == "CashBox" else "stock"):
                        s.save_settings()
            return err

        def again(dlg):
            for name in ("Quantity", "Price", "Fees", "Invoice Total", "Notes", "Action Ratio"):
                dlg.set(name, "")
            try:
                dlg.widgets["Stock"].configure(values=self.pick_symbols(sheet))
                dlg.widgets["Quantity"].focus_set()
            except Exception:
                pass
        FormDialog(self, ("Edit " if row else "New ") + ("Cash Box entry" if sheet == "CashBox" else "transaction"),
                   fields, init, submit, live=live, submit_text="Update" if row else "Save",
                   again_text=None if row else "Save & add another", on_again=again)

    # ═════════════════════ ALL TRANSACTIONS ══════════════════════════
    def page_alltx(self):
        s = self.store
        page, actions = self.new_page("All Transactions", "Stocks + Cash Box merged and sorted by date")
        self.toolbar(page, filter_values=["ALL", "Stocks", "CashBox"], dates=True)
        rows = []
        for src, data in (("Stocks", s.tx), ("CashBox", s.cb)):
            for r in data:
                d = dict(r)
                d["Source"] = src
                rows.append(d)
        rows.sort(key=lambda r: r["Date"])
        tbl = DataTable(page, [
            ("Date", "Date", 90, "text"), ("Source", "Source", 80, "text"), ("Stock", "Stock", 80, "text"),
            ("Type", "Type", 110, "text"), ("Quantity", "Qty", 80, "qty"), ("Price", "Price", 80, "price"),
            ("Fees", "Fees", 70, "money"), ("Invoice Total", "Invoice", 100, "money"),
            ("Shares Before", "Shares Before", 100, "qty"), ("Avg Cost Before", "Avg Cost Before", 110, "price"),
            ("Shares After", "Shares After", 100, "qty"), ("Avg Cost After", "Avg Cost After", 110, "price"),
            ("Realized Gain/Loss", "Realized", 100, "money"), ("Transaction P/L %", "Tx P/L %", 80, "pct"),
            ("Cumulative Realized P/L", "Cum. Realized", 110, "money"), ("Total Return", "Total Return", 105, "money"),
            ("Total Return %", "Total %", 80, "pct"), ("Notes", "Notes", 200, "text")],
            tag_fn=lambda r: pl_tag(r.get("Realized Gain/Loss")), height=20,
            table_id="alltx", prefs=s.settings)
        tbl.filter_fn = lambda r: (self.search_var.get().strip().upper() in str(r.get("Stock", "")).upper()
                                   and self.filter_var.get() in ("ALL", r["Source"]) and self.in_range(r))
        self.bind_filters(tbl)
        self.btn(actions, "▦  Columns", tbl.choose_columns, "ghost").pack(side="left", padx=4)
        self.btn(actions, "⭳  Export CSV", lambda: tbl.export_csv("all_transactions.csv"), "ghost").pack(side="left", padx=4)
        tbl.set_rows(rows)
        self.table_box(page, tbl)

    # ═════════════════════ PRICES & WATCHLIST ════════════════════════
    def price_rows(self):
        s = self.store
        pos = {}
        for h in s.hold_rows():
            if h["Open"]:
                a = pos.setdefault(h["Stock"], {"shares": 0.0, "value": 0.0, "unreal": 0.0, "priced": False})
                a["shares"] += h["Shares"]
                if h["Value"] is not None:
                    a["value"] += h["Value"]
                    a["unreal"] += h["Unreal"]
                    a["priced"] = True
        alerts = {a[0]: a[1] for a in core.price_alerts(s.prices, s.open_symbols())}
        rows = []
        for sym in sorted(set(s.symbols()) | set(s.prices)):
            p = s.prices.get(sym, {})
            a = pos.get(sym)
            rows.append({"Stock": sym, "price": p.get("price"), "updated": p.get("updated", ""),
                         "target": p.get("target"), "stop": p.get("stop"), "watch": "★" if p.get("watch") else "",
                         "shares": a["shares"] if a else 0.0,
                         "value": a["value"] if a and a["priced"] else None,
                         "unreal": a["unreal"] if a and a["priced"] else None,
                         "alert": {"TARGET": "▲ target", "STOP": "▼ stop"}.get(alerts.get(sym), ""),
                         "open": bool(a), "notes": p.get("notes", "")})
        return rows

    def page_prices(self):
        s = self.store
        page, actions = self.new_page("Prices & Watchlist", "Last price per stock drives market value and unrealized P/L")
        tbl = DataTable(page, [("Stock", "Stock", 100, "text"), ("watch", "Watch", 60, "text"),
                               ("shares", "Shares held", 100, "qty"), ("price", "Last price", 100, "price"),
                               ("updated", "Updated", 100, "text"), ("target", "Target", 90, "price"),
                               ("stop", "Stop-loss", 90, "price"), ("value", "Market value", 120, "money"),
                               ("unreal", "Unrealized", 110, "money"), ("alert", "Alert", 90, "text"),
                               ("notes", "Notes", 220, "text")],
                        tag_fn=lambda r: ("warn" if r["alert"] else pl_tag(r["unreal"])), height=18,
                        on_open=lambda: self.price_dialog(tbl.selected()), prefs=s.settings)
        bar = self.toolbar(page)
        only = tk.BooleanVar(value=True)
        ctk.CTkSwitch(bar, text="Only open positions + watchlist", variable=only, font=F(12),
                      progress_color=C("accent"), command=tbl.render).pack(side="left", padx=10)
        tbl.filter_fn = lambda r: (self.search_var.get().strip().upper() in r["Stock"]
                                   and (not only.get() or r["open"] or r["watch"] or r["price"]))
        self.bind_filters(tbl)
        self.btn(actions, "＄  Update prices", self.bulk_prices, "primary").pack(side="left", padx=4)
        self.btn(actions, f"🌐  Fetch online ({core.PRICE_SOURCE_SHORT.get(s.settings.get('price_source', 'yahoo'), '?')})",
                 self.fetch_online, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🔗  Connect a site", self.site_dialog, "ghost").pack(side="left", padx=4)
        self.btn(actions, "⚙  Source", lambda: self.navigate("settings"), "ghost").pack(side="left", padx=4)
        self.btn(actions, "＋  Watch stock", lambda: self.price_dialog(None), "ghost").pack(side="left", padx=4)
        self.btn(actions, "✎  Edit", lambda: self.price_dialog(tbl.selected()), "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Remove", lambda: self.remove_price(tbl), "danger").pack(side="left", padx=4)
        rows = self.price_rows()
        mkt, _c, unreal, missing = core.market_summary(s.hold_rows())
        self.kpi_row(page, [("MARKET VALUE", money(mkt), "open positions with a price", None, "green"),
                            ("UNREALIZED P/L", money(unreal), "", self.pn(unreal), "green"),
                            ("MISSING PRICES", str(len(missing)), ", ".join(missing[:5]) or "all open positions priced",
                             C("amber") if missing else None, "amber"),
                            ("ALERTS", str(sum(1 for r in rows if r["alert"])), "target / stop-loss reached", None, "red")])
        tbl.set_rows(rows)
        self.table_box(page, tbl)

    def bulk_prices(self):
        s = self.store
        syms = sorted(s.open_symbols() | {k for k, v in s.prices.items() if v.get("watch")})
        if not syms:
            return messagebox.showinfo("Prices", "No open positions yet. Use 'Watch stock' to add a symbol.")
        cur = {k: v.get("price") for k, v in s.prices.items()}
        BulkPricesDialog(self, syms, cur, lambda upd: self.run_write(lambda: s.set_prices(upd),
                                                                       f"{len(upd)} price(s) updated"))

    def price_dialog(self, row):
        s = self.store
        existing = bool(row)
        init = {}
        if row:
            p = s.prices.get(row["Stock"], {})
            init = {"Stock": row["Stock"], "Last Price": "" if p.get("price") is None else fmt_num(p["price"], 6).replace(",", ""),
                    "Target": "" if p.get("target") is None else fmt_num(p["target"], 6).replace(",", ""),
                    "Stop Loss": "" if p.get("stop") is None else fmt_num(p["stop"], 6).replace(",", ""),
                    "Watch": "YES" if p.get("watch") else "NO", "Notes": p.get("notes", "")}
        else:
            init = {"Watch": "YES"}
        fields = [{"name": "Stock", "label": "Stock", "kind": "readonly" if existing else "entry"},
                  {"name": "Last Price", "label": "Last price"},
                  {"name": "Target", "label": "Target price (alert when reached)"},
                  {"name": "Stop Loss", "label": "Stop-loss (alert when hit)"},
                  {"name": "Watch", "label": "On watchlist", "kind": "combo", "values": ["YES", "NO"]},
                  {"name": "Notes", "label": "Notes", "span": 2}]

        def submit(v):
            sym = v["Stock"].strip().upper()
            if not sym:
                return "Enter the stock symbol."
            upd = {"target": core.num_or_none(v["Target"]), "stop": core.num_or_none(v["Stop Loss"]),
                   "watch": v["Watch"] == "YES", "notes": v["Notes"]}
            price = core.num_or_none(v["Last Price"])
            if price is not None:
                if price <= 0:
                    return "Price must be positive."
                upd["price"] = price
            return self.run_write(lambda: s.set_prices({sym: upd}), f"{sym} saved")
        FormDialog(self, "Edit price / alerts" if existing else "Watch a stock", fields, init, submit)

    def remove_price(self, tbl):
        r = tbl.selected()
        if not r:
            return messagebox.showinfo("Select", "Select a row first.")
        if r["Stock"] not in self.store.prices:
            return messagebox.showinfo("Prices", "This stock has no saved price or watch entry.")
        if messagebox.askyesno("Remove", f"Remove the saved price / watch entry for {r['Stock']}?"):
            err = self.run_write(lambda: self.store.delete_price(r["Stock"]), "Removed")
            if err:
                messagebox.showerror("Remove", err)

    def _bg(self, work, on_done):
        """Run work() on a thread, then call on_done(result, error_text) on the window thread."""
        box = {"done": False}

        def run():
            try:
                box["result"] = work()
            except Exception as e:
                box["error"] = str(e)
            box["done"] = True
        threading.Thread(target=run, daemon=True).start()

        def poll():
            if not box["done"]:
                return self.after(300, poll)
            on_done(box.get("result"), box.get("error"))
        self.after(300, poll)

    def fetch_online(self, only_gold=False):
        """Fetch prices from the chosen open source for what is ticked in Settings (Stocks / Cash Box / Gold)."""
        s = self.store
        st = s.settings
        src = st.get("price_source", "yahoo")
        short_src = core.PRICE_SOURCE_SHORT.get(src, src)
        want_gold = only_gold or bool(st.get("fetch_gold", True))
        want_stocks = (not only_gold) and bool(st.get("fetch_stocks", True))
        want_cb = (not only_gold) and bool(st.get("fetch_cashbox", True))
        st_syms, cb_syms = set(), set()
        if want_stocks:
            st_syms |= {h["Stock"] for h in core.holdings(s.state, "Stocks", s.prices) if h["Open"]}
            st_syms |= {k for k, v in s.prices.items() if v.get("watch")}
        if want_cb:
            cb_syms |= {h["Stock"] for h in core.cashbox_holdings(s) if h["Open"]}
        cb_syms -= st_syms
        syms = sorted(st_syms | cb_syms)
        if not syms and not want_gold:
            return messagebox.showinfo("Fetch online", "Nothing to fetch.\n\nTick Stocks, Cash Box and/or Gold under "
                                       "Settings > Online price source, and make sure you have open positions.")
        self.toast(f"Fetching from {core.PRICE_SOURCES.get(src, src)}…", "info")

        def work():
            out = {"got": {}, "problems": [], "stock_error": "", "gold": None, "gold_error": ""}
            for kind, group in (("stocks", sorted(st_syms)), ("cashbox", sorted(cb_syms))):
                if not group:
                    continue
                try:
                    got, probs = core.fetch_prices(group, st, kind)
                    out["got"].update(got)
                    out["problems"] += probs
                except Exception as e:
                    out["stock_error"] = (out["stock_error"] + "\n" if out["stock_error"] else "") + \
                        ("Cash Box: " if kind == "cashbox" else "Stocks: ") + str(e)
            if want_gold:
                try:
                    out["gold"] = core.fetch_gold_all(st)[0]
                except Exception as e:
                    out["gold_error"] = str(e)
            return out

        def done(res, error):
            if error:
                return messagebox.showerror("Fetch online", error)
            notes = ([res["stock_error"]] if res["stock_error"] else []) + res["problems"][:12]
            if res["gold_error"]:
                notes.append("Gold: " + res["gold_error"])
            parts = []
            got = res["got"]
            if got:
                parts.append(f"{len(got)} price(s)")
            if res["gold"] is not None:
                core.set_gold_prices(st, res["gold"], datetime.now().strftime(DATE_FMT))
                s.save_settings()
                parts.append("gold " + " / ".join(f"{k}k {fmt_num(res['gold'][k], 0)}" for k in core.KARATS))
            msg = " · ".join(parts) + f" from {short_src}"
            if got:
                err = self.run_write(lambda: s.set_prices({k: {"price": v} for k, v in got.items()}), msg)
                if err:
                    messagebox.showerror("Fetch online", err)
            elif res["gold"] is not None:
                self.navigate(self.page_key, record=False)
                self.toast(msg)
            if notes:
                messagebox.showwarning("Fetch online", "Some prices could not be fetched (you can type them "
                                       "manually):\n\n" + "\n".join(notes))
        self._bg(work, done)


    # ═════════════════════════ NEWS (what you hold) ══════════════════
    def held_for_news(self):
        s = self.store
        out = []
        for src, state, key in (("Stocks", s.state, "news_sites_stocks"), ("Cash Box", s.cb_state, "news_sites_funds")):
            for h in core.holdings(state, src, s.prices):
                if h["Open"]:
                    nm = core.catalog_name(s.settings, h["Stock"])
                    out.append({"src": src, "sym": h["Stock"], "name": nm, "sites": s.settings.get(key, "")})
        return out

    def news_detail(self, it, who=""):
        win = ctk.CTkToplevel(self)
        win.title("News")
        win.geometry("700x420")
        win.configure(fg_color=C("bg"))
        ctk.CTkLabel(win, text=it["title"], font=F(16, "bold"), text_color=C("text"), wraplength=650,
                     justify="left").pack(anchor="w", padx=20, pady=(18, 4))
        meta = "  ·  ".join(x for x in (who, it.get("source", ""), it.get("date", "")) if x)
        ctk.CTkLabel(win, text=meta, font=F(11), text_color=C("muted")).pack(anchor="w", padx=20)
        box = ctk.CTkTextbox(win, height=200, wrap="word")
        box.pack(fill="both", expand=True, padx=20, pady=10)
        box.insert("1.0", it.get("summary") or "(no preview text from the source - open the full article)")
        box.configure(state="disabled")
        ctk.CTkButton(win, text="Open full article in browser", command=lambda: webbrowser.open(it["link"])).pack(pady=(0, 16))

    def page_news(self):
        s = self.store
        st = s.settings
        page, actions = self.new_page("News", "Latest headlines for the stocks and Cash Box funds you hold - searched by "
                                              "their full names on Mubasher, EGX, SNDUK and other Egyptian finance sites")
        held = self.held_for_news()
        box = ctk.CTkScrollableFrame(page, fg_color="transparent")
        feed = {}
        cells = {}
        wide = bool(st.get("news_wide", True))

        def item_button(parent, it, who):
            day = (it["date"] or "")[5:16]
            ctk.CTkButton(parent, text=f"•  {it['title']}   ({it['source'] or who}{', ' + day if day else ''})",
                          anchor="w", fg_color="transparent", hover_color=C("surface2"), text_color=C("text"),
                          font=F(12), height=26, command=lambda: self.news_detail(it, who)).pack(fill="x", padx=14)

        def rebuild_top():
            for w in top.winfo_children():
                w.destroy()
            allit = sorted(((who, it) for who, its in feed.items() for it in its), key=lambda x: -x[1]["ts"])[:15]
            if not allit:
                ctk.CTkLabel(top, text="Loading headlines …", font=F(11), text_color=C("muted")).pack(anchor="w", padx=14)
            for who, it in allit:
                item_button(top, it, who)

        def load_one(h, lab):
            for w in lab.winfo_children():
                w.destroy()
            ctk.CTkLabel(lab, text="Loading …", font=F(11), text_color=C("muted")).pack(anchor="w", padx=14)

            def work():
                return core.fetch_news(h["name"], h["sym"], h["sites"], 6, wide)

            def done(items, err):
                for w in lab.winfo_children():
                    w.destroy()
                if err or not items:
                    msg = ("Could not load: " + err) if err else "No headlines found for this name."
                    ctk.CTkLabel(lab, text=msg, font=F(11), text_color=C("muted")).pack(anchor="w", padx=14)
                    return
                feed[h["sym"]] = items
                for it in items:
                    item_button(lab, it, h["sym"])
                rebuild_top()
            self._bg(work, done)

        def load_all():
            feed.clear()
            rebuild_top()
            for h, lab in cells.values():
                load_one(h, lab)
        self.btn(actions, "⟳  Reload headlines", load_all, "primary").pack(side="left", padx=4)
        self.btn(actions, "⚙  News sites", lambda: self.navigate("settings"), "ghost").pack(side="left", padx=4)
        box.pack(fill="both", expand=True, padx=18, pady=4)
        if not held:
            ctk.CTkLabel(box, text="You do not hold anything yet.", font=F(13), text_color=C("muted")).pack(pady=30)
        topcard = self.card(box)
        topcard.pack(fill="x", padx=6, pady=6)
        ctk.CTkLabel(topcard, text="Latest across everything you hold", font=F(14, "bold"), text_color=C("text")).pack(
            anchor="w", padx=14, pady=(10, 2))
        top = ctk.CTkFrame(topcard, fg_color="transparent")
        top.pack(fill="x", pady=(0, 8))
        for h in held:
            card = self.card(box)
            card.pack(fill="x", padx=6, pady=6)
            head = ctk.CTkFrame(card, fg_color="transparent")
            head.pack(fill="x", padx=14, pady=(10, 2))
            ctk.CTkLabel(head, text=f"{h['sym']}  ·  {h['name'] or 'no full name yet (see Securities list)'}",
                         font=F(14, "bold"), text_color=C("text")).pack(side="left")
            ctk.CTkLabel(head, text="  " + h["src"], font=F(11), text_color=C("muted")).pack(side="left")
            ctk.CTkButton(head, text="Open in browser", width=130, height=28, font=F(12),
                          command=lambda h=h: webbrowser.open(core.news_page_url(h["name"], h["sym"], h["sites"]))
                          ).pack(side="right", padx=(6, 0))
            lab = ctk.CTkFrame(card, fg_color="transparent")
            lab.pack(fill="x", pady=(0, 8))
            cells[h["sym"] + h["src"]] = (h, lab)
        self.after(200, load_all)                        # headlines appear by themselves

    # ═════════════════════════ SECURITIES LIST ═══════════════════════
    def page_securities(self):
        s = self.store
        page, actions = self.new_page("Securities list", "Symbol → full name for stocks and funds (fills in when you add a trade)")
        tbl = DataTable(page, [("sym", "Symbol", 100, "text"), ("name", "Full name", 420, "text"),
                               ("type", "Type", 80, "text"), ("held", "Held now", 90, "text"),
                               ("origin", "From", 90, "text")], height=18, table_id="securities", prefs=s.settings)

        def rows():
            held = {h["sym"] for h in self.held_for_news()}
            cat = s.settings.get("catalog") or {}
            allsyms = sorted(set(core.SEED_CATALOG) | set(cat) | set(s.symbols()))
            return [{"sym": k, "name": core.catalog_name(s.settings, k), "type": core.catalog_type(s.settings, k),
                     "held": "yes" if k in held else "", "origin": "mine" if k in cat else "built-in"} for k in allsyms]
        tbl.set_rows(rows())

        def add_one():
            FormDialog(self, "Add / rename a security",
                       [{"name": "Symbol", "label": "Symbol / short code"},
                        {"name": "Name", "label": "Full name"},
                        {"name": "Type", "label": "Type", "kind": "combo", "values": ["stock", "fund"]}],
                       {"Symbol": (tbl.selected() or {}).get("sym", ""), "Name": (tbl.selected() or {}).get("name", ""),
                        "Type": "stock"}, lambda v: self._cat_save(v), submit_text="Save")

        def import_text():
            win = ctk.CTkToplevel(self)
            win.title("Import names")
            win.geometry("640x460")
            ctk.CTkLabel(win, text="Paste one per line:   SYMBOL, Full name   (optional 3rd column: stock or fund)\n"
                                   "Copy them from your broker, Mubasher, EGX or SNDUK pages or an Excel sheet.",
                         font=F(12), justify="left").pack(anchor="w", padx=16, pady=10)
            box = ctk.CTkTextbox(win, height=280)
            box.pack(fill="both", expand=True, padx=16)
            typ = tk.StringVar(value="stock")
            ctk.CTkComboBox(win, values=["stock", "fund"], variable=typ, state="readonly", width=120).pack(
                anchor="w", padx=16, pady=8)

            def go():
                n = core.catalog_import_text(s.settings, box.get("1.0", "end"), typ.get())
                s.save_settings()
                win.destroy()
                self.navigate("securities", record=False)
                self.toast(f"{n} name(s) imported")
            ctk.CTkButton(win, text="Import", command=go).pack(pady=(0, 14))

        def remove():
            r = tbl.selected()
            if r and r["origin"] == "mine" and messagebox.askyesno("Remove", f"Remove your name for {r['sym']}?"):
                cat = dict(s.settings.get("catalog") or {})
                cat.pop(r["sym"], None)
                s.settings["catalog"] = cat
                s.save_settings()
                self.navigate("securities", record=False)
        def get_all(url, kind, label):
            if not messagebox.askyesno("Get list", f"Download the list of all {label} from\n{url}\nand add them to your Securities list?\n"
                                       "(Names you typed yourself are never overwritten.)"):
                return
            self.toast(f"Reading {label} … (up to a minute)", "info")

            def work():
                return sitefinder.find_listing(url, kind, log=lambda m: None)

            def done(res, err):
                if err:
                    return messagebox.showerror("Get list", err)
                if not res["ok"]:
                    path = os.path.join(APP_DIR, "site_report.txt")
                    try:
                        with open(path, "w", encoding="utf-8") as f:
                            f.write(f"Site: {url}\nKind: {kind}\nFound: {len(res['pairs'])}\n\n" + "\n".join(res["report"]))
                    except Exception:
                        path = "(could not write the report)"
                    return messagebox.showwarning("Get list", f"{res['error']}\n\nWhat I did is saved in:\n{path}\n"
                                                  "Send me that file, or use 'Import names' to paste the list yourself.")
                mine = s.settings.get("catalog") or {}
                n = 0
                for code, name in res["pairs"]:
                    if code not in mine:
                        n += bool(core.catalog_set(s.settings, code, name, kind))
                s.save_settings()
                self.navigate("securities", record=False)
                self.toast(f"{n} new {label} added ({len(res['pairs'])} found)")
            self._bg(work, done)
        self.btn(actions, "⇩  All EGX stocks", lambda: get_all("https://www.egx.com.eg/", "stock", "stocks"), "ghost").pack(
            side="left", padx=4)
        self.btn(actions, "⇩  All SNDUK funds", lambda: get_all("https://snduk.com/eg/funds?lang=ar", "fund", "funds"),
                 "ghost").pack(side="left", padx=4)
        self.btn(actions, "＋  Add / rename", add_one, "primary").pack(side="left", padx=4)
        self.btn(actions, "⭳  Import names", import_text, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Remove mine", remove, "danger").pack(side="left", padx=4)
        self.table_box(page, tbl)

    def _cat_save(self, v):
        sym, nm = v["Symbol"].strip().upper(), v["Name"].strip()
        if not sym or not nm:
            return "Enter the symbol and its full name."
        core.catalog_set(self.store.settings, sym, nm, v.get("Type", "stock"))
        self.store.save_settings()
        self.after(50, lambda: self.navigate("securities", record=False))
        return None

    # ═════════════════════════ UPDATE ALL ════════════════════════════
    def update_all(self, quiet=False):
        """One click: prices (stocks + cash box + gold) in the background, then iPad sync."""
        if getattr(self, "_updating", False):
            return
        self._updating = True
        try:
            self.fetch_online()
        finally:
            self._updating = False
        self.after(1500, lambda: self.do_sync(False))


    # ═════════════════════ CONNECT A PRICE WEBSITE ═══════════════════
    SITES = [("Rubix / Mubasher Trade", "https://rubixegypt.mubashertrade.com/", "rubix"),
             ("Egyptian Exchange (EGX)", "https://www.egx.com.eg/", "egx"),
             ("SNDUK - all funds in Egypt", "https://snduk.com/eg/funds?lang=ar", "snduk"),
             ("Mubasher.info Egypt", "https://www.mubasher.info/countries/eg", "mubasher"),
             ("Other address (paste below)", "", "custom")]

    def site_dialog(self):
        s = self.store
        win = ctk.CTkToplevel(self)
        win.title("Connect a price website")
        win.geometry("760x640")
        win.configure(fg_color=C("bg"))
        ctk.CTkLabel(win, text="Connect a price website", font=F(18, "bold"), text_color=C("text")).pack(
            anchor="w", padx=20, pady=(16, 2))
        ctk.CTkLabel(win, text="Pick the site and what it is for. The app opens the site, finds the list that holds "
                               "the prices of what YOU hold, checks the numbers and saves everything. Needs internet; "
                               "takes up to a minute.", font=F(12), text_color=C("muted"), wraplength=700,
                     justify="left").pack(anchor="w", padx=20)
        row = ctk.CTkFrame(win, fg_color="transparent")
        row.pack(fill="x", padx=20, pady=(12, 4))
        site_var = tk.StringVar(value=self.SITES[0][0])
        use_var = tk.StringVar(value="Stocks")
        url_var = tk.StringVar(value=self.SITES[0][1])

        def pick(label):
            site = next(x for x in self.SITES if x[0] == label)
            url_var.set(site[1])
            use_var.set("Cash Box (funds)" if site[2] == "snduk" else "Stocks")
        ctk.CTkComboBox(row, values=[x[0] for x in self.SITES], variable=site_var, state="readonly", width=260,
                        command=pick).pack(side="left")
        ctk.CTkLabel(row, text="  used for  ", font=F(12), text_color=C("muted")).pack(side="left")
        ctk.CTkComboBox(row, values=["Stocks", "Cash Box (funds)"], variable=use_var, state="readonly",
                        width=170).pack(side="left")
        ctk.CTkEntry(win, textvariable=url_var, height=34, fg_color=C("surface2"), border_color=C("border")).pack(
            fill="x", padx=20, pady=6)
        logbox = ctk.CTkTextbox(win, height=330, font=("Consolas", 12))
        logbox.pack(fill="both", expand=True, padx=20, pady=6)
        pending = []

        def log(msg):
            pending.append(msg)

        def flush():
            while pending:
                logbox.insert("end", pending.pop(0) + "\n")
                logbox.see("end")
            if win.winfo_exists():
                win.after(300, flush)
        flush()
        btn = ctk.CTkButton(win, text="Find and connect", height=38)
        btn.pack(pady=(4, 14))

        def go():
            url = url_var.get().strip()
            if not url.lower().startswith("http"):
                return log("Paste the website address first (starting with https://).")
            fund = use_var.get().startswith("Cash")
            src = next((x[2] for x in self.SITES if x[0] == site_var.get()), "custom")
            if site_var.get().startswith("Other"):
                src = "snduk" if fund else "custom"
            if fund:
                held = [h for h in core.cashbox_holdings(s) if h["Open"]]
            else:
                held = [h for h in core.holdings(s.state, "Stocks", s.prices) if h["Open"]]
            syms = [h["Stock"] for h in held]
            names = {x: core.catalog_name(s.settings, x) for x in syms}
            btn.configure(state="disabled", text="Working…")
            logbox.delete("1.0", "end")

            def work():
                return sitefinder.find_source(url, syms, names, log=log)

            def done(res, err):
                btn.configure(state="normal", text="Find and connect")
                if err or not res:
                    return log("Error: " + str(err))
                if not res["ok"]:
                    log("\n✖ " + res.get("error", "Not found."))
                    try:
                        path = os.path.join(APP_DIR, "site_report.txt")
                        with open(path, "w", encoding="utf-8") as f:
                            f.write(f"Site: {url}\nSymbols: {syms}\n\n" + "\n".join(res["report"]) + "\n\nTried:\n" +
                                    "\n".join(res.get("candidates", [])))
                        log(f"A report was saved to:\n{path}\n(you can send it to me to fix it)")
                    except Exception:
                        pass
                    return
                st = s.settings
                st[f"{src}_url"], st[f"{src}_format"], st[f"{src}_path"] = res["url"], res["format"], ""
                st[f"{src}_headers"] = ";;".join(f"{k}: {v}" for k, v in res["headers"].items())
                if fund:
                    st["source_cashbox"] = src
                else:
                    st["price_source"] = src
                    if st.get("fallback_source", "none") in ("none", "", src):
                        st["fallback_source"] = "yahoo"
                    if not st.get("source_gold"):
                        st["source_gold"] = "yahoo"
                s.save_settings()
                log(f"\n✔ Connected.  Address: {res['url']}\nPrices found now:")
                for k, v in res["matched"].items():
                    log(f"    {k:<10} {v:,.4f}")
                miss = [x for x in syms if x not in res["matched"]]
                if miss:
                    log("Not on this site (they use the other source): " + ", ".join(miss))
                log("Now press 'Update prices' / 'Fetch online'.")
            self._bg(work, done)
        btn.configure(command=go)

    # ═════════════════════════ CASH FLOWS ════════════════════════════
    def page_cashflows(self):
        s = self.store
        page, actions = self.new_page("Money In / Out", "Deposits to and withdrawals from your broker account")
        edit = lambda: self.cf_dialog(tbl.selected())
        delete = lambda: self.delete_selected(tbl, "CashFlows")
        self.btn(actions, "＋  New movement", lambda: self.cf_dialog(), "primary").pack(side="left", padx=4)
        self.btn(actions, "🎯  End of year", self.eoy_dialog, "ghost").pack(side="left", padx=4)
        self.btn(actions, "✎  Edit", edit, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Delete", delete, "danger").pack(side="left", padx=4)
        dep, wd, net = s.cash
        self.kpi_row(page, [("TOTAL DEPOSITS", money(dep), "", C("green"), "green"),
                            ("TOTAL WITHDRAWALS", money(wd), "", C("red"), "red"),
                            ("NET DEPOSITED", money(net), "", None, "accent"),
                            ("BROKER CASH NOW", money(s.broker_cash()), "after trades, dividends and fees",
                             self.pn(s.broker_cash()), "amber")])
        self.toolbar(page, search=False, dates=True)
        tbl = DataTable(page, [("_row", "Row", 60, "int"), ("Date", "Date", 110, "text"), ("Type", "Type", 110, "text"),
                               ("Amount", "Amount", 130, "money"), ("Flow Type", "Flow", 110, "text"),
                               ("Notes", "Notes", 340, "text")],
                        on_open=edit, on_delete=delete, height=16,
                        tag_fn=lambda r: "profit" if str(r.get("Type", "")).upper() == "DEPOSIT" else "loss")
        tbl.filter_fn = self.in_range
        self.bind_filters(tbl)
        tbl.set_rows(sorted(s.cf, key=lambda r: r["Date"], reverse=True))
        self.table_box(page, tbl)

    def cf_dialog(self, row=None):
        init = dict(row) if row else {"Date": datetime.now().strftime(DATE_FMT), "Type": "DEPOSIT",
                                       "Flow Type": "NORMAL"}
        fields = [{"name": "Date", "label": "Date (YYYY-MM-DD)", "kind": "date"},
                  {"name": "Type", "label": "Type", "kind": "combo", "values": ["DEPOSIT", "WITHDRAW"]},
                  {"name": "Amount", "label": "Amount"},
                  {"name": "Flow Type", "label": "Flow type", "kind": "combo", "values": FLOW_TYPES},
                  {"name": "Notes", "label": "Notes", "span": 2}]

        def submit(v):
            date_ok(v["Date"])
            amount = float(v["Amount"].replace(",", ""))
            if amount < 0:
                return "Amount cannot be negative."
            data = {"Date": v["Date"].strip(), "Type": v["Type"], "Amount": amount,
                    "Flow Type": v["Flow Type"] or "NORMAL", "Notes": v["Notes"]}
            return self.run_write(lambda: self.store.write_simple("CashFlows", CF_HEADERS,
                                                                  row["_row"] if row else None, data),
                                  "Movement saved")
        FormDialog(self, "Edit movement" if row else "New movement", fields, init, submit)

    def eoy_dialog(self):
        fields = [{"name": "Year", "label": "Year"}, {"name": "Amount", "label": "Amount"},
                  {"name": "Notes", "label": "Notes", "span": 2}]

        def submit(v):
            y = v["Year"].strip()
            if not y.isdigit():
                return "Enter a valid year (e.g. 2026)."
            amount = float(v["Amount"].replace(",", ""))
            if amount < 0:
                return "Amount cannot be negative."
            data = {"Date": f"{y}-12-31", "Type": "DEPOSIT", "Amount": amount, "Flow Type": "YEAR_END",
                    "Notes": v["Notes"] or "End of year"}
            return self.run_write(lambda: self.store.write_simple("CashFlows", CF_HEADERS, None, data),
                                  f"End-of-year deposit saved for {y}")
        FormDialog(self, "End-of-year deposit", fields,
                   {"Year": str(datetime.now().year), "Notes": "End of year adjustment"}, submit)

    # ═════════════════════════ CLOUDS ════════════════════════════════
    def page_clouds(self):
        s = self.store
        page, actions = self.new_page("Clouds Savings",
                                      "Savings account with DAILY compounding interest (deposit earns from next day)",
                                      scroll=True)
        edit = lambda: self.cl_dialog(tbl.selected())
        delete = lambda: self.delete_selected(tbl, "Clouds")
        self.btn(actions, "＋  New movement", lambda: self.cl_dialog(), "primary").pack(side="left", padx=4)
        self.btn(actions, "✎  Edit", edit, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Delete", delete, "danger").pack(side="left", padx=4)
        dep, wd, net = s.clouds_tot
        self.kpi_row(page, [("NET DEPOSITED", money(net), f"in {money(dep)} · out {money(wd)}", None, "accent"),
                            ("INTEREST EARNED", money(s.clouds_interest), f"{s.clouds_months} months · daily compound",
                             self.pn(s.clouds_interest), "green"),
                            ("FINAL BALANCE", money(s.clouds_final), "with interest", None, "amber")])
        rate_card = self.card(page)
        rate_card.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(rate_card, text="Annual interest rate %", font=F(12, "bold"),
                     text_color=C("muted")).pack(side="left", padx=(16, 8), pady=14)
        rate_var = tk.StringVar(value=f"{s.clouds_rate:g}")
        ctk.CTkEntry(rate_card, textvariable=rate_var, width=100, height=34, fg_color=C("surface2"),
                     border_color=C("border")).pack(side="left")

        def save_rate():
            s.set_rate(num(rate_var.get()))          # saves the setting and recalculates
            self.navigate("clouds", record=False)
            self.toast(f"Rate set to {s.clouds_rate:g}%")
        self.btn(rate_card, "Save rate & recalculate", save_rate, "primary").pack(side="left", padx=12)

        box = self.card(page)
        box.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(box, text="Balance growth (daily interest)", font=F(14, "bold"),
                     text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 0))
        LineChart(box, s.clouds_series).pack(fill="x", padx=10, pady=(0, 10))
        tbl = DataTable(page, [("_row", "Row", 60, "int"), ("Date", "Date", 120, "text"), ("Type", "Type", 120, "text"),
                               ("Amount", "Amount", 140, "money"), ("Notes", "Notes", 360, "text")],
                        on_open=edit, on_delete=delete, height=10,
                        tag_fn=lambda r: "profit" if str(r.get("Type", "")).upper() == "DEPOSIT" else "loss")
        tbl.set_rows(sorted(s.cl, key=lambda r: r["Date"], reverse=True))
        tbl.pack(fill="x", padx=24, pady=(6, 24))
        self.current_table = tbl

    def cl_dialog(self, row=None):
        init = dict(row) if row else {"Date": datetime.now().strftime(DATE_FMT), "Type": "DEPOSIT"}
        fields = [{"name": "Date", "label": "Date (YYYY-MM-DD)", "kind": "date"},
                  {"name": "Type", "label": "Type", "kind": "combo", "values": ["DEPOSIT", "WITHDRAW"]},
                  {"name": "Amount", "label": f"Amount ({self.cur})"},
                  {"name": "Notes", "label": "Notes", "span": 2}]

        def submit(v):
            date_ok(v["Date"])
            amount = float(v["Amount"].replace(",", ""))
            if amount <= 0:
                return "Amount must be positive."
            data = {"Date": v["Date"].strip(), "Type": v["Type"], "Amount": amount, "Notes": v["Notes"]}
            return self.run_write(lambda: self.store.write_simple("Clouds", CLOUDS_HEADERS,
                                                                  row["_row"] if row else None, data),
                                  "Clouds movement saved")
        FormDialog(self, "Edit movement" if row else "New Clouds movement", fields, init, submit)

    # ═════════════════════════ GOLD ══════════════════════════════════
    def page_gold(self):
        s = self.store
        s.recalc()                      # refresh the gold rows
        self._sync_banner()
        page, actions = self.new_page("Gold Portfolio",
                                      "Gold holdings tracked in grams · price/gram drives market value", scroll=True)
        core.sync_gold_price(s.settings)
        g = s.gold()
        edit = lambda: self.gold_dialog(tbl.selected())
        delete = lambda: self.delete_selected(tbl, core.GOLD_FILE_SHEET)
        self.btn(actions, "＋  New gold trade", lambda: self.gold_dialog(), "primary").pack(side="left", padx=4)
        self.btn(actions, "✎  Edit", edit, "ghost").pack(side="left", padx=4)
        self.btn(actions, "🗑  Delete", delete, "danger").pack(side="left", padx=4)
        self.btn(actions, "🌐  Fetch gold price", lambda: self.fetch_online(only_gold=True), "ghost").pack(side="left", padx=4)
        self.btn(actions, "⭳  CSV", lambda: tbl.export_csv("gold.csv"), "ghost").pack(side="left", padx=4)
        avg = g["cost"] / g["grams"] if g["grams"] else 0.0
        self.kpi_row(page, [
            ("TOTAL GRAMS", f"{fmt_qty(g['grams'])} g", " · ".join(f"{b['karat']}k {fmt_qty(b['grams'])} g"
                                                                  for b in g["by_karat"] if b["grams"] > 1e-12)
             or f"avg cost {fmt_num(avg, 2)} / g", None, "accent"),
            ("MARKET VALUE", money(g["value"]),
             ("each karat at its own price" + (f" · {s.settings['gold_price_updated']}"
                                               if s.settings.get("gold_price_updated") else ""))
             if g["priced"] else "no price set - showing cost", None, "green"),
            ("PAID FOR HELD GOLD", money(g["cost"]), f"avg {fmt_num(avg, 2)} / g · what you paid for the grams you still hold", None, "accent"),
            ("UNREALIZED P/L", money(g["unreal"]), "market value − paid", self.pn(g["unreal"]), "amber"),
            ("REALIZED P/L", money(g["realized"]), "from SELL", self.pn(g["realized"]), "green"),
        ])
        pcard = self.card(page)
        pcard.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(pcard, text=f"Gold price per gram ({self.cur}) by karat", font=F(14, "bold"),
                     text_color=C("text")).pack(anchor="w", padx=16, pady=(12, 0))
        ctk.CTkLabel(pcard, text="Edit any price. A box left empty is worked out from a filled one "
                                 "(21k = 24k price × 21/24). Each trade is valued at the price of ITS karat.",
                     font=F(11), text_color=C("muted")).pack(anchor="w", padx=16)
        row1 = ctk.CTkFrame(pcard, fg_color="transparent")
        row1.pack(fill="x", padx=16, pady=(8, 4))
        table = core.gold_price_table(s.settings)
        kvars = {}
        for k in core.KARATS:
            cell = ctk.CTkFrame(row1, fg_color="transparent")
            cell.pack(side="left", padx=(0, 18))
            ctk.CTkLabel(cell, text=f"{k} karat", font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
            kvars[k] = tk.StringVar(value=fmt_num(table[k], 2).replace(",", "") if table[k] else "")
            ctk.CTkEntry(cell, textvariable=kvars[k], width=130, height=34, fg_color=C("surface2"),
                         border_color=C("border")).pack(anchor="w")
        hold_cell = ctk.CTkFrame(row1, fg_color="transparent")
        hold_cell.pack(side="left", padx=(0, 18))
        ctk.CTkLabel(hold_cell, text="Default karat for new trades", font=F(11, "bold"),
                     text_color=C("muted")).pack(anchor="w")
        hold_var = tk.StringVar(value=f"{num(s.settings.get('gold_karat', 24)):g}")
        ctk.CTkComboBox(hold_cell, values=[str(k) for k in core.KARATS], variable=hold_var, state="readonly",
                        width=130).pack(anchor="w")

        def save_price():
            try:
                core.set_gold_prices(s.settings, {k: num(v.get()) for k, v in kvars.items()},
                                     datetime.now().strftime(DATE_FMT))
            except ValueError as e:
                return self.toast(str(e), "err")
            s.settings["gold_karat"] = int(num(hold_var.get()) or 24)
            core.sync_gold_price(s.settings)
            s.save_settings()
            self.navigate("gold", record=False)
            self.toast("Gold prices saved")
        self.btn(row1, "Save prices", save_price, "primary").pack(side="left", pady=(18, 0))
        ctk.CTkFrame(pcard, height=10, fg_color="transparent").pack()

        self.section(page, "Holdings by karat  (each karat has its own average cost)")
        kt = DataTable(page, [("karat", "Karat", 70, "text"), ("grams", "Grams", 100, "qty"),
                              ("avg", "Avg cost / g", 110, "price"), ("cost", "Cost", 120, "money"),
                              ("price", "Price / g", 100, "price"), ("value", "Market value", 120, "money"),
                              ("unreal", "Unrealized", 110, "money"), ("realized", "Realized", 110, "money")],
                       tag_fn=lambda r: pl_tag(r["unreal"] + r["realized"]), height=3)
        kt.set_rows([dict(b, karat=f"{b['karat']}k", price=b["price"] or None) for b in g["by_karat"]])
        kt.pack(fill="x", padx=24, pady=(0, 6))
        tbl = DataTable(page, [
            ("_row", "Row", 50, "int"), ("Date", "Date", 90, "text"), ("Type", "Type", 70, "text"),
            ("Karat", "Karat", 60, "int"), ("Grams", "Grams", 80, "qty"), ("Price", "Price / g", 90, "price"), ("Fees", "Fees", 70, "money"),
            ("Invoice Total", "Invoice", 110, "money"), ("Grams Before", "Grams Before", 100, "qty"),
            ("Avg Cost Before", "Avg Cost Before", 110, "price"), ("Grams After", "Grams After", 100, "qty"),
            ("Avg Cost After", "Avg Cost After", 110, "price"), ("Realized Gain/Loss", "Realized", 100, "money"),
            ("Transaction P/L %", "Tx P/L %", 80, "pct"), ("Notes", "Notes", 220, "text")],
            on_open=edit, on_delete=delete, height=12, table_id="gold", prefs=s.settings,
            tag_fn=lambda r: pl_tag(r.get("Realized Gain/Loss")))
        tbl.set_rows(sorted(s.gold_rows, key=lambda r: (r["Date"], r["_row"]), reverse=True))
        tbl.pack(fill="x", padx=24, pady=(6, 24))
        self.current_table = tbl

    def gold_dialog(self, row=None):
        s = self.store
        init = dict(row) if row else {"Date": datetime.now().strftime(DATE_FMT), "Type": "BUY"}
        if not init.get("Karat"):
            init["Karat"] = s.default_karat
        init["Karat"] = str(int(num(init["Karat"])))
        for k in ("Grams", "Price", "Fees"):
            if init.get(k) not in (None, ""):
                init[k] = fmt_num(init[k], 6).replace(",", "")
        if row and init.get("Invoice Total") not in (None, ""):
            init["Invoice Total"] = fmt_num(init["Invoice Total"], 4).replace(",", "")
        fields = [{"name": "Date", "label": "Date (YYYY-MM-DD)", "kind": "date"},
                  {"name": "Type", "label": "Type", "kind": "combo", "values": core.GOLD_TYPES},
                  {"name": "Karat", "label": "Karat (24 / 21 / 18)", "kind": "combo",
                   "values": [str(k) for k in core.KARATS]},
                  {"name": "Grams", "label": "Grams"},
                  {"name": "Price", "label": "Price per gram"},
                  {"name": "Fees", "label": "Fees"},
                  {"name": "Invoice Total", "label": "Invoice Total (auto)", "kind": "readonly"},
                  {"name": "Notes", "label": "Notes", "span": 2}]

        def build(v):
            typ = v["Type"].upper()
            g, p, f = num(v["Grams"]), num(v["Price"]), num(v["Fees"])
            inv = g * p - f if typ == "SELL" else g * p + f
            return typ, g, p, f, inv

        def live(dlg):
            v = dlg.get()
            typ, g, p, f, inv = build(v)
            dlg.set("Invoice Total", fmt_num(inv, 2).replace(",", ""))
            dlg.hint.configure(text=("Gold sold in grams. Invoice = grams × price − fees." if typ == "SELL"
                                     else "Gold bought in grams. Invoice = grams × price + fees.")
                                    + "   ·   Currently held: " + (" · ".join(
                                        f"{fmt_qty(pl['grams'])} g of {k}k"
                                        for k, pl in sorted(s.gold_state.get("pools", {}).items(), reverse=True)
                                        if pl["grams"] > 1e-12) or "none"))
            msg = ""
            if g > 0 and p > 0 and typ in core.GOLD_TYPES:
                try:
                    date_ok(v["Date"])
                    s.check_gold(row["_row"] if row else None,
                                 {"Date": v["Date"].strip(), "Type": typ, "Karat": int(num(v["Karat"]) or 0), "Grams": g, "Price": p, "Fees": f,
                                  "Invoice Total": inv, "Notes": v["Notes"]})
                except ValueError as e:
                    msg = "" if "time data" in str(e) else str(e)
            dlg.err.configure(text=msg)

        def submit(v):
            date_ok(v["Date"])
            typ, g, p, f, inv = build(v)
            if typ not in core.GOLD_TYPES:
                return "Choose BUY or SELL."
            if g <= 0:
                return "Grams must be positive."
            if p <= 0:
                return "Price per gram must be positive."
            if f < 0 or inv < 0:
                return "Fees and invoice total cannot be negative."
            karat = int(num(v["Karat"]) or 0)
            if karat not in core.KARATS:
                return "Choose the karat: 24, 21 or 18."
            data = {"Date": v["Date"].strip(), "Type": typ, "Karat": karat, "Grams": g, "Price": p, "Fees": f,
                    "Invoice Total": inv, "Notes": v["Notes"]}
            s.check_gold(row["_row"] if row else None, data)          # reject BEFORE touching Excel
            return self.run_write(lambda: s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS,
                                                         row["_row"] if row else None, data),
                                  "Gold trade updated" if row else "Gold trade saved")
        FormDialog(self, "Edit gold trade" if row else "New gold trade", fields, init, submit, live=live,
                   submit_text="Update" if row else "Save")

    # ═════════════════════════ ANALYTICS ═════════════════════════════
    def page_analytics(self):
        s = self.store
        page, actions = self.new_page("Analytics", "Performance, trade statistics and dividends", scroll=True)
        bar = ctk.CTkFrame(page, fg_color="transparent")
        bar.pack(fill="x", padx=24, pady=(0, 6))
        src_var = tk.StringVar(value=self.analytics_source)

        def switch(v):
            self.analytics_source = v
            self.navigate("analytics", record=False)
        ctk.CTkSegmentedButton(bar, values=["Stocks", "Cash Box", "Both"], variable=src_var, command=switch,
                               height=34, selected_color=C("accent"), selected_hover_color=C("accent_hover"),
                               unselected_color=C("surface2"), font=F(12)).pack(side="left")
        src = self.analytics_source
        rows = {"Stocks": s.tx, "Cash Box": s.cb, "Both": s.tx + s.cb}[src]
        states = {"Stocks": [s.state], "Cash Box": [s.cb_state], "Both": [s.state, s.cb_state]}[src]
        if src == "Both":
            trades = core.trade_stats(s.tx)[1] + core.trade_stats(s.cb)[1]
            trades.sort(key=lambda t: t["date"])
            stats = core.stats_from_trades(trades)
        else:
            stats, trades = core.trade_stats(rows)
        xr = s.xirr()
        pf = stats["profit_factor"]
        self.kpi_row(page, [
            ("XIRR (ANNUAL)", "n/a" if xr is None else ("••" if PRIV["on"] else f"{xr:.2%}"),
             "whole account, from your dated deposits", self.pn(xr), "accent"),
            ("WIN RATE", pct(stats["win_rate"]), f"{stats['wins']} wins · {stats['losses']} losses · {stats['count']} sells",
             None, "green"),
            ("PROFIT FACTOR", "n/a" if pf is None else f"{pf:.2f}", "gross profit ÷ gross loss", None, "amber"),
            ("AVG HOLDING", f"{stats['avg_hold']:.0f} days", "from average purchase date", None, "accent"),
        ])
        self.kpi_row(page, [
            ("AVG WIN", money(stats["avg_win"]), "per winning sell", C("green"), "green"),
            ("AVG LOSS", money(stats["avg_loss"]), "per losing sell", C("red"), "red"),
            ("BEST TRADE", money(stats["best"]["pnl"]) if stats["best"] else "—",
             f"{stats['best']['stock']} · {stats['best']['date']}" if stats["best"] else "", None, "green"),
            ("WORST TRADE", money(stats["worst"]["pnl"]) if stats["worst"] else "—",
             f"{stats['worst']['stock']} · {stats['worst']['date']}" if stats["worst"] else "", None, "red"),
        ])
        alloc = core.asset_allocation(s)
        total_alloc = sum(v for _l, v in alloc) or 1
        self.section(page, "Asset allocation (GOLD-tagged Cash Box notes moved to Gold)")
        self.kpi_row(page, [(f"{lab.upper()} %", pct(val / total_alloc), money(val), None, acc)
                            for (lab, val), acc in zip(alloc, ("accent", "amber", "green", "red"))])
        acard = self.card(page)
        acard.pack(fill="x", padx=24, pady=6)
        DonutChart(acard, alloc, center_label="Total").pack(fill="x", padx=10, pady=(6, 10))
        months = merge_months(*{"Stocks": [s.stock_months], "Cash Box": [s.cb_months],
                                "Both": [s.stock_months, s.cb_months]}[src])
        box = self.card(page)
        box.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(box, text="Cumulative profit · realized + dividends", font=F(14, "bold"),
                     text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 0))
        LineChart(box, core.cumulative_profit(months), color=C_GREEN, height=230,
                  empty_msg="Profit curve appears after your first SELL or dividend").pack(
            fill="x", padx=10, pady=(0, 10))

        self.section(page, "Dividends by stock and year  (yield = total ÷ current remaining cost)")
        div_rows, years = core.dividend_table(rows, states)
        cols = [("Stock", "Stock", 100, "text")] + [(str(y), str(y), 100, "money") for y in years] + \
               [("Total", "Total", 110, "money"), ("Yield", "Yield on cost", 110, "pct")]
        dt = DataTable(page, cols, height=min(8, max(3, len(div_rows))))
        dt.set_rows(div_rows)
        dt.pack(fill="x", padx=24, pady=(0, 6))

        self.section(page, "Closed trades (each SELL)")
        tt = DataTable(page, [("date", "Date", 100, "text"), ("stock", "Stock", 100, "text"),
                              ("pnl", "Profit / Loss", 130, "money"), ("pct", "Return %", 100, "pct"),
                              ("hold", "Days held", 90, "int")],
                       tag_fn=lambda r: pl_tag(r["pnl"]), height=10)
        tt.set_rows(sorted(trades, key=lambda t: t["date"], reverse=True))
        tt.pack(fill="x", padx=24, pady=(0, 24))
        self.btn(actions, "⭳  Trades CSV", lambda: tt.export_csv("closed_trades.csv"), "ghost").pack(side="left", padx=4)

    # ═════════════════════════ REPORTS ═══════════════════════════════
    def page_reports(self):
        page, actions = self.new_page("Reports", "Yearly and monthly summaries", scroll=True)
        bar = ctk.CTkFrame(page, fg_color="transparent")
        bar.pack(fill="x", padx=24, pady=(0, 8))
        names = {"Yearly": "yearly", "Stocks monthly": "stocks_m", "Cash Box monthly": "cb_m", "Deposits": "deposits"}
        rev = {v: k for k, v in names.items()}
        var = tk.StringVar(value=rev[self.report_kind])
        body = ctk.CTkFrame(page, fg_color="transparent")

        def switch(label):
            self.report_kind = names[label]
            for w in body.winfo_children():
                w.destroy()
            getattr(self, f"_report_{self.report_kind}")(body)
        ctk.CTkSegmentedButton(bar, values=list(names), variable=var, command=switch, height=36,
                               selected_color=C("accent"), selected_hover_color=C("accent_hover"),
                               unselected_color=C("surface2"), font=F(12)).pack(side="left")
        self.btn(actions, "📄  PDF statement", self.export_pdf, "primary").pack(side="left", padx=4)
        self.btn(actions, "⭳  Export CSV", lambda: self.current_table and self.current_table.export_csv(
            f"report_{self.report_kind}.csv"), "ghost").pack(side="left", padx=4)
        body.pack(fill="both", expand=True)
        switch(rev[self.report_kind])

    def export_pdf(self):
        path = filedialog.asksaveasfilename(title="Save PDF statement", defaultextension=".pdf",
                                            initialfile=f"statement_{datetime.now():%Y-%m-%d}.pdf",
                                            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            import report_pdf
            report_pdf.build_pdf(path, self.store, mask=PRIV["on"])
        except Exception as e:
            return messagebox.showerror("PDF statement", str(e))
        self.toast("PDF saved")
        open_path(path)

    def info_card(self, parent, title, rows, col_):
        card = self.card(parent)
        card.grid(row=0, column=col_, sticky="nsew", padx=6, pady=4)
        ctk.CTkLabel(card, text=title, font=F(14, "bold"), text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 6))
        for label, value, color in rows:
            r = ctk.CTkFrame(card, fg_color="transparent")
            r.pack(fill="x", padx=16, pady=2)
            ctk.CTkLabel(r, text=label, font=F(12), text_color=C("muted")).pack(side="left")
            ctk.CTkLabel(r, text=value, font=F(12, "bold"), text_color=color or C("text")).pack(side="right")
        ctk.CTkFrame(card, height=8, fg_color="transparent").pack()

    def _report_yearly(self, body):
        s = self.store
        years = sorted(set(s.cf_years) | set(s.stock_years) | set(s.cb_years))
        if not years:
            ctk.CTkLabel(body, text="No data yet.", font=F(14), text_color=C("muted")).pack(pady=40)
            return
        rows = []
        for y in years:
            cf = s.cf_years.get(y, {})
            sy, cy = s.stock_years.get(y, {}), s.cb_years.get(y, {})
            rows.append({"Year": str(y), "dep": cf.get("total_deposits", 0.0), "ye": cf.get("year_end_deposits", 0.0),
                         "wd": cf.get("total_withdrawals", 0.0), "net": cf.get("net", 0.0),
                         "months": cf.get("months_with_deposits", 0), "avg": cf.get("avg_deposit", 0.0),
                         "sp": sy.get("profit", 0.0), "cp": cy.get("profit", 0.0),
                         "fees": sy.get("fees", 0.0) + cy.get("fees", 0.0),
                         "tp": sy.get("profit", 0.0) + cy.get("profit", 0.0)})
        chart_card = self.card(body)
        chart_card.pack(fill="x", padx=24, pady=6)
        BarChart(chart_card, [r["Year"] for r in rows], [
            ("Stocks", C_BLUE, [r["sp"] for r in rows]), ("Cash Box", "#F59E0B", [r["cp"] for r in rows])],
            height=220).pack(fill="x", padx=10, pady=10)
        tbl = DataTable(body, [("Year", "Year", 70, "text"), ("dep", "Total Deposits", 120, "money"),
                               ("ye", "Year-End Dep.", 120, "money"), ("wd", "Withdrawals", 110, "money"),
                               ("net", "Net Dep.", 110, "money"), ("months", "Months", 70, "int"),
                               ("avg", "Avg Dep/Month", 120, "money"), ("sp", "Stocks Profit", 120, "money"),
                               ("cp", "Cash Box Profit", 120, "money"), ("tp", "Total Profit", 120, "money"),
                               ("fees", "Fees", 100, "money")],
                        tag_fn=lambda r: pl_tag(r["tp"]), height=min(8, len(rows) + 1))
        tbl.set_rows(rows)
        tbl.pack(fill="x", padx=24, pady=6)
        self.current_table = tbl

        self.section(body, "Year detail")
        sel = tk.StringVar(value=str(years[-1]))
        holder = ctk.CTkFrame(body, fg_color="transparent")

        def show(ys):
            for w in holder.winfo_children():
                w.destroy()
            y = int(ys)
            holder.grid_columnconfigure((0, 1, 2), weight=1, uniform="i")
            cf = s.cf_years.get(y, {"total_deposits": 0.0, "year_end_deposits": 0.0, "total_withdrawals": 0.0,
                                    "net": 0.0, "months_with_deposits": 0, "avg_deposit": 0.0})
            blank = {"buy": 0.0, "sell": 0.0, "realized": 0.0, "dividends": 0.0, "profit": 0.0, "fees": 0.0}
            sy, cy = s.stock_years.get(y, blank), s.cb_years.get(y, blank)
            sa = s.stock_avg.get(y, {"avg_per_month": 0.0, "months_with_buy": 0})
            ca = s.cb_avg.get(y, {"avg_per_month": 0.0, "months_with_buy": 0})
            self.info_card(holder, f"Cash flows {y}", [
                ("Total deposits", money(cf["total_deposits"]), None),
                ("Year-end deposits", money(cf["year_end_deposits"]), None),
                ("Total withdrawals", money(cf["total_withdrawals"]), None),
                ("Net deposited", money(cf["net"]), None),
                ("Months with deposits", str(cf["months_with_deposits"]), None),
                ("Avg deposit / month", money(cf["avg_deposit"]), None)], 0)
            for ci, (title, d, a) in enumerate((("Stocks", sy, sa), ("Cash Box", cy, ca)), start=1):
                self.info_card(holder, f"{title} {y}", [
                    ("Total BUY", money(d["buy"]), None), ("Total SELL", money(d["sell"]), None),
                    ("Net paid", money(d["buy"] - d["sell"]), None),
                    ("Months with BUY", str(a.get("months_with_buy", 0)), None),
                    ("Avg paid / month", money(a.get("avg_per_month", 0.0)), None),
                    ("Realized P/L", money(d["realized"]), self.pn(d["realized"])),
                    ("Dividends", money(d["dividends"]), None),
                    ("Fees", money(d.get("fees", 0.0)), None),
                    ("PROFIT", money(d["profit"]), self.pn(d["profit"]))], ci)
        ctk.CTkSegmentedButton(body, values=[str(y) for y in years], variable=sel, command=show, height=32,
                               selected_color=C("accent"), unselected_color=C("surface2")).pack(
            anchor="w", padx=24, pady=4)
        holder.pack(fill="x", padx=18, pady=(4, 24))
        show(sel.get())

    def _monthly(self, body, months):
        if not months:
            ctk.CTkLabel(body, text="No transactions yet.", font=F(14), text_color=C("muted")).pack(pady=40)
            return
        keys = sorted(months)
        card = self.card(body)
        card.pack(fill="x", padx=24, pady=6)
        BarChart(card, keys[-24:], [("Profit", C_BLUE, [months[k]["profit"] for k in keys[-24:]])],
                 height=210).pack(fill="x", padx=10, pady=10)
        rows = [{"Month": k, "buy": months[k]["buy"], "sell": months[k]["sell"], "rea": months[k]["realized"],
                 "div": months[k]["dividends"], "profit": months[k]["profit"]} for k in keys]
        tot = lambda f: sum(r[f] for r in rows)
        tbl = DataTable(body, [("Month", "Month", 100, "text"), ("buy", "Buy (paid)", 150, "money"),
                               ("sell", "Sell (got)", 150, "money"), ("rea", "Realized P/L", 150, "money"),
                               ("div", "Dividends", 150, "money"), ("profit", "Profit", 150, "money")],
                        tag_fn=lambda r: pl_tag(r["profit"]), height=12)
        tbl.set_rows(rows, footer=("TOTAL", money(tot("buy")), money(tot("sell")), money(tot("rea")),
                                   money(tot("div")), money(tot("profit"))))
        tbl.pack(fill="x", padx=24, pady=(6, 24))
        self.current_table = tbl

    def _report_stocks_m(self, body):
        self._monthly(body, self.store.stock_months)

    def _report_cb_m(self, body):
        self._monthly(body, self.store.cb_months)

    def _report_deposits(self, body):
        s = self.store
        if not s.cf_years:
            ctk.CTkLabel(body, text="No cash flow data yet.", font=F(14), text_color=C("muted")).pack(pady=40)
            return
        years = sorted(s.cf_years)
        sel = tk.StringVar(value=str(years[-1]))
        holder = ctk.CTkFrame(body, fg_color="transparent")

        def show(ys):
            for w in holder.winfo_children():
                w.destroy()
            d = s.cf_years[int(ys)]
            top = ctk.CTkFrame(holder, fg_color="transparent")
            top.pack(fill="x", padx=18)
            top.grid_columnconfigure((0, 1), weight=1, uniform="d")
            self.info_card(top, f"Deposits {ys}", [
                ("Total deposits", money(d["total_deposits"]), None),
                ("   NORMAL", money(d["total_deposits"] - d["year_end_deposits"]), None),
                ("   YEAR_END", money(d["year_end_deposits"]), None),
                ("Total withdrawals", money(d["total_withdrawals"]), None),
                ("Net deposited", money(d["net"]), None),
                ("Months deposited", str(d["months_with_deposits"]), None),
                ("Avg deposit / month", money(d["avg_deposit"]), None)], 0)
            rows = [{"Month": m, "dep": md["deposits"], "ye": md["year_end"], "wd": md["withdrawals"],
                     "net": md["net"], "count": md["count"]} for m, md in sorted(d["months"].items())]
            tbl = DataTable(holder, [("Month", "Month", 110, "text"), ("dep", "Deposits", 150, "money"),
                                     ("ye", "Year-End", 140, "money"), ("wd", "Withdrawals", 150, "money"),
                                     ("net", "Net", 150, "money"), ("count", "Count", 80, "int")], height=12)
            tbl.set_rows(rows, footer=("TOTAL", money(d["total_deposits"]), money(d["year_end_deposits"]),
                                       money(d["total_withdrawals"]), money(d["net"]), str(d["months_with_deposits"])))
            tbl.pack(fill="x", padx=24, pady=8)
            self.current_table = tbl
        ctk.CTkSegmentedButton(body, values=[str(y) for y in years], variable=sel, command=show, height=32,
                               selected_color=C("accent"), unselected_color=C("surface2")).pack(
            anchor="w", padx=24, pady=4)
        holder.pack(fill="x", pady=(4, 24))
        show(sel.get())

    # ═════════════════════════ CALCULATORS ═══════════════════════════
    def page_calc(self):
        page, _a = self.new_page("Calculators", "Simple interest · compound interest · monthly contributions")
        tabs = ctk.CTkTabview(page, fg_color=C("surface"), segmented_button_selected_color=C("accent"),
                              segmented_button_selected_hover_color=C("accent_hover"), corner_radius=14,
                              border_width=1, border_color=C("border"))
        tabs.pack(fill="both", expand=True, padx=24, pady=(0, 24))

        def simple(v):
            p, r, m = num(v["p"]), num(v["r"]), int(num(v["m"]))
            if p <= 0 or m <= 0:
                raise ValueError("Enter positive principal and months.")
            final, i = core.compound_interest(p, r, m, compound=False)
            return [("Interest earned", money(i)), ("Final amount", money(final)), ("Return", pct(i / p))]

        def comp(v):
            p, r, m = num(v["p"]), num(v["r"]), int(num(v["m"]))
            if p <= 0 or m <= 0:
                raise ValueError("Enter positive principal and months.")
            final, i = core.compound_interest(p, r, m, compound=v["c"])
            return [("Interest earned", money(i)), ("Final amount", money(final)), ("Return", pct(i / p))]

        def monthly(v):
            a, r, m = num(v["p"]), num(v["r"]), int(num(v["m"]))
            if a <= 0 or m <= 0:
                raise ValueError("Enter positive monthly amount and months.")
            final, contributed, i = core.monthly_contribution(a, r, m, compound=v["c"])
            return [("Total contributed", money(contributed)), ("Interest earned", money(i)),
                    ("Final amount", money(final)), ("Return", pct(i / contributed))]
        self.calc_panel(tabs.add("Simple interest"), f"Principal ({self.cur})", False, simple)
        self.calc_panel(tabs.add("Compound interest"), f"Principal ({self.cur})", True, comp)
        self.calc_panel(tabs.add("Monthly contribution"), f"Monthly amount ({self.cur})", True, monthly)

    def calc_panel(self, parent, first_label, has_toggle, fn):
        parent.grid_columnconfigure((0, 1), weight=1, uniform="p")
        left = ctk.CTkFrame(parent, fg_color="transparent")
        left.grid(row=0, column=0, sticky="nw", padx=20, pady=16)
        vars_ = {"p": tk.StringVar(), "r": tk.StringVar(), "m": tk.StringVar()}
        comp_var = tk.BooleanVar(value=True)
        for key, label in (("p", first_label), ("r", "Annual interest %"), ("m", "Months")):
            ctk.CTkLabel(left, text=label, font=F(11, "bold"), text_color=C("muted")).pack(anchor="w", pady=(8, 0))
            ctk.CTkEntry(left, textvariable=vars_[key], width=280, height=38, fg_color=C("surface2"),
                         border_color=C("border")).pack(anchor="w")
        if has_toggle:
            ctk.CTkSwitch(left, text="Compound monthly", variable=comp_var, progress_color=C("accent")).pack(
                anchor="w", pady=12)
        right = self.card(parent)
        right.grid(row=0, column=1, sticky="nsew", padx=20, pady=16)
        out = ctk.CTkFrame(right, fg_color="transparent")
        out.pack(fill="both", expand=True, padx=20, pady=16)
        ctk.CTkLabel(out, text="Enter values and press Calculate", font=F(12), text_color=C("muted")).pack(anchor="w")

        def go():
            for w in out.winfo_children():
                w.destroy()
            try:
                data = {k: v.get() for k, v in vars_.items()}
                data["c"] = comp_var.get()
                for label, value in fn(data):
                    ctk.CTkLabel(out, text=label, font=F(11, "bold"), text_color=C("muted")).pack(anchor="w", pady=(8, 0))
                    ctk.CTkLabel(out, text=value, font=F(22, "bold"), text_color=C("text")).pack(anchor="w")
            except Exception as e:
                ctk.CTkLabel(out, text=str(e), font=F(12, "bold"), text_color=C("red")).pack(anchor="w")
        self.btn(left, "Calculate", go, "primary", width=280).pack(anchor="w", pady=(6, 0))

    # ═════════════════════════ SETTINGS ══════════════════════════════
    def page_settings(self):
        s = self.store
        st = s.settings
        page, actions = self.new_page("Settings", "Currency, broker fees, alerts and backups", scroll=True)

        # ── general ──
        gen = self.card(page)
        gen.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(gen, text="General", font=F(15, "bold"), text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 4))
        grid = ctk.CTkFrame(gen, fg_color="transparent")
        grid.pack(fill="x", padx=16)
        vars_ = {"currency": tk.StringVar(value=str(st.get("currency", "EGP"))),
                 "keep_backups": tk.StringVar(value=str(st.get("keep_backups", 10))),
                 "concentration_pct": tk.StringVar(value=f"{num(st.get('concentration_pct', 30)):g}"),
                 "price_suffix": tk.StringVar(value=str(st.get("price_suffix", ".CA")))}
        labels = {"currency": "Currency label", "keep_backups": "Startup backups to keep",
                  "concentration_pct": "Concentration warning above (% of portfolio)",
                  "price_suffix": "Yahoo price suffix (EGX = .CA)"}
        for i, (k, v) in enumerate(vars_.items()):
            cell = ctk.CTkFrame(grid, fg_color="transparent")
            cell.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 30), pady=6)
            ctk.CTkLabel(cell, text=labels[k], font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
            ctk.CTkEntry(cell, textvariable=v, width=260, height=34, fg_color=C("surface2"),
                         border_color=C("border")).pack(anchor="w")
        cb_var = tk.BooleanVar(value=bool(st.get("cash_includes_cashbox", False)))
        ctk.CTkSwitch(gen, text="Broker cash and account value also include Cash Box trades", variable=cb_var,
                      font=F(12), progress_color=C("accent")).pack(anchor="w", padx=16, pady=(8, 4))

        def save_general():
            st["currency"] = vars_["currency"].get().strip() or "EGP"
            st["keep_backups"] = max(1, int(num(vars_["keep_backups"].get()) or 10))
            st["concentration_pct"] = max(0.0, num(vars_["concentration_pct"].get()))
            st["price_suffix"] = vars_["price_suffix"].get().strip()
            st["cash_includes_cashbox"] = bool(cb_var.get())
            s.save_settings()
            self.navigate("settings", record=False)
            self.toast("Settings saved")
        self.btn(gen, "Save settings", save_general, "primary").pack(anchor="w", padx=16, pady=(6, 16))

        # ── online price source ──
        srcc = self.card(page)
        srcc.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(srcc, text="Online price source", font=F(15, "bold"), text_color=C("text")).pack(
            anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(srcc, text="Used by Prices > Fetch online and Gold > Fetch gold price. Use Test to check a "
                                "source before relying on it.", font=F(11), text_color=C("muted")).pack(anchor="w", padx=16)
        url_hint = ("Paste the address of the page or data feed that shows ONE stock's price and put {symbol} where "
                    "the symbol goes (also {symbol_lower}, {suffix}). Then use Auto-detect: type the price you "
                    "see on that page and the app works out where it is. The Gold URL should return the price "
                    "PER GRAM (use {karat} to get 24/21/18 separately).\n"
                    "TABLE PAGES (EGX prices table, Mubasher market page...): if the page lists MANY stocks, paste its "
                    "address WITHOUT {symbol}. The app finds each of your symbols in the page (or in its JSON list) and "
                    "takes the number after it. Leave Path empty and press Test stock - if it picked the wrong column, "
                    "type a regex in Path with {symbol} in it, e.g.  {symbol}\\D+?[\\d.,]+\\s+([\\d.,]+)")
        hints = {
            "yahoo": "Needs:  py -m pip install yfinance.  Symbol + the Yahoo suffix in General above (Egyptian "
                     "stocks = .CA, e.g. COMI.CA). Gold = spot gold (GC=F) x USD/EGP (EGP=X) per gram.",
            "stooq": "Free CSV from stooq.com, nothing to install. The symbol is lower-cased and the suffix below is "
                     "added (e.g. aapl.us). Stooq may not list Egyptian stocks - press Test first. Gold = xauusd x usdegp.",
            "custom": "Any open JSON / CSV / text URL. " + url_hint,
            "mubasher": "Mubasher Trade / Mubasher.info. " + url_hint,
            "egx": "Official Egyptian Exchange website (egx.com.eg) or any feed it publishes. " + url_hint,
            "thndr": "THNDR. " + url_hint,
            "rubix": "Rubix / Mubasher Trade. Easiest: use the button 'Connect a site' on the Prices page - it finds "
                     "the price list by itself. " + url_hint,
            "snduk": "SNDUK funds. Easiest: use the button 'Connect a site' on the Prices page. " + url_hint,
        }
        key_of = lambda label: next((k for k, v in core.PRICE_SOURCES.items() if v == label), "yahoo")
        hint = ctk.CTkLabel(srcc, text="", font=F(11), text_color=C("muted"), wraplength=900, justify="left")
        # per-source URL profiles (url / gold url / format / path), edited in memory until "Save source"
        draft = {k: {"url": str(st.get(f"{k}_url", "")), "gold_url": str(st.get(f"{k}_gold_url", "")),
                     "format": str(st.get(f"{k}_format", "json")), "path": str(st.get(f"{k}_path", ""))}
                 for k in core.URL_SOURCES}
        cur_src = {"key": st.get("price_source", "yahoo") if st.get("price_source") in core.PRICE_SOURCES else "yahoo"}
        pv = {"stooq_suffix": tk.StringVar(value=str(st.get("stooq_suffix", ".us"))),
              "url": tk.StringVar(), "gold_url": tk.StringVar(), "path": tk.StringVar()}
        fmt_var = tk.StringVar(value="json")
        url_widgets = []

        def stash():
            k = cur_src["key"]
            if k in draft:
                draft[k] = {"url": pv["url"].get().strip(), "gold_url": pv["gold_url"].get().strip(),
                            "format": fmt_var.get(), "path": pv["path"].get().strip()}

        def load_profile():
            k = cur_src["key"]
            d = draft.get(k) or {"url": "", "gold_url": "", "format": "json", "path": ""}
            pv["url"].set(d["url"])
            pv["gold_url"].set(d["gold_url"])
            pv["path"].set(d["path"])
            fmt_var.set(d["format"])
            state = "normal" if k in core.URL_SOURCES else "disabled"
            for w in url_widgets:
                try:
                    w.configure(state=state)
                except Exception:
                    pass

        def on_src(label):
            stash()
            cur_src["key"] = key_of(label)
            hint.configure(text=hints[cur_src["key"]])
            load_profile()
        src_var = tk.StringVar(value=core.PRICE_SOURCES[cur_src["key"]])
        top = ctk.CTkFrame(srcc, fg_color="transparent")
        top.pack(fill="x", padx=16, pady=(8, 2))
        ctk.CTkLabel(top, text="Source", font=F(11, "bold"), text_color=C("muted")).pack(side="left", padx=(0, 10))
        ctk.CTkComboBox(top, values=list(core.PRICE_SOURCES.values()), variable=src_var, state="readonly",
                        width=300, command=on_src).pack(side="left")
        fb_var = tk.StringVar(value=core.PRICE_SOURCES.get(st.get("fallback_source"), "None"))
        ctk.CTkLabel(top, text="If a stock is not found, try", font=F(11, "bold"), text_color=C("muted")).pack(
            side="left", padx=(24, 10))
        ctk.CTkComboBox(top, values=["None"] + list(core.PRICE_SOURCES.values()), variable=fb_var,
                        state="readonly", width=300).pack(side="left")
        top2 = ctk.CTkFrame(srcc, fg_color="transparent")
        top2.pack(fill="x", padx=16, pady=(6, 2))
        same = "Same as Stocks"
        cb_var = tk.StringVar(value=core.PRICE_SOURCES.get(st.get("source_cashbox"), same))
        gd_var = tk.StringVar(value=core.PRICE_SOURCES.get(st.get("source_gold"), same))
        ctk.CTkLabel(top2, text="Cash Box prices from", font=F(11, "bold"), text_color=C("muted")).pack(
            side="left", padx=(0, 10))
        ctk.CTkComboBox(top2, values=[same] + list(core.PRICE_SOURCES.values()), variable=cb_var,
                        state="readonly", width=300).pack(side="left")
        ctk.CTkLabel(top2, text="Gold prices from", font=F(11, "bold"), text_color=C("muted")).pack(
            side="left", padx=(24, 10))
        ctk.CTkComboBox(top2, values=[same] + list(core.PRICE_SOURCES.values()), variable=gd_var,
                        state="readonly", width=300).pack(side="left")
        ctk.CTkLabel(srcc, text="Tip: keep Gold on Yahoo while Stocks / Cash Box use another site. Each URL-based "
                                "source (Custom, Mubasher, EGX, THNDR) keeps its own address, so e.g. Stocks = EGX and "
                                "Cash Box = Custom (your fund-prices page).", font=F(11), text_color=C("muted"),
                     wraplength=900, justify="left").pack(anchor="w", padx=16, pady=(2, 0))
        hint.pack(anchor="w", padx=16, pady=(2, 6))
        karat_var = tk.StringVar(value=f"{num(st.get('gold_karat', 24)):g}")
        grid2 = ctk.CTkFrame(srcc, fg_color="transparent")
        grid2.pack(fill="x", padx=16)

        def lab_entry(r, c, text, var, width=300, span=1, url=False):
            cell = ctk.CTkFrame(grid2, fg_color="transparent")
            cell.grid(row=r, column=c, columnspan=span, sticky="w", padx=(0, 20), pady=4)
            ctk.CTkLabel(cell, text=text, font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
            e = ctk.CTkEntry(cell, textvariable=var, width=width, height=34, fg_color=C("surface2"),
                             border_color=C("border"))
            e.pack(anchor="w")
            if url:
                url_widgets.append(e)
        lab_entry(0, 0, "Stooq suffix (e.g. .us)", pv["stooq_suffix"], 200)
        cellk = ctk.CTkFrame(grid2, fg_color="transparent")
        cellk.grid(row=0, column=1, sticky="w", padx=(0, 20), pady=4)
        ctk.CTkLabel(cellk, text="Default karat for new gold trades", font=F(11, "bold"),
                     text_color=C("muted")).pack(anchor="w")
        ctk.CTkComboBox(cellk, values=[str(k) for k in core.KARATS], variable=karat_var, state="readonly",
                        width=120).pack(anchor="w")
        lab_entry(1, 0, "Stocks URL  ({symbol} = one stock per page; none = table page)", pv["url"], 560, span=2, url=True)
        lab_entry(2, 0, "Gold URL  (price per gram; {karat} optional)", pv["gold_url"], 560, span=2, url=True)
        cellf = ctk.CTkFrame(grid2, fg_color="transparent")
        cellf.grid(row=3, column=0, sticky="w", padx=(0, 20), pady=4)
        ctk.CTkLabel(cellf, text="Format", font=F(11, "bold"), text_color=C("muted")).pack(anchor="w")
        fmt_box = ctk.CTkComboBox(cellf, values=["json", "csv", "text"], variable=fmt_var, state="readonly", width=140)
        fmt_box.pack(anchor="w")
        url_widgets.append(fmt_box)
        lab_entry(3, 1, "Path (json) / column (csv) / regex (text)", pv["path"], 300, url=True)
        on_src(src_var.get())

        ctk.CTkLabel(srcc, text="Fetch online updates:", font=F(11, "bold"), text_color=C("muted")).pack(
            anchor="w", padx=16, pady=(8, 0))
        chk = ctk.CTkFrame(srcc, fg_color="transparent")
        chk.pack(anchor="w", padx=16, pady=2)
        fv = {"fetch_stocks": tk.BooleanVar(value=bool(st.get("fetch_stocks", True))),
              "fetch_cashbox": tk.BooleanVar(value=bool(st.get("fetch_cashbox", True))),
              "fetch_gold": tk.BooleanVar(value=bool(st.get("fetch_gold", True)))}
        for k, text in (("fetch_stocks", "Stocks (and watchlist)"), ("fetch_cashbox", "Cash Box holdings"),
                        ("fetch_gold", "Gold prices (24k / 21k / 18k)")):
            ctk.CTkCheckBox(chk, text=text, variable=fv[k], font=F(12)).pack(side="left", padx=(0, 18))

        nv = {"news_sites_stocks": tk.StringVar(value=str(st.get("news_sites_stocks", ""))),
              "news_sites_funds": tk.StringVar(value=str(st.get("news_sites_funds", "")))}
        wide_var = tk.BooleanVar(value=bool(st.get("news_wide", True)))
        ctk.CTkCheckBox(srcc, text="News: if my sites have nothing, also search other Egyptian finance sites and the web",
                        variable=wide_var, font=F(12)).pack(anchor="w", padx=16, pady=(8, 0))
        auto_var = tk.BooleanVar(value=bool(st.get("auto_update_on_start", False)))
        ctk.CTkCheckBox(srcc, text="Update everything automatically when the app starts (prices, gold, iPad sync)",
                        variable=auto_var, font=F(12)).pack(anchor="w", padx=16, pady=(8, 2))
        nrow = ctk.CTkFrame(srcc, fg_color="transparent")
        nrow.pack(fill="x", padx=16, pady=(4, 2))
        for i, (k, text) in enumerate((("news_sites_stocks", "News sites for Stocks"),
                                       ("news_sites_funds", "News sites for Cash Box funds"))):
            cell = ctk.CTkFrame(nrow, fg_color="transparent")
            cell.grid(row=0, column=i, sticky="w", padx=(0, 20))
            ctk.CTkLabel(cell, text=text + "  (domains, comma separated)", font=F(11, "bold"),
                         text_color=C("muted")).pack(anchor="w")
            ctk.CTkEntry(cell, textvariable=nv[k], width=420, height=34, fg_color=C("surface2"),
                         border_color=C("border")).pack(anchor="w")

        def gather():
            stash()
            tmp = dict(st)
            tmp["price_source"] = cur_src["key"]
            tmp["fallback_source"] = next((k for k, v in core.PRICE_SOURCES.items() if v == fb_var.get()), "none")
            tmp["stooq_suffix"] = pv["stooq_suffix"].get().strip()
            for k, d in draft.items():
                tmp[f"{k}_url"], tmp[f"{k}_gold_url"] = d["url"], d["gold_url"]
                tmp[f"{k}_format"], tmp[f"{k}_path"] = d["format"], d["path"]
            tmp["gold_karat"] = int(num(karat_var.get()) or 24)
            tmp["source_cashbox"] = next((k for k, v in core.PRICE_SOURCES.items() if v == cb_var.get()), "")
            tmp["source_gold"] = next((k for k, v in core.PRICE_SOURCES.items() if v == gd_var.get()), "")
            return tmp

        def save_source():
            st.update(gather())
            for k, v in fv.items():
                st[k] = bool(v.get())
            for k, v in nv.items():
                st[k] = v.get().strip()
            st["auto_update_on_start"] = bool(auto_var.get())
            st["news_wide"] = bool(wide_var.get())
            core.sync_gold_price(st)
            s.save_settings()
            self.navigate("settings", record=False)
            self.toast("Price source saved")

        test_row = ctk.CTkFrame(srcc, fg_color="transparent")
        test_row.pack(fill="x", padx=16, pady=(10, 2))
        test_var = tk.StringVar(value=(s.symbols() or [""])[0])
        ctk.CTkEntry(test_row, textvariable=test_var, width=120, height=34, fg_color=C("surface2"),
                     border_color=C("border"), placeholder_text="Symbol").pack(side="left")
        known_var = tk.StringVar()
        result = ctk.CTkLabel(srcc, text="", font=F(12, "bold"), text_color=C("muted"), wraplength=900, justify="left")

        def show(ok, text):
            result.configure(text=("✔  " if ok else "✖  ") + text, text_color=C("green") if ok else C("red"))

        def test_stock():
            sym = test_var.get().strip().upper()
            if not sym:
                return show(False, "Type a symbol to test.")
            result.configure(text="Testing…", text_color=C("muted"))
            tmp = gather()
            tmp["fallback_source"] = "none"

            def done(res, err):
                if err:
                    return show(False, err)
                got, problems = res
                if sym in got:
                    show(True, f"{sym} = {fmt_num(got[sym], 4)}")
                else:
                    show(False, problems[0] if problems else "no price returned")
            self._bg(lambda: core.fetch_prices([sym], tmp), done)

        def test_gold():
            result.configure(text="Testing gold…", text_color=C("muted"))
            tmp = gather()

            def done(res, err):
                if err:
                    return show(False, "Gold: " + err)
                prices, note = res
                show(True, "Gold per gram:  " + "   ".join(f"{k}k = {fmt_num(prices[k], 2)}" for k in core.KARATS)
                     + f"   ({note})")
            self._bg(lambda: core.fetch_gold_all(tmp), done)

        def auto_detect():
            sym = test_var.get().strip().upper()
            known = core.num_or_none(known_var.get())
            if cur_src["key"] not in core.URL_SOURCES:
                return show(False, "Auto-detect is for Custom / Mubasher / EGX / THNDR sources.")
            if not sym or not known or known <= 0:
                return show(False, "Type the symbol and the price you currently see on that page, then press Auto-detect.")
            tmp = gather()
            try:
                tpl = core._check_url(tmp[f"{cur_src['key']}_url"], "Stocks URL", True)
            except RuntimeError as e:
                return show(False, str(e))
            result.configure(text="Reading the page…", text_color=C("muted"))

            def work():
                text = core.http_get(core._fill(tpl, sym, str(tmp.get("price_suffix", ""))))
                return core.detect_price_spec(text, known)

            def done(res, err):
                if err:
                    return show(False, err)
                fmt, spec, note = res
                fmt_var.set(fmt)
                pv["path"].set(spec)
                show(True, f"{note}. Format and path filled in - press Test stock, then Save source.")
            self._bg(work, done)
        self.btn(test_row, "Test stock", test_stock, "ghost").pack(side="left", padx=8)
        self.btn(test_row, "Test gold", test_gold, "ghost").pack(side="left", padx=4)
        ctk.CTkEntry(test_row, textvariable=known_var, width=170, height=34, fg_color=C("surface2"),
                     border_color=C("border"), placeholder_text="Price you see on page").pack(side="left", padx=(18, 6))
        self.btn(test_row, "Auto-detect", auto_detect, "ghost").pack(side="left")
        result.pack(anchor="w", padx=16, pady=(2, 4))
        self.btn(srcc, "Save source", save_source, "primary").pack(anchor="w", padx=16, pady=(4, 16))

        # ── iPad sync ──
        sc = self.card(page)
        sc.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(sc, text="iPad sync (Dropbox)", font=F(15, "bold"), text_color=C("text")).pack(
            anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(sc, text="Pick the sync file inside your Dropbox app folder (the iPad app reads and writes the same "
                              "file). The app combines it with portfolio.xlsx when it starts, after each change, and "
                              "every 2 minutes. Nothing is overwritten - both sides' entries are merged, and a backup of "
                              "the Excel file is made before it changes.", font=F(11), text_color=C("muted"),
                     wraplength=900, justify="left").pack(anchor="w", padx=16)
        sync_var = tk.StringVar(value=str(st.get("sync_file", "")))
        srow = ctk.CTkFrame(sc, fg_color="transparent")
        srow.pack(fill="x", padx=16, pady=(8, 2))
        ctk.CTkEntry(srow, textvariable=sync_var, width=620, height=34, fg_color=C("surface2"),
                     border_color=C("border"), placeholder_text=r"C:\Users\you\Dropbox\Apps\PortfolioPRO\portfolio_sync.json"
                     ).pack(side="left")

        def browse_sync():
            d = filedialog.askdirectory(title="Choose the Dropbox app folder for the iPad app")
            if d:
                sync_var.set(os.path.join(d, syncer.SYNC_NAME))

        def detect_sync():
            found = syncer.find_dropbox_folders()
            if not found:
                return messagebox.showinfo("Dropbox", "Dropbox app folder not found. Use Browse and pick "
                                                      "Dropbox > Apps > (your app's name).")
            sync_var.set(os.path.join(found[0], syncer.SYNC_NAME))

        def save_sync(then_sync=False):
            st["sync_file"] = sync_var.get().strip()
            s.save_settings()
            self.toast("iPad sync saved")
            if then_sync:
                self.do_sync(True)
        self.btn(srow, "Browse…", browse_sync, "ghost").pack(side="left", padx=6)
        self.btn(srow, "Find Dropbox", detect_sync, "ghost").pack(side="left")
        brow3 = ctk.CTkFrame(sc, fg_color="transparent")
        brow3.pack(anchor="w", padx=16, pady=(6, 16))
        self.btn(brow3, "Save", lambda: save_sync(False), "primary").pack(side="left", padx=(0, 6))
        self.btn(brow3, "⇄  Save and sync now", lambda: save_sync(True), "ghost").pack(side="left", padx=6)
        last = syncer._load_state().get("last")
        ctk.CTkLabel(brow3, text=f"Last sync: {last}" if last else "Not synced yet", font=F(11),
                     text_color=C("muted")).pack(side="left", padx=12)

        # ── fee presets ──
        fc = self.card(page)
        fc.pack(fill="x", padx=24, pady=6)
        top = ctk.CTkFrame(fc, fg_color="transparent")
        top.pack(fill="x", padx=16, pady=(14, 4))
        ctk.CTkLabel(top, text="Broker fee presets", font=F(15, "bold"), text_color=C("text")).pack(side="left")
        ctk.CTkLabel(fc, text="Fee = max(minimum, value × commission %) + value × other % + fixed.  "
                              "Applied automatically to BUY and SELL when a preset is chosen.",
                     font=F(11), text_color=C("muted"), wraplength=900, justify="left").pack(anchor="w", padx=16)
        presets = st.get("fee_presets", [])
        ptbl = DataTable(fc, [("name", "Name", 200, "text"), ("commission_pct", "Commission %", 110, "price"),
                              ("min_fee", "Minimum fee", 110, "price"), ("other_pct", "Other % (stamp…)", 120, "price"),
                              ("fixed", "Fixed fee", 100, "price")], height=4)
        ptbl.set_rows([dict(p, _i=i) for i, p in enumerate(presets)])
        ptbl.pack(fill="x", padx=16, pady=8)
        brow = ctk.CTkFrame(fc, fg_color="transparent")
        brow.pack(anchor="w", padx=16, pady=(0, 6))
        self.btn(brow, "＋  Add preset", lambda: self.preset_dialog(None), "primary").pack(side="left", padx=(0, 6))
        self.btn(brow, "✎  Edit", lambda: self.preset_dialog(ptbl.selected()), "ghost").pack(side="left", padx=6)
        self.btn(brow, "🗑  Delete", lambda: self.delete_preset(ptbl.selected()), "danger").pack(side="left", padx=6)
        drow = ctk.CTkFrame(fc, fg_color="transparent")
        drow.pack(anchor="w", padx=16, pady=(4, 16))
        ctk.CTkLabel(drow, text="Default preset for new transactions", font=F(12), text_color=C("muted")).pack(
            side="left", padx=(0, 10))
        names = [p["name"] for p in presets] or ["Manual"]
        dvar = tk.StringVar(value=st.get("default_fee_preset", "Manual") if st.get("default_fee_preset") in names else names[0])

        def set_default(v):
            st["default_fee_preset"] = v
            s.save_settings()
            self.toast("Default preset saved")
        ctk.CTkComboBox(drow, values=names, variable=dvar, state="readonly", width=220, command=set_default).pack(side="left")

        # ── backups ──
        bc = self.card(page)
        bc.pack(fill="x", padx=24, pady=6)
        ctk.CTkLabel(bc, text="Backups", font=F(15, "bold"), text_color=C("text")).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(bc, text="A backup is made every time the app starts. Restoring replaces portfolio.xlsx "
                              "(your current file can still be recovered with Ctrl+Z).",
                     font=F(11), text_color=C("muted"), wraplength=900, justify="left").pack(anchor="w", padx=16)
        files = core.backups_list()[::-1]
        rows = []
        for p in files:
            try:
                size = os.path.getsize(p) / 1024
                when = datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y-%m-%d %H:%M")
            except OSError:
                size, when = 0, ""
            rows.append({"file": os.path.basename(p), "when": when, "size": f"{size:,.0f} KB", "_path": p})
        btbl = DataTable(bc, [("file", "Backup file", 330, "text"), ("when", "Created", 150, "text"),
                              ("size", "Size", 90, "text")], height=6)
        btbl.set_rows(rows)
        btbl.pack(fill="x", padx=16, pady=8)
        brow2 = ctk.CTkFrame(bc, fg_color="transparent")
        brow2.pack(anchor="w", padx=16, pady=(0, 16))
        self.btn(brow2, "⟲  Restore selected", lambda: self.restore_backup(btbl.selected()), "primary").pack(
            side="left", padx=(0, 6))
        self.btn(brow2, "📂  Open Excel file", lambda: open_path(EXCEL_FILE), "ghost").pack(side="left", padx=6)
        self.btn(brow2, "🗂  Open folder", lambda: open_path(APP_DIR), "ghost").pack(side="left", padx=6)

    def preset_dialog(self, row):
        s = self.store
        presets = s.settings.setdefault("fee_presets", [])
        init = {"name": "", "commission_pct": "0.15", "min_fee": "0", "other_pct": "0", "fixed": "0"}
        if row:
            init = {k: str(row[k]) for k in ("name", "commission_pct", "min_fee", "other_pct", "fixed")}
        fields = [{"name": "name", "label": "Preset name", "span": 2},
                  {"name": "commission_pct", "label": "Commission %"}, {"name": "min_fee", "label": "Minimum fee"},
                  {"name": "other_pct", "label": "Other % (stamp duty, exchange…)"},
                  {"name": "fixed", "label": "Fixed fee per trade"}]

        def submit(v):
            name = v["name"].strip()
            if not name:
                return "Enter a preset name."
            if name == "Manual":
                return "'Manual' is reserved (it means: type the fees yourself)."
            if any(p["name"] == name and (not row or p is not presets[row["_i"]]) for p in presets):
                return "A preset with this name already exists."
            vals = {k: num(v[k]) for k in ("commission_pct", "min_fee", "other_pct", "fixed")}
            if any(x < 0 for x in vals.values()):
                return "Values cannot be negative."
            entry = dict(name=name, **vals)
            if row:
                presets[row["_i"]] = entry
            else:
                presets.append(entry)
            if not any(p["name"] == "Manual" for p in presets):
                presets.insert(0, dict(name="Manual", commission_pct=0.0, min_fee=0.0, other_pct=0.0, fixed=0.0))
            s.save_settings()
            self.navigate("settings", record=False)
            self.toast("Preset saved")
            return None
        FormDialog(self, "Edit fee preset" if row else "New fee preset", fields, init, submit)

    def delete_preset(self, row):
        if not row:
            return messagebox.showinfo("Select", "Select a preset first.")
        if row["name"] == "Manual":
            return messagebox.showinfo("Presets", "'Manual' cannot be deleted.")
        if messagebox.askyesno("Delete", f"Delete preset '{row['name']}'?"):
            self.store.settings["fee_presets"].pop(row["_i"])
            self.store.save_settings()
            self.navigate("settings", record=False)

    def restore_backup(self, row):
        if not row:
            return messagebox.showinfo("Select", "Select a backup first.")
        if not messagebox.askyesno("Restore backup", f"Replace your current data with:\n\n{row['file']}\n\n"
                                                      "You can undo this with Ctrl+Z."):
            return
        try:
            self.store.restore_from(row["_path"])
        except PermissionError:
            return messagebox.showerror("Restore", "portfolio.xlsx is open in Excel. Close it and try again.")
        except Exception as e:
            return messagebox.showerror("Restore", str(e))
        self.navigate("settings", record=False)
        self.toast("Backup restored")


# ═══════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception as startup_error:
        import traceback
        details = traceback.format_exc()
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("Stock Tracker - Startup Error",
                                 f"{startup_error}\n\nTechnical details:\n{details[-3000:]}")
        except Exception:
            pass
