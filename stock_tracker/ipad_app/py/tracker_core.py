"""
tracker_core.py  -  backend of Stock Portfolio Tracker PRO (no GUI imports).

 * Same portfolio.xlsx schema as the old program (old data works as is).
   New: a "Fees" column on the Transactions sheet and a "Prices" sheet.
 * One load + one atomic save per change (temp file -> os.replace).
 * Pure calculation function `calc_entries` (easy to unit-test).
 * Validation of SELL quantities BEFORE anything is written.
 * Undo stack, backups, CSV import, XIRR, trade statistics, fees presets.
"""
import os
import re
import io
import sys
import json
import glob
import csv
import math
import shutil
from datetime import datetime, timedelta

try:
    from openpyxl import load_workbook, Workbook
except ImportError:                 # the iPad app only needs the calculation functions, not Excel
    load_workbook = Workbook = None

# ═══════════════════════════════════════════════════════════════════════
#  CONSTANTS
# ═══════════════════════════════════════════════════════════════════════
if getattr(sys, "frozen", False):          # running as a PyInstaller .exe
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(APP_DIR, "portfolio.xlsx")
SETTINGS_FILE = os.path.join(APP_DIR, "settings.json")
DATE_FMT = "%Y-%m-%d"

TX_BASE_HEADERS = [
    "Date", "Stock", "Type", "Quantity", "Price", "Transaction Value",
    "Shares Before", "Avg Cost Before", "Shares After", "Avg Cost After",
    "Realized Gain/Loss", "Invoice Total", "Notes", "Realized P/L %"
]
TX_NEW_HEADERS = ["Action Ratio", "Cumulative Realized P/L", "Unrealized P/L",
                  "Total Return", "Total Return %", "Transaction P/L %"]
TX_HEADERS = TX_BASE_HEADERS + ["Fees"] + TX_NEW_HEADERS      # Stocks AND Cash Box
CASHBOX_HEADERS = TX_HEADERS
CF_HEADERS = ["Date", "Type", "Amount", "Flow Type", "Notes"]
CLOUDS_HEADERS = ["Date", "Type", "Amount", "Notes"]
GOLD_FILE_SHEET = "Gold"
GOLD_HEADERS = ["Date", "Type", "Karat", "Grams", "Price", "Fees", "Invoice Total", "Grams Before", "Avg Cost Before",
                "Grams After", "Avg Cost After", "Realized Gain/Loss", "Transaction P/L %", "Total Return",
                "Total Return %", "Notes"]
GOLD_COMPUTED = ["Grams Before", "Avg Cost Before", "Grams After", "Avg Cost After", "Realized Gain/Loss",
                 "Transaction P/L %", "Total Return", "Total Return %"]
GOLD_TYPES = ["BUY", "SELL"]
GOLD_PRICE_KEY = "gold_price"
PRICES_HEADERS = ["Stock", "Last Price", "Updated", "Target", "Stop Loss", "Watch", "Notes"]
SHEETS = ("Transactions", "CashFlows", "CashBox", "Investment Summary", "Clouds", "Prices", GOLD_FILE_SHEET)

TYPES = ["BUY", "SELL", "BONUS", "STOCK DIVIDEND", "CASH DIVIDEND", "RIGHTS", "SPLIT"]
FLOW_TYPES = ["NORMAL", "YEAR_END"]
FEE_TYPES = ("BUY", "SELL")

ALIASES = {
    "Stock": ("Stock", "Stock Name", "Symbol"),
    "Quantity": ("Quantity", "Shares"),
    "Price": ("Price", "Price/Share"),
    "Invoice Total": ("Invoice Total", "Invoice Total (actual)"),
}

DEFAULT_SETTINGS = {
    "theme": "light",
    "source_cashbox": "", "source_gold": "",            # "" = same source as Stocks
    "catalog": {},                                      # {SYMBOL: {"name": ..., "type": "stock"|"fund"}} (your own names)
    "news_sites_stocks": "mubasher.info, egx.com.eg",
    "news_sites_funds": "snduk.com, mubasher.info",
    "auto_update_on_start": False, "news_wide": True,
    "currency": "EGP",
    "keep_backups": 10,
    "concentration_pct": 30.0,
    "cash_includes_cashbox": False,
    "clouds_annual_rate": 0.0,
    "price_suffix": ".CA",
    "gold_price": 0.0,
    "gold_price_updated": "",
    "price_source": "yahoo",            # yahoo | stooq | custom
    "stooq_suffix": ".us",
    "custom_url": "",                   # stocks:  http://.../{symbol}
    "custom_gold_url": "",              # gold: URL that returns the price PER GRAM directly
    "custom_format": "json",            # json | csv | text
    "custom_path": "",
    "gold_karat": 24,                   # karat you HOLD: market value uses this karat's price
    "gold_prices": {"24": 0.0, "21": 0.0, "18": 0.0},   # editable price per gram for each karat
    "fallback_source": "none",          # tried for stocks the main source could not find
    "mubasher_url": "", "mubasher_gold_url": "", "mubasher_format": "text", "mubasher_path": "",
    "egx_url": "", "egx_gold_url": "", "egx_format": "text", "egx_path": "",
    "thndr_url": "", "thndr_gold_url": "", "thndr_format": "text", "thndr_path": "",
    "rubix_url": "", "rubix_gold_url": "", "rubix_format": "json", "rubix_path": "",
    "snduk_url": "", "snduk_gold_url": "", "snduk_format": "json", "snduk_path": "",
    "fetch_stocks": True,
    "fetch_cashbox": True,
    "fetch_gold": True,
    "sync_file": "",                    # iPad sync file (Dropbox folder) - this setting is NOT synced
    "privacy": False,
    "default_fee_preset": "Manual",
    "fee_presets": [
        {"name": "Manual", "commission_pct": 0.0, "min_fee": 0.0, "other_pct": 0.0, "fixed": 0.0},
        {"name": "Broker A (edit me)", "commission_pct": 0.15, "min_fee": 5.0,
         "other_pct": 0.0, "fixed": 0.0},
    ],
}


# ═══════════════════════════════════════════════════════════════════════
#  SETTINGS & BASIC HELPERS
# ═══════════════════════════════════════════════════════════════════════
def load_settings():
    s = json.loads(json.dumps(DEFAULT_SETTINGS))
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                s.update(json.load(f))
        except Exception:
            pass
    return s


def save_settings(settings):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def num(v):
    try:
        if v is None or str(v).strip() == "":
            return 0.0
        return float(str(v).replace(",", "")) if isinstance(v, str) else float(v)
    except (ValueError, TypeError):
        return 0.0


def num_or_none(v):
    if v is None or str(v).strip() == "":
        return None
    try:
        return float(str(v).replace(",", "")) if isinstance(v, str) else float(v)
    except (ValueError, TypeError):
        return None


def fmt_qty(v):
    try:
        value = float(v)
    except (TypeError, ValueError):
        return str(v or "")
    if abs(value - round(value)) < 1e-8:
        return f"{int(round(value)):,}"
    return f"{value:,.4f}".rstrip("0").rstrip(".")


def fmt_num(v, decimals=2):
    try:
        value = float(v)
    except (TypeError, ValueError):
        return str(v or "")
    if abs(value - round(value)) < 1e-8:
        return f"{int(round(value)):,}"
    return f"{value:,.{decimals}f}".rstrip("0").rstrip(".")


def money(v):
    return f"{num(v):,.2f}"


def pct(v):
    return f"{num(v):.2%}"


def short(v):
    a = abs(v)
    if a >= 1e9:
        return f"{v / 1e9:.1f}B"
    if a >= 1e6:
        return f"{v / 1e6:.1f}M"
    if a >= 1e3:
        return f"{v / 1e3:.1f}K"
    return f"{v:.0f}"


def date_ok(s):
    return datetime.strptime(str(s).strip(), DATE_FMT)


def dstr(v):
    if isinstance(v, datetime):
        return v.strftime(DATE_FMT)
    return str(v or "")[:10]


def to_date(raw):
    return raw if isinstance(raw, datetime) else date_ok(str(raw))


def parse_ratio(value):
    s = str(value or "").strip()
    if not s:
        return 0.0
    if ":" in s:
        a, b = s.split(":", 1)
        a, b = float(a), float(b)
        if a <= 0 or b <= 0:
            raise ValueError("Ratio must be positive, e.g. 2:1")
        return a / b
    v = float(s)
    if v <= 0:
        raise ValueError("Ratio must be positive")
    return v


# ═══════════════════════════════════════════════════════════════════════
#  WORKBOOK ACCESS  (single load, atomic save)
# ═══════════════════════════════════════════════════════════════════════
def headers(ws):
    return {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1)
            if ws.cell(1, c).value not in (None, "")}


def ensure_headers(ws, wanted):
    h = headers(ws)
    if not h:
        for idx, name in enumerate(wanted, start=1):
            ws.cell(1, idx).value = name
        return headers(ws)
    for name in wanted:
        if name not in h:
            ws.cell(1, ws.max_column + 1).value = name
            h = headers(ws)
    return h


def col(h, *names, default=None):
    for n in names:
        if n in h:
            return h[n]
    return default


def open_wb():
    return load_workbook(EXCEL_FILE)


def save_wb(wb):
    """Atomic save: write a temp file, then replace. A crash can't corrupt the data."""
    tmp = EXCEL_FILE + ".tmp"
    try:
        wb.save(tmp)
        os.replace(tmp, EXCEL_FILE)
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass
        raise


def prepare_workbook(wb):
    """Make sure every sheet and column exists (cheap, in memory)."""
    for s in SHEETS:
        if s not in wb.sheetnames:
            wb.create_sheet(s)
    ensure_headers(wb["Transactions"], TX_HEADERS)
    ensure_headers(wb["CashBox"], TX_HEADERS)
    ensure_headers(wb["CashFlows"], CF_HEADERS)
    ensure_headers(wb["Clouds"], CLOUDS_HEADERS)
    ensure_headers(wb["Prices"], PRICES_HEADERS)
    ensure_headers(wb[GOLD_FILE_SHEET], GOLD_HEADERS)
    cfws = wb["CashFlows"]
    fh = headers(cfws)
    ft_c = col(fh, "Flow Type")
    if ft_c:
        for r in range(2, cfws.max_row + 1):
            if cfws.cell(r, ft_c).value in (None, ""):
                cfws.cell(r, ft_c).value = "NORMAL"


def backups_list():
    return sorted(glob.glob(os.path.join(APP_DIR, "portfolio_BACKUP_*.xlsx")))


def ensure_file():
    """Startup: timestamped backup (old ones trimmed), then make sure schema is complete."""
    keep = max(1, int(num(load_settings().get("keep_backups", 10))))
    if os.path.exists(EXCEL_FILE):
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copy2(EXCEL_FILE, os.path.join(APP_DIR, f"portfolio_BACKUP_{stamp}.xlsx"))
        try:
            for p in backups_list()[:-keep]:
                os.remove(p)
        except Exception:
            pass
        wb = load_workbook(EXCEL_FILE)
    else:
        wb = Workbook()
        wb.active.title = "Transactions"
    prepare_workbook(wb)
    save_wb(wb)


def restore_backup(path):
    tmp = EXCEL_FILE + ".tmp"
    shutil.copy2(path, tmp)
    os.replace(tmp, EXCEL_FILE)


# ═══════════════════════════════════════════════════════════════════════
#  PURE CALCULATION  (average cost, realized P/L, dividends, splits, rights)
# ═══════════════════════════════════════════════════════════════════════
NEW_ENTRY_ID = 10 ** 9


def _row_label(rid):
    return "the new entry" if rid >= NEW_ENTRY_ID else f"Excel row {rid}"


def calc_entries(entries, sheet_name=""):
    """
    entries: list of dicts {id, date(datetime), stock, type, qty, price, invoice, ratio}
    Returns (state, results).
      state   -> {STOCK: {shares, cost, realized, dividends, invested}}
      results -> {id: {column name: value}}
    Raises ValueError when a SELL exceeds the shares held at that date.
    """
    entries = sorted(entries, key=lambda e: (e["date"], e["id"]))
    state, results = {}, {}
    for e in entries:
        stock, typ, rid = e["stock"], e["type"], e["id"]
        if stock not in state:
            state[stock] = {"shares": 0.0, "cost": 0.0, "realized": 0.0,
                            "dividends": 0.0, "invested": 0.0}
        st = state[stock]
        qty, price, invoice = e["qty"], e["price"], e["invoice"]
        shares_before, cost_before = st["shares"], st["cost"]
        avg_before = cost_before / shares_before if shares_before > 1e-12 else 0.0
        realized, tx_pl_pct = 0.0, 0.0
        actual = invoice if invoice != 0 else qty * price

        if typ == "BUY":
            if qty <= 0:
                continue
            st["shares"] += qty
            st["cost"] += actual
            st["invested"] += actual
        elif typ == "SELL":
            if qty <= 0:
                continue
            if qty > st["shares"] + 1e-8:
                raise ValueError(
                    f"{sheet_name} {stock}: SELL of {fmt_qty(qty)} shares in {_row_label(rid)} "
                    f"({e['date']:%Y-%m-%d}) exceeds the {fmt_qty(st['shares'])} shares held "
                    f"at that date. Check the quantity or the transaction dates.")
            basis = avg_before * qty
            realized = actual - basis
            tx_pl_pct = realized / basis if basis else 0.0
            st["shares"] -= qty
            st["realized"] += realized
            if st["shares"] > 1e-12:
                st["cost"] = avg_before * st["shares"]
            else:
                st["shares"], st["cost"] = 0.0, 0.0
        elif typ in ("BONUS", "STOCK DIVIDEND"):
            if qty <= 0:
                continue
            st["shares"] += qty
        elif typ == "CASH DIVIDEND":
            st["dividends"] += actual
            tx_pl_pct = 1.0 if actual > 0 else 0.0
        elif typ == "RIGHTS":
            if qty <= 0:
                continue
            st["shares"] += qty
            st["cost"] += actual
            st["invested"] += actual
        elif typ == "SPLIT":
            mult = parse_ratio(e.get("ratio"))
            if mult <= 0:
                raise ValueError(f"{sheet_name} SPLIT in {_row_label(rid)} needs Action Ratio (e.g. 2:1).")
            st["shares"] *= mult

        shares_after, cost_after = st["shares"], st["cost"]
        avg_after = cost_after / shares_after if shares_after > 1e-12 else 0.0
        total_return = st["realized"] + st["dividends"]
        base_capital = cost_after + total_return
        total_return_pct = total_return / base_capital if base_capital > 1e-12 else 0.0
        results[rid] = {
            "Transaction Value": qty * price, "Shares Before": shares_before,
            "Avg Cost Before": avg_before, "Shares After": shares_after, "Avg Cost After": avg_after,
            "Realized Gain/Loss": realized, "Realized P/L %": tx_pl_pct if typ == "SELL" else 0.0,
            "Transaction P/L %": tx_pl_pct, "Cumulative Realized P/L": st["realized"],
            "Unrealized P/L": None, "Total Return": total_return, "Total Return %": total_return_pct,
        }
    return state, results


def entry_from_row(r, rid=None):
    """Convert a Store row (dict from read_sheet) into a calc entry (or None if unusable)."""
    stock = str(r.get("Stock") or "").strip().upper()
    typ = str(r.get("Type") or "").strip().upper()
    if not stock or typ not in TYPES:
        return None
    try:
        d = to_date(r.get("Date"))
    except Exception:
        d = datetime.min
    return {"id": rid if rid is not None else r.get("_row", 0), "date": d, "stock": stock, "type": typ,
            "qty": num(r.get("Quantity")), "price": num(r.get("Price")),
            "invoice": num(r.get("Invoice Total")), "ratio": str(r.get("Action Ratio") or "")}


def simulate(rows, new_data=None, replace_row=None, delete_row=None, sheet=""):
    """Dry-run of a change. Raises ValueError if the result would be invalid."""
    entries = []
    for r in rows:
        if r.get("_row") in (replace_row, delete_row):
            continue
        e = entry_from_row(r)
        if e:
            entries.append(e)
    if new_data is not None:
        e = entry_from_row(new_data, rid=replace_row if replace_row else NEW_ENTRY_ID)
        if e:
            entries.append(e)
    return calc_entries(entries, sheet)


# ── applying results to a worksheet ─────────────────────────────────
def _resort_rows_by_date(ws, stock_c, date_c):
    max_col = ws.max_column
    rows = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, stock_c).value in (None, ""):
            continue
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        try:
            d = to_date(ws.cell(r, date_c).value)
        except Exception:
            d = datetime.max
        rows.append((d, row_vals))
    if len(rows) < (ws.max_row - 1):
        return
    rows.sort(key=lambda x: x[0])
    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)
    for _d, row_vals in rows:
        ws.append(row_vals)


def rebuild_ws(ws, sheet_name):
    """Recalculate one worksheet in memory (caller saves)."""
    h = ensure_headers(ws, TX_HEADERS)
    stock_c = col(h, *ALIASES["Stock"], default=2)
    date_c = col(h, "Date", default=1)
    type_c = col(h, "Type", default=3)
    qty_c = col(h, *ALIASES["Quantity"], default=4)
    price_c = col(h, *ALIASES["Price"], default=5)
    inv_c = col(h, *ALIASES["Invoice Total"], default=12)
    ratio_c = h.get("Action Ratio")

    entries = []
    for r in range(2, ws.max_row + 1):
        stock = str(ws.cell(r, stock_c).value or "").strip().upper()
        typ = str(ws.cell(r, type_c).value or "").strip().upper()
        if not stock or typ not in TYPES:
            continue
        try:
            d = to_date(ws.cell(r, date_c).value)
        except Exception:
            d = datetime.min
        entries.append({"id": r, "date": d, "stock": stock, "type": typ,
                        "qty": num(ws.cell(r, qty_c).value), "price": num(ws.cell(r, price_c).value),
                        "invoice": num(ws.cell(r, inv_c).value),
                        "ratio": str(ws.cell(r, ratio_c).value or "") if ratio_c else ""})
    state, results = calc_entries(entries, sheet_name)
    for rid, vals in results.items():
        for name, value in vals.items():
            if name in h:
                ws.cell(rid, h[name]).value = value
    _resort_rows_by_date(ws, stock_c, date_c)
    for name in ("Realized P/L %", "Total Return %", "Transaction P/L %"):
        if name in h:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, h[name]).number_format = "0.00%"
    return state


def refresh_investment_summary(wb, state, cashbox_state):
    ws = wb["Investment Summary"]
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)

    def block(st_map):
        inp = sum(s.get("invested", 0.0) for s in st_map.values())
        rea = sum(s.get("realized", 0.0) for s in st_map.values())
        div = sum(s.get("dividends", 0.0) for s in st_map.values())
        return inp, rea, div, rea + div, ((rea + div) / inp if inp else 0.0)
    s_in, s_rea, s_div, s_ret, s_pct = block(state)
    c_in, c_rea, c_div, c_ret, c_pct = block(cashbox_state)
    rows = [
        ["STOCKS — INVESTMENT SUMMARY", "Value"],
        ["Total Money Paid Into Stocks (gross BUY/RIGHTS invoices)", s_in],
        ["Total Realized Profit/Loss From SELL Transactions", s_rea],
        ["Cash Dividends Received", s_div],
        ["Total Realized Return (SELL P/L + Cash Dividends)", s_ret],
        ["Total Realized Return %", s_pct],
        [],
        ["STOCK CASH BOX — INVESTMENT SUMMARY", "Value"],
        ["Total Money Paid Into Cash Box (gross BUY/RIGHTS invoices)", c_in],
        ["Total Realized Profit/Loss From SELL Transactions", c_rea],
        ["Cash Dividends Received", c_div],
        ["Total Realized Return (SELL P/L + Cash Dividends)", c_ret],
        ["Total Realized Return %", c_pct],
        [],
    ]
    head = ["Shares", "Avg Cost", "Remaining Cost", "Realized P/L", "Dividends", "Total Return",
            "Total Return %"]
    for title, st_map in (("STOCKS — PORTFOLIO BY STOCK", state), ("CASH BOX — PORTFOLIO BY STOCK", cashbox_state)):
        rows.append([title] + head)
        for stock, st in sorted(st_map.items()):
            shares, cost = st["shares"], st["cost"]
            total = st["realized"] + st["dividends"]
            p = total / (cost + total) if (cost + total) > 0 else 0.0
            rows.append([stock, shares, cost / shares if shares else 0.0, cost, st["realized"],
                         st["dividends"], total, p])
        rows.append([])
    for row in rows:
        ws.append(row)
    for c in range(1, 9):
        ws.column_dimensions[chr(64 + c)].width = 22
    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 18
    for r in (2, 3, 4, 5, 9, 10, 11, 12):
        ws.cell(r, 2).number_format = '#,##0.00;[Red]-#,##0.00'
    ws["B6"].number_format = "0.00%"
    ws["B13"].number_format = "0.00%"


def recalc_workbook(wb):
    """Recalculate Stocks + Cash Box + summary inside an already-open workbook."""
    prepare_workbook(wb)
    state = rebuild_ws(wb["Transactions"], "Stocks")
    cb_state = rebuild_ws(wb["CashBox"], "Cash Box")
    rebuild_gold_ws(wb[GOLD_FILE_SHEET])          # also validates gold SELLs before anything is saved
    refresh_investment_summary(wb, state, cb_state)
    return state, cb_state


# ═══════════════════════════════════════════════════════════════════════
#  READERS (everything takes an open workbook -> one load per refresh)
# ═══════════════════════════════════════════════════════════════════════
def read_sheet(wb, name, needs=("Stock",)):
    return ws_rows(wb[name], needs)


def ws_rows(ws, needs=("Stock",)):
    h = headers(ws)
    out = []
    for r in range(2, ws.max_row + 1):
        d = {n: ws.cell(r, c).value for n, c in h.items()}
        for logical, alts in ALIASES.items():
            if logical not in d or d.get(logical) in (None, ""):
                for a in alts:
                    if d.get(a) not in (None, ""):
                        d[logical] = d[a]
                        break
        if any(d.get(k) in (None, "") for k in needs):
            continue
        d["Date"] = dstr(d.get("Date"))
        d["_row"] = r
        out.append(d)
    return out


def read_prices(wb):
    out = {}
    for r in read_sheet(wb, "Prices"):
        sym = str(r.get("Stock")).strip().upper()
        out[sym] = {"price": num_or_none(r.get("Last Price")), "updated": dstr(r.get("Updated")),
                    "target": num_or_none(r.get("Target")), "stop": num_or_none(r.get("Stop Loss")),
                    "watch": str(r.get("Watch") or "").strip().upper() in ("YES", "Y", "1", "TRUE"),
                    "notes": str(r.get("Notes") or ""), "_row": r["_row"]}
    return out


def cash_totals(wb):
    ws = wb["CashFlows"]
    h = headers(ws)
    tc, ac = col(h, "Type", default=2), col(h, "Amount", default=3)
    dep = wd = 0.0
    for r in range(2, ws.max_row + 1):
        t = str(ws.cell(r, tc).value or "").upper()
        a = num(ws.cell(r, ac).value)
        if t == "DEPOSIT":
            dep += a
        elif t in ("WITHDRAW", "WITHDRAWAL"):
            wd += a
    return dep, wd, dep - wd


def clouds_totals(wb):
    ws = wb["Clouds"]
    h = headers(ws)
    dc, tc, ac = col(h, "Date", default=1), col(h, "Type", default=2), col(h, "Amount", default=3)
    dep = wd = 0.0
    for r in range(2, ws.max_row + 1):
        if not ws.cell(r, dc).value:
            continue
        t = str(ws.cell(r, tc).value or "").upper()
        a = num(ws.cell(r, ac).value)
        if t == "DEPOSIT":
            dep += a
        elif t in ("WITHDRAW", "WITHDRAWAL"):
            wd += a
    return dep, wd, dep - wd


def _parsed(rows):
    """yield (date, type, stock, invoice, realized, fees, row) for rows with a valid date."""
    for r in rows:
        try:
            d = to_date(r.get("Date"))
        except Exception:
            continue
        typ = str(r.get("Type") or "").strip().upper()
        yield d, typ, str(r.get("Stock") or "").upper(), num(r.get("Invoice Total")), \
            num(r.get("Realized Gain/Loss")), num(r.get("Fees")), r


def yearly_totals(rows):
    years, overall = {}, {"buy": 0.0, "sell": 0.0, "realized": 0.0, "dividends": 0.0, "fees": 0.0}
    for d, typ, _s, inv, rea, fee, _r in _parsed(rows):
        y = years.setdefault(d.year, {"buy": 0.0, "sell": 0.0, "realized": 0.0, "dividends": 0.0, "fees": 0.0})
        for tgt in (y, overall):
            tgt["fees"] += fee
            if typ == "BUY":
                tgt["buy"] += inv
            elif typ == "SELL":
                tgt["sell"] += inv
                tgt["realized"] += rea
            elif typ == "CASH DIVIDEND":
                tgt["dividends"] += inv
    for d in list(years.values()) + [overall]:
        d["profit"] = d["realized"] + d["dividends"]
    return years, overall


def monthly_totals(rows):
    months = {}
    for d, typ, _s, inv, rea, _f, _r in _parsed(rows):
        m = months.setdefault(d.strftime("%Y-%m"), {"buy": 0.0, "sell": 0.0, "realized": 0.0, "dividends": 0.0})
        if typ == "BUY":
            m["buy"] += inv
        elif typ == "SELL":
            m["sell"] += inv
            m["realized"] += rea
        elif typ == "CASH DIVIDEND":
            m["dividends"] += inv
    for m in months.values():
        m["profit"] = m["realized"] + m["dividends"]
    return months


def buy_sell_avg(rows):
    years = {}
    for d, typ, _s, inv, _rea, _f, _r in _parsed(rows):
        y = years.setdefault(d.year, {"buy": 0.0, "sell": 0.0, "months": set()})
        if typ == "BUY":
            y["buy"] += inv
            y["months"].add(d.strftime("%Y-%m"))
        elif typ == "SELL":
            y["sell"] += inv
    for y in years.values():
        y["net"] = y["buy"] - y["sell"]
        y["months_with_buy"] = len(y["months"])
        y["avg_per_month"] = y["net"] / y["months_with_buy"] if y["months_with_buy"] else 0.0
        del y["months"]
    return years


def yearly_cashflows(rows):
    years = {}
    for r in rows:
        try:
            d = to_date(r.get("Date"))
        except Exception:
            continue
        y, m = d.year, d.strftime("%Y-%m")
        t = str(r.get("Type") or "").upper()
        ft = str(r.get("Flow Type") or "NORMAL").strip().upper()
        a = num(r.get("Amount"))
        Y = years.setdefault(y, {"months": {}, "total_deposits": 0.0, "total_withdrawals": 0.0,
                                 "year_end_deposits": 0.0})
        M = Y["months"].setdefault(m, {"deposits": 0.0, "withdrawals": 0.0, "year_end": 0.0, "net": 0.0, "count": 0})
        if t == "DEPOSIT":
            M["deposits"] += a
            Y["total_deposits"] += a
            M["count"] += 1
            if ft == "YEAR_END":
                Y["year_end_deposits"] += a
                M["year_end"] += a
        elif t in ("WITHDRAW", "WITHDRAWAL"):
            M["withdrawals"] += a
            Y["total_withdrawals"] += a
        M["net"] = M["deposits"] - M["withdrawals"]
    for Y in years.values():
        Y["net"] = Y["total_deposits"] - Y["total_withdrawals"]
        Y["months_with_deposits"] = len([m for m in Y["months"].values() if m["count"] > 0])
        Y["avg_deposit"] = Y["net"] / Y["months_with_deposits"] if Y["months_with_deposits"] else 0.0
    return years


# ═══════════════════════════════════════════════════════════════════════
#  NEW ANALYTICS
# ═══════════════════════════════════════════════════════════════════════
def actual_invoice(r):
    inv = num(r.get("Invoice Total"))
    return inv if inv != 0 else num(r.get("Quantity")) * num(r.get("Price"))


def cash_effect(rows):
    """Cash that left/entered the broker account because of trades: -BUY/RIGHTS +SELL +dividends."""
    total = 0.0
    for r in rows:
        t = str(r.get("Type") or "").strip().upper()
        if t in ("BUY", "RIGHTS"):
            total -= actual_invoice(r)
        elif t in ("SELL", "CASH DIVIDEND"):
            total += actual_invoice(r)
    return total


def total_fees(rows):
    return sum(num(r.get("Fees")) for r in rows)


def holdings(state, source, prices):
    """One dict per stock with market value / unrealized P/L when a price is known."""
    out = []
    for stock, st in sorted(state.items()):
        shares, cost = st["shares"], st["cost"]
        avg = cost / shares if shares else 0.0
        total = st["realized"] + st["dividends"]
        p = total / (cost + total) if (cost + total) > 0 else 0.0
        if not (shares > 0 or st["realized"] != 0 or st["dividends"] != 0):
            continue
        price = (prices.get(stock) or {}).get("price")
        value = unreal = unreal_pct = None
        if shares > 0 and price:
            value = shares * price
            unreal = value - cost
            unreal_pct = unreal / cost if cost else 0.0
        grand = total + (unreal or 0.0)
        out.append({"Source": source, "Stock": stock, "Shares": shares, "Avg": avg, "Cost": cost,
                    "Price": price, "Value": value, "Unreal": unreal, "UnrealPct": unreal_pct,
                    "Realized": st["realized"], "Dividends": st["dividends"], "Total": total, "Pct": p,
                    "Grand": grand, "Open": shares > 0})
    return out


def held_cost(state, source=None):
    """Total paid for the shares still held (remaining cost of open positions)."""
    return sum(st["cost"] for st in state.values() if st["shares"] > 0)


def sums(state):
    inp = sum(s.get("invested", 0.0) for s in state.values())
    rea = sum(s.get("realized", 0.0) for s in state.values())
    div = sum(s.get("dividends", 0.0) for s in state.values())
    return inp, rea, div, rea + div


def market_summary(hold_rows):
    """(market value, cost of open positions that have a price, unrealized, missing price symbols)."""
    mv = cost = 0.0
    missing = []
    for h in hold_rows:
        if not h["Open"]:
            continue
        if h["Value"] is None:
            missing.append(h["Stock"])
        else:
            mv += h["Value"]
            cost += h["Cost"]
    return mv, cost, mv - cost, missing


def xirr(flows):
    """flows: [(datetime, amount)] investor view (money in negative). Returns annual rate or None."""
    flows = [(d, a) for d, a in flows if a]
    if len(flows) < 2 or not any(a > 0 for _, a in flows) or not any(a < 0 for _, a in flows):
        return None
    t0 = min(d for d, _ in flows)

    def f(rate):
        return sum(a / (1.0 + rate) ** ((d - t0).days / 365.0) for d, a in flows)
    lo, hi = -0.9999, 10.0
    flo, fhi = f(lo), f(hi)
    for hi_try in (10.0, 100.0, 1000.0):
        hi, fhi = hi_try, f(hi_try)
        if flo * fhi <= 0:
            break
    else:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = f(mid)
        if abs(fm) < 1e-9:
            return mid
        if flo * fm < 0:
            hi, fhi = mid, fm
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2


def portfolio_xirr(cf_rows, terminal_value, today=None):
    flows = []
    for r in cf_rows:
        try:
            d = to_date(r.get("Date"))
        except Exception:
            continue
        t = str(r.get("Type") or "").upper()
        a = num(r.get("Amount"))
        if t == "DEPOSIT":
            flows.append((d, -a))
        elif t in ("WITHDRAW", "WITHDRAWAL"):
            flows.append((d, a))
    if not flows:
        return None
    flows.append((today or datetime.now(), terminal_value))
    return xirr(flows)


def trade_stats(rows):
    """Closed-trade statistics from SELL rows (average-cost method)."""
    items = []
    for r in rows:
        e = entry_from_row(r)
        if e:
            e["realized"] = num(r.get("Realized Gain/Loss"))
            items.append(e)
    items.sort(key=lambda e: (e["date"], e["id"]))
    book, trades = {}, []
    for e in items:
        b = book.setdefault(e["stock"], {"shares": 0.0, "daysum": 0.0})
        day = e["date"].toordinal()
        t, q = e["type"], e["qty"]
        if t in ("BUY", "RIGHTS", "BONUS", "STOCK DIVIDEND") and q > 0:
            b["shares"] += q
            b["daysum"] += q * day
        elif t == "SPLIT":
            try:
                m = parse_ratio(e.get("ratio"))
            except Exception:
                m = 1.0
            b["shares"] *= m
        elif t == "SELL" and q > 0 and b["shares"] > 0:
            avg_day = b["daysum"] / b["shares"]
            basis = e["invoice"] - e["realized"]
            trades.append({"stock": e["stock"], "date": e["date"].strftime(DATE_FMT), "pnl": e["realized"],
                           "pct": e["realized"] / basis if basis else 0.0, "hold": max(0.0, day - avg_day)})
            frac = min(1.0, q / b["shares"])
            b["daysum"] -= b["daysum"] * frac
            b["shares"] -= q
            if b["shares"] < 1e-9:
                b["shares"], b["daysum"] = 0.0, 0.0
    return stats_from_trades(trades), trades


def stats_from_trades(trades):
    wins = [t for t in trades if t["pnl"] > 0]
    losses = [t for t in trades if t["pnl"] < 0]
    gross_win = sum(t["pnl"] for t in wins)
    gross_loss = -sum(t["pnl"] for t in losses)
    return {
        "count": len(trades), "wins": len(wins), "losses": len(losses),
        "win_rate": len(wins) / len(trades) if trades else 0.0,
        "avg_win": gross_win / len(wins) if wins else 0.0,
        "avg_loss": -gross_loss / len(losses) if losses else 0.0,
        "profit_factor": (gross_win / gross_loss) if gross_loss else None,
        "best": max(trades, key=lambda t: t["pnl"]) if trades else None,
        "worst": min(trades, key=lambda t: t["pnl"]) if trades else None,
        "avg_hold": sum(t["hold"] for t in trades) / len(trades) if trades else 0.0,
        "total": sum(t["pnl"] for t in trades),
    }


def dividend_table(rows, states):
    """Per stock: dividends per year + yield on current cost."""
    per = {}
    for d, typ, stock, inv, _r, _f, r in _parsed(rows):
        if typ == "CASH DIVIDEND":
            per.setdefault(stock, {})
            per[stock][d.year] = per[stock].get(d.year, 0.0) + (inv if inv else actual_invoice(r))
    cost = {}
    for st in states:
        for k, v in st.items():
            cost[k] = cost.get(k, 0.0) + v["cost"]
    out, years = [], sorted({y for v in per.values() for y in v})
    for stock in sorted(per):
        tot = sum(per[stock].values())
        row = {"Stock": stock, "Total": tot, "Yield": (tot / cost[stock]) if cost.get(stock) else None}
        for y in years:
            row[str(y)] = per[stock].get(y, 0.0)
        out.append(row)
    return out, years


def cumulative_profit(months):
    run, out = 0.0, []
    for k in sorted(months):
        run += months[k]["profit"]
        out.append((k, run))
    return out


def concentration(hold_rows, limit_pct):
    """[(stock, share%)] of stocks above the limit (market value, or cost if no price)."""
    agg = {}
    for h in hold_rows:
        if h["Open"]:
            agg[h["Stock"]] = agg.get(h["Stock"], 0.0) + (h["Value"] if h["Value"] is not None else h["Cost"])
    total = sum(agg.values())
    if total <= 0:
        return []
    return sorted([(k, v / total * 100) for k, v in agg.items() if v / total * 100 > limit_pct],
                  key=lambda x: -x[1])


def price_alerts(prices, open_symbols):
    out = []
    for sym, p in sorted(prices.items()):
        pr = p.get("price")
        if not pr or not (sym in open_symbols or p.get("watch")):
            continue
        if p.get("target") and pr >= p["target"]:
            out.append((sym, "TARGET", pr, p["target"]))
        if p.get("stop") and pr <= p["stop"]:
            out.append((sym, "STOP", pr, p["stop"]))
    return out


# ═══════════════════════════════════════════════════════════════════════
#  CLOUDS (daily compound) · GOLD · PORTFOLIO ROLL-UP
# ═══════════════════════════════════════════════════════════════════════
def daily_compound(movements, annual_rate, today=None):
    """
    Day-by-day savings growth. A deposit on day D starts earning on D+1; a withdrawal on day D is
    removed at the start of D. Every day: balance *= (1 + rate/100/365).
    Returns {interest, final, series[(YYYY-MM-DD, balance)], months_elapsed}.
    The series is thinned (event days, month ends, today) so charts stay light.
    """
    t = today or datetime.now()
    today = datetime(t.year, t.month, t.day)
    deposits, withdrawals = {}, {}
    for r in movements:
        try:
            d0 = to_date(r.get("Date"))
        except Exception:
            continue
        d = datetime(d0.year, d0.month, d0.day)
        kind = str(r.get("Type") or "").strip().upper()
        amount = num(r.get("Amount"))
        if kind == "DEPOSIT":
            deposits[d] = deposits.get(d, 0.0) + amount
        elif kind in ("WITHDRAW", "WITHDRAWAL"):
            withdrawals[d] = withdrawals.get(d, 0.0) + amount
    days = sorted(set(deposits) | set(withdrawals))
    if not days or days[0] > today:
        return {"interest": 0.0, "final": 0.0, "series": [], "months_elapsed": 0}
    start = days[0]
    rate = num(annual_rate) / 100.0 / 365.0
    balance = interest = 0.0
    series = []
    one = timedelta(days=1)
    d = start
    while d <= today:
        balance = max(0.0, balance - withdrawals.get(d, 0.0))   # leaves at the start of its day
        if balance > 0:
            earned = balance * rate                              # today's deposits are not in yet
            balance += earned
            interest += earned
        balance += deposits.get(d, 0.0)                          # starts earning tomorrow
        if d == start or d == today or d in deposits or d in withdrawals or (d + one).day == 1:
            series.append((d.strftime(DATE_FMT), balance))
        d += one
    months = (today.year - start.year) * 12 + (today.month - start.month)
    return {"interest": interest, "final": balance, "series": series, "months_elapsed": months}


def _row_karat(r, default=24):
    k = num(r.get("Karat"))
    return int(k) if k and 1 <= k <= 24 and float(k).is_integer() else int(default)


def _default_karat():
    try:
        k = int(num(load_settings().get("gold_karat", 24)) or 24)
    except Exception:
        k = 24
    return k if 1 <= k <= 24 else 24


def recalc_gold(rows, default_karat=24):
    """
    Average-cost recalculation for gold, in place, on row dicts (Date, Type, Karat, Grams, Price, Fees,
    Invoice Total, _row). Every karat is its OWN pool (24k, 21k and 18k never mix): average cost, the
    "SELL exceeds what is held" check and realized P/L are per karat. A blank Karat means `default_karat`.
    Fills the GOLD_COMPUTED columns. Raises ValueError if a SELL exceeds the grams of that karat held.
    Returns {"grams", "cost", "realized", "pools": {karat: {"grams", "cost", "realized"}}}.
    """
    items = []
    for r in rows:
        typ = str(r.get("Type") or "").strip().upper()
        if typ not in GOLD_TYPES:
            continue
        try:
            d = to_date(r.get("Date"))
        except Exception:
            d = datetime.min
        items.append((d, r.get("_row", 0), r, typ))
    items.sort(key=lambda x: (x[0], x[1]))
    pools = {}
    realized_total = 0.0
    for d, rid, r, typ in items:
        g, p, fee = num(r.get("Grams")), num(r.get("Price")), num(r.get("Fees"))
        if g <= 0:
            continue
        k = _row_karat(r, default_karat)
        r["Karat"] = k
        pool = pools.setdefault(k, {"grams": 0.0, "cost": 0.0, "realized": 0.0})
        inv = num(r.get("Invoice Total"))
        actual = inv if inv != 0 else (g * p - fee if typ == "SELL" else g * p + fee)
        grams_before, cost_before = pool["grams"], pool["cost"]
        avg_before = cost_before / grams_before if grams_before > 1e-12 else 0.0
        realized = pnl_pct = 0.0
        if typ == "BUY":
            pool["grams"] += g
            pool["cost"] += actual
        else:
            if g > pool["grams"] + 1e-8:
                raise ValueError(
                    f"Gold: SELL of {fmt_qty(g)} g of {k}k in {_row_label(rid)} ({d:%Y-%m-%d}) exceeds the "
                    f"{fmt_qty(pool['grams'])} g of {k}k held at that date. Check the grams, the karat or the dates.")
            basis = avg_before * g
            realized = actual - basis
            pnl_pct = realized / basis if basis else 0.0
            pool["grams"] -= g
            pool["realized"] += realized
            realized_total += realized
            if pool["grams"] > 1e-12:
                pool["cost"] = avg_before * pool["grams"]
            else:
                pool["grams"], pool["cost"] = 0.0, 0.0
        avg_after = pool["cost"] / pool["grams"] if pool["grams"] > 1e-12 else 0.0
        base = sum(pl["cost"] for pl in pools.values()) + realized_total
        r["Grams Before"], r["Avg Cost Before"] = grams_before, avg_before
        r["Grams After"], r["Avg Cost After"] = pool["grams"], avg_after
        r["Realized Gain/Loss"], r["Transaction P/L %"] = realized, pnl_pct
        r["Total Return"] = realized_total
        r["Total Return %"] = realized_total / base if base > 1e-12 else 0.0
    return {"grams": sum(pl["grams"] for pl in pools.values()), "cost": sum(pl["cost"] for pl in pools.values()),
            "realized": realized_total, "pools": pools}


def simulate_gold(rows, new_data=None, replace_row=None, delete_row=None, default_karat=24):
    """Dry-run of a gold change on copies. Raises ValueError if it would break the holdings."""
    work = [dict(r) for r in rows if r.get("_row") not in (replace_row, delete_row)]
    if new_data is not None:
        work.append(dict(new_data, _row=replace_row if replace_row else NEW_ENTRY_ID))
    return recalc_gold(work, default_karat)


def rebuild_gold_ws(ws, default_karat=None):
    """Recalculate the Gold sheet in memory (caller saves). Old rows without a karat get the default karat."""
    h = ensure_headers(ws, GOLD_HEADERS)
    rows = ws_rows(ws, needs=("Date",))
    state = recalc_gold(rows, default_karat or _default_karat())
    for r in rows:
        for name in GOLD_COMPUTED + ["Karat"]:
            if name in h and name in r:
                ws.cell(r["_row"], h[name]).value = r[name]
    for name in ("Transaction P/L %", "Total Return %"):
        for rr in range(2, ws.max_row + 1):
            ws.cell(rr, h[name]).number_format = "0.00%"
    _resort_rows_by_date(ws, col(h, "Type", default=2), col(h, "Date", default=1))
    return state


def gold_price_for(prices, karat):
    """Price per gram for a karat from {24: p, 21: p, 18: p} (or one number for every karat).
    Missing karat -> derived from a filled one (price x karat / that karat). 0 = unknown."""
    if not isinstance(prices, dict):
        return num(prices)
    p = num(prices.get(karat, 0))
    if p > 0:
        return p
    for k2, v in prices.items():
        if num(v) > 0 and num(k2) > 0:
            return num(v) * karat / num(k2)
    return 0.0


def gold_summary(rows, prices, default_karat=24):
    """
    {grams, cost, value, unreal, realized, price, priced, by_karat}. `prices` = {karat: price/gram} or one
    number. A karat without a price is valued at cost. by_karat = [{karat, grams, cost, avg, price,
    value, unreal, realized}] for karats that are held or have realized P/L.
    """
    state = recalc_gold([dict(r) for r in rows], default_karat)
    by, value, any_priced = [], 0.0, False
    for k in sorted(state["pools"], reverse=True):
        pl = state["pools"][k]
        if pl["grams"] <= 1e-12 and abs(pl["realized"]) < 1e-12:
            continue
        pr = gold_price_for(prices, k)
        priced = pr > 0
        val = pl["grams"] * pr if priced else pl["cost"]
        any_priced = any_priced or (priced and pl["grams"] > 1e-12)
        value += val
        by.append({"karat": k, "grams": pl["grams"], "cost": pl["cost"],
                   "avg": pl["cost"] / pl["grams"] if pl["grams"] > 1e-12 else 0.0, "price": pr,
                   "value": val, "unreal": val - pl["cost"], "realized": pl["realized"]})
    grams, cost = state["grams"], state["cost"]
    price = value / grams if grams > 1e-12 and any_priced else 0.0
    return {"grams": grams, "cost": cost, "value": value, "unreal": value - cost,
            "realized": state["realized"], "price": price, "priced": any_priced, "by_karat": by}


def cashbox_holdings(store):
    return holdings(store.cb_state, "Cash Box", store.prices)


recalc_cashbox = cashbox_holdings          # name used in the update notes


def _pos_value(hold_rows):
    return sum((h["Value"] if h["Value"] is not None else h["Cost"]) for h in hold_rows if h["Open"])


def portfolio_rollup(store):
    """
    A = Stocks + Cash Box (open positions at last price, cost if no price) + Clouds balance
    B = A + Gold value
    true_profit = B value - net money deposited (Money In / Out).
    """
    stock_h = holdings(store.state, "Stocks", store.prices)
    cb_h = cashbox_holdings(store)
    gold = store.gold()
    a_value = _pos_value(stock_h) + _pos_value(cb_h) + store.clouds_final
    unreal = sum(h["Unreal"] for h in stock_h + cb_h if h["Unreal"] is not None)
    s_ret = sums(store.state)[3]
    c_ret = sums(store.cb_state)[3]
    a_profit = s_ret + c_ret + store.clouds_interest + unreal
    b_value = a_value + gold["value"]
    b_profit = a_profit + gold["unreal"] + gold["realized"]
    net = store.cash[2]
    true_profit = b_value - net
    return {"A": {"value": a_value, "profit": a_profit},
            "B": {"value": b_value, "profit": b_profit},
            "gold": gold, "net_deposited": net, "true_profit": true_profit,
            "true_pct": true_profit / net if net > 0 else None}


def asset_allocation(store):
    """[(Stocks, v), (Cash Box, v), (Clouds, v), (Gold, v)].
    Cash Box symbols with a note containing GOLD are moved to Gold (reclassified, never added twice)."""
    tagged = {str(r.get("Stock") or "").strip().upper() for r in store.cb
              if "GOLD" in str(r.get("Notes") or "").upper()}
    cb_h = cashbox_holdings(store)
    moved = _pos_value([h for h in cb_h if h["Stock"] in tagged])
    kept = _pos_value([h for h in cb_h if h["Stock"] not in tagged])
    stocks = _pos_value(holdings(store.state, "Stocks", store.prices))
    return [("Stocks", stocks), ("Cash Box", kept), ("Clouds", store.clouds_final),
            ("Gold", store.gold()["value"] + moved)]


# ── interest calculators ─────────────────────────────────────────────
def compound_interest(principal, annual_rate, months, compound=True):
    principal, annual_rate, months = num(principal), num(annual_rate), int(num(months))
    if principal <= 0 or months <= 0:
        return 0.0, 0.0
    mr = annual_rate / 100.0 / 12.0
    final = principal * ((1 + mr) ** months) if compound else principal * (1 + annual_rate / 100.0 * months / 12.0)
    return final, final - principal


def monthly_contribution(monthly_amount, annual_rate, months, compound=True):
    monthly_amount, annual_rate, months = num(monthly_amount), num(annual_rate), int(num(months))
    if monthly_amount <= 0 or months <= 0:
        return 0.0, 0.0, 0.0
    total = monthly_amount * months
    mr = annual_rate / 100.0 / 12.0
    if compound:
        final = total if mr == 0 else monthly_amount * (((1 + mr) ** months - 1) / mr)
    else:
        final = total + sum(monthly_amount * (annual_rate / 100.0) * ((months - m) / 12.0)
                            for m in range(1, months + 1))
    return final, total, final - total


# ═══════════════════════════════════════════════════════════════════════
#  FEES, VALIDATION, CSV IMPORT
# ═══════════════════════════════════════════════════════════════════════
def calc_fee(preset, typ, qty, price):
    """Fee from a preset: max(min_fee, value*commission%) + value*other% + fixed. None = manual."""
    if not preset or preset.get("name") == "Manual" or typ not in FEE_TYPES:
        return None
    value = num(qty) * num(price)
    if value <= 0:
        return 0.0
    fee = max(num(preset.get("min_fee")), value * num(preset.get("commission_pct")) / 100.0)
    fee += value * num(preset.get("other_pct")) / 100.0 + num(preset.get("fixed"))
    return round(fee, 2)


def validate_tx(v):
    """Same rules as the original program (+ fees on both sheets). Returns the dict to write."""
    date_ok(v["Date"])
    stock = v["Stock"].strip().upper()
    typ = v["Type"].upper()
    if not stock:
        raise ValueError("Enter the stock symbol/name.")
    qty, price, fees = num(v.get("Quantity")), num(v.get("Price")), num(v.get("Fees"))
    inv_text = str(v.get("Invoice Total", "")).strip()
    if inv_text:
        inv = num(inv_text)
    else:
        inv = qty * price - fees if typ == "SELL" else qty * price + fees
    if typ in ("BUY", "SELL", "BONUS", "STOCK DIVIDEND", "RIGHTS") and qty <= 0:
        raise ValueError("Enter a quantity greater than zero for this transaction type.")
    if price < 0 or inv < 0 or fees < 0:
        raise ValueError("Price, invoice total, and fees cannot be negative.")
    ratio = str(v.get("Action Ratio", "")).strip() if typ == "SPLIT" else ""
    if typ == "SPLIT":
        if not ratio:
            raise ValueError("For SPLIT, enter Action Ratio, e.g. 2:1.")
        parse_ratio(ratio)
    if typ == "CASH DIVIDEND" and inv <= 0 and qty * price <= 0:
        raise ValueError("For CASH DIVIDEND, enter Invoice Total as the cash received (or Quantity × Price).")
    return {"Date": v["Date"].strip(), "Stock": stock, "Type": typ, "Quantity": qty, "Price": price,
            "Invoice Total": inv, "Notes": v.get("Notes", ""), "Action Ratio": ratio, "Fees": fees}


_CSV_KEYS = {
    "Date": ("date", "trade date", "تاريخ", "التاريخ"),
    "Stock": ("stock", "symbol", "ticker", "security", "instrument", "السهم", "الرمز"),
    "Type": ("type", "side", "action", "operation", "buy/sell", "العملية", "النوع"),
    "Quantity": ("quantity", "qty", "shares", "volume", "الكمية"),
    "Price": ("price", "avg price", "execution price", "السعر"),
    "Fees": ("fees", "fee", "commission", "expenses", "مصاريف", "العمولة"),
    "Invoice Total": ("total", "invoice total", "net amount", "net value", "amount", "value", "الاجمالي", "القيمة"),
    "Notes": ("notes", "note", "remarks", "ملاحظات"),
}
_TYPE_WORDS = {"BUY": "BUY", "B": "BUY", "PURCHASE": "BUY", "BOUGHT": "BUY", "شراء": "BUY",
               "SELL": "SELL", "S": "SELL", "SOLD": "SELL", "SALE": "SELL", "بيع": "SELL"}
_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d", "%d.%m.%Y")


def _norm_date(s):
    s = str(s).strip()[:10] if len(str(s).strip()) > 10 and str(s).strip()[4] == "-" else str(s).strip()
    for f in _DATE_FORMATS:
        try:
            return datetime.strptime(s, f).strftime(DATE_FMT)
        except ValueError:
            continue
    raise ValueError(f"unrecognised date '{s}'")


def parse_broker_csv(path, existing_rows):
    """Auto-maps columns by header name. Returns (rows_to_add, duplicate_count, errors)."""
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames:
            raise ValueError("The CSV file is empty.")
        lookup = {}
        for name in reader.fieldnames:
            for key, alts in _CSV_KEYS.items():
                if name.strip().lower() in alts and key not in lookup:
                    lookup[key] = name
        missing = [k for k in ("Date", "Stock", "Type", "Quantity", "Price") if k not in lookup]
        if missing:
            raise ValueError("Could not find column(s): " + ", ".join(missing) +
                             f".\nColumns in file: {', '.join(reader.fieldnames)}")
        seen = {(r["Date"], str(r.get("Stock", "")).upper(), str(r.get("Type", "")).upper(),
                 round(num(r.get("Quantity")), 6), round(num(r.get("Price")), 6)) for r in existing_rows}
        rows, dups, errors = [], 0, []
        for i, rec in enumerate(reader, start=2):
            try:
                raw_type = str(rec.get(lookup["Type"], "")).strip().upper()
                typ = _TYPE_WORDS.get(raw_type, raw_type)
                v = {"Date": _norm_date(rec.get(lookup["Date"], "")), "Stock": rec.get(lookup["Stock"], ""),
                     "Type": typ, "Quantity": rec.get(lookup["Quantity"], ""), "Price": rec.get(lookup["Price"], ""),
                     "Fees": rec.get(lookup.get("Fees", ""), "") if "Fees" in lookup else "",
                     "Invoice Total": "", "Notes": rec.get(lookup.get("Notes", ""), "") if "Notes" in lookup else ""}
                data = validate_tx(v)
                key = (data["Date"], data["Stock"], data["Type"], round(data["Quantity"], 6), round(data["Price"], 6))
                if key in seen:
                    dups += 1
                    continue
                seen.add(key)
                rows.append(data)
            except Exception as e:
                errors.append(f"line {i}: {e}")
    return rows, dups, errors


PRICE_SOURCES = {"yahoo": "Yahoo Finance (yfinance)", "stooq": "Stooq (free CSV)", "custom": "Custom URL",
                 "mubasher": "Mubasher (your page URL)", "egx": "Egyptian Exchange - EGX (your page URL)",
                 "thndr": "THNDR (your page URL)",
                 "rubix": "Rubix / Mubasher Trade (auto-connect)", "snduk": "SNDUK funds (auto-connect)"}
PRICE_SOURCE_SHORT = {"yahoo": "Yahoo", "stooq": "Stooq", "custom": "Custom", "mubasher": "Mubasher",
                      "egx": "EGX", "thndr": "THNDR", "rubix": "Rubix", "snduk": "SNDUK"}
URL_SOURCES = ("custom", "mubasher", "egx", "thndr", "rubix", "snduk")     # sources driven by a URL + format + path
KARATS = (24, 21, 18)
OZ_GRAMS = 31.1034768                     # grams in one troy ounce
YF_MSG = ("Yahoo Finance needs the yfinance package.\nOpen Command Prompt and run:\n"
          "py -m pip install yfinance\n(or switch the price source in Settings, or type prices manually).")


def http_get(url, timeout=15, headers=None):
    """Plain HTTP GET (standard library only). Replaced by a fake in the tests."""
    import urllib.request
    h = {"User-Agent": "Mozilla/5.0 (StockTracker)", "Accept": "*/*"}
    h.update(headers or {})
    req = urllib.request.Request(url, headers=h)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read(2_000_000)
        enc = resp.headers.get_content_charset() or "utf-8"
    return raw.decode(enc, errors="replace")


def _to_price(v):
    p = num_or_none(v)
    if p is None or not math.isfinite(p) or p <= 0:
        raise ValueError(f"'{v}' is not a valid price")
    return p


def _json_path(obj, path):
    for part in [p for p in str(path).split(".") if p != ""]:
        if isinstance(obj, list):
            obj = obj[int(part)]
        elif isinstance(obj, dict):
            obj = obj[part]
        else:
            raise KeyError(part)
    return obj


def parse_price(text, fmt, spec):
    """
    Pull ONE price out of an HTTP response.
      json: spec = dotted path, e.g.  chart.result.0.meta.regularMarketPrice   (blank = the whole body is the number)
      csv : spec = column name (default Close); the newest row is used
      text: spec = regex with one capture group (default: first number)
    """
    fmt = (fmt or "json").strip().lower()
    spec = (spec or "").strip()
    if fmt == "json":
        data = json.loads(text)
        return _to_price(_json_path(data, spec) if spec else data)
    if fmt == "csv":
        want = spec or "Close"
        rows = list(csv.DictReader(io.StringIO(text.strip())))
        if not rows:
            raise ValueError("the CSV is empty")
        key = next((k for k in rows[0] if k and k.strip().lower() == want.lower()), None)
        if key is None:
            raise ValueError(f"column '{want}' not found (columns: {', '.join(k for k in rows[0] if k)})")
        dkey = next((k for k in rows[0] if k and k.strip().lower() == "date"), None)
        row = rows[-1]
        if dkey and all(re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(r.get(dkey) or "")) for r in rows):
            row = max(rows, key=lambda r: r[dkey])
        return _to_price(row[key])
    if fmt == "text":
        m = re.search(spec or r"(\d[\d,]*(?:\.\d+)?)", text)
        if not m:
            raise ValueError("the pattern was not found in the response")
        return _to_price((m.group(1) if m.groups() else m.group(0)).replace(",", ""))
    raise ValueError(f"unknown format '{fmt}' (use json, csv or text)")


_PRICE_KEYS = ("last", "lastprice", "last_price", "price", "close", "closeprice", "close_price", "ltp", "lasttradeprice")


_LOOSE_KEYS = ("price", "last", "close", "nav", "ltp", "value")


def _name_hit(v, name):
    return bool(name) and isinstance(v, str) and len(name) >= 4 and name.strip().lower() in v.lower()


def parse_table_price(text, sym, fmt="text", spec="", name=""):
    """
    Price of ONE stock from a page that lists MANY stocks (no {symbol} in the URL).
      json: finds the record that contains the symbol (any field equal to it) and reads its
            last / price / close field (or the field named in `spec`).
      text: web page or CSV text. Finds the symbol, then takes the first number after it
            (or the regex in `spec`; write {symbol} inside it where the symbol goes).
    """
    sym = str(sym).strip()
    fmt = (fmt or "text").strip().lower()
    spec = (spec or "").strip()
    if fmt == "json":
        data = json.loads(text)
        stack = [data]
        while stack:
            o = stack.pop()
            if isinstance(o, dict):
                if any(isinstance(v, str) and (v.strip().upper() == sym.upper() or _name_hit(v, name))
                       for v in o.values()):
                    if spec:
                        return _to_price(_json_path(o, spec))
                    low = {str(k).lower(): v for k, v in o.items()}
                    for k in _PRICE_KEYS:
                        if k in low and num_or_none(low[k]) not in (None, 0):
                            return _to_price(low[k])
                    for k, v in low.items():                    # loose: any field that looks like a price
                        if any(w in k for w in _LOOSE_KEYS) and not isinstance(v, (dict, list)) \
                                and num_or_none(v) not in (None, 0) and "change" not in k and "pct" not in k \
                                and "volume" not in k and "%" not in k:
                            return _to_price(v)
                    raise ValueError("found the stock but no price field - set the path to the price field name")
                stack.extend(o.values())
            elif isinstance(o, list):
                stack.extend(o)
        raise ValueError("symbol not found in the page")
    if fmt == "csv":
        rows = list(csv.DictReader(io.StringIO(text.strip())))
        for r in rows:
            if any(str(v).strip().upper() == sym.upper() for v in r.values() if v):
                want = spec or "Last"
                key = next((k for k in r if k and k.strip().lower() in ([want.lower()] + list(_PRICE_KEYS))), None)
                if key is None:
                    raise ValueError(f"column '{want}' not found (columns: {', '.join(k for k in r if k)})")
                return _to_price(r[key])
        raise ValueError("symbol not found in the file")
    plain = re.sub(r"(?is)<(script|style).*?</\1>", " ", text)
    plain = re.sub(r"(?s)<[^>]+>", " ", plain)
    plain = re.sub(r"&nbsp;|&#160;", " ", plain)
    if spec:
        m = re.search(spec.replace("{symbol}", re.escape(sym)), plain, re.I | re.S)
        if not m:
            raise ValueError("the pattern was not found for this symbol")
        return _to_price((m.group(1) if m.groups() else m.group(0)).replace(",", ""))
    m = re.search(r"(?<![A-Za-z0-9])" + re.escape(sym) + r"(?![A-Za-z0-9])", plain, re.I)
    if not m and name and len(name) >= 4:
        m = re.search(re.escape(name.strip()), plain, re.I)
    if not m:
        raise ValueError("symbol not found in the page")
    n = re.search(r"(?<![\w.])(\d[\d,]*\.\d+|\d{1,3}(?:,\d{3})+|\d+)(?![\w])", plain[m.end(): m.end() + 250])
    if not n:
        raise ValueError("no number after the symbol")
    return _to_price(n.group(1).replace(",", ""))


def _merged(settings):
    s = dict(DEFAULT_SETTINGS)
    if isinstance(settings, str):                      # old call style: fetch_prices(symbols, ".CA")
        settings = {"price_suffix": settings}
    s.update(settings or {})
    return s


def _fill(template, sym="", suffix="", karat=""):
    from urllib.parse import quote
    return (template.replace("{symbol_lower}", quote(sym.lower())).replace("{symbol}", quote(sym))
            .replace("{suffix}", suffix).replace("{karat}", str(karat)))


def _check_url(tpl, what, need_symbol):
    tpl = str(tpl or "").strip()
    if not tpl.lower().startswith(("http://", "https://")):
        raise RuntimeError(f"{what}: enter a URL starting with http:// or https:// in Settings.")
    if need_symbol and "{symbol" not in tpl:
        raise RuntimeError(f"{what}: the URL must contain {{symbol}} where the stock symbol goes.")
    return tpl


def _yahoo_last(symbol):
    try:
        import yfinance as yf
    except Exception:
        raise RuntimeError(YF_MSG)
    hist = yf.Ticker(symbol).history(period="5d")
    if hist is None or hist.empty:
        raise ValueError("no data")
    return float(hist["Close"].dropna().iloc[-1])


def _stooq_close(code):
    from urllib.parse import quote
    url = f"https://stooq.com/q/l/?s={quote(code.lower())}&f=sd2t2ohlcv&h&e=csv"
    try:
        return parse_price(http_get(url), "csv", "Close")
    except ValueError:
        raise ValueError(f"no data on Stooq for '{code.lower()}' (check the symbol and suffix)")


def _profile(s, src):
    """(stocks url, gold url, format, path) of a URL-driven source."""
    return (s.get(f"{src}_url"), s.get(f"{src}_gold_url"), s.get(f"{src}_format") or "json",
            s.get(f"{src}_path") or "")


def source_headers(s, src):
    """Extra request headers saved for a source, e.g. 'Referer: https://x/; Origin: https://x'."""
    out = {}
    for part in str(s.get(f"{src}_headers", "") or "").split(";;"):
        if ":" in part:
            k, v = part.split(":", 1)
            if k.strip():
                out[k.strip()] = v.strip()
    return out


def _fetch_with(src, symbols, s):
    """One source for many symbols -> ({sym: price}, {sym: error}). RuntimeError = setup problem."""
    if src not in PRICE_SOURCES:
        raise RuntimeError(f"Unknown price source '{src}'.")
    name = PRICE_SOURCES[src]
    tpl = fmt = path = ""
    if src in URL_SOURCES:
        url, _g, fmt, path = _profile(s, src)
        tpl = _check_url(url, name, False)
    table_mode = src in URL_SOURCES and "{symbol" not in tpl      # one page that lists many stocks
    page_cache = []
    got, failed = {}, {}
    for sym in symbols:
        try:
            if table_mode:
                if not page_cache:
                    hdr = source_headers(s, src)
                    u = _fill(tpl, "", s.get("price_suffix", ""))
                    page_cache.append(http_get(u, 15, hdr) if hdr else http_get(u))
                got[sym] = parse_table_price(page_cache[0], sym, fmt, path, catalog_name(s, sym))
                continue
            if src == "yahoo":
                got[sym] = _yahoo_last(sym + str(s.get("price_suffix", "")))
            elif src == "stooq":
                got[sym] = _stooq_close(sym + str(s.get("stooq_suffix", "")))
            else:
                got[sym] = parse_price(http_get(_fill(tpl, sym, str(s.get("price_suffix", "")))), fmt, path)
        except RuntimeError:
            raise
        except Exception as e:
            failed[sym] = str(e)
    return got, failed


def source_for(settings, kind="stocks"):
    """Source id for 'stocks', 'cashbox' or 'gold' ('' in settings = same as Stocks)."""
    s = _merged(settings)
    own = str(s.get("source_" + kind, "") or "") if kind in ("cashbox", "gold") else ""
    return own if own in PRICE_SOURCES else s.get("price_source", "yahoo")


def fetch_prices(symbols, settings=None, kind="stocks"):
    """
    Last price per stock from the chosen open source (settings['price_source']):
      yahoo  - yfinance, symbol + price_suffix (EGX = .CA, e.g. COMI.CA)
      stooq  - free CSV, symbol + stooq_suffix
      custom / mubasher / egx / thndr - the URL saved for that source ({symbol} inside), parsed by its
                                        format (json / csv / text) and path
    Symbols the main source cannot find are retried on settings['fallback_source'].
    Returns ({SYMBOL: price}, [problems]). Raises RuntimeError for setup problems of the main source.
    """
    s = _merged(settings)
    src = source_for(s, kind)
    got, failed = _fetch_with(src, list(symbols), s)
    fb = s.get("fallback_source", "none")
    notes = {}
    if failed and fb not in ("none", "", src):
        try:
            got2, failed2 = _fetch_with(fb, list(failed), s)
            for sym, price in got2.items():
                got[sym] = price
                failed.pop(sym, None)
            for sym, err in failed2.items():
                failed[sym] = f"{failed[sym]}  |  {PRICE_SOURCE_SHORT.get(fb, fb)}: {err}"
        except RuntimeError as e:
            notes["*"] = f"fallback source not used ({e})"
    problems = [f"{sym}: {err}" for sym, err in failed.items()] + list(notes.values())
    return got, problems


def _gold_base24(s, karat=None):
    """Price per gram of 24k gold (EGP) from the gold source + a note. For {karat} URLs pass karat."""
    src = source_for(s, "gold")
    hold = num(s.get("gold_karat", 24)) or 24
    if not 1 <= hold <= 24:
        hold = 24
    if src in URL_SOURCES:
        _u, gurl, fmt, path = _profile(s, src)
        tpl = _check_url(gurl, f"{PRICE_SOURCES[src]} gold", False)
        k = karat or hold
        price = parse_price(http_get(_fill(tpl, karat=f"{k:g}")), fmt, path)
        base = price * 24.0 / k
        return base, f"{PRICE_SOURCES[src]} gold URL (price per gram of {k:g}k)"
    if src == "stooq":
        oz, fx = _stooq_close("xauusd"), _stooq_close("usdegp")
    elif src == "yahoo":
        try:
            oz, fx = _yahoo_last("GC=F"), _yahoo_last("EGP=X")
        except ValueError as e:
            raise ValueError(f"gold/FX data unavailable on Yahoo ({e})")
    else:
        raise RuntimeError(f"Unknown price source '{src}'.")
    return oz * fx / OZ_GRAMS, f"{oz:,.2f} USD/oz × {fx:,.4f} EGP/USD ÷ {OZ_GRAMS:.4f}"


def fetch_gold_price(settings=None):
    """Gold price PER GRAM for the karat you hold (settings['gold_karat']). Returns (price, note)."""
    s = _merged(settings)
    karat = num(s.get("gold_karat", 24)) or 24
    if not 1 <= karat <= 24:
        karat = 24
    base, note = _gold_base24(s, karat)
    return round(base * karat / 24.0, 2), note + f" × {karat:g}/24"


def fetch_gold_all(settings=None):
    """Price per gram for 24k, 21k and 18k at once -> ({24: p, 21: p, 18: p}, note)."""
    s = _merged(settings)
    src = source_for(s, "gold")
    if src in URL_SOURCES and "{karat}" in str(_profile(s, src)[1] or ""):
        out = {}
        for k in KARATS:                                   # the site gives one price per karat
            base, note = _gold_base24(s, k)
            out[k] = round(base * k / 24.0, 2)
        return out, f"{PRICE_SOURCES[src]} gold URL, one request per karat"
    base, note = _gold_base24(s)
    return {k: round(base * k / 24.0, 2) for k in KARATS}, note


# ── editable gold prices per karat ──
def gold_price_table(settings):
    """{24: p, 21: p, 18: p} as stored; falls back to the single old gold_price for the karat you hold."""
    raw = settings.get("gold_prices") or {}
    out = {k: num(raw.get(str(k), 0)) for k in KARATS}
    hold = int(num(settings.get("gold_karat", 24)) or 24)
    old = num(settings.get(GOLD_PRICE_KEY, 0))
    if not any(out.values()) and old > 0 and hold in KARATS:
        out = {k: round(old * k / hold, 2) for k in KARATS}
    return out


def set_gold_prices(settings, prices, updated=""):
    """Store the three prices; a blank (0) one is derived from the first filled one. Updates gold_price."""
    prices = {int(k): num(v) for k, v in prices.items()}
    ref = next((k for k in KARATS if prices.get(k, 0) > 0), None)
    full = {}
    for k in KARATS:
        v = prices.get(k, 0)
        if v < 0:
            raise ValueError("Price cannot be negative.")
        full[k] = v if v > 0 else (round(prices[ref] * k / ref, 2) if ref else 0.0)
    settings["gold_prices"] = {str(k): full[k] for k in KARATS}
    sync_gold_price(settings)
    if updated:
        settings["gold_price_updated"] = updated
    return full


def sync_gold_price(settings):
    """gold_price (what market value uses) = the price of the karat you hold."""
    hold = int(num(settings.get("gold_karat", 24)) or 24)
    table = gold_price_table(settings)
    if hold in table and table[hold] > 0:
        settings[GOLD_PRICE_KEY] = table[hold]


def detect_price_spec(text, known):
    """
    Auto-detect how to read a price from a response: give the price you can SEE on the page.
    Returns (format, spec, note) ready for parse_price.  json -> dotted path; otherwise a text regex
    anchored on the words just before the number.
    """
    known = float(known)
    tol = max(0.0051, abs(known) * 1e-6)

    def walk(o, path):
        if isinstance(o, dict):
            for k, v in o.items():
                yield from walk(v, path + [str(k)])
        elif isinstance(o, list):
            for i, v in enumerate(o[:500]):
                yield from walk(v, path + [str(i)])
        else:
            yield path, o
    try:
        data = json.loads(text)
    except Exception:
        data = None
    if data is not None:
        for path, v in walk(data, []):
            try:
                if not isinstance(v, bool) and abs(float(str(v).replace(",", "")) - known) <= tol:
                    return "json", ".".join(path), f"found in JSON at {'.'.join(path)}"
            except (TypeError, ValueError):
                continue
    num_re = r"(\d[\d,]*(?:\.\d+)?)"
    for m in re.finditer(num_re, text):
        try:
            val = float(m.group(1).replace(",", ""))
        except ValueError:
            continue
        if abs(val - known) > tol:
            continue
        before = text[max(0, m.start() - 30):m.start()]
        spec = (re.escape(before) + r"\s*" if before else "") + num_re
        hit = re.search(spec, text)
        if hit and abs(float(hit.group(1).replace(",", "")) - known) <= tol:
            return "text", spec, "found in page text after: " + (before.strip()[-30:] or "(start)")
    raise ValueError("that price was not found in the response (is the page loaded by JavaScript? "
                     "then look for the site's JSON data URL instead)")


# ═══════════════════════════════════════════════════════════════════════
#  STORE  (state + every write goes through `_mutate`)
# ═══════════════════════════════════════════════════════════════════════
class Store:
    UNDO_LIMIT = 15

    def __init__(self):
        self.settings = load_settings()
        self.error = None
        self.undo_stack = []
        self.state, self.cb_state = {}, {}
        self.tx, self.cb, self.cf, self.cl = [], [], [], []
        self.prices = {}
        self._gold_rows = []
        self.gold_state = {"grams": 0.0, "cost": 0.0, "realized": 0.0}
        self._derive()
        self.recalc()

    @property
    def clouds_rate(self):
        return num(self.settings.get("clouds_annual_rate", 0.0))

    # ── reading ──
    def recalc(self):
        """Refresh button: recalculate, save once, reload from the same workbook object."""
        self.error = None
        wb = None
        try:
            wb = open_wb()
            self.state, self.cb_state = recalc_workbook(wb)
            save_wb(wb)
        except PermissionError:
            self.error = "portfolio.xlsx is open in Excel. Close it, then press Refresh."
        except Exception as e:
            self.error = str(e)
        try:
            if wb is None:
                wb = open_wb()
            self._load(wb)
        except Exception as e:
            self.error = self.error or str(e)

    def _load(self, wb):
        self.tx = read_sheet(wb, "Transactions")
        self.cb = read_sheet(wb, "CashBox")
        self.cf = read_sheet(wb, "CashFlows", needs=("Date",))
        self.cl = read_sheet(wb, "Clouds", needs=("Date",))
        self.prices = read_prices(wb)
        self.cash = cash_totals(wb)
        self.clouds_tot = clouds_totals(wb)
        self._gold_rows = read_sheet(wb, GOLD_FILE_SHEET, needs=("Date",))
        self._derive()
        self.recalc_clouds()
        try:
            self.gold_state = recalc_gold(self._gold_rows, self.default_karat)
        except ValueError as e:
            self.error = self.error or str(e)

    def _derive(self):
        """Everything computed from rows already in memory."""
        self.cf_years = yearly_cashflows(getattr(self, "cf", []))
        self.stock_years, self.stock_overall = yearly_totals(self.tx)
        self.cb_years, self.cb_overall = yearly_totals(self.cb)
        self.stock_avg, self.cb_avg = buy_sell_avg(self.tx), buy_sell_avg(self.cb)
        self.stock_months, self.cb_months = monthly_totals(self.tx), monthly_totals(self.cb)
        if not hasattr(self, "cash"):
            self.cash = (0.0, 0.0, 0.0)
            self.clouds_tot = (0.0, 0.0, 0.0)
            self.clouds_final = self.clouds_interest = 0.0
            self.clouds_months = 0
            self.clouds_series = []

    @property
    def gold_rows(self):
        return self._gold_rows

    def recalc_clouds(self):
        info = daily_compound(self.cl, self.clouds_rate)
        self.clouds_interest, self.clouds_final = info["interest"], info["final"]
        self.clouds_series, self.clouds_months = info["series"], info["months_elapsed"]

    @property
    def default_karat(self):
        k = int(num(self.settings.get("gold_karat", 24)) or 24)
        return k if 1 <= k <= 24 else 24

    def gold(self):
        return gold_summary(self._gold_rows, gold_price_table(self.settings), self.default_karat)

    # ── derived numbers used by the dashboard ──
    def hold_rows(self):
        return holdings(self.state, "Stocks", self.prices) + holdings(self.cb_state, "Cash Box", self.prices)

    def broker_cash(self):
        eff = cash_effect(self.tx)
        if self.settings.get("cash_includes_cashbox"):
            eff += cash_effect(self.cb)
        return self.cash[2] + eff

    def scope_holdings(self):
        rows = holdings(self.state, "Stocks", self.prices)
        if self.settings.get("cash_includes_cashbox"):
            rows += holdings(self.cb_state, "Cash Box", self.prices)
        return rows

    def account_value(self):
        """Broker cash + market value of open positions (cost where no price is known)."""
        value = self.broker_cash()
        for h in self.scope_holdings():
            if h["Open"]:
                value += h["Value"] if h["Value"] is not None else h["Cost"]
        return value

    def xirr(self):
        return portfolio_xirr(self.cf, self.account_value())

    def symbols(self):
        return sorted({str(r.get("Stock")).upper() for r in self.tx + self.cb if r.get("Stock")})

    def open_symbols(self):
        return {h["Stock"] for h in self.hold_rows() if h["Open"]}

    # ── writing: snapshot -> modify in memory -> recalc -> one atomic save ──
    def _snapshot(self):
        try:
            with open(EXCEL_FILE, "rb") as f:
                self.undo_stack.append(f.read())
            del self.undo_stack[:-self.UNDO_LIMIT]
            return True
        except Exception:
            return False

    def _mutate(self, fn):
        pushed = self._snapshot()
        try:
            wb = open_wb()
            prepare_workbook(wb)
            fn(wb)
            self.state, self.cb_state = recalc_workbook(wb)   # raises before saving if data is invalid
            save_wb(wb)
        except Exception:
            if pushed and self.undo_stack:
                self.undo_stack.pop()
            raise
        self.error = None
        self._load(wb)

    def can_undo(self):
        return bool(self.undo_stack)

    def undo(self):
        if not self.undo_stack:
            return False
        data = self.undo_stack.pop()
        tmp = EXCEL_FILE + ".tmp"
        with open(tmp, "wb") as f:
            f.write(data)
        os.replace(tmp, EXCEL_FILE)
        self.recalc()
        return True

    def restore_from(self, path):
        self._snapshot()
        restore_backup(path)
        self.recalc()

    def rows_for(self, sheet):
        if sheet == GOLD_FILE_SHEET:
            return self._gold_rows
        return self.cb if sheet == "CashBox" else self.tx

    def check_gold(self, row, data):
        """Raise ValueError if saving gold `data` (new, or replacing `row`) would oversell."""
        simulate_gold(self._gold_rows, new_data=data, replace_row=row, default_karat=self.default_karat)

    def check_tx(self, sheet, row, data):
        """Raise ValueError if saving `data` (new or replacing `row`) would break the portfolio."""
        simulate(self.rows_for(sheet), new_data=data, replace_row=row, sheet=sheet)

    def check_delete(self, sheet, row):
        if sheet == GOLD_FILE_SHEET:
            simulate_gold(self._gold_rows, delete_row=row, default_karat=self.default_karat)
            return
        simulate(self.rows_for(sheet), delete_row=row, sheet=sheet)

    def write_tx(self, sheet, row, v):
        def fn(wb):
            ws = wb[sheet]
            h = ensure_headers(ws, TX_HEADERS)
            r = row or ws.max_row + 1
            cmap = {"Date": col(h, "Date"), "Stock": col(h, *ALIASES["Stock"]), "Type": col(h, "Type"),
                    "Quantity": col(h, *ALIASES["Quantity"]), "Price": col(h, *ALIASES["Price"]),
                    "Invoice Total": col(h, *ALIASES["Invoice Total"]), "Notes": col(h, "Notes"),
                    "Action Ratio": col(h, "Action Ratio"), "Fees": col(h, "Fees")}
            for name, value in v.items():
                if cmap.get(name):
                    ws.cell(r, cmap[name]).value = value
        self._mutate(fn)

    def import_rows(self, sheet, rows):
        def fn(wb):
            ws = wb[sheet]
            h = ensure_headers(ws, TX_HEADERS)
            for v in rows:
                r = ws.max_row + 1
                for name, value in v.items():
                    c = col(h, *ALIASES.get(name, (name,)))
                    if c:
                        ws.cell(r, c).value = value
        self._mutate(fn)

    def delete_row(self, sheet, row):
        self._mutate(lambda wb: wb[sheet].delete_rows(row, 1))

    def write_simple(self, sheet, header_list, row, v):
        def fn(wb):
            ws = wb[sheet]
            h = ensure_headers(ws, header_list)
            r = row or ws.max_row + 1
            for name, value in v.items():
                c = col(h, name)
                if c:
                    ws.cell(r, c).value = value
        self._mutate(fn)

    def set_prices(self, updates):
        """updates: {SYMBOL: {field: value}} with fields price/target/stop/watch/notes. Stamps the date."""
        today = datetime.now().strftime(DATE_FMT)

        def fn(wb):
            ws = wb["Prices"]
            h = ensure_headers(ws, PRICES_HEADERS)
            existing = {}
            for r in range(2, ws.max_row + 1):
                s = str(ws.cell(r, h["Stock"]).value or "").strip().upper()
                if s:
                    existing[s] = r
            for sym, f in updates.items():
                r = existing.get(sym)
                if r is None:
                    r = ws.max_row + 1
                    existing[sym] = r
                    ws.cell(r, h["Stock"]).value = sym
                if "price" in f:
                    ws.cell(r, h["Last Price"]).value = f["price"]
                    ws.cell(r, h["Updated"]).value = today
                for key, name in (("target", "Target"), ("stop", "Stop Loss"), ("notes", "Notes")):
                    if key in f:
                        ws.cell(r, h[name]).value = f[key]
                if "watch" in f:
                    ws.cell(r, h["Watch"]).value = "YES" if f["watch"] else None
        self._mutate(fn)

    def delete_price(self, sym):
        def fn(wb):
            ws = wb["Prices"]
            h = headers(ws)
            for r in range(ws.max_row, 1, -1):
                if str(ws.cell(r, h["Stock"]).value or "").strip().upper() == sym:
                    ws.delete_rows(r, 1)
        self._mutate(fn)

    def save_settings(self):
        save_settings(self.settings)

    def set_rate(self, rate):
        self.settings["clouds_annual_rate"] = rate
        self.save_settings()
        self.recalc()


# ═════════════════ securities list (symbol -> full name) ═════════════════
# Well-known EGX tickers (check them: names can change). Your own entries always win.
SEED_CATALOG = {
    "COMI": "Commercial International Bank (CIB)", "ETEL": "Telecom Egypt", "SWDY": "Elsewedy Electric",
    "TMGH": "Talaat Moustafa Group", "EAST": "Eastern Company", "HRHO": "EFG Holding (EFG Hermes)",
    "ABUK": "Abou Kir Fertilizers", "ORAS": "Orascom Construction", "EKHO": "Egypt Kuwait Holding",
    "FWRY": "Fawry for Banking Technology", "PHDC": "Palm Hills Developments", "MNHD": "Madinet Nasr Housing",
    "ESRS": "Ezz Steel", "SKPC": "Sidi Kerir Petrochemicals", "MFPC": "Misr Fertilizers (MOPCO)",
    "JUFO": "Juhayna Food Industries", "CLHO": "Cleopatra Hospital", "ORWE": "Oriental Weavers",
    "EFIH": "e-finance", "ADIB": "Abu Dhabi Islamic Bank - Egypt", "CIEB": "Credit Agricole Egypt",
    "HDBK": "Housing and Development Bank", "QNBA": "QNB Egypt", "ISPH": "Ibnsina Pharma",
    "EGAL": "Egypt Aluminium", "AMOC": "Alexandria Mineral Oils", "ORHD": "Orascom Development Egypt",
    "OCDI": "SODIC (Sixth of October Development)", "EMFD": "Emaar Misr for Development",
    "BTFH": "Beltone Holding", "CCAP": "Qalaa Holdings", "DCRC": "Delta Construction & Rebuilding",
    "EIOD": "E-Finance? (check)",
}
SEED_CATALOG.pop("EIOD", None)


def _cat(settings):
    c = (settings or {}).get("catalog")
    return c if isinstance(c, dict) else {}


def catalog_name(settings, sym):
    """Full name for a symbol: your saved name first, then the built-in list, else ''."""
    sym = str(sym or "").strip().upper()
    own = _cat(settings).get(sym)
    if isinstance(own, dict) and own.get("name"):
        return str(own["name"])
    return SEED_CATALOG.get(sym, "")


def catalog_type(settings, sym):
    own = _cat(settings).get(str(sym or "").strip().upper())
    return (own or {}).get("type", "stock") if isinstance(own, dict) else "stock"


def catalog_set(settings, sym, name, typ="stock"):
    sym = str(sym or "").strip().upper()
    name = str(name or "").strip()
    if not sym or not name:
        return False
    cat = dict(_cat(settings))
    if cat.get(sym, {}).get("name") == name and cat[sym].get("type") == typ:
        return False
    cat[sym] = {"name": name, "type": typ if typ in ("stock", "fund") else "stock"}
    settings["catalog"] = cat
    return True


def catalog_import_text(settings, text, typ="stock"):
    """Paste lines like  'COMI, Commercial International Bank'  (comma, semicolon or tab). Returns how many were added."""
    n = 0
    for line in str(text or "").splitlines():
        parts = [p.strip().strip('"') for p in re.split(r"[;\t,]", line, maxsplit=2) if p.strip()]
        if len(parts) >= 2 and re.fullmatch(r"[A-Za-z0-9.\-_]{1,20}", parts[0]):
            t = typ
            if len(parts) == 3 and parts[2].lower() in ("stock", "fund"):
                t = parts[2].lower()
            n += bool(catalog_set(settings, parts[0], parts[1], t) or True)
    return n


# ═════════════════ news for what you hold ═════════════════
def _sites(text):
    return [x.strip().lower().replace("https://", "").replace("http://", "").strip("/")
            for x in re.split(r"[,;\s]+", str(text or "")) if x.strip()]


def news_query(name, sym, sites_text):
    sites = _sites(sites_text)
    what = f'"{name}"' if name else f'"{sym}"'
    if name and sym:
        what = f'("{name}" OR "{sym}")'
    site_q = " OR ".join(f"site:{x}" for x in sites)
    return f"{what} ({site_q})" if site_q else what


def news_page_url(name, sym, sites_text):
    from urllib.parse import quote_plus
    return "https://www.google.com/search?tbm=nws&q=" + quote_plus(news_query(name, sym, sites_text))


def news_rss_url(name, sym, sites_text, lang="ar"):
    from urllib.parse import quote_plus
    ceid = {"ar": "EG:ar", "en": "EG:en"}.get(lang, "EG:ar")
    return (f"https://news.google.com/rss/search?q={quote_plus(news_query(name, sym, sites_text))}"
            f"&hl={lang}&gl=EG&ceid={ceid}")


NEWS_EXTRA_SITES = "arabfinance.com, zawya.com, alborsaanews.com, amwalalghad.com, dailynewsegypt.com, enterprise.press"


def _news_ts(d):
    try:
        from email.utils import parsedate_to_datetime
        return parsedate_to_datetime(d).timestamp()
    except Exception:
        return 0.0


def parse_news_rss(xml_text, limit=8):
    import html as _h
    import xml.etree.ElementTree as ET
    root = ET.fromstring(xml_text.strip())
    out = []
    for it in root.iter("item"):
        title = (it.findtext("title") or "").strip()
        link = (it.findtext("link") or "").strip()
        if title and link:
            summ = re.sub(r"\s+", " ", _h.unescape(re.sub(r"(?s)<[^>]+>", " ", it.findtext("description") or ""))).strip()
            d = (it.findtext("pubDate") or "").strip()
            out.append({"title": title, "link": link, "date": d, "ts": _news_ts(d),
                        "source": (it.findtext("source") or "").strip(), "summary": summ})
    out.sort(key=lambda x: -x["ts"])
    return out[:limit]


def _rss(url, limit):
    return parse_news_rss(http_get(url), limit)


def fetch_news(name, sym, sites_text, limit=8, wide=True):
    """
    Latest headlines about one security. Search order: your chosen sites -> (if wide) other Egyptian finance
    sites -> the open web with the name + 'البورصة'. Arabic first, then English. Raises only if every request fails.
    """
    plans = [sites_text]
    if wide:
        plans.append(", ".join(_sites(sites_text) + _sites(NEWS_EXTRA_SITES)))
        plans.append("")
    last_err, any_ok = None, False
    for plan in plans:
        for lang in ("ar", "en"):
            try:
                items = _rss(news_rss_url(name, sym, plan, lang), limit)
                any_ok = True
            except Exception as e:
                last_err = e
                continue
            if items:
                return items
    if not any_ok and last_err:
        raise last_err
    return []
