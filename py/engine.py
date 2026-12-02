"""
engine.py - the part of Portfolio PRO that does NOT depend on Excel or a screen.

It runs in two places with exactly the same code:
  * on the laptop (desktop app sync, phone server)
  * inside the iPad app (Python in the browser via Pyodide)
so the iPad shows the same numbers as the desktop app.

Data model ("dataset", also the sync file):
  {"v": 1,
   "tables":   {"Transactions"|"CashBox"|"CashFlows"|"Clouds"|"Gold": {id: {"f": fields, "ts": ms, "o": order, "d": 0/1}}},
   "prices":   {SYMBOL: {"f": {price, updated, target, stop, watch, notes}, "ts": ms, "d": 0/1}},
   "settings": {key: {"v": value, "ts": ms}}}
ts = last change time, o = order of entry (same-day entries are calculated in this order), d = 1 means deleted.
Two datasets are combined with merge(): per record the newest change wins, so nothing is lost when both
the iPad and the laptop were used while apart.
"""
import copy
import hashlib
import json
import secrets
import time
from datetime import datetime

import tracker_core as core
from tracker_core import num, num_or_none, DATE_FMT

VERSION = 1
TX_FIELDS = ["Date", "Stock", "Type", "Quantity", "Price", "Fees", "Invoice Total", "Action Ratio", "Notes"]
FIELDS = {
    "Transactions": TX_FIELDS,
    "CashBox": TX_FIELDS,
    "CashFlows": ["Date", "Type", "Amount", "Flow Type", "Notes"],
    "Clouds": ["Date", "Type", "Amount", "Notes"],
    "Gold": ["Date", "Type", "Karat", "Grams", "Price", "Fees", "Invoice Total", "Notes"],
}
NUMERIC = {"Quantity", "Price", "Fees", "Invoice Total", "Amount", "Grams", "Karat"}
SYNC_SETTINGS = ("currency", "clouds_annual_rate", "gold_prices", "gold_price_updated", "gold_karat",
                 "fee_presets", "default_fee_preset", "concentration_pct", "cash_includes_cashbox", "catalog")


def now_ms():
    return int(time.time() * 1000)


# ═══════════════════════════ records & hashing ══════════════════════════
def canon(table, raw):
    """Normalise one row so both sides compare/hash the same way."""
    out = {}
    for k in FIELDS[table]:
        v = raw.get(k)
        if k == "Date":
            out[k] = core.dstr(v)
        elif k in NUMERIC:
            n = num_or_none(v)
            out[k] = None if n is None else round(float(n), 8)
        else:
            out[k] = "" if v is None else str(v).strip()
    if "Stock" in out:
        out["Stock"] = out["Stock"].upper()
    if "Type" in out:
        out["Type"] = out["Type"].upper()
    return out


def _fl(v):
    n = num_or_none(v)
    return None if n is None else float(n)


def canon_price(raw):
    return {"price": _fl(raw.get("price")), "updated": core.dstr(raw.get("updated")),
            "target": _fl(raw.get("target")), "stop": _fl(raw.get("stop")),
            "watch": bool(raw.get("watch")), "notes": "" if raw.get("notes") is None else str(raw.get("notes"))}


def digest(obj):
    return hashlib.md5(json.dumps(obj, sort_keys=True, default=str).encode("utf-8")).hexdigest()[:12]


def new_id():
    return secrets.token_hex(8)


def empty_dataset():
    return {"v": VERSION, "tables": {t: {} for t in FIELDS}, "prices": {}, "settings": {}}


def normalise(ds):
    """Fill in missing parts of a dataset read from a file / the phone."""
    ds = ds or {}
    out = empty_dataset()
    for t in FIELDS:
        for rid, rec in ((ds.get("tables") or {}).get(t) or {}).items():
            out["tables"][t][str(rid)] = {"f": canon(t, rec.get("f") or {}), "ts": int(rec.get("ts") or 0),
                                          "o": float(rec.get("o") or 0), "d": 1 if rec.get("d") else 0}
    for sym, rec in (ds.get("prices") or {}).items():
        out["prices"][str(sym).upper()] = {"f": canon_price(rec.get("f") or {}), "ts": int(rec.get("ts") or 0),
                                           "d": 1 if rec.get("d") else 0}
    for k, rec in (ds.get("settings") or {}).items():
        out["settings"][k] = {"v": rec.get("v"), "ts": int(rec.get("ts") or 0)}
    return out


# ═══════════════════════════ merging ════════════════════════════════════
def _key(rec):
    return (int(rec.get("ts", 0)), int(rec.get("d", 0)),
            json.dumps(rec.get("f", rec.get("v")), sort_keys=True, default=str))


def _pick(x, y):
    if x is None:
        return y
    if y is None:
        return x
    return x if _key(x) >= _key(y) else y


def merge(a, b):
    """Combine two datasets. Per record the newest change wins; deletions win over older edits."""
    a, b = normalise(a), normalise(b)
    out = empty_dataset()
    for t in FIELDS:
        for rid in set(a["tables"][t]) | set(b["tables"][t]):
            out["tables"][t][rid] = copy.deepcopy(_pick(a["tables"][t].get(rid), b["tables"][t].get(rid)))
    for sym in set(a["prices"]) | set(b["prices"]):
        out["prices"][sym] = copy.deepcopy(_pick(a["prices"].get(sym), b["prices"].get(sym)))
    for k in set(a["settings"]) | set(b["settings"]):
        out["settings"][k] = copy.deepcopy(_pick(a["settings"].get(k), b["settings"].get(k)))
    return out


def same(a, b):
    """True when two datasets hold identical information."""
    return json.dumps(normalise(a), sort_keys=True) == json.dumps(normalise(b), sort_keys=True)


# ═══════════════════════════ reading a dataset ══════════════════════════
def live_rows(ds, table):
    """[(id, record)] of the not-deleted rows, in calculation order (date, then order of entry)."""
    items = [(rid, rec) for rid, rec in ds["tables"][table].items() if not rec.get("d")]
    items.sort(key=lambda x: (x[1]["f"].get("Date", ""), x[1].get("o", 0), x[0]))
    return items


def settings_of(ds):
    s = json.loads(json.dumps(core.DEFAULT_SETTINGS))
    for k, rec in (ds.get("settings") or {}).items():
        if k in SYNC_SETTINGS and rec.get("v") is not None:
            s[k] = rec["v"]
    return s


class MemStore(core.Store):
    """Same numbers as the desktop Store, but built from a dataset instead of the Excel file."""

    def __init__(self, ds):
        ds = normalise(ds)
        self.ds = ds
        self.settings = settings_of(ds)
        self.error = None
        self.undo_stack = []
        self.ids = {t: {} for t in FIELDS}               # table -> {row number: id}
        rows = {}
        for t in FIELDS:
            lst = []
            for n, (rid, rec) in enumerate(live_rows(ds, t), start=2):
                d = dict(rec["f"])
                d["_row"], d["_id"] = n, rid
                lst.append(d)
                self.ids[t][n] = rid
            rows[t] = lst
        self.state, self.cb_state = {}, {}
        problems = []
        for t, attr in (("Transactions", "state"), ("CashBox", "cb_state")):
            entries = [e for e in (core.entry_from_row(r) for r in rows[t]) if e]
            try:
                st, results = core.calc_entries(entries, "Stocks" if t == "Transactions" else "Cash Box")
            except ValueError as e:
                problems.append(f"{t}: {e}")
                continue
            setattr(self, attr, st)
            for r in rows[t]:
                r.update(results.get(r["_row"], {}))
        self.tx, self.cb, self.cf, self.cl = rows["Transactions"], rows["CashBox"], rows["CashFlows"], rows["Clouds"]
        self._gold_rows = rows["Gold"]
        self.gold_state = {"grams": 0.0, "cost": 0.0, "realized": 0.0, "pools": {}}
        try:
            self.gold_state = core.recalc_gold(self._gold_rows, self.default_karat)
        except ValueError as e:
            problems.append(f"Gold: {e}")
        self.prices = {sym: dict(rec["f"]) for sym, rec in ds["prices"].items() if not rec.get("d")}
        self.cash = self._totals(self.cf)
        self.clouds_tot = self._totals(self.cl)
        self._derive()
        self.recalc_clouds()
        if problems:
            self.error = ("These entries conflict after combining devices - fix them on the laptop: "
                          + " | ".join(problems))

    @staticmethod
    def _totals(rows):
        dep = wd = 0.0
        for r in rows:
            t = str(r.get("Type") or "").upper()
            a = num(r.get("Amount"))
            if t == "DEPOSIT":
                dep += a
            elif t in ("WITHDRAW", "WITHDRAWAL"):
                wd += a
        return dep, wd, dep - wd

    def ordinal(self, table, rid):
        return next((n for n, i in self.ids[table].items() if i == rid), None)


# ═══════════════════════════ state for the phone / iPad ═════════════════
def _clean(v):
    if hasattr(v, "strftime"):
        return v.strftime(DATE_FMT)
    if isinstance(v, float) and v != v:
        return None
    return v


def _rows(rows, fields, limit=60):
    rows = sorted(rows, key=lambda r: (str(_clean(r.get("Date")) or ""), r.get("_row", 0)), reverse=True)[:limit]
    return [{f: _clean(r.get(f)) for f in fields + ["_row", "_id"]} for r in rows]


def build_state(store, limit=60):
    roll = core.portfolio_rollup(store)
    holds = store.hold_rows()
    s_in, s_rea, s_div, s_ret = core.sums(store.state)
    c_in, c_rea, c_div, c_ret = core.sums(store.cb_state)
    xr = store.xirr()
    gold = roll["gold"]
    st = store.settings
    price_tbl = core.gold_price_table(st)
    alerts = []
    limit_pct = num(st.get("concentration_pct", 30))
    if limit_pct > 0:
        for sym, share in core.concentration(holds, limit_pct):
            alerts.append(["warn", f"{sym} is {share:.0f}% of your open positions (limit {limit_pct:g}%)."])
    for sym, kind, price, level in core.price_alerts(store.prices, store.open_symbols()):
        alerts.append(["ok" if kind == "TARGET" else "bad",
                       f"{'Target reached' if kind == 'TARGET' else 'Stop-loss hit'}: {sym} at {price:g} "
                       f"({'target' if kind == 'TARGET' else 'stop'} {level:g})."])
    _mv, _c, _u, missing = core.market_summary(holds)
    if missing:
        alerts.append(["warn", "No price for: " + ", ".join(missing)])
    if store.broker_cash() < -0.005:
        alerts.append(["bad", "Broker cash is negative - a deposit may be missing."])

    pos = {}
    for h in holds:
        if h["Open"]:
            pos[h["Stock"]] = pos.get(h["Stock"], 0.0) + h["Shares"]
    price_rows = []
    for sym in sorted(set(store.symbols()) | set(store.prices)):
        p = store.prices.get(sym, {})
        price_rows.append({"Stock": sym, "price": p.get("price"), "updated": p.get("updated", ""),
                           "target": p.get("target"), "stop": p.get("stop"), "watch": bool(p.get("watch")),
                           "shares": pos.get(sym, 0.0), "notes": p.get("notes", "")})
    hold_fields = ["Source", "Stock", "Shares", "Avg", "Cost", "Price", "Value", "Unreal", "UnrealPct",
                   "Realized", "Dividends", "Grand", "Open"]
    tx_fields = ["Date", "Stock", "Type", "Quantity", "Price", "Fees", "Invoice Total", "Action Ratio", "Realized Gain/Loss", "Notes"]
    return {
        "app": "stock-tracker-mobile", "generated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "currency": st.get("currency", "EGP"), "error": store.error,
        "dashboard": {
            "A_value": roll["A"]["value"], "A_profit": roll["A"]["profit"],
            "B_value": roll["B"]["value"], "B_profit": roll["B"]["profit"],
            "net_deposited": roll["net_deposited"], "true_profit": roll["true_profit"], "true_pct": roll["true_pct"],
            "xirr": xr, "stocks_return": s_ret, "cashbox_return": c_ret, "stocks_in": s_in, "cashbox_in": c_in,
            "clouds_interest": store.clouds_interest, "clouds_final": store.clouds_final,
            "clouds_rate": store.clouds_rate, "broker_cash": store.broker_cash(),
            "gold_value": gold["value"], "gold_grams": gold["grams"], "gold_unreal": gold["unreal"],
            "gold_realized": gold["realized"], "gold_cost": gold["cost"],
            "held_stocks": core.held_cost(store.state), "held_cashbox": core.held_cost(store.cb_state),
        },
        "alerts": alerts,
        "holdings": [dict({f: _clean(h.get(f)) for f in hold_fields}, Name=core.catalog_name(st, h["Stock"]))
                     for h in holds if h["Open"]],
        "catalog": dict(core.SEED_CATALOG, **{k: v.get("name", "") for k, v in (st.get("catalog") or {}).items()
                                              if isinstance(v, dict) and v.get("name")}),
        "news": [{"Stock": h["Stock"], "Name": core.catalog_name(st, h["Stock"]), "Source": h["Source"],
                  "url": core.news_page_url(core.catalog_name(st, h["Stock"]), h["Stock"],
                                            st.get("news_sites_funds" if h["Source"] == "Cash Box" else "news_sites_stocks"))}
                 for h in holds if h["Open"]],
        "prices": price_rows,
        "gold": {"grams": gold["grams"], "cost": gold["cost"], "value": gold["value"], "unreal": gold["unreal"],
                 "realized": gold["realized"], "by_karat": gold["by_karat"],
                 "prices": {str(k): v for k, v in price_tbl.items()}, "default_karat": store.default_karat,
                 "updated": st.get("gold_price_updated", ""),
                 "rows": _rows(store.gold_rows, ["Date", "Type", "Karat", "Grams", "Price", "Fees", "Invoice Total",
                                                 "Realized Gain/Loss", "Notes"], limit)},
        "recent": {
            "Transactions": _rows(store.tx, tx_fields, limit), "CashBox": _rows(store.cb, tx_fields, limit),
            "CashFlows": _rows(store.cf, ["Date", "Type", "Amount", "Flow Type", "Notes"], limit),
            "Clouds": _rows(store.cl, ["Date", "Type", "Amount", "Notes"], limit),
        },
        "symbols": store.symbols(), "presets": st.get("fee_presets", []),
        "default_preset": st.get("default_fee_preset", "Manual"),
        "types": core.TYPES, "flow_types": core.FLOW_TYPES, "karats": list(core.KARATS),
        "fetch": {"source": core.PRICE_SOURCE_SHORT.get(st.get("price_source", "yahoo"), "?"),
                  "stocks": bool(st.get("fetch_stocks", True)), "cashbox": bool(st.get("fetch_cashbox", True)),
                  "gold": bool(st.get("fetch_gold", True))},
    }


# ═══════════════════════════ changes (iPad app) ═════════════════════════
def _check_simple(table, raw):
    core.date_ok(str(raw.get("Date") or ""))
    typ = str(raw.get("Type") or "").upper()
    if typ not in ("DEPOSIT", "WITHDRAW"):
        raise ValueError("Type must be DEPOSIT or WITHDRAW.")
    amount = num(raw.get("Amount"))
    if amount < 0 or (amount == 0 and table == "Clouds"):
        raise ValueError("Amount must be positive.")
    flow = str(raw.get("Flow Type") or "NORMAL")
    return {"Date": str(raw["Date"]).strip(), "Type": typ, "Amount": amount,
            "Flow Type": flow if flow in core.FLOW_TYPES else "NORMAL", "Notes": str(raw.get("Notes") or "")}


def validate(table, raw, store, rid=None, preset=None):
    """Same checks as the desktop app. Returns the canonical fields or raises ValueError."""
    ordinal = store.ordinal(table, rid) if rid else None
    if rid and ordinal is None:
        raise ValueError("That entry no longer exists.")
    if table in ("Transactions", "CashBox"):
        v = {k: "" if raw.get(k) is None else str(raw.get(k)) for k in TX_FIELDS}
        typ = v["Type"].upper()
        if not v["Fees"].strip() and preset:
            p = next((x for x in store.settings.get("fee_presets", []) if x.get("name") == preset), None)
            fee = core.calc_fee(p, typ, num(v["Quantity"]), num(v["Price"]))
            if fee is not None:
                v["Fees"] = str(fee)
        data = core.validate_tx(v)
        store.check_tx(table, ordinal, data)
        return canon(table, data)
    if table == "Gold":
        typ = str(raw.get("Type") or "").upper()
        if typ not in core.GOLD_TYPES:
            raise ValueError("Choose BUY or SELL.")
        core.date_ok(str(raw.get("Date") or ""))
        g, p, f = num(raw.get("Grams")), num(raw.get("Price")), num(raw.get("Fees"))
        karat = int(num(raw.get("Karat")) or 0)
        if karat not in core.KARATS:
            raise ValueError("Choose the karat: 24, 21 or 18.")
        if g <= 0 or p <= 0:
            raise ValueError("Grams and price per gram must be positive.")
        if f < 0:
            raise ValueError("Fees cannot be negative.")
        inv = g * p - f if typ == "SELL" else g * p + f
        data = {"Date": str(raw["Date"]).strip(), "Type": typ, "Karat": karat, "Grams": g, "Price": p, "Fees": f,
                "Invoice Total": inv, "Notes": str(raw.get("Notes") or "")}
        store.check_gold(ordinal, data)
        return canon(table, data)
    return canon(table, _check_simple(table, raw))


def put_row(ds, table, raw, rid=None, preset=None, now=None):
    """Add (rid=None) or edit one row. Validates first; raises ValueError and changes nothing if invalid."""
    now = now or now_ms()
    store = MemStore(ds)
    f = validate(table, raw, store, rid, preset)
    if rid:
        rec = ds["tables"][table][rid]
        rec["f"], rec["ts"], rec["d"] = f, now, 0
    else:
        rid = new_id()
        ds["tables"][table][rid] = {"f": f, "ts": now, "o": float(now), "d": 0}
    return rid


def delete_row(ds, table, rid, now=None):
    store = MemStore(ds)
    ordinal = store.ordinal(table, rid)
    if ordinal is None:
        raise ValueError("That entry no longer exists.")
    if table == "Gold":
        core.simulate_gold(store._gold_rows, delete_row=ordinal, default_karat=store.default_karat)
    elif table in ("Transactions", "CashBox"):
        core.simulate(store.rows_for(table), delete_row=ordinal, sheet=table)
    ds["tables"][table][rid]["d"] = 1
    ds["tables"][table][rid]["ts"] = now or now_ms()


def set_prices(ds, updates, now=None, today=None):
    now = now or now_ms()
    today = today or datetime.now().strftime(DATE_FMT)
    if not updates:
        raise ValueError("Nothing to update.")
    for sym, f in updates.items():
        sym = str(sym).strip().upper()
        if not sym:
            continue
        cur = dict((ds["prices"].get(sym) or {}).get("f") or canon_price({}))
        if f.get("price") not in (None, ""):
            p = num_or_none(f["price"])
            if p is None or p <= 0:
                raise ValueError(f"{sym}: price must be a positive number.")
            cur["price"], cur["updated"] = p, today
        for k in ("target", "stop"):
            if k in f:
                cur[k] = num_or_none(f[k])
        if "watch" in f:
            cur["watch"] = bool(f["watch"])
        if "notes" in f:
            cur["notes"] = str(f["notes"] or "")
        ds["prices"][sym] = {"f": canon_price(cur), "ts": now, "d": 0}


def set_setting(ds, key, value, now=None):
    if key not in SYNC_SETTINGS:
        raise ValueError(f"Unknown setting {key}")
    ds["settings"][key] = {"v": value, "ts": now or now_ms()}


def set_gold_prices(ds, prices, now=None, today=None):
    s = settings_of(ds)
    core.set_gold_prices(s, {int(k): num(v) for k, v in prices.items()}, today or datetime.now().strftime(DATE_FMT))
    set_setting(ds, "gold_prices", s["gold_prices"], now)
    set_setting(ds, "gold_price_updated", s["gold_price_updated"], now)


def set_catalog(ds, sym, name, typ="stock", now=None):
    sym, name = str(sym or "").strip().upper(), str(name or "").strip()
    if not sym or not name:
        raise ValueError("Enter the symbol and its full name.")
    s = settings_of(ds)
    core.catalog_set(s, sym, name, typ)
    set_setting(ds, "catalog", s["catalog"], now)


def apply_op(ds, op, now=None):
    """op = {"kind": "row"|"delete"|"prices"|"gold_prices"|"setting", ...}. Mutates ds. Raises ValueError."""
    kind = op.get("kind")
    if kind == "row":
        return put_row(ds, op["table"], op.get("data") or {}, op.get("id"), op.get("preset"), now)
    if kind == "delete":
        return delete_row(ds, op["table"], op["id"], now)
    if kind == "prices":
        return set_prices(ds, op.get("updates") or {}, now, op.get("today"))
    if kind == "gold_prices":
        return set_gold_prices(ds, op.get("prices") or {}, now, op.get("today"))
    if kind == "setting":
        return set_setting(ds, op["key"], op["value"], now)
    if kind == "catalog":
        return set_catalog(ds, op.get("symbol"), op.get("name"), op.get("type", "stock"), now)
    raise ValueError(f"Unknown action '{kind}'.")


class Session:
    """What the iPad page talks to: one dataset in memory + a few calls that return JSON text."""

    def __init__(self, text=None):
        self.ds = normalise(json.loads(text)) if text else empty_dataset()

    def dump(self):
        return json.dumps(self.ds, ensure_ascii=False)

    def state(self, limit=300):
        return json.dumps(build_state(MemStore(self.ds), limit), default=str, ensure_ascii=False)

    def apply(self, op_text, now=None):
        op = json.loads(op_text)
        try:
            trial = copy.deepcopy(self.ds)
            rid = apply_op(trial, op, now)
        except ValueError as e:
            return json.dumps({"ok": False, "error": str(e)})
        self.ds = trial
        return json.dumps({"ok": True, "id": rid})

    def merge_remote(self, text):
        """Combine with the sync file. Returns {"changed_local": bool, "changed_remote": bool}."""
        remote = normalise(json.loads(text)) if text else empty_dataset()
        merged = merge(self.ds, remote)
        out = {"changed_local": not same(merged, self.ds), "changed_remote": not same(merged, remote)}
        self.ds = merged
        return json.dumps(out)
