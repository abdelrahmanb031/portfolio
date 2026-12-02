"""
mobile_server.py - phone / iPad version of Stock Portfolio Tracker PRO.

Run it on the computer that has portfolio.xlsx (same folder as tracker_core.py):

    py mobile_server.py                 (first run asks you to choose a PIN)
    py mobile_server.py --set-pin       (change the PIN later)
    py mobile_server.py --port 8765 --cert cert.pem --key key.pem     (optional HTTPS)

Then open the address it prints in Safari on the iPad -> Share -> "Add to Home Screen".

The server uses the SAME Excel file and the SAME calculation code as the desktop app, so numbers always
match. The phone page keeps a copy of your data and a queue of new entries: with no internet you can
still look at your numbers and add entries; they are sent when the phone is online again.
Standard library only (no extra installs).
"""
import argparse
import getpass
import hashlib
import hmac
import json
import mimetypes
import os
import secrets
import socket
import ssl
import sys
import threading
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import tracker_core as core
from tracker_core import num, DATE_FMT

WEB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")
TOKEN_DAYS = 90
MAX_BODY = 1_000_000

LOCK = threading.RLock()          # one change at a time, always against the file on disk
_fail = {}                        # ip -> (count, locked_until)


def conf_path():
    return os.path.join(core.APP_DIR, "mobile.json")


def done_path():
    return os.path.join(core.APP_DIR, "mobile_done.json")


def _read_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def _write_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    os.replace(tmp, path)


# ═══════════════════════════ PIN + tokens ═══════════════════════════════
def hash_pin(pin, salt):
    return hashlib.pbkdf2_hmac("sha256", pin.encode("utf-8"), bytes.fromhex(salt), 200_000).hex()


def set_pin(pin):
    if len(pin) < 4:
        raise ValueError("The PIN / password needs at least 4 characters.")
    conf = _read_json(conf_path(), {})
    salt = secrets.token_hex(16)
    conf.update(salt=salt, pin_hash=hash_pin(pin, salt), tokens={})       # a new PIN logs every device out
    _write_json(conf_path(), conf)


def check_pin(pin):
    conf = _read_json(conf_path(), {})
    if not conf.get("pin_hash"):
        return False
    return hmac.compare_digest(hash_pin(pin, conf["salt"]), conf["pin_hash"])


def _tok_hash(token):
    return hashlib.sha256(token.encode()).hexdigest()


def new_token():
    token = secrets.token_urlsafe(32)
    conf = _read_json(conf_path(), {})
    toks = {h: exp for h, exp in conf.get("tokens", {}).items() if exp > time.time()}
    toks[_tok_hash(token)] = time.time() + TOKEN_DAYS * 86400
    conf["tokens"] = toks
    _write_json(conf_path(), conf)
    return token


def token_ok(token):
    if not token:
        return False
    conf = _read_json(conf_path(), {})
    exp = conf.get("tokens", {}).get(_tok_hash(token), 0)
    return exp > time.time()


# ═══════════════════════════ state for the phone ════════════════════════
from engine import build_state, _clean               # same code the iPad app uses


def get_store():
    """A fresh Store every time: the Excel file is the single source of truth (desktop app may edit it too)."""
    return core.Store()


# ═══════════════════════════ operations (writes) ════════════════════════
def _s(v):
    return "" if v is None else str(v)


def op_tx(store, d):
    sheet = d.get("sheet", "Transactions")
    if sheet not in ("Transactions", "CashBox"):
        raise ValueError("Unknown sheet.")
    v = {k: _s(d.get(k)) for k in ("Date", "Stock", "Type", "Quantity", "Price", "Fees", "Invoice Total",
                                   "Action Ratio", "Notes")}
    typ = v["Type"].upper()
    if not v["Fees"].strip() and d.get("preset"):
        preset = next((p for p in store.settings.get("fee_presets", []) if p["name"] == d["preset"]), None)
        fee = core.calc_fee(preset, typ, num(v["Quantity"]), num(v["Price"]))
        if fee is not None:
            v["Fees"] = str(fee)
    data = core.validate_tx(v)
    store.check_tx(sheet, None, data)                      # reject BEFORE touching Excel
    store.write_tx(sheet, None, data)


def op_gold(store, d):
    typ = _s(d.get("Type")).upper()
    if typ not in core.GOLD_TYPES:
        raise ValueError("Choose BUY or SELL.")
    core.date_ok(_s(d.get("Date")))
    g, p, f = num(d.get("Grams")), num(d.get("Price")), num(d.get("Fees"))
    karat = int(num(d.get("Karat")) or 0)
    if karat not in core.KARATS:
        raise ValueError("Choose the karat: 24, 21 or 18.")
    if g <= 0 or p <= 0:
        raise ValueError("Grams and price per gram must be positive.")
    if f < 0:
        raise ValueError("Fees cannot be negative.")
    inv = g * p - f if typ == "SELL" else g * p + f
    data = {"Date": _s(d["Date"]).strip(), "Type": typ, "Karat": karat, "Grams": g, "Price": p, "Fees": f,
            "Invoice Total": inv, "Notes": _s(d.get("Notes"))}
    store.check_gold(None, data)
    store.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, data)


def _simple_amount(d, allow_zero=False):
    core.date_ok(_s(d.get("Date")))
    typ = _s(d.get("Type")).upper()
    if typ not in ("DEPOSIT", "WITHDRAW"):
        raise ValueError("Type must be DEPOSIT or WITHDRAW.")
    amount = num(d.get("Amount"))
    if amount < 0 or (amount == 0 and not allow_zero):
        raise ValueError("Amount must be positive.")
    return typ, amount


def op_cashflow(store, d):
    typ, amount = _simple_amount(d, allow_zero=True)
    flow = _s(d.get("Flow Type")) or "NORMAL"
    if flow not in core.FLOW_TYPES:
        flow = "NORMAL"
    store.write_simple("CashFlows", core.CF_HEADERS, None,
                       {"Date": _s(d["Date"]).strip(), "Type": typ, "Amount": amount, "Flow Type": flow,
                        "Notes": _s(d.get("Notes"))})


def op_clouds(store, d):
    typ, amount = _simple_amount(d)
    store.write_simple("Clouds", core.CLOUDS_HEADERS, None,
                       {"Date": _s(d["Date"]).strip(), "Type": typ, "Amount": amount, "Notes": _s(d.get("Notes"))})


def op_prices(store, d):
    upd = {}
    for sym, f in (d.get("updates") or {}).items():
        sym = str(sym).strip().upper()
        if not sym:
            continue
        item = {}
        if f.get("price") not in (None, ""):
            p = core.num_or_none(f["price"])
            if p is None or p <= 0:
                raise ValueError(f"{sym}: price must be a positive number.")
            item["price"] = p
        for k in ("target", "stop"):
            if k in f:
                item[k] = core.num_or_none(f[k]) if f[k] not in (None, "") else None
        if "watch" in f:
            item["watch"] = bool(f["watch"])
        if "notes" in f:
            item["notes"] = _s(f["notes"])
        upd[sym] = item
    if not upd:
        raise ValueError("Nothing to update.")
    store.set_prices(upd)


def op_gold_prices(store, d):
    st = store.settings
    core.set_gold_prices(st, {k: num(d.get(str(k))) for k in core.KARATS}, datetime.now().strftime(DATE_FMT))
    store.save_settings()


def op_delete(store, d):
    sheet = d.get("sheet")
    if sheet not in ("Transactions", "CashBox", "CashFlows", "Clouds", core.GOLD_FILE_SHEET):
        raise ValueError("Unknown sheet.")
    row = int(d.get("row") or 0)
    rows = store.rows_for(sheet) if sheet in ("Transactions", "CashBox", core.GOLD_FILE_SHEET) else \
        (store.cf if sheet == "CashFlows" else store.cl)
    cur = next((r for r in rows if r.get("_row") == row), None)
    sig = d.get("sig") or {}
    # the row must still be the one the person saw (row numbers move when the file is re-sorted)
    if cur is None or any(str(_clean(cur.get(k)) or "") != str(sig.get(k) or "") for k in
                          ("Date", "Type") if k in sig):
        raise ValueError("That entry changed or was already deleted. Refresh and try again.")
    if sheet in ("Transactions", "CashBox", core.GOLD_FILE_SHEET):
        store.check_delete(sheet, row)
    store.delete_row(sheet, row)


def op_fetch(store, d):
    """Fetch online prices with the source chosen in Settings (same logic as the desktop button)."""
    st = store.settings
    want = d.get("what") or [k for k in ("stocks", "cashbox", "gold") if st.get(f"fetch_{k}", True)]
    syms = set()
    if "stocks" in want:
        syms |= {h["Stock"] for h in core.holdings(store.state, "Stocks", store.prices) if h["Open"]}
        syms |= {k for k, v in store.prices.items() if v.get("watch")}
    if "cashbox" in want:
        syms |= {h["Stock"] for h in core.cashbox_holdings(store) if h["Open"]}
    notes = []
    if syms:
        got, problems = core.fetch_prices(sorted(syms), st)
        notes += problems[:10]
        if got:
            store.set_prices({k: {"price": v} for k, v in got.items()})
    if "gold" in want:
        try:
            prices, _n = core.fetch_gold_all(st)
            core.set_gold_prices(st, prices, datetime.now().strftime(DATE_FMT))
            store.save_settings()
        except Exception as e:
            notes.append("Gold: " + str(e))
    return notes


OPS = {"tx": op_tx, "gold": op_gold, "cashflow": op_cashflow, "clouds": op_clouds, "prices": op_prices,
       "gold_prices": op_gold_prices, "delete": op_delete}


def apply_op(op):
    """Run ONE queued operation. Returns {"cid", "ok", "error"}. Safe to replay (same cid = done once)."""
    cid = str(op.get("cid") or "")
    kind = op.get("kind")
    with LOCK:
        done = _read_json(done_path(), {})
        if cid and cid in done:
            return {"cid": cid, "ok": True, "dup": True}
        fn = OPS.get(kind)
        if fn is None:
            return {"cid": cid, "ok": False, "error": f"Unknown action '{kind}'."}
        try:
            store = get_store()
            if store.error:
                raise RuntimeError(store.error)
            fn(store, op.get("data") or {})
        except PermissionError:
            return {"cid": cid, "ok": False, "retry": True,
                    "error": "portfolio.xlsx is open in Excel on the computer. Close it and sync again."}
        except Exception as e:
            return {"cid": cid, "ok": False, "error": str(e)}
        if cid:
            done[cid] = int(time.time())
            if len(done) > 5000:                                   # keep the file small
                for k in sorted(done, key=done.get)[:1000]:
                    done.pop(k, None)
            _write_json(done_path(), done)
        return {"cid": cid, "ok": True}


def current_state():
    with LOCK:
        return build_state(get_store())


# ═══════════════════════════ HTTP ═══════════════════════════════════════
class Handler(BaseHTTPRequestHandler):
    server_version = "PortfolioMobile"
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    # helpers
    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if not isinstance(body, (bytes, bytearray)):
            body = json.dumps(body, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json_body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_BODY:
            raise ValueError("Request too large.")
        raw = self.rfile.read(n) if n else b"{}"
        return json.loads(raw.decode("utf-8") or "{}")

    def _authed(self):
        return token_ok(self.headers.get("X-Token", ""))

    # routes
    def do_GET(self):
        path = self.path.split("?", 1)[0]
        if path == "/api/state":
            if not self._authed():
                return self._send(401, {"error": "login"})
            try:
                return self._send(200, current_state(), extra={"Cache-Control": "no-store"})
            except Exception as e:
                return self._send(500, {"error": str(e)})
        if path == "/api/ping":
            return self._send(200, {"ok": True}, extra={"Cache-Control": "no-store"})
        return self._static(path)

    def _static(self, path):
        if path in ("/", ""):
            path = "/index.html"
        rel = os.path.normpath(path.lstrip("/"))
        full = os.path.normpath(os.path.join(WEB_DIR, rel))
        if not full.startswith(WEB_DIR + os.sep) or not os.path.isfile(full):
            return self._send(404, {"error": "not found"})
        ctype = mimetypes.guess_type(full)[0] or "application/octet-stream"
        if full.endswith(".webmanifest"):
            ctype = "application/manifest+json"
        with open(full, "rb") as f:
            data = f.read()
        cache = "no-cache" if full.endswith((".html", ".js", ".webmanifest", ".json")) else "max-age=86400"
        self._send(200, data, ctype + ("; charset=utf-8" if ctype.startswith("text/") or "javascript" in ctype else ""),
                   {"Cache-Control": cache})

    def do_POST(self):
        path = self.path.split("?", 1)[0]
        try:
            body = self._json_body()
        except Exception:
            return self._send(400, {"error": "Bad request."})
        if path == "/api/login":
            return self._login(body)
        if not self._authed():
            return self._send(401, {"error": "login"})
        try:
            if path == "/api/sync":                       # replay queued operations in order
                ops = body.get("ops") or []
                if not isinstance(ops, list) or len(ops) > 200:
                    return self._send(400, {"error": "Bad request."})
                results = [apply_op(o) for o in ops]
                return self._send(200, {"results": results, "state": current_state()})
            if path == "/api/fetch":
                with LOCK:
                    notes = op_fetch(get_store(), body)
                return self._send(200, {"ok": True, "notes": notes, "state": current_state()})
        except PermissionError:
            return self._send(200, {"ok": False, "error": "portfolio.xlsx is open in Excel on the computer."})
        except Exception as e:
            return self._send(200, {"ok": False, "error": str(e)})
        return self._send(404, {"error": "not found"})

    def _login(self, body):
        ip = self.client_address[0]
        count, until = _fail.get(ip, (0, 0))
        if until > time.time():
            return self._send(429, {"error": f"Too many tries. Wait {int(until - time.time())} seconds."})
        if check_pin(str(body.get("pin", ""))):
            _fail.pop(ip, None)
            return self._send(200, {"token": new_token()})
        count += 1
        _fail[ip] = (count, time.time() + 60 if count >= 5 else 0)
        time.sleep(0.6)
        self._send(401, {"error": "Wrong PIN."})


def lan_ips():
    ips = set()
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))
        ips.add(s.getsockname()[0])
        s.close()
    except Exception:
        pass
    try:
        ips.update(i[4][0] for i in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET))
    except Exception:
        pass
    return sorted(i for i in ips if not i.startswith("127."))


def make_server(host="0.0.0.0", port=8765, cert=None, key=None):
    httpd = ThreadingHTTPServer((host, port), Handler)
    if cert and key:
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        ctx.load_cert_chain(cert, key)
        httpd.socket = ctx.wrap_socket(httpd.socket, server_side=True)
    return httpd


def main():
    ap = argparse.ArgumentParser(description="Phone / iPad access to your portfolio")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--host", default="0.0.0.0")
    ap.add_argument("--set-pin", action="store_true", help="choose or change the PIN")
    ap.add_argument("--cert")
    ap.add_argument("--key")
    a = ap.parse_args()
    core.ensure_file()
    conf = _read_json(conf_path(), {})
    if a.set_pin or not conf.get("pin_hash"):
        print("Choose a PIN / password for the phone (4+ characters). Anyone who knows it and can reach this "
              "computer can see your portfolio, so don't use an easy one.")
        while True:
            p1 = getpass.getpass("PIN: ")
            p2 = getpass.getpass("Repeat PIN: ")
            if p1 != p2:
                print("They do not match, try again.")
                continue
            try:
                set_pin(p1)
                break
            except ValueError as e:
                print(e)
        print("PIN saved.\n")
        if a.set_pin:
            return
    scheme = "https" if a.cert and a.key else "http"
    httpd = make_server(a.host, a.port, a.cert, a.key)
    print("Portfolio mobile server is running.  Press Ctrl+C to stop.\n")
    for ip in lan_ips():
        print(f"  On your Wi-Fi, open in Safari:   {scheme}://{ip}:{a.port}")
    print(f"  On this computer:                {scheme}://localhost:{a.port}")
    if scheme == "http":
        print("\n  Tip: offline use needs HTTPS. See README_MOBILE.txt (Tailscale = free and easy).")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
