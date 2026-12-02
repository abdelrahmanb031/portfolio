"""
syncer.py - keeps portfolio.xlsx (laptop) and the iPad app in step through ONE small file in a cloud folder
(Dropbox). No server, no Excel macros:

   laptop app  <->  portfolio_sync.json (in your Dropbox app folder)  <->  iPad app

How it stays safe
  * Every Excel row gets a hidden "SyncID" column so the same entry is recognised on both devices.
  * Entries are COMBINED, never overwritten: each entry/price/setting keeps its last-change time and the newest
    change wins; a deleted entry stays deleted. Entries added on both sides are all kept.
  * Before the Excel file is changed, a backup copy is made. If the combined data would be invalid (for example
    a SELL larger than the shares held), NOTHING is changed and the problem is shown.
  * sync_state.json (next to the Excel file) remembers what was synced last, to notice edits/deletes on the laptop.
Same calculation code as the iPad app (engine.py).
"""
import glob
import json
import os
import shutil
from datetime import datetime

import engine
import tracker_core as core
from tracker_core import num

SYNC_NAME = "portfolio_sync.json"
SHEET_OF = {"Transactions": "Transactions", "CashBox": "CashBox", "CashFlows": "CashFlows", "Clouds": "Clouds",
            "Gold": core.GOLD_FILE_SHEET}
HEADERS_OF = {"Transactions": core.TX_HEADERS, "CashBox": core.TX_HEADERS, "CashFlows": core.CF_HEADERS,
              "Clouds": core.CLOUDS_HEADERS, "Gold": core.GOLD_HEADERS}
NEEDS = {"Transactions": ("Stock",), "CashBox": ("Stock",), "CashFlows": ("Date",), "Clouds": ("Date",), "Gold": ("Date",)}


class SyncError(Exception):
    pass


def state_path():
    return os.path.join(core.APP_DIR, "sync_state.json")


def _load_state():
    try:
        with open(state_path(), "r", encoding="utf-8") as f:
            st = json.load(f)
        st.setdefault("rows", {})
        st.setdefault("prices", {})
        st.setdefault("settings", {})
        return st
    except Exception:
        return {"rows": {}, "prices": {}, "settings": {}, "fresh": True}


def _save_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    os.replace(tmp, path)


def find_dropbox_folders():
    """Best guesses for the app folder inside Dropbox (…/Dropbox/Apps/<name>), to pre-fill Settings."""
    roots = []
    for env in ("APPDATA", "LOCALAPPDATA"):
        p = os.path.join(os.environ.get(env, ""), "Dropbox", "info.json")
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    info = json.load(f)
                roots += [v.get("path") for v in info.values() if isinstance(v, dict) and v.get("path")]
            except Exception:
                pass
    roots.append(os.path.join(os.path.expanduser("~"), "Dropbox"))
    out = []
    for r in roots:
        apps = os.path.join(r, "Apps")
        if os.path.isdir(apps):
            out += [os.path.join(apps, d) for d in sorted(os.listdir(apps)) if os.path.isdir(os.path.join(apps, d))]
    return out


# ═══════════════════════════ laptop -> dataset ══════════════════════════
def local_dataset(wb, settings, st, now):
    """Read Excel + settings into a dataset. Rows without a SyncID get one (written into `wb`, caller saves)."""
    ds = engine.empty_dataset()
    new_state = {"rows": {}, "prices": {}, "settings": {}}
    first_ever = bool(st.get("fresh"))
    for table, sheet in SHEET_OF.items():
        ws = wb[sheet]
        h = core.ensure_headers(ws, HEADERS_OF[table] + ["SyncID"])
        rows = core.ws_rows(ws, NEEDS[table])
        old = st["rows"].get(table, {})
        seen = set()
        new_idx = 0
        for r in rows:
            rid = str(r.get("SyncID") or "").strip()
            fresh = not rid
            if fresh:
                rid = engine.new_id()
                ws.cell(r["_row"], h["SyncID"]).value = rid
            seen.add(rid)
            f = engine.canon(table, r)
            hsh = engine.digest(f)
            prev = old.get(rid)
            if prev and not prev.get("d"):
                ts, o = (prev["ts"] if prev["h"] == hsh else now), prev["o"]
            elif fresh and first_ever:
                ts, o = now, float(r["_row"])                      # existing rows keep their Excel order
            elif fresh:
                new_idx += 1
                ts, o = now, float(now) + new_idx * 0.001          # added on the laptop since the last sync
            else:
                ts, o = 0, float(r["_row"])                        # known id but no memory of it: remote wins
            ds["tables"][table][rid] = {"f": f, "ts": ts, "o": o, "d": 0}
            new_state["rows"].setdefault(table, {})[rid] = {"h": hsh, "ts": ts, "o": o, "d": 0}
        for rid, prev in old.items():                              # known before, gone now = deleted on the laptop
            if rid in seen:
                continue
            ts = prev["ts"] if prev.get("d") else now
            ds["tables"][table][rid] = {"f": engine.canon(table, {}), "ts": ts, "o": prev["o"], "d": 1}
            new_state["rows"].setdefault(table, {})[rid] = {"h": "", "ts": ts, "o": prev["o"], "d": 1}
    # prices
    cur = core.read_prices(wb)
    for sym, p in cur.items():
        f = engine.canon_price(p)
        hsh = engine.digest(f)
        prev = st["prices"].get(sym)
        ts = prev["ts"] if (prev and not prev.get("d") and prev["h"] == hsh) else now
        ds["prices"][sym] = {"f": f, "ts": ts, "d": 0}
        new_state["prices"][sym] = {"h": hsh, "ts": ts, "d": 0}
    for sym, prev in st["prices"].items():
        if sym not in cur:
            ts = prev["ts"] if prev.get("d") else now
            ds["prices"][sym] = {"f": engine.canon_price({}), "ts": ts, "d": 1}
            new_state["prices"][sym] = {"h": "", "ts": ts, "d": 1}
    # settings
    for k in engine.SYNC_SETTINGS:
        if k not in settings:
            continue
        v = settings[k]
        hsh = engine.digest(v)
        prev = st["settings"].get(k)
        ts = (prev["ts"] if prev["h"] == hsh else now) if prev else (1 if first_ever else now)
        ds["settings"][k] = {"v": v, "ts": ts}
        new_state["settings"][k] = {"h": hsh, "ts": ts}
    return ds, new_state


# ═══════════════════════════ dataset -> Excel ═══════════════════════════
def _cell_value(v):
    return None if v in ("", None) else v


def _apply_table(wb, table, merged):
    ws = wb[SHEET_OF[table]]
    h = core.ensure_headers(ws, HEADERS_OF[table] + ["SyncID"])
    desired = engine.live_rows(merged, table)
    want = {rid: rec for rid, rec in desired}
    cur = {}
    for r in range(2, ws.max_row + 1):
        rid = str(ws.cell(r, h["SyncID"]).value or "").strip()
        if rid:
            cur[rid] = r
    # 1) delete rows that no longer exist (bottom first so row numbers stay valid)
    gone = [r for rid, r in cur.items() if rid not in want]
    for r in sorted(gone, reverse=True):
        ws.delete_rows(r, 1)
    # 2) read what is left, update changed rows, append new ones
    cur = {}
    for r in range(2, ws.max_row + 1):
        rid = str(ws.cell(r, h["SyncID"]).value or "").strip()
        if rid:
            cur[rid] = r
    rows_now = {r["SyncID"]: r for r in core.ws_rows(ws, NEEDS[table]) if r.get("SyncID")}
    changed = bool(gone)

    def write(r, rid, f):
        for name, value in f.items():
            c = core.col(h, *core.ALIASES.get(name, (name,)))
            if c:
                ws.cell(r, c).value = _cell_value(value)
        ws.cell(r, h["SyncID"]).value = rid

    for rid, rec in desired:
        if rid in cur:
            if engine.digest(engine.canon(table, rows_now.get(rid, {}))) != engine.digest(rec["f"]):
                write(cur[rid], rid, rec["f"])
                changed = True
        else:
            r = ws.max_row + 1
            write(r, rid, rec["f"])
            cur[rid] = r
            changed = True
    # 3) same-day order = the shared order, so both sides calculate the same
    order = [rid for rid, _rec in desired]
    now_order = [rid for rid, _r in sorted(cur.items(), key=lambda x: x[1])]
    if now_order != order:
        _reorder(ws, h, order)
        changed = True
    return changed


def _reorder(ws, h, order):
    max_col = ws.max_column
    sid = h["SyncID"]
    rows = {}
    for r in range(2, ws.max_row + 1):
        rid = str(ws.cell(r, sid).value or "").strip()
        if rid:
            rows[rid] = [ws.cell(r, c).value for c in range(1, max_col + 1)]
    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)
    for rid in order:
        if rid in rows:
            ws.append(rows[rid])


def _apply_prices(wb, merged):
    ws = wb["Prices"]
    h = core.ensure_headers(ws, core.PRICES_HEADERS)
    existing = {}
    for r in range(2, ws.max_row + 1):
        s = str(ws.cell(r, h["Stock"]).value or "").strip().upper()
        if s:
            existing[s] = r
    changed = False
    for sym in sorted(existing, key=lambda s: -existing[s]):            # delete tombstoned (bottom first)
        rec = merged["prices"].get(sym)
        if rec and rec.get("d"):
            ws.delete_rows(existing[sym], 1)
            changed = True
    existing = {}
    for r in range(2, ws.max_row + 1):
        s = str(ws.cell(r, h["Stock"]).value or "").strip().upper()
        if s:
            existing[s] = r
    for sym, rec in sorted(merged["prices"].items()):
        if rec.get("d"):
            continue
        f = rec["f"]
        r = existing.get(sym)
        if r is None:
            r = ws.max_row + 1
            ws.cell(r, h["Stock"]).value = sym
            changed = True
        want = {"Last Price": f["price"], "Updated": f["updated"] or None, "Target": f["target"], "Stop Loss": f["stop"],
                "Watch": "YES" if f["watch"] else None, "Notes": f["notes"] or None}
        for name, value in want.items():
            if ws.cell(r, h[name]).value != value:
                ws.cell(r, h[name]).value = value
                changed = True
    return changed


def _apply_settings(merged, settings):
    changed = False
    for k in engine.SYNC_SETTINGS:
        rec = merged["settings"].get(k)
        if rec is not None and rec.get("v") is not None and settings.get(k) != rec["v"]:
            settings[k] = rec["v"]
            changed = True
    if changed:
        core.sync_gold_price(settings)
    return changed


# ═══════════════════════════ the sync ═══════════════════════════════════
def _read_remote(path):
    """The sync file plus any Dropbox 'conflicted copy' siblings, combined. Returns (dataset, [extra files])."""
    ds, extras = engine.empty_dataset(), []
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                ds = engine.normalise(json.load(f))
        except Exception as e:
            raise SyncError(f"The sync file could not be read (it may still be downloading from Dropbox): {e}")
    base, ext = os.path.splitext(path)
    for p in glob.glob(glob.escape(base) + " (*conflicted*)" + ext):
        try:
            with open(p, "r", encoding="utf-8") as f:
                ds = engine.merge(ds, json.load(f))
            extras.append(p)
        except Exception:
            pass
    return ds, extras


def _new_state(merged, st):
    out = {"rows": {}, "prices": {}, "settings": {}, "last": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    for t in engine.FIELDS:
        for rid, rec in merged["tables"][t].items():
            out["rows"].setdefault(t, {})[rid] = {"h": "" if rec.get("d") else engine.digest(rec["f"]),
                                                  "ts": rec["ts"], "o": rec["o"], "d": rec.get("d", 0)}
    for sym, rec in merged["prices"].items():
        out["prices"][sym] = {"h": "" if rec.get("d") else engine.digest(rec["f"]), "ts": rec["ts"], "d": rec.get("d", 0)}
    for k, rec in merged["settings"].items():
        out["settings"][k] = {"h": engine.digest(rec["v"]), "ts": rec["ts"]}
    return out


def sync(path, before_write=None):
    """
    Combine the Excel file with the sync file at `path`. Returns a summary dict.
    Raises SyncError (nothing changed) when something is wrong, PermissionError if Excel has the file open.
    """
    if not path:
        raise SyncError("Choose the sync file first (Settings > iPad sync).")
    folder = os.path.dirname(os.path.abspath(path))
    if not os.path.isdir(folder):
        raise SyncError(f"The folder does not exist:\n{folder}")
    now = engine.now_ms()
    remote, extras = _read_remote(path)
    st = _load_state()
    wb = core.open_wb()
    core.prepare_workbook(wb)
    settings = core.load_settings()
    local, _ls = local_dataset(wb, settings, st, now)
    merged = engine.merge(local, remote)

    pulled = sum(1 for t in engine.FIELDS for rid, rec in merged["tables"][t].items()
                 if json.dumps(rec, sort_keys=True) != json.dumps(local["tables"][t].get(rid), sort_keys=True))
    pulled += sum(1 for s, rec in merged["prices"].items() if rec != local["prices"].get(s))
    pushed = sum(1 for t in engine.FIELDS for rid, rec in merged["tables"][t].items()
                 if json.dumps(rec, sort_keys=True) != json.dumps(remote["tables"][t].get(rid), sort_keys=True))
    pushed += sum(1 for s, rec in merged["prices"].items() if rec != remote["prices"].get(s))

    excel_changed = False
    for table in engine.FIELDS:
        excel_changed |= _apply_table(wb, table, merged)
    excel_changed |= _apply_prices(wb, merged)
    settings_changed = _apply_settings(merged, settings)
    try:
        core.recalc_workbook(wb)                      # validates everything BEFORE anything is saved
    except ValueError as e:
        raise SyncError("Sync stopped - the combined data is not valid, so nothing was changed.\n\n"
                        f"{e}\n\nFix the entry on the device that has it, then sync again.")
    if excel_changed and os.path.exists(core.EXCEL_FILE):
        if before_write:
            before_write()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        shutil.copy2(core.EXCEL_FILE, os.path.join(core.APP_DIR, f"portfolio_BACKUP_presync_{stamp}.xlsx"))
    core.save_wb(wb)                                  # also stores the new SyncID cells
    if settings_changed:
        core.save_settings(settings)
    if not engine.same(merged, remote) or extras:
        _save_json(path, merged)
        for p in extras:
            try:
                os.remove(p)
            except OSError:
                pass
    _save_json(state_path(), _new_state(merged, st))
    return {"pulled": pulled, "pushed": pushed, "excel_changed": excel_changed or settings_changed,
            "message": (f"Synced: {pulled} change(s) received, {pushed} sent." if (pulled or pushed)
                        else "Already in sync.")}
