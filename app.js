"use strict";
/* Portfolio PRO - iPad app. Runs the same Python calculation code as the laptop (via Pyodide),
   keeps the data on this device, and syncs with the laptop through one Dropbox file. */
const $ = (s, e = document) => e.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const LS = {
  get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
  raw(k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } },
  setRaw(k, v) { try { localStorage.setItem(k, v); return true; } catch (e) { return false; } },
  del(k) { try { localStorage.removeItem(k); } catch (e) {} }
};
const SYNC_PATH = "/portfolio_sync.json";
let pyodide = null, G = {};            // G = python glue functions
let S = null, ROWS = {};
let hide = LS.get("hide", false), page = "home", addTab = LS.get("addTab", "tx"), moreTab = "gold", histTab = "stocks";
let online = navigator.onLine, opSeq = 0, pending = LS.get("pending", 0);
let dbx = LS.get("dbx", {});           // {key, refresh, access, exp}
const sy = {busy: false, last: LS.get("lastSync", null), err: ""};
let syncTimer = null, authInfo = null;

const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
const N = v => (v === null || v === undefined || v === "" || isNaN(+v)) ? null : +v;
const cur = () => (S && S.currency) || "EGP";
const fm = (v, d = 2) => N(v) === null ? "—" : hide ? "••••" : (+v).toLocaleString(undefined, {minimumFractionDigits: 0, maximumFractionDigits: d});
const fq = v => N(v) === null ? "—" : (+v).toLocaleString(undefined, {maximumFractionDigits: 4});
const fp = v => N(v) === null ? "—" : hide ? "••" : ((+v) * 100).toFixed(2) + "%";
const cl = v => N(v) === null || +v === 0 ? "" : (+v > 0 ? "pos" : "neg");
const hhmm = ts => new Date(ts).toLocaleString(undefined, {hour: "2-digit", minute: "2-digit", day: "numeric", month: "short"});

// ───────────────── python engine ─────────────────
const GLUE = `
import sys
sys.path.insert(0, "/home/pyodide")
import engine
_sess = engine.Session(None)
def _load(t):
    global _sess
    _sess = engine.Session(t or None)
    return "1"
def _dump(): return _sess.dump()
def _state(): return _sess.state(300)
def _apply(t): return _sess.apply(t)
def _merge(t): return _sess.merge_remote(t)
`;
async function boot() {
  const msg = t => { const e = $("#splashmsg"); if (e) e.textContent = t; };
  msg("Loading the calculation engine… (first time only, about 15 MB)");
  pyodide = await loadPyodide({indexURL: "pyodide/"});
  msg("Loading your calculation code…");
  for (const f of ["tracker_core.py", "engine.py"]) {
    const r = await fetch("py/" + f);
    if (!r.ok) throw new Error("Cannot load " + f);
    pyodide.FS.writeFile("/home/pyodide/" + f, await r.text());
  }
  pyodide.runPython(GLUE);
  for (const n of ["load", "dump", "state", "apply", "merge"]) G[n] = pyodide.globals.get("_" + n);
  const saved = LS.raw("ds");
  if (saved) {
    try { G.load(saved); }
    catch (e) { LS.setRaw("ds_damaged_" + Date.now(), saved); toast("Saved data was damaged - a copy was kept; starting empty", true); }
  }
  refreshState();
  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) {}
}
function refreshState() {
  S = JSON.parse(G.state());
  ROWS = {};
  const add = (table, rows) => (rows || []).forEach(r => { if (r._id) ROWS[r._id] = {table, row: r}; });
  add("Transactions", S.recent.Transactions); add("CashBox", S.recent.CashBox); add("CashFlows", S.recent.CashFlows);
  add("Clouds", S.recent.Clouds); add("Gold", S.gold.rows);
}
function persist() {
  if (!LS.setRaw("ds", G.dump())) toast("Could not save on this device (storage full?)", true);
  LS.set("pending", pending);
}
/** run one change. Returns {ok, error}. Nothing changes when it is invalid. */
function op(o) {
  let r;
  try { r = JSON.parse(G.apply(JSON.stringify(o))); } catch (e) { return {ok: false, error: String(e.message || e).split("\n").filter(Boolean).pop()}; }
  if (r.ok) { opSeq++; pending++; persist(); refreshState(); paintStatus(); scheduleSync(1500); }
  return r;
}

// ───────────────── Dropbox ─────────────────
const b64u = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
async function makeAuth(key) {
  let v = LS.raw("pkce_v");
  if (!v) { v = b64u(crypto.getRandomValues(new Uint8Array(48))); LS.setRaw("pkce_v", v); }
  const ch = b64u(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(v)));
  return "https://www.dropbox.com/oauth2/authorize?" + new URLSearchParams({client_id: key, response_type: "code", code_challenge: ch, code_challenge_method: "S256", token_access_type: "offline"});
}
async function tokenCall(params) {
  let r;
  try { r = await fetch("https://api.dropboxapi.com/oauth2/token", {method: "POST", body: new URLSearchParams(params)}); }
  catch (e) { throw {offline: true, message: "No internet connection"}; }
  const j = await r.json().catch(() => ({}));
  if (!r.ok) {
    const bad = j.error === "invalid_grant";
    throw {message: bad ? "That code or access is no longer valid - connect again." : ("Dropbox said: " + (j.error_description || j.error || r.status)), revoked: bad};
  }
  return j;
}
async function connectWithCode(key, code) {
  const j = await tokenCall({code: code.trim(), grant_type: "authorization_code", code_verifier: LS.raw("pkce_v") || "", client_id: key});
  if (!j.refresh_token) throw {message: "Dropbox did not return a long-lived login. In the Dropbox app settings, leave 'Access token expiration' on short-lived, and try again."};
  dbx = {key, refresh: j.refresh_token, access: j.access_token, exp: Date.now() + (j.expires_in || 14400) * 1000};
  LS.set("dbx", dbx); LS.del("pkce_v");
}
async function accessToken(force) {
  if (!force && dbx.access && dbx.exp > Date.now() + 60000) return dbx.access;
  try {
    const j = await tokenCall({grant_type: "refresh_token", refresh_token: dbx.refresh, client_id: dbx.key});
    dbx.access = j.access_token; dbx.exp = Date.now() + (j.expires_in || 14400) * 1000; LS.set("dbx", dbx);
  } catch (e) { if (e.revoked) { dbx = {key: dbx.key}; LS.set("dbx", dbx); } throw e; }
  return dbx.access;
}
const asciiJson = o => JSON.stringify(o).replace(/[\u007f-￿]/g, c => "\\u" + ("0000" + c.charCodeAt(0).toString(16)).slice(-4));
async function dbxFetch(url, init, retry = true) {
  const tok = await accessToken();
  init.headers = Object.assign({}, init.headers, {Authorization: "Bearer " + tok});
  let r;
  try { r = await fetch(url, init); } catch (e) { throw {offline: true, message: "No internet connection"}; }
  if (r.status === 401 && retry) { await accessToken(true); return dbxFetch(url, init, false); }
  return r;
}
async function errSummary(r) { try { return (await r.json()).error_summary || ""; } catch (e) { return ""; } }
async function dbxDownload() {
  const r = await dbxFetch("https://content.dropboxapi.com/2/files/download", {method: "POST",
    headers: {"Dropbox-API-Arg": asciiJson({path: SYNC_PATH}), "Content-Type": "text/plain; charset=dropbox-cors-hack"}});
  if (r.status === 409) {
    const s = await errSummary(r);
    if (s.startsWith("path/not_found")) return {text: null, rev: null};
    throw new Error("Dropbox: " + s);
  }
  if (!r.ok) throw new Error("Dropbox error " + r.status);
  let rev = null;
  try { rev = JSON.parse(r.headers.get("dropbox-api-result")).rev; } catch (e) {}
  const text = await r.text();
  if (!rev) {
    const m = await dbxFetch("https://api.dropboxapi.com/2/files/get_metadata", {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify({path: SYNC_PATH})});
    if (m.ok) rev = (await m.json()).rev;
  }
  return {text, rev};
}
async function dbxUpload(text, rev) {
  const arg = {path: SYNC_PATH, mode: rev ? {".tag": "update", update: rev} : "add", autorename: false, mute: true};
  const r = await dbxFetch("https://content.dropboxapi.com/2/files/upload", {method: "POST",
    headers: {"Dropbox-API-Arg": asciiJson(arg), "Content-Type": "application/octet-stream"}, body: text});
  if (r.status === 409) {
    const s = await errSummary(r);
    if (s.includes("conflict")) throw {conflict: true};
    throw new Error("Dropbox: " + s);
  }
  if (r.status === 429) throw new Error("Dropbox is busy - try again in a minute.");
  if (!r.ok) throw new Error("Dropbox error " + r.status);
}
async function dropboxSync() {
  let changedLocal = false;
  for (let i = 0; i < 5; i++) {
    const d = await dbxDownload();
    const seq0 = opSeq;
    let m;
    try { m = JSON.parse(G.merge(d.text || "")); }
    catch (e) { throw new Error("The sync file in Dropbox is not readable. Nothing was changed."); }
    if (m.changed_local) { changedLocal = true; persist(); }
    if (!m.changed_remote && d.rev) { pending = opSeq - seq0; persist(); return {changedLocal}; }
    const text = G.dump();
    try { await dbxUpload(text, d.rev); pending = opSeq - seq0; persist(); return {changedLocal}; }
    catch (e) { if (e && e.conflict) continue; throw e; }
  }
  throw new Error("The Dropbox file kept changing - try again in a moment.");
}
function connected() { return !!(dbx && dbx.refresh); }
function scheduleSync(ms) { clearTimeout(syncTimer); if (connected()) syncTimer = setTimeout(() => syncNow(false), ms); }
async function syncNow(manual) {
  if (!connected()) { if (manual) toast("Connect Dropbox first (More ▸ Sync)", true); return; }
  if (sy.busy) return;
  if (!navigator.onLine) { online = false; paintStatus(); if (manual) toast("Offline - your entries are safe on this iPad", true); return; }
  sy.busy = true; sy.err = ""; paintStatus();
  try {
    const res = await dropboxSync();
    online = true; sy.last = Date.now(); LS.set("lastSync", sy.last);
    if (res.changedLocal) { refreshState(); if (page !== "add" || manual) render(); }
    if (manual) toast("Synced ✔");
  } catch (e) {
    if (e && e.offline) { online = false; if (manual) toast("No internet - will sync later", true); }
    else { sy.err = (e && e.message) || String(e); if (manual) toast(sy.err, true); }
  }
  sy.busy = false; paintStatus();
  if (pending > 0 && !sy.err && online) scheduleSync(2000);
  if (page === "more" && moreTab === "sync") render();
}
window.addEventListener("online", () => { online = true; syncNow(false); });
window.addEventListener("offline", () => { online = false; paintStatus(); });
document.addEventListener("visibilitychange", () => { if (!document.hidden) { online = navigator.onLine; syncNow(false); } });
setInterval(() => { if (!document.hidden) syncNow(false); }, 60000);

// ───────────────── ui helpers ─────────────────
function toast(msg, bad) {
  const t = document.createElement("div"); t.className = "toast" + (bad ? " err" : ""); t.textContent = msg;
  document.body.appendChild(t); setTimeout(() => t.remove(), 3200);
}
function statusChip() {
  if (!connected()) return `<span class="chip off" data-act="gosync">● not connected</span>`;
  if (sy.busy) return `<span class="chip">⟳ syncing…</span>`;
  if (sy.err) return `<span class="chip bad" data-act="sync">● sync problem · tap</span>`;
  if (!online) return `<span class="chip off">● offline${pending ? " · " + pending + " to send" : ""}</span>`;
  if (pending) return `<span class="chip off" data-act="sync">● ${pending} to send · tap</span>`;
  return `<span class="chip on" data-act="sync">● synced${sy.last ? " " + hhmm(sy.last) : ""}</span>`;
}
function paintStatus() { const e = $("#st"); if (e) { e.innerHTML = statusChip(); e.querySelectorAll("[data-act]").forEach(b => b.onclick = () => act(b.dataset.act, b)); } }
function sheet(html, onMount) {
  const bg = document.createElement("div"); bg.className = "sheet-bg";
  bg.innerHTML = `<div class="sheet">${html}</div>`;
  bg.addEventListener("click", e => { if (e.target === bg) bg.remove(); });
  document.body.appendChild(bg);
  if (onMount) onMount(bg.firstElementChild, () => bg.remove());
  return bg;
}
const opts = (arr, sel) => arr.map(x => `<option ${String(x) === String(sel) ? "selected" : ""}>${esc(x)}</option>`).join("");
const kpi = (k, v, s, c, big) => `<div class="card ${big ? "big" : ""}"><div class="k">${k}</div><div class="v ${c || ""}">${v}</div>${s ? `<div class="s">${s}</div>` : ""}</div>`;

// ───────────────── pages ─────────────────
function render() {
  const v = $("#view");
  $("#nav").style.display = "";
  const fn = {home, holdings, add, prices, more}[page] || home;
  const y = window.scrollY; v.innerHTML = fn(); paintNav(); bind(); paintStatus(); window.scrollTo(0, y);
}
function paintNav() {
  const items = [["home", "▦", "Home"], ["holdings", "📈", "Holdings"], ["add", "＋", "Add"], ["prices", "＄", "Prices"], ["more", "☰", "More"]];
  $("#nav").innerHTML = items.map(([k, i, t]) => `<button data-nav="${k}" class="${page === k ? "act" : ""} ${k === "add" ? "plus" : ""}"><b>${i}</b>${t}</button>`).join("");
  $("#nav").querySelectorAll("button").forEach(b => b.onclick = () => { page = b.dataset.nav; window.scrollTo(0, 0); render(); });
}
function head(title) {
  return `<div class="top"><div><h1>${title}</h1><div class="sub">${S ? "Calculated " + esc(S.generated) : ""}</div></div><div style="padding-top:22px"><span id="st"></span></div></div>`;
}
function home() {
  const d = S.dashboard, c = cur();
  const alerts = (S.alerts || []).map(([k, t]) => `<div class="alert ${k}">${esc(t)}</div>`).join("");
  const top = [...S.holdings].sort((a, b) => (N(b.Value) ?? b.Cost) - (N(a.Value) ?? a.Cost)).slice(0, 5);
  const setup = connected() ? "" : `<div class="alert warn">This iPad is not linked to your laptop yet. <b>More ▸ Sync</b> shows the 2-minute setup. Until then everything works, but only on this iPad.</div>`;
  const syncErr = sy.err ? `<div class="alert bad">Sync problem: ${esc(sy.err)}</div>` : "";
  return head("Home") + setup + syncErr + (S.error ? `<div class="alert bad">${esc(S.error)}</div>` : "") +
    kpi("Grand total (stocks + cash box + clouds + gold)", `${fm(d.B_value)} <span class="s">${esc(c)}</span>`, "profit " + fm(d.B_profit), "", true) +
    `<div class="grid">` +
    kpi("True profit", fm(d.true_profit), "value − net deposited", cl(d.true_profit)) +
    kpi("True return", fp(d.true_pct), "XIRR " + (d.xirr == null ? "n/a" : fp(d.xirr)), cl(d.true_pct)) +
    kpi("Stocks portfolio", fm(d.A_value), "profit " + fm(d.A_profit), "") +
    kpi("Net deposited", fm(d.net_deposited), "broker cash " + fm(d.broker_cash), "") +
    kpi("Paid for held stocks", fm(d.held_stocks), "cash box " + fm(d.held_cashbox), "") +
    kpi("Paid for held gold", fm(d.gold_cost), "total paid for held: " + fm(d.held_stocks + d.held_cashbox + d.gold_cost), "") +
    kpi("Gold", fm(d.gold_value), fq(d.gold_grams) + " g · P/L " + fm(d.gold_unreal + d.gold_realized), "") +
    kpi("Clouds", fm(d.clouds_final), "interest " + fm(d.clouds_interest) + " @ " + d.clouds_rate + "%", "") +
    `</div>` + (alerts ? `<div class="sec">Alerts</div>${alerts}` : "") +
    `<div class="sec">Biggest positions</div><div class="card">${top.length ? top.map(holdRow).join("") : '<div class="empty">No open positions</div>'}</div>`;
}
function holdRow(h) {
  const val = N(h.Value);
  return `<div class="row"><div class="l"><div class="t">${esc(h.Stock)} <span class="s">${esc(h.Source)}</span></div><div class="s">${h.Name ? esc(h.Name) + "<br>" : ""}${fq(h.Shares)} sh · avg ${fq(h.Avg)}${N(h.Price) !== null ? " · last " + fq(h.Price) : " · no price"}</div></div>
  <div class="r"><div class="t">${fm(val ?? h.Cost)}</div><div class="s ${cl(h.Unreal)}">${val === null ? "at cost" : fm(h.Unreal) + " (" + fp(h.UnrealPct) + ")"}</div></div></div>`;
}
function holdings() {
  const rows = [...S.holdings].sort((a, b) => a.Stock.localeCompare(b.Stock));
  const tot = rows.reduce((a, h) => a + (N(h.Value) ?? h.Cost), 0), un = rows.reduce((a, h) => a + (N(h.Unreal) ?? 0), 0);
  const paid = rows.reduce((a, h) => a + h.Cost, 0);
  return head("Holdings") + `<div class="grid">${kpi("Paid for held", fm(paid), "", "")}${kpi("Market value", fm(tot), "", "")}${kpi("Unrealized", fm(un), "", cl(un))}</div>` +
    `<div class="card">${rows.length ? rows.map(holdRow).join("") : '<div class="empty">No open positions</div>'}</div>`;
}

// ── forms (used for adding and editing)
const TABLE_OF = {tx: "Transactions", cb: "CashBox", gold: "Gold", cf: "CashFlows", cl: "Clouds"};
const TAB_OF = {Transactions: "tx", CashBox: "cb", Gold: "gold", CashFlows: "cf", Clouds: "cl"};
const FEE_TYPES = ["BUY", "SELL"];
function calcFee(preset, typ, q, p) {
  const pr = (S.presets || []).find(x => x.name === preset);
  if (!pr || pr.name === "Manual" || !FEE_TYPES.includes(typ)) return null;
  const val = q * p; if (val <= 0) return 0;
  return Math.round((Math.max(+pr.min_fee || 0, val * (+pr.commission_pct || 0) / 100) + val * (+pr.other_pct || 0) / 100 + (+pr.fixed || 0)) * 100) / 100;
}
function form(tab, v) {
  const edit = !!v; v = v || {};
  const g = (k, d = "") => esc(v[k] ?? d);
  const dt = `<label>Date</label><input type="date" name="Date" value="${g("Date", today())}" required>`;
  const notes = `<label>Notes</label><input name="Notes" placeholder="optional" value="${g("Notes")}">`;
  if (tab === "tx" || tab === "cb") {
    const auto = !FEE_TYPES.includes(String(v.Type || "BUY"));
    return dt + `
    <label>Stock</label><input name="Stock" list="syms" autocapitalize="characters" value="${g("Stock")}" required><datalist id="syms">${[...new Set([...(S.symbols || []), ...Object.keys(S.catalog || {})])].sort().map(s => `<option value="${esc(s)}">${esc((S.catalog || {})[s] || "")}</option>`).join("")}</datalist>
    <label>Full name <span class="muted" style="text-transform:none">(fills in by itself)</span></label><input name="Name" value="${g("Name", (S.catalog || {})[String(v.Stock || "").toUpperCase()] || "")}" placeholder="type it once if new">
    <div class="two"><div><label>Type</label><select name="Type">${opts(S.types, v.Type || "BUY")}</select></div>
    <div><label>Quantity</label><input name="Quantity" type="number" step="any" inputmode="decimal" value="${g("Quantity")}"></div></div>
    <div class="two"><div><label>Price / share</label><input name="Price" type="number" step="any" inputmode="decimal" value="${g("Price")}"></div>
    <div><label>Fee preset</label><select name="preset">${opts((S.presets || []).map(p => p.name), edit ? "Manual" : S.default_preset)}</select></div></div>
    <div class="two"><div><label>Fees</label><input name="Fees" type="number" step="any" inputmode="decimal" value="${g("Fees")}"></div>
    <div><label>Invoice total</label><input name="Invoice Total" type="number" step="any" inputmode="decimal" placeholder="auto" value="${auto ? g("Invoice Total") : ""}"></div></div>
    <div id="ratio" style="display:${v.Type === "SPLIT" ? "" : "none"}"><label>Action ratio (split, e.g. 2:1)</label><input name="Action Ratio" value="${g("Action Ratio")}"></div>` + notes;
  }
  if (tab === "gold") return dt + `
    <div class="two"><div><label>Type</label><select name="Type">${opts(["BUY", "SELL"], v.Type || "BUY")}</select></div>
    <div><label>Karat</label><select name="Karat">${opts(S.karats, v.Karat || S.gold.default_karat)}</select></div></div>
    <div class="two"><div><label>Grams</label><input name="Grams" type="number" step="any" inputmode="decimal" value="${g("Grams")}" required></div>
    <div><label>Price / gram</label><input name="Price" type="number" step="any" inputmode="decimal" value="${g("Price")}" required></div></div>
    <div class="two"><div><label>Fees</label><input name="Fees" type="number" step="any" inputmode="decimal" value="${g("Fees")}"></div>
    <div><label>Invoice (auto)</label><input id="ginv" readonly value="${g("Invoice Total")}"></div></div>` + notes;
  if (tab === "cf") return dt + `<div class="two"><div><label>Type</label><select name="Type">${opts(["DEPOSIT", "WITHDRAW"], v.Type || "DEPOSIT")}</select></div>
    <div><label>Flow</label><select name="Flow Type">${opts(S.flow_types, v["Flow Type"] || "NORMAL")}</select></div></div>
    <label>Amount</label><input name="Amount" type="number" step="any" inputmode="decimal" value="${g("Amount")}" required>` + notes;
  return dt + `<label>Type</label><select name="Type">${opts(["DEPOSIT", "WITHDRAW"], v.Type || "DEPOSIT")}</select>
    <label>Amount</label><input name="Amount" type="number" step="any" inputmode="decimal" value="${g("Amount")}" required>` + notes;
}
function formData(f) { const o = {}; new FormData(f).forEach((v, k) => o[k] = String(v).trim()); return o; }
function bindCalc(f, tab, editing) {
  if (tab === "tx" || tab === "cb") {
    let feeTouched = !!editing, auto = (S.catalog || {})[String(f.Stock.value).toUpperCase()] || "";
    const upd = e => {
      if (e && e.target.name === "Stock") {
        const nm = (S.catalog || {})[f.Stock.value.trim().toUpperCase()] || "";
        if (!f.Name.value.trim() || f.Name.value === auto) { f.Name.value = nm; }
        auto = nm;
      }
      const d = formData(f), typ = d.Type;
      $("#ratio", f).style.display = typ === "SPLIT" ? "" : "none";
      if (e && e.target.name === "Fees") feeTouched = true;
      if (!feeTouched || (e && e.target.name === "preset")) {
        const fee = calcFee(d.preset, typ, +d.Quantity || 0, +d.Price || 0);
        if (fee !== null) f.Fees.value = fee; else if (e && e.target.name === "preset") f.Fees.value = "";
      }
      const q = +d.Quantity || 0, p = +d.Price || 0, fe = +f.Fees.value || 0;
      f["Invoice Total"].placeholder = FEE_TYPES.includes(typ) && q && p ? ((typ === "SELL" ? q * p - fe : q * p + fe)).toFixed(2) + " (auto)" : "auto";
    };
    f.addEventListener("input", upd); f.addEventListener("change", upd);
  } else if (tab === "gold") {
    const upd = () => { const d = formData(f), g = +d.Grams || 0, p = +d.Price || 0, fe = +d.Fees || 0; $("#ginv", f).value = g && p ? (d.Type === "SELL" ? g * p - fe : g * p + fe).toFixed(2) : ""; };
    f.addEventListener("input", upd); f.addEventListener("change", upd);
  }
}
/** basic checks the user should see before the engine's full validation */
function quick(tab, d) {
  if (tab === "tx" || tab === "cb") {
    if (!d.Stock) return "Enter the stock symbol";
    if (d.Type === "SPLIT" ? !d["Action Ratio"] : (!+d.Quantity && d.Type !== "CASH DIVIDEND")) return "Enter the quantity";
  } else if (tab === "gold") { if (!+d.Grams || !+d.Price) return "Enter grams and price"; }
  else if (tab === "cf") { if (d.Amount === "" || !(+d.Amount >= 0)) return "Enter the amount"; }
  else if (!+d.Amount) return "Enter the amount";
  return "";
}
function rowOp(tab, d, id) {
  const preset = d.preset; delete d.preset;
  return {kind: "row", table: TABLE_OF[tab], data: d, id, preset: preset && preset !== "Manual" ? preset : null};
}
function add() {
  const tabs = [["tx", "Stock"], ["cb", "Cash Box"], ["gold", "Gold"], ["cf", "Money in/out"], ["cl", "Clouds"]];
  return head("Add entry") +
    `<div class="seg">${tabs.map(([k, t]) => `<button data-tab="${k}" class="${addTab === k ? "act" : ""}">${t}</button>`).join("")}</div>
     <div class="card"><form id="f" autocomplete="off">${form(addTab)}<button class="full" type="submit">Save entry</button>
     <div class="s" style="margin-top:8px">Saved on this iPad at once${connected() ? " and sent to your laptop's file when online" : ""}. Works offline.</div></form></div>`;
}
function bindAdd() {
  const f = $("#f"); if (!f) return;
  const tab = addTab;
  bindCalc(f, tab, false);
  f.addEventListener("submit", e => {
    e.preventDefault();
    const d = formData(f), q = quick(tab, d);
    if (q) return toast(q, true);
    const nm = d.Name; delete d.Name;
    const r = op(rowOp(tab, d));
    if (!r.ok) return toast(r.error, true);
    rememberName(tab, d.Stock, nm);
    toast("Saved ✔"); f.reset(); f.Date.value = today(); if (f.Fees) f.Fees.value = "";
    if ($("#ginv")) $("#ginv").value = "";
  });
}
function rememberName(tab, sym, nm) {
  sym = String(sym || "").trim().toUpperCase(); nm = String(nm || "").trim();
  if (!sym || !nm || (S.catalog || {})[sym] === nm) return;
  op({kind: "catalog", symbol: sym, name: nm, type: tab === "cb" ? "fund" : "stock"});
}
function editSheet(id) {
  const x = ROWS[id]; if (!x) return;
  const tab = TAB_OF[x.table];
  sheet(`<h2 style="margin:0 0 6px">Edit entry</h2><form id="ef" autocomplete="off">${form(tab, x.row)}<button class="full" type="submit">Save changes</button></form>`, (el, close) => {
    const f = $("#ef", el); bindCalc(f, tab, true);
    f.addEventListener("submit", e => {
      e.preventDefault();
      const d = formData(f), q = quick(tab, d); if (q) return toast(q, true);
      const nm = d.Name; delete d.Name;
      const r = op(rowOp(tab, d, id)); if (!r.ok) return toast(r.error, true);
      rememberName(tab, d.Stock, nm);
      toast("Updated ✔"); close(); render();
    });
  });
}
function deleteRow(id) {
  const x = ROWS[id]; if (!x) return;
  if (!confirm(`Delete this entry (${x.row.Date} ${x.row.Type || ""})?`)) return;
  const r = op({kind: "delete", table: x.table, id});
  if (!r.ok) return toast(r.error, true);
  toast("Deleted"); render();
}

// ── prices
function prices() {
  const g = S.gold;
  const rows = S.prices.filter(p => p.shares > 0 || p.watch || p.price);
  return head("Prices") +
    `<div class="alert warn">The iPad cannot read prices from websites (Safari blocks it). Use <b>Fetch online</b> on the laptop - the new prices arrive here by sync - or type a price below.</div>` +
    `<div class="sec">Gold price per gram</div><div class="card"><div class="three">${S.karats.slice().sort((a, b) => b - a).map(k =>
      `<div><label>${k}k</label><input data-gk="${k}" type="number" step="any" inputmode="decimal" value="${g.prices[k] || ""}"></div>`).join("")}</div>
      <div class="s" style="margin-top:6px">Leave one empty to derive it from another. ${g.updated ? "Updated " + esc(g.updated) : ""}</div>
      <button class="ghost full" data-act="goldprices">Save gold prices</button></div>` +
    `<div class="sec">Stock prices <span class="s">(tap to edit)</span></div><div class="card">` + (rows.length ? rows.map(p =>
      `<div class="row" data-price="${esc(p.Stock)}"><div class="l"><div class="t">${esc(p.Stock)} ${p.watch ? "★" : ""}</div><div class="s">${p.shares ? fq(p.shares) + " sh · " : ""}${esc(p.updated || "no date")}${p.target ? " · 🎯 " + fq(p.target) : ""}${p.stop ? " · ⛔ " + fq(p.stop) : ""}</div></div>
       <div class="r t">${N(p.price) === null ? '<span class="muted">no price</span>' : fq(p.price)}</div></div>`).join("") : '<div class="empty">No stocks yet</div>') + `</div>`;
}
function priceSheet(sym) {
  const p = S.prices.find(x => x.Stock === sym) || {Stock: sym};
  sheet(`<h2 style="margin:0 0 6px">${esc(sym)}</h2><form id="pf">
    <label>Last price</label><input name="price" type="number" step="any" inputmode="decimal" value="${p.price ?? ""}">
    <div class="two"><div><label>Target</label><input name="target" type="number" step="any" inputmode="decimal" value="${p.target ?? ""}"></div>
    <div><label>Stop-loss</label><input name="stop" type="number" step="any" inputmode="decimal" value="${p.stop ?? ""}"></div></div>
    <label>Watchlist</label><select name="watch">${opts(["YES", "NO"], p.watch ? "YES" : "NO")}</select>
    <button class="full" type="submit">Save</button></form>`, (el, close) => {
    $("#pf", el).addEventListener("submit", e => {
      e.preventDefault(); const d = formData(e.target), u = {watch: d.watch === "YES", target: d.target, stop: d.stop};
      if (d.price && d.price !== String(p.price ?? "")) u.price = d.price;
      const r = op({kind: "prices", updates: {[sym]: u}, today: today()});
      if (!r.ok) return toast(r.error, true);
      toast("Saved ✔"); close(); render();
    });
  });
}

// ── more
function more() {
  const tabs = [["gold", "Gold"], ["clouds", "Clouds"], ["money", "Money"], ["hist", "Trades"], ["news", "News"], ["sync", "Sync"], ["set", "Settings"]];
  return head("More") + `<div class="seg">${tabs.map(([k, t]) => `<button data-mtab="${k}" class="${moreTab === k ? "act" : ""}">${t}</button>`).join("")}</div>` +
    ({gold: goldView, clouds: cloudsView, money: moneyView, hist: histView, news: newsView, sync: syncView, set: setView}[moreTab])();
}
function rowBtns(r) { return r._id ? `<div class="btns" style="margin-top:4px"><button class="ghost small" data-edit="${esc(r._id)}">Edit</button><button class="danger small" data-del="${esc(r._id)}">Delete</button></div>` : ""; }
function histList(rows, title, sub, amt) {
  return `<div class="card">${rows.length ? rows.map(r => `<div class="row"><div class="l"><div class="t">${esc(title(r))}</div><div class="s">${esc(r.Date)}${sub ? " · " + esc(sub(r)) : ""}${r.Notes ? " · " + esc(r.Notes) : ""}</div></div>
  <div class="r"><div class="t">${amt(r)}</div>${rowBtns(r)}</div></div>`).join("") : '<div class="empty">Nothing yet</div>'}</div>`;
}
function goldView() {
  const g = S.gold;
  return `<div class="grid">${kpi("Value", fm(g.value), fq(g.grams) + " g", "")}${kpi("Unrealized", fm(g.unreal), "realized " + fm(g.realized), cl(g.unreal))}</div>
  <div class="sec">By karat</div><div class="card">${g.by_karat.length ? g.by_karat.map(b => `<div class="row"><div class="l"><div class="t">${b.karat}k · ${fq(b.grams)} g</div><div class="s">avg ${fq(b.avg)} · price ${b.price ? fq(b.price) : "—"}</div></div>
  <div class="r"><div class="t">${fm(b.value)}</div><div class="s ${cl(b.unreal)}">${fm(b.unreal)}</div></div></div>`).join("") : '<div class="empty">No gold yet</div>'}</div>
  <div class="sec">Gold trades</div>` + histList(g.rows, r => `${r.Type} ${fq(r.Grams)} g ${r.Karat || ""}k @ ${fq(r.Price)}`, null, r => fm(r["Invoice Total"]));
}
function cloudsView() {
  const d = S.dashboard;
  return `<div class="grid">${kpi("Balance", fm(d.clouds_final), "", "")}${kpi("Interest", fm(d.clouds_interest), d.clouds_rate + "% / yr daily", cl(d.clouds_interest))}</div><div class="sec">Movements</div>` +
    histList(S.recent.Clouds, r => r.Type, null, r => fm(r.Amount));
}
function moneyView() {
  const d = S.dashboard;
  return `<div class="grid">${kpi("Net deposited", fm(d.net_deposited), "", "")}${kpi("Broker cash", fm(d.broker_cash), "", cl(d.broker_cash))}</div><div class="sec">Movements</div>` +
    histList(S.recent.CashFlows, r => r.Type + (r["Flow Type"] && r["Flow Type"] !== "NORMAL" ? " · " + r["Flow Type"] : ""), null, r => fm(r.Amount));
}
function histView() {
  const rows = (histTab === "stocks" ? S.recent.Transactions : S.recent.CashBox);
  return `<div class="seg"><button data-htab="stocks" class="${histTab === "stocks" ? "act" : ""}">Stocks</button><button data-htab="cb" class="${histTab === "cb" ? "act" : ""}">Cash Box</button></div>` +
    histList(rows, r => `${r.Stock} · ${r.Type}`, r => `${fq(r.Quantity)} @ ${fq(r.Price)}`, r => fm(r["Invoice Total"]));
}
function newsView() {
  const n = S.news || [];
  return `<div class="s" style="margin-bottom:6px">Opens the latest news about each position you hold, limited to the news sites chosen on the laptop (Mubasher, EGX, SNDUK by default). Needs internet.</div><div class="card">` +
    (n.length ? n.map(x => `<div class="row"><div class="l"><div class="t">${esc(x.Stock)} <span class="s">${esc(x.Source)}</span></div><div class="s">${esc(x.Name || "no full name yet")}</div></div>
      <div class="r"><a href="${esc(x.url)}" target="_blank" rel="noopener"><button class="small" type="button">News</button></a></div></div>`).join("") : '<div class="empty">You do not hold anything yet</div>') + `</div>`;
}
function syncView() {
  if (connected()) {
    return `<div class="card"><div class="row"><div class="l"><div class="t">Dropbox</div><div class="s">Connected · ${sy.last ? "last synced " + hhmm(sy.last) : "not synced yet"}${pending ? " · " + pending + " change(s) waiting" : ""}</div></div>
      <div class="r"><button class="small" data-act="sync">Sync now</button></div></div>
      ${sy.err ? `<div class="alert bad">${esc(sy.err)}</div>` : ""}
      <div class="s" style="margin-top:8px">The iPad and the laptop meet in the file <code>Apps/…/portfolio_sync.json</code> in your Dropbox. The iPad syncs when you open it, when you add something, and every minute while it is open. Your laptop syncs the same way when its app is open.</div></div>
      <button class="danger full" data-act="disconnect">Disconnect this iPad</button>
      <div class="s" style="margin-top:8px">Disconnecting keeps all the data on this iPad; it only stops syncing.</div>`;
  }
  return `<div class="card"><div class="t">Link this iPad to your laptop (once)</div>
    <ol class="steps"><li>Create a free Dropbox app (see README_IPAD.txt, part 2) and copy its <b>App key</b>.</li>
    <li>Paste the App key here:<input id="appkey" placeholder="App key" value="${esc(dbx.key || "")}" autocapitalize="off" autocorrect="off"></li>
    <li><a id="authlink" target="_blank" rel="noopener" style="display:block;margin-top:8px"><button class="ghost full" type="button" id="authbtn" disabled>Open Dropbox to allow access</button></a></li>
    <li>Dropbox shows a short code. Copy it, come back here and paste it:<input id="authcode" placeholder="Code from Dropbox" autocapitalize="off" autocorrect="off"></li></ol>
    <button class="full" data-act="connect">Connect</button>
    <div id="cerr" class="err-t" style="margin-top:8px"></div></div>`;
}
function setView() {
  const st = S.dashboard;
  return `<div class="card"><div class="row"><div class="l"><div class="t">Hide amounts</div><div class="s">Shows •••• instead of numbers</div></div><div class="r"><button class="ghost small" data-act="hide">${hide ? "Show" : "Hide"}</button></div></div>
  <div class="row"><div class="l"><div class="t">Clouds yearly rate (%)</div><div class="s">Synced with the laptop</div></div><div class="r"><input id="crate" type="number" step="any" inputmode="decimal" value="${st.clouds_rate}" style="width:90px;padding:7px"> <button class="ghost small" data-act="crate">Save</button></div></div>
  <div class="row"><div class="l"><div class="t">Default gold karat</div></div><div class="r"><select id="dkarat" style="width:90px;padding:7px">${opts(S.karats, S.gold.default_karat)}</select> <button class="ghost small" data-act="dkarat">Save</button></div></div></div>
  <div class="sec">Backup</div><div class="card">
  <div class="row"><div class="l"><div class="t">Save a backup file</div><div class="s">All your data as one file</div></div><div class="r"><button class="ghost small" data-act="export">Save</button></div></div>
  <div class="row"><div class="l"><div class="t">Restore / combine a backup</div><div class="s">Merges - never wipes what is here</div></div><div class="r"><button class="ghost small" data-act="import">Choose file</button></div></div></div>
  <div class="s">Tip: in Safari tap Share → Add to Home Screen to use it like an app. ${esc(BUILD)}</div>`;
}

// ── events
function bind() {
  document.querySelectorAll("[data-tab]").forEach(b => b.onclick = () => { addTab = b.dataset.tab; LS.set("addTab", addTab); render(); });
  document.querySelectorAll("[data-mtab]").forEach(b => b.onclick = () => { moreTab = b.dataset.mtab; render(); });
  document.querySelectorAll("[data-htab]").forEach(b => b.onclick = () => { histTab = b.dataset.htab; render(); });
  document.querySelectorAll("[data-price]").forEach(r => r.onclick = () => priceSheet(r.dataset.price));
  document.querySelectorAll("[data-edit]").forEach(b => b.onclick = () => editSheet(b.dataset.edit));
  document.querySelectorAll("[data-del]").forEach(b => b.onclick = () => deleteRow(b.dataset.del));
  document.querySelectorAll("#view [data-act]").forEach(b => b.onclick = () => act(b.dataset.act, b));
  bindAdd();
  const key = $("#appkey");
  if (key) {
    const upd = async () => {
      const k = key.value.trim(), a = $("#authlink"), btn = $("#authbtn");
      if (k.length < 8) { a.removeAttribute("href"); btn.disabled = true; return; }
      a.href = await makeAuth(k); btn.disabled = false;
    };
    key.addEventListener("input", upd); upd();
  }
}
async function act(a, btn) {
  if (a === "sync") return syncNow(true);
  if (a === "gosync") { page = "more"; moreTab = "sync"; return render(); }
  if (a === "hide") { hide = !hide; LS.set("hide", hide); return render(); }
  if (a === "goldprices") {
    const d = {}; document.querySelectorAll("[data-gk]").forEach(i => { if (i.value) d[i.dataset.gk] = i.value; });
    if (!Object.values(d).some(v => +v > 0)) return toast("Enter at least one price", true);
    const r = op({kind: "gold_prices", prices: d, today: today()});
    if (!r.ok) return toast(r.error, true);
    toast("Gold prices saved ✔"); return render();
  }
  if (a === "crate") {
    const v = +$("#crate").value; if (!(v >= 0)) return toast("Enter a rate", true);
    const r = op({kind: "setting", key: "clouds_annual_rate", value: v}); if (!r.ok) return toast(r.error, true);
    toast("Saved ✔"); return render();
  }
  if (a === "dkarat") {
    const r = op({kind: "setting", key: "gold_karat", value: +$("#dkarat").value}); if (!r.ok) return toast(r.error, true);
    toast("Saved ✔"); return render();
  }
  if (a === "connect") {
    const key = $("#appkey").value.trim(), code = $("#authcode").value.trim();
    if (!key || !code) return $("#cerr").textContent = "Paste the App key and the code from Dropbox.";
    btn.disabled = true; btn.textContent = "Connecting…"; $("#cerr").textContent = "";
    try { await connectWithCode(key, code); toast("Connected ✔"); render(); syncNow(true); }
    catch (e) { btn.disabled = false; btn.textContent = "Connect"; $("#cerr").textContent = e.offline ? "No internet connection." : (e.message || String(e)); }
    return;
  }
  if (a === "disconnect") {
    if (!confirm("Disconnect this iPad from Dropbox? Your data stays here.")) return;
    dbx = {key: dbx.key}; LS.set("dbx", dbx); sy.err = ""; return render();
  }
  if (a === "export") return exportBackup();
  if (a === "import") return importBackup();
}
async function exportBackup() {
  const name = "portfolio_backup_" + today() + ".json", text = G.dump();
  try {
    const file = new File([text], name, {type: "application/json"});
    if (navigator.canShare && navigator.canShare({files: [file]})) { await navigator.share({files: [file], title: name}); return; }
  } catch (e) { if (e && e.name === "AbortError") return; }
  const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], {type: "application/json"})); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
function importBackup() {
  const inp = document.createElement("input"); inp.type = "file"; inp.accept = ".json,application/json";
  inp.onchange = async () => {
    const f = inp.files[0]; if (!f) return;
    try {
      const m = JSON.parse(G.merge(await f.text()));
      opSeq++; pending++; persist(); refreshState(); scheduleSync(500);
      toast(m.changed_local ? "Backup combined ✔" : "Nothing new in that file"); render();
    } catch (e) { toast("That is not a valid backup file", true); }
  };
  inp.click();
}

// ───────────────── start ─────────────────
const BUILD = "build 1840404b";
(async function start() {
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  try { await boot(); }
  catch (e) {
    $("#view").innerHTML = `<div class="splash"><h2>Could not start</h2><div class="alert bad" style="text-align:left">${esc(e && e.message || e)}</div>
      <p class="muted">The first start needs an internet connection (about 15 MB, once). After that the app works offline.</p><button onclick="location.reload()">Try again</button></div>`;
    return;
  }
  render();
  syncNow(false);
})();
