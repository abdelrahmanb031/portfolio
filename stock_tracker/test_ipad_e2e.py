"""End-to-end check of the iPad app in a real (Chromium) browser with a pretend Dropbox.
Run:  python test_ipad_e2e.py   (needs: pip install playwright && playwright install chromium)"""
import functools, hashlib, http.server, json, os, shutil, sys, tempfile, threading
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import tracker_core as core, syncer
from playwright.sync_api import sync_playwright

HERE = os.path.dirname(os.path.abspath(__file__))
tmp = tempfile.mkdtemp()
core.APP_DIR = tmp; core.EXCEL_FILE = os.path.join(tmp, "portfolio.xlsx"); core.SETTINGS_FILE = os.path.join(tmp, "settings.json")
drop = os.path.join(tmp, "Dropbox"); os.makedirs(drop); SYNC = os.path.join(drop, syncer.SYNC_NAME)
core.ensure_file(); st = core.Store()
def tx(d, typ, q, p, f=0, stock="COMI"):
    return core.validate_tx({"Date": d, "Stock": stock, "Type": typ, "Quantity": str(q), "Price": str(p), "Fees": str(f)})
st.write_simple("CashFlows", core.CF_HEADERS, None, {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 100000, "Flow Type": "NORMAL", "Notes": ""})
st.write_tx("Transactions", None, tx("2026-01-10", "BUY", 100, 50, 10))
st.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, {"Date": "2026-03-05", "Type": "BUY", "Karat": 21, "Grams": 10, "Price": 4000, "Fees": 0, "Invoice Total": 40000, "Notes": ""})
st.set_prices({"COMI": {"price": 62.5}})
syncer.sync(SYNC)                                           # laptop publishes first

class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
httpd = http.server.ThreadingHTTPServer(("127.0.0.1", 0), functools.partial(Quiet, directory=os.path.join(HERE, "ipad_app")))
threading.Thread(target=httpd.serve_forever, daemon=True).start()
URL = f"http://127.0.0.1:{httpd.server_address[1]}/"
log = {"uploads": 0, "downloads": 0}

def rev():
    return hashlib.md5(open(SYNC, "rb").read()).hexdigest() if os.path.exists(SYNC) else None

def dropbox(route, request):
    u = request.url; h = request.headers
    if u.endswith("/oauth2/token"):
        body = request.post_data or ""
        if "authorization_code" in body and "code=GOODCODE" not in body:
            return route.fulfill(status=400, content_type="application/json", body=json.dumps({"error": "invalid_grant"}))
        return route.fulfill(json={"access_token": "AT", "refresh_token": "RT", "expires_in": 14400})
    arg = json.loads(h.get("dropbox-api-arg", "{}"))
    if u.endswith("/files/download"):
        log["downloads"] += 1
        if not os.path.exists(SYNC):
            return route.fulfill(status=409, json={"error_summary": "path/not_found/.."})
        return route.fulfill(body=open(SYNC, "rb").read(), headers={"dropbox-api-result": json.dumps({"rev": rev()}), "access-control-expose-headers": "dropbox-api-result", "content-type": "application/octet-stream"})
    if u.endswith("/files/upload"):
        mode = arg.get("mode")
        if isinstance(mode, dict) and mode.get("update") != rev():
            return route.fulfill(status=409, json={"error_summary": "path/conflict/file/.."})
        log["uploads"] += 1
        open(SYNC, "wb").write((request.post_data_buffer or b""))
        return route.fulfill(json={"rev": rev()})
    route.fulfill(status=404, json={})

fails = []
def check(n, c):
    print(("PASS " if c else "FAIL ") + n)
    if not c: fails.append(n)

with sync_playwright() as pw:
    b = pw.chromium.launch()
    ctx = b.new_context(viewport={"width": 820, "height": 1100}, service_workers="allow")
    ctx.route("**/*dropboxapi.com/**", dropbox)
    pg = ctx.new_page(); errs = []
    pg.on("pageerror", lambda e: errs.append(str(e))); pg.on("dialog", lambda d: d.accept())
    pg.goto(URL); pg.wait_for_selector(".big", timeout=120000)
    check("app starts with Python engine, empty and not connected", "not linked" in pg.inner_text("#view"))
    pg.screenshot(path=os.path.join(tmp, "ipad_home0.png"))
    pg.click("[data-nav=more]"); pg.click("[data-mtab=sync]")
    pg.fill("#appkey", "abcdefghijk")
    pg.wait_for_function("document.querySelector('#authlink').href.includes('code_challenge_method=S256')")
    link = pg.get_attribute("#authlink", "href")
    check("authorize link has PKCE + offline + no redirect", "token_access_type=offline" in link and "redirect_uri" not in link)
    pg.fill("#authcode", "WRONG"); pg.click("[data-act=connect]"); pg.wait_for_function("document.querySelector('#cerr').textContent.length>0")
    check("bad code shows a clear error", "connect again" in pg.inner_text("#cerr"))
    pg.fill("#authcode", "GOODCODE"); pg.click("[data-act=connect]")
    pg.wait_for_selector(".chip.on", timeout=30000)
    pg.click("[data-nav=home]")
    txt = pg.inner_text("#view").lower()
    check("first sync pulled the laptop data (holdings show)", "comi" in txt)
    # numbers parity with desktop
    pg.wait_for_selector(".big .v")
    ipad_total = pg.inner_text(".big .v").split()[0].replace(",", "")
    desk = core.portfolio_rollup(core.Store())["B"]["value"]
    check("grand total equals the laptop's", abs(float(ipad_total) - round(desk, 2)) < 0.51)
    # offline entry
    ctx.set_offline(True); pg.evaluate("window.dispatchEvent(new Event('offline'))")
    pg.click("[data-nav=add]")
    pg.fill("input[name=Stock]", "ETEL"); pg.fill("input[name=Quantity]", "20"); pg.fill("input[name=Price]", "30"); pg.fill("input[name=Fees]", "2")
    pg.click("#f button[type=submit]")
    pg.wait_for_function("document.querySelector('#st').innerText.includes('to send')")
    check("offline entry saved locally, chip says to send", True)
    pg.reload(); pg.wait_for_selector(".big", timeout=60000)      # offline cold start from cache
    pg.click("[data-nav=holdings]")
    check("works offline after reload and kept the entry", "ETEL" in pg.inner_text("#view"))
    # oversell is refused immediately
    pg.click("[data-nav=add]")
    pg.fill("input[name=Stock]", "ETEL"); pg.select_option("select[name=Type]", "SELL"); pg.fill("input[name=Quantity]", "999"); pg.fill("input[name=Price]", "30"); pg.fill("input[name=Fees]", "0")
    pg.click("#f button[type=submit]")
    pg.wait_for_selector(".toast.err")
    check("impossible sale refused on the iPad", True)
    ctx.set_offline(False); pg.evaluate("window.dispatchEvent(new Event('online'))")
    pg.wait_for_selector(".chip.on", timeout=30000)
    check("back online: synced", log["uploads"] >= 1)
    # laptop picks it up
    res = syncer.sync(SYNC)
    s2 = core.Store()
    check("laptop Excel received the iPad entry", any(r.get("Stock") == "ETEL" for r in s2.tx))
    # laptop adds something, iPad gets it
    s2.write_tx("Transactions", None, tx("2026-04-01", "BUY", 5, 10, 0, "SWDY"))
    syncer.sync(SYNC)
    pg.click("[data-nav=more]"); pg.click("[data-mtab=sync]"); pg.click("#view [data-act=sync]")
    pg.wait_for_function("document.querySelector('#st').innerText.includes('synced')")
    pg.click("[data-nav=holdings]")
    check("iPad received the laptop entry", "SWDY" in pg.inner_text("#view"))
    desk = core.portfolio_rollup(core.Store())["B"]["value"]
    pg.click("[data-nav=home]"); ipad_total = pg.inner_text(".big .v").split()[0].replace(",", "")
    check("totals still equal", abs(float(ipad_total) - round(desk, 2)) < 0.51)
    # edit + delete on iPad reach laptop
    pg.click("[data-nav=more]"); pg.click("[data-mtab=hist]")
    pg.click("[data-edit] >> nth=0")
    pg.fill("#ef input[name=Notes]", "edited on ipad"); pg.click("#ef button[type=submit]")
    pg.wait_for_selector(".chip.on", timeout=30000)
    syncer.sync(SYNC)
    check("edit on iPad reached Excel", any("edited on ipad" in str(r.get("Notes")) for r in core.Store().tx))
    # names + news on the iPad
    pg.click("[data-nav=add]"); pg.fill("input[name=Stock]", "comi"); pg.dispatch_event("input[name=Stock]", "input")
    check("full name fills in by itself", "Commercial International" in pg.input_value("input[name=Name]"))
    pg.click("[data-nav=more]"); pg.click("[data-mtab=news]")
    check("news tab lists held positions with links", "COMI" in pg.inner_text("#view") and pg.locator("#view a[href*='google.com/search']").count() >= 1)
    pg.screenshot(path=os.path.join(tmp, "ipad_hist.png"))
    check("no JavaScript errors", not errs)
    if errs: print(errs)
    b.close()
print("\nFAILED:" if fails else "\nALL OK", fails)
print("screenshots in", tmp)
sys.exit(1 if fails else 0)
