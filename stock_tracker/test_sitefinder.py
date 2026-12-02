"""sitefinder against a local fake 'JavaScript website' (run: python -m unittest test_sitefinder)."""
import http.server, json, threading, unittest
import sitefinder

ALL = [{"symbol": f"S{i:02d}", "companyNameEn": f"Company number {i}", "id": i} for i in range(1, 21)]
FUNDLIST = {"data": {"funds": [{"fundName": f"Fund Alpha {i}", "navPrice": 10 + i} for i in range(1, 16)]}}
TABLE = "<table>" + "".join(f"<tr><td>T{i:02d}</td><td>Table Company {i}</td><td>{i}.5</td></tr>" for i in range(1, 15)) + "</table>"
QUOTES = [{"ticker": "COMI", "lastPrice": 81.25, "chg": 1.2}, {"ticker": "ETEL", "lastPrice": 30.1, "chg": -0.4}]
FUNDS = {"data": [{"fundName": "Alpha Cash Fund", "navPrice": 12.5}, {"fundName": "Beta Fund", "navPrice": 7.1}]}


class H(http.server.BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def _send(self, code, body, ctype="application/json"):
        b = body.encode() if isinstance(body, str) else body
        self.send_response(code); self.send_header("Content-Type", ctype); self.send_header("Content-Length", str(len(b)))
        self.end_headers(); self.wfile.write(b)
    def do_GET(self):
        p = self.path.split("?")[0]
        if p == "/":
            self._send(200, '<html><body><div id="app">Please enable JavaScript</div><script src="/static/main.abc.js"></script></body></html>', "text/html")
        elif p == "/static/main.abc.js":
            self._send(200, 'const A="/api/v2/news/latest";const B="/api/v2/market/quotes?market=EG";'
                            'const C="https://cdn.other.test/lib.js";fetch(B);fetch("/api/v2/funds/list");', "application/javascript")
        elif p == "/api/v2/market/quotes":
            self._send(200, json.dumps(QUOTES))
        elif p == "/api/v2/funds/list":
            self._send(200, json.dumps(FUNDS))
        elif p == "/api/v2/all":
            self._send(200, json.dumps({"result": ALL}))
        elif p == "/api/v2/fundlist":
            self._send(200, json.dumps(FUNDLIST))
        elif p == "/prices.aspx":
            self._send(200, "<html>" + TABLE + "</html>", "text/html")
        elif p == "/home":
            self._send(200, '<a href="/prices.aspx">Prices</a><a href="/about">About</a>', "text/html")
        elif p == "/home2":
            self._send(200, '<script src="/static/l.js"></script>', "text/html")
        elif p == "/static/l.js":
            self._send(200, 'fetch("/api/v2/all");fetch("/api/v2/fundlist")', "application/javascript")
        elif p == "/api/v2/news/latest":
            self._send(200, json.dumps([{"title": "hello"}]))
        else:
            self._send(404, "{}")


class FinderTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), H)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.srv.server_address[1]}/"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()

    def test_finds_stock_feed_inside_javascript(self):
        r = sitefinder.find_source(self.base, ["COMI", "ETEL", "XXXX"], log=lambda m: None)
        self.assertTrue(r["ok"])
        self.assertIn("/api/v2/market/quotes", r["url"])
        self.assertEqual(r["format"], "json")
        self.assertEqual(r["matched"], {"COMI": 81.25, "ETEL": 30.1})

    def test_finds_funds_by_full_name(self):
        r = sitefinder.find_source(self.base, ["ALPHA"], {"ALPHA": "Alpha Cash Fund"}, log=lambda m: None)
        self.assertTrue(r["ok"])
        self.assertEqual(r["matched"]["ALPHA"], 12.5)

    def test_not_found_reports_reason(self):
        r = sitefinder.find_source(self.base, ["NOPE1"], log=lambda m: None)
        self.assertFalse(r["ok"])
        self.assertIn("could not find", r["error"])
        r2 = sitefinder.find_source(self.base, [], log=lambda m: None)
        self.assertFalse(r2["ok"])

    def test_then_normal_fetch_uses_saved_address(self):
        import tracker_core as core
        r = sitefinder.find_source(self.base, ["COMI", "ETEL"], log=lambda m: None)
        s = {"price_source": "rubix", "rubix_url": r["url"], "rubix_format": r["format"], "rubix_path": ""}
        got, bad = core.fetch_prices(["COMI", "ETEL"], s)
        self.assertEqual(got, {"COMI": 81.25, "ETEL": 30.1})

    def test_listing_json_in_javascript(self):
        r = sitefinder.find_listing(self.base + "home2", "stock", log=lambda m: None)
        self.assertTrue(r["ok"])
        self.assertEqual(len(r["pairs"]), 20)
        self.assertEqual(r["pairs"][0], ("S01", "Company number 1"))

    def test_listing_funds_by_name(self):
        r = sitefinder.find_listing(self.base + "home2", "fund", log=lambda m: None, min_count=15)
        self.assertTrue(r["ok"])

    def test_listing_html_table_on_linked_page(self):
        r = sitefinder.find_listing(self.base + "home", "stock", log=lambda m: None)
        self.assertTrue(r["ok"])
        self.assertEqual(len(r["pairs"]), 14)
        self.assertEqual(r["pairs"][2], ("T03", "Table Company 3"))

    def test_listing_unknown_site(self):
        r = sitefinder.find_listing(self.base + "nothing", "stock", log=lambda m: None)
        self.assertFalse(r["ok"])


if __name__ == "__main__":
    unittest.main()
