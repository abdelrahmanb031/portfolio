"""Tests for mobile_server.py (run:  py -m unittest test_mobile -v)."""
import json
import os
import shutil
import tempfile
import threading
import unittest
import urllib.error
import urllib.request

import tracker_core as core
import mobile_server as ms


class MobileTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        cls.old = (core.APP_DIR, core.EXCEL_FILE, core.SETTINGS_FILE)
        core.APP_DIR = cls.tmp
        core.EXCEL_FILE = os.path.join(cls.tmp, "portfolio.xlsx")
        core.SETTINGS_FILE = os.path.join(cls.tmp, "settings.json")
        core.ensure_file()
        ms.set_pin("1234")
        cls.httpd = ms.make_server("127.0.0.1", 0)
        cls.port = cls.httpd.server_address[1]
        threading.Thread(target=cls.httpd.serve_forever, daemon=True).start()
        ms._fail.clear()
        cls.token = cls.call("POST", "/api/login", {"pin": "1234"}, token=None)[1]["token"]

    @classmethod
    def tearDownClass(cls):
        cls.httpd.shutdown()
        core.APP_DIR, core.EXCEL_FILE, core.SETTINGS_FILE = cls.old
        shutil.rmtree(cls.tmp, ignore_errors=True)

    @classmethod
    def call(cls, method, path, body=None, token="default"):
        tok = cls.token if token == "default" else token
        req = urllib.request.Request(f"http://127.0.0.1:{cls.port}{path}", method=method,
                                     data=None if body is None else json.dumps(body).encode(),
                                     headers={"Content-Type": "application/json", **({"X-Token": tok} if tok else {})})
        try:
            with urllib.request.urlopen(req) as r:
                return r.status, json.loads(r.read().decode() or "{}")
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read().decode() or "{}")

    def sync(self, *ops):
        code, res = self.call("POST", "/api/sync", {"ops": list(ops)})
        self.assertEqual(code, 200)
        return res

    # ── security ──
    def test_requires_login_and_pin(self):
        self.assertEqual(self.call("GET", "/api/state", token=None)[0], 401)
        self.assertEqual(self.call("GET", "/api/state", token="nope")[0], 401)
        self.assertEqual(self.call("POST", "/api/sync", {"ops": []}, token=None)[0], 401)
        ms._fail.clear()
        self.assertEqual(self.call("POST", "/api/login", {"pin": "0000"}, token=None)[0], 401)

    def test_login_lockout_after_5_failures(self):
        ms._fail.clear()
        codes = [self.call("POST", "/api/login", {"pin": "bad"}, token=None)[0] for _ in range(6)]
        self.assertEqual(codes[-1], 429)
        ms._fail.clear()

    def test_static_files_cannot_escape_folder(self):
        for p in ("/../tracker_core.py", "/..%2ftracker_core.py", "/web/../../etc/passwd"):
            self.assertEqual(self.call("GET", p, token=None)[0], 404)

    # ── writes ──
    def test_trade_roundtrip_idempotent_and_validated(self):
        buy = {"cid": "t-buy-1", "kind": "tx", "data": {"sheet": "Transactions", "Date": "2026-01-05", "Stock": "comi",
               "Type": "BUY", "Quantity": "100", "Price": "50", "Fees": "10", "Notes": "phone"}}
        res = self.sync(buy)
        self.assertTrue(res["results"][0]["ok"])
        h = [x for x in res["state"]["holdings"] if x["Stock"] == "COMI"][0]
        self.assertAlmostEqual(h["Shares"], 100)
        self.assertAlmostEqual(h["Cost"], 5010)
        again = self.sync(buy)                                  # replay after a flaky connection
        self.assertTrue(again["results"][0].get("dup"))
        h2 = [x for x in again["state"]["holdings"] if x["Stock"] == "COMI"][0]
        self.assertAlmostEqual(h2["Shares"], 100)               # not doubled
        over = self.sync({"cid": "t-sell-big", "kind": "tx", "data": {"sheet": "Transactions", "Date": "2026-02-01",
                          "Stock": "COMI", "Type": "SELL", "Quantity": "500", "Price": "60"}})
        r = over["results"][0]
        self.assertFalse(r["ok"])
        self.assertIn("exceeds", r["error"])
        sell = self.sync({"cid": "t-sell-ok", "kind": "tx", "data": {"sheet": "Transactions", "Date": "2026-02-01",
                          "Stock": "COMI", "Type": "SELL", "Quantity": "40", "Price": "60"}})
        self.assertTrue(sell["results"][0]["ok"])

    def test_fee_preset_applied_when_fees_blank(self):
        st = core.load_settings()
        st["fee_presets"] = [{"name": "Manual", "commission_pct": 0, "min_fee": 0, "other_pct": 0, "fixed": 0},
                             {"name": "B", "commission_pct": 1.0, "min_fee": 5, "other_pct": 0, "fixed": 0}]
        core.save_settings(st)
        self.sync({"cid": "t-fee", "kind": "tx", "data": {"sheet": "Transactions", "Date": "2026-01-06", "Stock": "ETEL",
                   "Type": "BUY", "Quantity": "10", "Price": "20", "preset": "B"}})
        rows = self.call("GET", "/api/state")[1]["recent"]["Transactions"]
        etel = [r for r in rows if r["Stock"] == "ETEL"][0]
        self.assertAlmostEqual(etel["Fees"], 5.0)               # max(5, 200 x 1%)

    def test_gold_with_karat_and_prices(self):
        ok = self.sync({"cid": "g1", "kind": "gold", "data": {"Date": "2026-01-02", "Type": "BUY", "Karat": 21,
                        "Grams": 10, "Price": 4000}},
                       {"cid": "g2", "kind": "gold_prices", "data": {"24": 5000, "21": 4375, "18": 0}})
        self.assertTrue(all(r["ok"] for r in ok["results"]))
        g = ok["state"]["gold"]
        self.assertAlmostEqual(g["prices"]["18"], 3750)
        self.assertEqual([b["karat"] for b in g["by_karat"]], [21])
        self.assertAlmostEqual(g["value"], 10 * 4375)
        bad = self.sync({"cid": "g3", "kind": "gold", "data": {"Date": "2026-01-03", "Type": "SELL", "Karat": 24,
                         "Grams": 1, "Price": 5000}})
        self.assertFalse(bad["results"][0]["ok"])               # no 24k held
        bad2 = self.sync({"cid": "g4", "kind": "gold", "data": {"Date": "2026-01-03", "Type": "BUY", "Karat": 22,
                          "Grams": 1, "Price": 5000}})
        self.assertFalse(bad2["results"][0]["ok"])

    def test_money_clouds_prices_and_ordered_replay(self):
        res = self.sync({"cid": "m1", "kind": "cashflow", "data": {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 90000}},
                        {"cid": "m2", "kind": "clouds", "data": {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 1000}},
                        {"cid": "m3", "kind": "prices", "data": {"updates": {"COMI": {"price": 55, "target": 70,
                                                                                         "watch": True}}}},
                        {"cid": "m4", "kind": "clouds", "data": {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": -5}},
                        {"cid": "m5", "kind": "nope", "data": {}})
        self.assertEqual([r["ok"] for r in res["results"]], [True, True, True, False, False])
        d = res["state"]["dashboard"]
        self.assertAlmostEqual(d["net_deposited"], 90000)
        p = [x for x in res["state"]["prices"] if x["Stock"] == "COMI"][0]
        self.assertEqual((p["price"], p["target"], p["watch"]), (55, 70, True))

    def test_delete_checks_signature_and_protects_dependents(self):
        self.sync({"cid": "d-b", "kind": "tx", "data": {"sheet": "CashBox", "Date": "2026-01-01", "Stock": "SWDY",
                   "Type": "BUY", "Quantity": "10", "Price": "10"}},
                  {"cid": "d-s", "kind": "tx", "data": {"sheet": "CashBox", "Date": "2026-01-02", "Stock": "SWDY",
                   "Type": "SELL", "Quantity": "5", "Price": "12"}})
        rows = self.call("GET", "/api/state")[1]["recent"]["CashBox"]
        buy = [r for r in rows if r["Type"] == "BUY" and r["Stock"] == "SWDY"][0]
        r = self.sync({"cid": "d1", "kind": "delete", "data": {"sheet": "CashBox", "row": buy["_row"],
                                                                "sig": {"Date": buy["Date"], "Type": buy["Type"]}}})
        self.assertFalse(r["results"][0]["ok"])                 # SELL depends on that BUY
        sell = [x for x in rows if x["Type"] == "SELL" and x["Stock"] == "SWDY"][0]
        wrong = self.sync({"cid": "d2", "kind": "delete", "data": {"sheet": "CashBox", "row": sell["_row"],
                                                                    "sig": {"Date": "1999-01-01", "Type": "SELL"}}})
        self.assertFalse(wrong["results"][0]["ok"])
        good = self.sync({"cid": "d3", "kind": "delete", "data": {"sheet": "CashBox", "row": sell["_row"],
                                                                   "sig": {"Date": sell["Date"], "Type": "SELL"}}})
        self.assertTrue(good["results"][0]["ok"])

    def test_fetch_uses_core_and_reports_problems(self):
        from unittest import mock
        with mock.patch.object(core, "fetch_prices", lambda syms, s=None: ({x: 9.5 for x in syms}, ["ZZZ: nope"])), \
             mock.patch.object(core, "fetch_gold_all", lambda s=None: ({24: 5000.0, 21: 4375.0, 18: 3750.0}, "x")):
            code, res = self.call("POST", "/api/fetch", {})
        self.assertTrue(res["ok"])
        self.assertIn("ZZZ: nope", res["notes"])
        self.assertAlmostEqual(res["state"]["gold"]["prices"]["21"], 4375)
        self.assertTrue(any(p["price"] == 9.5 for p in res["state"]["prices"]))

    def test_state_shape_for_the_phone(self):
        s = self.call("GET", "/api/state")[1]
        for k in ("dashboard", "alerts", "holdings", "prices", "gold", "recent", "symbols", "presets", "currency"):
            self.assertIn(k, s)


if __name__ == "__main__":
    unittest.main()
