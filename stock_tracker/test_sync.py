"""Tests for engine.py + syncer.py (run:  py -m unittest test_sync -v)."""
import json
import os
import shutil
import tempfile
import unittest

import tracker_core as core
import engine
import syncer


def tx(date, typ, qty, price, fees=0, stock="COMI"):
    return core.validate_tx({"Date": date, "Stock": stock, "Type": typ, "Quantity": str(qty), "Price": str(price),
                             "Fees": str(fees), "Invoice Total": "", "Action Ratio": ""})


class SyncTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.old = (core.APP_DIR, core.EXCEL_FILE, core.SETTINGS_FILE)
        core.APP_DIR = self.tmp
        core.EXCEL_FILE = os.path.join(self.tmp, "portfolio.xlsx")
        core.SETTINGS_FILE = os.path.join(self.tmp, "settings.json")
        self.drop = os.path.join(self.tmp, "Dropbox")
        os.makedirs(self.drop)
        self.path = os.path.join(self.drop, syncer.SYNC_NAME)
        core.ensure_file()
        self.st = core.Store()
        w = self.st
        w.write_simple("CashFlows", core.CF_HEADERS, None, {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 100000, "Flow Type": "NORMAL", "Notes": ""})
        w.write_simple("Clouds", core.CLOUDS_HEADERS, None, {"Date": "2026-01-02", "Type": "DEPOSIT", "Amount": 10000, "Notes": ""})
        w.write_tx("Transactions", None, tx("2026-01-10", "BUY", 100, 50, 10))
        w.write_tx("Transactions", None, tx("2026-02-10", "BUY", 50, 60, 5, "ETEL"))
        w.write_tx("CashBox", None, tx("2026-03-01", "BUY", 10, 100, 3, "SWDY"))
        w.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, {"Date": "2026-03-05", "Type": "BUY", "Karat": 21, "Grams": 10,
                       "Price": 4000, "Fees": 0, "Invoice Total": 40000, "Notes": ""})
        w.set_prices({"COMI": {"price": 62.5, "target": 70, "watch": True}})
        s = core.load_settings(); s["clouds_annual_rate"] = 12.0; s["gold_karat"] = 21
        core.save_settings(s)

    def tearDown(self):
        core.APP_DIR, core.EXCEL_FILE, core.SETTINGS_FILE = self.old
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_names_sync_to_ipad(self):
        s = engine.Session()
        r = json.loads(s.apply(json.dumps({"kind": "catalog", "symbol": "xyz", "name": "My Fund", "type": "fund"})))
        self.assertTrue(r["ok"])
        st = json.loads(s.state())
        self.assertEqual(st["catalog"]["XYZ"], "My Fund")
        self.assertIn("COMI", st["catalog"])
        self.assertEqual(json.loads(s.apply(json.dumps({"kind": "catalog", "symbol": "", "name": "x"})))["ok"], False)


    # helpers
    def remote(self):
        with open(self.path, encoding="utf-8") as f:
            return json.load(f)

    def save_remote(self, ds):
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump(ds, f)

    def numbers(self, store):
        r = core.portfolio_rollup(store)
        h = {(x["Source"], x["Stock"]): round(x["Cost"], 4) for x in store.hold_rows() if x["Open"]}
        return {"A": round(r["A"]["value"], 4), "B": round(r["B"]["value"], 4), "profit": round(r["B"]["profit"], 4),
                "net": round(r["net_deposited"], 4), "gold": round(r["gold"]["value"], 4), "clouds": round(store.clouds_final, 4),
                "cash": round(store.broker_cash(), 4), "hold": h}

    def test_first_sync_creates_file_and_ipad_numbers_match_laptop(self):
        before = self.numbers(core.Store())
        res = syncer.sync(self.path)
        self.assertGreater(res["pushed"], 0)
        ds = self.remote()
        self.assertEqual(len(ds["tables"]["Transactions"]), 2)
        mem = engine.MemStore(ds)
        self.assertIsNone(mem.error)
        self.assertEqual(self.numbers(mem), before)                  # iPad engine == desktop engine
        self.assertEqual(self.numbers(core.Store()), before)         # Excel unchanged by syncing
        again = syncer.sync(self.path)
        self.assertEqual(again["message"], "Already in sync.")

    def test_ipad_entries_reach_excel(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        engine.put_row(ds, "Transactions", {"Date": "2026-04-01", "Stock": "comi", "Type": "SELL", "Quantity": "40", "Price": "70", "Fees": "5"})
        engine.put_row(ds, "Gold", {"Date": "2026-04-02", "Type": "BUY", "Karat": 24, "Grams": 2, "Price": 5100})
        engine.put_row(ds, "CashFlows", {"Date": "2026-04-03", "Type": "DEPOSIT", "Amount": 5000})
        engine.set_prices(ds, {"ETEL": {"price": 66.0}})
        engine.set_gold_prices(ds, {"24": 5200, "21": 0, "18": 0})
        self.save_remote(ds)
        res = syncer.sync(self.path)
        self.assertTrue(res["excel_changed"])
        s = core.Store()
        self.assertIsNone(s.error)
        self.assertEqual(sum(1 for r in s.tx if r["Type"] == "SELL"), 1)
        self.assertEqual(s.prices["ETEL"]["price"], 66.0)
        self.assertAlmostEqual(core.gold_price_table(s.settings)[21], 5200 * 21 / 24)
        self.assertEqual(self.numbers(s), self.numbers(engine.MemStore(self.remote())))
        self.assertTrue([f for f in os.listdir(self.tmp) if "presync" in f])      # backup made

    def test_both_sides_add_while_apart_nothing_lost(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())                                   # iPad (offline) adds
        engine.put_row(ds, "Transactions", {"Date": "2026-05-01", "Stock": "ETEL", "Type": "BUY", "Quantity": "10", "Price": "61"})
        engine.put_row(ds, "Clouds", {"Date": "2026-05-02", "Type": "DEPOSIT", "Amount": 700})
        ipad = ds
        st = core.Store()                                                      # laptop adds meanwhile
        st.write_tx("Transactions", None, tx("2026-05-01", "BUY", 5, 62, 0, "ETEL"))
        st.write_simple("Clouds", core.CLOUDS_HEADERS, None, {"Date": "2026-05-03", "Type": "DEPOSIT", "Amount": 300, "Notes": ""})
        syncer.sync(self.path)                                                  # laptop syncs first (file has no iPad changes yet)
        merged = engine.merge(ipad, engine.normalise(self.remote()))            # iPad comes online
        self.save_remote(merged)
        syncer.sync(self.path)
        s = core.Store()
        etel = [r for r in s.tx if r["Stock"] == "ETEL" and r["Type"] == "BUY"]
        self.assertEqual(sorted(r["Quantity"] for r in etel), [5, 10, 50])
        self.assertAlmostEqual(s.clouds_tot[0], 11000)
        self.assertEqual(self.numbers(s), self.numbers(engine.MemStore(merged)))

    def test_deletes_and_edits_propagate_both_ways(self):
        syncer.sync(self.path)
        s = core.Store()
        etel = [r for r in s.tx if r["Stock"] == "ETEL"][0]
        s.delete_row("Transactions", etel["_row"])                              # laptop deletes ETEL
        ds = engine.normalise(self.remote())
        comi_id = [rid for rid, rec in ds["tables"]["Transactions"].items() if rec["f"]["Stock"] == "COMI"][0]
        engine.put_row(ds, "Transactions", {"Date": "2026-01-10", "Stock": "COMI", "Type": "BUY", "Quantity": "120", "Price": "50", "Fees": "10"}, rid=comi_id)
        self.save_remote(ds)                                                    # iPad edited COMI qty
        syncer.sync(self.path)
        s = core.Store()
        self.assertFalse([r for r in s.tx if r["Stock"] == "ETEL"])
        self.assertEqual([r["Quantity"] for r in s.tx if r["Stock"] == "COMI"], [120])
        rem = engine.normalise(self.remote())
        self.assertTrue(any(rec["d"] and rec["f"]["Stock"] == "" for rec in rem["tables"]["Transactions"].values()))
        # iPad deletes gold row -> laptop loses it
        gid = list(rem["tables"]["Gold"])[0]
        engine.delete_row(rem, "Gold", gid)
        self.save_remote(rem)
        syncer.sync(self.path)
        self.assertEqual(len(core.Store().gold_rows), 0)

    def test_invalid_combination_changes_nothing(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        engine.put_row(ds, "Transactions", {"Date": "2026-06-01", "Stock": "COMI", "Type": "SELL", "Quantity": "100", "Price": "70"})
        self.save_remote(ds)                                                    # iPad sold all 100 COMI
        s = core.Store()
        comi_buy = [r for r in s.tx if r["Stock"] == "COMI"][0]
        s.delete_row("Transactions", comi_buy["_row"])                          # laptop deleted that BUY meanwhile
        xlsx_before = open(core.EXCEL_FILE, "rb").read()
        remote_before = open(self.path, "rb").read()
        with self.assertRaises(syncer.SyncError) as cm:
            syncer.sync(self.path)
        self.assertIn("nothing was changed", str(cm.exception))
        self.assertEqual(open(core.EXCEL_FILE, "rb").read(), xlsx_before)
        self.assertEqual(open(self.path, "rb").read(), remote_before)
        mem = engine.MemStore(self.remote())                                    # iPad file still fine on its own
        self.assertIsNone(mem.error)

    def test_conflicting_edit_newest_wins(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        pid = [rid for rid, rec in ds["tables"]["Transactions"].items() if rec["f"]["Stock"] == "ETEL"][0]
        engine.put_row(ds, "Transactions", {"Date": "2026-02-10", "Stock": "ETEL", "Type": "BUY", "Quantity": "50", "Price": "61", "Fees": "5"}, rid=pid, now=engine.now_ms() - 60000)
        self.save_remote(ds)                                                    # iPad edit is OLDER
        s = core.Store()
        row = [r for r in s.tx if r["Stock"] == "ETEL"][0]
        s.write_tx("Transactions", row["_row"], tx("2026-02-10", "BUY", 50, 65, 5, "ETEL"))    # laptop edit is newer
        syncer.sync(self.path)
        self.assertEqual([r["Price"] for r in core.Store().tx if r["Stock"] == "ETEL"], [65])
        self.assertEqual([rec["f"]["Price"] for rec in engine.normalise(self.remote())["tables"]["Transactions"].values()
                          if rec["f"]["Stock"] == "ETEL"], [65])

    def test_lost_state_file_does_not_duplicate(self):
        syncer.sync(self.path)
        os.remove(syncer.state_path())
        res = syncer.sync(self.path)
        s = core.Store()
        self.assertEqual(len(s.tx), 2)
        self.assertEqual(len(engine.normalise(self.remote())["tables"]["Transactions"]), 2)

    def test_same_day_order_is_shared(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        engine.put_row(ds, "Transactions", {"Date": "2026-07-01", "Stock": "ABUK", "Type": "BUY", "Quantity": "10", "Price": "10"}, now=1_000)
        engine.put_row(ds, "Transactions", {"Date": "2026-07-01", "Stock": "ABUK", "Type": "SELL", "Quantity": "10", "Price": "12"}, now=2_000)
        self.save_remote(ds)
        syncer.sync(self.path)
        s = core.Store()
        self.assertIsNone(s.error)
        self.assertEqual(self.numbers(s), self.numbers(engine.MemStore(self.remote())))
        abuk = [r["Type"] for r in s.tx if r["Stock"] == "ABUK"]
        self.assertEqual(abuk, ["BUY", "SELL"])

    def test_dropbox_conflicted_copy_is_absorbed(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        engine.put_row(ds, "CashFlows", {"Date": "2026-08-01", "Type": "DEPOSIT", "Amount": 1234})
        with open(os.path.join(self.drop, "portfolio_sync (Ahmed's conflicted copy 2026-08-01).json"), "w") as f:
            json.dump(ds, f)
        syncer.sync(self.path)
        self.assertTrue(any(r["Amount"] == 1234 for r in core.Store().cf))
        self.assertFalse([f for f in os.listdir(self.drop) if "conflicted" in f])

    def test_engine_validation_matches_desktop_rules(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        with self.assertRaises(ValueError) as cm:
            engine.put_row(ds, "Transactions", {"Date": "2026-04-01", "Stock": "COMI", "Type": "SELL", "Quantity": "999", "Price": "70"})
        self.assertIn("exceeds", str(cm.exception))
        with self.assertRaises(ValueError):
            engine.put_row(ds, "Gold", {"Date": "2026-04-01", "Type": "SELL", "Karat": 24, "Grams": 1, "Price": 5000})
        sess = engine.Session(json.dumps(ds))
        bad = json.loads(sess.apply(json.dumps({"kind": "row", "table": "Clouds", "data": {"Date": "x", "Type": "DEPOSIT", "Amount": 5}})))
        self.assertFalse(bad["ok"])
        ok = json.loads(sess.apply(json.dumps({"kind": "row", "table": "Clouds", "data": {"Date": "2026-04-01", "Type": "DEPOSIT", "Amount": 5}})))
        self.assertTrue(ok["ok"])
        self.assertIn("dashboard", json.loads(sess.state()))

    def test_settings_roundtrip(self):
        syncer.sync(self.path)
        ds = engine.normalise(self.remote())
        engine.set_setting(ds, "clouds_annual_rate", 15.0)
        engine.set_setting(ds, "currency", "USD")
        self.save_remote(ds)
        syncer.sync(self.path)
        s = core.load_settings()
        self.assertEqual((s["clouds_annual_rate"], s["currency"]), (15.0, "USD"))


if __name__ == "__main__":
    unittest.main()
