"""Unit tests for tracker_core.py  ->  run:  py -m unittest test_core -v"""
import os
import sys
import shutil
import tempfile
import unittest
from unittest import mock
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import tracker_core as core


def E(i, date, stock, typ, qty=0, price=0, invoice=0, ratio=""):
    return {"id": i, "date": datetime.strptime(date, "%Y-%m-%d"), "stock": stock, "type": typ,
            "qty": qty, "price": price, "invoice": invoice, "ratio": ratio}


class CalcTests(unittest.TestCase):
    def test_average_cost_and_realized(self):
        st, res = core.calc_entries([
            E(2, "2026-01-01", "ABC", "BUY", 100, 10, 1000),
            E(3, "2026-02-01", "ABC", "BUY", 100, 20, 2000),     # avg = 15
            E(4, "2026-03-01", "ABC", "SELL", 50, 30, 1500),     # basis 750 -> +750
        ])
        s = st["ABC"]
        self.assertAlmostEqual(s["shares"], 150)
        self.assertAlmostEqual(s["cost"], 2250)
        self.assertAlmostEqual(s["realized"], 750)
        self.assertAlmostEqual(res[3]["Avg Cost After"], 15)
        self.assertAlmostEqual(res[4]["Realized Gain/Loss"], 750)

    def test_full_sell_resets_cost(self):
        st, _ = core.calc_entries([E(2, "2026-01-01", "X", "BUY", 10, 5, 50),
                                   E(3, "2026-01-02", "X", "SELL", 10, 6, 60)])
        self.assertEqual(st["X"]["shares"], 0.0)
        self.assertEqual(st["X"]["cost"], 0.0)
        self.assertAlmostEqual(st["X"]["realized"], 10)

    def test_oversell_rejected(self):
        with self.assertRaises(ValueError):
            core.calc_entries([E(2, "2026-01-01", "X", "BUY", 10, 5, 50),
                               E(3, "2026-01-02", "X", "SELL", 11, 6, 66)])

    def test_sell_before_buy_by_date_rejected(self):
        with self.assertRaises(ValueError):
            core.calc_entries([E(2, "2026-02-01", "X", "BUY", 10, 5, 50),
                               E(3, "2026-01-01", "X", "SELL", 5, 6, 30)])

    def test_split_bonus_rights_dividend(self):
        st, _ = core.calc_entries([
            E(2, "2026-01-01", "A", "BUY", 100, 10, 1000),
            E(3, "2026-02-01", "A", "SPLIT", ratio="2:1"),       # 200 shares, avg 5
            E(4, "2026-03-01", "A", "BONUS", 20),                # 220 shares, cost same
            E(5, "2026-04-01", "A", "RIGHTS", 30, 6, 180),       # 250 shares, cost 1180
            E(6, "2026-05-01", "A", "CASH DIVIDEND", invoice=75),
        ])
        s = st["A"]
        self.assertAlmostEqual(s["shares"], 250)
        self.assertAlmostEqual(s["cost"], 1180)
        self.assertAlmostEqual(s["dividends"], 75)
        self.assertAlmostEqual(s["invested"], 1180)

    def test_reverse_split(self):
        st, _ = core.calc_entries([E(2, "2026-01-01", "A", "BUY", 100, 1, 100),
                                   E(3, "2026-02-01", "A", "SPLIT", ratio="1:2")])
        self.assertAlmostEqual(st["A"]["shares"], 50)

    def test_simulate_edit_and_delete(self):
        rows = [
            {"_row": 2, "Date": "2026-01-01", "Stock": "X", "Type": "BUY", "Quantity": 10, "Price": 5, "Invoice Total": 50},
            {"_row": 3, "Date": "2026-01-02", "Stock": "X", "Type": "SELL", "Quantity": 10, "Price": 6, "Invoice Total": 60},
        ]
        # new SELL of 1 more share is invalid
        bad = {"Date": "2026-01-03", "Stock": "X", "Type": "SELL", "Quantity": 1, "Price": 6, "Invoice Total": 6}
        with self.assertRaises(ValueError):
            core.simulate(rows, new_data=bad)
        # deleting the BUY would orphan the SELL
        with self.assertRaises(ValueError):
            core.simulate(rows, delete_row=2)
        # editing the SELL down to 5 is fine
        ok = {"Date": "2026-01-02", "Stock": "X", "Type": "SELL", "Quantity": 5, "Price": 6, "Invoice Total": 30}
        state, _ = core.simulate(rows, new_data=ok, replace_row=3)
        self.assertAlmostEqual(state["X"]["shares"], 5)


class AnalyticsTests(unittest.TestCase):
    def test_xirr_simple(self):
        r = core.xirr([(datetime(2025, 1, 1), -1000), (datetime(2026, 1, 1), 1100)])
        self.assertAlmostEqual(r, 0.10, places=3)

    def test_xirr_none_when_one_sided(self):
        self.assertIsNone(core.xirr([(datetime(2025, 1, 1), -1000)]))

    def test_cash_effect_and_fees(self):
        rows = [{"Type": "BUY", "Invoice Total": 1000, "Fees": 5},
                {"Type": "SELL", "Invoice Total": 600, "Fees": 3},
                {"Type": "CASH DIVIDEND", "Invoice Total": 50}]
        self.assertAlmostEqual(core.cash_effect(rows), -350)
        self.assertAlmostEqual(core.total_fees(rows), 8)

    def test_calc_fee(self):
        preset = {"name": "B", "commission_pct": 0.15, "min_fee": 5, "other_pct": 0.05, "fixed": 1}
        self.assertAlmostEqual(core.calc_fee(preset, "BUY", 100, 10), 5 + 0.5 + 1)   # 1000: 1.5 -> min 5
        self.assertAlmostEqual(core.calc_fee(preset, "SELL", 1000, 10), 15 + 5 + 1)
        self.assertIsNone(core.calc_fee({"name": "Manual"}, "BUY", 1, 1))
        self.assertIsNone(core.calc_fee(preset, "CASH DIVIDEND", 1, 1))

    def test_validate_fee_in_invoice(self):
        buy = core.validate_tx({"Date": "2026-01-01", "Stock": "x", "Type": "BUY", "Quantity": "10",
                                "Price": "5", "Fees": "2", "Invoice Total": ""})
        self.assertAlmostEqual(buy["Invoice Total"], 52)
        sell = core.validate_tx({"Date": "2026-01-01", "Stock": "x", "Type": "SELL", "Quantity": "10",
                                 "Price": "5", "Fees": "2", "Invoice Total": ""})
        self.assertAlmostEqual(sell["Invoice Total"], 48)

    def test_trade_stats_and_holding(self):
        rows = [
            {"_row": 2, "Date": "2026-01-01", "Stock": "A", "Type": "BUY", "Quantity": 10, "Price": 10, "Invoice Total": 100},
            {"_row": 3, "Date": "2026-01-11", "Stock": "A", "Type": "SELL", "Quantity": 5, "Price": 14, "Invoice Total": 70,
             "Realized Gain/Loss": 20},
            {"_row": 4, "Date": "2026-01-21", "Stock": "A", "Type": "SELL", "Quantity": 5, "Price": 8, "Invoice Total": 40,
             "Realized Gain/Loss": -10},
        ]
        stats, trades = core.trade_stats(rows)
        self.assertEqual(stats["count"], 2)
        self.assertEqual(stats["wins"], 1)
        self.assertAlmostEqual(stats["win_rate"], 0.5)
        self.assertAlmostEqual(stats["profit_factor"], 2.0)
        self.assertAlmostEqual(trades[0]["hold"], 10)
        self.assertAlmostEqual(trades[1]["hold"], 20)

    def test_concentration_and_alerts(self):
        hold = [{"Open": True, "Stock": "A", "Value": 800.0, "Cost": 1},
                {"Open": True, "Stock": "B", "Value": 200.0, "Cost": 1}]
        self.assertEqual([s for s, _ in core.concentration(hold, 30)], ["A"])
        alerts = core.price_alerts({"A": {"price": 12, "target": 10, "stop": None},
                                    "B": {"price": 3, "target": None, "stop": 5}}, {"A", "B"})
        self.assertEqual({(a[0], a[1]) for a in alerts}, {("A", "TARGET"), ("B", "STOP")})


class StoreTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        core.APP_DIR = self.tmp
        core.EXCEL_FILE = os.path.join(self.tmp, "portfolio.xlsx")
        core.SETTINGS_FILE = os.path.join(self.tmp, "settings.json")
        core.ensure_file()
        self.store = core.Store()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def tx(self, date, typ, qty, price, fees=0, stock="ABC"):
        return core.validate_tx({"Date": date, "Stock": stock, "Type": typ, "Quantity": str(qty),
                                 "Price": str(price), "Fees": str(fees), "Invoice Total": ""})

    def test_roundtrip_undo_and_validation(self):
        s = self.store
        s.write_tx("Transactions", None, self.tx("2026-01-01", "BUY", 100, 10, 5))
        s.write_tx("Transactions", None, self.tx("2026-02-01", "SELL", 40, 12, 3))
        self.assertAlmostEqual(s.state["ABC"]["shares"], 60)
        self.assertAlmostEqual(s.state["ABC"]["realized"], (40 * 12 - 3) - 1005 / 100 * 40)
        self.assertAlmostEqual(core.total_fees(s.tx), 8)
        # oversell is rejected BEFORE saving and leaves the file unchanged
        bad = self.tx("2026-03-01", "SELL", 500, 12)
        with self.assertRaises(ValueError):
            s.check_tx("Transactions", None, bad)
        with self.assertRaises(ValueError):
            s.write_tx("Transactions", None, bad)
        s.recalc()
        self.assertEqual(len(s.tx), 2)
        self.assertIsNone(s.error)
        # undo removes the last good write
        self.assertTrue(s.undo())
        self.assertEqual(len(s.tx), 1)

    def test_prices_cash_and_market_value(self):
        s = self.store
        s.write_simple("CashFlows", core.CF_HEADERS, None,
                       {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 5000, "Flow Type": "NORMAL", "Notes": ""})
        s.write_tx("Transactions", None, self.tx("2026-01-02", "BUY", 100, 10, 5))       # cost 1005
        s.set_prices({"ABC": {"price": 12.0, "target": 15.0}})
        self.assertAlmostEqual(s.broker_cash(), 5000 - 1005)
        h = [x for x in s.hold_rows() if x["Stock"] == "ABC"][0]
        self.assertAlmostEqual(h["Value"], 1200)
        self.assertAlmostEqual(h["Unreal"], 195)
        mv, cost, unreal, missing = core.market_summary(s.hold_rows())
        self.assertAlmostEqual(unreal, 195)
        self.assertEqual(missing, [])
        self.assertAlmostEqual(s.account_value(), 3995 + 1200)

    def test_old_workbook_without_new_columns(self):
        # simulate an old file: no Fees on Transactions, no Prices sheet
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Transactions"
        ws.append(core.TX_BASE_HEADERS + ["Action Ratio"])
        ws.append(["2026-01-01", "OLD", "BUY", 10, 5, None, None, None, None, None, None, 50, "", None, ""])
        wb.save(core.EXCEL_FILE)
        core.ensure_file()
        store = core.Store()
        self.assertIsNone(store.error)
        self.assertAlmostEqual(store.state["OLD"]["shares"], 10)
        self.assertIn("Prices", core.load_workbook(core.EXCEL_FILE).sheetnames)

    def test_csv_import_dedup(self):
        s = self.store
        s.write_tx("Transactions", None, self.tx("2026-01-01", "BUY", 100, 10))
        path = os.path.join(self.tmp, "b.csv")
        with open(path, "w", encoding="utf-8") as f:
            f.write("Date,Symbol,Side,Qty,Price,Fees\n"
                    "01/01/2026,ABC,Buy,100,10,0\n"
                    "15/01/2026,ABC,Sell,30,12,2\n"
                    "bad,ABC,Buy,1,1,0\n")
        rows, dups, errors = core.parse_broker_csv(path, s.tx)
        self.assertEqual(len(rows), 1)
        self.assertEqual(dups, 1)
        self.assertEqual(len(errors), 1)
        s.import_rows("Transactions", rows)
        self.assertAlmostEqual(s.state["ABC"]["shares"], 70)

    def test_backup_restore(self):
        s = self.store
        s.write_tx("Transactions", None, self.tx("2026-01-01", "BUY", 100, 10))
        core.ensure_file()                     # creates a backup of a 1-row file
        s.write_tx("Transactions", None, self.tx("2026-01-02", "BUY", 50, 10))
        self.assertEqual(len(s.tx), 2)
        s.restore_from(core.backups_list()[-1])
        self.assertEqual(len(s.tx), 1)


class CloudsGoldTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        core.APP_DIR = self.tmp
        core.EXCEL_FILE = os.path.join(self.tmp, "portfolio.xlsx")
        core.SETTINGS_FILE = os.path.join(self.tmp, "settings.json")
        core.ensure_file()
        self.store = core.Store()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    # ── daily compounding ──
    def test_deposit_today_earns_nothing_tomorrow_earns(self):
        today = datetime(2026, 11, 16)
        mv = [{"Date": "2026-11-16", "Type": "DEPOSIT", "Amount": 100}]
        r0 = core.daily_compound(mv, 20, today=today)
        self.assertAlmostEqual(r0["interest"], 0.0)
        self.assertAlmostEqual(r0["final"], 100.0)
        r1 = core.daily_compound(mv, 20, today=datetime(2026, 11, 17))
        self.assertAlmostEqual(r1["interest"], 100 * 0.20 / 365, places=6)      # ~0.0548
        self.assertAlmostEqual(r1["final"], 100 + 100 * 0.20 / 365, places=6)

    def test_daily_compounds_and_withdrawal_start_of_day(self):
        mv = [{"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 1000},
              {"Date": "2026-01-11", "Type": "WITHDRAW", "Amount": 1000}]
        r = core.daily_compound(mv, 10, today=datetime(2026, 1, 20))
        # principal earns on Jan 2..Jan 10 (9 days). The withdrawal on Jan 11 removes the 1000 at the start
        # of that day; the interest already earned stays and keeps compounding for Jan 11..Jan 20 (10 days).
        daily = 0.10 / 365
        leftover = 1000 * (1 + daily) ** 9 - 1000
        expected = leftover * (1 + daily) ** 10
        self.assertAlmostEqual(r["final"], expected, places=6)
        self.assertAlmostEqual(r["interest"], expected, places=6)
        # and the principal alone really did stop earning on the withdrawal day
        r_nowd = core.daily_compound(mv[:1], 10, today=datetime(2026, 1, 10))
        self.assertAlmostEqual(r_nowd["interest"], leftover, places=6)

    def test_daily_series_thinned_and_months(self):
        mv = [{"Date": "2025-01-15", "Type": "DEPOSIT", "Amount": 500}]
        r = core.daily_compound(mv, 18, today=datetime(2026, 1, 15))
        self.assertEqual(r["months_elapsed"], 12)
        self.assertLess(len(r["series"]), 40)
        self.assertEqual(r["series"][-1][0], "2026-01-15")

    def test_future_or_empty(self):
        self.assertEqual(core.daily_compound([], 20)["final"], 0.0)
        fut = [{"Date": "2099-01-01", "Type": "DEPOSIT", "Amount": 5}]
        self.assertEqual(core.daily_compound(fut, 20)["series"], [])

    # ── gold ──
    def gold_row(self, date, typ, g, p, fees=0):
        inv = g * p - fees if typ == "SELL" else g * p + fees
        return {"Date": date, "Type": typ, "Grams": g, "Price": p, "Fees": fees, "Invoice Total": inv, "Notes": ""}

    def test_recalc_gold_average_cost_and_realized(self):
        rows = [dict(self.gold_row("2026-01-01", "BUY", 10, 5000), _row=2),
                dict(self.gold_row("2026-02-01", "BUY", 10, 6000), _row=3),      # avg 5500
                dict(self.gold_row("2026-03-01", "SELL", 5, 7000, fees=100), _row=4)]
        st = core.recalc_gold(rows)
        self.assertAlmostEqual(st["grams"], 15)
        self.assertAlmostEqual(st["cost"], 15 * 5500)
        self.assertAlmostEqual(rows[2]["Realized Gain/Loss"], (5 * 7000 - 100) - 5 * 5500)
        self.assertAlmostEqual(rows[1]["Avg Cost After"], 5500)
        self.assertAlmostEqual(rows[2]["Grams Before"], 20)

    def test_gold_oversell_rejected(self):
        rows = [dict(self.gold_row("2026-01-01", "BUY", 1, 5000), _row=2),
                dict(self.gold_row("2026-01-02", "SELL", 2, 5000), _row=3)]
        with self.assertRaises(ValueError):
            core.recalc_gold(rows)

    def test_gold_summary_without_and_with_price(self):
        rows = [dict(self.gold_row("2026-01-01", "BUY", 10, 5000), _row=2)]
        s0 = core.gold_summary(rows, 0)
        self.assertAlmostEqual(s0["value"], 50000)
        self.assertAlmostEqual(s0["unreal"], 0)
        s1 = core.gold_summary(rows, 5200)
        self.assertAlmostEqual(s1["value"], 52000)
        self.assertAlmostEqual(s1["unreal"], 2000)

    def test_gold_sheet_created_roundtrip_undo_and_validation(self):
        s = self.store
        self.assertIn("Gold", core.load_workbook(core.EXCEL_FILE).sheetnames)
        s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, self.gold_row("2026-01-01", "BUY", 10, 5000))
        self.assertAlmostEqual(s.gold_state["grams"], 10)
        # computed columns are written to Excel too
        ws = core.load_workbook(core.EXCEL_FILE)["Gold"]
        h = core.headers(ws)
        self.assertAlmostEqual(ws.cell(2, h["Grams After"]).value, 10)
        bad = self.gold_row("2026-02-01", "SELL", 50, 5000)
        with self.assertRaises(ValueError):
            s.check_gold(None, bad)
        with self.assertRaises(ValueError):
            s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, bad)
        s.recalc()
        self.assertEqual(len(s.gold_rows), 1)
        self.assertIsNone(s.error)
        self.assertTrue(s.undo())
        self.assertEqual(len(s.gold_rows), 0)

    def test_gold_delete_protection(self):
        s = self.store
        s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, self.gold_row("2026-01-01", "BUY", 10, 5000))
        s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, self.gold_row("2026-02-01", "SELL", 5, 5500))
        buy = [r for r in s.gold_rows if r["Type"] == "BUY"][0]
        with self.assertRaises(ValueError):
            s.check_delete(core.GOLD_FILE_SHEET, buy["_row"])

    # ── roll-up and allocation ──
    def seed(self):
        s = self.store
        s.write_simple("CashFlows", core.CF_HEADERS, None,
                       {"Date": "2026-01-01", "Type": "DEPOSIT", "Amount": 200000, "Flow Type": "NORMAL", "Notes": ""})
        s.write_tx("Transactions", None, core.validate_tx(
            {"Date": "2026-01-02", "Stock": "ABC", "Type": "BUY", "Quantity": "100", "Price": "10", "Fees": "0", "Invoice Total": ""}))
        s.write_tx("CashBox", None, core.validate_tx(
            {"Date": "2026-01-03", "Stock": "GLDF", "Type": "BUY", "Quantity": "50", "Price": "20", "Fees": "0",
             "Invoice Total": "", "Notes": "gold fund"}))
        s.write_tx("CashBox", None, core.validate_tx(
            {"Date": "2026-01-03", "Stock": "XYZ", "Type": "BUY", "Quantity": "10", "Price": "30", "Fees": "0",
             "Invoice Total": "", "Notes": ""}))
        return s

    def test_rollup_gold_buy_moves_grand_total_not_profit(self):
        s = self.seed()
        before = core.portfolio_rollup(s)
        s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, self.gold_row("2026-02-01", "BUY", 10, 5000))
        after = core.portfolio_rollup(s)
        self.assertAlmostEqual(after["B"]["value"] - before["B"]["value"], 50000)
        self.assertAlmostEqual(after["B"]["profit"], before["B"]["profit"])           # no price set yet
        s.settings[core.GOLD_PRICE_KEY] = 5300
        priced = core.portfolio_rollup(s)
        self.assertAlmostEqual(priced["gold"]["unreal"], 3000)
        self.assertAlmostEqual(priced["B"]["profit"], before["B"]["profit"] + 3000)
        self.assertAlmostEqual(priced["true_profit"], priced["B"]["value"] - 200000)
        self.assertAlmostEqual(priced["true_pct"], priced["true_profit"] / 200000)

    def test_allocation_reclassifies_tagged_cashbox_without_double_count(self):
        s = self.seed()
        s.write_simple(core.GOLD_FILE_SHEET, core.GOLD_HEADERS, None, self.gold_row("2026-02-01", "BUY", 10, 5000))
        alloc = dict(core.asset_allocation(s))
        self.assertAlmostEqual(alloc["Stocks"], 1000)
        self.assertAlmostEqual(alloc["Cash Box"], 300)                  # XYZ only
        self.assertAlmostEqual(alloc["Gold"], 50000 + 1000)             # gold sheet + GLDF (50*20)
        self.assertAlmostEqual(sum(alloc.values()), core.portfolio_rollup(s)["B"]["value"])

    def test_set_rate_recalculates_clouds(self):
        s = self.store
        s.write_simple("Clouds", core.CLOUDS_HEADERS, None,
                       {"Date": (datetime.now().replace(day=1)).strftime("%Y-%m-%d"), "Type": "DEPOSIT",
                        "Amount": 1000, "Notes": ""})
        s.set_rate(0)
        self.assertAlmostEqual(s.clouds_interest, 0.0)
        s.set_rate(20)
        self.assertGreaterEqual(s.clouds_interest, 0.0)
        self.assertAlmostEqual(s.clouds_final, 1000 + s.clouds_interest, places=6)

    # ── gold karat pools ──
    def test_gold_karats_are_separate_pools(self):
        def r(d, typ, k, g, pr, row):
            return dict(self.gold_row(d, typ, g, pr), Karat=k, _row=row)
        rows = [r("2026-01-01", "BUY", 21, 10, 4000, 2), r("2026-01-02", "BUY", 24, 10, 5000, 3),
                r("2026-02-01", "SELL", 21, 4, 4500, 4)]
        st = core.recalc_gold(rows)
        self.assertAlmostEqual(st["pools"][21]["grams"], 6)
        self.assertAlmostEqual(st["pools"][24]["grams"], 10)
        self.assertAlmostEqual(st["realized"], 4 * 500)                 # 21k avg 4000, not mixed with 24k
        with self.assertRaises(ValueError):                              # 24k pool has 10 g, selling 11 of 24k fails
            core.recalc_gold(rows + [r("2026-03-01", "SELL", 24, 11, 5000, 5)])
        with self.assertRaises(ValueError):                              # 21k cannot be sold from 24k stock
            core.recalc_gold([r("2026-01-01", "BUY", 24, 10, 5000, 2), r("2026-01-02", "SELL", 21, 1, 4000, 3)])

    def test_gold_blank_karat_uses_default_and_value_per_karat(self):
        rows = [dict(self.gold_row("2026-01-01", "BUY", 10, 4000), _row=2),
                dict(self.gold_row("2026-01-02", "BUY", 10, 5000), Karat=24, _row=3)]
        st = core.recalc_gold(rows, default_karat=21)
        self.assertEqual(rows[0]["Karat"], 21)
        self.assertEqual(sorted(st["pools"]), [21, 24])
        g = core.gold_summary(rows, {24: 5200, 21: 4300, 18: 0}, 21)
        self.assertAlmostEqual(g["value"], 10 * 4300 + 10 * 5200)
        self.assertAlmostEqual(g["unreal"], 3000 + 2000)
        self.assertEqual([b["karat"] for b in g["by_karat"]], [24, 21])
        g2 = core.gold_summary(rows, {24: 5200}, 21)                      # 21k price derived from 24k
        self.assertAlmostEqual(g2["value"], 10 * 5200 * 21 / 24 + 10 * 5200)



class PriceSourceTests(unittest.TestCase):
    STOOQ_OK = "Symbol,Date,Time,Open,High,Low,Close,Volume\nCOMI.CA,2026-11-16,17:00:00,80,82,79,81.5,1000\n"
    STOOQ_ND = "Symbol,Date,Time,Open,High,Low,Close,Volume\nZZZ.CA,N/D,N/D,N/D,N/D,N/D,N/D,N/D\n"

    def patch_http(self, fn):
        from unittest import mock
        p = mock.patch.object(core, "http_get", fn)
        p.start()
        self.addCleanup(p.stop)

    def patch_yahoo(self, table):
        from unittest import mock
        calls = []

        def fake(symbol):
            calls.append(symbol)
            if symbol not in table:
                raise ValueError("no data")
            return table[symbol]
        p = mock.patch.object(core, "_yahoo_last", fake)
        p.start()
        self.addCleanup(p.stop)
        return calls

    # ── parsers ──
    def test_parse_json_path_list_and_dict(self):
        text = '{"chart": {"result": [{"meta": {"regularMarketPrice": 82.4}}]}}'
        self.assertAlmostEqual(core.parse_price(text, "json", "chart.result.0.meta.regularMarketPrice"), 82.4)
        self.assertAlmostEqual(core.parse_price("12.5", "json", ""), 12.5)
        with self.assertRaises(Exception):
            core.parse_price(text, "json", "chart.nope")

    def test_parse_csv_newest_row_and_column(self):
        text = "Date,Open,Close\n2026-11-16,1,10\n2026-11-14,1,9\n"          # newest first
        self.assertAlmostEqual(core.parse_price(text, "csv", "Close"), 10)
        text2 = "Date,Close\n2026-11-14,9\n2026-11-16,10\n"                  # oldest first
        self.assertAlmostEqual(core.parse_price(text2, "csv", ""), 10)
        with self.assertRaises(ValueError):
            core.parse_price(text, "csv", "Nope")

    def test_parse_text_regex_and_rejects_junk(self):
        self.assertAlmostEqual(core.parse_price("Last: 1,234.50 EGP", "text", ""), 1234.5)
        self.assertAlmostEqual(core.parse_price("price=77.7;", "text", r"price=([0-9.]+)"), 77.7)
        for bad in ("N/D", "nan", "0", "-3"):
            with self.assertRaises(ValueError):
                core.parse_price(bad, "text", r"(.+)")
        with self.assertRaises(ValueError):
            core.parse_price("x", "xml", "")

    # ── stock sources ──
    def test_stooq_source(self):
        seen = []

        def fake(url, timeout=15):
            seen.append(url)
            return self.STOOQ_ND if "zzz" in url else self.STOOQ_OK
        self.patch_http(fake)
        got, problems = core.fetch_prices(["COMI", "ZZZ"], {"price_source": "stooq", "stooq_suffix": ".ca"})
        self.assertAlmostEqual(got["COMI"], 81.5)
        self.assertEqual(len(problems), 1)
        self.assertIn("ZZZ", problems[0])
        self.assertTrue(any("s=comi.ca" in u for u in seen))

    def test_yahoo_source_applies_suffix_and_old_call_style(self):
        calls = self.patch_yahoo({"COMI.CA": 82.0})
        got, problems = core.fetch_prices(["COMI", "NOPE"], {"price_source": "yahoo", "price_suffix": ".CA"})
        self.assertEqual(got, {"COMI": 82.0})
        self.assertEqual(len(problems), 1)
        self.assertEqual(calls, ["COMI.CA", "NOPE.CA"])
        got2, _ = core.fetch_prices(["COMI"], ".CA")                  # old call style still works
        self.assertEqual(got2, {"COMI": 82.0})

    def test_custom_source(self):
        seen = []

        def fake(url, timeout=15):
            seen.append(url)
            return '{"data": {"price": "55.25"}}'
        self.patch_http(fake)
        s = {"price_source": "custom", "custom_url": "https://example.org/q/{symbol_lower}?x={suffix}",
             "custom_format": "json", "custom_path": "data.price", "price_suffix": ".CA"}
        got, problems = core.fetch_prices(["COMI"], s)
        self.assertAlmostEqual(got["COMI"], 55.25)
        self.assertEqual(seen, ["https://example.org/q/comi?x=.CA"])
        for bad in ({"custom_url": ""}, {"custom_url": "ftp://x/{symbol}"}):
            with self.assertRaises(RuntimeError):
                core.fetch_prices(["COMI"], dict(s, **bad))

    def test_unknown_source(self):
        with self.assertRaises(RuntimeError):
            core.fetch_prices(["A"], {"price_source": "nope"})

    @unittest.skipIf(__import__("importlib").util.find_spec("yfinance"), "yfinance is installed here")
    def test_yahoo_missing_package_message(self):
        with self.assertRaises(RuntimeError) as cm:
            core.fetch_prices(["COMI"], {"price_source": "yahoo"})
        self.assertIn("yfinance", str(cm.exception))

    # ── gold ──
    def test_gold_yahoo_math_and_karat(self):
        self.patch_yahoo({"GC=F": 2000.0, "EGP=X": 50.0})
        price24, note = core.fetch_gold_price({"price_source": "yahoo", "gold_karat": 24})
        self.assertAlmostEqual(price24, round(2000 * 50 / 31.1034768, 2))
        price21, _ = core.fetch_gold_price({"price_source": "yahoo", "gold_karat": 21})
        self.assertAlmostEqual(price21, round(2000 * 50 / 31.1034768 * 21 / 24, 2))
        bad_karat, _ = core.fetch_gold_price({"price_source": "yahoo", "gold_karat": 99})
        self.assertAlmostEqual(bad_karat, price24)

    def test_gold_yahoo_missing_data(self):
        self.patch_yahoo({"GC=F": 2000.0})
        with self.assertRaises(ValueError):
            core.fetch_gold_price({"price_source": "yahoo"})

    def test_gold_stooq(self):
        def fake(url, timeout=15):
            val = "2000" if "xauusd" in url else "50"
            return f"Symbol,Date,Time,Open,High,Low,Close,Volume\nX,2026-11-16,17:00,1,1,1,{val},1\n"
        self.patch_http(fake)
        price, _ = core.fetch_gold_price({"price_source": "stooq", "gold_karat": 21})
        self.assertAlmostEqual(price, round(2000 * 50 / 31.1034768 * 21 / 24, 2))

    def test_gold_custom_is_price_per_gram_directly(self):
        self.patch_http(lambda url, timeout=15: "Price: 4,100.5 EGP")
        price, note = core.fetch_gold_price({"price_source": "custom", "custom_gold_url": "https://x/gold?k={karat}",
                                             "custom_format": "text", "custom_path": ""})
        self.assertAlmostEqual(price, 4100.5)
        with self.assertRaises(RuntimeError):
            core.fetch_gold_price({"price_source": "custom", "custom_gold_url": ""})

    def test_gold_all_karats_from_spot(self):
        self.patch_yahoo({"GC=F": 2000.0, "EGP=X": 50.0})
        out, _ = core.fetch_gold_all({"price_source": "yahoo"})
        b = 2000 * 50 / 31.1034768
        for k in (24, 21, 18):
            self.assertAlmostEqual(out[k], round(b * k / 24, 2))

    def test_gold_all_custom_one_request_per_karat(self):
        seen = []

        def fake(url, timeout=15):
            seen.append(url)
            return {"24": "5000", "21": "4375", "18": "3750"}[url.rsplit("=", 1)[1]]
        self.patch_http(fake)
        s = {"price_source": "mubasher", "mubasher_gold_url": "https://x/g?k={karat}", "mubasher_format": "json"}
        out, _ = core.fetch_gold_all(s)
        self.assertEqual(out, {24: 5000.0, 21: 4375.0, 18: 3750.0})
        self.assertEqual(len(seen), 3)

    def test_gold_all_custom_single_url_derives_others(self):
        self.patch_http(lambda url, timeout=15: "4375")
        s = {"price_source": "egx", "egx_gold_url": "https://x/g", "egx_format": "json", "gold_karat": 21}
        out, _ = core.fetch_gold_all(s)
        self.assertEqual(out[21], 4375.0)
        self.assertEqual(out[24], 5000.0)
        self.assertEqual(out[18], 3750.0)

    def test_gold_price_table_edit_and_derive(self):
        st = {"gold_karat": 21, "gold_prices": {"24": 0, "21": 0, "18": 0}, "gold_price": 0}
        full = core.set_gold_prices(st, {24: 0, 21: 4375, 18: 0}, "2026-11-23")
        self.assertEqual(full, {24: 5000.0, 21: 4375.0, 18: 3750.0})
        self.assertEqual(st["gold_price"], 4375.0)                  # valuation uses the karat you hold
        core.set_gold_prices(st, {24: 5000, 21: 4400, 18: 3700})
        self.assertEqual(st["gold_prices"]["21"], 4400.0)
        st["gold_karat"] = 18
        core.sync_gold_price(st)
        self.assertEqual(st["gold_price"], 3700.0)
        with self.assertRaises(ValueError):
            core.set_gold_prices(st, {24: -1})
        old = {"gold_karat": 21, "gold_price": 4200.0}               # settings from before this feature
        self.assertEqual(core.gold_price_table(old)[21], 4200.0)
        self.assertAlmostEqual(core.gold_price_table(old)[24], 4800.0)

    # ── Mubasher / EGX / THNDR style sources, fallback, auto-detect ──
    def test_named_site_source_uses_its_own_profile(self):
        seen = []

        def fake(url, timeout=15):
            seen.append(url)
            return '<span class="last">Last price: 1,082.40</span>'
        self.patch_http(fake)
        s = {"price_source": "mubasher", "mubasher_url": "https://m.example/{symbol}", "mubasher_format": "text",
             "mubasher_path": r"Last price: ([\d,.]+)", "custom_url": "https://WRONG/{symbol}"}
        got, problems = core.fetch_prices(["COMI"], s)
        self.assertAlmostEqual(got["COMI"], 1082.4)
        self.assertEqual(seen, ["https://m.example/COMI"])
        with self.assertRaises(RuntimeError):
            core.fetch_prices(["COMI"], {"price_source": "thndr"})      # no URL saved for THNDR

    def test_fallback_source_fills_missing_symbols(self):
        def fake(url, timeout=15):
            if "comi" in url:
                raise OSError("boom")
            return "12.5"
        self.patch_http(fake)
        self.patch_yahoo({"COMI.CA": 82.0})
        s = {"price_source": "egx", "egx_url": "https://e/{symbol_lower}", "egx_format": "json",
             "fallback_source": "yahoo", "price_suffix": ".CA"}
        got, problems = core.fetch_prices(["COMI", "ABUK"], s)
        self.assertEqual(got, {"COMI": 82.0, "ABUK": 12.5})
        self.assertEqual(problems, [])
        # fallback not configured properly -> main results kept, note added
        s2 = dict(s, fallback_source="thndr")
        got2, problems2 = core.fetch_prices(["COMI", "ABUK"], s2)
        self.assertEqual(got2, {"ABUK": 12.5})
        self.assertTrue(any("COMI" in p for p in problems2))

    def test_detect_price_spec_json_and_html(self):
        spec = core.detect_price_spec('{"a": [{"x": 1}, {"price": "82.40"}]}', 82.4)
        self.assertEqual(spec[:2], ("json", "a.1.price"))
        html = '<div>Open 80.1</div><div class="last">Last 1,082.40 EGP</div>'
        fmt, path, _ = core.detect_price_spec(html, 1082.4)
        self.assertEqual(fmt, "text")
        self.assertAlmostEqual(core.parse_price(html, fmt, path), 1082.4)
        html2 = html.replace("1,082.40", "1,090.00")                   # same page later, new price
        self.assertAlmostEqual(core.parse_price(html2, fmt, path), 1090.0)
        with self.assertRaises(ValueError):
            core.detect_price_spec("nothing here 5", 99.99)

class TablePageTests(unittest.TestCase):
    PAGE = ("<table><tr><td>COMI</td><td>CIB</td><td>81.25</td></tr>"
            "<tr><td>ETEL</td><td>Telecom Egypt</td><td>1,234.50</td></tr></table>")

    def test_table_page_one_fetch_many_stocks(self):
        calls = []
        def fake(url, timeout=15):
            calls.append(url); return self.PAGE
        with mock.patch.object(core, "http_get", fake):
            got, bad = core.fetch_prices(["COMI", "ETEL", "NOPE"], {"price_source": "egx", "egx_url": "https://x.test/prices",
                                                                  "egx_format": "text", "egx_path": ""})
        self.assertEqual(got, {"COMI": 81.25, "ETEL": 1234.5})
        self.assertEqual(len(calls), 1)
        self.assertTrue(any("NOPE" in str(b) for b in (bad if isinstance(bad, (list, dict)) else [bad])))

    def test_table_page_json_and_regex(self):
        j = '{"rows":[{"symbol":"COMI","last":"81.5"},{"symbol":"ETEL","close":30.1}]}'
        self.assertEqual(core.parse_table_price(j, "ETEL", "json"), 30.1)
        self.assertEqual(core.parse_table_price(self.PAGE, "COMI", "text", r"{symbol}\D+([\d.]+)"), 81.25)

    def test_held_cost(self):
        st = {"A": {"shares": 10, "cost": 500.0}, "B": {"shares": 0, "cost": 0.0}, "C": {"shares": 5, "cost": 100.0}}
        self.assertEqual(core.held_cost(st), 600.0)


class NamesNewsTests(unittest.TestCase):
    def test_catalog(self):
        st = {}
        self.assertIn("Telecom", core.catalog_name(st, "etel"))
        self.assertTrue(core.catalog_set(st, "etel", "My Telecom"))
        self.assertEqual(core.catalog_name(st, "ETEL"), "My Telecom")
        self.assertFalse(core.catalog_set(st, "ETEL", "My Telecom"))
        self.assertEqual(core.catalog_import_text(st, "FUND1, Some Fund, fund\nbad line\nX2;Other"), 2)
        self.assertEqual(core.catalog_type(st, "FUND1"), "fund")
        self.assertEqual(core.catalog_name(st, "NOPE"), "")

    def test_sources_per_category(self):
        s = {"price_source": "egx", "source_gold": "yahoo", "source_cashbox": "custom"}
        self.assertEqual(core.source_for(s, "stocks"), "egx")
        self.assertEqual(core.source_for(s, "gold"), "yahoo")
        self.assertEqual(core.source_for(s, "cashbox"), "custom")
        self.assertEqual(core.source_for({"price_source": "egx", "source_gold": ""}, "gold"), "egx")

    def test_news_fallback_and_sorting(self):
        old = ("<rss><channel><item><title>Old</title><link>http://a/1</link><pubDate>Mon, 01 Jan 2024 10:00:00 GMT</pubDate></item>"
               "<item><title>New</title><link>http://a/2</link><pubDate>Tue, 02 Jan 2024 10:00:00 GMT</pubDate>"
               "<description>&lt;b&gt;Profit&lt;/b&gt; rose</description></item></channel></rss>")
        calls = []
        def fake(u, timeout=15, headers=None):
            calls.append(u)
            return old if "arabfinance" in u else "<rss><channel></channel></rss>"
        with mock.patch.object(core, "http_get", fake):
            got = core.fetch_news("Telecom Egypt", "ETEL", "mubasher.info", 5, True)
            self.assertEqual([g["title"] for g in got], ["New", "Old"])
            self.assertEqual(got[0]["summary"], "Profit rose")
            self.assertGreater(len(calls), 2)
            calls.clear()
            self.assertEqual(core.fetch_news("Telecom Egypt", "ETEL", "mubasher.info", 5, False), [])

    def test_news(self):
        url = core.news_page_url("Telecom Egypt", "ETEL", "mubasher.info, https://www.egx.com.eg/")
        self.assertIn("site%3Amubasher.info", url)
        self.assertIn("site%3Awww.egx.com.eg", url)
        rss = ("<rss><channel><item><title>ETEL profit up</title><link>http://a/1</link><pubDate>x</pubDate>"
               "<source>Mubasher</source></item><item><title></title><link>http://a/2</link></item></channel></rss>")
        got = core.parse_news_rss(rss)
        self.assertEqual(got[0]["title"], "ETEL profit up")
        self.assertEqual(len(got), 1)
        with mock.patch.object(core, "http_get", lambda u, timeout=15: rss):
            self.assertEqual(len(core.fetch_news("Telecom Egypt", "ETEL", "mubasher.info")), 1)


if __name__ == "__main__":
    unittest.main()
