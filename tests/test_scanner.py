import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from ichimoku_scanner import scanner


def kline(open_time, close_time, close="100"):
    return [open_time, "99", "101", "98", close, "10", close_time,
            "1000", 1, "5", "500", "0"]


class ReadBasesTests(unittest.TestCase):
    def test_reads_selected_symbol_file_from_environment(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"kifpool_symbols.txt"
            path.write_text("# test list\nBTC\nETHUSDT\n",encoding="utf-8")
            with patch.dict(scanner.os.environ,{"SYMBOL_FILE":str(path)}):
                self.assertEqual(scanner.read_bases(),["BTC","ETH"])


    def test_reads_total_list_with_exchange_and_filters_invalid_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"total_symbols.txt"
            path.write_text("BTC\tKif pol\nETH\ttabdil\nAAVEicon\ttabdil\nBAD\tbit 117\nGRAM(PREV. TONCOIN)\ttabdil\nOIL(USOON)\tKif pol\n",encoding="utf-8")
            with patch.dict(scanner.os.environ,{"SYMBOL_FILE":str(path)}):
                self.assertEqual(scanner.read_symbol_records(),[("BTC","Kif pol"),("ETH","tabdil"),("AAVEICON","tabdil"),("BAD","bit 117"),("GRAM","tabdil"),("OIL","Kif pol")])


    def test_total_list_header_is_ignored_case_insensitively(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"total_symbols.tsv"
            path.write_text(
                "SYMBOL\tEXCHANGE\nBTC\tKif pol\nETH\ttabdil\n",
                encoding="utf-8",
            )
            with patch.dict(scanner.os.environ,{"SYMBOL_FILE":str(path)}):
                self.assertEqual(
                    scanner.read_symbol_records(),
                    [("BTC","Kif pol"),("ETH","tabdil")],
                )

    def test_total_list_duplicate_base_across_exchanges_is_scanned_once_and_labels_are_preserved(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"total_symbols.tsv"
            path.write_text(
                "symbol\texchange\nGRAM(prev. Toncoin)\ttabdil\nGRAM\tKif pol\nBTC\tKif pol\n",
                encoding="utf-8",
            )
            with patch.dict(scanner.os.environ,{"SYMBOL_FILE":str(path)}):
                self.assertEqual(
                    scanner.read_symbol_records(),
                    [("GRAM","tabdil; Kif pol"),("BTC","Kif pol")],
                )

    def test_tabdil_leverag100_universe_is_clean_and_unique(self):
        path = scanner.ROOT / "data/input/tabdil_leverag100.txt"
        with patch.dict(scanner.os.environ, {"SYMBOL_FILE":str(path)}):
            bases = scanner.read_bases()
        self.assertGreater(len(bases), 100)
        self.assertEqual(len(bases), len(set(bases)))
        self.assertIn("BTC", bases)
        self.assertIn("ETH", bases)
        self.assertIn("AAVE", bases)
        self.assertIn("XRP", bases)
        self.assertFalse(any(value.endswith("ICON") for value in bases))


class FetchDailyHistoryTests(unittest.TestCase):
    def test_fetches_one_older_bar_when_1000_rows_include_forming_bar(self):
        # 999 closed + one forming bar in the latest-1000 response.
        raw = [kline(i * 100, i * 100 + 50) for i in range(999)]
        raw.append(kline(99900, 200000))
        older = [kline(-100, -50)]
        with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":"1000"}):
            with patch.object(scanner, "http_json", side_effect=[raw, older]) as mocked:
                result = scanner.fetch_daily_history("TESTUSDT", server_time=150000)
        self.assertEqual(result["closed_bars_available"], 1000)
        self.assertEqual(result["closed_bars_used"], 1000)
        self.assertTrue(result["history_capped_at_requested_limit"])
        self.assertTrue(result["current_bar_available"])
        self.assertEqual(len(result["candles"]), 1001)
        self.assertEqual(mocked.call_count, 2)
        self.assertEqual(mocked.call_args_list[1].args[0], "/api/v3/klines")
        self.assertEqual(mocked.call_args_list[1].args[1]["limit"], 1)

    def test_missing_current_bar_is_reported_without_inventing_one(self):
        raw = [kline(i * 100, i * 100 + 50) for i in range(999)]
        with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":"1000"}):
            with patch.object(scanner, "http_json", return_value=raw):
                result = scanner.fetch_daily_history("TESTUSDT", server_time=200000)
        self.assertEqual(result["closed_bars_available"], 999)
        self.assertFalse(result["current_bar_available"])
        self.assertEqual(len(result["candles"]), 999)

    def test_optional_older_bar_failure_keeps_999_closed_bars_and_current(self):
        raw = [kline(i * 100, i * 100 + 50) for i in range(999)]
        raw.append(kline(99900, 200000))
        with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":"1000"}):
            with patch.object(scanner, "http_json", side_effect=[raw, RuntimeError("older request failed")]):
                result = scanner.fetch_daily_history("TESTUSDT", server_time=150000)
        self.assertEqual(result["closed_bars_available"], 999)
        self.assertTrue(result["current_bar_available"])
        self.assertEqual(len(result["candles"]), 1000)

    def test_close_time_equal_to_server_time_is_forming_not_closed(self):
        raw = [kline(0, 999), kline(1000, 1000), kline(2000, 2001)]
        with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":"200"}):
            with patch.object(scanner, "http_json", return_value=raw):
                result = scanner.fetch_daily_history("TESTUSDT", server_time=1000)
        self.assertEqual(result["closed_bars_available"], 1)
        self.assertTrue(result["current_bar_available"])
        self.assertEqual(len(result["candles"]), 2)

    def test_paginates_to_2000_closed_bars_and_keeps_current_bar(self):
        recent = [kline(i * 100, i * 100 + 50) for i in range(999)]
        recent.append(kline(99900, 200000))
        older_page = [kline(-100000 - i * 100, -99950 - i * 100) for i in range(1000)]
        oldest_page = [kline(-200000, -199950)]
        with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":"2000"}):
            with patch.object(scanner, "http_json", side_effect=[recent, older_page, oldest_page]) as mocked:
                result = scanner.fetch_daily_history("TESTUSDT", server_time=150000)
        self.assertEqual(result["closed_bars_available"], 2000)
        self.assertEqual(result["closed_bars_used"], 2000)
        self.assertTrue(result["history_capped_at_requested_limit"])
        self.assertTrue(result["current_bar_available"])
        self.assertEqual(len(result["candles"]), 2001)
        self.assertEqual(mocked.call_count, 3)
        self.assertEqual(mocked.call_args_list[1].args[1]["limit"], 1000)
        self.assertEqual(mocked.call_args_list[2].args[1]["limit"], 1)

    def test_candle_limit_defaults_to_2000_and_rejects_out_of_range(self):
        with patch.dict(scanner.os.environ, {}, clear=True):
            self.assertEqual(scanner.get_candle_limit(), 2000)
        for value in ("199", "2001", "not-a-number"):
            with patch.dict(scanner.os.environ, {"CANDLE_LIMIT":value}):
                with self.assertRaises(ValueError):
                    scanner.get_candle_limit()


class WorkbookTests(unittest.TestCase):
    def test_workbook_headers_and_rows_match_for_all_sheets(self):
        stats = {"closed": 5, "wins": 3, "losses": 2, "open": 0,
                 "win_rate": 60.0, "gross_r": 4.0}
        categories = []
        for i in range(28):
            latest = {"bars_ago": 1, "signal_time": 1700000000000,
                      "entry": 100.0, "stop_loss": 98.0,
                      "take_profit": 104.0, "state": "TP"}
            categories.append({
                "category": f"Category {i}", "direction": "BUY" if i % 2 == 0 else "SELL",
                "all_stats": dict(stats), "traded_stats": dict(stats),
                "latest_traded_signal": latest, "qualified": i == 0,
            })
        result = {
            "symbol": "TESTUSDT", "exchange": "Kif pol", "data_status": "ANALYZED",
            "closed_bars_available": 300, "closed_bars_used": 300,
            "current_bar_available": True, "history_capped_at_requested_limit": False,
            "categories": categories,
            "signals": [{
                "symbol": "TESTUSDT", "category": "Category 0", "direction": "BUY",
                "signal_index": 10, "signal_time": 1700000000000, "bars_ago": 1,
                "entry": 100.0, "stop_loss": 98.0, "take_profit": 104.0,
                "result": 1, "traded": True, "rr": 2.0,
            }],
        }
        mapping = [["TEST", "TESTUSDT", "ANALYZED", "Signal engine evaluated",
                    300, 300, True, False, "Kif pol", "USDT"]]
        summary = {"market": "Binance Spot", "orders_placed": False}
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "report.xlsx"
            scanner.build_workbook([result], mapping, summary, path)
            wb = load_workbook(path, read_only=True, data_only=True)
            expected = {
                "Qualified_Signals": 22,
                "Recent_Signals": 19,
                "All_Symbol_Stats": 22,
                "Signal_Details": 18,
                "Symbol_Mapping": 10,
                "Run_Summary": 2,
            }
            self.assertEqual(set(wb.sheetnames), set(expected))
            for sheet, column_count in expected.items():
                ws = wb[sheet]
                self.assertEqual(ws.max_column, column_count, sheet)
                self.assertGreaterEqual(ws.max_row, 2, sheet)
            self.assertEqual(wb["All_Symbol_Stats"].max_row, 29)
            qualified_headers=[cell.value for cell in wb["Qualified_Signals"][1]]
            self.assertIn("Exchange", qualified_headers)
            self.assertEqual(wb["Qualified_Signals"].cell(2, 2).value, "Kif pol")
            self.assertIn("All_Win_Rate_At_Signal_%", qualified_headers)
            self.assertIn("Traded_Win_Rate_At_Signal_%", qualified_headers)
            self.assertEqual(wb["Symbol_Mapping"].cell(2, 1).value, "TEST")
            self.assertEqual(wb["Run_Summary"].cell(3, 1).value, "orders_placed")
            wb.close()


class BinanceMarketDiscoveryTests(unittest.TestCase):
    def test_selects_preferred_quote_and_keeps_all_active_pairs(self):
        info = {"symbols": [
            {"symbol":"ABCETH","baseAsset":"ABC","quoteAsset":"ETH","status":"TRADING","isSpotTradingAllowed":True},
            {"symbol":"ABCUSDC","baseAsset":"ABC","quoteAsset":"USDC","status":"TRADING","isSpotTradingAllowed":True},
            {"symbol":"ABCUSDT","baseAsset":"ABC","quoteAsset":"USDT","status":"TRADING","isSpotTradingAllowed":True},
            {"symbol":"ABCBTC","baseAsset":"ABC","quoteAsset":"BTC","status":"TRADING","isSpotTradingAllowed":True},
            {"symbol":"OLDUSDT","baseAsset":"OLD","quoteAsset":"USDT","status":"BREAK","isSpotTradingAllowed":False},
        ]}
        selected, all_by_base, active_by_base = scanner.build_spot_market_index(info)
        self.assertEqual(selected["ABC"]["symbol"], "ABCUSDT")
        self.assertEqual(len(active_by_base["ABC"]), 4)
        self.assertEqual(len(all_by_base["OLD"]), 1)
        self.assertNotIn("OLD", selected)

    def test_market_diagnosis_distinguishes_unlisted_and_inactive(self):
        records = [("ABC", "tabdil"), ("OLD", "Kif pol"), ("MISS", "Aban Teter")]
        info = {"symbols": [
            {"symbol":"ABCUSDC","baseAsset":"ABC","quoteAsset":"USDC","status":"TRADING","isSpotTradingAllowed":True},
            {"symbol":"OLDUSDT","baseAsset":"OLD","quoteAsset":"USDT","status":"BREAK","isSpotTradingAllowed":False},
        ]}
        rows, pairs = scanner.build_market_diagnostics(records, info)
        self.assertEqual([r[2] for r in rows], [
            "ACTIVE_SPOT_FOUND", "BASE_LISTED_NO_ACTIVE_SPOT", "BASE_NOT_LISTED"
        ])
        self.assertEqual(rows[0][3:5], ["ABCUSDC", "USDC"])
        self.assertEqual(len(pairs), 1)

    def test_usdt_asset_is_not_silently_removed_as_empty_base(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"total_symbols.tsv"
            path.write_text("symbol\\texchange\\nUSDT\\tKif pol\\nBTCUSDT\\tKif pol\\n",encoding="utf-8")
            with patch.dict(scanner.os.environ,{"SYMBOL_FILE":str(path)}):
                self.assertEqual(scanner.read_symbol_records(),[("USDT","Kif pol"),("BTC","Kif pol")])


if __name__ == "__main__":
    unittest.main()
