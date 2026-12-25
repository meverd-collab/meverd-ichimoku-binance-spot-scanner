import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from ichimoku_scanner.aggregate_spot_scans import (
    deduplicate,
    read_qualified_rows,
    write_combined_report,
)


class AggregateSpotScansTests(unittest.TestCase):
    def _source_workbook(self, path: Path, symbol_header: str = "Pair") -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "Qualified_Signals"
        ws.append([
            symbol_header, "Base_Asset", "Quote_Asset", "Category", "Direction",
            "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open",
            "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit",
            "State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N",
        ])
        ws.append([
            "BTCUSDT", "BTC", "USDT", "Ichi Buy", "BUY", 55.0, 20, 11, 9, 0,
            0, "2026-12-22T00:00:00+00:00", 90000, 89000, 93000, "OPEN", 60.0, 10,
        ])
        wb.save(path)

    def test_reads_pair_and_bitpin_symbol_headers(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            standard = root / "standard.xlsx"
            bitpin = root / "bitpin.xlsx"
            self._source_workbook(standard)
            self._source_workbook(bitpin, "Bitpin_Symbol")
            self.assertEqual(read_qualified_rows(standard, "Tabdeal")[0]["Symbol"], "BTCUSDT")
            self.assertEqual(read_qualified_rows(bitpin, "Bitpin")[0]["Symbol"], "BTCUSDT")
            bit24 = root / "bit24.xlsx"
            self._source_workbook(bit24, "Bit24_Symbol")
            self.assertEqual(read_qualified_rows(bit24, "Bit24")[0]["Symbol"], "BTCUSDT")
            kifpool = root / "kifpool.xlsx"
            self._source_workbook(kifpool, "Kifpool_Symbol")
            self.assertEqual(read_qualified_rows(kifpool, "Kifpool")[0]["Symbol"], "BTCUSDT")

    def test_deduplicates_only_same_exchange_signal(self):
        row = {
            "Source_Exchange": "Tabdeal", "Symbol": "BTCUSDT", "Category": "Ichi Buy",
            "Direction": "BUY", "Signal_Time_UTC": "2026-12-22T00:00:00+00:00",
        }
        self.assertEqual(len(deduplicate([row, dict(row)])), 1)
        other_exchange = dict(row, Source_Exchange="Bitpin")
        self.assertEqual(len(deduplicate([row, other_exchange])), 2)

    def test_output_contains_exactly_one_sheet_and_header_when_empty(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "combined.xlsx"
            write_combined_report([], path)
            wb = load_workbook(path, read_only=True)
            self.assertEqual(wb.sheetnames, ["Confirmed_Signals"])
            self.assertEqual(wb["Confirmed_Signals"].max_row, 1)
            self.assertEqual(wb["Confirmed_Signals"]["A1"].value, "Source_Exchange")
            wb.close()


if __name__ == "__main__":
    unittest.main()
