import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from ichimoku_scanner.daily_report_email import SCANNERS, add_status_sheet


class DailyReportEmailTests(unittest.TestCase):
    def test_only_six_active_scanners_are_scheduled(self):
        self.assertEqual(len(SCANNERS), 6)
        self.assertNotIn("Kifpool", SCANNERS)
        self.assertNotIn("Ramzinex", SCANNERS)

    def test_status_sheet_is_added_to_consolidated_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "daily.xlsx"
            wb = Workbook()
            wb.active.title = "Confirmed_Signals"
            wb.save(path)

            statuses = [{
                "exchange": "Bit24",
                "status": "SUCCESS",
                "run_id": 123,
                "conclusion": "success",
                "qualified_rows": 2,
                "details": "ok",
            }]
            add_status_sheet(path, statuses, "2026-12-25T02:10:00+00:00", False)

            result = load_workbook(path, read_only=True, data_only=True)
            self.assertIn("Confirmed_Signals", result.sheetnames)
            self.assertIn("Scanner_Status", result.sheetnames)
            ws = result["Scanner_Status"]
            self.assertEqual(ws["A2"].value, "Bit24")
            self.assertEqual(ws["B2"].value, "SUCCESS")
            self.assertEqual(ws["E2"].value, 2)
            result.close()


if __name__ == "__main__":
    unittest.main()
