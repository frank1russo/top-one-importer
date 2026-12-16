import unittest
from datetime import datetime

from openpyxl import Workbook

from convert_trades import HEADERS, create_daily_breakdown_worksheet


class DailyBreakdownTests(unittest.TestCase):
    def test_weekly_and_monthly_totals_cover_calendar_weeks(self):
        workbook = Workbook()
        account = workbook.active
        account.title = "TOF123456"
        account.append(HEADERS)
        for day in (
            datetime(2026, 1, 30, 12),
            datetime(2026, 2, 2, 12),
            datetime(2026, 2, 27, 12),
        ):
            account.append([None, None, None, None, day] + [None] * 8)
        account.append(["Total:"])

        breakdown = create_daily_breakdown_worksheet(workbook, account)

        self.assertEqual(breakdown.title, "TOF123456 Daily Breakdown")
        self.assertEqual(
            [cell.value for cell in breakdown[1]],
            [
                "Week",
                "Monday",
                "Tuesday",
                "Wednesday",
                "Thursday",
                "Friday",
                "Weekly PnL",
                "Monthly PnL",
            ],
        )
        self.assertEqual(breakdown.max_row, 6)
        self.assertEqual(breakdown["A2"].value, "01/26-01/30/2026")
        self.assertEqual(breakdown["A6"].value, "02/23-02/27/2026")
        self.assertEqual(breakdown["F2"].value, "=SUM('TOF123456'!M2)")
        self.assertEqual(breakdown["B3"].value, "=SUM('TOF123456'!M3)")
        self.assertEqual(breakdown["G2"].value, "=SUM(B2, C2, D2, E2, F2)")
        self.assertEqual(breakdown["H2"].value, "=SUM(F2)")
        self.assertEqual(breakdown["H6"].value, "=SUM(B3, F6)")

        updated_breakdown = create_daily_breakdown_worksheet(workbook, account)
        self.assertEqual(updated_breakdown.max_row, 6)


if __name__ == "__main__":
    unittest.main()
