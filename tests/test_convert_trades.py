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
                "Monday",
                "Tuesday",
                "Wednesday",
                "Thursday",
                "Friday",
                "Weekly PnL",
                "Monthly PnL",
            ],
        )
        self.assertEqual(breakdown.max_row, 11)
        self.assertEqual(breakdown["A2"].value, datetime(2026, 1, 26).date())
        self.assertTrue(breakdown["A2"].font.bold)
        self.assertEqual(breakdown["E3"].value, "=SUM('TOF123456'!M2)")
        self.assertEqual(breakdown["A5"].value, "=SUM('TOF123456'!M3)")
        self.assertEqual(breakdown["F3"].value, "=SUM(A3, B3, C3, D3, E3)")
        self.assertEqual(breakdown["G3"].value, "=SUM(E3)")
        self.assertEqual(breakdown["G11"].value, "=SUM(A5, E11)")
        self.assertEqual(breakdown["E2"].border.top.style, "thin")
        self.assertIsNone(breakdown["E2"].border.bottom)
        self.assertIsNone(breakdown["E3"].border.top)
        self.assertEqual(breakdown["E3"].border.bottom.style, "thin")
        self.assertEqual(breakdown["E2"].border.left.style, "thin")
        self.assertEqual(breakdown["E2"].border.right.style, "thin")
        daily_pnl_rules = breakdown.conditional_formatting["A3:E3"]
        self.assertEqual(
            [rule.operator for rule in daily_pnl_rules],
            ["greaterThan", "lessThan"],
        )
        self.assertEqual([rule.formula for rule in daily_pnl_rules], [["0"], ["0"]])
        self.assertTrue(
            all(
                rule.dxf.font.color.rgb == "FFFFFFFF"
                and rule.dxf.fill.fill_type == "solid"
                and rule.dxf.fill.fgColor.rgb == color
                for rule, color in zip(daily_pnl_rules, ("FF008000", "FFFF0000"))
            )
        )
        self.assertIsNone(breakdown["A3"].fill.fill_type)

        updated_breakdown = create_daily_breakdown_worksheet(workbook, account)
        self.assertEqual(updated_breakdown.max_row, 11)


if __name__ == "__main__":
    unittest.main()
