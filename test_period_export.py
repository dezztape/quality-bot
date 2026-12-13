import unittest
from datetime import date
from io import BytesIO

from openpyxl import load_workbook

from period_export import build_period_report, export_bounds


class PeriodExportTests(unittest.TestCase):
    def test_periods_at_year_boundary(self):
        today = date(2027, 1, 1)
        self.assertEqual(export_bounds("week", today), (date(2026, 12, 26), today))
        self.assertEqual(export_bounds("month", today), (today, today))

    def test_saved_report_separates_days_and_counts_all_attempts(self):
        first, last = date(2026, 12, 1), date(2026, 12, 2)
        base = (1, first, "Алматы", "=Имя", "Контроль", 2)
        rows = [base + (1, 1, 0, 1, False), base + (2, 1, 1, 1, True),
                (2, last, "Алматы", "=Имя", "Опыт", 1, 1, 1, 0, 0, True)]
        book = load_workbook(BytesIO(build_period_report(rows, first, last)))
        summary, detail = book.worksheets
        self.assertEqual([c.value for c in summary[3][4:]], [2, 1, 0.5, 2])
        self.assertEqual([c.value for c in summary[4][4:]], [1, 0, 1, 1])
        self.assertEqual(summary["A4"].value.date(), last)
        self.assertEqual(detail.max_row, 5)
        self.assertEqual(detail["G3"].value, 0)
        self.assertEqual(detail["I3"].value, "Ошибка")
        self.assertEqual(summary["C3"].data_type, "s")
