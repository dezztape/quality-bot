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
        base = (1, 10, first, "Алматы", "=Имя", "Контроль", 2)
        rows = [base + (1, 1, 0, 1, False), base + (2, 1, 1, 1, True),
                (2, 10, last, "Алматы", "=Имя", "Опыт", 1, 1, 1, 0, 0, True)]
        book = load_workbook(BytesIO(build_period_report(rows, first, last)))
        summary, detail = book["Результаты по дням"], book["Ответы по попыткам"]
        self.assertEqual([c.value for c in summary[3][4:]], [2, 1, 0.5, 2])
        self.assertEqual([c.value for c in summary[4][4:]], [1, 0, 1, 1])
        self.assertEqual(summary["A4"].value.date(), last)
        self.assertEqual(detail.max_row, 5)
        self.assertEqual(detail["G3"].value, 0)
        self.assertEqual(detail["I3"].value, "Ошибка")
        self.assertEqual(summary["C3"].data_type, "s")

    def test_progress_uses_first_attempt_and_previous_comparable_day(self):
        def row(sid, uid, day, correct, attempt=1, kind="Контроль"):
            return (sid, uid, date(2026, 12, day), "Алматы", "Алия", kind, 2,
                    attempt, 1, 1, 1, correct)
        rows = [row(1, 10, 1, False), row(1, 10, 1, True, 2),
                row(2, 10, 3, True), row(3, 10, 4, None), row(4, 10, 5, False),
                row(5, 10, 6, False), row(6, 10, 1, True, kind="Опыт"),
                row(7, 11, 2, True)]
        wb = load_workbook(BytesIO(build_period_report(rows[::-1], date(2026, 12, 1), date(2026, 12, 6))))
        data = list(wb.active.values)[3:]
        self.assertEqual([r[-1] for r in data], ["Первый результат", "Рост", "Нет ответов",
                         "Снижение", "Без изменений", "Первый результат", "Первый результат"])
        self.assertEqual(data[1][-2], 100)
        self.assertEqual(data[3][-2], -100)
        self.assertEqual(data[3][8].date(), date(2026, 12, 3))
        self.assertAlmostEqual(wb["Сводка по городам"]["E3"].value, 3 / 6)
