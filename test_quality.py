import unittest
from datetime import date, datetime, timedelta, timezone
from fractions import Fraction
from io import BytesIO

from openpyxl import load_workbook
from quality_metrics import Metrics, Thresholds, findings, previous_range
from quality_book import build_quality_book
from quality_text import report_lines


class Monitoring(unittest.TestCase):
    day = date(2026, 12, 13)
    people = {1: ("Алия", "Астана"), 2: ("=Имя", "Алматы"), 3: ("Алия", "Астана"),
              4: ("Иван", "Алматы")}

    def setUp(self):
        t = datetime(2026, 12, 13, 3, tzinfo=timezone.utc)
        def row(uid, n, correct, q, done=True, attempt_done=True, kind="control"):
            return (self.day, uid, kind, done, t, t+timedelta(minutes=5) if done else None,
                    n, t if attempt_done else None, q, q, f"img{q}", correct)
        rows = [row(1,1,False,1), row(1,2,False,1), row(1,3,True,1),
                row(2,1,False,1), row(2,1,True,2), row(2,1,True,3),
                row(2,1,True,4), row(1,1,True,5,kind="experience"),
                row(4,1,False,1,False,False)]
        required = [(self.day,k) for k in ("control","experience")]
        self.m = Metrics(self.people, required, rows)
        self.old = Metrics(self.people, [], [])
        self.z = Thresholds()

    def test_weighting_status_and_photo_identity(self):
        self.assertEqual(self.m.score(kind="control").rate, Fraction(3,5))
        self.assertEqual(self.m.score(kind="control",phase="repeat").rate, Fraction(1,2))
        self.assertEqual(self.m.score(phase="both").attempts, 5)
        self.assertEqual([self.m.status(uid) for uid in self.people],
                         ["Завершил","Частично","Не проходил","Частично"])
        self.assertIsNone(self.m.score("user",3).rate)
        self.assertEqual(self.m.photos["img1"].cities, {"Алматы","Астана"})
        self.assertEqual(self.m.repeat_errors[1,"img1"], 2)
        self.assertIn("экспертного пересмотра", " ".join(findings(self.m,self.old,self.z)))

    def test_boundaries_and_report(self):
        self.assertEqual([self.z.zone(Fraction(x,10000)) for x in (7999,8000,8999,9000)],
                         ["🔴","🟡","🟡","🟢"])
        self.assertEqual(previous_range(date(2026,1,1), date(2026,1,7)),
                         (date(2025,12,25),date(2025,12,31)))
        report = "\n".join(report_lines(self.m,self.old,self.z,self.day,self.day,"overview",lambda t:t))
        self.assertIn("не проходили: 1", report)
        self.assertIn("5 мин", report)
        self.assertLess(report.index("🏙 Астана"), report.index("🏙 Алматы"))

    def test_saved_excel_charts_and_values(self):
        blob = build_quality_book(self.m,self.old,self.z,self.day,self.day)
        w = load_workbook(BytesIO(blob))
        for tab in ("Города","Даты","Попытки","Ошибки по фото","Ошибки городов"):
            self.assertTrue(w[tab]._charts)
            self.assertTrue(w[tab]._charts[0].dLbls.showVal)
        self.assertEqual(w["Даты"]["B3"].value, .6)
        self.assertEqual(w["Ошибки по фото"]["F3"].value,"Экспертный пересмотр")
        self.assertEqual(w["Сотрудники"]["B5"].data_type,"s")
