"""On-demand monitoring workbook; does not alter the existing result forms."""
from collections import defaultdict
from io import BytesIO

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.chart.marker import Marker
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from quality_metrics import KINDS, findings

COLORS = {"🔴": "C83C37", "🟡": "E6AF22", "🟢": "35864B", "⚪": "AAAAAA"}


def build_quality_book(m, old, zones, start, end):
    wb = Workbook()
    wb.remove(wb.active)

    def sheet(title, headers):
        ws = wb.create_sheet(title)
        ws.append([f"{title} · {start:%d.%m.%Y} — {end:%d.%m.%Y}"])
        ws.append(headers)
        ws.freeze_panes = "B3"
        for c in ws[2]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4472C4")
            ws.column_dimensions[c.column_letter].width = max(19, len(c.value) + 5)
        return ws

    def add(ws, values, rates=()):
        ws.append(values)
        for c in ws[ws.max_row]:
            if isinstance(c.value, str):
                c.data_type = "s"
        for col in rates:
            c = ws.cell(ws.max_row, col)
            c.number_format = "0.0%"
            if c.value is not None:
                color = COLORS[zones.zone(c.value)]
                c.fill = PatternFill("solid", fgColor=color)
                c.font = Font(color="000000" if color == COLORS["🟡"] else "FFFFFF")

    def value(score):
        return float(score.rate) if score.tasks else None

    def chart(ws, title, cat, cols, lo, hi, anchor, rates=False, points=False, bars=False):
        if hi < lo:
            return
        ch = BarChart() if bars else LineChart()
        ch.title = title
        ch.visible_cells_only = False
        ch.display_blanks = "gap"
        ch.width, ch.height = 24, 10
        for col in cols:
            ch.add_data(Reference(ws, min_col=col, min_row=lo, max_row=hi))
            s = ch.series[-1]
            s.tx = SeriesLabel(v=ws.cell(2, col).value)
            if not bars:
                s.marker.symbol = "circle"
                s.marker.size = 7
                if points:
                    s.graphicalProperties.line.noFill = True
                for i in range(lo, hi + 1):
                    v = ws.cell(i, col).value
                    if v is not None:
                        marker = Marker(symbol="circle", size=7)
                        color = COLORS[zones.zone(v)]
                        marker.graphicalProperties.solidFill = color
                        marker.graphicalProperties.line.solidFill = color
                        s.dPt.append(DataPoint(idx=i-lo, marker=marker))
        ch.set_categories(Reference(ws, min_col=cat, min_row=lo, max_row=hi))
        ch.dLbls = DataLabelList()
        ch.dLbls.showVal = True
        ch.dLbls.numFmt = "0.0%" if rates else "0"
        if rates:
            ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 1
            ch.y_axis.numFmt = "0%"
        ws.add_chart(ch, anchor)

    cities = sheet("Города", ["Город", "Точность (1-я)", "Контроль (1-я)", "Опыт (1-я)",
                              "Ошибки (все)", "Попытки (все)", "Было (1-я)", "Изменение, п.п."])
    for city in m.cities():
        a = m.score("city", city)
        b = old.score("city", city)
        all_ = m.score("city", city, phase="both")
        delta = float(100*(a.rate-b.rate)) if a.tasks and b.tasks else None
        add(cities, [city, value(a), *(value(m.score("city", city, k)) for k in KINDS),
                     all_.errors, all_.attempts, value(b), delta], (2, 3, 4, 7))
    measured = sum(m.score("city", c).tasks > 0 for c in m.cities())
    chart(cities, "Точность городов · первая попытка", 1, [2], 3, 2+measured, "J3", True, True)

    dates = sheet("Даты", ["Дата", *KINDS.values()])
    for day in sorted({d for d, _ in m.required} | {d for d, *_ in m.attempts}):
        add(dates, [day.strftime("%d.%m.%Y"), *(value(m.score("day", day, k)) for k in KINDS)], (2, 3))
    chart(dates, "Точность первой попытки по датам", 1, [2, 3], 3, dates.max_row, "E3", True)

    people = sheet("Сотрудники", ["Город", "ФИО", "Раздел", "Статус за период", "Заданий (1-я)",
                                  "Ошибок (1-я)", "Точность (1-я)", "Было (1-я)", "Изменение, п.п.",
                                  "Попыток повторных", "Ошибок повторно", "Точность повторно", "Было повторно"])
    attempts = sheet("Попытки", ["Дата / № попытки", "Город", "ФИО", "Раздел", "Заданий", "Ошибок",
                                 "Первая", "Повторная", "К предыдущей, п.п."])
    grouped = defaultdict(list)
    for (day, uid, k, n), score in sorted(m.attempts.items()):
        grouped[uid, k].append((day, n, score))
    plot = 3
    for uid, (name, city) in m.people.items():
        for k, label in KINDS.items():
            a, b = m.score("user", uid, k), old.score("user", uid, k)
            rep = m.score("user", uid, k, "repeat")
            delta = float((a.rate-b.rate)*100) if a.tasks and b.tasks else None
            add(people, [city, name, label, m.status(uid), a.tasks, a.errors, value(a), value(b),
                         delta, rep.attempts, rep.errors, value(rep), value(old.score("user", uid, k, "repeat"))],
                (7, 8, 12, 13))
            lo, last = attempts.max_row + 1, None
            for day, n, score in grouped[uid, k]:
                rate = value(score)
                add(attempts, [f"{day:%d.%m.%Y} №{n}", city, name, label, score.tasks, score.errors,
                               rate if n == 1 else None, rate if n > 1 else None,
                               (rate-last)*100 if last is not None and rate is not None else None], (7, 8))
                last = rate
            if attempts.max_row >= lo:
                chart(attempts, f"{name} · {city} · {label}", 1, [7, 8], lo, attempts.max_row, f"K{plot}", True)
                plot += 22

    photos = sheet("Ошибки по фото", ["Фото (ID задания)", "Ошибок", "Сотрудников", "Городов",
                                    "Даты / разделы / № вопросов", "Рекомендация"])
    for photo in sorted(m.photos.values(), key=lambda p: -p.errors):
        tasks = sorted(photo.tasks)
        add(photos, [f"Фото #{tasks[0][3]}", photo.errors, len(photo.users), len(photo.cities),
                     "; ".join(f"{d:%d.%m} {KINDS[k]} №{n} (ID {qid})" for d,k,n,qid in tasks),
                     "Экспертный пересмотр" if len(photo.cities)>1 else
                     "Несколько сотрудников" if len(photo.users)>1 else ""])
    chart(photos, "Ошибки по фото · все попытки", 1, [2], 3, photos.max_row, "H3", bars=True)
    errors = sheet("Ошибки городов", ["Город", "Ошибки · все попытки"])
    for city in sorted((c for c in m.cities() if m.score("city", c, phase="both").tasks),
                       key=lambda c: -m.score("city", c, phase="both").errors):
        add(errors, [city, m.score("city", city, phase="both").errors])
    chart(errors, "Ошибки городов", 1, [2], 3, errors.max_row, "D3", bars=True)
    notes = sheet("Заключение", ["Наблюдения по выбранному периоду"])
    for note in findings(m, old, zones):
        add(notes, [note])
    notes.column_dimensions["A"].width = 100
    for ws in wb:
        ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
