from collections import defaultdict
from datetime import timedelta
from fractions import Fraction
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def export_bounds(preset, today):
    if preset == "week":
        return today - timedelta(days=6), today
    if preset == "month":
        return today.replace(day=1), today
    raise ValueError("Неизвестный период")


def build_period_report(rows, start, end):
    """One ordered row per answer; outer joins retain sessions without answers."""
    wb = Workbook()
    summary = wb.active
    summary.title = "Результаты по дням"
    detail = wb.create_sheet("Ответы по попыткам")
    prefix = ["Дата теста", "Город", "Лаборант", "Тип теста"]
    for ws, columns, widths in (
        (summary, ["Ответов", "Ошибок", "Точность", "Попыток"], [15, 20, 34, 17, 12, 12, 13, 12]),
        (detail, ["Попытка", "№ вопроса", "Ответ", "Верный ответ", "Оценка"], [15, 20, 34, 17, 12, 14, 12, 17, 15]),
    ):
        ws.append([f"{ws.title}: {start:%d.%m.%Y} — {end:%d.%m.%Y}"])
        ws.append(prefix + columns)
        for cell in ws[2]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="4472C4")
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A3"

    def append_data(ws, values):
        ws.append(values)
        row = ws.max_row
        ws.cell(row, 1).number_format = "dd.mm.yyyy"
        for col in (2, 3):  # Names and cities are text, even if they start with '='.
            ws.cell(row, col).data_type = "s"
        return row

    sessions = {}
    employees = {}
    first_attempts = defaultdict(lambda: [0, 0])
    for sid, uid, day, city, name, kind, attempts, attempt, question, answer, expected, correct in rows:
        key = [day, city or "Без города", name or "Без имени", kind]
        stats = sessions.setdefault(sid, [key, attempts, 0, 0])
        employees[sid] = uid
        if correct is None:
            continue
        stats[2] += 1
        stats[3] += int(not correct)
        if attempt == 1:
            first_attempts[sid][0] += 1
            first_attempts[sid][1] += int(not correct)
        append_data(detail, key + [attempt, question, answer, expected, "Верно" if correct else "Ошибка"])
    for key, attempts, total, errors in sessions.values():
        accuracy = (total - errors) / total if total else None
        row = append_data(summary, key + [total, errors, accuracy, attempts])
        summary.cell(row, 7).number_format = "0%"
    progress = wb.create_sheet("Динамика сотрудников", 0)
    wb.active = 0
    progress.append([f"Точность первой попытки: {start:%d.%m.%Y} — {end:%d.%m.%Y}"])
    progress.append(["Изменение к предыдущему дню с ответами первой попытки по тому же типу теста."])
    progress.append(["Город", "Лаборант", "Тип теста", "Дата", "Ответов (1-я)", "Ошибок (1-я)",
                     "Точность (1-я)", "Попыток всего", "Предыдущая дата", "Было", "Разница, п.п.", "Динамика"])
    previous = {}
    cities = defaultdict(lambda: [0, 0, 0])
    for sid, (key, attempts, total, errors) in sorted(
        sessions.items(), key=lambda entry: (entry[1][0][1], entry[1][0][2], employees[entry[0]],
                                              entry[1][0][3], entry[1][0][0])
    ):
        day, city, name, kind = key
        aggregate = cities[city, kind]
        aggregate[0] += total
        aggregate[1] += errors
        aggregate[2] += attempts
        count, wrong = first_attempts[sid]
        rate = Fraction(count - wrong, count) if count else None
        group = employees[sid], kind
        old_day, old_rate = previous.get(group, (None, None))
        delta = rate - old_rate if rate is not None and old_rate is not None else None
        status = ("Нет ответов" if rate is None else "Первый результат" if delta is None
                  else "Рост" if delta > 0 else "Снижение" if delta < 0 else "Без изменений")
        progress.append([city, name, kind, day, count, wrong if count else None,
                         float(rate) if count else None, attempts, old_day,
                         float(old_rate) if old_rate is not None else None,
                         float(delta * 100) if delta is not None else None, status])
        r = progress.max_row
        for col in (1, 2):
            progress.cell(r, col).data_type = "s"
        for col in (4, 9):
            progress.cell(r, col).number_format = "dd.mm.yyyy"
        for col in (7, 10):
            progress.cell(r, col).number_format = "0.0%"
        progress.cell(r, 11).number_format = '+0.0;-0.0;0.0'
        if delta:
            progress.cell(r, 12).fill = PatternFill("solid", fgColor="C6E0B4" if delta > 0 else "FCE4D6")
        if rate is not None:
            previous[group] = day, rate

    city_ws = wb.create_sheet("Сводка по городам")
    city_ws.append([f"Все попытки за период: {start:%d.%m.%Y} — {end:%d.%m.%Y}"])
    city_ws.append(["Город", "Тип теста", "Ответов", "Ошибок", "Точность", "Попыток"])
    for (city, kind), (total, errors, attempts) in sorted(cities.items()):
        city_ws.append([city, kind, total, errors, (total - errors) / total if total else None, attempts])
        city_ws.cell(city_ws.max_row, 1).data_type = "s"
        city_ws.cell(city_ws.max_row, 5).number_format = "0.0%"
    for ws, header, widths in (
        (progress, 3, (20, 34, 17, 15, 17, 17, 18, 18, 20, 14, 18, 23)),
        (city_ws, 2, (20, 17, 14, 14, 16, 14)),
    ):
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
            ws.cell(header, i).font = Font(bold=True, color="FFFFFF")
            ws.cell(header, i).fill = PatternFill("solid", fgColor="4472C4")
        ws.freeze_panes = f"A{header + 1}"
    for ws in wb:
        header = 3 if ws is progress else 2
        ws.auto_filter.ref = f"A{header}:{get_column_letter(ws.max_column)}{ws.max_row}"
    output = BytesIO()
    wb.save(output)
    return output.getvalue()
