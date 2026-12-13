from datetime import timedelta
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
    for sid, day, city, name, kind, attempts, attempt, question, answer, expected, correct in rows:
        key = [day, city or "Без города", name or "Без имени", kind]
        stats = sessions.setdefault(sid, [key, attempts, 0, 0])
        if correct is None:
            continue
        stats[2] += 1
        stats[3] += int(not correct)
        append_data(detail, key + [attempt, question, answer, expected, "Верно" if correct else "Ошибка"])
    for key, attempts, total, errors in sessions.values():
        accuracy = (total - errors) / total if total else None
        row = append_data(summary, key + [total, errors, accuracy, attempts])
        summary.cell(row, 7).number_format = "0%"
    for ws in wb:
        ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"
    output = BytesIO()
    wb.save(output)
    return output.getvalue()
