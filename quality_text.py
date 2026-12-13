from collections import Counter, defaultdict
from quality_metrics import KINDS, change, findings, pct, previous_range


def report_lines(m, old, zones, start, end, view, local_time):
    yield f"📊 {start:%d.%m.%Y}" + (f" — {end:%d.%m.%Y}" if end != start else "")

    def rated(s):
        return f"{zones.zone(s.rate)} {pct(s.rate)}" if s.tasks else "нет результата"

    if view in ("overview", "trend"):
        status = Counter(m.status(uid) for uid in m.people)
        yield (f"Сотрудников: {len(m.people)} · завершили: {status['Завершил']} · "
               f"частично: {status['Частично']} · не проходили: {status['Не проходил']}")
        total = m.score(phase="both")
        yield f"Все завершённые попытки: {total.attempts} · ответов: {total.tasks} · ошибок: {total.errors}"
        for k, label in KINDS.items():
            a = m.score(kind=k)
            yield f"{label}, первая попытка: {rated(a)} ({a.tasks-a.errors}/{a.tasks})" if a.tasks else f"{label}: нет результата"
        comparison = previous_range(start, end)
        if comparison and (start != end or view == "trend"):
            yield f"Сравнение с {comparison[0]:%d.%m.%Y} — {comparison[1]:%d.%m.%Y}:"
            for k, label in KINDS.items():
                for phase, title in (("first", "первая"), ("repeat", "повторные")):
                    a, b = m.score(kind=k, phase=phase), old.score(kind=k, phase=phase)
                    yield f"{label} · {title}: {pct(b.rate)} → {pct(a.rate)} · {change(a.rate, b.rate)}"
                    if a.attempts and b.attempts:
                        yield f"Ошибки: {b.errors} → {a.errors} · попытки: {b.attempts} → {a.attempts}"
    if view in ("overview", "cities", "people", "trend", "attempts"):
        by_city = defaultdict(list)
        for uid, (name, city) in m.people.items():
            by_city[city].append((uid, name))
        for city in m.cities():
            c = m.score("city", city)
            yield f"\n🏙 {city} · {rated(c)}"
            if view in ("cities", "trend") or (view == "overview" and start != end):
                for k, label in KINDS.items():
                    a = m.score("city", city, k)
                    totals = m.score("city", city, k, "both")
                    yield (f"{label}: {rated(a)} · {change(a.rate, old.score('city',city,k).rate)}"
                           f" · ошибок {totals.errors} · попыток {totals.attempts}")
            if view == "cities":
                continue
            for uid, name in by_city[city]:
                status = m.status(uid)
                yield f"👤 {name} · {status}"
                if status == "Не проходил":
                    continue
                for k, label in KINDS.items():
                    a = m.score("user", uid, k)
                    rep = m.score("user", uid, k, "repeat")
                    if not any(t == k for _,t in m.sessions[uid]):
                        yield f"{label}: Не проходил"
                        continue
                    if view in ("attempts", "trend"):
                        for s, phase, tag in ((a,"first","первая"),(rep,"repeat","повторные")):
                            yield (f"{label} · {tag}: {rated(s)} · ошибок {s.errors} · попыток {s.attempts}"
                                   f" · {change(s.rate, old.score('user',uid,k,phase).rate)}")
                        continue
                    line = f"{label}: {rated(a)} · ошибок {a.errors+rep.errors} · попыток {a.attempts+rep.attempts}"
                    if start != end:
                        line += f" · {change(a.rate, old.score('user',uid,k).rate)}"
                    elif (start, k) in m.sessions[uid]:
                        _, begin, finish = m.sessions[uid][start,k]
                        if begin:
                            line += f" · {local_time(begin):%H:%M}–"
                            if finish:
                                mins = max(0, int((finish-begin).total_seconds()//60))
                                line += f"{local_time(finish):%H:%M} ({mins} мин)"
                            else:
                                line += "в процессе"
                    yield line
    if view == "errors":
        yield "Ошибки на фото · все завершённые попытки"
        for p in sorted(m.photos.values(), key=lambda p: -p.errors):
            if p.errors:
                d,k,n,qid = min(p.tasks)
                yield (f"{d:%d.%m.%Y} · {KINDS[k]} №{n} (фото #{qid}): ошибок {p.errors}, "
                       f"сотрудников {len(p.users)}, городов {len(p.cities)}"
                       + (" · экспертный пересмотр" if len(p.cities)>1 else ""))
        if not any(p.errors for p in m.photos.values()):
            yield "Нет зарегистрированных ошибок."
    if view in ("overview", "errors"):
        yield "\n🔎 Заключение"
        notes = findings(m, old, zones)
        yield from notes[:5]
        if len(notes) > 5:
            yield "Полный список — в таблицах, лист «Заключение»."
