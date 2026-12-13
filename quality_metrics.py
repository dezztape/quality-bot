"""Read-only analytics. Rates use answered tasks from finished attempts only."""
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from fractions import Fraction


KINDS = {"control": "Контроль", "experience": "Опыт"}


@dataclass(frozen=True)
class Thresholds:
    yellow: float = 80
    green: float = 90

    def __post_init__(self):
        if not 0 < self.yellow < self.green <= 100:
            raise ValueError("Пороги точности: требуется 0 < QUALITY_YELLOW < QUALITY_GREEN <= 100")

    def zone(self, value):
        if value is None:
            return "⚪"
        return "🔴" if value * 100 < self.yellow else "🟡" if value * 100 < self.green else "🟢"


def previous_range(start, end):
    days = (end - start).days + 1
    if start.toordinal() <= days:
        return None
    return start - timedelta(days=days), start - timedelta(days=1)


@dataclass
class Score:
    tasks: int = 0
    errors: int = 0
    attempts: int = 0

    @property
    def rate(self):
        return Fraction(self.tasks - self.errors, self.tasks) if self.tasks else None

    def add(self, other):
        self.tasks += other.tasks
        self.errors += other.errors
        self.attempts += other.attempts


def combined(*scores):
    out = Score()
    for score in scores:
        out.add(score)
    return out


def pct(rate):
    return "—" if rate is None else f"{float(rate)*100:.1f}%"


def change(now, before):
    if now is None or before is None:
        return "нет сравнения"
    diff = float(now - before) * 100
    return "без изменений" if not diff else f"{'↑' if diff > 0 else '↓'} {diff:+.1f} п.п."


@dataclass
class Photo:
    errors: int = 0
    users: set = field(default_factory=set)
    cities: set = field(default_factory=set)
    tasks: set = field(default_factory=set)


class Metrics:
    def __init__(self, people, required, rows):
        # people: current eligible user IDs → (name, city); required: (day, type)
        self.people = people
        self.required = set(required)
        self.sessions = defaultdict(dict)
        self.scores = defaultdict(Score)
        self.photos = defaultdict(Photo)
        self.repeat_errors = Counter()
        self.attempts = {}
        for day, uid, kind, done, begin, finish, num, attempt_end, qid, order, image, correct in rows:
            self.sessions[uid][day, kind] = done, begin, finish
            if attempt_end is None or num is None:
                continue
            attempt = self.attempts.setdefault((day, uid, kind, num), Score(attempts=1))
            if correct is None:
                continue
            attempt.tasks += 1
            attempt.errors += int(not correct)
            photo_key = image or f"question:{qid}"
            photo = self.photos[photo_key]
            photo.tasks.add((day, kind, order, qid))
            if not correct:
                photo.errors += 1
                photo.users.add(uid)
                city = people[uid][1]
                if city != "Без города":
                    photo.cities.add(city)
                self.repeat_errors[uid, photo_key] += 1
        for (day, uid, kind, num), score in self.attempts.items():
            phase = "first" if num == 1 else "repeat"
            for level, key in (("user", uid), ("city", people[uid][1]), ("day", day), ("all", None)):
                self.scores[level, key, kind, phase].add(score)

    def score(self, level="all", key=None, kind=None, phase="first"):
        return combined(*(self.scores.get((level, key, k, p), Score())
                          for k in ([kind] if kind else KINDS)
                          for p in (["first", "repeat"] if phase == "both" else [phase])))

    def status(self, uid):
        sessions = self.sessions.get(uid, {})
        if not sessions:
            return "Не проходил"
        if self.required and all(sessions.get(k, (False,))[0] for k in self.required):
            return "Завершил"
        return "Частично"

    def cities(self):
        def order(city):
            rate = self.score("city", city).rate
            return rate is None, rate or 0, city
        return sorted({city for _, city in self.people.values()}, key=order)


def findings(m, old, zones):
    cities = [c for c in m.cities() if m.score("city", c).tasks]
    if not cities:
        return ["Нет завершённых попыток с ответами для оценки."]
    lowest = m.score("city", cities[0]).rate
    tied = [c for c in cities if m.score("city", c).rate == lowest]
    notes = [f"Минимальная точность: {', '.join(tied)} ({pct(lowest)})."]
    review = sum(len(p.cities) > 1 for p in m.photos.values())
    if review:
        notes.append(f"Фото для экспертного пересмотра: {review} (ошибки в разных городах). См. «Анализ ошибок».")
    repeated = {uid for (uid, _), count in m.repeat_errors.items() if count >= 2}
    for uid, (name, city) in m.people.items():
        reasons = []
        for k, label in KINDS.items():
            rate = m.score("user", uid, k).rate
            before = old.score("user", uid, k).rate
            if rate is not None and (zones.zone(rate) == "🔴" or (before is not None and rate < before)):
                reasons.append(f"{label}: {pct(rate)} ({change(rate, before)})")
        if uid in repeated:
            reasons.append("повтор ошибки на одной фотографии")
        if reasons:
            notes.append(f"Разобрать с сотрудником: {name}, {city} — {'; '.join(reasons)}.")
    return notes
