"""When a recurring event takes place, from the calendar text (iCalendar) that
Outlook for Mac gives for it.

Outlook for Mac gives scripts a series as one event, at its first time. Its
`get occurrence of` command makes a calendar entry of each occurrence it is
asked about, so the times are worked out here instead, and the calendar stays
as it was. Only what Outlook itself can make is understood; anything else is an
`Unclear`, never a guess.
"""

from __future__ import annotations

import calendar
import datetime as dt
import itertools
import re
from typing import Any, Callable, Iterator

from .errors import OutlookError

DAYS = ("MO", "TU", "WE", "TH", "FR", "SA", "SU")
KNOWN = {"FREQ", "INTERVAL", "COUNT", "UNTIL", "WKST"}
BY = {"DAILY": set(), "WEEKLY": {"BYDAY"}, "MONTHLY": {"BYDAY", "BYMONTHDAY", "BYSETPOS"},
      "YEARLY": {"BYDAY", "BYMONTHDAY", "BYSETPOS", "BYMONTH"}}


class Unclear(Exception):
    """A series whose times can't be told from its text."""


Line = tuple[str, dict, str]  # name, parameters, value
Times = tuple[dt.datetime, dt.datetime]


def _components(text: str) -> tuple[list[list[Line]], dict[str, str]]:
    """The lines of each event in the text, those of what is inside it named
    after it ("VALARM/TRIGGER"), and each time zone's name in the system's own
    list."""
    events, zones, within, tzid = [], {}, [], None
    for line in re.split(r"\r\n|\r|\n", re.sub(r"(?:\r\n|\r|\n)[ \t]", "", text)):
        m = re.match(r'([\w-]+)((?:;[\w-]+=(?:"[^"]*"|[^";:])*)*):(.*)$', line, re.DOTALL)
        if not m:
            continue
        name, value = m[1].upper(), m[3]
        if name == "BEGIN":
            within.append(value.upper())
            if within[-1] == "VEVENT":
                events.append([])
        elif name == "END":
            del within[-1:]
        elif "VEVENT" in within:
            name = "/".join([*within[within.index("VEVENT") + 1:], name])
            params = {k.upper(): v.strip('"') for k, v in re.findall(r';([\w-]+)=("[^"]*"|[^";:]*)', m[2])}
            events[-1].append((name, params, value))
        elif within[-1:] == ["VTIMEZONE"]:
            if name == "TZID":
                tzid = value
            elif name == "X-ENTOURAGE-CFTIMEZONE" and tzid:
                zones[tzid] = value
    return events, zones


def _zone(name: str | None, zones: dict[str, str]):
    """The time zone called `name` in the text; None for the computer's own."""
    from zoneinfo import ZoneInfo
    if name is None:
        return None
    try:
        return ZoneInfo(zones.get(name, name))
    except Exception:  # noqa: BLE001 - not found, or no such name can be
        raise Unclear(f"its time zone, {name!r}, is not one this computer knows") from None


def _time(line: Line, zones: dict[str, str]) -> tuple[dt.datetime, object]:
    """(clock time, time zone) of one date line; a day alone is its midnight."""
    name, params, value = line
    m = re.fullmatch(r"(\d{8})(?:T(\d{6})(Z?))?", value.strip())
    if not m:
        raise Unclear(f"{name} is {value!r}")
    try:
        when = dt.datetime.strptime(m[1] + (m[2] or "000000"), "%Y%m%d%H%M%S")
    except ValueError:
        raise Unclear(f"{name} is {value!r}") from None
    return when, dt.timezone.utc if m[3] else _zone(params.get("TZID"), zones)


def _in_zone(when: dt.datetime, zone, other) -> dt.datetime:
    """A clock time of `zone` as the clock shows it in `other` (None: here)."""
    if zone is other or zone == other:
        return when
    return (when.astimezone() if zone is None else when.replace(tzinfo=zone)).astimezone(other).replace(tzinfo=None)


def _whole(rule: dict[str, str], part: str, default: int | None = None) -> int | None:
    if part not in rule:
        return default
    if not re.fullmatch(r"-?\d{1,4}", rule[part]):
        raise Unclear(f"its rule has {part}={rule[part]}")
    return int(rule[part])


def _weekdays(rule: dict[str, str], default: int | None) -> tuple[set[int], int | None]:
    """(days of the week, which of them in the month). Outlook writes "the last
    weekday" as -1MO,-1TU,-1WE,-1TH,-1FR: one place for all of them together."""
    if "BYDAY" not in rule:
        if default is None:
            raise Unclear("its rule names no days")
        return {default}, None
    days, places = set(), set()
    for one in rule["BYDAY"].split(","):
        m = re.fullmatch(r"([+-]?\d)?(MO|TU|WE|TH|FR|SA|SU)", one.strip().upper())
        if not m:
            raise Unclear(f"its rule has BYDAY={rule['BYDAY']}")
        days.add(DAYS.index(m[2]))
        places.add(int(m[1]) if m[1] else None)
    if "BYSETPOS" in rule:
        places.add(_whole(rule, "BYSETPOS"))
        places.discard(None)
    if len(places) != 1:
        raise Unclear(f"its rule has BYDAY={rule['BYDAY']}")
    return days, places.pop()


def _in_month(year: int, month: int, rule: dict[str, str], first: dt.date) -> dt.date:
    """The rule's day in one month."""
    last = calendar.monthrange(year, month)[1]
    if "BYDAY" not in rule:
        if "BYSETPOS" in rule:
            raise Unclear(f"its rule has BYSETPOS={rule['BYSETPOS']} and no days")
        day = _whole(rule, "BYMONTHDAY", first.day)
        if day == -1:
            day = 31
        if not 1 <= day <= 31:
            raise Unclear(f"its rule has BYMONTHDAY={day}")
        return dt.date(year, month, min(day, last))  # the 31st is the last day of a shorter month
    days, place = _weekdays(rule, None)
    if place not in (1, 2, 3, 4, 5, -1) or "BYMONTHDAY" in rule or (place == 5 and "BYSETPOS" in rule):
        raise Unclear(f"its rule has BYDAY={rule['BYDAY']}")
    fit = [d for d in range(1, last + 1) if dt.date(year, month, d).weekday() in days]
    return dt.date(year, month, fit[-1 if place in (5, -1) else place - 1])  # Outlook's fifth is the last


def _days(first: dt.date, rule: dict[str, str]) -> Iterator[dt.date]:
    """Every day of the rule from `first` on, in order, without an end."""
    freq, step = rule.get("FREQ", "").upper(), _whole(rule, "INTERVAL", 1)
    if freq not in BY or not step or step < 1 or not set(rule) <= KNOWN | BY[freq]:
        raise Unclear("its rule is " + ";".join(f"{k}={v}" for k, v in rule.items()))
    if freq == "DAILY":
        while True:
            yield first
            first += dt.timedelta(days=step)
    if freq == "WEEKLY":
        days, place = _weekdays(rule, first.weekday())
        begins = rule.get("WKST", "MO").upper()
        if place is not None or begins not in DAYS:
            raise Unclear(f"its rule has BYDAY={rule.get('BYDAY')}, WKST={begins}")
        week = first - dt.timedelta(days=(first.weekday() - DAYS.index(begins)) % 7)
        while True:
            for n in range(7):
                day = week + dt.timedelta(days=n)
                if day >= first and day.weekday() in days:
                    yield day
            week += dt.timedelta(weeks=step)
    if freq == "YEARLY":
        if "BYDAY" in rule and "BYMONTH" not in rule:
            raise Unclear(f"its rule has BYDAY={rule['BYDAY']} and no month")
        month, step = _whole(rule, "BYMONTH", first.month), step * 12
        if not 1 <= month <= 12:
            raise Unclear(f"its rule has BYMONTH={month}")
    else:
        month = first.month
    n = first.year * 12 + month - 1
    while n < 10000 * 12:
        day = _in_month(n // 12, n % 12 + 1, rule, first)
        if day >= first:
            yield day
        n += step


def planned(first: dt.date, every: str, interval: int = 1, days=(), which: str | None = None, day_of_month: int | None = None,
            month: int | None = None, week: str = "sun") -> Iterator[dt.date]:
    """Every day of a pattern as the tools say it, from `first` on. `week`: the
    day its weeks begin with, which matters to every 2 weeks on several days."""
    rule = {"FREQ": {"day": "DAILY", "week": "WEEKLY", "month": "MONTHLY", "year": "YEARLY"}[every], "INTERVAL": str(interval)}
    if every == "week":
        rule["WKST"] = week[:2].upper()
    if days:
        rule["BYDAY"] = ",".join(d[:2].upper() for d in days)
    if which:
        rule["BYSETPOS"] = {"first": "1", "second": "2", "third": "3", "fourth": "4", "last": "-1"}[which]
    if day_of_month:
        rule["BYMONTHDAY"] = str(day_of_month)
    if month:
        rule["BYMONTH"] = str(month)
    return _days(first, rule)


WEEK = ("mon", "tue", "wed", "thu", "fri", "sat", "sun")
WHICH = ("first", "second", "third", "fourth", "last")


def rhythm(r, day: dt.date, now: dict[str, Any] | None = None, moves: bool = False) -> dict[str, Any]:
    """The days asked for, for a series that starts on `day` or after it.
    Without `every`, or with the one it has, the rest stays as `now`; but
    `every` alone is every single one, and with `moves`, another first day,
    it says the days anew."""
    from .tools import rhythm_fault
    out = dict(now or {}) if r.every is None or now and r.every == now["every"] and not moves else {}
    every = r.every or out["every"]
    days, which = [d for d in WEEK if d in r.days] or out.get("days"), r.which or out.get("which")
    fault = rhythm_fault(every, days, which)
    if fault:
        raise OutlookError(f"The series repeats every {every} now, and {fault}. Say it whole, with `every`; nothing was changed.")
    new = {"every": every, "interval": r.interval or (1 if r.every else out["interval"])}
    if every == "week":
        new["days"] = days or [WEEK[day.weekday()]]
    elif which:
        new.update(days=days, which=which)
    elif every != "day":
        new["day_of_month"] = day.day if moves else out.get("day_of_month", day.day)
    if every == "year":
        new["month"] = day.month if moves else out.get("month", day.month)
    return new


def begins(r, day: dt.date) -> tuple[dict[str, Any], dt.date]:
    """A new series' days, and the first of them from `day` on: Outlook would
    keep a first date on which nothing happens."""
    new = rhythm(r, day)
    first = next(planned(day, **{**new, "interval": 1}))
    if r.until and r.until < first:
        raise OutlookError(f"The first day of that pattern is {first}, after `until`; nothing was done.")
    return new, first


def closest(r, rhythm: dict[str, Any], first: dt.date) -> int | None:
    """The fewest days from one date of a new series to the next."""
    days = itertools.takewhile(lambda day: not r.until or day <= r.until, planned(first, **rhythm))
    days = list(itertools.islice(days, min(r.count or 60, 60)))
    return min(((b - a).days for a, b in zip(days, days[1:])), default=None)


# Of an occurrence's own lines, what says nothing of a change: Outlook writes them all for one that was only looked at.
_NO_CHANGE = {"UID", "X-ENTOURAGE_UUID", "DTSTAMP", "LAST-MODIFIED", "CREATED", "SEQUENCE", "X-MICROSOFT-CDO-INSTTYPE", "RECURRENCE-ID", "RRULE",
              "EXDATE", "DTSTART", "DTEND", *(f"X-MICROSOFT-CDO-{x}" for x in ("APPT-SEQUENCE", "OWNERAPPTID", "REPLYTIME",
              "OWNER-CRITICAL-CHANGE", "ATTENDEE-CRITICAL-CHANGE"))}


def changed(text: str) -> int:
    """How many occurrences of a series were moved, changed or deleted. Raises
    Unclear when the text has no series. A line that isn't known to differ by
    itself counts as a change: better to ask than to lose one."""
    events, zones = _components(text)

    def line(event: list[Line], name: str) -> Line | None:
        return next((x for x in event if x[0] == name), None)

    def rest(event: list[Line]) -> dict[str, list[str]]:
        return {name: [v for n, _, v in event if n == name] for name, _, _ in event if name not in _NO_CHANGE}

    def since_start(event: list[Line], name: str) -> dt.timedelta:
        one, other = line(event, "DTSTART"), line(event, name)
        if one[1].get("TZID") == other[1].get("TZID"):  # whichever zone that is
            one, other = (("", {}, x[2]) for x in (one, other))
        (start, zone), (then, of) = _time(one, zones), _time(other, zones)
        return _in_zone(then, of, zone) - start

    def as_planned(event: list[Line]) -> bool:
        whole, own = rest(series), rest(event)
        if "X-MICROSOFT-CDO-BUSYSTATUS" not in own:  # left out of one that has the series' own
            whole.pop("X-MICROSOFT-CDO-BUSYSTATUS", None)
        try:
            return (not since_start(event, "RECURRENCE-ID") and since_start(event, "DTEND") == since_start(series, "DTEND")
                    and own == whole)
        except (Unclear, TypeError):  # can't be told, so it may be changed
            return False

    series = next((e for e in events if line(e, "RECURRENCE-ID") is None), None)
    if series is None:
        raise Unclear("the text has no series")
    return (len({day for n, _, v in series if n == "EXDATE" for day in v.split(",")})
            + sum(not as_planned(e) for e in events if line(e, "RECURRENCE-ID")))


def identity(text: str) -> tuple[str, dt.date | None] | None:
    """What an invitation and its event in the calendar have in common: the
    meeting's own identifier and, for one date of a series, the day it was
    planned on. The whole series has the same identifier, and no day."""
    events, zones = _components(text)
    found = [{line[0]: line for line in lines} for lines in events]
    one = next((x for x in found if "RECURRENCE-ID" not in x), found[0] if found else {})
    if "UID" not in one:
        return None
    when = _in_zone(*_time(one["RECURRENCE-ID"], zones), None).date() if "RECURRENCE-ID" in one else None
    return one["UID"][2].strip(), when


class _Series:
    """What the text says of a series: `first` (its start, in its time zone
    `zone`), `length`, `rule`, its end `count` or `until`, and `gone`, the
    times of the occurrences that were moved, changed or deleted."""

    def __init__(self, text: str):
        events, zones = _components(text)
        masters, gone, own = [], set(), []
        for lines in events:
            found: dict[str, list[Line]] = {}
            for line in lines:
                found.setdefault(line[0], []).append(line)
            if "RECURRENCE-ID" in found:
                gone.add(_time(found["RECURRENCE-ID"][0], zones))
                own.append([_time(found[x][0], zones) if x in found else None for x in ("RECURRENCE-ID", "DTSTART", "DTEND")])
            else:
                masters.append(found)
        if len(masters) != 1:
            raise Unclear(f"its text holds {len(masters)} series")
        series = masters[0]
        if not all(len(series.get(x, ())) == 1 for x in ("DTSTART", "DTEND", "RRULE")) or "RDATE" in series or "EXRULE" in series:
            raise Unclear("its text has no single start, end and rule")
        first, zone = _time(series["DTSTART"][0], zones)
        length = _in_zone(*_time(series["DTEND"][0], zones), zone) - first
        for name, params, value in series.get("EXDATE", ()):
            gone.update(_time((name, params, one), zones) for one in value.split(","))
        rule = {}
        for part in series["RRULE"][0][2].strip().strip(";").split(";"):
            key, _, value = part.partition("=")
            rule[key.strip().upper()] = value.strip()
        count, until = _whole(rule, "COUNT"), None
        if "UNTIL" in rule:
            until = _in_zone(*_time(("UNTIL", {}, rule["UNTIL"]), zones), zone).date() if rule["UNTIL"].upper().endswith("Z") \
                else _time(("UNTIL", {}, rule["UNTIL"]), zones)[0].date()
        self.first, self.zone, self.length, self.rule, self.count, self.until, self.gone = first, zone, length, rule, count, until, gone
        self.own = own

    def changed_ones(self) -> Iterator[tuple[dt.datetime, Times]]:
        """(when it was planned to begin, its times now), here, of each
        occurrence with an event of its own. One that was only looked at has
        one too, at its planned time."""
        for when, starts, ends in self.own:
            start = _in_zone(*(starts or when), None)
            yield _in_zone(*when, None), (start, _in_zone(*ends, None) if ends else start + self.length)

    def kept(self) -> Iterator[Times]:
        """(start, end) here of each occurrence that is as planned, in order."""
        skip = {_in_zone(when, z, self.zone).date() for when, z in self.gone}
        # The days are the series' own time zone's, which can be a day off from here.
        try:
            for n, day in enumerate(_days(self.first.date(), self.rule)):
                if (self.count is not None and n >= self.count) or (self.until and day > self.until):
                    return
                if day not in skip:
                    clock = dt.datetime.combine(day, self.first.time())
                    yield _in_zone(clock, self.zone, None), _in_zone(clock + self.length, self.zone, None)
        except OverflowError:  # past the year 9999
            return


def occurrences(text: str, start: dt.datetime, end: dt.datetime, begins: dt.datetime | None = None) -> list[tuple[dt.datetime, dt.datetime]]:
    """(start, end) of each occurrence between two times, in this computer's
    time as all of them are. The occurrences that were moved or changed are
    left out, as Outlook has an event for each; so are the deleted ones.
    `begins` is the start Outlook gives for the series, which its text has to
    agree with."""
    s = _Series(text)
    if begins is not None and _in_zone(s.first, s.zone, None) != begins:
        raise Unclear(f"its text has it start at {_in_zone(s.first, s.zone, None):%Y-%m-%d %H:%M}")
    out = []
    for times in s.kept():
        if times[0] >= end:
            break
        if times[1] > start:
            out.append(times)
    return out


def around(text: str, at: dt.datetime, days: Callable[..., Times] = lambda start, end: (start, end)) -> tuple[Times | None, Times | None]:
    """The occurrences before and after the one that begins at `at` now, each
    where it is now; the deleted ones don't count. `days` makes an all-day
    event's times its days."""
    s = _Series(text)
    own = [days(*times) for _, times in s.changed_ones()]
    before = max((t for t in own if t[0] < at), default=None)
    after = min((t for t in own if t[0] > at), default=None)
    for times in s.kept():
        times = days(*times)
        if times[0] > at:
            after = min(after or times, times)
            break
        if times[0] < at:
            before = max(before or times, times)
    return before, after


def planned_at(text: str, start: dt.datetime, days: Callable[..., Times] = lambda start, end: (start, end)) -> dt.datetime | None:
    """When the occurrence that has an event of its own, now at `start`, was
    planned to begin."""
    for when, times in _Series(text).changed_ones():
        if days(*times)[0] == start:
            return days(when, when)[0]
    return None


def pattern(text: str) -> dict[str, object]:
    """How a series repeats, in the words outlook_create_event takes."""
    s = _Series(text)
    rule, freq, step = s.rule, s.rule.get("FREQ", "").upper(), _whole(s.rule, "INTERVAL", 1)
    all_days = _days(s.first.date(), rule)
    next(_days(s.first.date(), rule))  # Unclear, if the rule is
    if freq == "MONTHLY" and step % 12 == 0:  # Outlook counts years in months
        freq, step = "YEARLY", step // 12
    out: dict[str, object] = {"every": {"DAILY": "day", "WEEKLY": "week", "MONTHLY": "month", "YEARLY": "year"}[freq], "interval": step}
    if "BYDAY" in rule or freq == "WEEKLY":
        days, place = _weekdays(rule, s.first.weekday())
        out["days"] = [WEEK[d] for d in sorted(days)]
        if freq != "WEEKLY":
            out["which"] = {1: "first", 2: "second", 3: "third", 4: "fourth"}.get(place, "last")
    elif freq != "DAILY":
        day = _whole(rule, "BYMONTHDAY", s.first.day)
        out["day_of_month"] = 31 if day == -1 else day
    if freq == "YEARLY":
        out["month"] = _whole(rule, "BYMONTH", s.first.month)
    until, count = s.until, s.count
    if until and until.year > 4000:  # another program's way to say that it has no end
        until = None
    if count:
        until = next(itertools.islice(all_days, count - 1, None), None)
    elif until:
        count = sum(1 for _ in itertools.takewhile(lambda d: d <= until, all_days))
    return {**out, "from": s.first.date().isoformat(), "until": until and until.isoformat(), "count": count, "changed_occurrences": changed(text)}
