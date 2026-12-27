"""Making and changing a series on Windows, against a fake that does what
Outlook did (docs/PROBES.md, 2026-12-27): any change of the pattern drops the
moved, changed and deleted occurrences, and moves the end."""

from __future__ import annotations

import datetime as dt
import itertools

import pytest
from pydantic import ValidationError

from ms_outlook_mcp.backend.win import DAY_MASK, PROP_FINVITED, PROP_LAST_SENT, PROP_NEW_PATTERN, WEEK, WHICH, WinBackend
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.recurrence import planned
from ms_outlook_mcp.tools import CreateEvent, Recurrence, RecurrenceChange, UpdateEvent

D, UTC = dt.datetime, dt.timezone.utc
NONE = D(4500, 12, 31, tzinfo=UTC)
MONDAYS = [f"2027-{x}" for x in ("01-04", "01-11", "01-18", "01-25", "02-01", "02-08", "02-15", "02-22")]


class Missing(RuntimeError):
    """What Outlook says of a Save or Send that is done."""

    hresult = -2147352573

    def __init__(self):
        super().__init__("Member not found.")


class NotThere(RuntimeError):
    """An error in Outlook's own words, as pywin32 has it: its code is the last."""
    hresult = -2147352567

    def __init__(self, text, code=-2147467259):
        super().__init__(text)
        self.excepinfo = (4096, "Microsoft Outlook", text, None, 0, code)


class Few(list):
    """An Outlook collection."""

    Count = property(len)

    def Item(self, i):
        return self[i - 1]


class Who:
    Resolved, Type = True, 1

    def __init__(self, name, answer=0):
        self.Name, self.MeetingResponseStatus = name, answer


class Zone:
    def __init__(self, id):
        self.ID = id


def behind(local):
    """New York is 7 hours behind here, and 6 from the 14th of March to the 25th."""
    return dt.timedelta(hours=6 if (3, 14) <= (local.month, local.day) < (3, 26) else 7)


class Outlook:
    """Its time zones, and an unsaved event, which tells the first day of the week."""

    week = "sun"

    def __init__(self):
        self.CurrentTimeZone, self.TimeZones = Zone("here"), self

    def Item(self, id):
        return Zone(id)

    def ConvertTime(self, x, one, other):
        assert x.tzinfo is UTC and one.ID != other.ID
        return x - behind(x) if one.ID == "here" else x + behind(x)

    def CreateItem(self, kind):
        class Unsaved:
            GetRecurrencePattern = lambda s: type("P", (), {"Occurrences": (WEEK.index(self.week) - WEEK.index("sun")) % 7 or 7})()
        return Unsaved()


class Day:
    """One occurrence."""

    MeetingStatus, planned = 0, False
    RecurrenceState = property(lambda self: 3 if self.series.rp.own.get(self.day) is self and not self.planned else 2)

    def __init__(self, series, day):
        rp = series.rp
        self.__dict__.update(series=series, day=day, Start=series.local(D.combine(day, rp.StartTime.time(), UTC)), Duration=rp.Duration, OriginalDate=None,
                             Attachments=Few(series.Attachments), Recipients=Few(series.Recipients),
                             **{n: getattr(series, n) for n in ("Subject", "Location", "Body", "AllDayEvent", "BusyStatus", "Importance", "ReminderSet", "ReminderMinutesBeforeStart")})
        self.__dict__["OriginalDate"] = self.Start

    def __setattr__(self, name, value):
        self.series.log.append((str(self.day), name))
        if name == "ReminderMinutesBeforeStart":
            self.__dict__["ReminderSet"] = True
        if name == "Start":
            self.__dict__["planned"] = False
        self.__dict__[name] = value

    def Save(self):
        if self.series.refuses == str(self.day):
            raise RuntimeError("can't move")
        rp, to = self.series.rp, lambda o: self.series.there(o.Start).date()
        low, high = sorted((self.day, to(self)))
        there = {to(o) if o else None for d, o in rp.own.items() if d != self.day} | set(itertools.takewhile(lambda d: d <= high, rp.days())) - {*rp.own, self.day}
        if low != high and any(low <= d <= high for d in there if d):
            raise RuntimeError("Cannot save this item.")
        rp.own[self.day] = self

    def Delete(self):
        self.series.rp.own[self.day] = None


class Pattern:
    """A RecurrencePattern. What is set reaches the series when it is saved."""

    def __init__(self, series, **has):
        self.__dict__.update(series=series, own={}, StartTime=D(1899, 12, 30, 9, tzinfo=UTC), Duration=30, PatternStartDate=D(2027, 1, 4, tzinfo=UTC), RecurrenceType=1, Interval=1,
                             DayOfWeekMask=2, Instance=0, DayOfMonth=0, MonthOfYear=0, NoEndDate=False, PatternEndDate=D(2027, 2, 22, tzinfo=UTC), touched=False, week="sun")
        self.__dict__.update(has)

    def days(self):
        r = WinBackend._rhythm(self)
        return itertools.takewhile(lambda d: D(d.year, d.month, d.day, tzinfo=UTC) <= self.PatternEndDate, planned(self.PatternStartDate.date(), **r, week=self.week))

    @property
    def Occurrences(self):
        return 10 if self.NoEndDate else len(list(self.days()))

    def __setattr__(self, name, value):
        self.__dict__["touched"] = True
        self.series.log.append(("pattern", name))
        if name == "Occurrences":  # one more for each that is deleted
            more = sum(o is None for o in self.own.values())
            self.__dict__["NoEndDate"] = False
            last = next(itertools.islice(planned(self.PatternStartDate.date(), **WinBackend._rhythm(self), week=self.week), value + more - 1, None))
            self.__dict__["PatternEndDate"] = D(last.year, last.month, last.day, tzinfo=UTC)
            return
        if name == "NoEndDate":
            self.__dict__["PatternEndDate"] = NONE
        elif name == "PatternEndDate":
            self.__dict__["NoEndDate"] = False
        elif not self.NoEndDate and name not in ("StartTime", "Duration"):  # Outlook moves the end with the days
            self.__dict__["PatternEndDate"] = self.PatternEndDate + dt.timedelta(days=7)
        if name == "Interval" and self.RecurrenceType == 6:
            self.__dict__["MonthOfYear"] = 1
        if name == "RecurrenceType":
            self.__dict__.update(Interval=1, DayOfWeekMask=0, Instance=0, DayOfMonth=0, MonthOfYear=0, week=self.series.outlook.week)
        self.__dict__[name] = value

    @property
    def Exceptions(self):
        def one(d, o):
            return type("Exception_", (), {"OriginalDate": D(d.year, d.month, d.day, tzinfo=UTC) if o is None else o.OriginalDate, "Deleted": o is None, "AppointmentItem": o})()
        to = {d: o.Start.date() for d, o in self.own.items() if hasattr(o, "Start")}
        gone = [one(d, None) for d, t in sorted(to.items()) if any(d < x <= t for x in self.own)]  # moved on past another: there as deleted too
        hidden = {x for x, o in self.own.items() if o is None and any(t <= x < d for d, t in to.items())}  # one was moved back past it
        return Few(gone + [one(d, o) for d, o in sorted(self.own.items()) if d not in hidden])

    def GetOccurrence(self, at):
        for o in filter(None, self.own.values()):  # a changed one, by the time it has
            if o.Start == at:
                return o
        at = at if self.series.StartTimeZone.ID == "here" else at - behind(at)
        day = at.date()
        if at.time() != self.StartTime.time() or day in self.own or day not in self.days():
            raise NotThere("no such occurrence")
        return Day(self.series, day)


class Series:
    """The whole series: Outlook refuses Start, End and AllDayEvent on it."""

    MeetingStatus, RecurrenceState, EntryID, refuses, sent = 0, 1, "S", None, False
    AllDayEvent, Subject, Location, Body, BusyStatus, Importance, ReminderSet, ReminderMinutesBeforeStart = False, "Stand-up", "", "", 2, 1, True, 15

    def __init__(self, **has):
        self.__dict__.update(log=[], saved=0, Attachments=Few(), Recipients=Few(), outlook=Outlook(), StartTimeZone=Zone("here"))
        self.__dict__["rp"] = Pattern(self, **has)
        self.__dict__["props"] = props = {}  # one that is not there is an error, as in Outlook
        self.__dict__["PropertyAccessor"] = type("P", (), {"GetProperty": lambda s, n: self.sent if n == PROP_FINVITED else props[n],
                                                           "SetProperty": lambda s, n, value: props.update({n: value})})()

    def GetRecurrencePattern(self):
        return self.rp

    def local(self, x):
        return x if self.StartTimeZone.ID == "here" else x + behind(x)

    def there(self, x):
        return x if self.StartTimeZone.ID == "here" else x - behind(x)

    def __setattr__(self, name, value):
        assert name not in ("Start", "End", "AllDayEvent") or self.RecurrenceState == 0, "The object does not support this method."
        self.log.append(("series", name))
        self.__dict__[name] = value

    def Save(self):
        self.__dict__["saved"] += 1
        if self.rp.touched:
            self.rp.__dict__.update(own={}, touched=False)
        self.__dict__["RecurrenceState"] = 1
        if self.__dict__.pop("stuck", False):  # once, and by then the changed ones are gone
            raise Missing

    def shown(self):
        """Its days as the calendar shows them; "+" marks one that has something of its own."""
        rp, out = self.rp, []
        for day in itertools.islice(rp.days(), 12):
            o = rp.own.get(day, day)
            if o is not None:
                out.append(str(day) if o == day else f"{o.Start:%Y-%m-%d %H:%M}+")
        return out


def backend(series):
    b = object.__new__(WinBackend)
    b._appointment, b.app = lambda id: series, lambda: series.outlook
    b._attachments = lambda x, event: [{"name": n} for n in x.Attachments]
    b._event_result = lambda a, note=None, invited=False: {"note": note}
    return b


def update(series, id="1", **fields):
    return backend(series).update_event(UpdateEvent(id=id, **fields))


def with_changes(**has):
    """Monday 11 January moved to Tuesday at 10:00, the 18th deleted, and the
    25th in another room without a reminder."""
    s = Series(**has)
    moved, room = Day(s, dt.date(2027, 1, 11)), Day(s, dt.date(2027, 1, 25))
    moved.__dict__.update(Start=D(2027, 1, 12, 10, tzinfo=UTC), Duration=45)
    room.__dict__.update(Location="Room 5", ReminderSet=False)
    s.rp.own.update({moved.day: moved, dt.date(2027, 1, 18): None, room.day: room})
    s.log.clear()
    return s


# -- the end ---------------------------------------------------------------

KEPT = ["2027-01-04", "2027-01-12 10:00+", "2027-01-25 09:00+"]


@pytest.mark.parametrize("change, days, until, count", [
    ({"until": "2027-03-08"}, [*KEPT, *MONDAYS[4:], "2027-03-01", "2027-03-08"], "2027-03-08", 10),
    ({"count": 5}, [*KEPT, "2027-02-01"], "2027-02-01", 5),  # five with the deleted one, not six
    ({"until": "2027-01-20"}, KEPT[:2], "2027-01-20", 3),  # the 25th is after the end
    ({"no_end": True}, [*KEPT, *MONDAYS[4:], "2027-03-01", "2027-03-08", "2027-03-15", "2027-03-22"], None, None),
])
def test_a_new_end_keeps_what_was_changed(change, days, until, count):
    s = with_changes()
    out = update(s, recurrence=change)
    assert s.shown() == days and "not_kept" not in out and (out["recurrence"]["until"], out["recurrence"]["count"]) == (until, count)
    own = s.rp.own[dt.date(2027, 1, 11)]
    assert (own.Duration, own.Subject, own.ReminderSet) == (45, "Stand-up", True)
    if len(days) > 3:
        assert (s.rp.own[dt.date(2027, 1, 25)].Location, s.rp.own[dt.date(2027, 1, 25)].ReminderSet) == ("Room 5", False)


@pytest.mark.parametrize("change", [{"until": "2027-02-22"}, {"count": 8}, {"every": "week"}, {"every": "week", "days": ["mon"], "until": "2027-02-22"}, {"interval": 1, "days": ["mon"]}])
def test_the_pattern_it_has_already_changes_nothing(change):
    s = with_changes()
    update(s, recurrence=change, subject="New")
    assert s.saved == 1 and not s.rp.touched and s.Subject == "New" and {who for who, _ in s.log} == {"series"}
    s = with_changes(NoEndDate=True, PatternEndDate=NONE)
    update(s, recurrence={"no_end": True})
    assert not s.log and s.saved == 1


# -- the time --------------------------------------------------------------


def test_a_new_time_keeps_what_was_changed():
    s = with_changes()
    out = update(s, subject="x", start="2027-01-04T10:30", end="2027-01-04T11:15")
    assert (s.rp.StartTime.time(), s.rp.Duration, s.Subject) == (dt.time(10, 30), 45, "x") and "new ids" in out["note"]
    assert s.shown() == ["2027-01-04", "2027-01-12 10:00+", "2027-01-25 10:30+", *MONDAYS[4:]]  # the end stays too
    assert s.rp.own[dt.date(2027, 1, 25)].Duration == 45 and s.rp.own[dt.date(2027, 1, 25)].Subject == "x"
    s = Series()
    update(s, start="2027-01-04T23:45")  # the length stays, past midnight too
    assert (s.rp.StartTime.time(), s.rp.Duration) == (dt.time(23, 45), 30)
    s = with_changes()
    s.rp.own[dt.date(2027, 1, 25)].__dict__["Duration"] = 90
    update(s, end="2027-01-04T10:00")
    assert (s.rp.StartTime.time(), s.rp.Duration, s.rp.own[dt.date(2027, 1, 25)].Duration) == (dt.time(9), 60, 90)


def test_the_same_time_again_does_not_touch_the_pattern():
    s = with_changes()
    update(s, subject="x", start="2027-01-04T09:00", end="2027-01-04T09:30", all_day=False)
    assert s.log == [("series", "Subject")] and s.saved == 1 and not s.rp.touched and len(s.rp.own) == 3


# -- other days ------------------------------------------------------------


@pytest.mark.parametrize("fields, days", [
    ({"recurrence": {"interval": 2, "count": 3}}, ["2027-01-04", "2027-01-18", "2027-02-01"]),
    ({"recurrence": {"days": ["tue"], "until": "2027-01-20"}}, ["2027-01-05", "2027-01-12", "2027-01-19"]),
    ({"recurrence": {"days": ["wed", "mon"], "count": 3}}, ["2027-01-04", "2027-01-06", "2027-01-11"]),
    ({"recurrence": {"every": "month", "which": "last", "days": ["thu"], "count": 3}}, ["2027-01-28", "2027-02-25", "2027-03-25"]),
    ({"recurrence": {"every": "month", "which": "second", "days": ["mon", "tue", "wed", "thu", "fri"], "count": 2}}, ["2027-01-04", "2027-02-02"]),
    ({"recurrence": {"every": "month", "count": 2}}, ["2027-01-04", "2027-02-04"]),
    ({"recurrence": {"every": "month", "count": 3}, "start": "2027-01-31T09:00"}, ["2027-01-31", "2027-02-28", "2027-03-31"]),
    ({"recurrence": {"every": "year", "which": "last", "days": ["thu"], "count": 2}, "start": "2027-11-01T09:00"}, ["2027-11-25", "2028-11-30"]),
    ({"recurrence": {"every": "year", "interval": 2, "count": 2}}, ["2027-01-04", "2029-01-04"]),
    ({"recurrence": {"every": "day", "interval": 3, "count": 3}}, ["2027-01-04", "2027-01-07", "2027-01-10"]),
    ({"recurrence": {"every": "week", "count": 2}, "start": "2027-01-06T14:00"}, ["2027-01-06", "2027-01-13"]),
    ({"recurrence": {"every": "week", "days": ["mon"], "count": 2}, "start": "2027-01-11T09:00"}, ["2027-01-11", "2027-01-18"]),  # the same days from later on
    ({"recurrence": {"every": "week", "interval": 2, "days": ["mon"], "count": 2}, "start": "2027-01-07T09:00"}, ["2027-01-11", "2027-01-25"]),  # the next Monday
])
def test_other_days(fields, days):
    s = Series()
    out = update(s, **fields)
    assert s.shown() == days and s.saved == 1 and "new ids" in out["note"] and out["recurrence"]["from"] == days[0]  # it starts on a day it has
    if "T14" in fields.get("start", ""):
        assert s.rp.StartTime.time() == dt.time(14)


def test_without_every_only_what_is_given_changes():
    s = Series(RecurrenceType=3, DayOfWeekMask=16, Instance=5, Interval=2, NoEndDate=True, PatternEndDate=NONE, PatternStartDate=D(2027, 1, 28, tzinfo=UTC))
    out = update(s, recurrence={"days": ["fri"]})["recurrence"]
    assert (out["every"], out["interval"], out["days"], out["which"], out["until"]) == ("month", 2, ["fri"], "last", None)
    assert [n for who, n in s.log if who == "pattern"][-1] == "NoEndDate"  # said again, as the last thing: no end stays no end
    assert update(s, recurrence={"every": "month"})["recurrence"] == {"every": "month", "interval": 1, "days": ["fri"], "which": "last", "from": "2027-01-29", "until": None, "count": None, "changed_occurrences": 0}
    out = update(s, recurrence={"every": "month"}, start="2027-02-10T09:00")["recurrence"]  # another first date says it anew
    assert out == {"every": "month", "interval": 1, "day_of_month": 10, "from": "2027-02-10", "until": None, "count": None, "changed_occurrences": 0}
    s = Series(RecurrenceType=2, DayOfWeekMask=0, DayOfMonth=31, PatternStartDate=D(2027, 2, 28, tzinfo=UTC), NoEndDate=True, PatternEndDate=NONE)
    assert update(s, recurrence={"interval": 2})["recurrence"]["day_of_month"] == 31  # not the 28th
    assert update(s, recurrence={"interval": 2}, start="2027-03-05T09:00")["recurrence"]["day_of_month"] == 5


def test_changed_ones_stay_where_the_new_days_have_them():
    s = with_changes()
    out = update(s, recurrence={"days": ["mon", "wed"], "until": "2027-02-01"})
    assert s.shown() == ["2027-01-04", "2027-01-06", "2027-01-12 10:00+", "2027-01-13", "2027-01-20", "2027-01-25 09:00+", "2027-01-27", "2027-02-01"] and "not_kept" not in out


def test_a_change_that_would_lose_some_asks_first():
    s = with_changes()
    with pytest.raises(OutlookError, match="2 occurrence.*2027-01-11 .changed.*nothing on that day; 2027-01-25 .changed.*reset_changed_occurrences"):
        update(s, subject="x", recurrence={"interval": 2, "until": "2027-02-22"})
    assert not s.saved and not s.log and not s.rp.touched
    out = update(s, recurrence={"interval": 2, "until": "2027-02-22"}, reset_changed_occurrences=True)
    assert s.shown() == ["2027-01-04", "2027-02-01", "2027-02-15"]  # 18 January is still deleted
    assert out["not_kept"] == [{"date": d, "was": "changed", "why": "the new pattern has nothing on that day", "had": had} for d, had in (
        ("2027-01-11", {"start": "2027-01-12T10:00:00", "minutes": 45}), ("2027-01-25", {"location": "Room 5"}))]


def test_one_moved_onto_another_new_day_asks_first():
    s = with_changes()
    with pytest.raises(OutlookError, match="2027-01-11 .changed.: it was moved to 2027-01-12, on or past another day"):
        update(s, recurrence={"days": ["mon", "tue"], "until": "2027-02-22"})


@pytest.mark.parametrize("own, words", [
    ({"Body": "Bring the plan"}, "own description"), ({"Attachments": Few(["a.pdf"])}, "own attachments"), ({"Recipients": Few([Who("Dana")])}, "own attendees")])
def test_what_an_occurrence_can_not_be_given_again_asks_first(own, words):
    s = with_changes()
    s.rp.own[dt.date(2027, 1, 25)].__dict__.update(own)
    with pytest.raises(OutlookError, match=f"1 occurrence.*2027-01-25 .changed.: it has its {words}"):
        update(s, recurrence={"until": "2027-03-08"})
    assert not s.saved
    out = update(s, recurrence={"until": "2027-03-08"}, reset_changed_occurrences=True)
    one = s.rp.own[dt.date(2027, 1, 25)]
    assert one.Location == "Room 5" and one.Body == own.get("Body", "") and words in out["not_kept"][0]["why"] and len(out["not_kept"]) == 1
    assert "had" not in out["not_kept"][0]  # its room is there again


def test_one_outlook_does_not_take_is_told_and_the_others_are_kept():
    s = with_changes()
    s.__dict__["refuses"] = "2027-01-11"
    out = update(s, recurrence={"until": "2027-03-08"})
    assert s.shown()[:3] == ["2027-01-04", "2027-01-11", "2027-01-25 09:00+"]
    assert [x["date"] for x in out["not_kept"]] == ["2027-01-11"] and "can't move" in out["not_kept"][0]["why"]
    assert out["not_kept"][0]["had"] == {"start": "2027-01-12T10:00:00", "minutes": 45}


def test_one_that_can_not_be_read_asks_first():
    s = with_changes()
    del s.rp.own[dt.date(2027, 1, 25)].__dict__["Start"]
    with pytest.raises(OutlookError, match="2027-01-25 .changed.: it can't be read"):
        update(s, recurrence={"until": "2027-03-08"})
    log = len(s.log)
    (one,) = update(s, recurrence={"until": "2027-03-08"}, reset_changed_occurrences=True)["not_kept"]
    assert one["why"].startswith("it can't be read") and "did not take" not in one["why"] and s.log[log:] and not any(who == "2027-01-25" for who, _ in s.log)
    s = with_changes()
    del s.rp.own[dt.date(2027, 1, 25)].__dict__["Start"]
    with pytest.raises(OutlookError, match="2027-01-25 .changed.: it can't be read"):  # and that is the reason also when its day goes
        update(s, recurrence={"days": ["tue"], "until": "2027-03-08"})


def test_whole_days_come_before_the_times():
    s = with_changes()
    s.rp.own[dt.date(2027, 1, 11)].__dict__.update(AllDayEvent=True, Start=D(2027, 1, 12, tzinfo=UTC), Duration=1440, ReminderMinutesBeforeStart=60, ReminderSet=False)
    update(s, recurrence={"until": "2027-03-08"})
    assert [n for d, n in s.log if d == "2027-01-11"] == ["AllDayEvent", "Start", "Duration", "ReminderMinutesBeforeStart", "ReminderSet"]
    assert s.rp.own[dt.date(2027, 1, 11)].ReminderSet is False


@pytest.mark.parametrize("year, first, sent, told", [(2099, 5, True, True), (2099, 5, False, False), (2020, 6, True, False)])  # 2020 is past
def test_the_answer_says_that_cancellations_go_out_again(year, first, sent, told):
    s = Series(PatternStartDate=D(year, 1, first, tzinfo=UTC), PatternEndDate=D(year, 2, 9, tzinfo=UTC))
    s.__dict__.update(MeetingStatus=1, Recipients=Few([Who("Dana")]), sent=sent)
    s.rp.own[dt.date(year, 1, first + 7)] = None
    note = update(s, recurrence={"until": f"{year}-03-09"})["note"]
    assert "NOT sent" in note and ("cancellation, again, for each upcoming date that is deleted (1)" in note) == told


# -- found by a review, and then in Outlook --------------------------------


def moved(s, day, to, **own):
    o = Day(s, dt.date(2027, 1, day))
    o.__dict__.update(Start=D(2027, 1, to, 9, tzinfo=UTC), **own)
    s.rp.own[o.day] = o


@pytest.mark.parametrize("other", [None, 22])  # the 18th deleted, or moved to the 22nd
@pytest.mark.parametrize("change", [{"recurrence": {"until": "2027-03-01"}}, {"start": "2027-01-04T10:00"}, {"recurrence": {"every": "week", "days": ["mon"], "count": 7}, "start": "2027-01-11T09:00"}])
def test_one_moved_past_another_changed_one_stays_there(other, change):
    """Outlook has such a one in its list twice, as deleted too, and does not
    move it before the other one is out of the way."""
    s = Series()
    s.rp.own[dt.date(2027, 1, 18)] = None
    if other:
        moved(s, 18, other)
    moved(s, 11, 19)
    out = update(s, **change)
    assert "not_kept" not in out and out["recurrence"]["changed_occurrences"] == 2
    assert {d.day: o and o.Start.day for d, o in s.rp.own.items()} == {11: 19, 18: other}


def test_one_moved_to_before_the_new_end_is_not_dropped_without_a_word():
    s = Series()
    moved(s, 25, 19)
    s.rp.own[dt.date(2027, 1, 18)] = None
    with pytest.raises(OutlookError, match="1 occurrence.*2027-01-25 .changed.: it was moved to 2027-01-19, but its own day is after the new end"):
        update(s, recurrence={"until": "2027-01-20"})
    out = update(s, recurrence={"until": "2027-01-20"}, reset_changed_occurrences=True)
    assert s.shown() == MONDAYS[:2] and out["not_kept"][0]["had"] == {"start": "2027-01-19T09:00:00", "minutes": 30}


@pytest.mark.parametrize("fields, days", [
    ({"recurrence": {"days": ["tue"], "until": "2027-02-01"}}, ["2027-01-05", "2027-01-12", "2027-01-19", "2027-01-26"]),
    ({"recurrence": {"days": ["mon", "wed"], "until": "2027-01-12"}}, ["2027-01-04", "2027-01-06", "2027-01-11"]),
])
def test_a_deleted_one_the_new_days_do_not_have_needs_no_question(fields, days):
    s = Series()
    s.rp.own[dt.date(2027, 1, 18)] = None
    assert "not_kept" not in update(s, **fields) and s.shown() == days


def test_moved_onto_a_deleted_day_or_past_the_end_is_kept():
    s = Series()
    s.rp.own[dt.date(2027, 1, 18)] = None
    moved(s, 11, 18)
    assert "not_kept" not in update(s, start="2027-01-11T09:00", recurrence={"every": "week", "days": ["mon"], "until": "2027-03-01"}) and s.rp.own[dt.date(2027, 1, 11)].Start.day == 18
    s = Series(PatternEndDate=D(2027, 1, 18, tzinfo=UTC))
    moved(s, 18, 26)
    assert "not_kept" not in update(s, recurrence={"days": ["mon", "wed"], "until": "2027-01-18"}) and s.shown()[-1] == "2027-01-26 09:00+"


def test_a_reminder_that_is_off_stays_off():
    s = Series()
    s.__dict__["ReminderSet"] = False
    moved(s, 11, 12, ReminderSet=False, ReminderMinutesBeforeStart=60)
    update(s, recurrence={"until": "2027-03-01"})
    assert s.rp.own[dt.date(2027, 1, 11)].ReminderSet is False


def test_answers_for_one_date_are_told():
    s = Series()
    s.__dict__.update(MeetingStatus=1, sent=True, Recipients=Few([Who("Dana", 3), Who("Omer", 3)]))
    moved(s, 11, 12, Recipients=Few([Who("Dana", 4), Who("Omer", 3)]))
    moved(s, 25, 25, Recipients=Few([Who("Dana", 3), Who("Omer", 5)]))  # nothing of its own but that Omer has not answered
    assert "for one date alone are not kept: Dana declined 2027-01-11." in update(s, recurrence={"until": "2027-03-01"})["note"]
    assert list(s.rp.own) == [dt.date(2027, 1, 11)]


def test_an_all_day_one_moved_past_another_is_found_by_its_id():
    """It is in the list as deleted too, at the same midnight."""
    s = Series(StartTime=D(1899, 12, 30, tzinfo=UTC), Duration=1440)
    s.__dict__.update(MessageClass="IPM.Appointment", IsRecurring=True)
    s.rp.own[dt.date(2027, 1, 18)] = None
    one = Day(s, dt.date(2027, 1, 11))
    one.__dict__["Start"] = D(2027, 1, 19, tzinfo=UTC)
    s.rp.own[one.day] = one
    assert [x.Deleted for x in s.rp.Exceptions][:2] == [True, False]
    b = object.__new__(WinBackend)
    b._item = lambda id: s
    assert b._appointment("S@2027-01-11T00:00") is one
    with pytest.raises(OutlookError, match="no occurrence planned"):
        b._appointment("S@2027-01-18T00:00")


SUNDAYS_AND_MONDAYS = {"DayOfWeekMask": 3, "Interval": 2, "PatternStartDate": D(2027, 1, 10, tzinfo=UTC)}


@pytest.mark.parametrize("own, theirs, change, days", [
    ("sun", "mon", {"count": 4}, ["2027-01-10", "2027-01-24", "2027-02-01"]),  # as Outlook had it: 10, 18, 24 January, 1 February
    ("mon", "sun", {"count": 4}, ["2027-01-10", "2027-01-11", "2027-01-23 09:00+", "2027-01-25"]),
    ("mon", "sun", {"days": ["sun", "mon", "wed"], "count": 5}, ["2027-01-10", "2027-01-18", "2027-01-20", "2027-01-23 09:00+", "2027-02-01"]),  # new days, by Outlook's own week
])
def test_the_weeks_of_a_series_begin_as_they_did(own, theirs, change, days):
    """Every 2 weeks on Sunday and Monday: which Monday follows the Sunday
    depends on the first day of the week when the series was made."""
    s = Series(**SUNDAYS_AND_MONDAYS, week=theirs)
    s.outlook.week = own
    if theirs == "mon":
        s.rp.own[dt.date(2027, 1, 18)] = None
    else:
        moved(s, 24, 23)
    update(s, recurrence=change)
    assert s.shown() == days


def test_days_are_worked_out_only_to_count_them():
    """Another time or last day needs none of it, so it can't fail on it."""
    for change in ({"start": "2027-01-10T10:00", "end": "2027-01-10T10:30"}, {"recurrence": {"until": "2027-03-08"}}, {"recurrence": {"no_end": True}}):
        s = Series(**SUNDAYS_AND_MONDAYS)
        s.rp.own[dt.date(2027, 1, 24)] = None
        b = backend(s)
        b._week_start_of = b._week_start = lambda *a: 1 / 0
        out = b.update_event(UpdateEvent(id="1", **change))
        assert "not_kept" not in out and s.rp.own == {dt.date(2027, 1, 24): None}


def test_more_times_than_the_calendar_has():
    s = with_changes()
    with pytest.raises(OutlookError, match="calendar ends before that pattern has come 999 times; nothing was changed"):
        update(s, recurrence={"every": "year", "interval": 99, "count": 999})
    assert not s.saved and not s.rp.touched


def test_days_that_can_not_be_worked_out_are_left_alone():
    s = Series(**SUNDAYS_AND_MONDAYS)
    s.rp.own[dt.date(2027, 1, 24)] = None
    s.rp.__dict__["GetOccurrence"] = lambda at: (_ for _ in ()).throw(NotThere("no such occurrence"))
    with pytest.raises(OutlookError, match="could not be worked out.*nothing was changed"):
        update(s, recurrence={"count": 4})
    assert not s.saved and not s.log


def new_york():
    """Mondays at 9 in New York, 16:00 here, and 15:00 where only it has summer time."""
    s = Series(PatternStartDate=D(2027, 3, 1, tzinfo=UTC), PatternEndDate=D(2027, 4, 5, tzinfo=UTC))
    s.__dict__["StartTimeZone"] = Zone("Eastern Standard Time")
    room, day = Day(s, dt.date(2027, 3, 15)), Day(s, dt.date(2027, 3, 29))
    assert room.Start.hour == 15 and day.Start.hour == 16
    room.__dict__["Location"] = "Room 7"
    day.__dict__["Start"] = D(2027, 3, 30, 10, tzinfo=UTC)
    s.rp.own.update({room.day: room, dt.date(2027, 3, 22): None, day.day: day})
    s.log.clear()
    return s


def test_a_series_of_another_time_zone():
    s = new_york()
    out = update(s, recurrence={"until": "2027-04-26"})
    assert "not_kept" not in out and s.shown() == ["2027-03-01", "2027-03-08", "2027-03-15 15:00+", "2027-03-30 10:00+", "2027-04-05", "2027-04-12", "2027-04-19", "2027-04-26"]
    assert out["recurrence"]["changed_occurrences"] == 3
    late = Series(PatternStartDate=D(2027, 3, 1, tzinfo=UTC), PatternEndDate=D(2027, 4, 5, tzinfo=UTC), StartTime=D(1899, 12, 30, 20, tzinfo=UTC))
    late.__dict__["StartTimeZone"] = Zone("Eastern Standard Time")  # Monday evening there is Tuesday here
    tuesday = Day(late, dt.date(2027, 3, 8))
    tuesday.__dict__["Start"] = D(2027, 3, 9, 5, tzinfo=UTC)
    late.rp.own[tuesday.day] = tuesday
    assert "not_kept" not in update(late, recurrence={"days": ["mon", "tue"], "until": "2027-04-26"}) and late.shown()[2] == "2027-03-09 05:00+"
    assert list(late.rp.own) == [dt.date(2027, 3, 8)]  # nothing else counts as changed or deleted
    with pytest.raises(OutlookError, match="starts on, 2027-03-02;"):
        update(late, start="2027-03-03T17:00")
    out = update(s, start="2027-03-01T17:00", end="2027-03-01T17:45")  # an hour later here is an hour later there
    assert (s.rp.StartTime.time(), s.rp.Duration) == (dt.time(10), 45) and "not_kept" not in out and s.rp.own[dt.date(2027, 3, 15)].Start.hour == 16
    s = new_york()
    update(s, start="2027-03-01T16:00", end="2027-03-01T16:30")  # the time it has
    assert not s.log
    with pytest.raises(OutlookError, match="starts on, 2027-03-01;"):
        update(s, start="2027-03-02T17:00")
    with pytest.raises(OutlookError, match="starts 2027-03-01T16:00;"):
        update(s, end="2027-03-01T10:00")
    out = update(s, start="2027-03-02T02:00", recurrence={"every": "week", "count": 2})  # still Monday evening there
    assert (s.rp.StartTime.time(), out["recurrence"]["from"], out["recurrence"]["days"]) == (dt.time(19), "2027-03-01", ["mon"])


def test_an_all_day_series_has_no_time_zone():
    s = Series(StartTime=D(1899, 12, 30, tzinfo=UTC), Duration=1440)
    s.rp.own[dt.date(2027, 1, 11)] = None
    s.__dict__.update(AllDayEvent=True, StartTimeZone=Zone("Eastern Standard Time"), local=lambda x: x)
    s.rp.__dict__["GetOccurrence"] = lambda at: Day(s, at.date())
    assert "not_kept" not in update(s, recurrence={"until": "2027-03-01"}) and list(s.rp.own) == [dt.date(2027, 1, 11)]


def test_an_end_before_the_first_day_there_really_is():
    s = Series(RecurrenceType=3, DayOfWeekMask=16, Instance=5, PatternEndDate=D(2027, 4, 1, tzinfo=UTC))  # from the 4th, but first on the 28th
    with pytest.raises(OutlookError, match="first day, 2027-01-28"):
        update(s, recurrence={"until": "2027-01-10"})


def test_every_two_weeks_keeps_the_days():
    s = Series(DayOfWeekMask=10)
    assert update(s, recurrence={"every": "week", "interval": 2, "count": 4})["recurrence"]["days"] == ["mon", "wed"]
    out = update(s, recurrence={"every": "week", "count": 4})["recurrence"]
    assert (out["interval"], out["days"]) == (1, ["mon", "wed"])
    s = Series(RecurrenceType=2, DayOfWeekMask=0, DayOfMonth=31, PatternStartDate=D(2027, 2, 28, tzinfo=UTC), PatternEndDate=D(2027, 6, 30, tzinfo=UTC))
    assert update(s, recurrence={"every": "month", "until": "2027-08-31"})["recurrence"]["day_of_month"] == 31


# -- refused, with nothing changed -----------------------------------------


@pytest.mark.parametrize("fields, words", [
    ({"start": "2027-01-18T10:00"}, "2027-01-04.*`recurrence` how it repeats"),
    ({"start": "2027-01-18T10:00", "recurrence": {"until": "2027-03-01"}}, "2027-01-04"),
    ({"end": "2027-01-04T08:00"}, "after `start`"),
    ({"end": "2027-01-18T10:00"}, "within a day"),
    ({"all_day": True}, "all-day"),
    ({"recurrence": {"days": ["tue"]}}, "ends on 2027-02-22, after 8 times.*`until`, `count` or `no_end`"),
    ({"recurrence": {"until": "2027-01-03"}}, "before the series' first day, 2027-01-04"),
    ({"recurrence": {"every": "month", "which": "last", "days": ["thu"], "until": "2027-01-20"}}, "first day, 2027-01-28"),
    ({"recurrence": {"which": "last", "count": 3}}, "every week now.*Say it whole"),
])
def test_a_series_is_left_alone(fields, words):
    s = Series()
    with pytest.raises(OutlookError, match=words):
        update(s, subject="x", **fields)
    assert not s.saved and not s.log and not s.rp.touched


def test_one_occurrence_has_no_pattern_of_its_own():
    s = Series()
    s.__dict__["RecurrenceState"] = 2
    with pytest.raises(OutlookError, match="whole series.*'S'"):
        update(s, id="S@2027-01-11T09:00", recurrence={"count": 3})
    assert not s.saved and not s.log


@pytest.mark.parametrize("error", [False, True])
@pytest.mark.parametrize("state, deleted", [(2, 0), (3, 0), (1, 1), (0, 1)])
def test_a_cancelled_occurrence_is_not_deleted_twice(state, deleted, error):
    """Sent, it is off the calendar, and Outlook answers a Delete with a
    message box that waits for the user. A series that Outlook sends with an
    error is off the calendar too, and any other that it does not send stays."""
    class Meeting:
        MeetingStatus, RecurrenceState, Subject, Start, Recipients = 1, state, "x", D(2027, 1, 18, 9), Few([Who("Dana")])
        there, deletes, sent = True, 0, "before"

        def Send(self):
            assert self.MeetingStatus == 5
            Meeting.there, Meeting.sent = state in (0, 1), "later"
            if error:
                raise Missing

        def Save(self):
            raise AssertionError("one that is cancelled is not saved before it is sent")

        def Delete(self):
            assert Meeting.there, "a message box opens"
            Meeting.there, Meeting.deletes = False, Meeting.deletes + 1

    def find(id):
        if not Meeting.there:
            raise OutlookError("The series has no occurrence planned then.")
        return Meeting()

    b = object.__new__(WinBackend)
    b._appointment, b._never_sent, b._removed, b._last_sent = find, lambda a: False, lambda a: [], lambda a: a.sent
    if error and state != 1:
        with pytest.raises(RuntimeError):
            b.cancel_meeting("S@2027-01-18T09:00", "")
        assert not Meeting.deletes
        return
    out = b.cancel_meeting("S@2027-01-18T09:00", "")
    assert out["told"] == ["Dana"] and not Meeting.there and Meeting.deletes == deleted
    assert ("can't be brought back from here" in out.get("note", "")) == (state != 0 and state != 1)


def sending(series, kind="outside address", removed=(), new_pattern=True):
    """A backend that sends the series, and what it sent: the series is "all"."""
    log, b = [], backend(series)
    if new_pattern:
        series.props[PROP_NEW_PATTERN] = "yes"
    own = [o for o in series.rp.own.values() if o]

    def send_all():
        log.append("all")
        series.props[PROP_LAST_SENT] = str(len(log))
        if new_pattern and log.count("all") == 1:  # it takes the changed ones for ones as planned
            for o in own:
                o.__dict__["planned"] = True
        if series.__dict__.get("odd"):  # it went out all the same
            raise Missing

    def send(o):
        log.append(str(o.day))
        if o.Start != o.OriginalDate and o.planned:
            series.__dict__["odd"] = True
    series.__dict__.update(MeetingStatus=1, Recipients=Few([Who("Dana")]), Send=send_all, Start=D(2027, 1, 4, 9, tzinfo=UTC))
    for o in own:
        o.__dict__.update(MeetingStatus=1, Recipients=Few([Who("Dana")]), Send=lambda o=o: send(o))
    b._attendee, b._removed = lambda r: {"name": r.Name, "type": "required", "kind": kind}, lambda a: list(removed)
    b._tell_removed = lambda id, who: log.append(("off", *who)) or {"told_removed": who}
    return b, log


@pytest.mark.parametrize("kind, dates", [("outside address", ["2027-01-11", "2027-01-25"]), ("person", []), ("group", [])])
def test_changed_dates_are_sent_to_outside_people(kind, dates):
    """To them the update of a series goes without the dates that were put back.
    The deleted ones Outlook cancels by itself."""
    s = with_changes()
    b, log = sending(s, kind, removed=["Ben"])
    out = b.send_meeting("1")
    assert log == ["all", *dates, ("off", "Ben")] and out.get("changed_dates_sent", []) == dates and "changed_dates_not_sent" not in out
    del log[:]
    s.__dict__["Recipients"] = Few([Who("Dana")])
    b._attendee = lambda r: {"name": r.Name, "type": "required", "kind": "outside address"}
    b.send_meeting("1")  # once only: Outlook sends them itself from now on
    assert log == ["all", ("off", "Ben")]


def test_without_a_new_pattern_outlook_sends_the_changed_dates_itself():
    b, log = sending(with_changes(), new_pattern=False)
    assert "changed_dates_sent" not in b.send_meeting("1") and log == ["all"]


def test_a_new_pattern_is_noted_until_the_dates_are_sent():
    s = with_changes()
    for x in (s, *filter(None, s.rp.own.values())):
        x.__dict__.update(MeetingStatus=1, Recipients=Few([Who("Dana")]))
    update(s, location="Room 1")
    assert not s.props
    update(s, recurrence={"until": "2027-03-08"})
    assert not s.props  # never sent: the first invitations take the changed dates along
    s.__dict__["sent"] = True
    update(s, location="Room 2")
    assert not s.props
    update(s, recurrence={"until": "2027-03-15"})
    assert s.props == {PROP_NEW_PATTERN: "yes"}
    b, log = sending(s)
    assert b.send_meeting("1")["changed_dates_sent"] == ["2027-01-11", "2027-01-25"] and s.props[PROP_NEW_PATTERN] == ""
    s = with_changes()  # not a meeting, and nothing says that none was sent
    s.__dict__["sent"] = None
    update(s, recurrence={"until": "2027-03-08"})
    assert not s.props


def test_each_date_is_sent_from_the_series_opened_anew():
    """Outlook crashed when dates were sent out of its list of changed ones."""
    b, log = sending(with_changes())
    real, listed = b._appointment, []
    b._appointment = lambda id: log.append("open") or real(id)
    exceptions = b._exceptions
    b._exceptions = lambda rp, there: [(d, listed.append(ex) or ex) for d, ex in exceptions(rp, there)]
    b.send_meeting("1")
    assert log[log.index("all") + 1:] == ["open", "open", "2027-01-11", "open", "2027-01-25", "open"] and len(listed) == 3


@pytest.mark.parametrize("kind, dates", [("outside address", ["2027-01-11", "2027-01-25"]), ("person", [])])
def test_changed_dates_are_changed_ones_again_after_the_series_is_sent(kind, dates):
    """Else Outlook would call every later sending of the series an error once
    a moved one is sent by itself."""
    s = with_changes()
    b, log = sending(s, kind)
    b.send_meeting("1")
    moved, room = s.rp.own[dt.date(2027, 1, 11)], s.rp.own[dt.date(2027, 1, 25)]
    assert (moved.RecurrenceState, room.RecurrenceState, s.props[PROP_NEW_PATTERN]) == (3, 3, "") and moved.Start == D(2027, 1, 12, 10, tzinfo=UTC)
    b._appointment = lambda id: moved
    assert b.send_meeting("S@2027-01-12T10:00")["sent"] and not s.__dict__.get("odd")
    assert log == ["all", *dates, "2027-01-11"]


def test_a_series_with_its_first_people_was_not_sent():
    s = with_changes()  # one's own until now
    b = backend(s)
    b._add_attendees = lambda a, who, kind: a.Recipients.append(Who(who[0]))
    b.update_event(UpdateEvent(id="S", recurrence={"until": "2027-03-08"}, add_attendees=["Dana"]))
    assert s.MeetingStatus == 1 and not s.props


def test_an_error_of_a_series_that_went_out_is_none():
    s = with_changes()
    b, log = sending(s, new_pattern=False)
    s.__dict__["odd"] = True  # a moved date was sent from Outlook's own window
    assert b.send_meeting("1")["sent"] and log == ["all"]

    def fails():  # nothing went out, and Outlook is gone
        s.__dict__["RecurrenceState"] = property(lambda a: 1 / 0)
        raise Missing
    s.__dict__["Send"] = fails
    with pytest.raises(Missing):
        b.send_meeting("1")

    def other():  # something else, after it went out
        s.props[PROP_LAST_SENT] = "later"
        raise NotThere("The server is not available.")
    s.__dict__.update(RecurrenceState=1, Send=other)
    with pytest.raises(NotThere):
        b.send_meeting("1")


def test_dates_that_could_not_be_sent_are_sent_with_the_next_update():
    s = with_changes()
    b, log = sending(s)
    send, room = s.rp.own[dt.date(2027, 1, 25)].Send, s.rp.own[dt.date(2027, 1, 25)]
    room.__dict__["Send"] = lambda: 1 / 0
    out = b.send_meeting("1")
    assert out["changed_dates_sent"] == ["2027-01-11"] and len(out["changed_dates_not_sent"]) == 1 and s.props[PROP_NEW_PATTERN] == "yes"
    room.__dict__["Send"] = send
    assert b.send_meeting("1")["changed_dates_sent"] == ["2027-01-11", "2027-01-25"] and s.props[PROP_NEW_PATTERN] == ""
    s = with_changes()
    b, log = sending(s)
    s.__dict__["Save"] = lambda: 1 / 0  # sent, and only the note of it stays
    assert "changed_dates_not_sent" not in b.send_meeting("1")
    for part in ("_afresh", "_exceptions"):  # nothing is lost for colleagues, so nothing is said
        b, log = sending(with_changes(), "person")
        setattr(b, part, lambda *a: 1 / 0)
        out = b.send_meeting("1")
        assert out["sent"] and "changed_dates_not_sent" not in out
    s = with_changes()
    b, log = sending(s, "person")
    s.__dict__["refuses"] = "2027-01-25"
    assert "changed_dates_not_sent" not in b.send_meeting("1") and s.props[PROP_NEW_PATTERN] == "yes"


@pytest.mark.parametrize("kind", ["outside address", "person"])
def test_a_changed_date_that_can_not_be_read_is_told_only_if_it_was_to_be_sent(kind):
    s = with_changes()
    b, log = sending(s, kind)
    b._exceptions = lambda rp, there: [(dt.date(2027, 1, 25), type("X", (), {"Deleted": False})())]
    out = b.send_meeting("1")
    assert out["sent"] and ("changed_dates_not_sent" in out) == (kind != "person") and s.props[PROP_NEW_PATTERN] == "yes"


@pytest.mark.parametrize("fields", [{"recurrence": {"until": "2027-03-29"}}, {"recurrence": {"no_end": True}}, {"recurrence": {"count": 12}}])
def test_a_longer_series_has_every_day_up_to_a_date_that_was_moved_past_its_end(fields):
    """Those days were not on the calendar before, but they were not deleted."""
    s = with_changes()
    last = Day(s, dt.date(2027, 2, 22))
    last.__dict__["Start"] = D(2027, 3, 18, 14, tzinfo=UTC)
    s.rp.own[last.day] = last
    with pytest.raises(OutlookError, match="2027-02-22 .changed.: it was moved to 2027-03-18, on or past another day"):
        update(s, **fields)
    assert not s.saved
    out = update(s, reset_changed_occurrences=True, **fields)
    assert {"2027-02-22", "2027-03-01", "2027-03-08", "2027-03-15"} <= set(s.shown()) and [d for d, o in s.rp.own.items() if o is None] == [dt.date(2027, 1, 18)]
    assert [one["date"] for one in out["not_kept"]] == ["2027-02-22"]


def test_a_longer_series_goes_by_the_weeks_it_was_made_with():
    s = Series(PatternStartDate=D(2027, 1, 3, tzinfo=UTC), PatternEndDate=D(2027, 2, 14, tzinfo=UTC), DayOfWeekMask=DAY_MASK["sun"] | DAY_MASK["mon"], Interval=2, week="mon")
    last = Day(s, dt.date(2027, 2, 14))
    last.__dict__["Start"] = D(2027, 2, 18, 14, tzinfo=UTC)  # the next one is Monday the 22nd; with weeks from Sunday it was the 15th
    s.rp.own[last.day] = last
    s.log.clear()
    assert "not_kept" not in update(s, recurrence={"until": "2027-03-31"}) and s.shown()[6:8] == ["2027-02-18 14:00+", "2027-02-22"]


def test_a_shorter_series_needs_no_look_at_its_weeks():
    s = with_changes()
    last = Day(s, dt.date(2027, 2, 22))
    last.__dict__["Start"] = D(2027, 3, 18, 14, tzinfo=UTC)
    s.rp.own[last.day] = last
    b = backend(s)
    asked = []
    b._week_start_of = lambda *a: asked.append(1) or "sun"
    b.update_event(UpdateEvent(id="1", recurrence={"until": "2027-02-08"}))
    assert s.shown() == [*KEPT, *MONDAYS[4:6]] and len(asked) == 1  # only to look for deleted ones


def test_a_hidden_deleted_date_does_not_hide_the_week():
    """Every 2 weeks on Sunday and Monday, with weeks from Monday: which Monday
    comes after a Sunday is known by the days that are there, not by one that
    is gone."""
    s = Series(PatternStartDate=D(2027, 1, 3, tzinfo=UTC), PatternEndDate=D(2027, 3, 1, tzinfo=UTC), DayOfWeekMask=DAY_MASK["sun"] | DAY_MASK["mon"], Interval=2, week="mon")
    days = list(itertools.takewhile(lambda d: d <= dt.date(2027, 3, 1), s.rp.days()))
    moved = Day(s, days[3])
    moved.__dict__["Start"] = D(days[1].year, days[1].month, days[1].day, 20, tzinfo=UTC) - dt.timedelta(days=1)
    s.rp.own.update({days[1]: None, days[2]: None, days[3]: moved})
    s.log.clear()
    assert "not_kept" not in update(s, recurrence={"until": "2027-02-20"})
    assert [d for d, o in s.rp.own.items() if o is None] == [days[1], days[2]] and s.rp.own[days[3]].Start.hour == 20


def test_a_longer_series_keeps_what_is_not_in_the_way():
    s = with_changes()
    last, back = Day(s, dt.date(2027, 2, 22)), Day(s, dt.date(2027, 2, 15))
    last.__dict__["Start"], back.__dict__["Start"] = D(2027, 2, 27, 14, tzinfo=UTC), D(2027, 2, 16, 14, tzinfo=UTC)  # past the end, but before the next Monday
    s.rp.own.update({last.day: last, back.day: back})
    assert "not_kept" not in update(s, recurrence={"until": "2027-03-29"}) and "2027-02-27 14:00+" in s.shown() and "2027-03-01" in s.shown()


class Busy(Exception):
    hresult, excepinfo = -2147418111, None  # "Call was rejected by callee."


@pytest.mark.parametrize("error", [Busy(), NotThere("The operation failed.", -2147221241), TypeError("no COM error at all")])
@pytest.mark.parametrize("weeks", [False, True])
def test_a_busy_outlook_does_not_make_a_date_a_deleted_one(error, weeks):
    s = with_changes()
    if weeks:  # it is asked for the weeks of the series first
        s.rp.__dict__.update(Interval=2, DayOfWeekMask=DAY_MASK["mon"] | DAY_MASK["thu"])
    s.rp.own[dt.date(2027, 1, 25)].__dict__["Start"] = D(2027, 1, 15, 14, tzinfo=UTC)

    def busy(at):
        raise error
    s.rp.__dict__["GetOccurrence"] = busy
    with pytest.raises(type(error)):
        update(s, recurrence={"until": "2027-03-08"})
    assert not s.saved and not s.log


def test_a_date_that_can_not_be_made_a_changed_one_is_sent_all_the_same():
    s = with_changes()
    b, log = sending(s)
    s.__dict__["refuses"] = "2027-01-25"
    assert b.send_meeting("1")["changed_dates_sent"] == ["2027-01-11", "2027-01-25"] and s.props[PROP_NEW_PATTERN] == "yes"


@pytest.mark.parametrize("fields", [{"recurrence": {"until": "2027-03-08"}}, {"start": "2027-01-04T10:00"}, {"recurrence": {"count": 9}}])
def test_a_deleted_date_stays_deleted_once_another_was_moved_back_past_it(fields):
    """Outlook no longer lists it then, though it is off the calendar."""
    s = with_changes()
    moved = s.rp.own[dt.date(2027, 1, 25)]
    moved.__dict__["Start"] = D(2027, 1, 15, 14, tzinfo=UTC)  # past the 18th, which is deleted
    assert [str(x.OriginalDate.date()) for x in s.rp.Exceptions] == ["2027-01-11", "2027-01-25"]
    out = update(s, **fields)
    assert "not_kept" not in out and s.rp.own[dt.date(2027, 1, 18)] is None and s.rp.own[dt.date(2027, 1, 25)].Start == D(2027, 1, 15, 14, tzinfo=UTC)
    assert dt.date(2027, 2, 1) not in s.rp.own
    if fields.get("recurrence", {}).get("count"):
        assert s.rp.PatternEndDate.date() == dt.date(2027, 3, 1)  # the deleted one counts as one of the nine


@pytest.mark.parametrize("fields, length", [({"recurrence": {"until": "2027-03-08"}}, 0), ({"start": "2027-01-04T10:00"}, 0), ({"start": "2027-01-04T10:00", "end": "2027-01-04T10:30"}, 30)])
def test_a_series_without_a_length(fields, length):
    s = Series(Duration=0)
    update(s, **fields)
    assert s.saved == 1 and s.rp.Duration == length


def test_a_save_that_fails_once_loses_no_changed_dates():
    """As Outlook does after a moved date was put back and then sent: the new
    pattern is saved, the changed dates are gone, and it calls that an error."""
    s = with_changes()
    s.__dict__["stuck"] = True
    out = update(s, recurrence={"until": "2027-03-08"})
    assert s.shown() == [*KEPT, *MONDAYS[4:], "2027-03-01", "2027-03-08"] and "not_kept" not in out and s.saved == 2
    s.__dict__["stuck"] = True
    with pytest.raises(RuntimeError, match="Member not found"):  # no new pattern: told, and not done twice
        update(s, subject="x")
    assert s.saved == 3
    tries = []
    s.__dict__["Save"] = lambda: tries.append(1) or 1 / 0
    with pytest.raises(ZeroDivisionError):  # another error: nothing says that it was saved
        update(s, recurrence={"until": "2027-03-15"})
    assert len(tries) == 1


@pytest.mark.parametrize("recurrence, same", [({"every": "month"}, {"RecurrenceType": 2, "DayOfMonth": 5}), ({"every": "year"}, {"RecurrenceType": 5, "DayOfMonth": 5, "MonthOfYear": 1}),
                                              ({"every": "week", "interval": 2}, {"RecurrenceType": 1, "DayOfWeekMask": DAY_MASK["tue"] | DAY_MASK["thu"]})])
def test_other_days_come_from_the_first_date_there_is(recurrence, same):
    """A series can start on a day on which nothing takes place."""
    s = Series(PatternStartDate=D(2027, 1, 4, tzinfo=UTC), DayOfWeekMask=DAY_MASK["tue"] | DAY_MASK["thu"])  # a Monday
    out = update(s, recurrence={**recurrence, "count": 3})
    assert {n: getattr(s.rp, n) for n in same} == same and out["recurrence"]["from"] == "2027-01-05"
    s = Series(PatternStartDate=D(2027, 1, 4, tzinfo=UTC), DayOfWeekMask=DAY_MASK["tue"] | DAY_MASK["thu"])
    update(s, start="2027-01-07T09:00", recurrence={"every": "month", "count": 3})  # the day asked for goes before it
    assert (s.rp.DayOfMonth, s.rp.PatternStartDate.date()) == (7, dt.date(2027, 1, 7))


def test_changed_dates_are_sent_when_it_is_not_known_who_is_invited():
    b, log = sending(with_changes())
    b._attendee = lambda r: 1 / 0
    assert b.send_meeting("1")["changed_dates_sent"] == ["2027-01-11", "2027-01-25"] and log[0] == "all"


def test_an_error_after_the_series_is_sent_does_not_look_like_a_failed_send():
    b, log = sending(with_changes(), removed=["Ben"])
    b._exceptions = lambda rp, there: 1 / 0
    out = b.send_meeting("1")
    assert out["sent"] and out["changed_dates_not_sent"] and out["told_removed"] == ["Ben"] and log == ["all", ("off", "Ben")]


def test_an_error_after_the_series_is_saved_does_not_look_like_a_failed_change():
    s = with_changes()
    b, told = backend(s), []
    b._exceptions = lambda rp, there, real=WinBackend._exceptions: told.append(1) or (real(rp, there) if len(told) == 1 else 1 / 0)
    assert b.update_event(UpdateEvent(id="1", recurrence={"until": "2027-03-08"}))["recurrence"]["changed_occurrences"] == s.rp.Exceptions.Count and s.saved


def test_a_changed_date_that_is_over_or_not_taken():
    s = with_changes()
    over, later = Day(s, dt.date(2020, 1, 6)), Day(s, dt.date(2020, 1, 13))  # the second was moved to a day to come
    over.__dict__.update(Location="x")
    later.__dict__.update(Start=D(2027, 1, 7, 9, tzinfo=UTC))
    s.rp.own.update({over.day: over, later.day: later})
    s.rp.own[dt.date(2027, 1, 25)].__dict__["Start"] = D(2020, 1, 25, 9, tzinfo=UTC)  # to come, and moved to a day that is over
    b, log = sending(s)
    s.rp.own[dt.date(2027, 1, 11)].__dict__["Send"] = lambda: 1 / 0
    out = b.send_meeting("1")
    assert out["sent"] and log == ["all", "2020-01-13", "2027-01-25"] and len(out["changed_dates_not_sent"]) == 1
    assert out["changed_dates_not_sent"][0].startswith("2027-01-11 (")
    b, log = sending(Series())
    assert "changed_dates_sent" not in b.send_meeting("1") and log == ["all"]
    s = with_changes()
    b, log = sending(s)
    s.__dict__["RecurrenceState"] = 2  # one occurrence
    b.send_meeting("1")
    assert log == ["all"]


# -- made a series ---------------------------------------------------------


def single():
    s = Series(RecurrenceType=0, DayOfWeekMask=0, NoEndDate=True, PatternEndDate=NONE)
    s.__dict__.update(RecurrenceState=0, Start=D(2027, 1, 4, 9, tzinfo=UTC))
    return s


def test_a_single_event_is_made_to_repeat():
    s = single()
    out = update(s, recurrence={"every": "week", "days": ["tue"], "until": "2027-01-20"})
    assert s.shown() == ["2027-01-05", "2027-01-12", "2027-01-19"] and out["recurrence"]["from"] == "2027-01-05" and "new ids" in out["note"]
    s = single()
    update(s, start="2027-01-07T09:00", recurrence={"every": "week", "count": 2})
    assert s.rp.DayOfWeekMask == DAY_MASK["thu"]
    s = single()
    s.__dict__.update(StartTimeZone=Zone("Eastern Standard Time"), Start=D(2027, 1, 5, 3, tzinfo=UTC))  # Tuesday here, Monday there
    assert update(s, recurrence={"every": "week", "count": 2})["recurrence"]["days"] == ["mon"]


@pytest.mark.parametrize("change, words", [({"until": "2027-03-01"}, "doesn't repeat.*`every`"), ({"every": "month", "which": "last", "days": ["thu"], "until": "2027-01-20"}, "2027-01-28, after `until`")])
def test_a_single_event_is_left_alone(change, words):
    s = single()
    with pytest.raises(OutlookError, match=words):
        update(s, subject="x", recurrence=change)
    assert not s.saved and not s.log and not s.rp.touched


@pytest.mark.parametrize("given, expected", [
    ({"every": "year", "interval": 2}, {"RecurrenceType": 5, "Interval": 24, "DayOfMonth": 3, "MonthOfYear": 5, "NoEndDate": True}),
    ({"every": "year"}, {"RecurrenceType": 5, "Interval": 12, "DayOfMonth": 3, "MonthOfYear": 5, "NoEndDate": True}),
    ({"every": "week", "days": ["mon", "fri"], "interval": 2, "count": 4}, {"RecurrenceType": 1, "DayOfWeekMask": 34, "Interval": 2, "Occurrences": 4}),
    ({"every": "week", "days": ["mon", "mon"]}, {"RecurrenceType": 1, "DayOfWeekMask": 2, "Interval": 1, "NoEndDate": True}),
    ({"every": "day", "interval": 3}, {"RecurrenceType": 0, "Interval": 3, "NoEndDate": True}),
    ({"every": "month", "which": "last", "days": ["thu"]}, {"RecurrenceType": 3, "Interval": 1, "Instance": 5, "DayOfWeekMask": 16, "PatternStartDate": D(2027, 5, 27, tzinfo=UTC), "NoEndDate": True}),
    ({"every": "year", "which": "first", "days": ["sat", "sun"], "interval": 2}, {"RecurrenceType": 6, "Interval": 24, "Instance": 1, "DayOfWeekMask": 65, "MonthOfYear": 5,
                                                                                 "PatternStartDate": D(2028, 5, 6, tzinfo=UTC), "NoEndDate": True}),
])
def test_a_series_repeats_as_asked(given, expected):
    pattern = type("P", (), {})()
    WinBackend._recur(type("A", (), {"GetRecurrencePattern": lambda s: pattern})(), Recurrence(**given), D(2027, 5, 3, 9))
    assert vars(pattern) == expected
    if given["every"] == "year" and "which" in given:
        assert list(expected).index("Interval") < list(expected).index("MonthOfYear") and list(vars(pattern)).index("Interval") < list(vars(pattern)).index("MonthOfYear")


def test_a_new_series_starts_on_the_day_it_is_here():
    """A start with an offset can be on another date here."""
    here = dt.datetime(2027, 5, 4, 2, 30).astimezone()  # Tuesday
    start = here.astimezone(dt.timezone(here.utcoffset() - dt.timedelta(hours=3)))
    assert start.date() == dt.date(2027, 5, 3)
    b, pattern = object.__new__(WinBackend), type("P", (), {})()
    item = type("A", (), {"GetRecurrencePattern": lambda s: pattern, "Save": lambda s: None})()
    b.app = lambda: type("App", (), {"CreateItem": lambda s, n: item})()
    b._apply_fields, b._add_files, b._recurrence_of = lambda a, p: None, lambda a, files: None, lambda a: {}
    b._event_result = lambda a, note, invited: {"reminder_minutes": -1}
    b.create_event(CreateEvent(subject="x", start=start.isoformat(), end=(start + dt.timedelta(hours=1)).isoformat(), recurrence={"every": "week"}))
    assert pattern.DayOfWeekMask == DAY_MASK["tue"] and not hasattr(pattern, "PatternStartDate")


@pytest.mark.parametrize("cls", [Recurrence, RecurrenceChange])
@pytest.mark.parametrize("given, words", [
    ({"every": "day", "days": ["mon"]}, "use every \"week\""),
    ({"every": "month", "days": ["mon"]}, "go together"),
    ({"every": "year", "which": "last"}, "go together"),
    ({"every": "week", "which": "last", "days": ["mon"]}, "`which` goes with"),
    ({"every": "month", "which": "last", "days": ["mon", "tue"]}, "one day, mon to fri"),
    ({"every": "week", "count": 3, "until": "2027-06-01"}, "count.*until"),
])
def test_repeats_outlook_would_drop_are_refused(cls, given, words):
    with pytest.raises(ValidationError, match=words):
        cls(**given)


def test_a_change_of_nothing_is_refused():
    with pytest.raises(ValidationError, match="say what changes"):
        RecurrenceChange()
    with pytest.raises(ValidationError, match="give one of"):
        RecurrenceChange(count=3, no_end=True)


# -- the days, as Outlook had them -----------------------------------------


@pytest.mark.parametrize("first, pattern, days", [
    ("2027-01-28", {"every": "month", "which": "last", "days": ["thu"]}, "01-28 02-25 03-25 04-29 05-27 06-24"),
    ("2027-01-19", {"every": "month", "interval": 2, "which": "third", "days": ["tue"]}, "01-19 03-16 05-18 07-20 09-21 11-16"),
    ("2027-01-04", {"every": "month", "which": "last", "days": ["mon", "tue", "wed", "thu", "fri"]}, "01-29 02-26 03-31 04-30 05-31 06-30"),
    ("2027-01-04", {"every": "month", "which": "first", "days": list(WEEK)}, "02-01 03-01 04-01 05-01 06-01 07-01"),
    ("2027-01-04", {"every": "month", "which": "last", "days": list(WEEK)}, "01-31 02-28 03-31 04-30 05-31 06-30"),
    ("2027-01-31", {"every": "month", "day_of_month": 31}, "01-31 02-28 03-31 04-30 05-31 06-30"),
    ("2027-01-04", {"every": "week", "interval": 2, "days": ["mon", "wed"]}, "01-04 01-06 01-18 01-20 02-01 02-03"),
])
def test_the_days_of_a_pattern_are_outlooks(first, pattern, days):
    assert [f"{d:%m-%d}" for d in itertools.islice(planned(dt.date.fromisoformat(first), **pattern), 6)] == days.split()
    assert WHICH[-1] == "last"


def test_a_new_series_says_how_it_repeats():
    s, b = single(), None
    b = backend(s)
    b.app = lambda: type("App", (), {"CreateItem": lambda self, kind: s})()
    b._event_result = lambda a, note=None, invited=False: {"note": note, "reminder_minutes": 15}
    s.__dict__["End"] = None
    b._clocks = lambda a: (lambda x: x,) * 2
    out = b.create_event(CreateEvent(subject="x", start="2027-01-04T09:00", end="2027-01-04T09:30", recurrence={"every": "week", "days": ["wed"], "count": 2}))
    assert out["recurrence"]["days"] == ["wed"] and out["recurrence"]["from"] == "2027-01-06"
