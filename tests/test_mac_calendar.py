"""Outlook for Mac's calendar: series, times and default folders, on stand-ins;
and times with an offset, on both platforms."""

import datetime as dt
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.errors import OutlookError

D = dt.datetime
mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")


# -- times with an offset -----------------------------------------------------
def test_a_time_with_an_offset_is_local_time_in_every_tool():
    from ms_outlook_mcp import tools as t
    at, here = "2026-12-28T09:00:00Z", D(2026, 12, 28, 9, tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)
    later = (here + dt.timedelta(hours=1)).isoformat()  # local, without an offset
    e = t.CreateEvent(subject="x", start=at, end=later)
    assert e.start == here and e.start < e.end
    for p, names in ((t.ListEvents(start=at, end=later), ["start"]), (t.UpdateEvent(id="1", start=at, end=at), ["start", "end"]),
                     (t.SearchEvents(text="x", since=at, until=at), ["since", "until"]), (t.CreateDraft(to=["a@example.com"], send_at=at), ["send_at"])):
        assert [getattr(p, n) for n in names] == [here] * len(names)
    assert t.UpdateEvent(id="1", start="2026-12-28T09:00").start == D(2026, 12, 28, 9) and t.UpdateEvent(id="1").start is None


def test_a_time_that_has_no_local_time_is_refused():
    from pydantic import ValidationError

    from ms_outlook_mcp.tools import ListEvents
    with pytest.raises(ValidationError, match="without an offset"):
        ListEvents(start="0001-01-01T00:00:00+14:00", end="2026-12-28")


def test_a_time_of_day_with_an_offset_is_refused():
    from pydantic import ValidationError

    from ms_outlook_mcp.tools import TOOLS
    given = {"people": ["a@example.com"], "duration_minutes": 30, "start": "2026-12-28", "end": "2026-12-29"}
    assert TOOLS["outlook_find_time"].params(**given, day_start="09:00").day_start == dt.time(9)
    with pytest.raises(ValidationError, match="time of day as local time"):
        TOOLS["outlook_find_time"].params(**given, day_start="09:00Z")


@pytest.mark.parametrize("all_day", [True, "true", 1])
def test_an_all_day_event_is_on_the_days_written_whatever_their_offset(all_day):
    from ms_outlook_mcp.tools import CreateEvent, UpdateEvent
    for z in ("Z", "+14:00", "-11:00", ""):
        given = {"start": f"2026-12-28T00:00:00{z}", "end": f"2026-12-29T00:00:00{z}", "all_day": all_day}
        for p in (CreateEvent(subject="x", **given), UpdateEvent(id="1", **given)):
            assert (p.start, p.end) == (D(2026, 12, 28), D(2026, 12, 29))
    assert UpdateEvent(id="1", all_day=True, start="2026-12-28").end is None
    timed = UpdateEvent(id="1", all_day=False, start="2026-12-28T00:00:00Z").start
    assert timed == D(2026, 12, 28, tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)


def test_an_all_day_event_that_ends_before_it_starts_is_refused():
    from ms_outlook_mcp.tools import call
    for start, end in (("2026-12-28T10:00", "2026-12-28T09:00"), ("2026-12-29", "2026-12-28T09:00"), ("2026-12-28T10:00Z", "2026-12-28T09:00")):
        for tool, rest in (("outlook_create_event", {"subject": "x"}), ("outlook_update_event", {"id": "1"})):
            with pytest.raises(OutlookError, match="must be before"):
                call(tool, {**rest, "start": start, "end": end, "all_day": True})


@pytest.mark.parametrize("start, end, days", [("2026-12-28T10:00", "2026-12-28T10:30", (28, 29)), ("2026-12-28T00:00", "2026-12-28T23:59", (28, 29)),
                                              ("2026-12-28T10:00", "2026-12-30", (28, 30)), ("2026-12-28", "2026-12-29T00:01", (28, 30))])
def test_an_all_day_event_given_times_takes_the_whole_days(start, end, days):
    """Outlook kept 10:00 to 10:30 and called it an all-day event."""
    from ms_outlook_mcp.tools import CreateEvent, UpdateEvent
    for p in (CreateEvent(subject="x", start=start, end=end, all_day=True), UpdateEvent(id="1", start=start, end=end, all_day=True)):
        assert (p.start, p.end) == tuple(D(2026, 12, d) for d in days)
    p = UpdateEvent(id="1", start=start, end=end)
    assert (p.start, p.end) == (D.fromisoformat(start), D.fromisoformat(end))


def test_times_before_1970_where_the_system_converts_none(monkeypatch):
    from ms_outlook_mcp import search

    class Windows(dt.datetime):
        """astimezone as on Windows."""

        def astimezone(self, tz=None):
            if tz is None or self.tzinfo is None:
                raise OSError(22, "Invalid argument")
            return super().astimezone(tz)
    offset = dt.datetime.fromtimestamp(0) - D(1970, 1, 1)
    aware, naive = Windows(1900, 1, 1, 12, tzinfo=dt.timezone.utc), Windows(1900, 1, 1, 12)
    assert search.local(aware) == D(1900, 1, 1, 12) + offset
    assert search.utc(naive) == (D(1900, 1, 1, 12) - offset).strftime("%Y-%m-%d %H:%M")
    assert search.local(D(1900, 1, 1)) == D(1900, 1, 1)


def test_no_tool_takes_a_time_past_the_conversion():
    from ms_outlook_mcp import tools as t
    assert all(issubclass(x.params, t.Params) for x in t.TOOLS.values())


# -- stand-ins ----------------------------------------------------------------
class Prop:
    def __init__(self, get):
        self.get = get if callable(get) else lambda: get


class Event:
    """One event; `values` are its properties."""

    def __init__(self, id, start, end, **values):
        from appscript import k
        self.changes = []
        self.values = {"id": id, "subject": f"e{id}", "start_time": start, "end_time": end, "all_day_flag": False, "location": k.missing_value,
                       "organizer": k.missing_value, "free_busy_status": k.busy, "is_recurring": False, "is_occurrence": False,
                       "master": k.missing_value, "icalendar_data": "", "attendees": [], "attachments": [], **values}

    def __getattr__(self, name):
        p = Prop(lambda: self.values[name])
        p.set = lambda v: (self.changes.append(name), self.values.__setitem__(name, v))
        return p


class Events:
    def __init__(self, events):
        self.events = events

    def ID(self, n):
        for e in self.events:
            if e.values["id"] == n:
                return e
        return type("None_", (), {"__getattr__": lambda self, name: Prop(lambda: 1 / 0)})()

    def __getitem__(self, cond):
        Events.tests.append(repr(cond))
        return self.found(cond)

    tests: list = []

    def found(self, cond):
        """The two questions list_events asks: what is within the times, and
        every series begun before their end."""
        first = "is_recurring" in repr(cond)
        since, until = Events.asked
        keep = [e for e in self.events if e.values["start_time"] < until and (e.values["is_recurring"] if first else isinstance(e.values["end_time"], D) and e.values["end_time"] > since)]
        return type("Found", (), {"__getattr__": lambda self, name: Prop(lambda: [e.values[name] for e in keep])})()


def backend(*events):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b, calendar = object.__new__(MacBackend), Events(list(events))
    b.app = lambda: type("App", (), {"calendar_events": calendar, "messages": Events([])})()
    b._calendar = lambda path, owner: (type("A", (), {"email_address": Prop("ben@example.com"), "name": Prop("Ben")})(),
                                       type("C", (), {"calendar_events": calendar, "name": Prop("Calendar")})())
    return b


def listed(b, since, until, limit=200):
    Events.asked = (since, until)
    return b.list_events(since, until, None, None, limit)


def series(id, start, rule, *more, hours=1, **values):
    line = lambda name, t: f"{name}:{t:%Y%m%dT%H%M%S}"  # noqa: E731
    end = start + dt.timedelta(hours=hours)
    text = "\r\n".join(["BEGIN:VEVENT", line("DTSTART", start), line("DTEND", end), f"RRULE:{rule}", "END:VEVENT", *more])
    return Event(id, start, end, is_recurring=True, icalendar_data=text, **values)


# -- series -------------------------------------------------------------------
@mac_only
def test_mac_lists_each_occurrence_of_a_series():
    weekly = series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU", "BEGIN:VEVENT", "RECURRENCE-ID:20261208T090000", "DTSTART:20261209T150000", "END:VEVENT")
    moved = Event(6, D(2026, 12, 9, 15), D(2026, 12, 9, 16), is_occurrence=True, master=weekly)
    b = backend(weekly, moved, Event(7, D(2026, 12, 8, 12), D(2026, 12, 8, 13)), series(8, D(2020, 1, 1, 9), "FREQ=DAILY;COUNT=3"))
    out = listed(b, D(2026, 12, 1), D(2026, 12, 20))
    assert [(e["id"], e["start"], e["end"][11:16], e["recurring"], e.get("series_id")) for e in out["events"]] == [
        ("5@2026-12-01T09:00", "2026-12-01T09:00:00", "10:00", True, "5"), ("7", "2026-12-08T12:00:00", "13:00", False, None),
        ("6", "2026-12-09T15:00:00", "16:00", True, "5"), ("5@2026-12-15T09:00", "2026-12-15T09:00:00", "10:00", True, "5")]
    assert [e.get("changed_occurrence") for e in out["events"]] == [None, None, True, None] and 'the part of the id before the "@"' in out["note"]
    out = listed(b, D(2026, 12, 1), D(2026, 12, 20), limit=2)
    assert out["count"] == 2 and out["more"] and len(out["events"]) == 2
    assert "note" not in listed(b, D(2026, 12, 8, 11), D(2026, 12, 8, 14))
    assert "note" not in listed(b, D(2026, 12, 9, 11), D(2026, 12, 9, 17))  # only a changed one, which has an id of its own
    since, until = D(2026, 12, 9, 11), D(2026, 12, 9, 17)
    assert Events.tests[-2:] == [f"(its.start_time < {until!r}).AND(its.end_time > {since!r})", f"(its.is_recurring == True).AND(its.start_time < {until!r})"]


@mac_only
def test_mac_a_series_that_cannot_be_read_is_named_and_the_rest_listed():
    b = backend(series(5, D(2026, 12, 1, 9), "FREQ=HOURLY", subject="Odd"), series(6, D(2026, 12, 1, 8), "FREQ=DAILY"))
    out = listed(b, D(2026, 12, 1), D(2026, 12, 3))
    assert [e["id"] for e in out["events"]] == ["6@2026-12-01T08:00", "5", "6@2026-12-02T08:00"] and "'Odd' (id 5: " in out["note"]
    out = listed(b, D(2026, 12, 2), D(2026, 12, 3))  # its first time is not among these
    assert [e["id"] for e in out["events"]] == ["6@2026-12-02T08:00"] and "'Odd' (id 5: " in out["note"]


@mac_only
def test_mac_does_not_work_out_a_series_that_is_long_over():
    from appscript import k
    ends = lambda *a: {k.end_date: {k.end_type: k.end_date_type, k.data_: D(*a)}}  # noqa: E731
    over = series(5, D(2020, 1, 1, 9), "FREQ=DAILY;UNTIL=20201231T235959", recurrence=ends(2020, 12, 31, 23, 59))
    trip = series(6, D(2026, 11, 26), "FREQ=WEEKLY;UNTIL=20261126T235959", hours=24 * 6, recurrence=ends(2026, 11, 26, 23, 59))  # still on
    others = [series(7, D(2026, 12, 1, 9), "FREQ=DAILY", recurrence={k.end_date: {k.end_type: k.no_end_type}}),
              series(8, D(2026, 12, 1, 8), "FREQ=DAILY;COUNT=9", recurrence={k.end_date: {k.end_type: k.end_numbered_type, k.data_: 9}})]
    b, asked = backend(over, trip, *others), []
    whole = b._occurrences
    b._occurrences = lambda i, *a: asked.append(i) or whole(i, *a)
    out = listed(b, D(2026, 12, 1, 12), D(2026, 12, 2, 12))
    assert [e["id"] for e in out["events"]] == ["6@2026-11-26T00:00", "8@2026-12-02T08:00", "7@2026-12-02T09:00"] and asked == ["6", "7", "8"]


@mac_only
def test_mac_one_bad_series_does_not_hide_the_others():
    from appscript import k
    bad = [series(n, D(2026, 12, 1, 9), "FREQ=DAILY", subject=f"Bad{n}") for n in (5, 6, 7)]
    bad[0].values["icalendar_data"] = k.missing_value
    bad[2].values["icalendar_data"] = bad[2].values["icalendar_data"].replace("DTSTART:20261201T09", "DTSTART:20261201T08")
    del bad[1].values["icalendar_data"]  # an error when it is read
    bad[0].values.update(end_time=k.missing_value, recurrence={k.end_date: {k.data_: D(2020, 1, 1)}})
    b = backend(*bad, series(8, D(2026, 12, 1, 8), "FREQ=DAILY"), Event(9, D(2026, 12, 2, 7), D(2026, 12, 2, 8)))
    out = listed(b, D(2026, 12, 2), D(2026, 12, 3))
    assert [e["id"] for e in out["events"]] == ["9", "8@2026-12-02T08:00"] and all(f"'Bad{n}' (id {n}: " in out["note"] for n in (5, 6, 7))
    with pytest.raises(OutlookError, match="could not be worked out .Outlook does not give its pattern"):
        b._to_read("5@2026-12-02T09:00")


@mac_only
def test_mac_a_series_until_a_time_no_computer_has(monkeypatch):
    import time
    b = backend(series(5, D(2026, 12, 1, 9), "FREQ=DAILY;UNTIL=99991231T235959Z", subject="Bad"), series(8, D(2026, 12, 1, 8), "FREQ=DAILY"))
    monkeypatch.setenv("TZ", "Asia/Jerusalem")  # where that is in the year 10000
    time.tzset()
    try:
        out = listed(b, D(2026, 12, 2), D(2026, 12, 3))
        with pytest.raises(OutlookError, match="could not be worked out .it has a time that can't be worked out"):
            b._to_read("5@2026-12-02T09:00")
    finally:
        monkeypatch.undo()
        time.tzset()
    assert [e["id"] for e in out["events"]] == ["8@2026-12-02T08:00"] and "'Bad' (id 5: it has a time" in out["note"]


@mac_only
def test_mac_a_changed_occurrence_that_outlook_calls_recurring_is_listed_once():
    weekly = series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU;COUNT=1")
    b = backend(weekly, Event(6, D(2026, 12, 9, 15), D(2026, 12, 9, 16), is_occurrence=True, is_recurring=True, master=weekly))
    out = listed(b, D(2026, 12, 1), D(2026, 12, 20))
    assert [e["id"] for e in out["events"]] == ["6"] and "note" not in out


@mac_only
def test_mac_saves_a_file_of_one_occurrence(tmp_path):
    file = type("File", (), {"name": Prop("plan.txt"), "save": lambda self, in_: open(in_.path, "w").write("x")})()
    b = backend(series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU", attachments=[file]))
    assert b.save_attachment("5@2026-12-15T09:00", 1, str(tmp_path), False, event=True)["size"] == 1
    with pytest.raises(OutlookError, match="has no occurrence"):
        b.save_attachment("5@2026-12-16T09:00", 1, str(tmp_path), False, event=True)


@mac_only
def test_mac_reads_one_occurrence_and_changes_none():
    from ms_outlook_mcp.tools import UpdateEvent
    weekly = series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU")
    b = backend(weekly)
    assert b._to_read("5@2026-12-15T09:00") == (weekly, (D(2026, 12, 15, 9), D(2026, 12, 15, 10))) and b._to_read("5") == (weekly, None)
    for gone in ("5@2026-12-16T09:00", "5@2026-12-15T10:00", "5@", "5@soon", "5@2026-12-15T09:00Z"):
        with pytest.raises(OutlookError, match="has no occurrence at"):
            b._to_read(gone)
    for change in (lambda: b.delete_event("5@2026-12-15T09:00"), lambda: b.update_event(UpdateEvent(id="5@2026-12-15T09:00", subject="x")),
                   lambda: b.respond_to_meeting("5@2026-12-15T09:00", "accept", "", False)):
        with pytest.raises(OutlookError, match="can be read, not changed; nothing was changed.* the whole series with its id: '5'"):
            change()
    assert weekly.changes == []


@mac_only
def test_mac_one_occurrence_in_full_is_the_series_at_its_time():
    from appscript import k
    weekly = series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU", content="", plain_text_content="Agenda")
    moved = Event(6, D(2026, 12, 9, 15), D(2026, 12, 9, 16), is_occurrence=True, master=weekly)
    b = backend(weekly, moved)
    b._event_attachments = lambda ev: []
    for ev in (weekly, moved):
        ev.values["properties"] = {getattr(k, name): v for name, v in ev.values.items() if name != "properties"}
    one = b.get_event("5@2026-12-15T09:00", "text", 100)
    assert (one["id"], one["start"], one["end"], one["series_id"], one["recurring"], one["body"]) == (
        "5@2026-12-15T09:00", "2026-12-15T09:00:00", "2026-12-15T10:00:00", "5", True, "Agenda")
    whole, changed = b.get_event("5", "none", 0), b.get_event("6", "none", 0)
    assert whole["start"] == "2026-06-02T09:00:00" and "series_id" not in whole
    moved.values["properties"][k.master] = k.missing_value  # one date of a series that isn't in the calendar
    assert "series_id" not in b.get_event("6", "none", 0)
    assert (changed["series_id"], changed["changed_occurrence"], changed["recurring"], changed["start"]) == ("5", True, True, "2026-12-09T15:00:00")


# -- the end of an event ------------------------------------------------------
@mac_only
def test_mac_an_event_keeps_its_length_when_only_its_start_moves():
    from ms_outlook_mcp.tools import UpdateEvent
    b = backend()
    b.get_event = lambda id, body, n: {}
    b._precheck = lambda p: {}
    b._attachment_picks = lambda ev, picks: []
    b._own = lambda id, ev: ev

    def after(ev, **change):
        b._event = lambda id: ev
        b.update_event(UpdateEvent(id="1", **change))
        return ev.values["start_time"], ev.values["end_time"]
    hour = lambda **v: Event(1, D(2026, 12, 28, 9), D(2026, 12, 28, 10, 30), **v)  # noqa: E731
    assert after(hour(), start="2026-12-29T15:00") == (D(2026, 12, 29, 15), D(2026, 12, 29, 16, 30))
    assert after(hour(), start="2026-12-29T15:00", end="2026-12-29T15:10") == (D(2026, 12, 29, 15), D(2026, 12, 29, 15, 10))
    assert after(hour(), end="2026-12-28T12:00") == (D(2026, 12, 28, 9), D(2026, 12, 28, 12))
    assert after(hour(), subject="x") == (D(2026, 12, 28, 9), D(2026, 12, 28, 10, 30))
    assert after(hour(), all_day=True, start="2026-12-30") == (D(2026, 12, 30), D(2026, 12, 31))
    assert after(Event(1, D(2026, 12, 28, 9), D(2026, 12, 30, 17)), all_day=True, start="2027-01-04") == (D(2027, 1, 4), D(2027, 1, 7))
    assert after(Event(1, D(2026, 12, 28), D(2026, 12, 30)), all_day=True, start="2027-01-04") == (D(2027, 1, 4), D(2027, 1, 6))
    for ev, change, want in ((hour(), {}, (28, 29)), (hour(), {"end": "2026-12-30"}, (28, 30)), (hour(all_day_flag=True), {}, (28, 29)),
                             (hour(all_day_flag=True), {"start": "2026-12-29"}, (29, 30)), (Event(1, D(2026, 12, 28, 9), D(2026, 12, 30)), {}, (28, 30))):
        assert after(ev, all_day=True, **change) == tuple(D(2026, 12, d) for d in want) and ev.values["all_day_flag"] is True
    mark = Event(1, D(2026, 12, 28, 9), D(2026, 12, 28, 9))  # a time with no length
    assert after(mark, start="2026-12-29T15:00") == (D(2026, 12, 29, 15), D(2026, 12, 29, 15))
    trip = Event(1, D(2026, 12, 28), D(2026, 12, 31), all_day_flag=True)
    assert after(trip, all_day=True, start="2027-01-04") == (D(2027, 1, 4), D(2027, 1, 7)) == after(trip, start="2027-01-04")
    with pytest.raises(OutlookError, match="an all-day event: give `start` and `end` as dates, or all_day false"):
        after(trip, start="2026-12-28T09:00")
    assert after(trip, all_day=False, start="2026-12-28T09:00", end="2026-12-28T10:00") == (D(2026, 12, 28, 9), D(2026, 12, 28, 10))
    for wrong in ("2026-12-28T09:00", "2026-12-28T08:00"):
        ev = hour()
        with pytest.raises(OutlookError, match="must be after the start, which is 2026-12-28T09:00:00; nothing was changed"):
            after(ev, subject="y", end=wrong)
        assert ev.changes == []
    weekly = lambda: series(1, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU")  # noqa: E731
    assert after(weekly(), start="2026-06-02T11:00") == (D(2026, 6, 2, 11), D(2026, 6, 2, 12))
    assert after(weekly(), end="2026-06-03T08:00") == (D(2026, 6, 2, 9), D(2026, 6, 3, 8))
    assert after(weekly(), subject="x") == (D(2026, 6, 2, 9), D(2026, 6, 2, 10))
    for wrong, said in (({"start": "2026-12-15T10:00"}, "keeps the date the series starts on, 2026-06-02; nothing was changed"),
                        ({"start": "2026-12-15T10:00", "end": "2026-12-15T11:00"}, "keeps the date the series"),
                        ({"end": "2026-12-15T11:00"}, "within a day of `start`. The series starts 2026-06-02T09:00; nothing was changed")):
        ev = weekly()
        with pytest.raises(OutlookError, match=said):
            after(ev, subject="y", **wrong)
        assert ev.changes == []
    long = series(1, D(2026, 6, 2), "FREQ=MONTHLY", hours=72, all_day_flag=True)
    assert after(long, end="2026-06-04") == (D(2026, 6, 2), D(2026, 6, 4))

    # Outlook puts the changed occurrences back when it is given a time, the same one too (tried 2026-12-26).
    def holey(start=D(2026, 6, 2, 9), **values):
        return series(1, start, "FREQ=WEEKLY;BYDAY=TU", "BEGIN:VEVENT", "RECURRENCE-ID:20260609T090000", "DTSTART:20260610T150000", "END:VEVENT", **values)
    for change in ({"start": "2026-06-02T11:00"}, {"end": "2026-06-02T11:00"}, {"all_day": True}):
        ev = holey()
        with pytest.raises(OutlookError, match="^1 occurrence.*nothing was changed.*reset_changed_occurrences true"):
            after(ev, subject="y", **change)
        assert ev.changes == []
        start, end = after(ev, reset_changed_occurrences=True, **change)
        assert ev.changes[:1] != [] and (start, end) == ((D(2026, 6, 2), D(2026, 6, 3)) if "all_day" in change else (D(2026, 6, 2, 11 if "start" in change else 9),
                                                                                                                    D(2026, 6, 2, 12 if "start" in change else 11)))
    ev = holey()
    after(ev, subject="y", start="2026-06-02T09:00", end="2026-06-02T10:00", all_day=False)
    after(ev, subject="z", start="2026-06-02T09:00")
    assert ev.changes == ["subject", "all_day_flag", "subject"]
    ev = holey()
    after(ev, start="2026-06-02T09:00", reset_changed_occurrences=True)  # wanted back, at the time there is
    assert ev.changes == ["start_time", "end_time"]
    for flag in (True, False):  # the same times: the flag alone puts nothing back (tried 2026-12-26)
        ev = holey(D(2026, 6, 2), hours=24, all_day_flag=not flag)
        after(ev, all_day=flag)
        assert ev.changes == ["all_day_flag"]
    for text in (holey().values["location"], ""):  # Outlook gives no text
        ev = holey()
        ev.values["icalendar_data"] = text
        with pytest.raises(OutlookError, match="doesn't tell whether.*nothing was changed. Ask the user: if there are none, or they may go back, .*reset_changed_occurrences true"):
            after(ev, start="2026-06-02T11:00")
        assert ev.changes == [] and after(ev, start="2026-06-02T11:00", reset_changed_occurrences=True) == (D(2026, 6, 2, 11), D(2026, 6, 2, 12))


@mac_only
def test_mac_what_each_attendee_is():
    from appscript import k
    person = lambda name, type: NS(email_address=Prop(name), type=Prop(type), status=Prop(k.accepted))  # noqa: E731
    ev = Event(1, D(2026, 12, 28, 9), D(2026, 12, 28, 10), attendees=[person("ana", k.required_attendee_type), person("ben", k.optional_attendee_type),
                                                                     person("blue", k.resource_attendee_type), person("odd", k.missing_value)])
    ev.values["properties"] = {}
    ev.attachments = NS(name=Prop([]), file_size=Prop([]))
    b = backend(ev)
    b._address = lambda x: {"email": x}
    assert [(a["email"], a["type"]) for a in b.get_event("1", "none", 0)["attendees"]] == [
        ("ana", "required"), ("ben", "optional"), ("blue", "room"), ("odd", "required")]


@mac_only
def test_mac_says_that_it_sends_no_meetings_rather_than_ask_for_the_setting(monkeypatch):
    from ms_outlook_mcp import backend as be, tools
    monkeypatch.delenv(tools.SEND_ENV, raising=False)
    monkeypatch.setattr(be, "backend", lambda: backend())
    for name in ("outlook_send_meeting", "outlook_cancel_meeting"):
        with pytest.raises(OutlookError, match="isn't possible on the Mac"):
            tools.TOOLS[name].run(tools.TOOLS[name].params(id="1"))


@mac_only
def test_mac_changes_no_pattern_and_says_so():
    from ms_outlook_mcp.tools import UpdateEvent
    b = backend()
    b._event, b._invited = lambda id: None, lambda ev: False
    with pytest.raises(OutlookError, match="can't be changed on the Mac yet.*Nothing was changed"):
        b.update_event(UpdateEvent(id="1", subject="x", recurrence={"until": "2027-06-30"}))


# -- default folders ----------------------------------------------------------
class Folder:
    def __init__(self, name, account=None):
        self.name, self.account = Prop(name), Prop(account)


class Account:
    def __init__(self, name, **own):
        self.name, self.email_address = Prop(name), Prop(f"{name.lower()}@example.com")
        for prop, folder in own.items():
            setattr(self, prop, Prop(folder))


@mac_only
def test_mac_default_folders_in_another_language():
    from ms_outlook_mcp.backend.mac import MacBackend
    cal, book, todo, extra = Folder("לוח שנה"), Folder("אנשי קשר"), Folder("משימות"), Folder("On call")
    ben = Account("Ben", default_calendar=cal, default_address_book=book, default_task_folder=todo)
    eve = Account("Eve")  # one whose own folders Outlook doesn't tell
    english = Folder("Calendar", eve)
    for f in (cal, book, todo, extra):
        f.account = Prop(ben)
    b = object.__new__(MacBackend)
    b._accounts = lambda: [("exchange", ben), ("imap", eve)]
    b.app = lambda: type("App", (), {"default_account": Prop(ben), "calendars": Prop([extra, cal, english]), "address_books": Prop([book]), "task_folders": Prop([todo])})()
    for path in (None, "Ben/Calendar", "calendar", "Ben/לוח שנה"):
        assert b._calendar(path, None) == (ben, cal), path
    assert b._book(None) is b._book("Ben/Contacts") is b._book(None, ben) is book and b._task_folder(None) == b._task_folder("Ben/Tasks") == (ben, todo)
    assert b._calendar("Eve/Calendar", None) == (eve, english) and b._calendar("Ben/On call", None) == (ben, extra) and b._book(None, eve) is None
    for look, path in ((lambda p: b._calendar(p, None), "Ben/Kalender"), (b._task_folder, "Eve/Tasks"), (b._book, "Eve/Contacts")):
        with pytest.raises(OutlookError, match="^No "):
            look(path)
    assert [(c["path"], c["default"]) for c in b.list_calendars()["calendars"]] == [("Ben/On call", False), ("Ben/לוח שנה", True), ("Eve/Calendar", True)]
    named = Folder("Calendar", ben)  # a second one with the English name is the one asked for by name
    b.app = lambda: type("App", (), {"default_account": Prop(ben), "calendars": Prop([cal, named])})()
    assert b._calendar("Ben/Calendar", None) == (ben, named) and b._calendar(None, None) == (ben, cal)
