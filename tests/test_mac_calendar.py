"""Outlook for Mac's calendar: series, times and default folders, on stand-ins;
and times with an offset, on both platforms."""

import datetime as dt
import sys
import time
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
                       "master": k.missing_value, "icalendar_data": "", "attendees": [], "attachments": [],
                       "timezone": k.missing_value, "account": k.missing_value, **values}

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
        since, until = since - dt.timedelta(hours=26), until + dt.timedelta(hours=26)  # asked for more widely
        keep = [e for e in self.events if e.values["start_time"] < until and (e.values["is_recurring"] if first else isinstance(e.values["end_time"], D) and e.values["end_time"] > since)]
        return type("Found", (), {"__getattr__": lambda self, name: Prop(lambda: [e.values[name] for e in keep])})()


def backend(*events):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b, calendar = object.__new__(MacBackend), Events(list(events))
    b.app = lambda: type("App", (), {"calendar_events": calendar, "messages": Events([])})()
    b._accounts = lambda: []
    b._fresh = {}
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
    assert [e.get("changed_occurrence") for e in out["events"]] == [None, None, True, None] and "note" not in out
    out = listed(b, D(2026, 12, 1), D(2026, 12, 20), limit=2)
    assert out["count"] == 2 and out["more"] and len(out["events"]) == 2
    assert "note" not in listed(b, D(2026, 12, 8, 11), D(2026, 12, 8, 14))
    assert "note" not in listed(b, D(2026, 12, 9, 11), D(2026, 12, 9, 17))  # only a changed one, which has an id of its own
    since, until = D(2026, 12, 9, 11), D(2026, 12, 9, 17)
    zones = dt.timedelta(hours=26)  # an all-day event kept in UTC can seem that far off
    assert Events.tests[-2:] == [f"(its.start_time < {until + zones!r}).AND(its.end_time > {since - zones!r})", f"(its.is_recurring == True).AND(its.start_time < {until + zones!r})"]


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
def test_mac_reads_one_occurrence():
    weekly = series(5, D(2026, 6, 2, 9), "FREQ=WEEKLY;BYDAY=TU")
    b = backend(weekly)
    assert b._to_read("5@2026-12-15T09:00") == (weekly, (D(2026, 12, 15, 9), D(2026, 12, 15, 10))) and b._to_read("5") == (weekly, None)
    for gone in ("5@2026-12-16T09:00", "5@2026-12-15T10:00", "5@", "5@soon", "5@2026-12-15T09:00Z"):
        with pytest.raises(OutlookError, match="has no occurrence at"):
            b._to_read(gone)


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
    assert ev.changes == ["subject", "subject"]  # it was a timed one before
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
    b._to_change, b._invited = lambda id: (None, None), lambda ev: False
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


# -- all-day events on an Exchange server --------------------------------------
@pytest.fixture(params=["Asia/Jerusalem", "America/New_York", "Pacific/Auckland", "UTC"])
def zone(request, monkeypatch):
    monkeypatch.setenv("TZ", request.param)
    time.tzset()
    yield request.param
    monkeypatch.undo()
    time.tzset()


def in_utc(*day):
    """Midnight UTC as Outlook gives it, in this computer's time."""
    return D(*day, tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)


def on_server(id=1, first=(2027, 1, 15), after=(2027, 1, 16), **values):
    """An all-day event once it has been there: Outlook keeps it in UTC."""
    from appscript import k
    return Event(id, in_utc(*first), in_utc(*after), all_day_flag=True, **{"timezone": {k.name: "Etc/GMT", k.offset: 0}, **values})


@mac_only
def test_mac_an_all_day_event_is_on_its_own_days_wherever_one_is(zone):
    b = backend(on_server())
    def on(*times):  # noqa: E306
        return [(e["start"], e["end"]) for e in listed(b, *times)["events"]]
    its = [("2027-01-15T00:00:00", "2027-01-16T00:00:00")]
    assert on(D(2027, 1, 15), D(2027, 1, 16)) == on(D(2027, 1, 15, 22), D(2027, 1, 15, 23)) == on(D(2027, 1, 15), D(2027, 1, 15, 1)) == its
    assert on(D(2027, 1, 14), D(2027, 1, 15)) == on(D(2027, 1, 16), D(2027, 1, 17)) == []
    b._to_read = lambda id: (on_server(), None)
    one = on_server()
    one.values["properties"] = {getattr(__import__("appscript").k, n): v for n, v in one.values.items()}
    b._to_read, b._event_attachments, b._show_as = lambda id: (one, None), lambda ev: [], lambda v: "busy"
    out = b.get_event("1", "none", 0)
    assert (out["start"], out["end"], out["all_day"]) == (*its[0], True)


@mac_only
def test_mac_a_search_finds_an_all_day_event_on_its_own_days(zone):
    """Outlook is asked for wider times, and what is outside those wanted is left out."""
    from ms_outlook_mcp.tools import SearchEvents
    late = Event(2, D(2027, 1, 14, 23), D(2027, 1, 14, 23, 30), subject="e late")
    begun = series(3, D(2026, 6, 5, 9), "FREQ=WEEKLY", subject="e weekly")
    b = backend(on_server(), late, begun, series(4, D(2027, 1, 16, 9), "FREQ=WEEKLY", subject="e later"))
    acct, cal = b._calendar(None, None)
    b._calendars, b._at = lambda: [(acct, cal, True)], lambda acct, cal: "Ben/Calendar"

    def found(*times):
        Events.tests.clear()
        got = b.search_events(SearchEvents(text="e"), *times)["events"]
        zones = dt.timedelta(hours=26)
        assert f"its.start_time < {times[1] + zones!r}" in Events.tests[0] and f"its.end_time > {times[0] - zones!r}" in Events.tests[0]
        return [(e["id"], e["start"]) for e in got]
    # this stand-in answers the question about series only, so the two are asked for apart
    real = Events.found
    try:
        Events.found = lambda self, cond: real(self, "")
        Events.asked = (D(2027, 1, 10), D(2027, 1, 20))
        assert found(D(2027, 1, 15), D(2027, 1, 16)) == [("1", "2027-01-15T00:00:00")] == found(D(2027, 1, 15, 23), D(2027, 1, 16))
        assert found(D(2027, 1, 16), D(2027, 1, 16, 9)) == []
        Events.found = lambda self, cond: real(self, "is_recurring")
        assert found(D(2027, 1, 15), D(2027, 1, 16)) == [("3", "2026-06-05T09:00:00")]
    finally:
        Events.found = real


@mac_only
def test_mac_an_all_day_event_on_its_own_days_in_the_other_answers(zone):
    """What is selected, an invitation, and the answer to one."""
    from appscript import k
    b, ev = backend(), on_server()
    ev.values.update(accept_meeting=None)
    item = NS(properties=Prop(lambda: {getattr(k, n): v for n, v in ev.values.items()}), class_=Prop(k.calendar_event), id=Prop(1))
    assert (b._shown(item)["start"], b._shown(item)["end"]) == ("2027-01-15T00:00:00", "2027-01-16T00:00:00")
    none = NS(email_address=Prop([]))
    m = NS(properties=Prop({k.is_meeting: True, k.is_read: True, k.subject: "e1"}), meeting=Prop(ev), attachments=NS(name=Prop([]), file_size=Prop([])), folder=Prop(None),
           to_recipients=none, cc_recipients=none, bcc_recipients=none)
    b._message, b._folder_path, b._address = lambda id: m, lambda f: "Ben/Inbox", lambda r: {}
    asked = b.get_message("1", "none", 0)["meeting"]
    assert (asked["start"], asked["end"]) == ("2027-01-15T00:00:00", "2027-01-16T00:00:00")
    calls = NS(**{n: Prop(v) for n, v in ev.values.items()})
    calls.accept_meeting = calls.accept_tentatively_meeting = calls.decline_meeting = lambda **how: None
    b._event = lambda id: calls
    assert b.respond_to_meeting("1", "accept", "", False)["start"] == "2027-01-15T00:00:00"


@mac_only
def test_mac_the_clocks_change_during_an_all_day_event(monkeypatch):
    """Outlook gives one offset for an event, here New York's of the summer."""
    from appscript import k
    from ms_outlook_mcp.backend.mac import whole_days
    monkeypatch.setenv("TZ", "Asia/Jerusalem")
    time.tzset()
    try:
        ny = {k.name: "America/New_York", k.offset: -14400}
        assert whole_days(D(2026, 10, 30, 6), D(2026, 11, 3, 7), True, ny) == (D(2026, 10, 30), D(2026, 11, 3))
        assert whole_days(D(2026, 10, 30, 6), D(2026, 10, 31, 6), True, {k.offset: -18000}) == (D(2026, 10, 30), D(2026, 10, 31))  # an hour before
        timed = D(2026, 10, 30, 6), D(2026, 10, 30, 6)
        assert whole_days(*timed, False, ny) == timed
        odd = D(2026, 10, 30, 11), D(2026, 10, 30, 12)  # no midnight there either: left as it is
        assert whole_days(*odd, True, ny) == odd == whole_days(*odd, True, k.missing_value) == whole_days(*odd, False, ny)
        assert whole_days(None, D(1, 1, 1, 1), True, ny) == (None, D(1, 1, 1, 1))
    finally:
        monkeypatch.undo()
        time.tzset()


@mac_only
def test_mac_a_series_of_all_day_events_is_on_its_own_days(zone):
    from appscript import k
    text = "\r\n".join(["BEGIN:VEVENT", "DTSTART:20270115T000000Z", "DTEND:20270116T000000Z", "RRULE:FREQ=WEEKLY;COUNT=3;BYDAY=FR", "END:VEVENT"])
    b = backend(on_server(is_recurring=True, icalendar_data=text))
    got = [(e["id"], e["start"], e["end"]) for e in listed(b, D(2027, 1, 16), D(2027, 1, 30))["events"]]
    assert got == [(f"1@2027-01-{d}T00:00", f"2027-01-{d}T00:00:00", f"2027-01-{d + 1}T00:00:00") for d in (22, 29)]
    assert listed(b, D(2027, 1, 23), D(2027, 1, 29))["events"] == []
    assert [e["id"] for e in listed(b, D(2027, 1, 15), D(2027, 1, 15, 1))["events"]] == ["1@2027-01-15T00:00"]  # its first hour, before midnight UTC in the east
    assert listed(b, D(2027, 1, 14), D(2027, 1, 15))["events"] == []
    b.app().calendar_events.ID(1).values["icalendar_data"] = None  # can't be read, so it is at its first time only
    assert [e["id"] for e in listed(b, D(2027, 1, 15), D(2027, 1, 15, 1))["events"]] == ["1"] and listed(b, D(2027, 1, 14), D(2027, 1, 15))["events"] == []
    b.app().calendar_events.ID(1).values["icalendar_data"] = text
    b._event = lambda id, reading=False: b.app().calendar_events.ID(1)
    assert b._to_read("1@2027-01-22T00:00")[1] == (D(2027, 1, 22), D(2027, 1, 23)) and k


@mac_only
def test_mac_a_change_to_an_all_day_event_keeps_its_days(zone, monkeypatch):
    from ms_outlook_mcp.backend.mac import MacBackend
    from ms_outlook_mcp.tools import UpdateEvent
    monkeypatch.setattr(MacBackend, "time_zone", lambda self: zone)

    def after(**change):
        ev = on_server(category=[], has_reminder=False)
        b = backend(ev)
        b._event, b._invited, b.get_event = lambda id: ev, lambda ev: False, lambda *a: {}
        b._add_files = lambda ev, paths: None
        b.update_event(UpdateEvent(id="1", **change))
        return ev
    for change in ({"all_day": True}, {"subject": "x"}, {"start": "2027-01-15"}, {"start": "2027-01-15", "end": "2027-01-16"}):
        ev = after(**change)  # none of these is another time
        assert (ev.values["start_time"], ev.values["end_time"]) == (in_utc(2027, 1, 15), in_utc(2027, 1, 16))
        assert ev.changes == (["subject"] if "subject" in change else [])  # telling Outlook again that it is all-day moves it on the server
    ev = after(start="2027-01-20")
    assert (ev.values["start_time"], ev.values["end_time"]) == (D(2027, 1, 20), D(2027, 1, 21))
    assert ev.changes == ["timezone", "start_time", "end_time"] and list(ev.values["timezone"].values()) == [zone]
    ev = after(all_day=False)
    assert (ev.values["start_time"], ev.values["end_time"]) == (D(2027, 1, 15), D(2027, 1, 16))
    ev = after(all_day=False, start="2027-01-15T09:00", end="2027-01-15T10:00")
    assert (ev.values["start_time"], ev.values["end_time"]) == (D(2027, 1, 15, 9), D(2027, 1, 15, 10)) and "timezone" in ev.changes


@mac_only
def test_mac_a_timed_event_of_another_zone_is_made_all_day_in_this_one(zone, monkeypatch):
    """Midnight here in an event kept in UTC reached the server as 02:00 (2026-12-28)."""
    from appscript import k
    from ms_outlook_mcp.backend.mac import MacBackend
    from ms_outlook_mcp.tools import UpdateEvent
    monkeypatch.setattr(MacBackend, "time_zone", lambda self: zone)
    for change, moved in (({"all_day": True, "start": "2027-01-20"}, True), ({"all_day": True}, True), ({"start": "2027-01-20T12:00"}, False)):
        ev, b = Event(1, D(2027, 1, 15, 10), D(2027, 1, 15, 11), timezone={k.name: "Etc/GMT", k.offset: 0}, category=[], has_reminder=False), backend()
        b._event, b._invited, b.get_event, b._add_files = lambda id: ev, lambda ev: False, lambda *a: {}, lambda ev, paths: None
        b.update_event(UpdateEvent(id="1", **change))
        assert ev.changes == (["timezone", "all_day_flag"] if moved else []) + ["start_time", "end_time"]


@mac_only
def test_mac_an_all_day_event_of_someone_far_away():
    """Midnight there is another time here; it is on the days written there."""
    from appscript import k
    for hours in (-11, -5, 5.5, 13):
        zone = dt.timezone(dt.timedelta(hours=hours))
        first, after = (D(2027, 1, d, tzinfo=zone).astimezone().replace(tzinfo=None) for d in (15, 16))
        b = backend(Event(1, first, after, all_day_flag=True, timezone={k.name: "There", k.offset: int(hours * 3600)}))
        assert [(e["start"], e["end"]) for e in listed(b, D(2027, 1, 15), D(2027, 1, 16))["events"]] == [("2027-01-15T00:00:00", "2027-01-16T00:00:00")]


@mac_only
def test_mac_a_time_zone_that_outlook_does_not_know(monkeypatch):
    from appscript import k
    from ms_outlook_mcp.backend.mac import MacBackend
    from ms_outlook_mcp.tools import UpdateEvent

    class CommandError(Exception):
        errornumber = -1700

    def change(error, name="Nonsense/Zone", more={}, **values):
        monkeypatch.setattr(MacBackend, "time_zone", lambda self: name)
        ev, b, asked = on_server(**values), backend(), []
        kept = ev.values["timezone"]

        def refuse(v):
            asked.append(list(v.values()))
            raise error
        real = type(ev).__getattr__
        monkeypatch.setattr(Event, "__getattr__", lambda self, n: real(self, n) if n != "timezone" else type("P", (), {"set": staticmethod(refuse), "get": staticmethod(lambda: kept)}))
        try:
            b._set_fields(ev, UpdateEvent(id="1", subject="x", start="2027-01-20", end="2027-01-21", **more), {})
        except OutlookError:
            assert ev.changes == []
            raise
        finally:
            monkeypatch.setattr(Event, "__getattr__", real)
        return ev, asked
    there = {k.name: "There", k.offset: int(D(2027, 1, 20).astimezone().utcoffset().total_seconds()) + 3600}
    with pytest.raises(OutlookError, match=r"another time zone \(There\).*this computer's \(Nonsense/Zone\).*Nothing was changed"):
        change(CommandError(), timezone=there)
    with pytest.raises(OutlookError, match=r"\(unknown\).*Only its attachments were changed"):
        change(CommandError(), None, {"remove_attachments": ["1"]}, timezone=there)
    here = {k.name: "Here", k.offset: there[k.offset] - 3600}
    for name, zone in (("Nonsense/Zone", here), ("Nonsense/Zone", k.missing_value), (None, here)):  # no other zone, so nothing is off
        ev, asked = change(CommandError(), name, timezone=zone)
        assert asked == ([[name]] if name else []) and ev.values["start_time"] == D(2027, 1, 20)
    CommandError.errornumber = -1712  # Outlook does not answer
    with pytest.raises(CommandError):
        change(CommandError())


@mac_only
def test_mac_an_event_without_anyone_invited_is_no_meeting():
    """In an Exchange account those have an organizer too: oneself."""
    day = D(2027, 1, 15, 9), D(2027, 1, 15, 10)
    b = backend(Event(1, *day, organizer="Ben@example.com"), Event(2, *day, organizer="ben@example.com", attendees=["ana"]),
                Event(3, *day, organizer="ana@example.com"), Event(4, *day))
    got = {e["id"]: (e["meeting"], e["i_organize"]) for e in listed(b, D(2027, 1, 15), D(2027, 1, 16))["events"]}
    assert got == {"1": (False, True), "2": (True, True), "3": (True, False), "4": (False, False)}


# -- events made or changed a moment ago (tried 2026-12-30) -------------------
class Fresh(Event):
    """An event the server gets `there` seconds after it was made, and answers
    at the times of `answers`: each undoes what was changed before it."""

    def __init__(self, clock, there=0.5, answers=(0.9, 1.7), made=0, **values):
        from appscript import k
        super().__init__(7, D(2027, 6, 1, 9), D(2027, 6, 1, 10), **{"account": "exchange account", "plain_text_content": k.missing_value, **values})
        self.clock, self.there, self.answers, self.now = clock, there, list(answers), D.now() - dt.timedelta(seconds=made)
        self.first, self.deleted_at = dict(self.values), None

    def pass_time(self):
        while self.answers and self.answers[0] <= self.clock[0]:
            self.now += dt.timedelta(seconds=1)
            self.answers.pop(0)
            self.values = dict(self.first)

    def __getattr__(self, name):
        from appscript import k
        if name == "exchange_id":
            return Prop("AAMk" if self.there is not None and self.clock[0] >= self.there else k.missing_value)
        if name == "modification_date":
            return Prop(self.now)
        return super().__getattr__(name)

    def delete(self):
        self.deleted_at = self.clock[0]


@pytest.fixture
def fresh(monkeypatch):
    """fresh(**how) -> (backend, event), on a clock that only waiting moves."""
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend import mac
    clock = [0.0]

    def make(**how):
        ev = Fresh(clock, **how)

        def sleep(seconds):
            clock[0] += seconds
            ev.pass_time()
        monkeypatch.setattr(mac.time, "monotonic", lambda: clock[0])
        monkeypatch.setattr(mac.time, "sleep", sleep)
        b = backend(ev)
        b._accounts = lambda: [("exchange", "exchange account"), ("imap", "another")]
        b._invited = lambda ev: False
        b.get_event = lambda id, body, n: {"id": id, "start": ev.values["start_time"]}
        return b, ev
    make.clock = clock
    return make


def move(b, hour=15):
    from ms_outlook_mcp.tools import UpdateEvent
    return b.update_event(UpdateEvent(id="7", start=f"2027-06-01T{hour}:00"))


def test_mac_a_title_is_a_text_also_when_there_is_none():
    k = pytest.importorskip("appscript").k
    from ms_outlook_mcp.backend.mac import title_of
    assert [title_of(x) for x in ("Lunch", "", None, k.missing_value)] == ["Lunch", "", "", ""]


def test_mac_an_event_without_a_title_is_deleted_as_one(fresh):
    from appscript import k
    b, ev = fresh(subject=k.missing_value)
    assert b.delete_event("7") == {"deleted": True, "subject": "", "where": "Deleted Items"}


@pytest.mark.parametrize("there, answers", [(0.5, (0.9, 1.7)), (1.9, (2.1,)), (0, ()), (3, (3.2, 4.4))])
def test_mac_a_change_to_a_new_event_waits_for_the_servers_answers(fresh, there, answers):
    b, ev = fresh(there=there, answers=answers)
    move(b)
    waited = fresh.clock[0]
    assert not ev.answers and max((there, *answers)) + 2 <= waited + 0.01 and waited < max((there, *answers)) + 2.4
    assert (ev.values["start_time"], ev.values["end_time"]) == (D(2027, 6, 1, 15), D(2027, 6, 1, 16))


def test_mac_an_event_changed_by_an_invited_user_waits_too(fresh):
    from ms_outlook_mcp.tools import UpdateEvent
    b, ev = fresh()
    b._invited = lambda ev: True
    out = b.update_event(UpdateEvent(id="7", show_as="free"))
    assert ev.changes == ["free_busy_status"] and not ev.answers and fresh.clock[0] > 3 and "server" not in out["note"]


@pytest.mark.parametrize("how", [{"made": 90}, {"made": 90, "there": None}, {"account": "another"}])
def test_mac_an_older_event_or_one_no_server_has_is_changed_at_once(fresh, how):
    """Also one of an hour ago that Outlook, offline, has not sent yet."""
    b, ev = fresh(**{"there": 0, "answers": (), **how})
    move(b)
    b.delete_event("7")
    assert fresh.clock[0] == 0 and ev.deleted_at == 0 and ev.values["start_time"].hour == 15


def test_mac_a_deletion_waits_only_until_the_server_has_the_event(fresh):
    """It comes back when it is deleted before that."""
    b, ev = fresh(there=1.5, answers=(1.8, 2.5))
    assert b.delete_event("7") == {"deleted": True, "subject": "e7", "where": "Deleted Items"} and 1.5 <= ev.deleted_at < 1.7


@pytest.mark.parametrize("how", [{"there": None, "answers": ()}, {"answers": [n + 0.5 for n in range(30)]}])
@pytest.mark.parametrize("invited", [False, True])
def test_mac_when_the_server_is_not_done_in_time_the_answer_says_so(fresh, how, invited):
    """Offline, or with answer after answer."""
    from ms_outlook_mcp.tools import INVITED_NOTE, UpdateEvent
    b, ev = fresh(**how)
    b._invited = lambda ev: invited
    out = b.update_event(UpdateEvent(id="7", show_as="free"))
    assert 10 <= fresh.clock[0] < 10.3 and ev.changes == ["free_busy_status"]
    assert "may still have been busy with this event, so this change may not stay" in out["note"] and (INVITED_NOTE in out["note"]) is invited


def test_mac_offline_only_the_first_change_waits(fresh):
    b, ev = fresh(there=None, answers=())
    first = move(b)["note"]
    waited = fresh.clock[0]
    assert move(b, 17)["note"] == first == b.delete_event("7")["note"].replace("it may come back", "this change may not stay")
    assert fresh.clock[0] == waited < 10.3


def test_mac_offline_other_new_events_wait_less(fresh):
    """Twenty new ones to delete would take over three minutes."""
    b, ev = fresh(there=None, answers=())
    b._fresh[8] = 0.0, False
    assert "may come back" in b.delete_event("7")["note"] and 3 <= ev.deleted_at < 3.3


def test_mac_offline_for_one_does_not_cut_short_another_the_server_has(fresh):
    b, ev = fresh(there=2.9, answers=(3.6, 4.4))
    b._fresh[8] = 0.0, False
    assert "note" not in move(b) and fresh.clock[0] > 6 and ev.values["start_time"].hour == 15


def test_mac_an_event_the_server_gets_late_is_looked_at_again(fresh):
    b, ev = fresh(there=11, answers=())
    assert "may not stay" in move(b)["note"]
    fresh.clock[0] = 11.5
    ev.answers, ev.first = [12.0], dict(ev.values)
    assert "note" not in move(b, 17) and 14 <= fresh.clock[0] < 14.3 and ev.values["start_time"].hour == 17


@pytest.mark.parametrize("invited, change, why", [
    (False, {"show_as": "working_elsewhere"}, "isn't available on the Mac"), (True, {"show_as": "working_elsewhere"}, "isn't available on the Mac"),
    (False, {"end": "2027-06-01T08:00"}, "end"), (False, {"remove_attachments": ["nope.txt"]}, "nope.txt")])
def test_mac_what_is_refused_does_not_wait(fresh, invited, change, why):
    from ms_outlook_mcp.tools import UpdateEvent
    b, ev = fresh()
    b._invited = lambda ev: invited
    with pytest.raises(OutlookError, match=why):
        b.update_event(UpdateEvent(id="7", **change))
    assert fresh.clock[0] == 0 and ev.changes == []


def test_mac_the_files_of_a_new_event_are_picked_after_the_servers_answers(fresh):
    """Outlook's references to them are by position."""
    from ms_outlook_mcp.tools import UpdateEvent
    b, ev = fresh()
    gone = []

    def file(name, when):
        return type("File", (), {"name": Prop(name), "delete": lambda self: gone.append((name, when))})()
    ev.first["attachments"] = [file("a.txt", "after")]
    ev.values["attachments"] = [file("b.txt", "before"), file("a.txt", "before")]
    b.update_event(UpdateEvent(id="7", remove_attachments=["a.txt"]))
    assert gone == [("a.txt", "after")]


def test_mac_a_deletion_the_server_may_not_have_says_so(fresh):
    b, ev = fresh(there=None, answers=())
    b._fresh = {8: (0.0, None), 9: (0.0, True)}  # others, made here or done: no reason to wait less
    out = b.delete_event("7")
    assert 10 <= ev.deleted_at < 10.3 and out["deleted"] and "so it may come back" in out["note"]


def test_mac_a_new_event_is_waited_for_once(fresh):
    b, ev = fresh()
    assert "note" not in move(b)
    waited = fresh.clock[0]
    move(b, 17)
    b.delete_event("7")
    assert waited > 3 and fresh.clock[0] == waited == ev.deleted_at and ev.values["end_time"].hour == 18


def test_mac_an_event_changed_again_much_later_is_waited_for_again(fresh):
    """Its server may have answers again, to a change from elsewhere."""
    b, ev = fresh()
    move(b)
    fresh.clock[0] += 61
    ev.answers, ev.first = [fresh.clock[0] + 0.5], dict(ev.values)
    move(b, 17)
    assert not ev.answers and ev.values["start_time"].hour == 17 and len(b._fresh) == 1


def test_mac_a_new_event_whose_date_is_not_there_yet_is_waited_for(fresh):
    from appscript import k
    b, ev = fresh()
    ev.now, ev.pass_time = k.missing_value, lambda: None
    assert b._settled(ev) and 2.5 <= fresh.clock[0] < 2.7


@pytest.mark.parametrize("hours", [-2, 2])
@pytest.mark.parametrize("answered", [False, True])
def test_mac_a_server_with_another_clock_is_waited_for(fresh, hours, answered):
    """The date an event gets with an answer is the server's; `answered`: it
    has one before anything is asked, of an event made here."""
    b, ev = fresh()
    if answered:
        b._fresh[7] = 0.0, None
        ev.now += dt.timedelta(hours=hours)
    passes = ev.pass_time

    def pass_time():
        before = len(ev.answers)
        passes()
        if len(ev.answers) < before:
            ev.now += dt.timedelta(hours=0 if answered else hours)
    ev.pass_time = pass_time
    move(b)
    assert not ev.answers and ev.values["start_time"].hour == 15


def test_mac_a_date_that_is_still_to_come_does_not_make_an_event_old(fresh):
    b, ev = fresh(made=-7200)
    move(b)
    assert not ev.answers and ev.values["start_time"].hour == 15


@pytest.mark.parametrize("prop", ["account", "exchange_id", "modification_date"])
def test_mac_what_outlook_does_not_tell_of_an_event_stops_no_change(fresh, prop, monkeypatch):
    b, ev = fresh()
    get = Fresh.__getattr__

    def fails():
        raise RuntimeError("Can't get reference. (-1728)")
    monkeypatch.setattr(Fresh, "__getattr__", lambda self, name: Prop(fails) if name == prop else get(self, name))
    out = move(b)
    assert ev.values["start_time"].hour == 15 and "may not stay" in out["note"]
    assert "may come back" in b.delete_event("7")["note"] and ev.deleted_at == 0


def test_mac_outlook_not_answering_stops_the_change(fresh, monkeypatch):
    from ms_outlook_mcp.backend import mac
    b, ev = fresh()
    monkeypatch.setattr(mac, "no_answer", lambda exc: True)
    b._syncs = lambda ev: 1 / 0
    with pytest.raises(ZeroDivisionError):
        move(b)
    assert ev.changes == []


def test_mac_what_waits_only_for_the_server_to_have_it_is_no_full_wait(fresh):
    b, ev = fresh()
    assert b._settled(ev, 0) and ev.answers
    move(b)
    assert not ev.answers and ev.values["start_time"].hour == 15


def test_mac_a_new_event_is_read_after_the_servers_answers(fresh):
    """Its length was three hours for a moment, which the server undoes."""
    b, ev = fresh()
    ev.values["end_time"] = D(2027, 6, 1, 12)
    move(b)
    assert (ev.values["start_time"], ev.values["end_time"]) == (D(2027, 6, 1, 15), D(2027, 6, 1, 16))


@mac_only
def test_mac_an_event_without_a_title_is_listed():
    """The time is taken all the same."""
    from appscript import k
    ev = Event(3, D(2026, 12, 8, 9), D(2026, 12, 8, 10), subject=k.missing_value)
    b = backend(ev, Event(4, D(2026, 12, 8, 11), D(2026, 12, 8, 12)))
    assert [(e["id"], e["subject"]) for e in listed(b, D(2026, 12, 8), D(2026, 12, 9))["events"]] == [("3", ""), ("4", "e4")]
