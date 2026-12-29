"""Outlook for Mac's series: making one, and changing or deleting one of its
occurrences, on stand-ins that do what Outlook 16.118 did (tried 2026-12-29)."""

import datetime as dt
import re
import sys
from types import SimpleNamespace

import pytest

from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.recurrence import around, planned_at
from ms_outlook_mcp.tools import CreateEvent, UpdateEvent
from test_mac_calendar import Event, Prop, backend, series

D = dt.datetime
mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")


# -- making a series ----------------------------------------------------------
class Made(Event):
    """An event as Outlook makes it, which may refuse a pattern."""
    refuses = False

    def __init__(self, props):
        from appscript import k
        super().__init__(9, props[k.start_time], props[k.end_time], subject=props[k.subject], has_reminder=False, reminder_time=15)
        self.deleted = False
        self.recurrence = Prop({})
        self.recurrence.set = self.repeat

    def repeat(self, pattern):
        if self.refuses:
            raise RuntimeError("Outlook got an error: Parameter error. (-50)")
        self.changes.append("recurrence")
        self.pattern = pattern

    def delete(self):
        self.deleted = True


def create(refuses=False, **given):
    """(the event made, or None; what was refused)"""
    b, made = backend(), []

    def make(new, at, with_properties):
        made.append(Made(with_properties))
        made[-1].refuses = refuses
        return made[-1]
    app = b.app()
    app.make = make
    b.app = lambda: app
    b.get_event = lambda id, body, n: {"id": id, "reminder_minutes": -1}
    try:
        b.create_event(CreateEvent(subject="Gym", **{"start": "2026-12-28T18:00", "end": "2026-12-28T19:30", **given}))
    except OutlookError as exc:
        return made[-1] if made else None, str(exc)
    return made[-1], None


WEEKDAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")


@mac_only
@pytest.mark.parametrize("asked, first, pattern, days", [
    ({"every": "day", "interval": 3, "count": 5}, "12-28", {"type": "daily", "interval": 3, "end": ("end_numbered_type", 5)}, None),
    ({"every": "week"}, "12-28", {"type": "weekly", "interval": 1, "end": ("no_end_type", None)}, "mon"),
    # Outlook keeps a start that is no day of the pattern, and nothing happens on it.
    ({"every": "week", "interval": 2, "days": ["tue", "thu"], "until": "2027-01-31"}, "12-29",
     {"type": "weekly", "interval": 2, "end": ("end_date_type", D(2027, 1, 31))}, "tue thu"),
    ({"every": "month"}, "12-28", {"type": "absolute_monthly", "interval": 1, "day": 28}, None),
    ({"every": "month", "which": "last", "days": ["thu"]}, "12-31", {"type": "relative_monthly", "interval": 1, "ordinal": 5}, "thu"),
    ({"every": "month", "interval": 2, "which": "first", "days": ["mon", "tue", "wed", "thu", "fri"]}, "01-01",
     {"type": "relative_monthly", "interval": 2, "ordinal": 1}, "mon tue wed thu fri"),
    ({"every": "year"}, "12-28", {"type": "absolute_yearly", "interval": 1, "day": 28, "month": 12}, None),
    ({"every": "year", "which": "fourth", "days": ["thu"]}, "12-23", {"type": "relative_yearly", "interval": 1, "ordinal": 4, "month": 12}, "thu"),
    # Outlook takes more than one year only as months.
    ({"every": "year", "interval": 2}, "12-28", {"type": "absolute_monthly", "interval": 24, "day": 28}, None),
    ({"every": "year", "interval": 83, "which": "last", "days": ["thu"]}, "12-31", {"type": "relative_monthly", "interval": 996, "ordinal": 5}, "thu"),
])
def test_a_pattern_as_outlook_takes_it(asked, first, pattern, days):
    from appscript import k
    ev, refused = create(recurrence=asked)
    assert refused is None
    got = dict(ev.pattern)
    start = got.pop(k.start_date)
    assert start.time() == dt.time() and start.strftime("%m-%d") == ("12-23" if first == "12-23" else first)
    assert ev.values["start_time"] == start + dt.timedelta(hours=18) and ev.values["end_time"] == start + dt.timedelta(hours=19, minutes=30)
    end = got.pop(k.end_date)
    assert (end[k.end_type], end.get(k.data_)) == (getattr(k, pattern.get("end", ("no_end_type", None))[0]), pattern.get("end", (None, None))[1])
    on = got.pop(k.days_of_week, None)
    assert (" ".join(d[:3] for d in WEEKDAYS if on[getattr(k, d)]) if on else None) == days and (on is None or len(on) == 7)
    names = {"type": k.recurrence_type, "interval": k.occurrence_interval, "day": k.day_of_month, "ordinal": k.ordinal, "month": k.month_number}
    want = {names[n]: getattr(k, v) if n == "type" else v for n, v in pattern.items() if n != "end"}
    assert got == want


@mac_only
def test_a_series_exchange_would_not_take_is_not_made():
    """It keeps every other new event of the calendar from the server too."""
    ev, refused = create(recurrence={"every": "year", "interval": 84})
    assert ev is None and "more than 83 years" in refused and "nothing was made" in refused


@mac_only
@pytest.mark.parametrize("asked, end, apart", [
    ({"every": "day", "count": 5}, "2027-01-02", "1 day later"), ({"every": "week", "days": ["mon", "tue"]}, "2026-12-30", "1 day later"),
    ({"every": "week", "days": ["mon", "thu"]}, "2027-01-01", "3 days later"), ({"every": "week"}, "2027-01-05", "7 days later"),
    ({"every": "day", "count": 1}, "2027-01-02", None), ({"every": "day", "until": "2026-12-28"}, "2027-01-02", None),
    ({"every": "day", "count": 5}, "2026-12-29", None), ({"every": "week", "days": ["mon", "thu"]}, "2026-12-31", None), ({"every": "month"}, "2027-01-25", None)])
def test_a_series_whose_dates_overlap_is_not_made(asked, end, apart):
    """Outlook takes it, and Exchange never gets it."""
    ev, refused = create(start="2026-12-28", end=end, all_day=True, recurrence=asked)
    assert (ev is None and f"over when the next one starts, {apart}" in refused and "nothing was made" in refused) if apart else refused is None


@mac_only
def test_a_pattern_outlook_refuses_leaves_no_event():
    ev, refused = create(refuses=True, recurrence={"every": "week"})
    assert ev.deleted and "did not take that pattern" in refused and "nothing was made" in refused


@mac_only
def test_an_event_made_here_is_known_as_new():
    b = backend()
    app = b.app()
    app.make = lambda new, at, with_properties: Made(with_properties)
    b.app = lambda: app
    b.get_event = lambda id, body, n: {"id": id, "reminder_minutes": -1}
    out = b.create_event(CreateEvent(subject="Gym", start="2026-12-28T18:00", end="2026-12-28T19:30"))
    (id, (_, done)), = b._fresh.items()
    assert str(id) == out["id"] and done is None


@mac_only
def test_a_new_event_that_gives_no_id_is_not_left_there(monkeypatch):
    get, gone = Made.__getattr__, []

    def fails():
        raise RuntimeError("Can't get reference. (-1728)")
    monkeypatch.setattr(Made, "__getattr__", lambda ev, name: Prop(fails) if name == "id" else get(ev, name))
    monkeypatch.setattr(Made, "delete", lambda ev: gone.append(ev))
    with pytest.raises(Exception, match="-1728"):
        create()
    assert len(gone) == 1


@mac_only
def test_what_was_not_made_whole_does_not_come_back(monkeypatch):
    """It would, deleted before the server has it."""
    from ms_outlook_mcp.backend.mac import MacBackend
    done = []
    answers = [True, False]
    monkeypatch.setattr(MacBackend, "_settled", lambda b, ev, quiet=2: done.append(("waited", quiet)) or answers.pop(0))
    monkeypatch.setattr(Made, "delete", lambda ev: done.append("deleted"))
    _, refused = create(refuses=True, recurrence={"every": "week"})
    assert done == [("waited", 0), "deleted"] and "come back" not in refused
    _, refused = create(refuses=True, recurrence={"every": "week"})
    assert done[2:] == done[:2] and "nothing was made. Outlook's server" in refused and "may come back" in refused

    def fails(b, ev, quiet):
        raise OutlookSays(-1712)
    monkeypatch.setattr(MacBackend, "_settled", fails)
    _, refused = create(refuses=True, recurrence={"every": "week"})
    assert len(done) == 4 and "did not take that pattern" in refused and "the unfinished event may still be there" in refused


@mac_only
@pytest.mark.parametrize("number, deleted", [(-50, True), (-1712, False)])
def test_a_field_outlook_refuses_leaves_no_event(monkeypatch, number, deleted):
    """Trying again would make a second one. Without an answer it may still be at it."""
    CommandError = type("CommandError", (OutlookSays,), {})
    from ms_outlook_mcp.backend.mac import MacBackend
    monkeypatch.setattr(MacBackend, "_set_fields", lambda *a: (_ for _ in ()).throw(CommandError(number)))
    made = []
    monkeypatch.setattr(Made, "delete", lambda ev: made.append(ev))
    with pytest.raises(CommandError):
        create(recurrence={"every": "week"})
    assert bool(made) is deleted


@mac_only
def test_an_all_day_series_repeats_before_it_is_all_day():
    ev, _ = create(start="2026-12-28", end="2026-12-30", all_day=True, recurrence={"every": "week", "days": ["wed"]})
    assert ev.changes == ["recurrence", "all_day_flag"] and (ev.values["start_time"], ev.values["end_time"]) == (D(2026, 12, 30), D(2027, 1, 1))


@mac_only
def test_an_event_that_does_not_repeat_is_made_as_before():
    ev, refused = create()
    assert refused is None and ev.changes == [] and ev.values["start_time"] == D(2026, 12, 28, 18)


# -- the occurrences around one -----------------------------------------------
def own(planned, start=None, hours=1):
    """The lines of an occurrence with an event of its own."""
    start = start or planned
    line = lambda name, t: f"{name}:{t:%Y%m%dT%H%M%S}"  # noqa: E731
    return ["BEGIN:VEVENT", line("RECURRENCE-ID", planned), line("DTSTART", start), line("DTEND", start + dt.timedelta(hours=hours)), "END:VEVENT"]


def weekly(*more, start=D(2026, 12, 1, 9), rule="FREQ=WEEKLY;COUNT=5;BYDAY=TU", gone=(), hours=1):
    """Tuesdays: 1, 8, 15, 22 and 29 December."""
    end = start + dt.timedelta(hours=hours)
    return "\r\n".join(["BEGIN:VEVENT", f"DTSTART:{start:%Y%m%dT%H%M%S}", f"DTEND:{end:%Y%m%dT%H%M%S}", f"RRULE:{rule}",
                        *[f"EXDATE:{t:%Y%m%dT%H%M%S}" for t in gone], "END:VEVENT", *more])


def test_the_occurrences_before_and_after_one():
    at = lambda *a: tuple(t and t[0].strftime("%d %H") for t in around(*a))  # noqa: E731
    tue = lambda day, hour=9: D(2026, 12, day, hour)  # noqa: E731
    assert at(weekly(), tue(15)) == ("08 09", "22 09")
    assert at(weekly(), tue(1)) == (None, "08 09") and at(weekly(), tue(29)) == ("22 09", None)
    assert at(weekly(gone=[tue(8), tue(22)]), tue(15)) == ("01 09", "29 09")  # the deleted ones don't count
    # A moved one counts where it is now.
    assert at(weekly(*own(tue(8), D(2026, 12, 10, 14)), *own(tue(22), D(2026, 12, 18, 7))), tue(15)) == ("10 14", "18 07")
    moved = weekly(*own(tue(15), D(2026, 12, 17, 14)))
    assert at(moved, D(2026, 12, 17, 14)) == ("08 09", "22 09") and at(moved, tue(8)) == ("01 09", "17 14")
    assert at(weekly(*own(tue(29), D(2027, 1, 9, 9))), tue(22)) == ("15 09", "09 09")
    assert around(weekly(rule="FREQ=DAILY"), D(9999, 12, 31, 9))[1] is None


def test_when_a_moved_one_was_planned():
    moved = weekly(*own(D(2026, 12, 8, 9)), *own(D(2026, 12, 15, 9), D(2026, 12, 17, 14)))
    assert planned_at(moved, D(2026, 12, 17, 14)) == D(2026, 12, 15, 9) and planned_at(moved, D(2026, 12, 8, 9)) == D(2026, 12, 8, 9)
    assert planned_at(moved, D(2026, 12, 15, 9)) is None and planned_at(weekly(), D(2026, 12, 15, 9)) is None


# -- changing and deleting one ------------------------------------------------
class OutlookSays(Exception):
    def __init__(self, number):
        super().__init__(f"Command failed ({number})")
        self.errornumber = number


class Occurrence(Event):
    """One occurrence as an event of its own. `loses`: how many of the changes
    the server's answer undoes; `goes`: it gets another id at the first use."""

    def __init__(self, id, whole, start, end, loses=0, goes=False):
        from appscript import k
        super().__init__(id, start, end, is_occurrence=True, master=whole, subject=whole.values["subject"], plain_text_content="",
                         has_reminder=False, reminder_time=15, is_private=False, category=[], account=whole.values["account"], exchange_id="")
        self.whole, self.loses, self.goes, self.asked, self.deleted = whole, loses, goes, 0, False
        self.names = {k.start_time: "start_time", k.end_time: "end_time", k.all_day_flag: "all_day_flag"}
        self.properties = Prop({})
        self.properties.set = self.put

    def __getattr__(self, name):
        if name == "exchange_id":
            def get():  # the server knows it a moment later
                self.asked += 1
                if self.goes:
                    raise OutlookSays(-1728)
                return "AAMk" if self.asked > 2 else ""
            return Prop(get)
        return super().__getattr__(name)

    def put(self, values):
        assert self.asked > 2 or not self.whole.syncs, "changed before the server had it"
        assert set(values) <= set(self.names), "Outlook ignores all of them"
        before = dict(self.values)
        self.changes.append("+".join(sorted(self.names[x] for x in values)))
        self.values.update({self.names[x]: v for x, v in values.items()})
        if self.loses:
            self.loses -= 1
            self.whole.later = lambda: self.values.update(before)

    def delete(self):
        if self.goes:
            raise OutlookSays(-1728)
        self.deleted = True
        self.whole.gone.append(self)


class Whole(Event):
    """A series, with its occurrences by the time they were planned for."""

    def __init__(self, rule="FREQ=WEEKLY;COUNT=5;BYDAY=TU", start=D(2026, 12, 1, 9), hours=1, syncs=True, text=(), **values):
        account = "exchange account" if syncs else "On My Computer"
        super().__init__(5, start, start + dt.timedelta(hours=hours), is_recurring=True, subject="Stand-up", account=account, exchange_id="AAMk", is_private=False,
                         icalendar_data=weekly(*text, start=start, rule=rule, hours=hours), category=[], **values)
        self.syncs, self.made, self.gone, self.asked_for, self.later, self.comes_back = syncs, {}, [], [], None, 0

    def get_occurrence_of(self, at):
        self.asked_for.append(at)
        one = self.made.get(at)
        if one is not None and one.goes and one.asked:  # the one the server has
            one = self.made[at] = Occurrence(one.values["id"] + 1, self, at, at + (self.values["end_time"] - self.values["start_time"]))
        if one is not None and one.deleted and self.comes_back:
            self.comes_back -= 1
            one.deleted = False
        if one is None or one.deleted:
            raise OutlookSays(-10008)
        return one


@pytest.fixture
def day(monkeypatch):
    """day(whole, one=Occurrence options) -> the backend, with that series."""
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend import mac

    clock = [0.0]

    def make(whole, at=D(2026, 12, 15, 9), length=None, **one):
        length = length or whole.values["end_time"] - whole.values["start_time"]
        whole.made[at] = Occurrence(20, whole, at, at + length, **one)

        def sleep(seconds):
            clock[0] += seconds
            if whole.later:
                whole.later, later = None, whole.later
                later()
        monkeypatch.setattr(mac.time, "monotonic", lambda: clock[0])
        monkeypatch.setattr(mac.time, "sleep", sleep)
        b = backend(whole, whole.made[at])
        b._accounts = lambda: [("exchange", "exchange account"), ("imap", "another")]
        b._invited = lambda ev: False
        b.time_zone = lambda: "Asia/Jerusalem"
        b.get_event = lambda id, body, n: {"id": id}
        return b
    return make


def change(b, id="5@2026-12-15T09:00", **given):
    return b.update_event(UpdateEvent(id=id, **given))


def test_moving_one_occurrence(day):
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    out = change(b, start="2026-12-16T14:00")
    assert out["id"] == "20" and "id of its own" in out["note"]
    assert one.changes == ["end_time+start_time"] and one.values["end_time"] == D(2026, 12, 16, 15)
    assert whole.changes == [] and whole.asked_for == [D(2026, 12, 15, 9)]


def test_the_other_fields_of_one_occurrence_go_one_by_one(day):
    """All of them at once Outlook ignored, without an error."""
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    change(b, subject="Retro", location="Room 9", body="Bring numbers", show_as="tentative", reminder_minutes=45, end="2026-12-15T11:00",
           private=False, categories=[])  # these two are as they were
    assert one.changes == ["end_time+start_time", "subject", "location", "plain_text_content", "free_busy_status", "has_reminder", "reminder_time"]
    assert one.values["end_time"] == D(2026, 12, 15, 11) and one.values["reminder_time"] == 45


def test_one_that_was_changed_before_goes_by_its_own_id(day):
    planned, now = D(2026, 12, 15, 9), D(2026, 12, 17, 14)
    whole = Whole(text=own(planned, now))
    b = day(whole)
    one = whole.made[planned]
    one.values.update(start_time=now, end_time=now + dt.timedelta(hours=1))
    assert change(b, id="20", start="2026-12-18T08:00")["id"] == "20" and one.values["start_time"] == D(2026, 12, 18, 8)
    assert whole.asked_for == []
    one.values.update(start_time=now, end_time=now + dt.timedelta(hours=1))
    with pytest.raises(OutlookError, match="after the one of 2026-12-08T09:00 and before the one of 2026-12-22T09:00; nothing was changed"):
        change(b, id="20", start="2026-12-22T07:00")
    b.delete_event("20")
    assert one.deleted and whole.asked_for == [planned]  # asked again, for whether it is gone


@pytest.mark.parametrize("start, end, taken", [
    ("2026-12-15T22:00", None, True), ("2026-12-21T09:00", None, True), ("2026-12-09T00:00", None, True),
    ("2026-12-08T23:00", None, False),  # the day of the one before
    ("2026-12-22T07:00", None, False), ("2026-12-23T09:00", None, False), ("2026-12-07T09:00", None, False),
    ("2026-12-15T09:00", "2026-12-25T09:00", False),  # over the next
    ("2026-12-15T09:00", "2026-12-22T09:00", True)])
def test_what_exchange_would_not_take_is_refused_before_anything_changes(day, start, end, taken):
    """Outlook for Mac shows it moved all the same, and nobody else ever sees it there."""
    whole = Whole()
    b = day(whole)
    given = {"start": start, **({"end": end} if end else {})}
    if taken:
        assert change(b, **given)["id"] == "20"
        return
    with pytest.raises(OutlookError, match="after the one of 2026-12-08T09:00 and before the one of 2026-12-22T09:00; nothing was changed.*single event"):
        change(b, subject="x", **given)
    assert whole.asked_for == [] and whole.made[D(2026, 12, 15, 9)].changes == []


def test_the_day_on_which_the_one_before_ends_is_free_again(day):
    night = own(D(2026, 12, 8, 9), D(2026, 12, 8, 22), hours=5)
    whole = Whole(text=night)
    assert change(day(whole), start="2026-12-09T03:00")["id"] == "20"
    whole = Whole(text=night)
    b = day(whole)
    with pytest.raises(OutlookError, match="after the one of 2026-12-08T22:00"):
        change(b, start="2026-12-09T02:00")


def test_the_first_and_the_last_one_have_room_on_one_side(day):
    whole = Whole()
    assert change(day(whole, at=D(2026, 12, 1, 9)), id="5@2026-12-01T09:00", start="2026-11-20T09:00")["id"] == "20"
    whole = Whole()
    assert change(day(whole, at=D(2026, 12, 29, 9)), id="5@2026-12-29T09:00", start="2027-02-20T09:00")["id"] == "20"


def test_a_change_the_server_undoes_is_made_again(day):
    whole = Whole()
    b, one = day(whole, loses=2), whole.made[D(2026, 12, 15, 9)]
    change(b, start="2026-12-16T14:00")
    assert one.changes == ["end_time+start_time"] * 3 and one.values["start_time"] == D(2026, 12, 16, 14)
    whole = Whole()
    b = day(whole, loses=9)
    with pytest.raises(OutlookError, match="did not keep the change to this occurrence.*try again"):
        change(b, start="2026-12-16T14:00")


def test_an_occurrence_that_gets_another_id_meanwhile_is_asked_for_again(day):
    whole = Whole()
    b = day(whole, goes=True)
    assert change(b, start="2026-12-16T14:00")["id"] == "21" and len(whole.asked_for) == 2


def test_another_error_is_no_reason_to_try_again(day):
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    one.properties.set = lambda values: (_ for _ in ()).throw(OutlookSays(-1712))
    with pytest.raises(OutlookSays):
        change(b, start="2026-12-16T14:00")
    assert len(whole.asked_for) == 1


def test_a_calendar_that_is_only_on_this_mac_waits_for_no_server(day):
    whole = Whole(syncs=False)
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    change(b, start="2026-12-16T14:00")
    assert one.asked == 0 and one.changes == ["end_time+start_time"]


@pytest.mark.parametrize("given, words", [
    ({"private": True}, "private can't be set on one occurrence.*doesn't keep it there"), ({"categories": ["Work"]}, "categories can't be set.*keep them there"),
    ({"add_attachments": ["/x"], "private": True}, "private and attachments can't"), ({"remove_attachments": [1]}, "attachments can't"),
    ({"recurrence": {"every": "week"}}, "belongs to the whole series"), ({"show_as": "working_elsewhere"}, "isn't available on the Mac"),
    ({"add_attendees": ["ana@example.com"]}, "isn't possible on the Mac"), ({"end": "2026-12-15T08:00"}, "`end` must be after the start"),
])
def test_what_one_occurrence_cannot_have_is_refused_first(day, given, words):
    whole = Whole()
    b = day(whole)
    with pytest.raises(OutlookError, match=words):
        change(b, subject="x", **given)
    assert whole.asked_for == [] and whole.changes == []


def test_one_occurrence_of_an_all_day_series(day, monkeypatch):
    whole = Whole(start=D(2026, 12, 1), hours=48, all_day_flag=True)
    b = day(whole, at=D(2026, 12, 15))
    one = whole.made[D(2026, 12, 15)]
    one.values["all_day_flag"] = True
    with pytest.raises(OutlookError, match="all-day event: give `start` and `end` as dates"):
        change(b, id="5@2026-12-15T00:00", start="2026-12-16T10:00")
    change(b, id="5@2026-12-15T00:00", start="2026-12-16")
    assert one.changes == ["end_time+start_time"] and one.values["end_time"] == D(2026, 12, 18)
    whole = Whole(start=D(2026, 12, 1), hours=48, all_day_flag=True)
    b = day(whole, at=D(2026, 12, 15))
    one = whole.made[D(2026, 12, 15)]
    one.values["all_day_flag"] = True
    change(b, id="5@2026-12-15T00:00", all_day=False, start="2026-12-15T10:00", end="2026-12-15T12:00")
    assert one.changes[-1] == "all_day_flag+end_time+start_time" and one.values["all_day_flag"] is False


def test_deleting_one_occurrence_tells_the_server_through_the_series(day):
    """Without a change to the series the server never heard of it."""
    whole = Whole()
    b = day(whole)
    out = b.delete_event("5@2026-12-15T09:00")
    assert out["deleted"] and out["occurrence"] == "2026-12-15T09:00:00" and "rest of the series stays" in out["note"]
    assert len(whole.gone) == 1 and whole.changes == ["subject"] and whole.values["subject"] == "Stand-up"


def test_an_occurrence_that_comes_back_is_deleted_again(day):
    whole = Whole()
    b = day(whole)
    whole.comes_back = 2
    assert b.delete_event("5@2026-12-15T09:00")["deleted"] and len(whole.gone) == 3
    whole = Whole()
    b = day(whole)
    whole.comes_back = 9
    with pytest.raises(OutlookError, match="did not keep the deletion.*whether it is there"):
        b.delete_event("5@2026-12-15T09:00")


def test_a_date_the_series_does_not_have_is_an_error(day):
    b = day(Whole())
    for do in (lambda: b.delete_event("5@2026-12-16T09:00"), lambda: change(b, id="5@2026-12-16T09:00", subject="x")):
        with pytest.raises(OutlookError, match="has no occurrence at"):
            do()


def test_one_occurrence_of_an_invitation_is_left_to_outlook(day):
    whole = Whole()
    b = day(whole)
    b._invited = lambda ev: ev is whole
    for do in (lambda: b.delete_event("5@2026-12-15T09:00", False), lambda: change(b, reminder_minutes=5)):
        with pytest.raises(OutlookError, match="invited to.*whole series.*'5'; nothing was changed"):
            do()
    with pytest.raises(OutlookError, match="one occurrence of a meeting can't be answered.*whole series with its id: '5'"):
        b.respond_to_meeting("5@2026-12-15T09:00", "accept", "", False)
    assert whole.asked_for == []


def test_one_occurrence_of_the_users_own_meeting_is_not_changed_behind_the_attendees_backs(day):
    from appscript import k
    whole = Whole(attendees=["ana"], organizer="Ben <ben@example.com>")
    b = day(whole)
    with pytest.raises(OutlookError, match="Changing a meeting with attendees isn't possible on the Mac"):
        change(b, start="2026-12-16T14:00")
    with pytest.raises(OutlookError, match="meeting you organized"):
        b.delete_event("5@2026-12-15T09:00")
    assert whole.asked_for == [] and k


def test_a_series_whose_text_cannot_be_read_moves_nothing(day):
    from appscript import k
    whole = Whole()
    b = day(whole)
    one = whole.made[D(2026, 12, 15, 9)]
    whole.values["icalendar_data"] = k.missing_value
    with pytest.raises(OutlookError, match="other times of this series could not be worked out.*Move it in Outlook"):
        change(b, id="20", start="2026-12-16T14:00")
    assert one.changes == []
    change(b, id="20", subject="Retro")  # which needs no other time
    assert one.changes == ["subject"]


def test_the_texts_say_what_the_mac_does():
    from ms_outlook_mcp.tools import TOOLS
    assert not re.search(r"occurrence only \(Windows\)", " ".join(t.description for t in TOOLS.values()))


def far_away():
    """A time zone in which a day begins at another time than here."""
    from appscript import k
    here = dt.datetime(2026, 12, 15).astimezone().utcoffset()
    return {k.name: "Etc/GMT+9" if here >= dt.timedelta(0) else "Etc/GMT-9"}


@mac_only
def test_whole_days_of_a_series_kept_in_another_time_zone_are_refused(day):
    """Outlook gives the wrong day of it, and deletes that one."""
    whole = Whole(start=D(2026, 12, 1), hours=48, all_day_flag=True, timezone=far_away())
    b = day(whole, at=D(2026, 12, 15))
    date = SimpleNamespace(planned=D(2026, 12, 15), times=(D(2026, 12, 15), D(2026, 12, 17)), event=None, wanted=())
    b._to_change = lambda id: (whole, date)
    with pytest.raises(OutlookError, match="kept in another time zone .*nothing was changed"):
        b.delete_event("5@2026-12-15T00:00")
    with pytest.raises(OutlookError, match="kept in another time zone .*nothing was changed"):
        change(b, id="5@2026-12-15T00:00", subject="x")
    timed = Whole(timezone=far_away())
    b = day(timed)
    with pytest.raises(OutlookError, match="kept in another time zone .*nothing was changed"):
        change(b, all_day=True, start="2026-12-15", end="2026-12-16")
    assert whole.asked_for == timed.asked_for == [] and whole.gone == []
    assert change(b, start="2026-12-16T14:00")["id"] == "20"  # a timed one is no trouble


def test_another_occurrence_than_the_one_asked_for_is_left_alone(day):
    whole = Whole()
    b = day(whole)
    other = whole.made[D(2026, 12, 15, 9)] = Occurrence(20, whole, D(2026, 12, 14, 9), D(2026, 12, 14, 10))
    for do in (lambda: b.delete_event("5@2026-12-15T09:00"), lambda: change(b, subject="x")):
        with pytest.raises(OutlookError, match="gave another occurrence for this one .2026-12-14T09:00., which was left alone"):
            do()
    assert not other.deleted and other.changes == whole.changes == []


def test_one_that_outlook_does_not_give_is_said_to_be_there_still(day):
    whole = Whole()
    b = day(whole)
    del whole.made[D(2026, 12, 15, 9)]
    with pytest.raises(OutlookError, match="no such occurrence of the series, so nothing was deleted"):
        b.delete_event("5@2026-12-15T09:00")
    with pytest.raises(OutlookError, match="no such occurrence of the series, so nothing was changed"):
        change(b, subject="x")
    assert whole.changes == []


def test_whole_days_go_by_the_offset_of_a_zone_without_a_known_name(day):
    from appscript import k
    here = int(dt.datetime(2026, 12, 15).astimezone().utcoffset().total_seconds())
    for offset, refused in ((here + 5 * 3600, True), (here + 3600, True), (here, False)):
        whole = Whole(start=D(2026, 12, 1), hours=48, all_day_flag=True, timezone={k.name: "Customized Time Zone", k.offset: offset})
        b = day(whole, at=D(2026, 12, 15))
        date = SimpleNamespace(planned=D(2026, 12, 15), times=(D(2026, 12, 15), D(2026, 12, 17)), event=None, wanted=None)
        b._to_change = lambda id: (whole, date)
        if refused:
            with pytest.raises(OutlookError, match="kept in another time zone"):
                b.delete_event("5@2026-12-15T00:00")
        else:
            assert b.delete_event("5@2026-12-15T00:00")["deleted"]


def changed_before(day, now, planned=D(2026, 12, 15, 9), hours=1, **values):
    """(the backend, the series, its occurrence 20 that was changed before)"""
    whole = Whole(text=own(planned, now, hours))
    b = day(whole)
    one = whole.made[planned]
    one.values.update(start_time=now, end_time=now + dt.timedelta(hours=hours), **values)
    return b, whole, one


def test_an_occurrence_with_attendees_of_its_own_is_theirs_too(day):
    """The series has none: they were invited to this one from elsewhere."""
    b, whole, one = changed_before(day, D(2026, 12, 17, 14), attendees=["ana"], organizer="ben@example.com")
    with pytest.raises(OutlookError, match="Changing a meeting with attendees isn't possible"):
        change(b, id="20", start="2026-12-18T08:00")
    with pytest.raises(OutlookError, match="meeting you organized: cancel it"):
        b.delete_event("20")
    assert not one.deleted and one.changes == whole.changes == []


def test_one_that_the_series_text_does_not_have_is_not_deleted_nor_moved(day):
    """Whether the server hears of it could not be checked."""
    for text in ((), None):
        whole = Whole()
        b = day(whole)
        whole.values["icalendar_data"] = weekly() if text == () else None
        with pytest.raises(OutlookError, match="nothing was deleted. Delete it in Outlook"):
            b.delete_event("20")
        with pytest.raises(OutlookError, match="could not be worked out .*nothing was changed"):
            change(b, id="20", start="2026-12-16T09:00")
        one = whole.made[D(2026, 12, 15, 9)]
        assert not one.deleted and one.changes == whole.changes == []
        assert change(b, id="20", subject="x")["id"] == "20"
        b._syncs = lambda ev: False  # a calendar that is only on this Mac
        assert b.delete_event("20")["deleted"] and one.deleted and whole.changes == []


@mac_only
def test_whole_days_in_another_zone_than_the_series(day):
    """As Outlook keeps a single all-day event that was on the server."""
    from appscript import k
    here = dt.datetime(2026, 12, 15).astimezone().utcoffset()
    utc = here or dt.timedelta(hours=2)  # when this computer is at UTC, a zone 2 hours off
    zone = {k.name: "Etc/GMT" if here else "Etc/GMT+2", k.offset: 0 if here else -7200}
    now = D(2026, 12, 15) + utc
    for given, changes, start in (({"start": "2026-12-16"}, ["timezone", "end_time+start_time"], D(2026, 12, 16)),
                                  ({"all_day": False}, ["all_day_flag+end_time+start_time"], D(2026, 12, 15))):
        b, whole, one = changed_before(day, now, hours=24, all_day_flag=True, timezone=zone)
        one.values["timezone"] = zone
        taken = one.put
        one.properties.set = lambda values: (taken(values), one.values.update(timezone=None))
        change(b, id="20", **given)
        assert one.changes == changes and one.values["start_time"] == start
    b, whole, one = changed_before(day, now, hours=24, all_day_flag=True, timezone=zone)
    assert b.delete_event("20")["occurrence"] == "2026-12-15T00:00:00" and one.deleted and whole.changes == ["subject"]


@mac_only
def test_the_days_are_those_of_the_series_own_zone(day):
    """Tried 2026-12-29 with a series kept in New York's time: Exchange took one
    on the day here of the one before, and not one on the day there of the next."""
    from appscript import k
    here = dt.datetime(2026, 12, 15).astimezone().utcoffset()
    behind = here - dt.timedelta(hours=7) >= dt.timedelta(hours=-12)
    offset = here + dt.timedelta(hours=-7 if behind else 7)
    zone = {k.name: "none that is known", k.offset: int(offset.total_seconds())}
    start = D(2026, 12, 1, 3 if behind else 20)  # the evening before there, or the morning after
    at = D(2026, 12, 15, start.hour)
    fits, not_ = ("2026-12-08T10:00", "2026-12-21T23:00") if behind else ("2026-12-22T13:00", "2026-12-09T01:00")
    whole = Whole(start=start, timezone=zone)
    assert change(day(whole, at=at), id=f"5@{at:%Y-%m-%dT%H:%M}", start=fits)["id"] == "20"
    whole = Whole(start=start, timezone=zone)
    b = day(whole, at=at)
    with pytest.raises(OutlookError, match="in order and on different days"):
        change(b, id=f"5@{at:%Y-%m-%dT%H:%M}", start=not_)


def test_a_calendar_that_is_only_on_this_mac_has_no_such_order(day):
    whole = Whole(syncs=False)
    assert change(day(whole), start="2026-12-23T09:00")["id"] == "20"


@pytest.mark.parametrize("given, name", [({"location": "Room 9"}, "location"), ({"body": "Bring numbers"}, "plain_text_content"), ({"show_as": "free"}, "free_busy_status"),
                                         ({"reminder_minutes": 0}, "has_reminder"), ({"all_day": True}, "all_day_flag")])
def test_any_field_that_outlook_ignores_is_noticed(day, given, name):
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    get = type(one).__getattr__

    class Deaf(Occurrence):
        def __getattr__(self, x):
            prop = get(self, x)
            if x == name:
                prop.set = lambda v: self.changes.append(x)
            return prop

        def put(self, values):
            super().put({k: v for k, v in values.items() if self.names[k] != name})
    one.__class__ = Deaf
    one.properties.set = one.put
    with pytest.raises(OutlookError, match="did not keep the change"):
        change(b, **given)


def test_an_error_after_the_new_times_says_that_they_are_set(day):
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    b._set_fields = lambda ev, p, cats: (_ for _ in ()).throw(OutlookSays(-50))
    with pytest.raises(OutlookError, match="^Outlook reported: .*-50.*has its new times all the same, but perhaps not the rest"):
        change(b, start="2026-12-16T14:00", location="x")
    b = day(Whole())
    b._set_fields = lambda ev, p, cats: (_ for _ in ()).throw(OutlookError("Too long."))
    with pytest.raises(OutlookError, match="^Too long. This occurrence has its new times"):
        change(b, start="2026-12-16T14:00", location="x")
    b = day(Whole())
    b._set_fields = lambda ev, p, cats: (_ for _ in ()).throw(OutlookSays(-50))
    with pytest.raises(OutlookSays):
        change(b, location="x")


def test_an_error_after_the_deletion_says_that_the_server_may_not_know(day):
    whole = Whole()
    b, one = day(whole), whole.made[D(2026, 12, 15, 9)]
    get = type(whole).__getattr__

    class Stuck(Whole):
        def __getattr__(self, x):
            prop = get(self, x)
            if x == "subject":
                prop.set = lambda v: (_ for _ in ()).throw(OutlookSays(-50))
            return prop
    whole.__class__ = Stuck
    with pytest.raises(OutlookError, match="-50.*deleted on this Mac, but the server may not have heard of it"):
        b.delete_event("5@2026-12-15T09:00")
    assert one.deleted


@pytest.mark.parametrize("back, done", [(0, True), (3, True), (4, False)])
def test_a_deletion_is_looked_at_after_the_last_try_too(day, back, done):
    whole = Whole()
    b = day(whole)
    whole.comes_back = back
    if done:
        assert b.delete_event("5@2026-12-15T09:00")["deleted"] and len(whole.gone) == back + 1
        return
    with pytest.raises(OutlookError, match="did not keep the deletion"):
        b.delete_event("5@2026-12-15T09:00")


def test_a_series_without_a_title(day):
    """Outlook gives "missing value" for it, and doesn't take that back (-1700)."""
    from appscript import k
    whole = Whole()
    b = day(whole)
    get = type(whole).__getattr__

    class Untitled(Whole):
        def __getattr__(self, x):
            prop = get(self, x)
            if x == "subject":
                put = prop.set
                prop.set = lambda v: put(k.missing_value) if v == "" else (_ for _ in ()).throw(OutlookSays(-1700))
            return prop
    whole.__class__, whole.values["subject"] = Untitled, k.missing_value
    out = b.delete_event("5@2026-12-15T09:00")
    assert out["deleted"] and out["subject"] == "" and whole.changes == ["subject"]
