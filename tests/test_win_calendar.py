"""Windows calendar rules measured on Outlook (docs/PROBES.md, 2026-12-25),
against fakes that behave the same: free/busy, a whole series, removed attendees."""

from __future__ import annotations

import datetime as dt
import time
import weakref

import pytest

from ms_outlook_mcp.backend import slot_codes
from ms_outlook_mcp.backend.win import PROP_FINVITED, PROP_LAST_SENT, PROP_REMOVED, WinBackend
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import UpdateEvent

D = dt.datetime
UTC = dt.timezone.utc


class Person:
    """Recipient.FreeBusy: 29 days from a midnight, a digit for each `step` of
    real time, the highest digit when several things are in it."""

    Name = "Ana"

    def __init__(self, busy, days=29):
        self.busy, self.days, self.asked = busy, days, []

    def Resolve(self):
        return True

    def FreeBusy(self, start, step, complete):
        day = start.replace(tzinfo=None)
        assert start.tzinfo and day.time() == dt.time() and complete is True
        self.asked.append(day.date())
        zero, out = day.astimezone(UTC), ["0"] * (self.days * 1440 // step)
        for s, e, digit in self.busy:
            first = (s.astimezone(UTC) - zero).total_seconds() / 60 / step
            last = (e.astimezone(UTC) - zero).total_seconds() / 60 / step
            for i in range(max(0, int(first)), min(len(out), int(-(-last // 1)))):
                out[i] = max(out[i], digit)
        return "".join(out)


def free_busy(person, start, end, interval=30):
    b = object.__new__(WinBackend)
    b.session = lambda: type("NS", (), {"CreateRecipient": lambda _s, who: person})()
    out = b.get_free_busy(["ana"], start, end, interval)
    return [(x["start"], x["end"], x["status"]) for x in out["people"][0]["busy"]], out["all_free"]


@pytest.fixture
def jerusalem(monkeypatch):
    """Clocks go forward on Friday 2027-03-26, back on Sunday 2027-10-31."""
    if not hasattr(time, "tzset"):
        pytest.skip("Windows takes its time zone from the system")
    monkeypatch.setenv("TZ", "Asia/Jerusalem")
    time.tzset()
    yield
    monkeypatch.undo()
    time.tzset()


def test_a_start_between_two_slots_does_not_move_the_busy_times():
    ana = Person([(D(2027, 4, 6, 10), D(2027, 4, 6, 11), "2")])
    busy, free = free_busy(ana, D(2027, 4, 6, 9, 10), D(2027, 4, 6, 12, 10))
    assert busy == [("2027-04-06T09:40", "2027-04-06T11:10", "busy")]  # the slots that hold it
    assert free == [{"start": "2027-04-06T09:10", "end": "2027-04-06T09:40"},
                    {"start": "2027-04-06T11:10", "end": "2027-04-06T12:10"}]
    busy, _ = free_busy(ana, D(2027, 4, 6, 9, 7), D(2027, 4, 6, 12), interval=7)
    assert busy == [("2027-04-06T09:56", "2027-04-06T11:06", "busy")]


def test_a_meeting_past_outlooks_29_days_is_found():
    ana = Person([(D(2027, 5, 14, 9), D(2027, 5, 14, 10), "2")])
    busy, _ = free_busy(ana, D(2027, 4, 5), D(2027, 5, 16))
    assert busy == [("2027-05-14T09:00", "2027-05-14T10:00", "busy")] and len(ana.asked) == 2


def test_what_outlook_gives_no_answer_for_is_unknown():
    class Short(Person):  # nothing after the first question
        def FreeBusy(self, start, step, complete):
            return "" if self.asked else super().FreeBusy(start, step, complete)
    busy, free = free_busy(Short([]), D(2027, 4, 5), D(2027, 5, 5))
    assert busy == [("2027-05-04T00:00", "2027-05-05T00:00", "unknown")]
    assert free == [{"start": "2027-04-05T00:00", "end": "2027-05-04T00:00"}]


def test_no_answer_at_all_is_an_error_and_working_elsewhere_is_not():
    b = object.__new__(WinBackend)
    who = {"none": Person([], days=0), "away": Person([(D(2027, 4, 5), D(2027, 4, 6), "5")])}
    b.session = lambda: type("NS", (), {"CreateRecipient": lambda _s, w: who[w]})()
    none, away = b.get_free_busy(["none", "away"], D(2027, 4, 5, 9), D(2027, 4, 5, 10), 30)["people"]
    assert none == {"who": "Ana", "error": "no free/busy information for this time"}
    assert away["busy"] == [{"start": "2027-04-05T09:00", "end": "2027-04-05T10:00", "status": "working_elsewhere", "may_hide_meetings": True}]
    # nor does a meeting earlier that day make it an answer
    class Early(Person):
        def FreeBusy(self, start, step, complete):
            return super().FreeBusy(start, step, complete)[:12 * 9]
    who["early"] = Early([(D(2027, 4, 5, 7), D(2027, 4, 5, 8), "2")])
    assert b.get_free_busy(["early"], D(2027, 4, 5, 9), D(2027, 4, 5, 10), 30)["people"] == [none]


def test_busy_wins_in_a_slot_and_working_elsewhere_is_not_called_free():
    ana = Person([(D(2027, 4, 8, 9), D(2027, 4, 8, 9, 10), "2"), (D(2027, 4, 8, 9, 10), D(2027, 4, 8, 11), "5")])
    busy, free = free_busy(ana, D(2027, 4, 8, 9), D(2027, 4, 8, 11))
    assert busy == [("2027-04-08T09:00", "2027-04-08T09:30", "busy"), ("2027-04-08T09:30", "2027-04-08T11:00", "working_elsewhere")]
    assert free == []
    ana = Person([(D(2027, 4, 8, 9), D(2027, 4, 8, 9, 10), "5"), (D(2027, 4, 8, 9, 10), D(2027, 4, 8, 10), "1")])  # may still hide one
    assert [x[2] for x in free_busy(ana, D(2027, 4, 8, 9), D(2027, 4, 8, 10))[0]] == ["working_elsewhere", "tentative"]
    nine = D(2027, 4, 8, 9), D(2027, 4, 8, 9, 30)
    for order in ("0415923", "3295140"):  # 9 is none that is known: it may be any
        for i, a in enumerate(order):
            for b in order[i + 1:]:
                wins = max(a, b, key="0415923".index)
                assert slot_codes([(*nine, a), (*nine, b)], *nine, 30) == wins.replace("9", "?")


@pytest.mark.parametrize("start, day", [(D(2027, 3, 20), 30), (D(2027, 3, 26), 26), (D(2027, 3, 26), 30)])
def test_times_are_right_after_the_clocks_go_forward(jerusalem, start, day):
    ana = Person([(D(2027, 3, day, 9), D(2027, 3, day, 10), "2")])
    busy, _ = free_busy(ana, start, D(2027, 4, 2))
    assert busy == [(f"2027-03-{day}T09:00", f"2027-03-{day}T10:00", "busy")]


def test_times_are_right_after_the_clocks_go_back(jerusalem):
    ana = Person([(D(2027, 10, d, 9), D(2027, 10, d, 10), "2") for d in (30, 31)] + [(D(2027, 11, 20, 9), D(2027, 11, 20, 10), "3")])
    busy, _ = free_busy(ana, D(2027, 10, 20), D(2027, 11, 25))
    assert busy == [("2027-10-30T09:00", "2027-10-30T10:00", "busy"), ("2027-10-31T09:00", "2027-10-31T10:00", "busy"),
                    ("2027-11-20T09:00", "2027-11-20T10:00", "out_of_office")]


class Pattern:
    PatternStartDate = D(2027, 5, 3, tzinfo=UTC)

    def __init__(self, changed=0, start=dt.time(9), minutes=30):
        self.StartTime, self.Duration = D.combine(dt.date(1899, 12, 30), start, UTC), minutes
        self.Exceptions = type("Exceptions", (), {"Count": changed})()


class Series:
    """The whole series: Outlook refuses Start, End and AllDayEvent on it."""

    MeetingStatus, RecurrenceState, AllDayEvent = 0, 1, False

    def __init__(self, pattern):
        self.__dict__.update(rp=pattern, set={}, saved=False)
        self.__dict__["Recipients"] = self.__dict__["Attachments"] = type("None_", (), {"Count": 0})()

    def GetRecurrencePattern(self):
        return self.rp

    def __setattr__(self, name, value):
        assert name not in ("Start", "End", "AllDayEvent"), "The object does not support this method."
        self.set[name] = value

    def Save(self):
        self.__dict__["saved"] = True


def update_series(series, **fields):
    b = object.__new__(WinBackend)
    b._appointment = lambda id: series
    b._event_result = lambda a, note=None, invited=False: {"note": note}
    return b.update_event(UpdateEvent(id="1", **fields))


def test_a_whole_series_gets_its_new_time_in_the_pattern():
    s = Series(Pattern())
    out = update_series(s, subject="x", start="2027-05-03T10:30", end="2027-05-03T11:15")
    assert (s.rp.StartTime.time(), s.rp.Duration) == (dt.time(10, 30), 45)
    assert s.set == {"Subject": "x"} and s.saved and "new ids" in out["note"]
    s = Series(Pattern())
    update_series(s, start="2027-05-03T23:45")  # the length stays, past midnight too
    assert (s.rp.StartTime.time(), s.rp.Duration) == (dt.time(23, 45), 30)
    s = Series(Pattern())
    update_series(s, end="2027-05-03T10:00")
    assert (s.rp.StartTime.time(), s.rp.Duration) == (dt.time(9), 60)


@pytest.mark.parametrize("fields, pattern, words", [
    ({"start": "2027-05-17T10:00"}, Pattern(), "2027-05-03"),
    ({"end": "2027-05-03T08:00"}, Pattern(), "after `start`"),
    ({"end": "2027-05-17T10:00"}, Pattern(), "within a day"),
    ({"all_day": True}, Pattern(), "all-day"),
    ({"start": "2027-05-03T10:00"}, Pattern(changed=2), "2 occurrence.*reset_changed_occurrences"),
])
def test_a_series_is_left_alone_when_its_new_time_cant_be_set(fields, pattern, words):
    s = Series(pattern)
    with pytest.raises(OutlookError, match=words):
        update_series(s, subject="x", **fields)
    assert not s.saved and not s.set and (pattern.StartTime.time(), pattern.Duration) == (dt.time(9), 30)


def test_the_same_time_again_does_not_touch_changed_occurrences():
    s = Series(Pattern(changed=2))
    update_series(s, subject="x", start="2027-05-03T09:00", end="2027-05-03T09:30", all_day=False)
    assert s.set == {"Subject": "x"} and s.saved
    update_series(s, start="2027-05-03T10:00", reset_changed_occurrences=True)
    assert s.rp.StartTime.time() == dt.time(10)


class Outlook:
    """One sent meeting. Outlook keeps one copy of an event while anything
    refers to it. Send tells those taken off since the last save, and only
    them, but only on a copy that was opened after it; else everyone in it."""

    def __init__(self, *people):
        self.saved, self.props, self.sent, self.answers = list(people), {PROP_FINVITED: True, PROP_LAST_SENT: 0}, [], {}
        self.open, self.fail, self.book = None, None, {}  # book: who a name is found as

    def item(self, id):
        a = self.open and self.open()
        if a is None:
            a = Meeting(self)
            self.open = weakref.ref(a)
        return a


class Meeting:
    MeetingStatus, Subject, Start, RecurrenceState = 1, "x", D(2027, 5, 3, 9, tzinfo=UTC), 0

    def __init__(self, box):
        self.box, self.people, self.props, self.resaved = box, list(box.saved), dict(box.props), False
        self.Attachments = type("None_", (), {"Count": 0})()

    @property
    def Recipients(self):
        people = self.people
        person = lambda p: type("R", (), {"Name": p, "Address": p, "Type": 1, "Resolved": True, "Resolve": lambda _s: True,
                                          "MeetingResponseStatus": self.box.answers.get(p, 0)})()  # noqa: E731

        class Recipients(list):
            Count = property(len)
            Item = lambda _s, i: person(people[i - 1])  # noqa: E731
            Remove = lambda _s, i: people.pop(i - 1)  # noqa: E731
            Add = lambda _s, p: people.append(self.box.book.get(p, p)) or person(p)  # noqa: E731
        return Recipients(map(person, people))

    @property
    def PropertyAccessor(self):
        return type("PA", (), {"GetProperty": lambda _s, n: self.props[n],
                               "SetProperty": lambda _s, n, v: self.props.update({n: v})})()

    def Save(self):
        self.box.saved, self.box.props, self.resaved = list(self.people), dict(self.props), True

    def Send(self):
        off = [p for p in self.box.saved if p not in self.people]
        if off and self.box.fail:
            raise RuntimeError(self.box.fail)
        if off and not self.resaved:
            self.box.sent.append(("cancelled", off))
        else:
            self.box.sent.append(("invited", list(self.people)))
        self.props[PROP_LAST_SENT] += 1
        self.Save()

    def Delete(self):
        self.box.saved = None


def meeting(*people):
    box, b = Outlook(*people), object.__new__(WinBackend)
    b._appointment = box.item
    b._person = lambda r: {"name": r.Name, "email": r.Name}
    b._attendee = lambda r: {"name": r.Name, "email": r.Name, "kind": "person"}
    b._add_attendees = lambda a, people, kind: [a.Recipients.Add(p) for p in people]
    b._event_result = lambda a, note=None, invited=False: {"note": note}
    return box, b


def test_a_removed_attendee_is_told_with_the_next_send():
    box, b = meeting("ben", "chen", "dan")
    out = b.update_event(UpdateEvent(id="1", remove_attendees=["chen", "dan"]))
    assert "tells dan, chen" in out["note"] and box.saved == ["ben"] and box.sent == []
    out = b.send_meeting("1")
    assert box.sent == [("invited", ["ben"]), ("cancelled", ["dan", "chen"])]
    assert out["to"] == ["ben"] and out["told_removed"] == ["dan", "chen"] and box.saved == ["ben"]
    assert "told_removed" not in b.send_meeting("1") and box.sent[-1] == ("invited", ["ben"])  # once


def test_one_removed_and_invited_again_is_not_cancelled():
    box, b = meeting("ben", "chen")
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    b.update_event(UpdateEvent(id="1", add_attendees=["chen"]))
    out = b.send_meeting("1")
    assert box.sent == [("invited", ["ben", "chen"])] and "told_removed" not in out
    assert not box.props[PROP_REMOVED]


def test_one_added_and_removed_between_two_sends_hears_nothing():
    box, b = meeting("ben")
    b.update_event(UpdateEvent(id="1", add_attendees=["chen", "dan"]))
    out = b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    assert "tells" not in out["note"]
    out = b.send_meeting("1")
    assert box.sent == [("invited", ["ben", "dan"])] and "told_removed" not in out
    b.update_event(UpdateEvent(id="1", remove_attendees=["dan"]))  # invited by now, so told
    assert b.send_meeting("1")["told_removed"] == ["dan"]


def test_one_added_then_sent_from_outlooks_window_is_told_when_removed():
    box, b = meeting("ben")
    b.update_event(UpdateEvent(id="1", add_attendees=["chen"]))
    b._afresh("1").Send()  # not through send_meeting
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    assert b.send_meeting("1")["told_removed"] == ["chen"]


def test_a_failed_cancellation_leaves_those_invited_again_in_the_meeting():
    box, b = meeting("ben", "chen", "dan")
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen", "dan"]))
    b.update_event(UpdateEvent(id="1", add_attendees=["chen"]))
    box.fail = "Outlook is offline"
    out = b.send_meeting("1")
    assert out["removed_not_told"] == ["dan"] and box.saved == ["ben", "chen"] and box.props[PROP_REMOVED] == "dan"


def test_no_cancellation_when_outlook_no_longer_finds_the_one_removed():
    box, b = meeting("ben", "chen")
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    box.book["chen"] = "another chen"
    out = b.send_meeting("1")
    assert box.sent == [("invited", ["ben"])] and box.saved == ["ben"]  # and no one gets an update instead
    assert out["removed_not_told"] == ["chen"] and "no longer finds chen" in out["removed_not_told_reason"]


def test_someone_there_already_is_not_taken_for_one_just_added():
    box, b = meeting("ben", "chen")
    del box.props[PROP_LAST_SENT]  # a meeting from another program
    b.update_event(UpdateEvent(id="1", add_attendees=["chen", "dan"]))
    assert "tells" not in b.update_event(UpdateEvent(id="1", remove_attendees=["dan"]))["note"]
    assert "tells chen" in b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))["note"]


def test_when_the_cancellation_fails_they_stay_removed_and_the_answer_says_so():
    box, b = meeting("ben", "chen")
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    box.fail = "Outlook is offline"
    out = b.send_meeting("1")
    assert out["sent"] and out["removed_not_told"] == ["chen"] and "offline" in out["removed_not_told_reason"]
    assert box.saved == ["ben"]
    box.fail = None
    assert b.send_meeting("1")["told_removed"] == ["chen"]  # the next send tells them


def test_cancelling_the_meeting_tells_those_removed_before_too():
    box, b = meeting("ben", "chen")
    b.update_event(UpdateEvent(id="1", remove_attendees=["chen"]))
    out = b.cancel_meeting("1", "")
    assert out["told"] == ["ben"] and out["told_removed"] == ["chen"] and box.sent[0] == ("cancelled", ["chen"])


def test_a_meeting_never_sent_is_cancelled_without_telling_anyone(monkeypatch):
    """Outlook would send a cancellation of a meeting they never heard of."""
    box, b = meeting("ben")
    box.props[PROP_FINVITED] = False
    out = b.cancel_meeting("1", "Sorry")
    assert out["cancelled"] and out["told"] == [] and out["note"].endswith("no one was told. The event is in Deleted Items.")
    assert box.sent == [] and box.saved is None
    box, b = meeting("ben")
    box.props[PROP_FINVITED] = False
    monkeypatch.setattr(Meeting, "RecurrenceState", 3)  # one occurrence
    assert "Only this occurrence is gone: it does not go to Deleted Items" in b.cancel_meeting("1", "")["note"]
    box, b = meeting("ben")
    for unsure in ({}, {PROP_FINVITED: None}, {PROP_FINVITED: 0}, {PROP_FINVITED: False}):  # not known: from another program
        box, b = meeting("ben")
        del box.props[PROP_FINVITED]
        box.props.update(unsure)
        box.answers = {"ben": 3} if unsure.get(PROP_FINVITED) is False else {}  # said to be unsent, but accepted
        out = b.cancel_meeting("1", "")
        assert out["told"] == ["ben"] and "note" not in out and len(box.sent) == 1


@pytest.mark.parametrize("given, refused", [({"start": "2027-05-03T10:00", "end": "2027-05-03T11:00"}, True), ({"end": "2027-05-04T11:00"}, True),
                                            ({"start": "2027-05-03", "end": "2027-05-05"}, False), ({"subject": "x"}, False),
                                            ({"all_day": False, "start": "2027-05-03T10:00", "end": "2027-05-03T11:00"}, False),
                                            ({"all_day": True, "start": "2027-05-03T10:00", "end": "2027-05-03T11:00"}, False)])
def test_an_all_day_event_takes_only_days(given, refused):
    """Outlook keeps an all-day event all-day, from 00:00 to 11:00."""
    done, b = [], object.__new__(WinBackend)
    event = type("A", (), {"RecurrenceState": 0, "MeetingStatus": 0, "AllDayEvent": True, "Recipients": type("R", (), {"Count": 0})(),
                           "Attachments": type("F", (), {"Count": 0})(), "Save": lambda self: done.append("saved")})()
    b._appointment, b._event_result, b._apply_fields = lambda id: event, lambda a, note=None, invited=False: {}, lambda a, p: done.append((p.start, p.end))
    if refused:
        with pytest.raises(OutlookError, match="all-day event: give `start` and `end` as dates.*nothing was changed"):
            b.update_event(UpdateEvent(id="1", **given))
    else:
        b.update_event(UpdateEvent(id="1", **given))
    assert bool(done) != refused
    if given.get("all_day"):
        assert done[0] == (D(2027, 5, 3), D(2027, 5, 4))
    type(event).AllDayEvent = False
    b.update_event(UpdateEvent(id="1", **given))
    assert done[-1] == "saved"


def test_the_last_attendee_of_a_sent_meeting_is_not_removed():
    box, b = meeting("ben")
    with pytest.raises(OutlookError, match="outlook_cancel_meeting"):
        b.update_event(UpdateEvent(id="1", remove_attendees=["ben"]))
    assert box.saved == ["ben"]
    box, b = meeting("ben")
    box.props[PROP_FINVITED] = False  # never sent: no one to tell
    b.update_event(UpdateEvent(id="1", remove_attendees=["ben"]))
    assert box.saved == [] and PROP_REMOVED not in box.props


def test_find_time_asks_from_the_quarter_hour_and_times_may_have_a_zone(monkeypatch):
    from ms_outlook_mcp import backend as be
    from ms_outlook_mcp.backend.worker import Worker
    from ms_outlook_mcp.tools import call

    class Calendars:
        asked: list = []

        def setup_thread(self): pass
        def teardown_thread(self): pass

        def get_free_busy(self, people, start, end, interval):
            self.asked.append((start, end, interval))
            return {"people": [{"who": w, "busy": []} for w in people]}
    be.use(Calendars(), Worker(budget=2, queue_wait=2))
    try:
        call("outlook_find_time", {"people": ["a"], "start": "2027-05-03T10:07:31", "end": "2027-05-03T16:00"})
        assert Calendars.asked[-1] == (D(2027, 5, 3, 10), D(2027, 5, 3, 16), 15)
        call("outlook_get_free_busy", {"people": ["a"], "start": "2027-05-03T10:00Z", "end": "2027-05-03T12:00Z"})
        s, e, _ = Calendars.asked[-1]
        assert s.tzinfo is None and s == D(2027, 5, 3, 10, tzinfo=UTC).astimezone().replace(tzinfo=None) and e - s == dt.timedelta(hours=2)
    finally:
        be.worker().stop()


@pytest.mark.parametrize("given, expected", [
    ({"every": "year", "interval": 2}, {"RecurrenceType": 5, "Interval": 24, "DayOfMonth": 3, "MonthOfYear": 5, "NoEndDate": True}),
    ({"every": "year"}, {"RecurrenceType": 5, "Interval": 12, "DayOfMonth": 3, "MonthOfYear": 5, "NoEndDate": True}),
    ({"every": "week", "days": ["mon", "fri"], "interval": 2, "count": 4}, {"RecurrenceType": 1, "DayOfWeekMask": 34, "Interval": 2, "Occurrences": 4}),
    ({"every": "week", "days": ["mon", "mon"]}, {"RecurrenceType": 1, "DayOfWeekMask": 2, "Interval": 1, "NoEndDate": True}),
    ({"every": "day", "interval": 3}, {"RecurrenceType": 0, "Interval": 3, "NoEndDate": True}),
])
def test_a_series_repeats_as_asked(given, expected):
    from ms_outlook_mcp.tools import Recurrence
    pattern = type("P", (), {})()
    WinBackend._recur(type("A", (), {"GetRecurrencePattern": lambda s: pattern})(), Recurrence(**given), D(2027, 5, 3, 9))
    assert vars(pattern) == expected


@pytest.mark.parametrize("given, words", [
    ({"every": "day", "days": ["mon"]}, "every \"week\" only"),
    ({"every": "month", "days": ["mon"]}, "every \"week\" only"),
    ({"every": "week", "count": 3, "until": "2027-06-01"}, "not both"),
])
def test_repeats_outlook_would_drop_are_refused(given, words):
    from pydantic import ValidationError
    from ms_outlook_mcp.tools import Recurrence
    with pytest.raises(ValidationError, match=words):
        Recurrence(**given)


@pytest.mark.parametrize("kind, interval, expected", [(5, 12, ("year", 1)), (6, 24, ("year", 2)), (5, 18, ("month", 18)), (2, 24, ("month", 24)), (1, 2, ("week", 2))])
def test_how_often_a_series_repeats_is_read_as_written(kind, interval, expected):
    assert WinBackend._how_often(type("P", (), {"RecurrenceType": kind, "Interval": interval})()) == expected
