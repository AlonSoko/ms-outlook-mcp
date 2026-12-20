"""Phase 4 without Outlook: argument checks, the send gate, free/busy blocks."""

from __future__ import annotations

import datetime as dt
import sys

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import busy_blocks, common_free
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import SEND_ENV, call


class Recorder:
    platform = "fake"

    def __init__(self):
        self.calls = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def __getattr__(self, name):
        def record(*args):
            self.calls.append((name, *args))
            return {"ok": True}
        return record


@pytest.fixture
def rec(monkeypatch):
    monkeypatch.delenv(SEND_ENV, raising=False)
    r = Recorder()
    be.use(r, Worker(budget=2, queue_wait=2))
    yield r
    be.worker().stop()


def test_times_must_be_in_order(rec):
    for name, args in [
        ("outlook_list_events", {"start": "2026-12-18", "end": "2026-12-17"}),
        ("outlook_create_event", {"subject": "x", "start": "2026-12-18T10:00", "end": "2026-12-18T10:00"}),
        ("outlook_update_event", {"id": "1", "start": "2026-12-18T11:00", "end": "2026-12-18T10:00"}),
        ("outlook_get_free_busy", {"people": ["a"], "start": "2026-12-18T11:00", "end": "2026-12-18T10:00"}),
    ]:
        with pytest.raises(OutlookError, match="before"):
            call(name, args)
    assert rec.calls == []


def test_ranges_are_capped(rec):
    with pytest.raises(OutlookError, match="a year"):
        call("outlook_list_events", {"start": "2026-01-01", "end": "2027-06-01"})
    with pytest.raises(OutlookError, match="six weeks"):
        call("outlook_get_free_busy", {"people": ["a"], "start": "2026-12-01", "end": "2027-02-01"})


def test_everything_that_sends_needs_the_gate(rec, monkeypatch):
    for name, args in [
        ("outlook_send_meeting", {"id": "1"}),
        ("outlook_cancel_meeting", {"id": "1"}),
        ("outlook_respond_to_meeting", {"id": "1", "response": "accept"}),
    ]:
        with pytest.raises(OutlookError, match="Sending is turned off"):
            call(name, args)
    assert rec.calls == []
    # Answering without telling the organizer sends nothing, so it is allowed.
    call("outlook_respond_to_meeting", {"id": "1", "response": "decline", "send_response": False})
    assert rec.calls == [("respond_to_meeting", "1", "decline", "", False)]
    monkeypatch.setenv(SEND_ENV, "1")
    call("outlook_send_meeting", {"id": "1"})
    assert rec.calls[-1] == ("send_meeting", "1")


def test_creating_a_meeting_does_not_send(rec):
    call("outlook_create_event", {"subject": "x", "start": "2026-12-18T10:00", "end": "2026-12-18T10:30",
                                  "attendees": ["a@example.com"], "rooms": ["Room"],
                                  "recurrence": {"every": "week", "days": ["mon", "wed"], "count": 4}})
    (name, p), = rec.calls
    assert name == "create_event" and p.attendees == ["a@example.com"] and p.recurrence.days == ["mon", "wed"]


def test_bad_values_are_refused(rec):
    from pydantic import ValidationError
    for args in [
        {"id": "1", "response": "maybe"},
        {"id": "1", "response": "accept", "extra": 1},
    ]:
        with pytest.raises(ValidationError):
            call("outlook_respond_to_meeting", args)
    with pytest.raises(ValidationError):
        call("outlook_create_event", {"subject": "x", "start": "2026-12-18T10:00", "end": "2026-12-18T11:00",
                                      "show_as": "away"})
    with pytest.raises(ValidationError):
        call("outlook_get_free_busy", {"people": [], "start": "2026-12-18", "end": "2026-12-19"})


def test_busy_blocks_join_equal_neighbours():
    s = dt.datetime(2026, 12, 18, 9)
    assert busy_blocks("0022100030", s, 30) == [
        {"start": "2026-12-18T10:00", "end": "2026-12-18T11:00", "status": "busy"},
        {"start": "2026-12-18T11:00", "end": "2026-12-18T11:30", "status": "tentative"},
        {"start": "2026-12-18T13:00", "end": "2026-12-18T13:30", "status": "out_of_office"},
    ]
    assert busy_blocks("0000", s, 30) == []


def test_common_free_is_where_everyone_is_free():
    s = dt.datetime(2026, 12, 18, 9)
    assert common_free(["0022", "0000", "1000"], s, 60) == [
        {"start": "2026-12-18T10:00", "end": "2026-12-18T11:00"}]
    assert common_free(["000", "00"], s, 60) == [{"start": "2026-12-18T09:00", "end": "2026-12-18T11:00"}]
    assert common_free([], s, 60) == []


def test_windows_times_go_in_as_wall_clock():
    from ms_outlook_mcp.backend.win import com_time
    utc = dt.timezone.utc
    assert com_time(dt.datetime(2026, 12, 18, 7, 0)) == dt.datetime(2026, 12, 18, 7, 0, tzinfo=utc)
    assert com_time(dt.date(2026, 12, 18)) == dt.datetime(2026, 12, 18, tzinfo=utc)
    aware = dt.datetime(2026, 12, 18, 5, 0, tzinfo=utc)
    assert com_time(aware) == aware.astimezone().replace(tzinfo=utc)


@pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")
def test_mac_refuses_one_occurrence():
    from ms_outlook_mcp.backend.mac import MacBackend
    with pytest.raises(OutlookError, match="only be reached on Windows"):
        MacBackend()._event("31@2026-12-21T10:00")


def test_an_invited_meetings_own_fields_are_allowed_and_the_organizers_refused():
    from ms_outlook_mcp.tools import UpdateEvent, not_organizer, organizer_fields

    local = UpdateEvent(id="1", categories=["Yellow"], reminder_minutes=-1, show_as="free", private=True)
    assert organizer_fields(local) == []
    not_organizer(local)  # nothing to refuse

    mixed = UpdateEvent(id="1", categories=["Yellow"], start="2026-12-22T10:00", location="Room 2")
    assert organizer_fields(mixed) == ["start", "location"]
    with pytest.raises(OutlookError, match="start, location are the organizer's to change; nothing was changed"):
        not_organizer(mixed)
    with pytest.raises(OutlookError, match="add_attendees is the organizer's"):
        not_organizer(UpdateEvent(id="1", add_attendees=["a@example.com"]))


def test_find_people_says_what_it_searched_when_nothing_matches(rec):
    out = call("outlook_find_people", {"query": "nobody"})
    assert out["note"].startswith("No match") and "only whole" not in out["note"]
    rec.platform = "windows"  # the address book's rules are Windows'
    out = call("outlook_find_people", {"query": "nobody"})
    assert "address is matched only whole" in out["note"]
