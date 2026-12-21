"""Events in Deleted Items: listing them, putting one back, deleting one for good."""

from __future__ import annotations

import datetime as dt

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call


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
    monkeypatch.setenv("OUTLOOK_MCP_ALLOW_PERMANENT_DELETE", "1")
    r = Recorder()
    be.use(r, Worker(budget=2, queue_wait=2))
    yield r
    be.worker().stop()


def test_the_tools_pass_their_arguments_on(rec):
    call("outlook_delete_event", {"id": "1"})
    call("outlook_delete_event", {"id": "2", "permanent": True})
    call("outlook_restore_event", {"id": "3"})
    call("outlook_restore_event", {"id": "4", "calendar": "Calendar/Team"})
    call("outlook_list_deleted_events", {"subject": "plan", "since": "2027-01-01T00:00", "limit": 5})
    assert rec.calls == [
        ("delete_event", "1", None, False),
        ("delete_event", "2", None, True),
        ("restore_event", "3", None),
        ("restore_event", "4", "Calendar/Team"),
        ("list_deleted_events", "plan", dt.datetime(2027, 1, 1), None, 5),
    ]


def test_deleting_for_good_needs_the_setting(rec, monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_ALLOW_PERMANENT_DELETE")
    with pytest.raises(OutlookError, match="Deleting for good is turned off.*OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1"):
        call("outlook_delete_event", {"id": "2", "permanent": True})
    assert rec.calls == []
    call("outlook_delete_event", {"id": "1"})  # a plain delete doesn't need it
    assert rec.calls == [("delete_event", "1", None, False)]


def test_listing_needs_its_times_in_order(rec):
    with pytest.raises(OutlookError, match="before"):
        call("outlook_list_deleted_events", {"since": "2027-02-01", "until": "2027-01-01"})
    assert rec.calls == []


class Item:
    def __init__(self, cls="IPM.Appointment", parent="Deleted Items", subject="Plan"):
        self.MessageClass, self.Parent, self.Subject = cls, parent, subject
        self.Start = dt.datetime(2027, 1, 5, 9, 0)
        self.deleted = False
        self.moved_to = None

    def Delete(self):
        self.deleted = True

    def Move(self, dest):
        self.moved_to = dest
        return type("Moved", (), {"EntryID": "NEW"})()


def win(item):
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)
    b._item = lambda id: item
    b._in_deleted = lambda f: f == "Deleted Items"
    return b


@pytest.mark.parametrize("item, why", [
    (Item(parent="Calendar"), "not in Deleted Items"),
    (Item(cls="IPM.Note"), "not an event"),
])
def test_windows_deletes_for_good_only_an_event_already_in_deleted_items(item, why):
    with pytest.raises(OutlookError, match=why):
        win(item).delete_event("1", None, True)
    assert not item.deleted


def test_windows_deletes_for_good_an_event_in_deleted_items():
    item = Item()
    out = win(item).delete_event("1", None, True)
    assert item.deleted and out["where"] == "removed from Deleted Items"
    assert "Recoverable Items" in out["note"]


def test_windows_an_unknown_id_points_to_the_list():
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)

    def missing(id):
        raise OutlookError("No message with id")
    b._item = missing
    with pytest.raises(OutlookError, match="outlook_list_deleted_events"):
        b.restore_event("1", None)


def test_windows_restores_to_its_mailbox_calendar_or_the_one_named(monkeypatch):
    from ms_outlook_mcp.backend import win as winmod
    monkeypatch.setattr(winmod, "path_of", lambda f: f"path:{f}")
    store = type("Store", (), {"GetDefaultFolder": staticmethod(lambda n: f"default{n}")})()
    folder = type("Folder", (), {"Store": store, "__eq__": lambda s, o: o == "Deleted Items"})()
    item = Item(parent=folder)
    b = win(item)
    b._in_deleted = lambda f: True
    out = b.restore_event("1", None)
    assert item.moved_to == "default9" and out["id"] == "NEW" and out["calendar"] == "path:default9"
    b._calendar = lambda cal, owner: f"cal:{cal}"
    out = b.restore_event("1", "Team")
    assert item.moved_to == "cal:Team" and out["calendar"] == "path:cal:Team"


def test_windows_restoring_an_event_still_in_a_calendar_is_refused():
    item = Item(parent="Calendar")
    with pytest.raises(OutlookError, match="not in Deleted Items"):
        win(item).restore_event("1", None)
    assert item.moved_to is None


def test_windows_lists_every_mailbox_s_deleted_events_in_order(monkeypatch):
    from ms_outlook_mcp.backend import win as winmod
    from ms_outlook_mcp.backend.win import WinBackend
    monkeypatch.setattr(winmod, "path_of", lambda f: f"{f}/Deleted Items")
    b = object.__new__(WinBackend)
    b._stores = lambda: ["ana", "broken", "shared"]
    b._deleted_items = lambda s: s
    bins = {
        "ana": [("2027-01-05T09:00:00", "Planning"), ("2027-03-01T09:00:00", "Review"), ("2027-01-06T09:00:00", "bad plan")],
        "shared": [("2027-01-02T09:00:00", "Team plan"), ("2026-12-01T09:00:00", "Old plan")],
    }

    class Ev:
        def __init__(self, bin_, start, subj):
            self.EntryID, self.Parent, self.subj, self.start = subj, bin_, subj, start

    def rows(bin_, subject=None, contains=False, skipped=None):
        assert contains
        if bin_ == "broken":
            raise RuntimeError("not reachable")
        for start, subj in bins[bin_]:
            yield start, subj, Ev(bin_, start, subj)

    def row(a):
        if a.subj == "bad plan":
            raise RuntimeError("can't read")
        return {"subject": a.subj, "start": a.start}
    b._deleted_rows, b._event_row = rows, row
    out = b.list_deleted_events("plan", dt.datetime(2027, 1, 1), None, 50)
    assert [e["subject"] for e in out["events"]] == ["Team plan", "Planning"]
    assert out["events"][0]["folder"] == "shared/Deleted Items" and out["more"] is False
    assert out["skipped"] == 1 and out["unreachable"] == ["broken/Deleted Items"]
    out = b.list_deleted_events(None, None, dt.datetime(2027, 2, 1), 2)
    assert [e["subject"] for e in out["events"]] == ["Old plan", "Team plan"] and out["more"] is True


@pytest.mark.parametrize("there, expected", [
    (["OLD", "NEW"], "NEW"),             # the one that wasn't there before
    (["OLD"], None),                      # not there (yet): no id, after a few tries
    (["OLD", "NEW", "NEW2"], None),       # two new ones: can't tell which
])
def test_windows_a_deleted_event_s_new_id_is_given_when_it_can_be_told_apart(there, expected, monkeypatch):
    from ms_outlook_mcp.backend import win as winmod
    monkeypatch.setattr(winmod.time, "sleep", lambda s: None)
    store = type("Store", (), {})()
    appt = Item(parent=type("Folder", (), {"Store": store})())
    appt.MeetingStatus, appt.RecurrenceState = 0, 0
    b = win(appt)
    b._appointment = lambda id: appt
    b._deleted_items = lambda s: "bin"
    asked = []

    def rows(bin_, subject=None, contains=False, skipped=None):
        asked.append((bin_, subject))
        now = ["OLD"] if not appt.deleted else there
        other = type("X", (), {"EntryID": "ELSEWHEN"})()  # same subject, another time
        return iter([("2027-01-05T09:00:00", {}, type("X", (), {"EntryID": i})()) for i in now]
                    + [("2027-02-01T09:00:00", {}, other)])
    b._deleted_rows = rows
    out = b.delete_event("1")
    assert appt.deleted and out["where"] == "Deleted Items"
    assert out.get("id") == expected
    assert ("couldn't be told apart" in out.get("note", "")) is (expected is None)
    assert asked[0] == ("bin", "Plan")


def test_mac_says_deleted_events_are_out_of_its_reach():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    b._event = lambda id: pytest.fail("looked the event up")
    for f in (lambda: b.list_deleted_events(None, None, None, 5), lambda: b.restore_event("7", None),
              lambda: b.delete_event("7", None, True)):
        with pytest.raises(OutlookError, match="Deleted Items to restore one or delete it for good"):
            f()


def test_windows_narrows_the_search_in_outlook_and_skips_an_unreadable_item():
    from ms_outlook_mcp.backend.win import APPOINTMENTS, WinBackend
    asked = []

    class Bad:
        @property
        def Start(self):
            raise RuntimeError("can't read")

    good = type("Good", (), {"Start": dt.datetime(2027, 1, 5, 9), "Subject": "Plan"})()
    bin_ = type("Bin", (), {"Items": type("Items", (), {"Restrict": staticmethod(lambda f: asked.append(f) or [Bad(), good])})()})()
    b = object.__new__(WinBackend)
    skipped = []
    assert [r[:2] for r in b._deleted_rows(bin_, "Bob's plan", True, skipped)] == [("2027-01-05T09:00:00", "Plan")]
    assert skipped == [1]
    list(b._deleted_rows(bin_, "Bob's plan"))
    list(b._deleted_rows(bin_, "50% off", True))
    assert asked == [APPOINTMENTS + " AND \"urn:schemas:httpmail:subject\" LIKE '%Bob''s plan%'",
                     APPOINTMENTS + " AND \"urn:schemas:httpmail:subject\" = 'Bob''s plan'",
                     APPOINTMENTS]  # a % can't go in LIKE: filtered afterwards instead
