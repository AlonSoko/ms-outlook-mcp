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


class FakeAttachments:
    def __init__(self, names):
        self.names, self.removed, self.added = list(names), [], []

    @property
    def Count(self):
        return len(self.names)

    def Item(self, i):
        return type("A", (), {"FileName": self.names[i - 1], "DisplayName": self.names[i - 1],
                              "Type": 1, "Size": 10})()

    def Remove(self, i):
        self.removed.append(self.names.pop(i - 1))

    def Add(self, path):
        self.added.append(path)
        import os
        self.names.append(os.path.basename(path))


class FakeAppointment:
    def __init__(self, status, attachments=()):
        self.MeetingStatus, self.saved = status, False
        self.Recipients = type("Recipients", (), {"Count": 0})()
        self.Attachments = FakeAttachments(attachments)

    def Save(self):
        self.saved = True


def win_backend(appt, applied):
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)
    b._appointment = lambda id: appt
    b._check_categories = lambda names: list(names)
    b._apply_fields = lambda a, p: applied.append(p)
    b._event_result = lambda a, note=None, invited=False: {"note": note}
    return b


@pytest.mark.parametrize("status, ok", [(0, True), (1, True), (3, True), (7, True), (5, False)])
def test_windows_update_event_by_meeting_status(status, ok):
    from ms_outlook_mcp.tools import INVITED_NOTE, UpdateEvent
    appt, applied = FakeAppointment(status), []
    b = win_backend(appt, applied)
    p = UpdateEvent(id="1", categories=["Red"])
    if not ok:  # the organizer's own cancelled meeting
        with pytest.raises(OutlookError, match="cancelled"):
            b.update_event(p)
        assert not applied and not appt.saved
        return
    out = b.update_event(p)
    assert applied and appt.saved
    assert (out["note"] == INVITED_NOTE) == (status in (3, 7))


def test_windows_invited_meeting_refuses_the_organizers_fields_before_any_change():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied = FakeAppointment(3), []
    with pytest.raises(OutlookError, match="organizer's"):
        win_backend(appt, applied).update_event(UpdateEvent(id="1", subject="x"))
    assert not applied and not appt.saved



def test_windows_an_attendee_who_isnt_there_is_refused_before_any_change():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied = FakeAppointment(1), []
    with pytest.raises(OutlookError, match="not an attendee; nothing was changed"):
        win_backend(appt, applied).update_event(UpdateEvent(id="1", location="Room 2", remove_attendees=["nobody@example.com"]))
    assert not applied and not appt.saved


class FakeMacCategory:
    def __init__(self, name):
        self.name = type("Name", (), {"get": lambda _self: name})()


def mac_backend(made):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    app = type("App", (), {})()
    app.categories = type("Cats", (), {"get": lambda _self: [FakeMacCategory("Work")]})()
    app.make = lambda **kw: made.append(kw)
    b.app = lambda: app
    b._calendar = lambda cal, owner: (None, None)
    return b


@pytest.mark.parametrize("bad, message", [({"show_as": "working_elsewhere"}, "working_elsewhere"),
                                          ({"categories": ["Nope"]}, "No such categories")])
def test_mac_refuses_before_making_the_event(bad, message):
    from ms_outlook_mcp.tools import CreateEvent
    made = []
    with pytest.raises(OutlookError, match=message):
        mac_backend(made).create_event(CreateEvent(subject="x", start="2026-12-29T10:00", end="2026-12-29T10:30", **bad))
    assert made == []


def test_mac_category_names_match_whatever_their_case():
    from ms_outlook_mcp.tools import CreateEvent
    cats = mac_backend([])._precheck(CreateEvent(subject="x", start="2026-12-29T10:00", end="2026-12-29T10:30", categories=["work"]))
    assert list(cats) == ["work"]


def test_windows_an_attendee_added_and_removed_in_one_call_is_neither():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied, added = FakeAppointment(1), [], []
    b = win_backend(appt, applied)
    b._add_attendees = lambda a, people, kind: added.append(people)
    b.update_event(UpdateEvent(id="1", add_attendees=["x@example.com", "y@example.com"], remove_attendees=["X@example.com"]))
    assert added == [["y@example.com"]] and appt.saved


def test_mac_invited_meeting_is_left_alone_when_a_category_is_refused():
    from ms_outlook_mcp.tools import UpdateEvent
    b = mac_backend([])
    written = []
    ev = type("Ev", (), {})()
    for prop in ("free_busy_status", "has_reminder", "reminder_time", "is_private", "category"):
        setattr(ev, prop, type("P", (), {"set": lambda _self, v, prop=prop: written.append(prop)})())
    b._event = lambda id: ev
    b._invited = lambda e: True
    with pytest.raises(OutlookError, match="No such categories"):
        b.update_event(UpdateEvent(id="42", show_as="free", reminder_minutes=-1, private=True, categories=["Nope"]))
    assert written == []
    with pytest.raises(OutlookError, match="organizer's"):
        b.update_event(UpdateEvent(id="42", show_as="free", start="2026-12-29T10:00"))
    assert written == []


def test_windows_category_names_come_back_in_outlooks_spelling_once_each():
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)
    b._category_names = lambda: ["Work", "Red Category"]
    assert b._check_categories(["work", "RED category", "Work"]) == ["Work", "Red Category"]
    with pytest.raises(OutlookError, match="No such categories: 'nope'"):
        b._check_categories(["work", "nope"])


def test_windows_repeated_adds_and_removes_cancel_out():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, added = FakeAppointment(1), []
    b = win_backend(appt, [])
    b._add_attendees = lambda a, people, kind: added.append(people)
    b.update_event(UpdateEvent(id="1", add_attendees=["x@example.com", "x@example.com", "y@example.com"],
                               remove_attendees=["x@example.com", "X@example.com"]))
    assert added == [["y@example.com"]]


def test_reach_counts_people_rooms_groups_and_outside_addresses():
    from ms_outlook_mcp.backend import reach
    out = reach([
        {"name": "Ben", "email": "ben@example.com", "type": "required", "kind": "person"},
        {"name": "Team", "email": "team@example.com", "type": "required", "kind": "group", "members": 9},
        {"name": "Room 2", "email": "room2@example.com", "type": "room", "kind": "room"},
        {"name": "x@example.org", "email": "x@example.org", "type": "optional", "kind": "outside address"},
    ])
    assert out == {"people": 2, "rooms": 1,
                   "groups": [{"name": "Team", "email": "team@example.com", "members": 9}],
                   "outside_addresses": ["x@example.org"]}
    assert reach([]) == {"people": 0, "rooms": 0}


class FakeEntry:
    def __init__(self, user_type, kind_name="Ben", typ="EX", members=None):
        self.AddressEntryUserType, self.Type, self.Name = user_type, typ, kind_name
        self._members = members

    def GetExchangeDistributionList(self):
        if self._members is None:
            return None
        n = self._members
        return type("DL", (), {"GetExchangeDistributionListMembers": lambda _s: type("M", (), {"Count": n})()})()


class FakeRecipient:
    def __init__(self, entry, resolved=True, typ=1, name="Ben", email="ben@example.com"):
        self.AddressEntry, self.Resolved, self.Type, self.Name, self._email = entry, resolved, typ, name, email

    def Resolve(self):
        return self.Resolved


def win_people():
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)
    b._person = lambda r: {"name": r.Name, "email": r._email}
    b._kind = staticmethod(lambda e: "group" if e.AddressEntryUserType == 1 else "person")
    return b


def test_windows_attendee_kinds():
    b = win_people()
    assert b._attendee(FakeRecipient(FakeEntry(0)))["kind"] == "person"
    assert b._attendee(FakeRecipient(FakeEntry(30, typ="SMTP"), email="x@example.org"))["kind"] == "outside address"
    nobody = b._attendee(FakeRecipient(None, resolved=False, name="Nobody", email=""))
    assert nobody["kind"] == "unresolved" and nobody["email"] is None
    group = b._attendee(FakeRecipient(FakeEntry(1, members=9), name="Team"))
    assert group["kind"] == "group" and group["members"] == 9
    assert "members" not in b._attendee(FakeRecipient(FakeEntry(1, members=9)), members=False)


def test_windows_address_book_only_refuses_before_any_change():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied, added = FakeAppointment(1), [], []
    b = win_backend(appt, applied)
    b._add_attendees = lambda a, people, kind: added.append(people)
    outside = FakeRecipient(FakeEntry(30, typ="SMTP"))
    b.session = lambda: type("S", (), {"CreateRecipient": lambda _s, text: outside})()
    with pytest.raises(OutlookError, match="Not in the address book: 'x@example.org' \\(outside address\\); nothing was changed"):
        b.update_event(UpdateEvent(id="1", location="Room 2", add_attendees=["x@example.org"], address_book_only=True))
    assert not applied and not added and not appt.saved
    # added and removed in one call: nothing to check, nothing refused
    b.update_event(UpdateEvent(id="1", add_attendees=["x@example.org"], remove_attendees=["x@example.org"], address_book_only=True))
    assert added == [] and appt.saved


def test_windows_event_attachments_removed_by_name_or_index_highest_first(tmp_path):
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied = FakeAppointment(0, ["agenda.pdf", "notes.docx", "map.png"]), []
    b = win_backend(appt, applied)
    new = tmp_path / "paper.pdf"
    new.write_text("x")
    out = b.update_event(UpdateEvent(id="1", remove_attachments=[1, "MAP.png", "agenda.pdf"],
                                     add_attachments=[str(new)]))
    assert appt.Attachments.removed == ["map.png", "agenda.pdf"]  # highest index first
    assert appt.Attachments.names == ["notes.docx", "paper.pdf"]
    assert out["removed_attachments"] == ["agenda.pdf", "map.png"] and appt.saved


def test_windows_missing_attachment_refused_before_any_change():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied = FakeAppointment(1, ["agenda.pdf"]), []
    b = win_backend(appt, applied)
    with pytest.raises(OutlookError, match="No attachment 'minutes.pdf', 3; nothing was changed. Its attachments: 1 'agenda.pdf'"):
        b.update_event(UpdateEvent(id="1", location="Room 2", remove_attachments=["minutes.pdf", 3]))
    assert not applied and not appt.saved and appt.Attachments.names == ["agenda.pdf"]


def test_attachments_on_an_invited_meeting_are_the_organizers():
    from ms_outlook_mcp.tools import UpdateEvent
    appt, applied = FakeAppointment(3, ["agenda.pdf"]), []
    b = win_backend(appt, applied)
    with pytest.raises(OutlookError, match="remove_attachments is the organizer's"):
        b.update_event(UpdateEvent(id="1", remove_attachments=[1]))
    assert not applied and not appt.saved


def test_event_attachment_paths_checked_before_outlook(monkeypatch):
    from ms_outlook_mcp.tools import call
    with pytest.raises(OutlookError, match="is not a file on this computer"):
        call("outlook_update_event", {"id": "1", "add_attachments": ["/no/such/file.pdf"]})


def test_windows_hides_the_changed_occurrences_outlook_keeps_on_a_series():
    from ms_outlook_mcp.backend.win import PR_ATTACHMENT_FLAGS, WinBackend

    class Att:
        def __init__(self, name, typ, flags):
            self.FileName = self.DisplayName = name
            self.Type, self.Size = typ, 10
            def get(_s, tag):  # as Outlook does: a property that isn't set raises
                if tag == PR_ATTACHMENT_FLAGS and flags is not None:
                    return flags
                raise RuntimeError("property not found")
            self.PropertyAccessor = type("PA", (), {"GetProperty": get})()

    items = [Att("Untitled.msg", 5, 2), Att("agenda.pdf", 1, None), Att("forwarded.msg", 5, None)]
    ev = type("E", (), {"Attachments": type("C", (), {"Count": 3, "Item": lambda _s, i: items[i - 1]})()})()
    b = object.__new__(WinBackend)
    assert [(x["index"], x["name"]) for x in b._attachments(ev, event=True)] == [(2, "agenda.pdf"), (3, "forwarded.msg")]
    assert len(b._attachments(ev)) == 3  # on mail nothing is left out
    with pytest.raises(OutlookError, match="No attachment 1; nothing was changed. Its attachments: 2 'agenda.pdf', 3 'forwarded.msg'"):
        b._attachment_indexes(ev, [1])


def test_windows_a_file_outlook_refuses_takes_off_the_ones_added():
    from ms_outlook_mcp.backend.win import WinBackend
    appt = FakeAppointment(0, ["agenda.pdf"])
    real_add = appt.Attachments.Add
    appt.Attachments.Add = lambda path: (_ for _ in ()).throw(RuntimeError("too big")) if "big" in path else real_add(path)
    with pytest.raises(OutlookError, match="did not attach '/x/big.iso' \\(too big\\); nothing was changed"):
        WinBackend._add_files(appt, ["/x/a.txt", "/x/big.iso"])
    assert appt.Attachments.names == ["agenda.pdf"]


@pytest.mark.parametrize("given, kept", [(["2", "notes.txt", 3], [2, "notes.txt", 3]), ([" 1 "], [1])])
def test_remove_attachments_numbers_sent_as_text(given, kept):
    from ms_outlook_mcp.tools import UpdateEvent
    assert UpdateEvent(id="1", remove_attachments=given).remove_attachments == kept


def test_remove_attachments_refuses_true():
    from pydantic import ValidationError
    from ms_outlook_mcp.tools import UpdateEvent
    with pytest.raises(ValidationError, match="not true/false"):
        UpdateEvent(id="1", remove_attachments=[True])


def test_search_events_needs_something_to_look_for():
    from ms_outlook_mcp.tools import call
    with pytest.raises(OutlookError, match="Give text, subject, location or category"):
        call("outlook_search_events", {"since": "2026-01-01", "until": "2026-02-01"})
    with pytest.raises(OutlookError, match="at most five years"):
        call("outlook_search_events", {"text": "x", "since": "2020-01-01", "until": "2026-02-01"})
    with pytest.raises(OutlookError, match="`since` must be before `until`"):
        call("outlook_search_events", {"text": "x", "since": "2026-02-01", "until": "2026-01-01"})


class FakeFolder:
    def __init__(self, name, kind=0, children=(), entry=None):
        self.Name, self.DefaultItemType, self.EntryID = name, kind, entry or name
        self.Folders = list(children)


def test_windows_calendars_found_at_the_top_and_inside_calendars_not_in_deleted_items():
    from ms_outlook_mcp.backend import win
    birthdays = FakeFolder("Birthdays", 1)
    cal = FakeFolder("Calendar", 1, [birthdays])
    gone = FakeFolder("Deleted Items", 0, [FakeFolder("Old", 1)])
    inbox = FakeFolder("Inbox", 0, [FakeFolder("Hidden calendar", 1)])
    team = FakeFolder("Team", 1)
    root = FakeFolder("root", 0, [inbox, cal, team, gone])

    class Store:
        def GetRootFolder(self):
            return root

        def GetDefaultFolder(self, n):
            return {9: cal, 3: gone}[n]

    b = object.__new__(win.WinBackend)
    b._stores = lambda: [Store()]
    b._deleted_items = lambda s: gone
    found = [(f.Name, d) for f, d in b._calendars()]
    assert found == [("Calendar", True), ("Birthdays", False), ("Team", False)]


class FakeEvent:
    def __init__(self, entry, subject, start, end, recurring=False):
        self.EntryID, self.Subject, self.IsRecurring = entry, subject, recurring
        self.Start, self.End = start, end


class FakeItems:
    """Items as Outlook gives them: stored order, or each occurrence in start
    order after IncludeRecurrences and Sort."""
    def __init__(self, stored, occurrences, log):
        self.stored, self.occurrences, self.log = stored, occurrences, log
        self.IncludeRecurrences = False

    def Sort(self, key):
        self.log.append(("sort", key, self.IncludeRecurrences))

    def Restrict(self, flt):
        self.log.append(("restrict", flt, self.IncludeRecurrences))
        rows = self.occurrences if self.IncludeRecurrences else self.stored
        it = iter(rows)
        return type("R", (), {"GetFirst": lambda _s: next(it, None), "GetNext": lambda _s: next(it, None)})()


def test_windows_search_events_finds_the_earliest_and_every_occurrence_of_a_matched_series():
    import datetime as dt
    from ms_outlook_mcp.backend import win
    from ms_outlook_mcp.tools import SearchEvents
    D = dt.datetime
    late = FakeEvent("A", "Zephyr late", D(2027, 5, 1, 9), D(2027, 5, 1, 10))   # stored first
    early = FakeEvent("B", "Zephyr early", D(2027, 1, 5, 9), D(2027, 1, 5, 10))
    outside = FakeEvent("C", "Zephyr old", D(2020, 1, 5, 9), D(2020, 1, 5, 10))
    master = FakeEvent("S", "Zephyr standup", D(2026, 1, 1, 9), D(2026, 1, 1, 9, 15), True)
    occ = [FakeEvent("S", "Zephyr standup", D(2027, 1, 1, 9), D(2027, 1, 1, 9, 15), True),
           FakeEvent("X", "Other series", D(2027, 1, 2, 9), D(2027, 1, 2, 10), True),
           FakeEvent("S", "Renamed one", D(2027, 1, 3, 9), D(2027, 1, 3, 9, 15), True),
           FakeEvent("S", "Zephyr standup", D(2027, 1, 4, 9), D(2027, 1, 4, 9, 15), True)]
    log = []
    folder = type("F", (), {})()
    b = object.__new__(win.WinBackend)
    b._calendar = lambda c, o: folder
    type(folder).Items = property(lambda _s: FakeItems([late, early, outside, master], occ, log))
    b._event_row = lambda a: {"id": a.EntryID, "subject": a.Subject, "start": a.Start.isoformat(), "categories": []}
    orig = win.path_of
    win.path_of = lambda f: "me/Calendar"
    try:
        p = SearchEvents(text="zephyr", calendar="me/Calendar", limit=4)
        out = b.search_events(p, D(2026, 12, 1), D(2027, 12, 1))
    finally:
        win.path_of = orig
    assert [e["subject"] for e in out["events"]] == ["Zephyr standup", "Renamed one", "Zephyr standup", "Zephyr early"]
    assert out["more"] is True  # "Zephyr late" is the fifth
    assert ("sort", "[Start]", True) in log  # occurrences in order, expanded before sorting


@pytest.mark.parametrize("send", [None, False, True])
def test_windows_deleting_an_invited_meeting_asks_whether_to_tell_the_organizer(send, monkeypatch):
    from ms_outlook_mcp.backend import REMOVED_QUIETLY
    from ms_outlook_mcp.backend.win import WinBackend
    monkeypatch.setenv("OUTLOOK_MCP_ALLOW_SEND", "1")
    appt, calls = FakeAppointment(3), []
    appt.Subject, appt.ResponseStatus, appt.EntryID = "Planning", 3, "E1"
    b = object.__new__(WinBackend)
    b._appointment = lambda id: appt
    b._item = lambda id: appt
    appt.Parent = "Deleted Items"
    b._in_deleted = lambda f: f == "Deleted Items"
    b.respond_to_meeting = lambda id, r, c, s: calls.append((r, s)) or {
        "subject": "Planning", "start": "2027-01-05T09:00:00", "organizer_told": s}
    if send is None:
        with pytest.raises(OutlookError, match="send_response false removes it quietly"):
            b.delete_event("1", send)
        assert calls == []
        return
    out = b.delete_event("1", send)
    assert calls == [("decline", send)] and out["deleted"] is True and out["organizer_told"] is send
    assert (out.get("note") == REMOVED_QUIETLY) is (not send)


def test_windows_an_invited_meeting_still_on_the_calendar_is_not_reported_deleted(monkeypatch):
    from ms_outlook_mcp.backend.win import WinBackend
    appt = FakeAppointment(3)
    appt.Subject, appt.ResponseStatus, appt.EntryID, appt.Parent = "Planning", 3, "E1", "Calendar"
    b = object.__new__(WinBackend)
    b._appointment = b._item = lambda id: appt
    b._in_deleted = lambda f: f == "Deleted Items"
    b.respond_to_meeting = lambda id, r, c, s: {"subject": "Planning", "start": "x", "organizer_told": False}
    out = b.delete_event("1", False)
    assert out["deleted"] is False and "kept it on the calendar; nothing was sent" in out["note"]


def test_windows_a_meeting_already_declined_is_deleted_without_a_second_answer():
    from ms_outlook_mcp.backend.win import WinBackend
    appt = FakeAppointment(3)
    appt.Subject, appt.ResponseStatus, appt.RecurrenceState = "Planning", 4, 0
    deleted = []
    appt.Delete = lambda: deleted.append(True)
    b = object.__new__(WinBackend)
    b._appointment = lambda id: appt
    b.respond_to_meeting = lambda *a: pytest.fail("declined again")
    out = b.delete_event("1", True)
    assert deleted and out["deleted"] and out["where"] == "Deleted Items"


def test_deleting_and_telling_needs_sending_allowed(monkeypatch):
    from ms_outlook_mcp.backend.win import WinBackend
    monkeypatch.delenv("OUTLOOK_MCP_ALLOW_SEND", raising=False)
    appt = FakeAppointment(3)
    appt.ResponseStatus, appt.EntryID = 3, "E1"
    b = object.__new__(WinBackend)
    b._appointment = lambda id: appt
    b.respond_to_meeting = lambda *a: pytest.fail("answered although sending is off")
    with pytest.raises(OutlookError, match="Sending is turned off"):
        b.delete_event("1", True)


@pytest.mark.parametrize("still_there", [False, True])
def test_mac_deleting_an_invited_meeting_declines_it_and_checks_it_left(still_there):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend

    class Ev:
        def __init__(self):
            self.subject = type("P", (), {"get": staticmethod(lambda: "Planning" if still_there else (_ for _ in ()).throw(RuntimeError("gone")))})()

    b = object.__new__(MacBackend)
    b._event = lambda id: Ev()
    b._invited = lambda ev: True
    b.respond_to_meeting = lambda id, r, c, s: {"subject": "Planning", "start": "x", "organizer_told": s}
    with pytest.raises(OutlookError, match="send_response false removes it quietly"):
        b.delete_event("7")
    out = b.delete_event("7", False)
    assert out["deleted"] is (not still_there) and out["organizer_told"] is False
