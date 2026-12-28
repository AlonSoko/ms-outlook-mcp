"""What an answer says and what it leaves out, which tools are listed where, the
rooms with their seats, and an online meeting's join link."""

import asyncio
import datetime as dt
import json
import re
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp import server, tools
from ms_outlook_mcp.backend import join_link, lean
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.extract import Picture
from ms_outlook_mcp.tools import TOOLS, call

MESSAGE = {"id": "1", "folder": "Ana/Inbox", "subject": "Plan", "from": "Ben", "received": "2026-12-27T09:00:00", "unread": False,
           "categories": [], "importance": "normal", "has_attachments": False, "kind": "IPM.Note"}
TOLD = {"id": "1", "subject": "Plan", "from": "Ben", "received": "2026-12-27T09:00:00"}
EVENT = {"id": "1", "subject": "Lunch", "start": "2026-12-27T12:00:00", "end": "2026-12-27T13:00:00", "all_day": False, "location": None,
         "meeting": False, "organizer": None, "my_response": None, "show_as": "free", "recurring": False, "cancelled": False, "categories": []}


class Fake:
    platform = "fake"

    def setup_thread(self):
        pass

    teardown_thread = setup_thread


@pytest.fixture
def fake():
    b = Fake()
    be.use(b, Worker(budget=5, queue_wait=5))
    yield b
    be.worker().stop()


def run(name, args, mode="catalog"):
    """The blocks a client gets."""
    r = asyncio.run(server.build(mode).call_tool(name, args))
    return r[0] if isinstance(r, tuple) else getattr(r, "content", r)


# -- short lists --------------------------------------------------------------
def test_a_row_tells_only_what_there_is_to_tell():
    assert lean(MESSAGE) == {**TOLD, "folder": "Ana/Inbox"}
    loud = {**MESSAGE, "unread": True, "categories": ["Red"], "importance": "low", "has_attachments": True, "kind": "IPM.Schedule.Meeting.Request"}
    assert lean(loud) == loud
    once = {"id": "5@2026-12-27T09:00", "series_id": "5", "recurring": True}
    assert lean(once) == {"id": "5@2026-12-27T09:00", "recurring": True} and lean({**once, "id": "6"}) == {**once, "id": "6"}  # moved, on the Mac
    assert lean({"unread": 0, "path": "Ana/Tasks", "type": "tasks"}) == {"unread": 0, "path": "Ana/Tasks", "type": "tasks"}  # a count, not a "no"


@pytest.mark.parametrize("tool, args, method, rows, row, told", [
    ("list_messages", {}, "list_messages", "messages", MESSAGE, {**TOLD, "folder": "Ana/Inbox"}),
    ("search_messages", {"text": "x"}, "search_messages", "messages", MESSAGE, TOLD),
    ("list_unanswered", {}, "unanswered", "messages", {**MESSAGE, "waiting_days": 0}, {**TOLD, "waiting_days": 0}),
    ("list_events", {"start": "2026-12-27", "end": "2026-12-28"}, "list_events", "events", EVENT,
     {"id": "1", "subject": "Lunch", "start": "2026-12-27T12:00:00", "end": "2026-12-27T13:00:00", "show_as": "free"}),
    ("search_events", {"text": "x"}, "search_events", "events", {"id": "1", "all_day": False, "calendar": "Ana/Calendar"}, {"id": "1"}),
    ("list_deleted_events", {}, "list_deleted_events", "events", {"id": "1", "all_day": False, "folder": "Ana/Deleted Items"}, {"id": "1"}),
    ("list_tasks", {}, "list_tasks", "tasks", {"id": "1", "completed": False, "priority": "normal", "status": "not_started"}, {"id": "1", "status": "not_started"}),
    ("list_folders", {}, "list_folders", "folders", {"path": "Ana/Inbox", "type": "mail", "default": "Inbox"}, {"path": "Ana/Inbox", "default": "Inbox"}),
    ("list_calendars", {}, "list_calendars", "calendars", {"path": "Ana/Team", "default": False}, {"path": "Ana/Team"}),
    ("get_selection", {}, "selection", "selected", {"kind": "message", "id": "1", "unread": False}, {"kind": "message", "id": "1"}),
])
def test_lists_are_short(fake, tool, args, method, rows, row, told):
    setattr(fake, method, lambda *a, **k: {"count": 0, "more": False, rows: [dict(row), {**row, "id": "2"}]})
    out = call("outlook_" + tool, args)
    assert out[rows] == [told, {**told, "id": "2"}]
    assert out["count"] == 0 and out["more"] is False  # above the rows everything is told
    for key in {"folder", "calendar"} & set(row) - set(told):
        assert out[key] == row[key]  # the same for all, so once above them


def test_a_place_is_told_on_each_row_when_they_differ(fake):
    fake.search_messages = lambda *a: {"messages": [dict(MESSAGE), {**MESSAGE, "id": "2", "folder": "Ana/Old"}]}
    out = call("outlook_search_messages", {"text": "x"})
    assert [m["folder"] for m in out["messages"]] == ["Ana/Inbox", "Ana/Old"] and "folder" not in out
    fake.search_messages = lambda *a: {"messages": []}
    assert call("outlook_search_messages", {"text": "x"}) == {"messages": []}


def test_what_is_open_is_told_as_shortly(fake):
    fake.selection = lambda limit: {"open": dict(EVENT), "writing": {"kind": "message", "id": None, "draft": True, "note": "Not saved yet."}}
    assert call("outlook_get_selection", {}) == {
        "open": {k: EVENT[k] for k in ("id", "subject", "start", "end", "show_as")}, "writing": {"kind": "message", "draft": True, "note": "Not saved yet."}}


def test_a_thread_is_short_and_says_when_a_text_was_cut(fake):
    fake.conversation = lambda *a: {"topic": "Plan", "items": [{"id": "1"}, {"id": "2", "draft": True}]}
    fake.get_message = lambda id, *a: {"id": id, "folder": "Ana/Inbox", "subject": "Plan", "from": {"name": "Ben"}, "to": [], "cc": [], "sent": None,
                                       "received": f"2026-12-2{id}", "unread": False, "attachments": [], "body": "Hello" * int(id)}
    out = call("outlook_get_conversation", {"id": "1", "max_body_chars": 5})
    assert out == {"topic": "Plan", "count": 2, "folder": "Ana/Inbox", "messages": [
        {"id": "1", "subject": "Plan", "from": {"name": "Ben"}, "received": "2026-12-21", "body": "Hello"},
        {"id": "2", "subject": "Plan", "from": {"name": "Ben"}, "received": "2026-12-22", "draft": True, "body": "Hello", "body_length": 10, "truncated": True}]}


@pytest.mark.parametrize("mode", ["catalog", "full"])
def test_an_answer_is_json_without_line_breaks(fake, mode):
    fake.list_folders = lambda *a: {"folders": [{"path": "דנה/Inbox", "seen": dt.date(2026, 12, 27)}], "more": False}
    got = run("outlook_run", {"tool": "outlook_list_folders"}) if mode == "catalog" else run("outlook_list_folders", {"params": {}}, mode)
    assert [b.text for b in got] == ['{"folders":[{"path":"דנה/Inbox","seen":"2026-12-27"}],"more":false}']


def test_steps_and_the_tools_themselves_are_told_so_too(fake):
    fake.list_folders = lambda *a: {"folders": []}
    [steps] = run("outlook_run_steps", {"steps": [{"tool": "outlook_list_folders"}]})
    assert steps.text == '{"steps":[{"step":0,"tool":"outlook_list_folders","result":{"folders":[]}}]}'
    [about] = run("outlook_describe", {"names": ["outlook_list_rooms"]})
    assert "\n" not in about.text and json.loads(about.text)[0]["name"] == "outlook_list_rooms"


def test_a_picture_still_comes_as_a_picture(fake, monkeypatch):
    monkeypatch.setitem(TOOLS, "outlook_get_signature", tools.Tool("outlook_get_signature", "", tools.NoParams, lambda p: Picture(b"\x89PNG", "png", {"name": "a.png"})))
    said, picture = run("outlook_run", {"tool": "outlook_get_signature"})
    assert said.text == '{"name":"a.png"}' and picture.type == "image"


# -- which tools are listed ---------------------------------------------------
def test_each_tool_is_listed_in_one_line():
    listed = server.describe()
    for one in listed:
        assert set(one) == {"name", "read_only", "description"}
        assert re.search(r"[.?!][\")]*$", one["description"]) and 10 < len(one["description"]) <= 400, one
        assert " ".join(TOOLS[one["name"]].description.split()).startswith(one["description"])
    lines = {one["name"]: one["description"] for one in listed}
    assert lines["outlook_send_draft"].startswith("Send a draft.") and len(lines["outlook_delete_event"]) < 130
    assert "outlook_search_events" not in lines["outlook_list_calendars"]  # a sentence may start with a tool's name
    assert len(server.compact(listed)) < 13000


@pytest.mark.parametrize("platform, count, gone, there", [
    ("darwin", 59, "outlook_list_rules", "outlook_set_auto_reply"), ("win32", 67, "outlook_set_auto_reply", "outlook_list_rules"),
    ("linux", 69, None, "outlook_list_rules")])
def test_what_outlook_cannot_do_here_is_not_listed(monkeypatch, platform, count, gone, there):
    monkeypatch.setattr(sys, "platform", platform)
    for names in ({t["name"] for t in server.describe()}, {t.name for t in asyncio.run(server.build("full").list_tools())}):
        assert len(names) == count and gone not in names and there in names
    said = server.instructions("full")
    assert ("Not possible on" in said) == (gone is not None)
    if gone:
        about = server.describe([gone, there])
        assert "only says why" in about[0]["note"] and "note" not in about[1] and about[0]["arguments"] is not None
        with pytest.raises(OutlookError) as e:
            server.describe(["nope"])
        assert there in str(e.value) and gone not in str(e.value)
        with pytest.raises(OutlookError) as e:
            call("nope", {})
        assert there in str(e.value) and gone not in str(e.value)


@pytest.mark.parametrize("mode", ["catalog", "full"])
def test_a_tool_that_is_not_listed_still_says_why(fake, monkeypatch, mode):
    monkeypatch.setattr(sys, "platform", "darwin")
    def refuse(seats):
        raise OutlookError(f"Not on the Mac, {seats}.")
    fake.list_rooms = refuse
    for given in ({"params": {"seats": 4}}, {"seats": 4}):
        with pytest.raises(Exception, match="Not on the Mac, 4"):
            run("outlook_list_rooms", given, mode)
    with pytest.raises(Exception, match="Unknown tool|nope"):
        run("outlook_nope", {}, mode)


@pytest.mark.parametrize("mode", ["catalog", "full"])
def test_an_answer_is_sent_once(mode):
    """On Python 3.10 MCP's server takes `-> Any` for a shape of its own, and sends each answer as structured content too."""
    listed = [t.model_dump(by_alias=True) for t in asyncio.run(server.build(mode).list_tools())]
    assert listed and all(not t.get("outputSchema") for t in listed)


def test_the_instructions_name_what_is_not_listed(monkeypatch):
    monkeypatch.setattr(sys, "platform", "darwin")
    assert "mail rules" in server.instructions("full") and "Three tools" not in server.instructions("full")
    monkeypatch.setattr(sys, "platform", "win32")
    assert "out-of-office replies" in server.instructions("catalog") and server.instructions("catalog").startswith("Three tools")
    options = getattr(server.build("catalog"), "instructions", None)
    assert options == server.instructions("catalog")


# -- rooms --------------------------------------------------------------------
def room(name, seats=None, where=None, smtp=True, broken=False):
    def get(props):
        if broken:
            raise OSError("out of reach")
        known = {"39FE001F": f"{name.lower()}@x.com" if smtp else None, "08070003": seats, "3A19001F": where}
        return tuple(-2147221233 if known[p[-8:]] is None else known[p[-8:]] for p in props)
    return NS(Name=name, Type="SMTP", Address=f"{name.lower()}@fallback.com", PropertyAccessor=NS(GetProperties=get), AddressEntryUserType=0)


def windows(*rooms):
    b = WinBackend.__new__(WinBackend)
    b.session = lambda: NS(AddressLists=[NS(Name="Global Address List"), NS(Name="All Rooms", AddressEntries=rooms)])
    return b


def test_rooms_tell_their_seats_and_place():
    b = windows(room("Aurora", 8, "Floor 2"), room("Old", smtp=False), room("Zero", 0), room("Gone", broken=True))
    assert b.list_rooms() == {"rooms": [{"name": "Aurora", "email": "aurora@x.com", "seats": 8, "location": "Floor 2"}, {"name": "Old", "email": "old@fallback.com"},
                                        {"name": "Zero", "email": "zero@x.com"}, {"name": "Gone", "email": "gone@fallback.com"}]}


def test_a_room_for_so_many():
    b = windows(room("Hall", 90), room("Old"), room("Nook", 2), room("Aurora", 8), room("Borealis", 4))
    out = b.list_rooms(4)
    assert [r["name"] for r in out["rooms"]] == ["Borealis", "Aurora", "Hall"] and [r["name"] for r in out["seats_not_known"]] == ["Old"] and "note" not in out
    assert b.list_rooms(91) == {"rooms": [], "seats_not_known": [{"name": "Old", "email": "old@x.com"}],
                                "note": "The largest room whose size is known is Hall, with 90 seats."}
    assert windows(room("Old")).list_rooms(4) == {"rooms": [], "seats_not_known": [{"name": "Old", "email": "old@x.com"}]}
    assert windows(room("Nook", 2)).list_rooms(2) == {"rooms": [{"name": "Nook", "email": "nook@x.com", "seats": 2}]}


def test_the_seats_asked_for_reach_outlook(fake):
    fake.list_rooms = lambda seats: {"asked": seats}
    assert call("outlook_list_rooms", {"seats": 4}) == {"asked": 4} and call("outlook_list_rooms", {}) == {"asked": None}
    with pytest.raises(Exception, match="seats"):
        call("outlook_list_rooms", {"seats": 0})


def test_a_room_found_by_name_tells_its_seats(monkeypatch):
    b = windows()
    monkeypatch.setattr(b, "_kind", lambda e: "room")
    one = room("Aurora", 8)
    one.GetExchangeUser = lambda: NS(JobTitle="", Department="", OfficeLocation="Floor 2", BusinessTelephoneNumber="")
    assert b._entry_summary(one) == {"name": "Aurora", "email": "aurora@fallback.com", "kind": "room", "seats": 8, "office": "Floor 2"}


# -- the join link ------------------------------------------------------------
TEAMS = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%22Tid%22%3a%221%22%7d"


@pytest.mark.parametrize("text, link", [
    (f"Join the meeting now <{TEAMS}> \r\nMeeting ID: 123", TEAMS),
    ("https://teams.microsoft.com/meet/123456?p=AbC.", "https://teams.microsoft.com/meet/123456?p=AbC"),
    ("(https://teams.live.com/meet/93?p=x)", "https://teams.live.com/meet/93?p=x"),
    ("https://gov.teams.microsoft.us/l/meetup-join/19", "https://gov.teams.microsoft.us/l/meetup-join/19"),
    ("Zoom: https://us02web.zoom.us/j/123?pwd=a.1, or call", "https://us02web.zoom.us/j/123?pwd=a.1"),
    ("https://zoom.us/my/dana", "https://zoom.us/my/dana"),
    ("https://meet.google.com/abc-defg-hij", "https://meet.google.com/abc-defg-hij"),
    ("https://acme.webex.com/acme/j.php?MTID=m1", "https://acme.webex.com/acme/j.php?MTID=m1"),
    ("https://acme.webex.com/meet/dana", "https://acme.webex.com/meet/dana"),
    ("https://meet.goto.com/123456789", "https://meet.goto.com/123456789"),
    ("https://global.gotomeeting.com/join/123", "https://global.gotomeeting.com/join/123"),
    ("HTTPS://TEAMS.MICROSOFT.COM/meet/1", "HTTPS://TEAMS.MICROSOFT.COM/meet/1"),
    # Text that touches the address, with no space between.
    ("https://us02web.zoom.us/j/123?pwd=abc，密码：456", "https://us02web.zoom.us/j/123?pwd=abc"), ("https://teams.microsoft.com/meet/1?p=Ab。よろしく", "https://teams.microsoft.com/meet/1?p=Ab"),
    ("https://zoom.us/j/123会议", "https://zoom.us/j/123"),
    ("https://zoom.us/j/123\u200f", "https://zoom.us/j/123"), ("“https://zoom.us/j/1”", "https://zoom.us/j/1"), ("[https://zoom.us/j/1](https://zoom.us/j/1)", "https://zoom.us/j/1"),
    ("https://us02web.zoom.us/j/123?pwd=a;Room 5", "https://us02web.zoom.us/j/123?pwd=a"), ("https://zoom.us/j/1|https://x.com", "https://zoom.us/j/1"),
    ("https://us02web.zoom.us/w/123?tk=a&notrack=1&region=eu", "https://us02web.zoom.us/w/123?tk=a&notrack=1&region=eu"),  # plain text, not HTML
    # Other shapes of the same services.
    ("https://app.zoom.us/wc/join/123", "https://app.zoom.us/wc/join/123"), ("https://zoom.us/wc/123/join", "https://zoom.us/wc/123/join"),
    ("https://acme.zoom.com.cn/j/123", "https://acme.zoom.com.cn/j/123"), ("https://meet.goto.com/dana", "https://meet.goto.com/dana"),
    ("https://app.goto.com/meeting/123", "https://app.goto.com/meeting/123"), ("https://gotomeet.me/dana", "https://gotomeet.me/dana"),
    # Wrapped, once or twice.
    ("https://gcc02.safelinks.protection.office365.us/?url=https%3A%2F%2Fzoom.us%2Fj%2F1&data=05", "https://zoom.us/j/1"),
    ("https://www.google.com/url?q=https://meet.google.com/abc-defg-hij&sa=D", "https://meet.google.com/abc-defg-hij"),
    ("https://urldefense.proofpoint.com/v2/url?u=https-3A__us02web.zoom.us_j_123-3Fpwd-3Da&d=Dw", "https://us02web.zoom.us/j/123?pwd=a"),
    ("<https://urldefense.com/v3/__https://us02web.zoom.us/j/123?pwd=a__;!!Nv3!abc$>", "https://urldefense.com/v3/__https://us02web.zoom.us/j/123?pwd=a__;!!Nv3!abc$"),
    ("https://a.safelinks.protection.outlook.com/?url=https%3A%2F%2Fwww.google.com%2Furl%3Fq%3Dhttps%253A%252F%252Fzoom.us%252Fj%252F1", "https://zoom.us/j/1"),
    ("https://urldefense.com/v3/__https://evil.example/j/1__;!!a$ https://www.google.com/search?q=https://zoom.us/j/1", None),
    ("https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fteams.microsoft.com%2Fmeet%2F1%3Fp%3Da&data=05", "https://teams.microsoft.com/meet/1?p=a"),
    # Other pages of theirs, and pages that only look like theirs.
    ("https://teams.microsoft.com/meetingOptions/?organizerId=1 https://aka.ms/JoinTeamsMeeting", None),
    ("https://us02web.zoom.us/u/kc1 https://zoom.us/s/123", None), ("https://meet.google.com/ https://meet.google.com/about", None),
    ("https://evil.example/https://teams.microsoft.com/meet/1", None), ("https://teams.microsoft.com.evil.example/meet/1", None),
    ("https://notzoom.us/j/1", None), ("https://evil.example/?u=zoom.us/j/1", None),
    ("https://x.safelinks.protection.outlook.com/?data=05", None), ("https://x.safelinks.protection.outlook.com/?url=https%3A%2F%2F%5Bhere", None), ("https://[here", None), ("teams.microsoft.com/meet/1", None), ("", None), (None, None),
])
def test_where_to_join(text, link):
    assert join_link(text) == link


def test_a_link_in_html_is_decoded():
    assert join_link("Room 5", markup='<a href="https://teams.microsoft.com/meet/1?p=a&amp;q=b">Join</a>') == "https://teams.microsoft.com/meet/1?p=a&q=b"
    assert join_link("https://zoom.us/j/3", markup='<a href="https://zoom.us/j/1">') == "https://zoom.us/j/3"


def test_the_first_link_counts_and_the_place_comes_first():
    assert join_link("Room 5", "https://zoom.us/j/1 https://zoom.us/j/2") == "https://zoom.us/j/1"
    assert join_link("https://zoom.us/j/3", "https://zoom.us/j/1") == "https://zoom.us/j/3"
    assert join_link(None, "https://[bad https://zoom.us/j/1") == "https://zoom.us/j/1"
    missing = object()  # as the Mac's "missing value" for a text that isn't there
    assert join_link(missing, "https://zoom.us/j/1", markup=missing) == "https://zoom.us/j/1" and join_link(missing, markup=missing) is None


class Item(NS):
    """An event of Outlook on Windows; what isn't given is empty."""

    def __getattr__(self, name):
        if name.startswith("_"):
            raise AttributeError(name)
        return 0 if name in ("MeetingStatus", "RecurrenceState", "ReminderSet", "IsRecurring", "Sensitivity", "ResponseStatus") else None


@pytest.mark.parametrize("body", ["text", "none"])
def test_windows_gives_the_join_link(monkeypatch, body):
    b = windows()
    one = Item(EntryID="1", Subject="Call", Location="Teams", Body=f"Join <{TEAMS}>", Recipients=[], Attachments=[], Parent=NS(FolderPath="\\\\Ana\\Calendar"))
    monkeypatch.setattr(b, "_appointment", lambda id: one)
    monkeypatch.setattr(b, "_attachments", lambda a, event: [])
    monkeypatch.setattr("ms_outlook_mcp.backend.win.categories_of", lambda a: [])
    out = b.get_event("1", body, 4)
    assert out["join_link"] == TEAMS and ("body" in out) == (body == "text")  # found past where the text is cut
    one.Location = "https://zoom.us/j/3"
    assert b.get_event("1", body, 4)["join_link"] == "https://zoom.us/j/3"
    one.Location, one.Body = None, "See you"
    assert "join_link" not in b.get_event("1", body, 4)
    # a description Outlook won't give matters only to one who asks for it
    monkeypatch.setattr(Item, "Body", property(lambda self: 1 / 0), raising=False)
    del one.__dict__["Body"]
    if body == "none":
        assert b.get_event("1", body, 4)["subject"] == "Call"
        monkeypatch.setattr(Item, "Body", property(lambda self: pytest.fail("read for nothing")))
        one.Location = "https://zoom.us/j/3"
        assert b.get_event("1", body, 4)["join_link"] == "https://zoom.us/j/3"
    else:
        with pytest.raises(ZeroDivisionError):
            b.get_event("1", body, 4)


def test_windows_gives_an_invitations_join_link(monkeypatch):
    b = windows()
    appt = NS(Start=None, End=None, Location="Teams", Organizer="Ben", IsRecurring=False)
    one = Item(MessageClass="IPM.Schedule.Meeting.Request", Subject="Call", Body=f"Join <{TEAMS}>", Recipients=[], Attachments=[], Parent=NS(FolderPath="\\\\Ana\\Inbox"),
               Sent=True, SenderName=None, SenderEmailAddress=None, GetAssociatedAppointment=lambda add: appt)
    monkeypatch.setattr(b, "_item", lambda id: one)
    monkeypatch.setattr("ms_outlook_mcp.backend.win.categories_of", lambda a: [])
    monkeypatch.setattr(b, "_send_options", lambda m: {}, raising=False)
    assert b.get_message("1", "none", 0)["meeting"] == {"start": None, "end": None, "location": "Teams", "organizer": "Ben", "recurring": False, "join_link": TEAMS}
    one.Body = "See you"
    assert "join_link" not in b.get_message("1", "none", 0)["meeting"]


@pytest.mark.skipif(sys.platform != "darwin", reason="appscript is on the Mac only")
@pytest.mark.parametrize("place, text, link", [
    (None, f'<a href="{TEAMS}">Join the meeting now</a>', TEAMS), ("https://zoom.us/j/3", None, "https://zoom.us/j/3"), ("Room 5", "<p>See you</p>", None), (None, None, None)])
def test_the_mac_gives_the_join_link(place, text, link):
    from appscript import k
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    values = {k.subject: "Call", k.location: place or k.missing_value, k.content: text or k.missing_value, k.plain_text_content: "Join the meeting now"}
    get = lambda v: NS(get=lambda: v)  # noqa: E731
    b._to_read = lambda id: (NS(properties=get(values), attendees=get([]), id=get(1)), None)
    b._event_attachments, b._show_as = lambda ev: [], lambda v: "busy"
    out = b.get_event("1", "text", 100)
    assert out.get("join_link") == link and out["body"] == "Join the meeting now"
    # an invitation tells its meeting's
    ev = NS(start_time=get(None), end_time=get(None), all_day_flag=get(False), location=get(place or k.missing_value), is_recurring=get(False))
    values |= {k.is_meeting: True, k.is_read: True}
    none = NS(email_address=get([]))
    b._message = lambda id: NS(properties=get(values), meeting=get(ev), attachments=NS(name=get([]), file_size=get([])), folder=get(None),
                               to_recipients=none, cc_recipients=none, bcc_recipients=none)
    b._folder_path, b._address = lambda f: "Ben/Inbox", lambda r: {}
    assert b.get_message("1", "none", 0)["meeting"].get("join_link") == link
