"""Outlook for Mac with a real Exchange mailbox (docs/PROBES.md, 2026-12-27):
messages with large attachments, invitations, how a series repeats."""

import datetime as dt
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.recurrence import Unclear, identity, pattern

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="appscript is on the Mac only")
D = dt.datetime


class CommandError(Exception):
    def __init__(self, number):
        super().__init__(f"OSERROR: {number}")
        self.errornumber = number


def get(value):
    def ask():
        if isinstance(value, Exception):
            raise value
        return value
    return NS(get=ask)


def mac():
    from ms_outlook_mcp.backend.mac import MacBackend
    return object.__new__(MacBackend)


# -- too much for one answer ----------------------------------------------


def big_message(**more):
    """A message with 17 MB of attachments: its `source` holds them, and so do
    its properties all at once."""
    from appscript import k
    values = dict(subject="Photos", sender={k.name: "Ana", k.address: "ana@example.com"}, is_read=False, category=[], priority=k.priority_normal, todo_flag=k.not_flagged,
                  due_date=k.missing_value, replied_to=False, replied_to_all=False, forwarded=False, plain_text_content="See these", content="<p>See these</p>",
                  time_received=D(2026, 12, 1, 9), time_sent=D(2026, 12, 1, 8, 59), id=7, is_meeting=False, class_=k.incoming_message, **more)
    people = NS(email_address=get([]))
    return NS(properties=get(CommandError(-1741)), folder=NS(id=get(3), get=lambda: "f"), to_recipients=people, cc_recipients=people, bcc_recipients=people,
              attachments=NS(get=lambda: [1], name=get(["a.jpg"]), file_size=get([8409673])), was_sent=get(CommandError(-1728)), is_partially_downloaded=get(CommandError(-1728)),
              **{n: get(v) for n, v in values.items()})


@mac_only
def test_a_message_with_large_attachments_is_listed_and_read():
    b, m = mac(), big_message()
    b.app = lambda: NS(messages=NS(ID=lambda id: m))
    row = b._look(7, 3, 50, lambda c: c)
    assert (row["subject"], row["from"], row["unread"], row["has_attachments"], row["preview"]) == ("Photos", "Ana", True, True, "See these")
    b._folder_path = lambda f: "Ben/Sent Items"
    out = b.get_message("7", "text", 100)
    assert (out["subject"], out["body"], out["attachments"][0]["size"]) == ("Photos", "See these", 8409673) and "partially_downloaded" not in out
    assert (b._shown(m)["subject"], b._shown(m)["received"]) == ("Photos", "2026-12-01T09:00:00")


@mac_only
def test_an_error_that_is_another_one_is_not_hidden():
    from appscript import k
    from ms_outlook_mcp.backend.mac import _properties
    with pytest.raises(CommandError, match="-1712"):
        _properties(NS(properties=get(CommandError(-1712))))
    m = big_message()
    m.subject = get(CommandError(-1712))
    with pytest.raises(CommandError, match="-1712"):
        _properties(m).get(k.subject)
    m.id = get(CommandError(-1728))  # the message itself is gone
    with pytest.raises(CommandError, match="-1728"):
        _properties(m).get(k.was_sent)


class Part:
    """Messages of a folder by their places; more headers than `most` at once are too much."""

    def __init__(self, ids, most=5):
        self.ids, self.most, self.asked = ids, most, 0
        self.id = NS(get=self.get_ids)
        self.headers = NS(get=self.get_headers)

    def get_ids(self):
        return list(self.ids)

    def get_headers(self):
        self.asked += 1
        if len(self.ids) > self.most:
            raise CommandError(-1741)
        return [f"h{i}" for i in self.ids]

    def __getitem__(self, at):
        return Part(self.ids[at.start - 1:at.stop], self.most)


@mac_only
def test_the_headers_of_thousands_are_read_in_parts():
    """A conversation about "Hi" looks at every subject with "hi" in it."""
    b = mac()
    subjects = ["Hi" if i % 9 == 0 else "RE: Hi" if i % 9 == 1 else "This week" for i in range(40)]
    folder = NS(messages=Part(list(range(100, 140))))
    got = b._headers_of(folder, folder.messages, folder.messages.id.get(), subjects, "Hi")
    assert got == [f"h{100 + i}" if i % 9 < 2 else None for i in range(40)]
    few = Part([1, 2])
    assert b._headers_of(None, few, [1, 2], ["a", "b"], "a") == ["h1", "h2"]
    few.headers = get(CommandError(-1712))
    with pytest.raises(CommandError):
        b._headers_of(None, few, [1, 2], ["a", "b"], "a")


@mac_only
def test_mail_that_comes_in_meanwhile_does_not_mix_up_the_headers():
    b, ids = mac(), list(range(100, 140))
    folder = NS(messages=Part(ids))
    old, reads = folder.messages.id.get(), []

    def asked():
        reads.append(1)
        if len(reads) == 2:  # one came in, at the front, while the headers were read
            ids.insert(0, 500)
        return list(ids)
    folder.messages.id = NS(get=asked)
    assert b._headers_of(folder, Part(old), old, ["Hi"] * 40, "Hi") == [f"h{i}" for i in old] and len(reads) == 4


@mac_only
def test_of_thousands_on_one_subject_the_newest_are_read():
    b, ids = mac(), list(range(1500, 0, -1))
    folder = NS(messages=Part(ids, 1000))
    got = b._headers_of(folder, folder.messages, ids, ["Build failed"] * 1500, "Build failed")
    assert got[:1000] == [f"h{i}" for i in range(1500, 500, -1)] and got[1000:] == [None] * 500


@mac_only
def test_a_conversation_says_what_it_did_not_look_at(monkeypatch):
    from ms_outlook_mcp import backend
    from ms_outlook_mcp.tools import call
    b, ids = mac(), list(range(1500, 0, -1))
    m = NS(id=get(1500), headers=get("Message-ID: <a@x>\r"), subject=get("Build failed"), was_sent=get(True))
    ref = NS(id=get(ids), subject=get(["Build failed"] * 1200 + ["Build failed again"] * 299 + [None]))
    folder = NS(id=get(3), mail_folders=get([]), messages=type("M", (), {"__getitem__": lambda s, test: ref})())
    acct = NS(deleted_items=get(NS(id=get(4))), mail_folders=get([folder]))
    b._message, b._home_of, b.app = lambda id: m, lambda m: acct, lambda: NS(messages=NS(ID=lambda n: m))
    b._headers_of = lambda *a: [f"Message-ID: <{i}@x>\r" for i in ids[:1000]] + [None] * 500
    out = b.conversation("1500", 200)
    assert out["same_subject_only"] and out["not_looked_at"] == 200  # the others have another subject
    monkeypatch.setattr(backend, "_backend", b, raising=False)
    monkeypatch.setattr(backend, "backend", lambda: b)
    b.get_message = lambda id, body, chars: {"id": id, "folder": "x", "subject": "Build failed", "received": "2026-12-01T09:00:00", "body": ""}
    ask = lambda: call("outlook_get_conversation", {"id": "1500"}).get("note", "")
    assert "only those with this same subject were looked at, and not the 200 oldest of those. If" in ask()
    b._headers_of = lambda *a: [f"Message-ID: <{i}@x>\r" for i in ids[:1200]] + [None] * 300
    assert "only those with this same subject were looked at. If" in ask()
    b._headers_of = lambda *a: [f"Message-ID: <{i}@x>\r" for i in ids]
    assert "same subject" not in ask()


# -- invitations -----------------------------------------------------------


def text_of(id, rule="", start="20270104T090000", end="20270104T093000", *more):
    return "\r\n".join(["BEGIN:VEVENT", f"UID:{id[:9]}", f" {id[9:]}", f"DTSTART:{start}", f"DTEND:{end}", *([f"RRULE:{rule}"] if rule else []), *more, "END:VEVENT"])


class Calendar:
    """The events of every calendar, and one invitation with the id 10127."""

    def __init__(self, copy, *events, account="work"):
        self.events, self.done, self.fails = list(events), [], None
        self.message = NS(is_meeting=get(True), meeting=get(copy), account=get(account))
        self.b = mac()
        self.b.app = lambda: NS(calendar_events=self, messages=NS(ID=lambda n: self.message))

    def ID(self, n):
        return next((e for e in self.events if e.id.get() == n), NS(subject=get(CommandError(-1728))))

    def __getitem__(self, test):
        by_time = "start_time" in repr(test)
        at, about = self.message.meeting.get().start_time.get(), self.message.meeting.get().subject.get()
        return get([e for e in self.events if (e.start_time.get() == at if by_time else e.subject.get() == about)])

    def answer(self, response="accept", comment="", send=True):
        return self.b.respond_to_meeting("10127", response, comment, send)


def event(id, own="0400000082-this", start=D(2027, 1, 4, 9), planned=None, account="work", subject="Talk", done=None):
    text = text_of(own, "", "20270104T090000", "20270104T093000", *([f"RECURRENCE-ID:{planned}"] if planned else []))
    return NS(id=get(id), icalendar_data=get(text), start_time=get(start), end_time=get(start), all_day_flag=get(False), subject=get(subject), account=get(account),
              **{f"{x}_meeting": lambda x=x, **how: done.append((id, x, how)) for x in ("accept", "accept_tentatively", "decline")})


@mac_only
def test_an_invitation_is_answered_in_the_calendar():
    """Its own `meeting` is a copy: Outlook accepts that without a word, and
    nothing is sent."""
    done = []
    c = Calendar(event(None), event(1, "0400000082-other", done=done), event(2, start=D(2027, 1, 6, 9), done=done))  # moved since
    assert c.answer("accept", "Yes")["organizer_told"] and done == [(2, "accept", {"sending_response": True, "comment": "Yes"})]
    c.events.insert(0, event(3, subject="Our talk", done=done))
    c.answer("decline", send=False)
    assert done[1:] == [(3, "decline", {"sending_response": False})]
    c.events = c.events[1:2]
    with pytest.raises(OutlookError, match="no event in the calendar.*nothing was changed"):
        c.answer()
    c.message.is_meeting = get(False)
    with pytest.raises(OutlookError, match="No event with id 10127"):
        c.answer()
    c.message.is_meeting, c.message.meeting = get(True), get(CommandError(-1712))  # Outlook does not answer
    with pytest.raises(CommandError):
        c.answer()
    assert len(done) == 2


@mac_only
def test_the_account_that_was_invited_answers():
    done = []
    mine, home = event(1, done=done), event(2, account="home", done=done)
    Calendar(event(None), mine, home, account="home").answer()
    assert [d[0] for d in done] == [2]
    with pytest.raises(OutlookError, match="no event in the calendar"):
        Calendar(event(None), mine, account="home").answer()
    from appscript import k
    Calendar(event(None), mine, account=k.missing_value).answer()  # moved to On My Computer
    with pytest.raises(OutlookError, match="no event in the calendar"):
        Calendar(event(None), mine, home, account=k.missing_value).answer()
    assert [d[0] for d in done] == [2, 1]


@mac_only
def test_one_date_and_the_whole_series_are_not_taken_for_each_other():
    done = []
    series, first = event(1, done=done), event(2, planned="20270104T090000", done=done)  # its first date was changed
    Calendar(event(None), first, series).answer()
    Calendar(event(None, planned="20270104T100000"), series, first).answer()  # by the day: the series was an hour later then
    assert [d[0] for d in done] == [1, 2]
    with pytest.raises(OutlookError, match="no event in the calendar"):
        Calendar(event(None, planned="20270111T090000"), series, first).answer()


@mac_only
@pytest.mark.parametrize("text", [CommandError(-1728), "k.missing_value", ""])
def test_an_event_that_can_not_be_read_is_passed_over(text):
    from appscript import k
    done, odd = [], event(1)
    odd.icalendar_data = get(k.missing_value if text == "k.missing_value" else text)
    Calendar(event(None), odd, event(2, done=done)).answer()
    assert len(done) == 1
    c = Calendar(odd, odd, event(2, done=done))  # nothing to know the invitation by
    c.message.meeting = get(odd)
    with pytest.raises(OutlookError, match="no event in the calendar"):
        c.answer()
    odd.icalendar_data = get(CommandError(-1712))
    with pytest.raises(CommandError):
        Calendar(event(None), odd).answer()


@mac_only
def test_an_invitation_whose_event_is_gone_can_still_be_read():
    copy = event(None)
    c = Calendar(copy)
    assert c.b._to_read("10127") == (copy, None)
    copy.attendees, copy.properties = get([]), get({})
    c.b._event_attachments = lambda ev: []
    from appscript import k
    for none in (k.missing_value, None):  # the first is what Outlook says
        copy.id = get(none)
        assert c.b.get_event("10127", "none", 0)["id"] == "10127"
    copy.id, copy.properties = get(k.missing_value), get({k.location: k.missing_value})
    assert c.b.get_event("10127", "none", 0)["location"] is None
    opened, c.message.subject, ol = [], get("Review"), c.b.app()
    ol.open, ol.activate = opened.append, lambda: None
    c.b.app, c.b._message = lambda: ol, lambda id: c.message
    assert c.b.open_item("10127", "event") == {"opened": True, "subject": "Review"} and opened == [c.message]
    c.events.append(event(7))
    c.b.open_item("10127", "event")
    assert opened[1:] == c.events


@mac_only
def test_an_invitation_without_a_place_has_none():
    from appscript import k
    b, m = mac(), big_message()
    m.is_meeting = get(True)
    m.meeting = get(NS(start_time=get(D(2027, 1, 4, 9)), end_time=get(D(2027, 1, 4, 10)), all_day_flag=get(False), location=get(k.missing_value),
                      is_recurring=get(True)))
    b._message, b._folder_path = lambda id: m, lambda f: "Ben/Inbox"
    assert b.get_message("7", "none", 0)["meeting"]["location"] is None


@mac_only
def test_one_moved_date_in_full():
    """With 17 MB of attachments, asked for by the invitation's id, and with
    how its series repeats."""
    from appscript import k
    b, master = mac(), NS(id=get(5), icalendar_data=get(text_of("x", "FREQ=WEEKLY;COUNT=3;BYDAY=MO")))
    values = dict(subject="Talk", start_time=D(2027, 1, 12, 9), end_time=D(2027, 1, 12, 10), all_day_flag=False, location=k.missing_value, organizer="ana@example.com",
                  free_busy_status=k.busy, is_recurring=False, has_reminder=False, reminder_time=0, is_private=False, category=[], content="", plain_text_content="Agenda", master=master)
    ev = NS(properties=get(CommandError(-1741)), id=get(6), attendees=get([]), icalendar_data=get("nothing of use"), **{n: get(v) for n, v in values.items()})
    b._to_read, b._event_attachments, b._show_as = lambda id: (ev, None), lambda ev: [], lambda v: "busy"
    out = b.get_event("10127", "text", 100)
    assert (out["id"], out["series_id"], out["body"]) == ("6", "5", "Agenda") and out["recurrence"]["count"] == 3
    master.icalendar_data = get(text_of("x", "FREQ=HOURLY"))
    assert b.get_event("10127", "none", 0)["recurrence"] == {"note": "How it repeats can't be read here; Outlook shows it."}
    master.icalendar_data = get(CommandError(-1712))  # Outlook does not answer
    with pytest.raises(CommandError):
        b.get_event("10127", "none", 0)


# -- how a series repeats --------------------------------------------------


@pytest.mark.parametrize("rule, said, until, count", [
    ("FREQ=WEEKLY;COUNT=6;BYDAY=MO", {"every": "week", "interval": 1, "days": ["mon"]}, "2027-02-08", 6),
    ("FREQ=WEEKLY;INTERVAL=2;BYDAY=WE,MO;UNTIL=20270120T235959", {"every": "week", "interval": 2, "days": ["mon", "wed"]}, "2027-01-20", 4),
    ("FREQ=WEEKLY", {"every": "week", "interval": 1, "days": ["mon"]}, None, None),
    ("FREQ=DAILY;UNTIL=99991231T235959", {"every": "day", "interval": 1}, None, None),
    ("FREQ=DAILY;INTERVAL=3;COUNT=2", {"every": "day", "interval": 3}, "2027-01-07", 2),
    ("FREQ=MONTHLY;BYDAY=TH;BYSETPOS=-1;COUNT=2", {"every": "month", "interval": 1, "days": ["thu"], "which": "last"}, "2027-02-25", 2),
    ("FREQ=MONTHLY;BYDAY=5TH", {"every": "month", "interval": 1, "days": ["thu"], "which": "last"}, None, None),  # Outlook's fifth is the last
    ("FREQ=MONTHLY;BYDAY=2TU", {"every": "month", "interval": 1, "days": ["tue"], "which": "second"}, None, None),
    ("FREQ=MONTHLY;BYMONTHDAY=-1", {"every": "month", "interval": 1, "day_of_month": 31}, None, None),
    ("FREQ=MONTHLY", {"every": "month", "interval": 1, "day_of_month": 4}, None, None),
    ("FREQ=MONTHLY;INTERVAL=24;BYMONTHDAY=4", {"every": "year", "interval": 2, "day_of_month": 4, "month": 1}, None, None),
    ("FREQ=YEARLY;BYMONTH=11;BYDAY=TH;BYSETPOS=4", {"every": "year", "interval": 1, "days": ["thu"], "which": "fourth", "month": 11}, None, None),
])
def test_how_a_series_repeats_is_told_as_on_windows(rule, said, until, count):
    more = ("EXDATE:20270111T090000",)
    assert pattern(text_of("x", rule, "20270104T090000", "20270104T093000", *more)) == {**said, "from": "2027-01-04", "until": until, "count": count, "changed_occurrences": 1}


def test_a_date_that_was_only_looked_at_is_not_a_changed_one():
    seen = ["END:VEVENT", "BEGIN:VEVENT", "UID:x", "RECURRENCE-ID:20270111T090000", "DTSTART:20270111T090000", "DTEND:20270111T093000"]
    assert pattern(text_of("x", "FREQ=WEEKLY", "20270104T090000", "20270104T093000", *seen))["changed_occurrences"] == 0
    seen[-1] = "DTEND:20270111T100000"
    assert pattern(text_of("x", "FREQ=WEEKLY", "20270104T090000", "20270104T093000", *seen))["changed_occurrences"] == 1


def test_a_rule_that_is_not_known_is_not_told():
    for rule in ("FREQ=HOURLY", "FREQ=WEEKLY;BYDAY=2MO", "FREQ=MONTHLY;BYDAY=6MO"):
        with pytest.raises(Unclear):
            pattern(text_of("x", rule))
    text = text_of("0400000082-this", "FREQ=DAILY")
    assert identity(text) == ("0400000082-this", None) and identity("") is None and identity("BEGIN:VEVENT\r\nEND:VEVENT") is None
    one = text_of("0400000082-this", "", "20270106T150000", "20270106T160000", "RECURRENCE-ID:20270105T090000")
    assert identity(one)[1] == dt.date(2027, 1, 5) and identity(one + "\r\n" + text)[1] is None


# -- an address no one knows ------------------------------------------------


@pytest.mark.parametrize("query, words", [("ana@example.com", "give this address as it is"), ("ana@", "or the full address"), ("Ana", "or the full address")])
def test_a_whole_address_that_is_not_known_can_be_used(monkeypatch, query, words):
    from ms_outlook_mcp import backend
    from ms_outlook_mcp.tools import call
    monkeypatch.setattr(backend, "backend", lambda: NS(platform="macos", find_people=lambda *a: {"count": 0, "people": [], "searched": ["Contacts"]}))
    for tool in ("outlook_resolve_recipient", "outlook_find_people"):
        assert words in call(tool, {"query": query})["note"]


# -- which accounts connect ------------------------------------------------


@mac_only
@pytest.mark.parametrize("emails, told", [(["ana@outlook.com"], False), (["ana@hotmail.co.uk", "ben@windowslive.com"], False), (["ana@outlook.com", "ben@example.com"], True),
                                          (["ana@outlook.example.com"], True), (["ana@notlive.com"], True)])
def test_only_an_organizations_mailbox_is_said_not_to_connect(emails, told):
    b = mac()
    b.app = lambda: NS(version=get("16.118"))
    b._accounts = lambda: [("exchange", NS(name=get(e), email_address=get(e), server_version=get("15"))) for e in emails]
    b._used_here = lambda: []
    assert ("an organization's Microsoft 365" in b.status().get("note", "")) == told
