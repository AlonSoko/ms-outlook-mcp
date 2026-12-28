"""One message, event or address on Windows, without Outlook: answers to
meetings, files saved from messages, marks and flags."""

from __future__ import annotations

import datetime as dt
import os
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.errors import OutlookError


@pytest.fixture
def b():
    return object.__new__(WinBackend)


class Log(list):
    def __call__(self, *said):
        self.append(said if len(said) > 1 else said[0])


# -- answering a meeting ---------------------------------------------------


def invited(log, answers=True, status=3):
    reply = NS(Body="", Send=lambda: log("sent", reply.Body), Close=lambda how: log("closed", how))
    return NS(MeetingStatus=status, Subject="Talk", Start=dt.datetime(2027, 1, 4, 9), Save=lambda: log("saved"),
              Respond=lambda code, quiet: log("answer", code, quiet) or (reply if answers else None))


@pytest.mark.parametrize("response, code", [("accept", 3), ("tentative", 2), ("decline", 4)])
@pytest.mark.parametrize("send", [True, False])
def test_an_answer_to_a_meeting(b, response, code, send):
    log = Log()
    b._appointment = lambda id: invited(log)
    out = b.respond_to_meeting("1", response, "See you", send)
    assert out == {"response": response, "subject": "Talk", "start": out["start"], "organizer_told": send} and out["start"].startswith("2027-01-04T09:00")
    kept = [] if response == "decline" else ["saved"]  # Outlook has taken a declined one off already
    assert log == [("answer", code, True), *([("sent", "See you")] if send else [("closed", 1), *kept])]


@pytest.mark.parametrize("response, after", [("accept", ["saved"]), ("decline", [])])
def test_a_meeting_whose_organizer_wants_no_answers(b, response, after):
    log = Log()
    b._appointment = lambda id: invited(log, answers=False)
    out = b.respond_to_meeting("1", response, "", True)
    assert out["organizer_told"] is False and "asked for no answers" in out["note"] and log[1:] == after


@pytest.mark.parametrize("status", [0, 1, 5, 7])  # an own event or meeting, and one that is cancelled
def test_only_an_invitation_is_answered(b, status):
    log = Log()
    b._appointment = lambda id: invited(log, status=status)
    with pytest.raises(OutlookError, match="not a meeting you were invited to"):
        b.respond_to_meeting("1", "accept", "", True)
    assert not log


# -- files -----------------------------------------------------------------


def writes(text):
    def save(path, *how):
        with open(path, "w", encoding="utf-8") as f:
            f.write(f"{text}{how[0] if how else ''}")
    return save


class Few(list):
    Count = property(len)

    def Item(self, number):
        return self[number - 1]


@pytest.mark.parametrize("fmt, code", [("msg", 9), ("html", 5), ("txt", 0)])
def test_a_message_is_saved_under_its_subject(b, tmp_path, fmt, code):
    b._item = lambda id: NS(Subject="  Plan: a/b? ", SaveAs=writes("kind "))
    out = b.save_message("1", str(tmp_path), fmt, False)
    assert os.path.dirname(out["path"]) == str(tmp_path) and out["path"].endswith("." + fmt) and "Plan" in out["path"]
    assert (tmp_path / os.path.basename(out["path"])).read_text() == f"kind {code}" and (out["size"], out["format"]) == (6, fmt)
    with pytest.raises(OutlookError, match="already exists"):
        b.save_message("1", str(tmp_path), fmt, False)
    assert b.save_message("1", str(tmp_path), fmt, True)["path"] == out["path"]


def test_a_message_without_a_subject_and_a_kind_outlook_does_not_write(b, tmp_path):
    b._item = lambda id: NS(Subject=None, SaveAs=writes("x"))
    assert os.path.basename(b.save_message("1", str(tmp_path), "txt", False)["path"]) == "message.txt"
    with pytest.raises(OutlookError, match="cannot write .eml"):
        b.save_message("1", str(tmp_path), "eml", False)


@pytest.mark.parametrize("kind, shown, file, name", [
    (1, "Shown", "plan.docx", "plan.docx"), (5, "A talk", "", "A talk.msg"), (5, "", "", "item.msg"), (6, "Drawing", "", "Drawing.bin")])
def test_an_attachment_is_saved_under_its_name(b, tmp_path, kind, shown, file, name):
    b._item = lambda id: NS(Attachments=Few([NS(Type=kind, DisplayName=shown, FileName=file, SaveAsFile=writes("data"))]))
    out = b.save_attachment("1", 1, str(tmp_path), False)
    assert os.path.basename(out["path"]) == name and out["size"] == 4
    with pytest.raises(OutlookError, match=r"The message has 1 attachment\(s\); there is no number 2"):
        b.save_attachment("1", 2, str(tmp_path), False)


def test_an_events_attachment(b, tmp_path):
    b._appointment = lambda id: NS(Attachments=Few())
    with pytest.raises(OutlookError, match="The event has 0"):
        b.save_attachment("1", 1, str(tmp_path), False, event=True)


@pytest.fixture
def word(monkeypatch):
    """Word, running or not, and what became of it."""
    log = Log()
    doc = NS(ExportAsFixedFormat=lambda path, kind: writes("pdf")(path), Close=lambda how: log("closed"))
    app = NS(Documents=NS(Open=lambda *a, **k: log("opened") or doc), Quit=lambda how: log("quit"), doc=doc, log=log, running=False, installed=True)

    def get(there):
        if not there:
            raise RuntimeError("no Word")
        return app
    client = NS(GetActiveObject=lambda name: get(app.running), DispatchEx=lambda name: get(app.installed))
    for name, module in (("win32com", NS(client=client)), ("win32com.client", client), ("pythoncom", NS(CoFreeUnusedLibraries=lambda: None))):
        monkeypatch.setitem(sys.modules, name, module)
    return app


@pytest.mark.parametrize("running", [True, False])
def test_a_pdf_is_made_by_word_which_stays_only_if_it_was_open(b, word, tmp_path, running):
    word.running = running
    b._item = lambda id: NS(Subject="Plan", SaveAs=writes("html"))
    assert b.save_message("1", str(tmp_path), "pdf", False)["size"] == 3
    assert word.log == ["opened", "closed", *([] if running else ["quit"])]


@pytest.mark.parametrize("fails", ["save", "open", "export", "close"])
def test_word_is_not_left_open_when_the_pdf_fails(b, word, tmp_path, fails):
    def fail(*a, **k):
        raise RuntimeError("no room")
    if fails == "open":
        word.Documents.Open = fail
    elif fails != "save":
        setattr(word.doc, {"export": "ExportAsFixedFormat", "close": "Close"}[fails], fail)
    b._item = lambda id: NS(Subject="Plan", SaveAs=fail if fails == "save" else writes("html"))
    with pytest.raises(RuntimeError, match="no room"):
        b.save_message("1", str(tmp_path), "pdf", False)
    assert word.log[-1] == "quit" and word.log.count("quit") == 1

    def gone(how):
        raise OSError("Word is gone")
    word.Quit = gone  # the first error is the one to tell
    with pytest.raises(RuntimeError, match="no room"):
        b.save_message("1", str(tmp_path), "pdf", True)


def test_no_word_no_pdf(b, word, tmp_path):
    word.installed = False
    b._item = lambda id: NS(Subject="Plan", SaveAs=writes("html"))
    with pytest.raises(OutlookError, match="needs Word"):
        b.save_message("1", str(tmp_path), "pdf", False)
    assert not list(tmp_path.iterdir())


def test_the_text_of_a_saved_message(b):
    log = Log()
    m = NS(SenderName="Ben", Sender=None, SenderEmailAddress="ben@example.com", To="Ana", CC="", SentOn=dt.datetime(2027, 1, 4, 9), Subject="Plan",
           Attachments=Few([NS(FileName="a.txt", DisplayName="x"), NS(FileName="", DisplayName="A talk")]), Body="\r\nHello\r\n", Close=lambda how: log("closed", how))
    b.session, b._smtp = lambda: NS(OpenSharedItem=lambda path: m), lambda entry, address: address
    head, body = b.message_file_text("x.msg").split("\n\n")
    assert head.split("\n")[:2] == ["From: Ben <ben@example.com>", "To: Ana"] and head.split("\n")[2].startswith("Date: 2027-01-04T09:00")
    assert head.split("\n")[3:] == ["Subject: Plan", "Attachments: a.txt, A talk"] and body == "Hello" and log == [("closed", 1)]
    m.Attachments = None  # it can't be read: closed all the same
    with pytest.raises(AttributeError):
        b.message_file_text("x.msg")
    assert log == [("closed", 1)] * 2


# -- marks and flags -------------------------------------------------------


def test_only_what_changes_is_saved(b):
    log = Log()
    items = {i: NS(UnRead=unread, Save=lambda i=i: log(i)) for i, unread in (("1", True), ("2", False))}
    b._mail = items.__getitem__
    assert b.mark_read(["1", "2"], True) == {"done": 2, "results": [{"id": "1", "read": True}, {"id": "2", "read": True}]}
    assert log == ["1"] and not items["1"].UnRead
    b.mark_read(["1", "2"], False)
    assert log == ["1", "1", "2"] and items["1"].UnRead and items["2"].UnRead


def test_flags(b):
    log = Log()
    m = NS(Sent=True, ClearTaskFlag=lambda: log("clear"), MarkAsTask=log, Save=lambda: log("saved"))
    b._mail = lambda id: m if id == "1" else NS(Sent=False)
    today, later = dt.date.today(), dt.date.today() + dt.timedelta(days=3)
    assert b.flag_messages(["1"], "clear", None)["results"] == [{"id": "1", "flag": "clear"}] and log == ["clear", "saved"]
    del log[:]
    b.flag_messages(["1"], "complete", None)
    b.flag_messages(["1"], "flag", None)
    assert log == [win.OL_MARK_COMPLETE, "saved", win.OL_MARK_NO_DATE, "saved"] and not hasattr(m, "TaskDueDate")
    for due in (later, today - dt.timedelta(days=3)):  # it can't start after it is due
        assert b.flag_messages(["1"], "flag", due)["results"][0]["due"] == due.isoformat()
        assert (m.TaskStartDate.date(), m.TaskDueDate.date()) == (min(due, today), due)
    out = b.flag_messages(["2", "1"], "flag", None)
    assert out["done"] == 1 and "until it is sent" in out["failed"][0]["error"]


@pytest.mark.parametrize("kind, words", [(1, "That is an event"), (2, "not in a mail folder"), (0, None)])
def test_what_is_not_mail_is_not_marked(b, kind, words):
    b._item = lambda id: NS(Parent=NS(DefaultItemType=kind), UnRead=False)
    out = b.mark_read(["1"], True)
    assert words in out["failed"][0]["error"] if words else out["done"] == 1


@pytest.mark.parametrize("type, shown, kind", [(1, 0, "group"), (11, 0, "group"), (0, 7, "room"), (0, 0x40000008, "equipment"), (0, 0, "person"), (10, None, "contact"), (30, None, "person")])
def test_what_an_address_is(b, type, shown, kind):
    def get(name):
        if shown is None:
            raise RuntimeError("no such property")
        return shown
    assert b._kind(NS(AddressEntryUserType=type, PropertyAccessor=NS(GetProperty=get))) == kind


# -- events ----------------------------------------------------------------


UTC = dt.timezone.utc


def at(day, hour=9):
    return dt.datetime(2027, 1, day, hour, tzinfo=UTC)


def event(**has):
    calendar = NS(path="Me/Calendar")
    return NS(**{**dict(EntryID="E", Subject="Talk", Start=at(4), End=at(4, 10), AllDayEvent=False, Location="", MeetingStatus=0, Organizer="Dana", ResponseStatus=0, BusyStatus=2,
                        IsRecurring=False, Categories="", RecurrenceState=0, Parent=calendar, Recipients=[], ReminderSet=False, ReminderMinutesBeforeStart=15), **has})


def turn(state, moved_from=None, **has):
    """One occurrence; a changed one knows its first day only by its series."""
    gone = NS(Deleted=True, OriginalDate=at(1))  # reading its AppointmentItem is an error
    others = [gone, NS(Deleted=False, OriginalDate=at(18), AppointmentItem=NS(Start=at(19)))]
    own = [NS(Deleted=False, OriginalDate=moved_from, AppointmentItem=NS(Start=at(4)))] if moved_from else []
    return event(RecurrenceState=state, IsRecurring=True, Parent=NS(Parent=NS(path="Me/Calendar")), GetRecurrencePattern=lambda: NS(Exceptions=Few(others + own)), **has)


@pytest.fixture
def cal(b, monkeypatch):
    monkeypatch.setattr(win, "path_of", lambda f: f.path)
    b._category_colors = lambda names: dict.fromkeys(names, "red")
    b._attachments = lambda a, event: []
    b._attendee = lambda r, members: {"name": r.Name, "email": r.email, "kind": r.kind, **({"members": 3} if members and r.kind == "group" else {})}
    return b


def test_an_event_of_ones_own_and_a_meeting(cal):
    row = cal._event_row(event())
    assert (row["id"], row["start"], row["end"], row["meeting"], row["organizer"], row["my_response"], row["location"], row["cancelled"]) == (
        "E", "2027-01-04T09:00:00", "2027-01-04T10:00:00", False, None, None, None, False)
    assert not {"series_id", "changed_occurrence"} & set(row)
    row = cal._event_row(event(MeetingStatus=3, ResponseStatus=3, Location="Room 9"))
    assert (row["meeting"], row["organizer"], row["my_response"], row["location"]) == (True, "Dana", win.RESPONSES[3], "Room 9")
    assert cal._event_row(event(MeetingStatus=3, ResponseStatus=77, BusyStatus=88))["my_response"] == "77"


@pytest.mark.parametrize("status, cancelled", [(0, False), (1, False), (3, False), (5, True), (7, True)])
def test_a_cancelled_meeting(cal, status, cancelled):
    assert cal._event_row(event(MeetingStatus=status))["cancelled"] is cancelled


def test_an_occurrence_goes_by_the_time_it_was_planned_for(cal):
    row = cal._event_row(turn(2))
    assert (row["id"], row["series_id"], "changed_occurrence" in row) == ("E@2027-01-04T09:00", "E", False)
    row = cal._event_row(turn(3, moved_from=at(11)))
    assert (row["id"], row["start"], row["changed_occurrence"]) == ("E@2027-01-11T09:00", "2027-01-04T09:00:00", True)
    assert cal._event_row(turn(3))["id"] == "E@2027-01-04T09:00"  # none of the series' changed ones: by its own start


def test_events_between_two_times(cal):
    class Items(list):
        IncludeRecurrences, asked = False, None

        def Sort(self, by):
            assert self.IncludeRecurrences and by == "[Start]"  # in this order, or a series shows once

        def Restrict(self, wanted):
            self.asked, left = wanted, iter(self)
            return NS(GetFirst=lambda: next(left, None), GetNext=lambda: next(left, None))
    items = Items([event(EntryID="1", Categories="Work"), event(EntryID="2", Categories="art"), event(EntryID="3")])
    cal._calendar = lambda calendar, owner: NS(path="Me/Calendar", Items=items)
    out = cal.list_events(dt.datetime(2027, 1, 4), dt.datetime(2027, 1, 5), None, None, 2)
    assert [e["id"] for e in out["events"]] == ["1", "2"] and (out["count"], out["more"], out["calendar"]) == (2, True, "Me/Calendar")
    assert list(out["category_colors"]) == ["art", "Work"]
    start, end = items.asked.split(" AND ")  # one that began before, or ends after, counts too
    assert "dtstart\" <" in start and "dtend\" >" in end
    out = cal.list_events(dt.datetime(2027, 1, 4), dt.datetime(2027, 1, 5), None, None, 3)
    assert (out["count"], out["more"]) == (3, False)
    items[:] = []
    out = cal.list_events(dt.datetime(2027, 1, 4), dt.datetime(2027, 1, 5), None, None, 3)
    assert out["events"] == [] and "category_colors" not in out


def test_what_is_told_of_a_saved_event(cal):
    def who(name, kind, known=True):
        return NS(Name=name, email=f"{name}@example.com" if kind != "unknown" else "", kind=kind, Resolved=False, Resolve=lambda: known)
    a = event(MeetingStatus=1, Recipients=[who("Dana", "person"), who("Out", "outside address"), who("Team", "group"), who("Dnaa", "unknown", False)], Categories="Work",
              ReminderSet=True)
    out = cal._event_result(a, "Saved", invited=True)
    assert (out["calendar"], out["reminder_minutes"], out["unresolved"], out["note"], out["category_colors"]) == ("Me/Calendar", 15, ["Dnaa"], "Saved", {"Work": "red"})
    assert "Out@example.com" in out["outside_addresses_note"] and "Dana" not in out["outside_addresses_note"] and out["attendees"][2]["members"] == 3
    out = cal._event_result(a)
    assert not {"outside_addresses_note", "note"} & set(out) and "members" not in out["attendees"][2]
    out = cal._event_result(turn(2))
    assert out["calendar"] == "Me/Calendar" and out["reminder_minutes"] == -1 and not {"unresolved", "category_colors"} & set(out)


# -- the account of a message, and its signature ---------------------------


class Broken:
    @property
    def DeliveryStore(self):
        raise RuntimeError("not reachable now")


def test_the_account_whose_mailbox_has_it(b):
    ours = NS(DeliveryStore=NS(StoreID="2"))
    b.session = lambda: NS(Accounts=[Broken(), NS(DeliveryStore=NS(StoreID="1")), ours])
    b._first_account = lambda: "first"
    assert b._account_of(NS(Parent=NS(Store=NS(StoreID="2")))) is ours
    assert b._account_of(NS(Parent=NS(Store=NS(StoreID="shared")))) == "first"
    assert b._account_of(NS(Parent=None)) == "first"


@pytest.fixture
def profile(b, monkeypatch):
    """The settings Outlook keeps for each account of a profile."""
    accounts = {}

    def open_key(key, name):
        if key == "user":
            assert name.endswith("Profiles\\Main\\9375CFF0413111d3B88A00104B2A6676")
            if not accounts:
                raise FileNotFoundError(name)
            return "accounts"
        return accounts[name]

    def value(key, name):
        if name not in key:
            raise FileNotFoundError(name)
        return key[name], 3
    monkeypatch.setitem(sys.modules, "winreg", NS(HKEY_CURRENT_USER="user", OpenKey=open_key, QueryValueEx=value, QueryInfoKey=lambda k: (len(accounts), 0, 0),
                                                  EnumKey=lambda k, i: list(accounts)[i]))
    b.session = lambda: NS(CurrentProfileName="Main")
    b.accounts = accounts
    return b


def test_the_signature_named_in_the_profile(profile):
    dana = NS(SmtpAddress="Dana@example.com", DisplayName="Dana (work)")
    assert profile._profile_signature(dana, False) is None  # no such settings
    profile.accounts.update({"1": {}, "2": {"Account Name": "noa@example.com", "New Signature": "Noa"},
                             "3": {"Account Name": "dana@example.com\0".encode("utf-16-le"), "New Signature": "Work\0".encode("utf-16-le"), "Reply-Forward Signature": "Short"}})
    assert (profile._profile_signature(dana, False), profile._profile_signature(dana, True)) == ("Work", "Short")
    profile.accounts["3"] = {"Account Name": "DANA (WORK)", "New Signature": "Mine"}
    assert profile._profile_signature(dana, False) == "Mine"
    profile.accounts["3"] = {"Account Name": "DANA (WORK)", "New Signature": "\0"}
    assert profile._profile_signature(dana, False) is None and profile._profile_signature(dana, True) is None
    assert profile._profile_signature(None, False) is None


class Meeting(NS):
    """A new event as Outlook has it: resolving anyone adds the rooms to the
    location, also those it says already (tried 2026-12-28)."""

    def add(self, name, kind, known=True):
        def resolve():
            r.Resolved = known
            self.Location = "; ".join(filter(None, [self.Location, *(x.Name for x in self.Recipients if x.Type == 3)]))
            return known
        r = NS(Name=name, Type=kind, Resolved=False, Resolve=resolve, email=None, kind="person")
        self.Recipients.append(r)


@pytest.mark.parametrize("said, kept", [
    ("Room Aurora", "Room Aurora"), ("room aurora", "room aurora"), ("HQ, 2nd floor", "HQ, 2nd floor; Room Aurora"), ("HQ; Room Aurora", "HQ; Room Aurora"), ("", "Room Aurora"),
    ("HQ; HQ;Lobby", "HQ; HQ;Lobby; Room Aurora"), ("Ana; Ana", "Ana; Ana; Room Aurora"),  # the user's own words stay as they are
])
def test_a_room_is_in_the_location_once(cal, said, kept):
    from ms_outlook_mcp.tools import CreateEvent
    a, saved = Meeting(**vars(event(Location=said))), []
    a.Recipients, a.Save = [], lambda: saved.append((a.Location, [r.Name for r in a.Recipients if not r.Resolved]))
    cal.app = lambda: NS(CreateItem=lambda kind: a)
    cal._apply_fields, cal._add_files, cal._event_folder = lambda a, p: None, lambda a, files: None, lambda a: a.Parent
    cal._add_attendees = lambda a, people, kind: [a.add(name, kind, name != "Nobody") for name in people]
    out = cal.create_event(CreateEvent(subject="x", start="2027-01-04T09:00", end="2027-01-04T10:00", rooms=["Room Aurora"], attendees=["Ana", "Nobody"]))
    assert saved == [(kept, ["Nobody"])] and out["location"] == kept and out["unresolved"] == ["Nobody"]


def test_a_new_meeting_without_a_room_is_saved_as_it_is(cal):
    from ms_outlook_mcp.tools import CreateEvent
    a, saved = Meeting(**vars(event(Location="HQ; HQ"))), []
    a.Recipients, a.Save = [], lambda: saved.append((a.Location, [r.Resolved for r in a.Recipients]))
    cal.app = lambda: NS(CreateItem=lambda kind: a)
    cal._apply_fields, cal._add_files, cal._event_folder = lambda a, p: None, lambda a, files: None, lambda a: a.Parent
    cal._add_attendees = lambda a, people, kind: [a.add(name, kind) for name in people]
    assert cal.create_event(CreateEvent(subject="x", start="2027-01-04T09:00", end="2027-01-04T10:00", attendees=["Ana"]))["location"] == "HQ; HQ"
    assert saved == [("HQ; HQ", [False])]


@pytest.mark.parametrize("change, kept", [
    ({"add_attendees": ["Chen"]}, "Room Aurora"), ({"add_attendees": ["Nobody"]}, "Room Aurora"), ({"remove_attendees": ["Ana"]}, "Room Aurora"),
    ({"location": "HQ; Room Aurora"}, "HQ; Room Aurora"), ({"location": "HQ"}, "HQ; Room Aurora"),
    ({"subject": "y"}, "Room Aurora; Room Aurora"),  # as it was: not what was asked for
])
def test_a_change_to_a_meeting_leaves_the_room_in_its_location_once(cal, change, kept):
    """Someone new, or an address looked up, put the room there again."""
    from ms_outlook_mcp.tools import UpdateEvent
    a, saved = Meeting(**vars(event(Location="Room Aurora; Room Aurora" if "subject" in change else "Room Aurora", MeetingStatus=1))), []
    a.Recipients, a.Save = Few([]), lambda: saved.append(a.Location)
    a.Recipients.Remove = lambda i: a.Recipients.pop(i - 1)
    for name, kind in (("Ana", 1), ("Room Aurora", 3)):
        a.add(name, kind)
        a.Recipients[-1].Resolved = name != "Ana" or "subject" in change
    cal._appointment, cal._own, cal._event_folder, cal._was_sent = lambda id: a, lambda id, a: None, lambda a: a.Parent, lambda a: "location" not in change
    cal._added, cal._removed, cal._set_added, cal._set_removed = lambda a: [], lambda a: [], lambda a, who: None, lambda a, who: None
    cal._person, cal._attachment_indexes, cal._add_files = lambda r: {"name": r.Name, "email": r.email}, lambda a, names: [], lambda a, files: None
    cal._apply_fields = lambda a, p: setattr(a, "Location", p.location or a.Location)
    cal._add_attendees = lambda a, people, kind: [a.add(name, kind, name != "Nobody") for name in people]
    out = cal.update_event(UpdateEvent(id="E", **change))
    assert saved == [kept] and out["location"] == a.Location == kept


def test_a_meeting_is_sent_with_the_room_in_its_location_once(cal):
    """One made in Outlook's window, say, with a name that is looked up only now."""
    a, sent = Meeting(**vars(event(Location="HQ; Room Aurora", MeetingStatus=1))), []
    a.Recipients, a.Send = Few([]), lambda: sent.append(a.Location)
    a.add("Ana", 1)
    a.add("Room Aurora", 3)
    cal._own, cal._removed, cal._last_sent = lambda id, a_=None: a, lambda a: [], lambda a: "never"
    assert cal.send_meeting("E")["sent"] and sent == ["HQ; Room Aurora"]
