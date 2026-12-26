"""What lists and searches of messages tell, and what they look for."""

import datetime as dt
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import names_in_row, preview_of, told, whole_text, win
from ms_outlook_mcp.backend.win import KEYWORDS, LISTED, WinBackend
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.search import Criteria, dasl

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="needs appscript")


class Table:
    """Outlook's table of messages: `rows` by the names of their columns. Its
    GetArray goes on where it stopped and may give fewer rows than are left."""

    def __init__(self, rows, most=1000):
        self.rows, self.most, self.at, self.names, self.sorted = rows, most, 0, ["EntryID", "Subject", "CreationTime"], None
        self.Columns = NS(RemoveAll=lambda: self.names.clear(), Add=self.add)
        self.GetRowCount = lambda: len(rows)

    def add(self, name):
        assert name != "Categories"  # its text depends on the region
        self.names.append(name)

    def Sort(self, by, down):
        self.sorted = by, down

    EndOfTable = property(lambda self: self.at >= len(self.rows))

    def GetArray(self, n):
        assert n > 0 and self.sorted == ("[ReceivedTime]", True)
        part = self.rows[self.at:self.at + min(n, self.most)]
        self.at += len(part)
        return tuple(tuple(r.get(name) for name in self.names) for r in part)


def mail(n=1, **more):
    """A row of the table; `more` by the short names of LISTED."""
    return {"EntryID": str(n), "Subject": f"m{n}", "MessageClass": "IPM.Note", "SenderName": "Ben Cohen", "ReceivedTime": dt.datetime(2026, 12, 1, 12) - dt.timedelta(hours=n),
            "UnRead": False, "Importance": 1, **{LISTED[k]: v for k, v in more.items()}}


def windows(monkeypatch, *tables, subfolders=()):
    """A Windows Outlook whose folders give these tables, one after another."""
    monkeypatch.setattr(win, "path_of", lambda f: f.FolderPath)
    b, asked = object.__new__(WinBackend), []

    def folder(name, table):
        return NS(FolderPath=name, DefaultItemType=0, GetTable=lambda flt: asked.append(flt) or table)
    folders = [folder(f"Ana/{i}", t) for i, t in enumerate(tables)]
    b._folder, b._cached_mail_folders, b.asked = lambda path: folders[0], lambda start, scope: folders, asked
    return b


# -- the start of a message -------------------------------------------------
@pytest.mark.parametrize("text, shown", [
    ("Hi Ana,\r\n\r\nthe plan\tis ready.\r\n", "Hi Ana, the plan is ready."),
    (None, ""), ("  \r\n ", ""),
    ("[cid:image001.png@01DA] Hello [https://example.com/logo.png] Ana [note]", "Hello Ana [note]"), ("\u200f\r\n \u200e", ""),
    ("Yes.\r\rOn Mon, Dec 14, 2026 at 9:00 AM Ana Ruiz <ana@example.com>\rwrote:\r\r> Ready?", "Yes."),
    ("Yes.\n\nOn Mon, Dec 14, 2026 at 9:00 AM Ana Maria Ruiz <\nana@example.com> wrote:\n\n> Ready?", "Yes."),
    ("Hi.\nOn 14 December we met.\nBen wrote:\nall of it", "Hi. On 14 December we met. Ben wrote: all of it"),
    ("See the page <https://example.com/a?b=c> or write <mailto:ben@example.com>", "See the page or write"),
    ("See the page <https://example.com/a-long-one-that-is-cut", "See the page"),
    ("5 < 6 and <b> stays", "5 < 6 and <b> stays"),
    ("Sale\u200c \u200c \u034f \u00ad \ufeff today", "Sale today"),  # what newsletters fill a preview with
    ("\u05e9\u05dc\u05d5\u05dd \u200fAna", "\u05e9\u05dc\u05d5\u05dd \u200fAna"),
    ("Yes.\n\nFrom: Ben Cohen\nSent: Monday, December 14, 2026 9:00 AM\nTo: Ana Ruiz\nSubject: Plan\n\nReady?", "Yes."),
    ("From: Ben Cohen\nSent: Monday, December 14, 2026 9:00 AM\nTo: Ana Ruiz\nSubject: Plan\n\nReady?",
     "From: Ben Cohen Sent: Monday, December 14, 2026 9:00 AM To: Ana Ruiz Subject: Plan Ready?")])
def test_the_start_of_a_message(text, shown):
    assert preview_of(text, 100) == shown


def test_a_preview_is_as_long_as_asked_for():
    assert preview_of("one two three", 7) == "one two" and preview_of("one two three", 8) == "one two" and preview_of("one two", 0) == ""


def test_the_headers_of_a_quote_that_is_cut_in_them():
    head = "From: Ben Cohen\r\nSent: Monday, December 14, 2026 9:00 AM\r\nTo: Ana Ruiz; Chen Wei; Dana L"
    assert preview_of("Yes, go ahead.\r\n\r\n" + head, 100, True) == "Yes, go ahead."
    assert preview_of("Yes, go ahead.\r\n\r\n" + head, 100).startswith("Yes, go ahead. From: Ben Cohen Sent:")  # all there is of it: the user's own words
    assert preview_of(head, 20, True) == "From: Ben Cohen Sent" and preview_of("The plan is\nready. Subject", 100, True) == "The plan is ready. Subject"


def test_the_first_people_are_named():
    names = ["Ana", "Ben", "Chen", "Dana", "Eli", "Fay"]
    assert names_in_row([]) == "" and names_in_row(names[:5]) == "Ana; Ben; Chen; Dana; Eli"
    assert names_in_row(names) == "Ana; Ben; Chen; Dana; Eli; ..." and names_in_row(["Ana", ""], True) == "Ana; ..."


def test_only_what_there_is_to_tell_is_told():
    assert told("Ben", None, "", "", False, False, None, None) == {}
    assert told("Ben", "ben@x.com", "Ana", "Hi", True, True, "follow_up", "2027-01-05") == {
        "email": "ben@x.com", "to": "Ana", "preview": "Hi", "replied": True, "forwarded": True, "flag": "follow_up", "due": "2027-01-05"}
    assert told("ben@x.com", "ben@x.com", "", "", False, False, "complete", "2027-01-05") == {"flag": "complete"}
    assert told("Ben", "/o=ExchangeLabs/cn=ben", "", "", False, False, None, "2027-01-05") == {}


# -- Windows ------------------------------------------------------------------
PLAIN = {"id": "1", "subject": "m1", "from": "Ben Cohen", "received": "2026-12-01T11:00:00", "unread": False, "categories": []}


def test_a_windows_list_tells_what_was_done_with_a_message(monkeypatch):
    table = Table([mail(1, smtp="ben@x.com", address="/o=x", to="Ana Ruiz; Chen Wei", text="Hello\r\n there", verb=103, flag=2, due=dt.datetime(2027, 1, 5), importance=2, attached=True),
                   mail(2, address="eve@y.com", verb=102, flag=1, due=dt.datetime(2026, 12, 26)), mail(3, address="/o=x/cn=ben", verb=104, flag=0, due=dt.datetime(4501, 1, 1)),
                   mail(4, flag=2), mail(5, **{"from": None, "received": None, "verb": 108})])
    out = windows(monkeypatch, table).list_messages("Inbox", 25, 0, False, 100)
    rest = {"importance": "normal", "has_attachments": False, "kind": "IPM.Note"}
    assert out["messages"][0] == {**PLAIN, "importance": "high", "has_attachments": True, "kind": "IPM.Note", "email": "ben@x.com", "to": "Ana Ruiz; Chen Wei", "preview": "Hello there",
                                  "replied": True, "flag": "follow_up", "due": "2027-01-05"}
    extra = [{k: v for k, v in m.items() if k not in PLAIN and k not in rest} for m in out["messages"][1:]]
    assert extra == [{"email": "eve@y.com", "replied": True, "flag": "complete"}, {"forwarded": True}, {"flag": "follow_up"}, {}]
    assert out["messages"][4]["from"] is None and out["messages"][4]["received"] is None and out["total"] == 5


@pytest.mark.parametrize("most", [1, 7, 1000])
@pytest.mark.parametrize("offset, limit", [(0, 25), (3, 10), (0, 40), (30, 25), (39, 5), (40, 5), (99, 5)])
def test_the_pages_of_a_windows_list(monkeypatch, most, offset, limit):
    table = Table([mail(n) for n in range(40)], most)
    out = windows(monkeypatch, table).list_messages("Inbox", limit, offset, False)
    assert [m["id"] for m in out["messages"]] == [str(n) for n in range(40)][offset:offset + limit] and out["total"] == 40
    assert table.at <= offset + limit  # nothing is read past the page


def test_a_far_page_is_skipped_to_in_steps(monkeypatch):
    table = Table([mail(n) for n in range(2600)], 5000)
    asked, get = [], table.GetArray
    table.GetArray = lambda n: asked.append(n) or get(n)
    assert [m["id"] for m in windows(monkeypatch, table).list_messages("Inbox", 2, 2500, False)["messages"]] == ["2500", "2501"]
    assert asked == [1000, 1000, 500, 2]


def test_the_text_is_read_only_for_a_preview(monkeypatch):
    for preview in (0, 100):
        table = Table([mail(1, text="Hello")])
        m, = windows(monkeypatch, table).list_messages("Inbox", 5, 0, False, preview)["messages"]
        assert (LISTED["text"] in table.names) == ("preview" in m) == bool(preview) and KEYWORDS in table.names


def test_recipients_that_did_not_fit_are_said_so(monkeypatch):
    long = "; ".join(f"Person Number {n:02}" for n in range(20))[:255]
    m, = windows(monkeypatch, Table([mail(1, to=long)])).list_messages("Inbox", 5, 0, False)["messages"]
    assert m["to"] == "Person Number 00; Person Number 01; Person Number 02; Person Number 03; Person Number 04; ..."
    for to, told_as in (("A" * 200 + "; " + "B" * 53, "A" * 200 + "; ..."),  # the last name is cut
                        ("A" * 200 + "; " + "B" * 52, "A" * 200 + "; " + "B" * 52), ("A" * 255, "A" * 255 + "; ..."),
                        ("Ana \U0001f384; " + "B" * 200 + "; " + "C" * 45, "Ana \U0001f384; " + "B" * 200 + "; ...")):  # an emoji counts for two
        m, = windows(monkeypatch, Table([mail(1, to=to)])).list_messages("Inbox", 5, 0, False)["messages"]
        assert m["to"] == told_as


def test_the_preview_of_windows_is_cut_and_its_quote_still_left_out(monkeypatch):
    text = "Yes, go ahead.\r\n\r\nFrom: Ben Cohen\r\nSent: Monday, December 14, 2026 9:00 AM\r\nTo: " + "; ".join(f"Person Number {n}" for n in range(20))
    for shown, own in ((text[:255], True), (text[:254], False)):  # a shorter one is all there is
        m, = windows(monkeypatch, Table([mail(1, text=shown)])).list_messages("Inbox", 5, 0, False, 100)["messages"]
        assert (m["preview"] == "Yes, go ahead.") == own


def test_half_an_emoji_does_not_spoil_the_answer(monkeypatch):
    m, = windows(monkeypatch, Table([mail(1, subject="S" * 254 + "\ud83c", text="Hi " + "x" * 251 + "\ud83c", to="A" * 254 + "\ud83c")])).list_messages("Inbox", 5, 0, False, 250)["messages"]
    assert m["subject"] == "S" * 254 and m["preview"].startswith("Hi xx") and str(m).encode()
    m, = windows(monkeypatch, Table([mail(1, subject="S" * 252 + "\ud83c")])).list_messages("Inbox", 5, 0, False)["messages"]
    assert m["subject"] == "S" * 252  # Outlook keeps 253 of a subject
    assert whole_text("a \U0001f384 b") == "a \U0001f384 b" and whole_text("\udf84 b\ud83c") == " b"


def test_a_windows_search_keeps_outlooks_order_on_every_page(monkeypatch):
    """The hour the clocks go back is there twice, and a contact in Deleted Items may have no time."""
    def at(n, *time, **more):
        return mail(n, received=dt.datetime(2026, 10, 25, *time) if time else None, **more)
    rows = [at(1), at(2, 1, 55), at(3, 1, 20), at(4, 1, 50), at(5, 1, 10), at(6), at(7, 0, 30)]
    other = [at(8, 1, 52), at(9, 1, 15), at(10, 0, 40)]
    for tables, order in (([rows], "1 2 3 4 5 6 7"), ([rows, other], "1 2 8 3 4 9 5 6 10 7")):
        for size in (1, 2, 3, 4):
            pages = []
            for offset in range(0, 12, size):
                b = windows(monkeypatch, *(Table(list(t)) for t in tables))
                pages += b.search_messages(Criteria(text="x"), "Ana", "subfolders", size, offset)["messages"]
            assert " ".join(m["id"] for m in pages) == order


def test_searching_below_a_calendar_is_refused_too(monkeypatch):
    b = windows(monkeypatch, Table([mail(1)]))
    b._folder("x").DefaultItemType = 1
    with pytest.raises(OutlookError, match="outlook_list_events"):
        b.search_messages(Criteria(text="x"), "Calendar", "subfolders", 5)
    assert b.search_messages(Criteria(text="x"), "Calendar", "store", 5)["count"] == 1  # the rest of that mailbox


def test_posts_are_listed_and_no_mail_is_moved_to_them(monkeypatch):
    for look in (lambda b: b.list_messages("Board", 5, 0, False), lambda b: b.search_messages(Criteria(text="x"), "Board", "folder", 5)):
        b = windows(monkeypatch, Table([mail(1, kind="IPM.Post")]))
        b._folder("x").DefaultItemType = 6
        assert look(b)["messages"][0]["kind"] == "IPM.Post"
    with pytest.raises(OutlookError, match="not a mail folder"):
        b.move_messages(["1"], "Board")


def test_a_windows_search_pages_through_every_folder(monkeypatch):
    def tables():
        return Table([mail(n) for n in range(0, 20, 2)]), Table([]), Table([mail(n, importance=2, attached=True, kind="IPM.Post") for n in range(1, 20, 2)])
    pages = []
    for offset in (0, 7, 14, 21):
        ts = tables()
        out = windows(monkeypatch, *ts).search_messages(Criteria(text="x"), "Ana", "subfolders", 7, offset, 0)
        assert out["total"] == 20 and out["offset"] == offset and out["folders_searched"] == 3 and out["count"] == len(out["messages"])
        assert out["more"] == (offset < 14) and ts[1].sorted is None  # an empty folder takes no more questions
        pages += out["messages"]
    assert [m["id"] for m in pages] == [str(n) for n in range(20)]
    assert pages[0] == {"id": "0", "folder": "Ana/0", "subject": "m0", "from": "Ben Cohen", "received": "2026-12-01T12:00:00", "unread": False, "categories": [],
                        "importance": "normal", "has_attachments": False, "kind": "IPM.Note"}
    assert {k: pages[1][k] for k in ("folder", "importance", "has_attachments", "kind")} == {"folder": "Ana/2", "importance": "high", "has_attachments": True, "kind": "IPM.Post"}


def test_what_windows_is_asked_for():
    to, cc, bcc = (f'"http://schemas.microsoft.com/mapi/proptag/0x0E0{n}001F"' for n in (4, 3, 2))
    assert dasl(Criteria(recipient="O'Neil")) == f"({to} LIKE '%O''Neil%' OR {cc} LIKE '%O''Neil%' OR {bcc} LIKE '%O''Neil%')"
    named = dasl(Criteria(recipient="chen@x.com", names=("Chen Wei",)))
    for field in (to, cc, bcc):
        for test in ("LIKE '%(chen@x.com)%'", "LIKE '%<chen@x.com>%'", "LIKE '%''chen@x.com''%'", "= 'chen@x.com'", "LIKE '%; chen@x.com; %'", "= 'Chen Wei'", "LIKE 'Chen Wei; %'", "LIKE '%; Chen Wei'", "LIKE '%; Chen Wei; %'"):
            assert f"{field} {test}" in named
    assert named.count(" OR ") == 3 * (3 + 4 + 4) - 1 and "'%Chen Wei%'" not in named and "'%chen@x.com%'" not in named  # not "Chen Weiss", nor "wchen@x.com"
    assert dasl(Criteria(recipient="@x.com")) == f"({to} LIKE '%@x.com%' OR {cc} LIKE '%@x.com%' OR {bcc} LIKE '%@x.com%')"
    assert dasl(Criteria(importance="low")) == '"urn:schemas:httpmail:importance" = 0'
    flag = '"http://schemas.microsoft.com/mapi/proptag/0x10900003"'
    assert dasl(Criteria(flag="complete")) == f"{flag} = 1" and dasl(Criteria(flag="follow_up")) == f"{flag} <> 0 AND {flag} <> 1"
    assert [dasl(Criteria(importance=i))[-1] for i in ("low", "normal", "high")] == ["0", "1", "2"]
    assert Criteria().is_empty() and not any(Criteria(**{k: v}).is_empty() for k, v in (("recipient", "x"), ("flag", "complete"), ("importance", "low")))


@pytest.mark.parametrize("kind, says", [(1, "not a mail folder. outlook_list_events"), (2, "outlook_list_contacts"), (3, "outlook_list_tasks"), (4, r"not a mail folder\.$"), (9, r"not a mail folder\.$")])
def test_a_folder_of_something_else_is_not_listed_as_mail(monkeypatch, kind, says):
    monkeypatch.setattr(win, "path_of", lambda f: "Ana/Calendar")
    b = object.__new__(WinBackend)
    b._folder = lambda path: NS(DefaultItemType=kind)  # it has no table to ask for
    with pytest.raises(OutlookError, match=says):
        b.list_messages("Calendar", 5, 0, False)
    with pytest.raises(OutlookError, match=says):
        b.search_messages(Criteria(text="x"), "Calendar", "folder", 5)


def address_book(b, recent=(), known=None, fails=False):
    def recipient(address):
        if fails:
            raise RuntimeError("offline")
        return NS(Resolve=lambda: known is not None, AddressEntry=NS(Name=known))
    b.session = lambda: NS(CreateRecipient=recipient)
    b._recent_recipients = lambda ns: ([{"name": n, "email": e, "group": False} for n, e in recent], None)


@pytest.mark.parametrize("known, recent, fails, names", [
    ("Chen Wei", [("Chen W.", "CHEN@x.com"), ("chen wei", "chen@x.com"), ("Ben", "ben@x.com"), ("Nobody", None)], False, ("Chen Wei", "Chen W.")),
    ("chen@x.com", [("'chen@x.com'", "chen@x.com")], False, ()), (None, [("Chen", "chen@x.com")], False, ("Chen",)), ("Chen Wei", [], True, ()), (None, [], False, ())])
def test_the_names_of_an_address_are_looked_for_and_told(monkeypatch, known, recent, fails, names):
    b = windows(monkeypatch, Table([mail(1)]))
    address_book(b, recent, known, fails)
    out = b.search_messages(Criteria(recipient="chen@x.com"), "Sent Items", "folder", 5)
    assert b.asked == ["@SQL=" + dasl(Criteria(recipient="chen@x.com", names=names))] and out["count"] == 1
    assert all(repr(n) in out["note"] for n in names) if names else "No name is known" in out["note"]


def test_a_name_given_with_an_address_is_looked_for_too(monkeypatch):
    b = windows(monkeypatch, Table([mail(1)]))
    address_book(b, [("chen wei", "chen@x.com")], None)
    b.search_messages(Criteria(recipient="chen@x.com", names=("Chen Wei",)), "Sent Items", "folder", 5)
    assert b.asked == ["@SQL=" + dasl(Criteria(recipient="chen@x.com", names=("Chen Wei",)))]


def test_part_of_an_address_is_said_to_miss_names(monkeypatch):
    b = windows(monkeypatch, Table([mail(1)]))  # no address book to ask
    out = b.search_messages(Criteria(recipient="@x.com"), "Sent Items", "folder", 5)
    assert b.asked == ["@SQL=" + dasl(Criteria(recipient="@x.com"))] and "whole address" in out["note"]


def test_a_name_is_looked_for_as_it_is(monkeypatch):
    b = windows(monkeypatch, Table([mail(1)]))
    out = b.search_messages(Criteria(recipient="Chen"), "Sent Items", "folder", 5)
    assert b.asked == ["@SQL=" + dasl(Criteria(recipient="Chen"))] and "note" not in out


def test_the_properties_are_the_ones_outlook_has():
    assert (win.PR_LAST_VERB[-10:], LISTED["text"][-10:], LISTED["smtp"][-10:]) == ("0x10810003", "0x3FD9001F", "0x5D01001F")


@pytest.mark.parametrize("platform", ["win", pytest.param("mac", marks=mac_only)])
def test_one_message_read_in_full_tells_them(monkeypatch, platform):
    if platform == "win":
        monkeypatch.setattr(win, "path_of", lambda f: "Ana/Inbox")
        b = object.__new__(WinBackend)
        b._item = lambda id: NS(MessageClass="IPM.Note", Sender=None, SenderName="", SenderEmailAddress="", Recipients=[], Attachments=NS(Count=0), Parent=None, Subject="x", Importance=1,
                                Categories="", PropertyAccessor=NS(GetProperty={win.PR_LAST_VERB: 103}.__getitem__), Body="", FlagStatus=2, TaskDueDate=dt.datetime(2027, 1, 5))
    else:
        from appscript import k
        from ms_outlook_mcp.backend.mac import MacBackend
        b, its = object.__new__(MacBackend), {k.replied_to_all: True, k.todo_flag: k.not_completed, k.due_date: dt.datetime(2027, 1, 5)}
        b._folder_path = lambda f: "Ben/Inbox"
        b._message = lambda id: NS(properties=NS(get=lambda: its), folder=NS(get=lambda: 1), to_recipients=None, cc_recipients=None, bcc_recipients=None)
    got = b.get_message("1", "none", 100)
    assert {n: got.get(n) for n in ("replied", "forwarded", "flag", "due")} == {"replied": True, "forwarded": None, "flag": "follow_up", "due": "2027-01-05"}


def test_one_message_tells_its_flag_too():
    def done(verb, flag, due=None):
        return WinBackend._done_with(NS(PropertyAccessor=NS(GetProperty=lambda name: {win.PR_LAST_VERB: verb}[name]), FlagStatus=flag, TaskDueDate=due))
    assert done(102, 2, dt.datetime(2027, 1, 5)) == {"replied": True, "flag": "follow_up", "due": "2027-01-05"}
    assert done(104, 1, dt.datetime(2027, 1, 5)) == {"forwarded": True, "flag": "complete"} and done(None, 0, dt.datetime(4501, 1, 1)) == {}
    assert WinBackend._done_with(NS()) == {}  # a post has neither, and an unread property is an error


# -- the Mac ----------------------------------------------------------------------
def mac_folder(n=30):
    """n messages of test_mac_mail; the third has everything there is to tell."""
    from appscript import k
    from test_mac_mail import folder_of
    asked: list = []
    rows, cats = folder_of(n, asked)

    def person(name, address):
        return {k.name: name, k.address: address}
    rows[2].update(priority=k.priority_high, todo_flag=k.not_completed, due_date=dt.datetime(2027, 1, 5), replied_to=True, forwarded=True, plain_text_content="Hello\r there",
                   to_recipients=[person("Ana Ruiz", "ana@x.com"), person(k.missing_value, "eve@y.com")], cc_recipients=[person("'Chen@X.com'", "/o=x/cn=chen")], attachments=[1])
    rows[3].update(priority=k.priority_low, todo_flag=k.completed, due_date=dt.datetime(2027, 1, 5), replied_to_all=True, bcc_recipients=[person("Dana", "dana@x.com")])
    return rows, cats, asked


TOLD = {"importance": "high", "has_attachments": True, "email": "p2@example.com", "to": "Ana Ruiz; eve@y.com", "preview": "Hello there", "replied": True, "forwarded": True,
        "flag": "follow_up", "due": "2027-01-05"}


@mac_only
def test_a_mac_list_and_search_tell_the_same():
    from test_mac_mail import backend
    rows, cats, asked = mac_folder()
    b = backend(rows, cats, asked)
    listed = b.list_messages("Inbox", 25, 0, False, 100)["messages"]
    found = b.search_messages(Criteria(since=dt.datetime(2020, 1, 1)), "Inbox", "folder", 5, 0, 100)["messages"]  # one by one
    many = b.search_messages(Criteria(since=dt.datetime(2020, 1, 1)), "Inbox", "folder", 25, 0, 100)["messages"]  # by their places
    assert [{k: v for k, v in m.items() if k != "folder"} for m in found] == listed[:5] and [{k: v for k, v in m.items() if k != "folder"} for m in many] == listed
    assert {k: v for k, v in listed[2].items() if k in TOLD} == TOLD
    assert {k: v for k, v in listed[3].items() if k not in PLAIN} == {"importance": "low", "email": "p3@example.com", "replied": True, "flag": "complete"}
    assert set(listed[4]) - set(PLAIN) == {"email"} and "preview" not in b.list_messages("Inbox", 5, 0, False, 0)["messages"][2]


@mac_only
def test_texts_are_read_only_of_the_messages_on_the_page():
    from test_mac_mail import backend
    rows, cats, asked = mac_folder(400)
    b = backend(rows, cats, asked)
    asked.clear()
    b.list_messages("Inbox", 25, 0, False)
    assert "part plain_text_content" not in asked
    asked.clear()
    b.list_messages("Inbox", 4, 0, True, 100)  # every third is unread: one stretch, four texts
    assert asked.count("part subject") == 1 and asked.count("part plain_text_content") == 4


@mac_only
@pytest.mark.parametrize("criteria, places", [
    ({"recipient": "ana r"}, [2]), ({"recipient": "EVE@y.com"}, [2]), ({"recipient": "Chen"}, [2]), ({"recipient": "dana@x"}, [3]), ({"recipient": "ana@x.com"}, [2]), ({"recipient": "ANA@X.com"}, [2]), ({"recipient": "chen@x.com"}, [2]), ({"recipient": "@x.com"}, [2, 3]), ({"recipient": "x.com"}, [2, 3]),
    ({"recipient": "p2@example.com"}, []), ({"flag": "follow_up"}, [2]), ({"flag": "complete"}, [3]), ({"importance": "high"}, [2]), ({"importance": "low"}, [3]),
    ({"importance": "normal", "since": dt.datetime(2026, 12, 1, 7)}, [0, 1, 4, 5]), ({"recipient": "x.com", "flag": "complete"}, [3])])
def test_what_a_mac_search_finds(criteria, places):
    from test_mac_mail import backend
    rows, cats, asked = mac_folder()
    out = backend(rows, cats, asked).search_messages(Criteria(**criteria), "Inbox", "folder", 25)
    assert [int(m["id"]) - 1000 for m in out["messages"]] == places and out["total"] == len(places)


@mac_only
def test_the_pages_of_a_mac_search():
    from test_mac_mail import backend
    rows, cats, asked = mac_folder(130)
    b, pages = backend(rows, cats, asked), []
    for offset in range(0, 130, 30):  # the last has no time, and is found last
        out = b.search_messages(Criteria(unread_only=False, sender="p"), "Inbox", "folder", 30, offset)
        assert out["total"] == 130 and out["offset"] == offset and out["more"] == (offset < 120) and out["count"] == min(30, 130 - offset)
        pages += out["messages"]
    assert [int(m["id"]) for m in pages] == [r["id"] for r in rows]
    beyond = b.search_messages(Criteria(sender="p"), "Inbox", "folder", 30, 130)
    assert beyond["messages"] == [] and not beyond["more"] and beyond["total"] == 130


@mac_only
@pytest.mark.parametrize("change", [None, "arrives", "leaves", "arrives and leaves", "one near the end goes", "another takes its place"])
@pytest.mark.parametrize("when", ["id", "time_received"])
def test_unread_ones_far_apart_are_read_one_by_one(change, when):
    from test_mac_mail import NOON, backend
    rows, cats, asked = mac_folder(3000)
    del rows[641 if change == "one near the end goes" else 3000:]
    for n, r in enumerate(rows):
        r["is_read"] = n % 40 != 0 and n not in (3, 4, 5, 6)

    def between(prop):  # once the ids of all are read, or just before
        seen.append(prop)
        if change and prop == when and seen.count(prop) == (1 if when == "id" else 2):
            if "arrives" in change:
                rows.insert(0, {**rows[1], "id": 1, "is_read": False, "time_received": NOON + dt.timedelta(hours=1)})
            if "leaves" in change:
                del rows[41 if len(rows) > 3000 else 40]
            if change == "one near the end goes":
                rows[610:] = rows[611:]
            if change == "another takes its place":
                rows[40] = {**rows[40], "id": 1, "time_received": NOON - dt.timedelta(hours=81, minutes=30)}
    seen: list = []
    out = backend(rows, cats, asked, between).list_messages("Inbox", 21, 0, True)
    unread = sorted((r for r in rows if not r["is_read"]), key=lambda r: r["time_received"], reverse=True)
    assert [int(m["id"]) for m in out["messages"]] == [r["id"] for r in unread][:21] and all(m["unread"] for m in out["messages"])
    assert max(a.count("part") for a in asked) <= 1 and asked.count("part subject") <= 4 and asked.count("one properties") >= 14


@mac_only
def test_other_criteria_cost_no_second_look_for_the_words():
    from test_mac_mail import backend
    rows, cats, asked = mac_folder(200)
    rows[5].update(to_recipients=rows[2]["to_recipients"])
    out = backend(rows, cats, asked).search_messages(Criteria(subject="Q4", recipient="Ana", sender="p", importance="normal", flag=None), "Inbox", "folder", 5)
    assert [m["id"] for m in out["messages"]] == ["1005"] and out["total"] == 1
    assert asked.count("test") == 1 and asked.count("all id") == 3 and asked.count("all time_received") == 1


@mac_only
@pytest.mark.parametrize("change", ["leaves", "arrives"])
def test_mail_that_comes_or_goes_once_the_words_were_found(change):
    from test_mac_mail import backend
    rows, cats, asked = mac_folder(40)
    new = {**rows[10], "id": 1}

    def between(prop):  # the times are read last of what the words found
        if prop == "time_received" and len(rows) == 40:
            rows.insert(0, new) if change == "arrives" else rows.pop(5)
    out = backend(rows, cats, asked, between).search_messages(Criteria(subject="Q4", sender="p"), "Inbox", "folder", 5)
    assert [int(m["id"]) - 1000 for m in out["messages"]] == ([0, 5, 10, 15, 20] if change == "arrives" else [0, 10, 15, 20, 25])


@mac_only
def test_messages_far_apart_are_read_one_by_one():
    from test_mac_mail import backend
    rows, cats, asked = mac_folder(6000)
    for n in (*range(30), 3000, 5500):
        rows[n]["subject"] = "Q4"
    for r in rows:
        r["subject"] = "Q4" if r["subject"] == "Q4" else "x"
    out = backend(rows, cats, asked).search_messages(Criteria(subject="Q4"), "Inbox", "folder", 32)
    assert [int(m["id"]) - 1000 for m in out["messages"]] == [*range(30), 3000, 5500] and asked.count("one properties") == 2 and asked.count("part subject") == 1


@mac_only
@pytest.mark.parametrize("when", ["id", "subject"])
def test_mail_that_arrives_while_many_are_read(when):
    from test_mac_mail import NOON, backend
    rows, cats, asked = mac_folder(60)
    seen = []

    def between(prop):  # after what matches was found
        seen.append(prop)
        if prop == when and seen.count("id") == (3 if when == "id" else 4) and len(rows) == 60:
            rows.insert(0, {**rows[1], "id": 1, "time_received": NOON + dt.timedelta(hours=1)})
    out = backend(rows, cats, asked, between).search_messages(Criteria(since=dt.datetime(2020, 1, 1)), "Inbox", "folder", 40)
    assert len(rows) == 61 and [(m["id"], m["subject"]) for m in out["messages"]] == [(str(r["id"]), r["subject"]) for r in rows[1:41]]


# -- the tools ------------------------------------------------------------------
def test_the_tools_pass_on_what_was_asked(monkeypatch):
    from ms_outlook_mcp import tools
    asked = []
    monkeypatch.setattr(tools.be, "backend", lambda: NS(search_messages=lambda *a: asked.append(a) or {"messages": []}, list_messages=lambda *a: asked.append(a) or {"messages": []}))
    tools.list_messages(tools.ListMessages(folder="Inbox", preview_chars=0))
    tools.search_messages(tools.SearchMessages(recipient=" Chen ", flag="follow_up", importance="high", limit=5, offset=10, preview_chars=50))
    tools.search_messages(tools.SearchMessages(recipient='"Chen Wei" <chen@x.com>'))
    assert asked.pop() == (Criteria(recipient="chen@x.com", names=("Chen Wei",)), "Inbox", "folder", 25, 0, 100)
    assert asked == [("Inbox", 25, 0, False, 0), (Criteria(recipient="Chen", flag="follow_up", importance="high"), "Inbox", "folder", 5, 10, 50)]
    for alone in ({"recipient": "Chen"}, {"flag": "complete"}, {"importance": "low"}):
        tools.search_messages(tools.SearchMessages(**alone))
    with pytest.raises(OutlookError, match="recipient.*flag or importance"):
        tools.search_messages(tools.SearchMessages(recipient="  "))
