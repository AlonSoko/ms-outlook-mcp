"""Outlook for Mac: big folders, moving messages and recipients, on stand-ins."""

import datetime as dt
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import is_address, parse_recipient
from ms_outlook_mcp.errors import OutlookError


def test_one_recipient_with_a_name():
    assert parse_recipient("Ana Ruiz <ana@example.com>") == ("Ana Ruiz", "ana@example.com")
    assert parse_recipient('"Cohen, Ben" <ben@example.com> ') == ("Cohen, Ben", "ben@example.com")
    assert parse_recipient('ד"ר לוי <levi@example.com>') == ('ד"ר לוי', "levi@example.com")
    assert parse_recipient('"ד"ר לוי" <levi@example.com>') == ('ד"ר לוי', "levi@example.com")
    assert parse_recipient('Dan "The Man" <dan@example.com>') == ('Dan "The Man"', "dan@example.com")
    assert parse_recipient("<a@example.com>") == (None, "a@example.com")
    assert parse_recipient('"" <a@example.com>') == (None, "a@example.com")
    for several in ("Ana <a@example.com, b@example.com>", "<a@example.com; b@example.com>", "Ana <a@example.com, Bob>"):
        assert parse_recipient(several) == (None, several)
    assert parse_recipient('Ana <"a@b"@example.com>') == ("Ana", '"a@b"@example.com') and parse_recipient("Ana </o=Org/cn=ana>") == ("Ana", "/o=Org/cn=ana")
    assert parse_recipient('"Ben" and "Dana" <a@example.com>') == ('"Ben" and "Dana"', "a@example.com")
    assert parse_recipient('"ד"ר לוי" <a@example.com>') == ('ד"ר לוי', "a@example.com")
    assert parse_recipient('"Cohen, Ben <ben@example.com>') == ("Cohen, Ben", "ben@example.com") == parse_recipient('Cohen, Ben" <ben@example.com>')
    for text in ("a@example.com", "Ana Ruiz", "Ana <a@example.com> and Ben <b@example.com>", "a@example.com b@example.com"):
        assert parse_recipient(text) == (None, text)


def test_what_is_one_address():
    assert is_address("ana.ruiz+x@mail.example.com") and is_address("דנה@example.com") and is_address('"ana ruiz"@example.com')
    for text in ("", None, "Ana", "a@", "@b", "a@b, c@d", "a@b;c@d", "a@b c@d", "<a@b>", "Ana <a@b>", "a@b@c", "Meet @ noon", '"a"b@c', '"Ana" <a@b>'):
        assert not is_address(text), text


def test_people_of_meetings_come_one_in_each_entry_too():
    from pydantic import ValidationError

    from ms_outlook_mcp import tools as t
    two, both = ["a@example.com; Cohen, Ben"], ["a@example.com", "Cohen, Ben"]
    at = {"start": "2026-12-28T09:00", "end": "2026-12-28T10:00"}
    e = t.CreateEvent(subject="x", **at, attendees=two, optional_attendees=two)
    u = t.UpdateEvent(id="1", add_attendees=two, remove_attendees=two)
    assert e.attendees == e.optional_attendees == u.add_attendees == u.remove_attendees == both
    for name in ("outlook_get_free_busy", "outlook_find_time"):
        model = t.TOOLS[name].params
        given = {"duration_minutes": 30} if name == "outlook_find_time" else {}
        assert model(people=two, **at, **given).people == both
        for wrong in ([], [" ; "], "a@example.com", [1], ["; ".join(f"p{i}@example.com" for i in range(21))]):
            with pytest.raises(ValidationError):
                model(people=wrong, **at, **given)


def test_an_entry_with_several_recipients_becomes_several():
    from ms_outlook_mcp.tools import CreateDraft, Forward, UpdateDraft
    entry = "Ana Ruiz <ana@example.com>, ben@example.com; Dana Levi"
    three = ["Ana Ruiz <ana@example.com>", "ben@example.com", "Dana Levi"]
    p = CreateDraft(to=[entry, "x@example.com"], cc=[entry], bcc=["Cohen, Ben", "Cohen, Ben <ben@example.com>"])
    assert (p.to, p.cc, p.bcc) == ([*three, "x@example.com"], three, ["Cohen, Ben", "Cohen, Ben <ben@example.com>"])
    assert Forward(id="1", to=[entry], cc=[entry]).to == three == Forward(id="1", to=["x"], cc=[entry]).cc
    for one in ('"Levi; Dana" <dana@example.com>', '"Cohen, ben@old.example" <ben@example.com>', "Sales @Work, Ltd <s@example.com>", 'ד"ר לוי <levi@example.com>',
                "/o=Org/ou=Site/cn=ana", '"@Home; a, b" <h@example.com>'):
        assert CreateDraft(to=[one]).to == [one]
        assert CreateDraft(to=[f"{one}; x@example.com", f"y@example.com, {one}"]).to == [one, "x@example.com", "y@example.com", one]
    for empty in ("", " ", " ; "):
        for model, given in ((CreateDraft, {}), (UpdateDraft, {"id": "1"}), (Forward, {"id": "1"})):
            with pytest.raises(ValueError, match="an entry is empty"):
                model(**given, to=["a@example.com", empty])
    u = UpdateDraft(id="1", to=[entry], cc=[], bcc=[entry])
    assert (u.to, u.cc, u.bcc) == (three, [], three) and UpdateDraft(id="1").to is None


mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")


class Gone(Exception):
    def __init__(self, number):
        super().__init__(f"OSERROR: {number}")
        self.errornumber = number


class Prop:
    def __init__(self, get):
        self.get = get


class Category:
    def __init__(self, name, asked):
        self.name = Prop(lambda: asked.append("a category's name") or name)


class Messages:
    """Outlook's messages of a folder: properties of all of them, of a range
    (counted from 1, its last one included) or of those a test finds. Each
    question looks them up anew."""

    def __init__(self, rows, asked, between=None, whole=True):
        self.rows, self.asked, self.between, self.whole = rows, asked, between, whole

    def __getitem__(self, at):
        if isinstance(at, slice):
            def part():
                if at.stop > len(self.rows()):
                    raise Gone(-1719)
                return self.rows()[at.start - 1:at.stop]
            return Messages(part, self.asked, self.between, False)
        self.asked.append("test")
        self.asked.append(repr(at))
        return Messages(lambda: [r for r in self.rows() if "Q4" in r["subject"]], self.asked, self.between)

    def __getattr__(self, prop):
        def get():
            self.asked.append(("all " if self.whole else "part ") + prop)
            values = [r[prop] for r in self.rows()]
            if self.between:
                self.between(prop)
            return values
        return NS(email_address=Prop(get)) if prop.endswith("_recipients") else Prop(get)


NOON = dt.datetime(2026, 12, 1, 12)


def plain():
    """What every message has, and most have nothing in."""
    from appscript import k
    return {"priority": k.priority_normal, "todo_flag": k.not_flagged, "due_date": k.missing_value, "replied_to": False, "replied_to_all": False,
            "forwarded": False, "plain_text_content": k.missing_value, "to_recipients": [], "cc_recipients": [], "bcc_recipients": []}


def folder_of(n, asked):
    """n messages, newest first as Outlook gives them: every third unread, every
    second in a category, the last without a time."""
    from appscript import k
    red, blue = Category("Red", asked), Category("Blue", asked)
    rows = [{"id": 1000 + i, "subject": f"{'Q4' if i % 5 == 0 else 'Hello'} {i}", "sender": {k.name: f"P{i}", k.address: f"p{i}@example.com"},
             "time_received": NOON - dt.timedelta(hours=i), "is_read": i % 3 != 0, "category": [red, blue][: i % 2 + (i % 4 == 1)],
             "attachments": [1] if i % 10 == 0 else [], **plain()} for i in range(n)]
    if n:
        rows[-1]["time_received"] = k.missing_value
    return rows, [red, blue]


def program(rows, cats, asked):
    """Outlook itself, where a message is looked up by its id."""
    class One:
        def __init__(self, i):
            self.i = i

        def __getattr__(self, prop):
            def get():
                asked.append("one " + prop)
                row = next((r for r in rows() if r["id"] == self.i), None)
                if row is None:
                    raise Gone(-1728)
                if prop == "properties":
                    from appscript import k
                    return {getattr(k, name): v for name, v in row.items()}
                return row.get(prop, 7) if prop == "folder" else row[prop]
            return NS(id=Prop(get)) if prop == "folder" else NS(email_address=Prop(get)) if prop.endswith("_recipients") else Prop(get)

    class App:
        messages = type("All", (), {"ID": staticmethod(One)})()

        class categories:
            get = staticmethod(lambda: asked.append("categories") or cats)
            name = Prop(lambda: ["Red", "Blue"])
    return App


def backend(rows, cats, asked, between=None):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    app = program(lambda: rows, cats, asked)
    folder = type("F", (), {"id": Prop(lambda: 7), "messages": Messages(lambda: rows, asked, between)})()
    b = object.__new__(MacBackend)
    b.app = lambda: app
    b._folder = lambda path: (None, folder)
    b._folder_path = lambda f: "Ben/Inbox"
    return b


@mac_only
def test_a_page_of_a_big_folder_takes_few_questions():
    asked = []
    rows, cats = folder_of(10000, asked)
    out = backend(rows, cats, asked).list_messages("Inbox", 25, 50, False)
    assert out["total"] == 10000 and [m["id"] for m in out["messages"]] == [str(1050 + i) for i in range(25)]
    assert out["messages"][0] == {"id": "1050", "subject": "Q4 50", "from": "P50", "received": "2026-11-29T10:00:00", "unread": False, "categories": [],
                                  "has_attachments": True, "email": "p50@example.com"}
    assert out["messages"][3]["categories"] == ["Red", "Blue"] and out["messages"][1]["unread"]
    assert [a for a in asked if a.startswith("all")] == ["all time_received"] and len(asked) <= 18


@mac_only
def test_unread_ones_and_the_ends_of_a_folder():
    asked = []
    rows, cats = folder_of(1000, asked)
    b = backend(rows, cats, asked)
    out = b.list_messages("Inbox", 25, 300, True)
    assert out["total"] == 334 and [m["id"] for m in out["messages"]] == [str(1900 + 3 * i) for i in range(25)] and all(m["unread"] for m in out["messages"])
    assert sorted(a for a in asked if a.startswith("all")) == ["all is_read", "all time_received", "all time_received"] and len(asked) <= 20
    last = b.list_messages("Inbox", 25, 990, False)["messages"]
    assert [m["id"] for m in last] == [str(1990 + i) for i in range(10)] and last[-1]["received"] is None
    assert b.list_messages("Inbox", 25, 1000, False) == {"folder": "Ben/Inbox", "total": 1000, "offset": 1000, "messages": []}
    assert backend([], cats, asked).list_messages("Inbox", 25, 0, False)["messages"] == []


@mac_only
def test_a_message_without_a_time_comes_last_wherever_outlook_has_it():
    asked = []
    rows, cats = folder_of(400, asked)
    rows.insert(0, rows.pop())  # and far from the rest of its page
    ids = [m["id"] for m in backend(rows, cats, asked).list_messages("Inbox", 5, 395, False)["messages"]]
    assert ids == ["1395", "1396", "1397", "1398", "1399"]
    assert [m["id"] for m in backend(rows, cats, asked).list_messages("Inbox", 2, 0, False)["messages"]] == ["1000", "1001"]


@mac_only
@pytest.mark.parametrize("when", ["time_received", "subject", "is_read"])
@pytest.mark.parametrize("change", ["arrives", "leaves", "all leave"])
def test_mail_that_arrives_or_leaves_while_a_page_is_read(when, change):
    from appscript import k
    asked, left = [], [1]
    rows, cats = folder_of(50, asked)

    def between(prop):
        if prop == when and left:
            left.pop()
            if change == "arrives":
                rows.insert(0, {"id": 1, "subject": "New", "sender": {k.name: "N"}, "time_received": NOON + dt.timedelta(hours=1), "is_read": False, "category": [], "attachments": [], **plain()})
            else:
                del rows[0:1 if change == "leaves" else 50]
    out = backend(rows, cats, asked, between).list_messages("Inbox", 50, 0, False)
    assert out["total"] == len(rows) and [(m["id"], m["subject"], m["unread"]) for m in out["messages"]] == [(str(r["id"]), r["subject"], not r["is_read"]) for r in rows[:50]]


@mac_only
def test_mail_that_leaves_between_the_times_and_the_unread_marks():
    asked, left = [], [1]
    rows, cats = folder_of(50, asked)

    def between(prop):
        if prop == "time_received" and left:
            left.pop()
            del rows[0]
    out = backend(rows, cats, asked, between).list_messages("Inbox", 50, 0, True)
    assert [m["id"] for m in out["messages"]] == [str(r["id"]) for r in rows if not r["is_read"]] and out["total"] == len(out["messages"]) == 16


@mac_only
def test_one_comes_and_one_goes_between_the_times_and_the_unread_marks():
    asked, left = [], [1]
    rows, cats = folder_of(400, asked)

    def between(prop):  # the count stays, but each unread mark is another message's
        if prop == "time_received" and left:
            left.pop()
            del rows[390]
            rows.insert(0, {**rows[1], "id": 1, "time_received": NOON + dt.timedelta(hours=1)})
    out = backend(rows, cats, asked, between).list_messages("Inbox", 5, 0, True)
    assert [m["id"] for m in out["messages"]] == [str(r["id"]) for r in rows if not r["is_read"]][:5] and out["total"] == sum(not r["is_read"] for r in rows)


@mac_only
def test_mail_that_is_read_after_the_unread_marks_were_asked_for():
    asked, left = [], [1]
    rows, cats = folder_of(50, asked)

    def between(prop):
        if prop == "is_read" and left:
            left.pop()
            rows[3]["is_read"] = True
    out = backend(rows, cats, asked, between).list_messages("Inbox", 5, 0, True)
    assert [m["id"] for m in out["messages"]] == ["1000", "1006", "1009", "1012", "1015"] and all(m["unread"] for m in out["messages"])


@mac_only
@pytest.mark.parametrize("change", ["one goes", "one comes and one goes"])
def test_drafts_which_have_no_time_are_told_apart_by_their_ids(change):
    from appscript import k
    asked, left = [], [1]
    rows, cats = folder_of(60, asked)
    for r in rows:
        r["time_received"] = k.missing_value

    def between(prop):  # the first question after the times, or after the ids
        if left and prop == ("time_received" if change == "one goes" else "id"):
            left.pop()
            del rows[2]
            if change != "one goes":
                rows.insert(0, {**rows[0], "id": 1})
    out = backend(rows, cats, asked, between).list_messages("Drafts", 5, 0, False)
    assert out["total"] == len(rows) and [m["id"] for m in out["messages"]] == [str(r["id"]) for r in rows[:5]]
    assert asked.count("all time_received") == 2 and not left  # it was read again


def test_places_far_apart_are_read_apart():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import _spans
    assert _spans([]) == [] and _spans([4]) == [(4, 5)]
    assert _spans([0, 1, 5, 11, 5000]) == [(0, 12), (5000, 5001)] and _spans([0, 7, 14]) == [(0, 1), (7, 8), (14, 15)]


@mac_only
def test_a_folder_that_never_stands_still_is_an_error():
    asked = []
    rows, cats = folder_of(50, asked)
    b = backend(rows, cats, asked, lambda prop: rows.pop(0) if prop == "subject" else None)
    with pytest.raises(OutlookError, match="kept changing"):
        b.list_messages("Inbox", 5, 0, False)


@mac_only
def test_another_error_of_outlook_is_passed_on():
    asked = []
    rows, cats = folder_of(50, asked)

    def slow(prop):
        if prop == "subject":
            raise Gone(-1712)
    with pytest.raises(Gone, match="-1712"):
        backend(rows, cats, asked, slow).list_messages("Inbox", 5, 0, False)


def search(rows, cats, asked, limit=5, **criteria):
    from ms_outlook_mcp.search import Criteria
    asked.clear()
    return backend(rows, cats, asked).search_messages(Criteria(**criteria), "Inbox", "folder", limit)


@mac_only
def test_a_search_reads_only_what_it_needs():
    asked = []
    rows, cats = folder_of(2000, asked)
    ids = lambda out: [int(m["id"]) - 1000 for m in out["messages"]]  # noqa: E731
    out = search(rows, cats, asked, subject="Q4")
    assert ids(out) == [0, 5, 10, 15, 20] and out["count"] == 5 and out["more"] and out["messages"][1] == {
        "id": "1005", "folder": "Ben/Inbox", "subject": "Q4 5", "from": "P5", "received": "2026-12-01T07:00:00", "unread": False, "categories": ["Red", "Blue"], "email": "p5@example.com"}
    assert asked.count("test") == 1 and len([a for a in asked if a.startswith("all")]) == 2 and len(asked) == 5 + 5 * 4
    out = search(rows, cats, asked, since=NOON - dt.timedelta(hours=9), until=NOON - dt.timedelta(hours=2), unread_only=True)
    assert ids(out) == [3, 6, 9] and not out["more"] and "test" not in asked  # `until` itself is out, `since` in
    assert ids(search(rows, cats, asked, since=NOON - dt.timedelta(hours=9), until=NOON - dt.timedelta(hours=3), unread_only=True)) == [6, 9]
    assert ids(search(rows, cats, asked, sender="P7@")) == [7]
    assert ids(search(rows, cats, asked, category="Blue")) == [1, 5, 9, 13, 17] and asked.count("categories") == 1 and "a category's name" not in asked
    assert ids(search(rows, cats, asked, has_attachments=True, category="Red")) == []
    assert ids(search(rows, cats, asked, has_attachments=True, unread_only=True)) == [0, 30, 60, 90, 120]
    assert ids(search(rows, cats, asked, limit=2, sender="P1999@")) == [1999]
    assert ids(search(rows, cats, asked, sender="P1999@", since=dt.datetime(2020, 1, 1))) == []  # it has no time


@mac_only
def test_a_message_that_goes_away_during_a_search_is_left_out():
    from ms_outlook_mcp.search import Criteria
    asked = []
    rows, cats = folder_of(20, asked)

    def between(prop):
        if prop == "time_received":
            rows[:] = [r for r in rows if r["id"] != 1005]
    out = backend(rows, cats, asked, between).search_messages(Criteria(subject="Q4", unread_only=False), "Inbox", "folder", 5)
    assert [m["id"] for m in out["messages"]] == ["1000", "1010", "1015"] and out["count"] == 3


@mac_only
def test_the_place_of_a_message_that_went_is_filled_from_another_folder():
    from ms_outlook_mcp.search import Criteria
    asked = []
    rows, cats = folder_of(35, asked)
    for r in rows[25:]:
        r["folder"] = 8
    archive = type("F", (), {"id": Prop(lambda: 8), "messages": Messages(lambda: [r for r in rows if r["id"] >= 1025], asked)})()

    def between(prop):  # it was found, and is gone when it is read
        if prop == "time_received":
            gone.append(1)
            rows[1]["subject"], rows[10]["folder"] = "x", 8  # and this one was moved
            rows[:] = [r for r in rows if r["id"] != 1005]
    gone: list = []
    inbox = type("F", (), {"id": Prop(lambda: 7), "messages": Messages(lambda: [r for r in rows if r["id"] < 1025], asked, between)})()
    b = backend(rows, cats, asked)
    b._folder, b._all_folders = lambda path: (None, inbox), lambda start: [inbox, archive]
    b._folder_path = lambda f: asked.append("a path") or ("Ben/Inbox" if f is inbox else "Ben/Archive")
    out = b.search_messages(Criteria(subject="Q4"), "Inbox", "subfolders", 5)
    assert gone and [(m["id"], m["folder"][4:]) for m in out["messages"]] == [
        ("1000", "Inbox"), ("1015", "Inbox"), ("1020", "Inbox"), ("1025", "Archive"), ("1030", "Archive")]
    assert asked.count("a path") == 2 and not out["more"]


@mac_only
def test_what_outlook_itself_is_asked_to_test():
    asked = []
    rows, cats = folder_of(20, asked)
    since, until = NOON - dt.timedelta(hours=9), NOON - dt.timedelta(hours=2)
    search(rows, cats, asked, text="Q4", subject="Q", since=since, until=until, unread_only=True)
    assert asked[1] == ("(((((its.subject.contains('Q4')).OR(its.plain_text_content.contains('Q4'))).AND(its.subject.contains('Q')))"
                        f".AND(its.time_received >= {since!r})).AND(its.time_received < {until!r})).AND(its.is_read == False)")


@mac_only
def test_a_long_answer_is_read_by_the_folder_not_message_by_message():
    asked = []
    rows, cats = folder_of(2000, asked)
    out = search(rows, cats, asked, limit=300, unread_only=True)
    assert out["count"] == 300 and out["more"] and not [a for a in asked if a.startswith("one")] and len(asked) == 21
    assert out["messages"][7] == {"id": "1021", "folder": "Ben/Inbox", "subject": "Hello 21", "from": "P21", "received": "2026-11-30T15:00:00", "unread": True, "categories": ["Red", "Blue"], "email": "p21@example.com"}
    out = search(rows, cats, asked, limit=300, subject="Q4")
    assert out["count"] == 300 and [m["id"] for m in out["messages"]][-1] == "2495" and not [a for a in asked if a.startswith("one")]


@mac_only
def test_a_message_that_is_there_but_cannot_be_read_is_an_error():
    asked = []
    rows, cats = folder_of(20, asked)
    b = backend(rows, cats, asked)
    from ms_outlook_mcp.search import Criteria
    b._columns = lambda ref, *props, sure=True: ([r["id"] for r in rows], [r["time_received"] for r in rows])
    whole = b.app().messages.ID

    class Bad:
        def __init__(self, i):
            self.m = whole(i)

        def __getattr__(self, prop):
            return Prop(lambda: (_ for _ in ()).throw(Gone(-1728))) if prop == "properties" else getattr(self.m, prop)
    b.app().messages = type("All", (), {"ID": staticmethod(Bad)})()
    with pytest.raises(Gone):
        b.search_messages(Criteria(subject="Q4"), "Inbox", "folder", 5)


class Dest:
    def __init__(self, ids, asked):
        self.ids = ids
        self.messages = type("M", (), {"id": Prop(lambda: asked.append("all ids") or list(ids))})()
        self.id = Prop(lambda: 7)
        self.account = account("Ben")


def account(id):
    return Prop(lambda: type("Acct", (), {"id": Prop(lambda: id)})())


def mover(where, renumber, asked, arriving=(), meanwhile=(), other="Eve"):
    """`where`: {message id: folder id}; ids in `renumber` get a new one when
    moved, as they come from the `other` account. Mail comes in at once after a
    move (`arriving`), or before the next one (`meanwhile`)."""
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    dest, arriving, meanwhile = Dest([i for i, f in where.items() if f == 7], asked), list(arriving), list(meanwhile)

    class One:
        def __init__(self, i):
            self.i = i
            self.subject = Prop(lambda: self.there() and "x")
            self.folder = Prop(lambda: type("F", (), {"id": Prop(self.there), "account": account(other if i in renumber else "Ben")})())
            if meanwhile and any(new in where for new in renumber.values()) and i in where and i in renumber:
                dest.ids.append(meanwhile.pop())

        def there(self):
            if self.i not in where:
                raise Gone(-1728)
            return where[self.i]

        def move(self, to):
            new = renumber.get(self.i, self.i)
            del where[self.i]
            where[new] = 7
            to.ids.append(new)
            if arriving:
                to.ids.append(arriving.pop())
    b = object.__new__(MacBackend)
    b.app = lambda: type("App", (), {"messages": type("A", (), {"ID": staticmethod(One)})()})()
    b._mail_folder = lambda path: (None, dest)
    b._folder_path = lambda f: "Ben/Done"
    return b


@mac_only
def test_moving_many_reads_a_big_folder_once():
    asked = []
    b = mover({**{i: 1 for i in range(1, 41)}, 99: 7}, {}, asked)
    out = b.move_messages([str(i) for i in range(1, 41)] + ["99", "500"], "Done")
    assert [r["new_id"] for r in out["results"]] == [str(i) for i in range(1, 41)] + ["99"] and out["results"][-1]["note"] == "already there"
    assert out["failed"][0]["id"] == "500" and asked == ["all ids"] and out["folder"] == "Ben/Done"
    assert {r.get("from_folder") for r in out["results"]} == {"Ben/Done", None}  # (every folder here has that path); not of the one already there


@mac_only
def test_moving_that_changes_the_ids_finds_the_new_ones():
    asked = []
    b = mover({1: 1, 2: 1, 3: 1, 4: 1, 50: 7}, {1: 101, 3: 103, 4: 104}, asked)
    out = b.move_messages(["1", "2", "3", "4"], "Done")
    assert [r["new_id"] for r in out["results"]] == ["101", "2", "103", "104"] and len(asked) == 7
    out = mover({1: 1, 2: 1}, {1: 101, 2: 102}, asked, arriving=[900]).move_messages(["1", "2"], "Done")
    assert [r["new_id"] for r in out["results"]] == [None, "102"] and "could not be told apart" in out["results"][0]["note"]
    assert out["from_folder"] == "Ben/Done" and "from_folder" not in out["results"][0]
    out = mover({1: 1, 2: 1, 3: 1}, {1: 101, 2: 102, 3: 103}, asked, meanwhile=[900, 901]).move_messages(["1", "2", "3"], "Done")
    assert [r["new_id"] for r in out["results"]] == ["101", "102", "103"]
    b = mover({1: 1, 2: 1, 3: 1}, {1: 101, 2: 102, 3: 103}, asked, meanwhile=[900, 901], other="Ben")  # as out of "Temporary Items"
    assert [r["new_id"] for r in b.move_messages(["1", "2", "3"], "Done")["results"]] == ["101", "102", "103"]


@mac_only
def test_nothing_is_moved_when_outlook_does_not_say_whose_folder_it_is():
    where = {1: 1, 2: 1, 3: 1}
    b = mover(where, {2: 102}, [])
    whole = b._account_id
    calls = iter([1, 0])  # the folder's, and the second message's
    b._account_id = lambda f: whole(f) if next(calls) else whole(type("F", (), {"account": Prop(lambda: (_ for _ in ()).throw(Gone(-1712)))})())
    out = b.move_messages(["1", "2", "3"], "Done")
    assert [f["id"] for f in out["failed"]] == ["2", "3"] and where == {1: 7, 2: 1, 3: 1}


@mac_only
def test_a_copy_that_shows_up_late_is_not_taken_for_the_next_message():
    b = mover({1: 1, 2: 1}, {1: 101, 2: 102}, [])
    dest = b._mail_folder("Done")[1]
    show, waiting = dest.messages.id.get, []

    def late():  # each new message is there only at the question after the next
        ids = show()
        new = [i for i in ids if i > 100 and i not in waiting]
        seen = [i for i in ids if i not in new]
        waiting.extend(new)
        return seen
    dest.messages.id = Prop(late)
    out = b.move_messages(["1", "2"], "Done")
    assert [r["new_id"] for r in out["results"]] == [None, None]


class Draft:
    def __init__(self, to, cc=()):
        def people(records):
            return type("R", (), {"email_address": Prop(lambda: list(records))})()
        self.to_recipients, self.cc_recipients, self.bcc_recipients, self.sent = people(to), people(cc), people([]), False

    def send(self):
        self.sent = True


@mac_only
def test_mac_send_refuses_a_recipient_without_an_address():
    appscript = pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    k = appscript.k
    b = object.__new__(MacBackend)
    b._summary = lambda m, unresolved: {"subject": "x", "to": ["y"], "cc": [], "bcc": []}
    ana, group, exchange = {k.name: "Ana", k.address: "ana@example.com"}, {k.name: "Friends", k.type: k.private_group_address}, {k.name: "Old", k.address: "/o=x/cn=old"}
    for bad, said in (({k.name: "Nobody Xyz", k.type: k.unresolved_address}, "'Nobody Xyz'"),
                      ({k.name: "None", k.address: k.missing_value, k.type: k.unresolved_address}, "'None'"), (k.missing_value, "'.'"), ({k.name: "Dan", k.address: "Dan"}, "'Dan'"),
                      ({k.name: "Ana", k.address: "Ana <a@example.com>"}, "'Ana <a@example.com>'"),
                      ({k.name: "Lab", k.address: "R/D <rd@example.com>"}, "'R/D <rd@example.com>'"),
                      ({k.name: "Both", k.address: "a@example.com b@example.com"}, "'a@example.com b@example.com'"),
                      ({k.name: "Two", k.address: "a@example.com, b@example.com"}, "'a@example.com, b@example.com'")):
        for m in (Draft([ana, bad]), Draft([ana], [bad])):
            b._draft = lambda id, m=m: m
            with pytest.raises(OutlookError, match=f"no address for {said}; nothing was sent"):
                b.send_draft("1")
            assert not m.sent
    m = Draft([ana, group, {k.name: "No type"}, {k.name: "Site", k.address: "EX:/o=Org/ou=Site/cn=ana"}, {k.name: "Odd", k.address: '"ana ruiz"@example.com '}, {k.name: "At", k.address: '"john@home"@example.com'}], [exchange])
    b._draft = lambda id: m
    assert b.send_draft("1")["sent"] and m.sent


@mac_only
def test_mac_a_draft_written_from_another_mailbox():
    """Its sender set in Outlook: the account is still the user's own."""
    appscript = pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    k = appscript.k

    class CommandError(Exception):
        errornumber = -1728

    def fails():
        raise CommandError
    give = lambda v: Prop(v if callable(v) else lambda: v)  # noqa: E731
    b, m = object.__new__(MacBackend), Draft([{k.name: "Ana", k.address: "ana@example.com"}])
    own = type("A", (), {"name": give("Work"), "email_address": give("ben@example.com")})()
    b._writes_from, b._draft, b._folder_path = lambda msg: own, lambda id: m, lambda f: "Work/Drafts"
    b._people_in = lambda ref: [{"name": "Ana", "email": "ana@example.com"}] if ref is m.to_recipients else []
    m.id, m.subject, m.folder, m.attachments = give(5), give("x"), give("f"), give([])
    m.sender = give({k.name: "Team", k.address: "team@example.com"})
    out = b.send_draft("5")
    assert out["from"] == "Team <team@example.com>" and "puts it back in Drafts" in out["note"]
    for sender in ({k.name: "Ben", k.address: "BEN@example.com"}, {k.name: "Ben"}, {k.name: "Ben", k.address: k.missing_value}, k.missing_value, fails):
        m.sender = give(sender)
        out = b.send_draft("5")
        assert out["from"] == "Work <ben@example.com>" and "back in Drafts" not in out["note"]
    b._known_elsewhere = lambda msg, names: {"unresolved_note": f"{names} elsewhere"}
    assert b._summary(m, ["Chen"])["unresolved_note"] == "['Chen'] elsewhere" and "unresolved_note" not in b._summary(m, [])
    CommandError.errornumber = -1712  # Outlook does not answer
    with pytest.raises(CommandError):
        b.send_draft("5")


@mac_only
def test_mac_unknown_recipients_stay_in_the_draft_by_name():
    appscript = pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    k = appscript.k
    b, made, looked = object.__new__(MacBackend), [], []
    known = {"Ana": [{k.name: "Ana Ruiz", k.address: "ana@example.com"}], "Dan": [{k.name: "Dan A", k.address: "a@example.com"}, {k.name: "Dan B", k.address: "b@example.com"}]}
    b.app = lambda: type("App", (), {"make": staticmethod(lambda new, at, with_properties: made.append(with_properties[k.email_address])),
                                     "resolve_names": staticmethod(lambda acct, for_name: looked.append(for_name) or known.get(for_name, []))})()
    out = b._add_recipients(None, None, ["Ana", "Dan", "Nobody Xyz", 'ד"ר לוי <levi@example.com>', "x@example.com", "a@example.com b@example.com"], k.to_recipient)
    assert out == ["Dan", "Nobody Xyz", "a@example.com b@example.com"] and looked == ["Ana", "Dan", "Nobody Xyz", "a@example.com b@example.com"]
    assert made == [{k.address: "ana@example.com", k.name: "Ana Ruiz"}, {k.name: "Dan"}, {k.name: "Nobody Xyz"},
                    {k.address: "levi@example.com", k.name: 'ד"ר לוי'}, {k.address: "x@example.com"}, {k.name: "a@example.com b@example.com"}]
