"""Who is on a draft and whom it is from, one person more or less, a change that
fails on the way, and where a moved or deleted message came from. Without Outlook."""

from __future__ import annotations

import sys
import weakref
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import NOT_FOUND_AGAIN, as_recipient, moves, on_draft, parse_recipient, told_once, win
from ms_outlook_mcp.backend.win import PR_LONG_ID, PR_SEARCH_KEY, Gone, WinBackend
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import UpdateDraft, _addresses, call

BEN, DANA, DAN = "Ben Cohen <ben@example.com>", "Dana Levi <dana@example.com>", "Dana Berg <berg@example.com>"


@pytest.mark.parametrize("name, address, shown", [
    ("Dana Levi", "dana@example.com", DANA), ("dana@example.com", "Dana@example.com", "Dana@example.com"),
    ("'dana@example.com'", "dana@example.com", "dana@example.com"), ("", "dana@example.com", "dana@example.com"),
    ("Dana Levi (dana@example.com)", "dana@example.com", DANA), ("Nobody Xyz", "", "Nobody Xyz"), ("Nobody Xyz", None, "Nobody Xyz"),
    ("Ana", "/o=Org/cn=ana", "Ana"), (None, None, "?"), ("Levi, Dana", "dana@example.com", "Levi, Dana <dana@example.com>"),
    ("Sales; Berlin", "sales@example.com", '"Sales; Berlin" <sales@example.com>'), ("Dana @ Lab", "dana@example.com", '"Dana @ Lab" <dana@example.com>'),
    ("Lab <Berlin>", "lab@example.com", "Lab (Berlin) <lab@example.com>"), ('ד"ר לוי', "levi@example.com", 'ד"ר לוי <levi@example.com>'),
    ('ד"ר לוי; מכירות', "levi@example.com", '"ד\'ר לוי; מכירות" <levi@example.com>'), ('"Sales; Berlin"', "sales@example.com", '"Sales; Berlin" <sales@example.com>')])
def test_a_person_is_shown_as_to_takes_them(name, address, shown):
    assert as_recipient(name, address) == shown
    if address and "@" in address:  # so an answer can be given back as it is
        assert _addresses(shown) == [shown] and parse_recipient(shown)[1] == address


def people(*shown):
    return [dict(zip(("name", "email"), parse_recipient(x))) if "<" in x else {"name": x, "email": None} for x in shown]


def test_who_is_meant_on_a_draft():
    there = people(BEN, DANA, DAN, "José Müller <jose@example.com>", BEN, "Nobody Xyz")
    for text, places in (("BEN@example.com", [0, 4]), ("Ben", [0, 4]), ("cohen, ben", [0, 4]), ("Someone <ben@example.com>", [0, 4]),
                         ("levi", [1]), ("jose", [3]), ("MÜLLER", [3]), ("nobody xyz", [5])):
        assert on_draft(text, there) == places, text
    with pytest.raises(OutlookError, match="fits more than one on this draft: Dana Levi <dana@example.com>, Dana Berg <berg@example.com>. Give the address; nothing"):
        on_draft("Dana", there)
    # a part of a word is no name, nor a part of an address
    for text in ("Da", "Eva", "ben@example", "eva@example.com", "?"):
        with pytest.raises(OutlookError, match=r"is not on this draft; nothing was changed. On it: Ben Cohen <ben@example.com>, Dana Levi"):
            on_draft(text, there)
    with pytest.raises(OutlookError, match="On it: no one"):
        on_draft("Ben", [])
    # two with one name, and one named like the other's whole name
    with pytest.raises(OutlookError, match="more than one"):
        on_draft("Dana Levi", people(DANA, "Dana Levi <other@example.com>"))
    assert on_draft("Dana", people(DANA, "Dana <d@example.com>")) == [1]
    # where only Exchange's own address tells them apart, it can be given
    two = [{"name": "Dana Levi", "email": f"/o=Org/cn=dana{n}"} for n in (1, 2)]
    with pytest.raises(OutlookError, match=r"Dana Levi \(/o=Org/cn=dana1\), Dana Levi \(/o=Org/cn=dana2\)"):
        on_draft("Dana Levi", two)
    assert on_draft("/o=Org/cn=dana2", two) == [1]


def test_who_is_moved_and_who_is_new():
    def asked(to=(), cc=(), bcc=(), off=("Ben", "levi", "Dana")):
        return NS(add_to=list(to), add_cc=list(cc), add_bcc=list(bcc), remove_recipients=list(off))
    gone = people(BEN, DANA, BEN)
    assert moves(asked(cc=["Ben"]), gone) == ({0: "cc"}, {"to": [], "cc": [], "bcc": []})
    assert moves(asked(["Levi"], ["ben@example.com", "Dan"], ["x@example.com"]), gone) == ({1: "to", 0: "cc"}, {"to": [], "cc": ["Dan"], "bcc": ["x@example.com"]})
    assert moves(asked(["Ben"], ["Ben Cohen"]), gone) == ({0: "to"}, {"to": [], "cc": [BEN], "bcc": []})  # the second is there already
    # by a part of the name only when they were taken off by it: it may be another Dana
    assert moves(asked(["Dana"], off=["dana@example.com"]), gone) == ({}, {"to": ["Dana"], "cc": [], "bcc": []})
    assert moves(asked(["Ben"], ["Benny"]), people(BEN, "Benny <ben@example.com>"))[0] == {0: "to"}  # one person by two names
    assert moves(asked(["Dana"]), people(DANA, DAN)) == ({}, {"to": ["Dana"], "cc": [], "bcc": []})  # either: Outlook is asked
    assert moves(asked(["Ben Cohen <other@example.com>"]), gone)[0] == {}


def test_what_all_say_is_said_once():
    out = told_once({"done": 2, "results": [{"id": "1", "a": "x", "b": "1"}, {"id": "2", "a": "x", "b": "2"}]}, "a", "b", "c")
    assert out == {"done": 2, "results": [{"id": "1", "b": "1"}, {"id": "2", "b": "2"}], "a": "x"}
    out = {"results": [{"id": "1", "a": "x"}, {"id": "2"}]}  # not of all
    assert told_once({"results": [dict(r) for r in out["results"]]}, "a") == out


# -- a draft on Windows ----------------------------------------------------------------

BOOK = {"ben": BEN, "ben cohen": BEN, "dana": DANA, "dan": DAN}


class Person:
    AddressEntry = None

    def __init__(self, of, text, type=1):
        name, address = parse_recipient(text)
        self.of, self.Name, self.Address, self.Type, self.Resolved = of, name or text, address if "@" in address else "", type, False

    def Resolve(self):
        found = BOOK.get(self.Name.casefold()) or next((x for x in BOOK.values() if self.Address and f"<{self.Address.casefold()}>" in x), None)
        if found:
            self.Name, self.Address = parse_recipient(found)
        self.Resolved = bool(found) or "@" in self.Name
        return self.Resolved

    def Delete(self):
        self.of.remove(self)


class Several(list):
    Count = property(len)

    def Item(self, n):
        return self[n - 1]

    def Remove(self, n):
        del self[n - 1]


class Slot:
    """Someone on a draft by their number: another one once the order changes."""

    def __init__(self, of, n):
        self.__dict__.update(of=of, n=n)

    def __getattr__(self, name):
        return getattr(self.of[self.n - 1], name)

    def __setattr__(self, name, value):
        setattr(self.of[self.n - 1], name, value)


class People(Several):
    def Item(self, n):
        return Slot(self, n)

    def Add(self, text):
        self.append(Person(self, text))
        return self[-1]


class Files(Several):
    def Add(self, path):
        if "big" in path:
            raise RuntimeError("The file is bigger than the server allows")
        self.append(NS(FileName=path))


class Copy:
    """The one copy of a draft that Outlook has in memory."""
    MessageClass, Sent, Parent, ConversationIndex, SendUsingAccount, SentOnBehalfOfName = "IPM.Note", False, NS(FolderPath="\\\\Ana\\Drafts"), "", None, ""
    DeferredDeliveryTime, ReadReceiptRequested, OriginatorDeliveryReportRequested, Sensitivity = None, 0, 0, 0

    def __init__(self, disk):
        self.disk, self.EntryID, self.Subject, self.Importance = disk, "LONG", disk.subject, 1
        self.HTMLBody = "<p>x</p>"
        self.Recipients, self.Attachments = People(), Files()
        for text, type in disk.people:
            self.Recipients.append(Person(self.Recipients, text, type))
            self.Recipients[-1].Resolved = "@" in text  # saved with the address it has: not looked up again
        self.typed = False
        self.parts = [self]  # so it stays after the last reference to it, as with an error that has it

    def now(self):
        return self.Subject, [(as_recipient(r.Name, r.Address), r.Type) for r in self.Recipients]

    Saved = property(lambda self: not self.typed and not self.Attachments and self.now() == (self.disk.subject, self.disk.people))

    def Save(self):
        if self.disk.locked:
            raise RuntimeError("The message has been changed")
        self.disk.subject, self.disk.people = self.now()

    def Close(self, how):
        assert how == 1
        self.disk.windows.clear()

    def Display(self, modal):
        self.disk.windows.append(self)


class Disk:
    """A draft as it is saved. Outlook hands out the copy it has in memory for as
    long as a window or a program refers to it, unsaved changes and all."""
    subject, locked, copy = "Plan", False, None

    def __init__(self, *to):
        self.people, self.windows = [(x, 1) for x in to], []

    def open(self, id="d"):
        now = self.copy and self.copy()
        if now is None:
            now = Copy(self)
            self.copy = weakref.ref(now)
        return now


@pytest.fixture
def draft(monkeypatch):
    b, disk = object.__new__(WinBackend), Disk(BEN, DANA)
    account = NS(DisplayName="Ana Ruiz", SmtpAddress="ana@example.com", DeliveryStore=NS(StoreID="1"))
    b._item, b.disk = disk.open, disk
    b.session = lambda: NS(Accounts=[account], DefaultStore=NS(StoreID="1"))
    b._in_sight = lambda id: id == "LONG" and disk.windows != []
    monkeypatch.setattr(be, "_backend", b)
    monkeypatch.setattr(be, "_worker", Worker(budget=2, queue_wait=2))
    return b


def update(**change):
    return call("outlook_update_draft", {"id": "d", **change})


def test_the_answer_shows_whom_outlook_found_and_who_sends_it(draft):
    out = update(to=["ben", "Dan", "x@example.com", "Nobody Xyz"], cc=["Dana"])
    assert out["to"] == [BEN, DAN, "x@example.com", "Nobody Xyz"] and out["cc"] == [DANA] and out["bcc"] == [] and out["unresolved"] == ["Nobody Xyz"]
    assert out["from"] == "Ana Ruiz <ana@example.com>" and "account" not in out
    draft.session = lambda: NS(Accounts=[], DefaultStore=None)  # a profile with data files only
    out = update(subject="x")
    assert "from" not in out and out["to"] and "note" not in out and draft.writes_for(None, None) == {}


def test_one_person_more(draft):
    out = update(add_cc=["Dan", "x@example.com"])
    assert (out["to"], out["cc"], out["changed"]) == ([BEN, DANA], [DAN, "x@example.com"], ["cc"]) and "notes" not in out
    out = update(add_to=["Nobody Xyz"], add_bcc=["y@example.com"])
    assert out["changed"] == ["to", "bcc"] and out["bcc"] == ["y@example.com"] and out["unresolved"] == ["Nobody Xyz"]


def test_who_is_there_already_is_not_added_twice(draft):
    """By another of their names too: Outlook would put them there again."""
    out = update(add_cc=["Ben", "BEN@example.com", "Dan", "dan"])
    assert out["cc"] == [DAN] and out["to"] == [BEN, DANA] and out["changed"] == ["cc"]
    assert [n.split(" already")[0] for n in out["notes"]] == [f"{BEN} is in To"] * 2 + [f"{DAN} is in Cc"]
    out = update(add_to=["Ben"])
    assert out["changed"] == [] and "`remove_recipients`" in out["notes"][0]
    draft.disk.copy, draft.disk.people = None, [("Dan Stone <stone@example.com>", 1)]
    assert update(add_cc=["Dan"])["cc"] == [DAN]  # a part of a name: whom the address book gives for it
    out = update(to=["Ben"], add_cc=["ben@example.com"])  # given in the same call, so not looked up before
    assert out["to"] == [BEN] and out["changed"] == ["to"] and len(out["notes"]) == 1


def test_one_person_less_and_one_moved(draft):
    out = update(remove_recipients=["dana@example.com"])
    assert out["to"] == [BEN] and out["changed"] == ["to"]
    out = update(remove_recipients=["ben"], add_cc=["Ben"])
    assert (out["to"], out["cc"], out["changed"]) == ([], [BEN], ["to", "cc"]) and "notes" not in out
    update(to=["ben", "dana", "dan"], cc=["ben", "x@example.com"])  # who is in two lists goes off both
    out = update(remove_recipients=["Ben", "berg@example.com", "Dana Berg"], subject="Other")
    assert out["to"] == [DANA] and out["cc"] == ["x@example.com"] and out["changed"] == ["subject", "to", "cc"]
    out = update(remove_recipients=["Dana"], cc=["dan"])  # off one list, and another one new
    assert out["to"] == [] and out["cc"] == [DAN]


EVA = "Eva Stone <eva@outside.example>"


@pytest.mark.parametrize("namesake", [None, "Eva Stone <eva.stone@example.com>"])
def test_who_is_moved_keeps_the_address(draft, monkeypatch, namesake):
    """Looked up again by name, the address book has no such person, or another one."""
    draft.disk.people = [(BEN, 1), (EVA, 1), ("Nobody Xyz", 1)]
    if namesake:
        monkeypatch.setitem(BOOK, "eva stone", namesake)
        monkeypatch.setitem(BOOK, "eva", namesake)
    out = update(add_cc=["Eva Stone"])
    assert out["to"] == [BEN, EVA, "Nobody Xyz"] and out["cc"] == [] and out["notes"][0].startswith(f"{EVA} is in To already")
    out = update(remove_recipients=["Eva"], add_cc=["Eva Stone"])
    assert (out["to"], out["cc"], out["changed"]) == ([BEN, "Nobody Xyz"], [EVA], ["to", "cc"]) and "notes" not in out
    out = update(remove_recipients=["Eva", "Ben"], add_bcc=["eva"], add_cc=["ben", "Dan"], to=["dana"])
    assert (out["to"], out["cc"], out["bcc"]) == ([DANA], [BEN, DAN], [EVA])
    draft.disk.copy, draft.disk.people = None, [(EVA, 1), (EVA, 2), (BEN, 2)]  # in two fields, and once after the move
    out = update(remove_recipients=["Eva"], add_bcc=["Eva", "Eva Stone"])
    assert (out["to"], out["cc"], out["bcc"]) == ([], [BEN], [EVA]) and len(out["notes"]) == 1


def test_one_moved_and_the_one_before_taken_off(draft):
    draft.disk.people = [(DANA, 1), (BEN, 1), ("x@example.com", 1), (DAN, 1)]
    out = update(remove_recipients=["levi", "Ben"], add_cc=["Ben"])
    assert (out["to"], out["cc"], out["changed"]) == (["x@example.com", DAN], [BEN], ["to", "cc"])


def test_who_is_not_there_changes_nothing(draft):
    with pytest.raises(OutlookError, match="'Eva' is not on this draft; nothing was changed. On it: Ben Cohen"):
        update(remove_recipients=["Ben", "Eva"], subject="Other", add_cc=["Dan"])
    assert draft.disk.subject == "Plan" and draft.disk.open().Saved


def test_a_list_and_more_of_it_are_not_given_together(draft):
    for field in ("to", "cc", "bcc"):
        with pytest.raises(OutlookError, match=f"either `{field}` .* or `add_{field}`"):
            update(**{field: [], f"add_{field}": ["Dan"]})


CHANGE = {"to": ["Dan"], "subject": "Other", "attach": []}


@pytest.fixture
def fails(draft, tmp_path):
    """Changes to the draft of which the last can't be made."""
    big = tmp_path / "big.bin"
    big.write_text("x")
    return {**CHANGE, "attach": [str(big)]}


@pytest.mark.parametrize("window", ["", "hidden", "seen"])
def test_a_change_that_fails_leaves_nothing_behind(draft, fails, window):
    """The next change would save the half of it, and the draft go to another person."""
    if window:
        draft.disk.open().Display(False)
    draft._in_sight = lambda id: id == "LONG" and window == "seen"
    with pytest.raises(OutlookError, match="The file is bigger than the server allows. Nothing was changed.$"):
        update(**fails)
    assert len(draft.disk.windows) == (window == "seen")  # one the user had open is there again
    assert draft.disk.open().Saved and update(importance="high")["to"] == [BEN, DANA] and draft.disk.subject == "Plan"


def test_a_save_that_fails_leaves_nothing_behind(draft):
    draft.disk.locked = True
    with pytest.raises(OutlookError, match="The message has been changed. Nothing was changed.$"):
        update(**CHANGE)
    assert draft.disk.open().now() == ("Plan", [(BEN, 1), (DANA, 1)])


def test_what_the_user_typed_is_not_dropped_with_it(draft, fails):
    draft.disk.open().Display(False)
    draft.disk.windows[0].typed = True
    with pytest.raises(OutlookError, match="had changes the user had not saved.*Have the user look"):
        update(**fails)
    assert draft.disk.windows[0].typed and draft.disk.windows[0].Subject == "Other"


@pytest.mark.parametrize("close", [lambda self, how: None, lambda self, how: 1 / 0])
def test_one_that_cant_be_taken_back_is_said(draft, fails, monkeypatch, close):
    monkeypatch.setattr(Copy, "Close", close)
    draft.disk.open().Display(False)
    with pytest.raises(OutlookError, match="may be changed in part, not saved"):
        update(**fails)


def test_a_draft_that_is_saved_does_not_look_failed(draft, monkeypatch):
    """The same call again would attach the file twice, or make a second draft."""
    monkeypatch.setattr(draft, "_people_on", lambda m: 1 / 0, raising=False)
    out = update(**CHANGE)
    assert out["id"] == "LONG" and out["changed"] == ["subject", "to"] and draft.disk.subject == "Other"
    assert out["note"].startswith("The draft is saved, but Outlook did not tell what is in it (Outlook reported: ZeroDivisionError")


def test_an_error_after_the_save_does_not_say_that_nothing_changed(draft, monkeypatch):
    monkeypatch.setattr(draft, "_saved", lambda m, unresolved: 1 / 0, raising=False)
    with pytest.raises(ZeroDivisionError):
        update(**CHANGE)
    assert draft.disk.subject == "Other"


def test_someone_outlook_did_not_find_has_no_address(draft):
    class Unknown:
        Name, Address = "Nobody Xyz", ""
        AddressEntry = property(lambda self: 1 / 0)  # as in Outlook: "The operation failed."
    assert draft._person(Unknown()) == {"name": "Nobody Xyz", "email": None}


def test_a_window_nobody_sees_is_told_from_the_users(monkeypatch):
    def window(id, seen):
        return NS(CurrentItem=NS(EntryID=id), _oleobj_=NS(QueryInterface=lambda what: NS(GetWindow=lambda: seen)))
    monkeypatch.setitem(sys.modules, "pythoncom", NS(IID_IOleWindow="window"))
    monkeypatch.setitem(sys.modules, "win32gui", NS(IsWindowVisible=lambda handle: handle))
    b = object.__new__(WinBackend)
    for windows, seen in (([], False), ([window("d", 0)], False), ([NS(), window("d", 0), window("e", 1)], False), ([NS(), window("d", 1)], True)):
        b.app = lambda windows=windows: NS(Inspectors=windows)
        assert b._in_sight("d") is seen


@pytest.mark.parametrize("tool, args", [("outlook_create_draft", {"to": ["ben"], "attachments": 1}), ("outlook_reply", {"id": "m", "attachments": 1})])
def test_a_new_message_that_fails_is_closed(draft, fails, monkeypatch, tool, args):
    """Outlook keeps it otherwise, in a window that nobody sees."""
    new = Copy(Disk())
    new.disk.windows.append(new)
    new.GetInspector = None
    draft.app = lambda: NS(CreateItem=lambda kind: new)
    draft._item = lambda id: NS(MessageClass="IPM.Note", Reply=lambda: new, ReplyAll=None, Forward=None)
    new.EntryID, new.Delete = "", lambda: deleted.append(1)
    deleted = []
    with pytest.raises(RuntimeError, match="bigger"):
        call(tool, {**args, "attachments": fails["attach"]})
    assert not new.disk.windows and not deleted
    new.EntryID = "saved on the way"  # as the text of a forwarded invitation has it
    with pytest.raises(RuntimeError, match="bigger"):
        call(tool, {**args, "attachments": fails["attach"]})
    assert deleted == [1]


# -- moved and deleted on Windows ------------------------------------------------------

class Bin:
    """Deleted Items: rows of (id, key), the last that came first. `late` is how
    many times it is read before what came since shows, or `slow`: one each time."""

    def __init__(self, name, *rows):
        self.FolderPath, self.EntryID, self.rows, self.late, self.slow, self.waiting = f"\\\\{name}\\Deleted Items", name, list(rows), 0, False, []

    def GetTable(self):
        names, rows = [], list(self.rows)
        if self.waiting:
            self.late -= 1
            if self.late < 0:
                new = -1 if self.slow else 0
                self.rows, self.waiting = [*self.waiting[new:], *self.rows], self.waiting[:new]
                rows = list(self.rows)

        def some(n):
            assert table.sorted == ("[LastModificationTime]", True) and names == ["EntryID", PR_LONG_ID, PR_SEARCH_KEY]
            return tuple((f"short {id}", bytes.fromhex(id) if len(id) == 4 else None, memoryview(key)) for id, key in rows[:n])
        table = NS(Columns=NS(RemoveAll=names.clear, Add=names.append), GetArray=some)
        table.Sort = lambda by, down: table.__dict__.update(sorted=(by, down))
        return table


class Message:
    MessageClass, Subject, Sent = "IPM.Note", "x", False

    def __init__(self, box, id, key, folder, goes_to, new):
        self.Parent, self.Store, self.id, self.key, self.goes_to, self.new = folder, folder.Store, id, key, goes_to, new
        self.box = box
        self.PropertyAccessor = NS(GetProperty=self.read)

    def read(self, tag):
        assert tag == PR_SEARCH_KEY
        if self.key is None:
            raise RuntimeError("no such property")
        return memoryview(self.key)

    def Delete(self):
        del self.box[self.id]
        if self.goes_to:
            self.goes_to.waiting.insert(0, (self.new, self.key or b""))

    def Move(self, to):
        del self.box[self.id]
        return NS(EntryID=self.new)


@pytest.fixture
def mailbox(monkeypatch):
    """Ana's own mailbox, a shared one whose deleted messages go to hers, and a data file."""
    waits = []
    monkeypatch.setattr(win.time, "sleep", waits.append)
    b = object.__new__(WinBackend)
    mine, file = Bin("Ana", ("AA01", b"copy")), Bin("Archive")
    b.stores = {"Ana": NS(bin=mine), "Team": NS(bin=Bin("Team")), "Archive": NS(bin=file), "None": NS(bin=None)}
    b._deleted_items = lambda store: store.bin
    b.session = lambda: NS(DefaultStore=b.stores["Ana"])
    b._in_deleted, b.box, b.bin, b.file, b.waits = lambda folder: False, {}, mine, file, waits

    def put(id, key, store="Ana", folder="Inbox", new=None):
        at = NS(FolderPath=f"\\\\{store}\\{folder}", EntryID=f"{store}/{folder}", Store=b.stores[store])
        b.box[id] = Message(b.box, id, key, at, {"Archive": file, "None": None}.get(store, mine), new or f"BB0{id}")

    def item(id):
        if id not in b.box:
            raise OutlookError("No message with that id")
        return b.box[id]
    b.put, b._mail, b._item, b._draft = put, item, item, item
    return b


def test_what_is_deleted_can_be_put_back(mailbox):
    """With the id it has now, and the folder it came from; what is deleted in a
    shared mailbox goes to the user's own Deleted Items."""
    mailbox.put("1", b"k1")
    mailbox.put("2", b"k2")
    out = mailbox.delete_messages(["1", "2", "9"])
    assert out["results"] == [{"id": "1", "new_id": "BB01"}, {"id": "2", "new_id": "BB02"}] and out["done"] == 2 and [f["id"] for f in out["failed"]] == ["9"]
    assert out["from_folder"] == "Ana/Inbox" and out["where"] == "Ana/Deleted Items" and "note" not in out and not any(mailbox.waits)
    mailbox.put("3", b"k3", "Team")
    mailbox.put("4", b"k4", "Archive", "Old", new="a data file's id")
    out = mailbox.delete_messages(["3", "4"])
    assert out["results"] == [{"id": "3", "from_folder": "Team/Inbox", "where": "Ana/Deleted Items", "new_id": "BB03"},
                              {"id": "4", "from_folder": "Archive/Old", "where": "Archive/Deleted Items", "new_id": "short a data file's id"}]
    assert "from_folder" not in out and "where" not in out


def test_a_copy_that_was_deleted_before_is_not_taken_for_it(mailbox):
    mailbox.bin.late = 2
    mailbox.put("1", b"copy")
    out = mailbox.delete_messages(["1"])
    assert out["results"] == [{"id": "1", "new_id": "BB01"}] and mailbox.waits == [0, 0.2, 0.4]
    mailbox.put("2", b"copy")
    mailbox.put("3", b"copy")
    assert [r["new_id"] for r in mailbox.delete_messages(["2", "3"])["results"]] == ["BB02", "BB03"]
    # one of two copies that shows up before the other could be either
    mailbox.bin.slow = True
    mailbox.put("4", b"copy")
    mailbox.put("5", b"copy")
    assert [r["new_id"] for r in mailbox.delete_messages(["4", "5"])["results"]] == ["BB04", "BB05"]


def test_one_that_is_not_found_again_is_said(mailbox):
    mailbox.put("0", None)
    assert mailbox.delete_messages(["0"])["results"] == [{"id": "0", "new_id": None}] and not mailbox.waits  # nothing to wait for
    mailbox.put("1", b"k1")
    mailbox.put("2", None)
    mailbox.put("3", b"k3", "None")
    out = mailbox.delete_messages(["1", "2", "3"])
    assert [r["new_id"] for r in out["results"]] == ["BB01", None, None] and out["done"] == 3 and out["note"] == NOT_FOUND_AGAIN
    assert out["results"][1]["where"] == "Deleted Items" and sum(mailbox.waits) < 2
    mailbox.put("5", None, folder="Drafts")
    assert mailbox.discard_draft("5")["note"] == NOT_FOUND_AGAIN
    mailbox._deleted_items = lambda store: 1 / 0  # and nothing of it stops a delete
    mailbox.put("4", b"k4")
    assert mailbox.delete_messages(["4"])["done"] == 1 and not mailbox.box


def test_only_the_last_that_came_there_are_read(mailbox):
    assert Gone(mailbox, 100).rows == 120


def test_a_discarded_draft_can_be_put_back(mailbox):
    mailbox.put("1", b"k1", folder="Drafts")
    assert mailbox.discard_draft("1") == {"discarded": True, "subject": "x", "from_folder": "Ana/Drafts", "where": "Ana/Deleted Items", "new_id": "BB01"}


def test_a_move_says_where_they_came_from(mailbox):
    dest = NS(FolderPath="\\\\Ana\\Done", EntryID="Ana/Done")
    mailbox._mail_folder = lambda path: dest
    for id, folder in (("1", "Inbox"), ("2", "Inbox"), ("3", "Done")):
        mailbox.put(id, b"k", folder=folder)
    assert mailbox.move_messages(["1", "2", "3"], "Done") == {
        "done": 3, "results": [{"id": "1", "new_id": "BB01", "from_folder": "Ana/Inbox"}, {"id": "2", "new_id": "BB02", "from_folder": "Ana/Inbox"},
                               {"id": "3", "new_id": "3", "note": "already there"}], "folder": "Ana/Done"}
    mailbox.put("6", b"k")
    assert mailbox.move_messages(["6"], "Done")["from_folder"] == "Ana/Inbox"
    mailbox.put("4", b"k")
    mailbox.put("5", b"k", "Team")
    assert [r["from_folder"] for r in mailbox.move_messages(["4", "5"], "Done")["results"]] == ["Ana/Inbox", "Team/Inbox"]


# -- on the Mac -------------------------------------------------------------------------

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="needs appscript")


class Value:
    def __init__(self, value):
        self.value = value

    def get(self):
        if isinstance(self.value, Exception):
            raise self.value
        return self.value

    def set(self, value):
        self.value = value


class Row:
    def __init__(self, of, record):
        self.of, self.record = of, record

    def delete(self):
        self.of.rows.remove(self)


class Rows:
    def __init__(self, *records):
        self.rows = [Row(self, r) for r in records]

    def get(self):
        return list(self.rows)

    email_address = property(lambda self: Value([r.record for r in self.rows]))


@pytest.fixture
def mac(monkeypatch):
    pytest.importorskip("appscript")
    from appscript import k

    from ms_outlook_mcp.backend.mac import MacBackend

    def record(shown):
        name, address = parse_recipient(shown)
        return {k.name: name or k.missing_value, k.address: address, k.type: k.unresolved_address}
    b, folder = object.__new__(MacBackend), NS(id=Value(5))
    m = NS(id=Value(8), folder=Value(folder), subject=Value("Plan"), account=Value(k.missing_value), attachments=Value([]), content=Value("<p>x</p>"), has_html=Value(True),
           to_recipients=Rows(record(BEN), record(DANA)), cc_recipients=Rows({k.name: "Nobody Xyz", k.address: k.missing_value, k.type: k.unresolved_address}), bcc_recipients=Rows())
    account = NS(name=Value("Work"), email_address=Value("ana@example.com"))

    def make(new, at, with_properties):
        of = {k.to_recipient: at.to_recipients, k.cc_recipient: at.cc_recipients, k.bcc_recipient: at.bcc_recipients}[new]
        if "wrong" in str(with_properties):
            raise RuntimeError("Outlook refuses it")
        of.rows.append(Row(of, {k.type: k.unresolved_address, **with_properties[k.email_address]}))

    def resolve(acct, for_name):
        found = BOOK.get(for_name.casefold())
        return [dict(zip((k.name, k.address), parse_recipient(found)))] if found else []
    b.app = lambda: NS(make=make, resolve_names=resolve)
    b._draft, b._folder_path, b._account = lambda id: m, lambda f: "Ana/Drafts", lambda name: account
    b._attach = lambda m, files: [1 / 0 for f in files if "big" in f]
    b.m, b.name_key = m, [k.name]
    monkeypatch.setattr(be, "_backend", b)
    monkeypatch.setattr(be, "_worker", Worker(budget=2, queue_wait=2))
    return b


@mac_only
def test_mac_shows_addresses_and_the_account(mac):
    out = update(add_cc=["Dan", "ben"], add_bcc=["x@example.com"])
    assert (out["to"], out["cc"], out["bcc"]) == ([BEN, DANA], ["Nobody Xyz", DAN], ["x@example.com"]) and out["from"] == "Work <ana@example.com>"
    assert out["changed"] == ["cc", "bcc"] and out["notes"][0].startswith(f"{BEN} is in To already")
    assert mac.writes_for(None, None) == {"from": "Work <ana@example.com>"}

    def none(name):
        raise OutlookError("Outlook has no mail account.")
    mac._account = none
    assert "from" not in mac.update_draft(UpdateDraft(id="d", subject="On My Computer"))
    # an error of Outlook's own here is no reason to call the draft failed, but no answer is one
    mac._account = lambda name: NS(name=Value(RuntimeError("Invalid index.")))
    assert "from" not in mac.update_draft(UpdateDraft(id="d", subject="Said")) and mac.writes_for(None, None) == {}

    class CommandError(Exception):
        errornumber = -1712
    mac._account = lambda name: NS(name=Value(CommandError()))
    with pytest.raises(CommandError):
        mac.update_draft(UpdateDraft(id="d", subject="Not said"))


@mac_only
def test_mac_takes_one_off_and_moves_one(mac):
    out = update(remove_recipients=["Ben", "nobody"], add_cc=["Ben"])
    assert (out["to"], out["cc"], sorted(out["changed"])) == ([DANA], [BEN], ["cc", "to"])
    out = update(add_to=["dana"])
    assert out["changed"] == [] and out["to"] == [DANA]
    update(add_to=[EVA])  # whom the directory doesn't know by name
    assert update(add_cc=["Eva Stone"])["notes"][0].startswith(f"{EVA} is in To already")
    out = update(remove_recipients=["Eva"], add_bcc=["eva stone"])
    assert (out["to"], out["cc"], out["bcc"]) == ([DANA], [BEN], [EVA]) and "unresolved" not in out
    update(bcc=[])
    out = update(add_to=["Dan", "x@example.com", "dan"])
    assert out["to"] == [DANA, DAN, "x@example.com"] and len(out["notes"]) == 1
    assert update(remove_recipients=["Levi", "berg"])["to"] == ["x@example.com"]
    update(to=["dana"])
    with pytest.raises(OutlookError, match="'Eva' is not on this draft; nothing was changed"):
        update(remove_recipients=["Eva"], subject="Other")
    assert mac.m.subject.get() == "Plan" and update(to=["Dan"], add_bcc=["x@example.com"])["to"] == [DAN]


@mac_only
def test_mac_says_how_far_a_change_came(mac, tmp_path):
    big = tmp_path / "big.bin"
    big.write_text("x")
    with pytest.raises(OutlookError, match=r"division by zero. This was changed on the draft before that: subject, to, attachments \(the last of them"):
        update(subject="Other", add_to=["Dan"], attach=[str(big)])
    with pytest.raises(OutlookError, match=r"refuses it. This was changed on the draft before that: to \(the last"):
        update(to=["wrong@example.com"], subject=None, importance="high")
    with pytest.raises(OutlookError, match=r"refuses it. This was changed on the draft before that: subject, cc \(the last"):
        update(add_cc=["x@example.com", "wrong@example.com"], subject="Other")
    mac.m.bcc_recipients.rows.append(Row(mac.m.bcc_recipients, dict.fromkeys(mac.name_key, "wrong one")))
    with pytest.raises(OutlookError, match=r"This was changed on the draft before that: to \(the last"):
        update(remove_recipients=["wrong one"], add_to=["wrong one"])
    assert len(mac.m.bcc_recipients.rows) == 1  # added first, so nobody is lost
    mac.m.content = Value(OutlookError("No text."))
    with pytest.raises(OutlookError, match="^No text.$"):  # nothing had been changed yet
        update(edits=[{"find": "x", "replace": "y"}], subject="Third")
    assert mac.m.subject.get() == "Other"

    class CommandError(Exception):  # no answer in time: said in other words, as it may still be done
        errornumber = -1712
    mac._attach = lambda m, files: (_ for _ in ()).throw(CommandError())
    with pytest.raises(OutlookError, match="did not answer in time") as told:
        update(subject="Fourth")
    assert "This was changed" not in str(told.value)


@mac_only
def test_mac_deleted_messages_keep_their_id():
    from ms_outlook_mcp.backend.mac import MacBackend
    b, asked = object.__new__(MacBackend), []
    inbox, bin_ = NS(id=Value(1), name="Ana/Inbox"), NS(id=Value(2), name="Ana/Deleted Items")
    at = {"1": inbox, "2": inbox, "3": bin_}

    def message(i):
        return NS(folder=Value(at[str(i)]), subject=Value("x"), delete=lambda: at.update({str(i): bin_}))
    b._message = b._draft = message
    b._folder_path = lambda f: asked.append(f.name) or f.name
    b._in_deleted = lambda f: f is bin_
    b.app = lambda: NS(messages=NS(ID=message))
    out = b.delete_messages(["1", "2", "3"])
    assert out["results"] == [{"id": "1", "new_id": "1"}, {"id": "2", "new_id": "2"}] and [f["id"] for f in out["failed"]] == ["3"]
    assert (out["from_folder"], out["where"]) == ("Ana/Inbox", "Ana/Deleted Items") and asked == ["Ana/Inbox", "Ana/Deleted Items"]
    at["1"] = inbox
    assert b.discard_draft("1") == {"discarded": True, "subject": "x", "from_folder": "Ana/Inbox", "where": "Ana/Deleted Items", "new_id": "1"}
    at["1"], b.app = inbox, lambda: NS(messages=NS(ID=lambda i: 1 / 0))
    out = b.delete_messages(["1"])
    assert out["done"] == 1 and out["results"] == [{"id": "1", "new_id": None}] and out["note"] == NOT_FOUND_AGAIN
