"""Folder paths and conversations without Outlook: slashes in names, stores
that share a name or can't be opened, on Windows and the Mac."""

from __future__ import annotations

import datetime as dt
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import name_from_path, name_in_path, same_name, win
from ms_outlook_mcp.errors import OutlookError


@pytest.mark.parametrize("name, path", [
    ("Projects", "Projects"), ("A/B", "A%2FB"), ("50% off", "50% off"), ("a%2Fb", "a%252Fb"), ("back\\slash", "back%5Cslash"),
    ("100%25", "100%2525"), ("%", "%"), ("דוחות 1/2", "דוחות 1%2F2"),
    ("%49nbox", "%2549nbox"), ("Q%49", "Q%49"), ("%49nbox 2", "%49nbox 2"), ("a%49nbox", "a%49nbox"),
])
def test_a_name_in_a_path_and_back(name, path):
    assert name_in_path(name) == path and name_from_path(path) == name


@pytest.mark.parametrize("name, part, same", [
    ("A/B", "a%2fb", True), ("A/B", "A", False), ("50% off", "50%25 OFF", True), ("50% off", "50% off", True), (" Q ", "q", True),
    ("a%2Fb", "a%2Fb", False),  # that is the folder "a/b"
])
def test_same_name(name, part, same):
    assert same_name(name, part) is same


class Folder:
    """A folder as Outlook gives it: FolderPath writes %, / and \\ as %25, %2F and %5C."""

    def __init__(self, name, *inside, kind=0):
        self.Name, self.Folders, self.DefaultItemType, self.Parent, self.own = name, list(inside), kind, None, None
        self.Items, self.UnReadItemCount = NS(Count=1), 0
        self.PropertyAccessor = NS(GetProperties=lambda props: (False, True))
        for f in inside:
            f.Parent = self

    @property
    def Store(self):
        return self.own or (self.Parent.Store if self.Parent else None)

    @Store.setter
    def Store(self, store):
        self.own = store

    @property
    def FolderPath(self):
        name = self.Name.replace("%", "%25").replace("/", "%2F").replace("\\", "%5C")
        return (self.Parent.FolderPath if self.Parent else "\\") + "\\" + name

    @property
    def StoreID(self):
        return self.Parent.StoreID if self.Parent else self.Store.StoreID

    @property
    def EntryID(self):
        return self.StoreID + self.FolderPath


class Store:
    ExchangeStoreType, IsCachedExchange = 3, False

    def __init__(self, sid, root, file="", shown=None, down=False):
        self.StoreID, self.root, self.FilePath, self.DisplayName, self.down, self.asked = sid, root, file, shown or root.Name, down, 0
        root.Store = self

    def GetRootFolder(self):
        self.asked += 1
        if self.down:
            raise RuntimeError("the server is not available")
        return self.root

    def GetDefaultFolder(self, kind):
        return next(f for f in self.root.Folders if f.Name == {6: "Postvak IN", 3: "Deleted Items"}[kind])


def backend(*stores):
    b = win.WinBackend()
    session = NS(Stores=list(stores), DefaultStore=stores[0], CurrentProfileName="p", Accounts=[], ExchangeMailboxServerVersion="",
                 ExchangeConnectionMode=700)
    b.session = lambda: session
    b.app = lambda: NS(Version="16", Session=session)
    return b


@pytest.fixture(autouse=True)
def no_twins():
    win._TWINS, win._look, win._looked, win._SEEN, win._INBOX = {}, None, float("-inf"), {}, {}
    yield
    win._TWINS, win._look, win._SEEN, win._INBOX = {}, None, {}, {}


def mine():
    return Store("1", Folder("ana@x.com", Folder("Postvak IN", Folder("A/B", Folder("50% off")), Folder("Q", Folder("R")),
                                                 Folder("Q/R"), Folder("C")),
                             Folder("Clients"), Folder("Deleted Items")))


@pytest.mark.parametrize("path, there", [
    ("Inbox", "ana@x.com/Postvak IN"),
    ("Inbox/A%2FB", "ana@x.com/Postvak IN/A%2FB"),
    ("ana@x.com/Postvak IN/A%2fB/50% OFF", "ana@x.com/Postvak IN/A%2FB/50% off"),
    ("Inbox/A%2FB/50%25 off", "ana@x.com/Postvak IN/A%2FB/50% off"),    # as versions before wrote it
    ("Inbox/Q/R", "ana@x.com/Postvak IN/Q/R"), ("Inbox/Q%2FR", "ana@x.com/Postvak IN/Q%2FR"),
    ("clients", "ana@x.com/Clients"),
])
def test_windows_opens_folders_with_a_slash_in_the_name(path, there):
    b = backend(mine())
    f = b._folder(path)
    assert win.path_of(f) == there and b._folder(there) is f


def test_a_slash_typed_as_it_is_never_opens_another_folder():
    b = backend(mine(), Store("2", Folder("Clients/Q", Folder("x"))))
    inbox = b._folder("Inbox")
    with pytest.raises(OutlookError, match=r"No folder 'A' in .*Its folders: 'A%2FB', 'Q', .* A slash in a name is written %2F: 'A%2FB'\."):
        b._folder("Inbox/A/B")
    inbox.Folders[1].Folders.clear()  # "R" in "Q" is gone; the folder "Q/R" beside it is another one
    with pytest.raises(OutlookError, match="No folder 'R' in 'ana@x.com/Postvak IN/Q'. Its folders: none"):
        b._folder("Inbox/Q/R")
    with pytest.raises(OutlookError, match="No folder 'Q' in 'ana@x.com/Clients'"):  # nor the store "Clients/Q"
        b._folder("Clients/Q/x")
    b.session().DefaultStore.root.Folders[1].Folders.append(Folder("Q"))
    b.session().DefaultStore.root.Folders[1].Folders[0].Parent = b._folder("Clients")
    assert win.path_of(b._folder("Clients/Q")) == "ana@x.com/Clients/Q" and win.path_of(b._folder("Clients%2FQ/x")) == "Clients%2FQ/x"


def test_every_listed_path_opens_its_folder():
    b = backend(mine(), Store("2", Folder("Team/Support", Folder("In/Out"))))
    for counts in (False, True):
        paths = [f["path"] for f in b.list_folders(None, counts, 10)["folders"]]
        assert len(paths) == 10 and "Team%2FSupport/In%2FOut" in paths
        assert [win.path_of(b._folder(p)) for p in paths] == paths
    assert len(b.list_folders("Team/Support", False, 10)["folders"]) == 1 and len(b.list_folders("ana@x.com", False, 1)["folders"]) == 3
    assert [f["path"] for f in b.list_folders("ana@x.com", True, 1)["folders"]] == ["ana@x.com/Postvak IN", "ana@x.com/Clients", "ana@x.com/Deleted Items"]


def test_a_missing_folder_names_those_there_and_the_stores():
    b = backend(mine(), Store("2", Folder("Old mail"), down=True))
    with pytest.raises(OutlookError, match=r"No folder 'Nope' in 'ana@x.com/Postvak IN'. Its folders: 'A%2FB', 'Q', 'Q%2FR', 'C'\.$"):
        b._folder("Inbox/Nope/x")
    with pytest.raises(OutlookError, match=r"No folder 'Nope' in 'ana@x.com'.*No store is named 'Nope' either. Stores: 'ana@x.com', "
                                           r"'Old mail' \(can't be opened now\)\."):
        b._folder("Nope/x")
    with pytest.raises(OutlookError, match="No store named 'Clients'. Stores: 'ana@x.com'"):
        b._store("Clients")
    asked = b.session().Stores[1].asked
    for _ in range(3):
        with pytest.raises(OutlookError):
            b._folder("Nope")
    assert b.session().Stores[1].asked == asked  # the store that may be slow to fail


def later(monkeypatch, seconds):
    now = win.time.monotonic() + seconds
    monkeypatch.setattr(win.time, "monotonic", lambda: now)


def test_a_renamed_store_is_found_at_once(monkeypatch):
    old = Store("2", Folder("Old mail", Folder("x")))
    b = backend(mine(), old)
    b._folder("Old mail/x")
    old.root.Name = "Older mail"
    assert win.path_of(b._folder("Older mail/x")) == "Older mail/x"
    old.root.Name = "New mail"
    assert b._store("New mail") is old
    old.root.Name = "Newer/mail"
    assert b._store("Newer%2Fmail") is old
    old.root.Name = "Oldest"
    assert [o.name for o in b._open_stores()][1] == "Oldest" == b.status()["stores"][1]["name"]


def test_a_path_in_an_answer_never_opens_a_store(monkeypatch):
    a, c, far = *files(r"C:\a.pst", r"C:\c.pst"), Store("9", Folder("Far"), shown="Far", down=True)
    b = backend(mine(), a, c, far)
    for x in (a, c, far):
        monkeypatch.setattr(x, "GetRootFolder", lambda: (_ for _ in ()).throw(SystemExit))  # as one that never answers
    for _ in range(3):
        assert win.path_of(a.root.Folders[0]) == "Outlook Data File (a.pst)/in 2"
        later(monkeypatch, b.FOLDER_CACHE_SECONDS + 1)
    assert win.path_of(b._folder("Inbox/Q")) == "ana@x.com/Postvak IN/Q"


def test_a_label_opens_its_store_though_it_needs_none_now():
    a, c = files(r"C:\mail\a.pst", r"C:\mail\c.pst")
    b = backend(mine(), a)
    for name in ("Outlook Data File", "Outlook Data File (a.pst)", "outlook data file (A.pst in mail)", r"Outlook Data File (C:%5Cmail%5Ca.pst)"):
        assert b._folder(name + "/in 2") is a.root.Folders[0] and b._store(name) is a
    with pytest.raises(OutlookError, match="No store named 'Outlook Data File \\(c.pst\\)'"):
        b._store("Outlook Data File (c.pst)")
    twin = Store("5", Folder("Outlook Data File", Folder("in 5")), r"D:\old\a.pst")
    b.session().Stores.append(twin)  # now it fits two
    with pytest.raises(OutlookError, match=r"2 stores are named 'Outlook Data File \(a.pst\)'. Say which: 'Outlook Data File \(a.pst in mail\)', 'Outlook Data File \(a.pst in old\)'"):
        b._folder("Outlook Data File (a.pst)/in 2")


def test_the_error_names_the_part_that_is_not_there():
    b = backend(mine())
    with pytest.raises(OutlookError, match=r"No folder 'Nope' in 'ana@x.com/Clients'. Its folders: none.$"):
        b._folder("Clients/Nope/x")
    with pytest.raises(OutlookError, match="No folder 'Nope' in 'ana@x.com'.*No store is named 'Nope' either. Stores: 'ana@x.com'"):
        b._folder("Nope/x")


def test_stores_that_swap_names_are_not_taken_for_each_other():
    one, two = Store("2", Folder("Archive", Folder("x"))), Store("3", Folder("Now", Folder("x")))
    b = backend(mine(), one, two)
    assert b._store("Archive") is one and b._folder("Archive/x") is one.root.Folders[0]
    one.root.Name, two.root.Name = "Old", "Archive"
    assert b._store("Archive") is two and b._folder("Archive/x") is two.root.Folders[0]
    two.root.Name = "Old"  # both now
    with pytest.raises(OutlookError, match="2 stores are named 'Old'"):
        b._store("Old")


def test_a_renamed_store_loses_its_label_at_once():
    a, c = files(r"C:\a.pst", r"C:\c.pst")
    b = backend(mine(), a, c)
    assert win.path_of(a.root.Folders[0]) == "Outlook Data File (a.pst)/in 2"
    a.root.Name = "Mail/2020"
    assert win.path_of(a.root.Folders[0]) == "Mail%2F2020/in 2" and b._folder("Mail%2F2020/in 2") is a.root.Folders[0]


def test_paths_follow_stores_that_open_and_close(monkeypatch):
    a, c = files(r"C:\a.pst", r"C:\c.pst")
    b = backend(mine(), a)
    message_in = a.root.Folders[0]
    assert win.path_of(message_in) == "Outlook Data File/in 2"
    b.session().Stores.append(c)
    later(monkeypatch, 2)
    assert win.path_of(message_in) == "Outlook Data File (a.pst)/in 2" and b._folder(win.path_of(message_in)) is message_in
    b.session().Stores.remove(c)
    later(monkeypatch, 2)
    assert win.path_of(message_in) == "Outlook Data File/in 2" and b._folder(win.path_of(message_in)) is message_in
    later(monkeypatch, 2)
    monkeypatch.setattr(b, "_stores", lambda: 1 / 0)
    win._look = b._open_stores
    assert win.path_of(message_in) == "Outlook Data File/in 2"  # a look that fails does not lose the message


def test_what_tells_stores_apart_is_kept_like_their_names():
    asked = []

    class Slow(Store):
        @property
        def FilePath(self):
            asked.append(self.StoreID)
            return self.file

        @FilePath.setter
        def FilePath(self, file):
            self.file = file
    b = backend(mine(), *(Slow(n, Folder("Outlook Data File", Folder("x")), rf"C:\{n}.pst") for n in "23"))
    for _ in range(3):
        b._folder("Outlook Data File (2.pst)/x")
    assert asked == ["2", "3"]


def test_a_store_that_never_answers_is_not_waited_for_twice():
    stuck = Store("2", Folder("Archive"))
    stuck.GetRootFolder = lambda: (_ for _ in ()).throw(SystemExit)  # the call is given up on: nothing after it runs
    b = backend(mine(), stuck)
    with pytest.raises(SystemExit):
        b._folder("Clients")
    assert win.path_of(b._folder("Clients")) == "ana@x.com/Clients"
    assert "did not answer" in b._open_stores()[1].why


def test_a_store_that_cant_be_opened_does_not_stop_the_others():
    gone = Store("2", Folder("Archive", Folder("2020")), down=True)
    b = backend(mine(), gone)
    assert win.path_of(b._folder("Inbox/Q")) == "ana@x.com/Postvak IN/Q" and win.path_of(b._folder("ana@x.com/Clients")) == "ana@x.com/Clients"
    assert gone.asked == 1  # not asked for every path
    listed = b.list_folders(None, False, 10)
    assert len(listed["folders"]) == 9 and listed["stores_not_opened"][0]["store"] == "Archive"
    assert "not available" in listed["stores_not_opened"][0]["error"]
    assert gone.asked == 1 and b.list_folders(None, False, 10) == listed and gone.asked == 1  # nor for every listing
    assert b.list_folders(None, False, 10, refresh=True) == listed and gone.asked == 2
    status = b.status()["stores"]
    assert [s["name"] for s in status] == ["ana@x.com", "Archive"] and "not available" in status[1]["cannot_open"] and status[0]["default"]
    with pytest.raises(OutlookError, match="can't open the store 'Archive' now.*not available"):
        b._folder("Archive/2020")
    gone.down = False
    assert win.path_of(b._folder("Archive/2020")) == "Archive/2020" and "stores_not_opened" not in b.list_folders(None, False, 10)


def files(*names):
    return [Store(str(i), Folder("Outlook Data File", Folder(f"in {i}")), n) for i, n in enumerate(names, 2)]


def test_stores_that_share_a_name_are_told_apart():
    a, c = files(r"C:\mail\a.pst", r"C:\mail\c.pst")
    b = backend(mine(), a, c)
    assert win.path_of(c.root.Folders[0]) == "Outlook Data File (c.pst)/in 3"  # before any path was looked up
    with pytest.raises(OutlookError, match=r"2 stores are named 'Outlook Data File'. Say which: 'Outlook Data File \(a.pst\)', 'Outlook Data File \(c.pst\)'"):
        b._folder("outlook data file/x")
    assert b._folder("outlook data file (C.pst)/in 3") is c.root.Folders[0]
    paths = [f["path"] for f in b.list_folders(None, False, 5)["folders"]]
    assert [win.path_of(b._folder(p)) for p in paths] == paths and b._store("Outlook Data File (a.pst)") is a
    assert [s["name"] for s in b.status()["stores"]][1:] == ["Outlook Data File (a.pst)", "Outlook Data File (c.pst)"]


def test_names_of_their_own_whatever_the_order():
    one, two, other = files(r"C:\2023\Archive.pst", r"D:\2024\archive.pst", r"C:\x\b.pst")
    deep, deeper = files(r"C:\x\in\a.pst", r"C:\y\in\a.pst")
    shared = [Store(sid, Folder("Info")) for sid in "78"]
    for x in shared:
        x.ExchangeStoreType = 1
    label = lambda *stores: {x: o.name for x, o in zip(stores, backend(*stores)._open_stores())}  # noqa: E731
    names = label(one, two, other)
    assert list(names.values()) == ["Outlook Data File (Archive.pst in 2023)", "Outlook Data File (archive.pst in 2024)", "Outlook Data File (b.pst)"]
    assert label(other, two, one) == names and label(one, other)[one] == "Outlook Data File (Archive.pst)"
    assert list(label(deep, deeper).values()) == [r"Outlook Data File (C:\x\in\a.pst)", r"Outlook Data File (C:\y\in\a.pst)"]
    marks = label(*shared)
    assert len({*marks.values()}) == 2 and all(n.startswith("Info (shared mailbox ") for n in marks.values()) and label(*shared[::-1]) == marks
    for stores in ([one, two, other], [deep, deeper], shared):
        b = backend(mine(), *stores)
        for x in stores:
            assert b._folder(win.path_of(x.root)) is x.root


def test_a_second_store_of_the_name_shows_in_the_kept_folder_list():
    a, c = files(r"C:\a.pst", r"C:\c.pst")
    b = backend(mine(), a)
    assert [f["path"] for f in b.list_folders("Outlook Data File", False, 5)["folders"]] == ["Outlook Data File/in 2"]
    b.session().Stores.append(c)
    assert [f["path"] for f in b.list_folders("Outlook Data File (a.pst)", False, 5)["folders"]] == ["Outlook Data File (a.pst)/in 2"]


def test_a_search_below_a_folder_with_a_slash_in_its_name():
    b = backend(mine())
    all_ = {f.EntryID: f for f in (b._folder(e["path"]) for e in b.list_folders(None, False, 9)["folders"])}
    b.session().GetFolderFromID = lambda id, sid: all_[id]
    assert [win.path_of(f) for f in b._cached_mail_folders(b._folder("Inbox/A%2FB"), "subfolders")] == \
        ["ana@x.com/Postvak IN/A%2FB", "ana@x.com/Postvak IN/A%2FB/50% off"]
    # Another store of the same name opens between the walk and the search.
    tree = b._tree(b.session().DefaultStore)
    b._tree = lambda store, refresh=False: [{**e, "path": e["path"].replace("ana@x.com", "ana@x.com (mailbox)")} for e in tree]
    assert len(b._cached_mail_folders(b._folder("Inbox/A%2FB"), "subfolders")) == 2
    assert len(b._cached_mail_folders(b._folder("ana@x.com"), "subfolders")) == 1 + sum(e["type"] == 0 for e in tree)


def test_rules_of_the_store_that_is_named():
    old = Store("2", Folder("Team/Support"))
    b = backend(mine(), old)
    old.GetRules = lambda: (_ for _ in ()).throw(RuntimeError("this one's"))
    for name in ("Team/Support", "Team%2FSupport", "team/support "):
        with pytest.raises(RuntimeError, match="this one's"):
            b.list_rules(name)


def test_a_store_called_inbox_is_not_the_inbox():
    odd = Store("2", Folder("Inbox", Folder("x")), r"C:\inbox.pst")
    b = backend(mine(), odd)
    assert win.path_of(b._folder("Inbox")) == "ana@x.com/Postvak IN"
    assert win.path_of(odd.root.Folders[0]) == "Inbox (inbox.pst)/x" and b._folder("Inbox (inbox.pst)/x") is odd.root.Folders[0]


def test_a_folder_of_the_users_own_called_inbox():
    """In a mailbox whose own Inbox is "Postvak IN", "Inbox" in a path is that one."""
    mbox = Store("1", Folder("ana@x.com", Folder("Postvak IN", Folder("Q")), Folder("Inbox", Folder("Inbox"), Folder("A/B")), Folder("Deleted Items")))
    b = backend(mbox)
    own, made = mbox.root.Folders[:2]
    for counts in (False, True):
        paths = [f["path"] for f in b.list_folders(None, counts, 5)["folders"]]
        assert paths == ["ana@x.com/" + p for p in ("Postvak IN", "Postvak IN/Q", "%49nbox", "%49nbox/Inbox", "%49nbox/A%2FB", "Deleted Items")]
        assert [win.path_of(b._folder(p)) for p in paths] == paths
    assert b._folder("Inbox") is own and b._folder("ana@x.com/Inbox/Q") is own.Folders[0]
    assert b._folder("%49nbox") is made and b._folder("ana@x.com/%49NBOX/inbox") is made.Folders[0]
    own.Name = "Inbox"  # now in English, and the other one renamed
    made.Name = "Mine"
    for counts in (True, False):
        win._INBOX["1"] = float("inf"), False  # as it was asked a moment ago
        assert [f["path"] for f in b.list_folders(None, counts, 1, refresh=True)["folders"]][:2] == ["ana@x.com/Inbox", "ana@x.com/Mine"]
    assert win.path_of(own.Folders[0]) == "ana@x.com/Inbox/Q"


def test_a_store_without_an_inbox_writes_the_name_as_it_is():
    data = Store("2", Folder("Old", Folder("Inbox", Folder("x"))))  # GetDefaultFolder fails
    b = backend(mine(), data)
    assert win.path_of(data.root.Folders[0].Folders[0]) == "Old/Inbox/x"


def test_a_folder_list_that_is_kept_asks_the_store_only_for_its_name(monkeypatch):
    mbox = mine()
    b = backend(mbox)
    first = b.list_folders(None, False, 5)
    asked = mbox.asked
    monkeypatch.setattr(mbox, "GetDefaultFolder", None, raising=False)  # nor what its Inbox is called: no path here hangs on it
    assert b.list_folders(None, False, 5) == first and mbox.asked == asked + 1 and win._INBOX == {}
    monkeypatch.undo()
    b.list_folders(None, False, 5, refresh=True)
    assert mbox.asked == asked + 3
    later(monkeypatch, b.FOLDER_CACHE_SECONDS + 1)
    b.list_folders(None, False, 5)
    assert mbox.asked == asked + 5


def test_a_kept_folder_list_follows_a_store_that_is_renamed():
    """Its old name may be another store's by now."""
    old = Store("2", Folder("Archive", Folder("Clients")), r"C:\a.pst")
    b = backend(mine(), old)
    assert b.list_folders("Archive", False, 1)["folders"][0]["path"] == "Archive/Clients"
    old.root.Name = "Archive 2025"
    assert b.list_folders("Archive 2025", False, 1)["folders"][0]["path"] == "Archive 2025/Clients"
    new = Store("3", Folder("Archive", Folder("Clients")), r"C:\b.pst")
    b.session().Stores.append(new)
    paths = [f["path"] for f in b.list_folders(None, False, 1)["folders"]][-2:]
    assert paths == ["Archive 2025/Clients", "Archive/Clients"] and [b._folder(p) for p in paths] == [old.root.Folders[0], new.root.Folders[0]]


def test_a_store_renamed_to_the_name_of_another_gets_a_label_at_once():
    a, c = Store("2", Folder("Archive", Folder("x")), r"C:\a.pst"), Store("3", Folder("Old", Folder("y")), r"C:\c.pst")
    b = backend(mine(), a, c)
    b.list_folders(None, False, 1)
    c.root.Name = "Archive"
    assert win.path_of(c.root.Folders[0]) == "Archive (c.pst)/y" and b._folder("Archive (c.pst)/y") is c.root.Folders[0]


def test_a_store_that_does_not_say_what_its_inbox_is_called(monkeypatch):
    mbox = Store("1", Folder("ana@x.com", Folder("Postvak IN"), Folder("Inbox", Folder("Q"))))
    b, made, asked, says = backend(mbox), mbox.root.Folders[1], [], mbox.GetDefaultFolder

    def busy(kind):
        asked.append(kind)
        raise RuntimeError("busy")
    monkeypatch.setattr(mbox, "GetDefaultFolder", busy, raising=False)
    monkeypatch.setattr(b, "_renamed_defaults", lambda s: {})
    assert [f["path"] for f in b.list_folders(None, False, 5)["folders"]][1:] == ["ana@x.com/Inbox", "ana@x.com/Inbox/Q"]
    for _ in range(5):
        win.path_of(made.Folders[0])
    assert len(asked) == 1  # not again for every path
    walks = []
    flags = b._flags
    monkeypatch.setattr(b, "_flags", lambda f: walks.append(f) or flags(f))
    b.list_folders(None, False, 5)
    assert walks == []  # kept all the same: a walk may take seconds
    monkeypatch.setattr(mbox, "GetDefaultFolder", says, raising=False)
    later(monkeypatch, 61)
    # but no longer than that, as now it would open the other folder
    assert [f["path"] for f in b.list_folders(None, False, 5)["folders"]][1:] == ["ana@x.com/%49nbox", "ana@x.com/%49nbox/Q"] and walks
    monkeypatch.setattr(mbox, "GetDefaultFolder", busy, raising=False)
    later(monkeypatch, 122)
    assert win.path_of(made.Folders[0]) == "ana@x.com/%49nbox/Q" and len(asked) == 2  # what it said last


def test_a_new_data_file_whose_inbox_has_no_name_yet(monkeypatch):
    mbox = Store("1", Folder("ana@x.com", Folder(""), Folder("Inbox", Folder("Q"))))
    b, made = backend(mbox), mbox.root.Folders[1]
    monkeypatch.setattr(mbox, "GetDefaultFolder", lambda kind: mbox.root.Folders[0], raising=False)
    assert win.path_of(made) == "ana@x.com/Inbox"
    mbox.root.Folders[0].Name = "Postvak IN"
    later(monkeypatch, 61)
    assert win.path_of(made) == "ana@x.com/%49nbox" and b._folder("ana@x.com/%49nbox") is made


def test_a_store_not_opened_yet_goes_by_the_name_in_the_folder_pane():
    """An answer from another store must not name this one's, though Outlook's
    display name for it says something else."""
    a = Store("2", Folder("Archive", Folder("x")), r"C:\a.pst")
    c = Store("3", Folder("Archive", Folder("y")), r"C:\c.pst", shown="c.pst")
    b = backend(mine(), a, c)
    b._store("ana@x.com")
    b._named = {sid: hit for sid, hit in b._named.items() if sid != "3"}  # c was opened since
    del win._SEEN["3"]
    b._look_at_stores()  # a moment ago, when nothing told the name of c
    assert win._TWINS == {}
    assert win.path_of(c.root.Folders[0]) == "Archive (c.pst)/y" and win.path_of(a.root.Folders[0]) == "Archive (a.pst)/x"
    assert b._folder("Archive (c.pst)/y") is c.root.Folders[0]


class Mail:
    MessageClass, Sent, Subject, ConversationTopic = "IPM.Note", True, "plan", "plan"

    def __init__(self, id, folder, day):
        self.EntryID, self.Parent, self.day = id, folder, day


def conversation(there, start, limit, topic=False, lost=(), with_deleted=False, no_store_ids=""):
    """b.conversation over `there` (mails), as Outlook hands their table over: in no order."""
    class Rows:
        def __init__(self, mails):
            self.mails, self.Columns, self.read = list(mails), NS(Add=self.add), 0
            self.GetRowCount = lambda n=len(self.mails): n

        def add(self, name):
            if no_store_ids == "column" and name == win.PR_STORE_ENTRYID:
                raise RuntimeError("not known")

        def Sort(self, by, down):
            assert by == "[ReceivedTime]"
            self.mails.sort(key=lambda m: m.day, reverse=down)

        @property
        def EndOfTable(self):
            return not self.mails

        def GetNextRow(self):
            m = self.mails.pop(0)
            self.read += 1
            assert self.read <= limit  # a long one is not read to its end

            class Row:
                def __call__(self, name):
                    return {"EntryID": m.EntryID, "ReceivedTime": dt.datetime(2026, 1, 1) + dt.timedelta(days=m.day)}[name]

                def BinaryToString(self, name):
                    assert name == win.PR_STORE_ENTRYID
                    if no_store_ids == "row":
                        raise RuntimeError("not found")
                    return "" if no_store_ids else m.Parent.StoreID
            return Row()
    by_id = {(m.EntryID, m.Parent.StoreID): m for m in [*there, start]}

    def opened(id, sid=None):
        if id in lost or (sid and (id, sid) not in by_id):
            raise RuntimeError("not found")
        return next(m for (i, s), m in by_id.items() if i == id and sid in (None, s))
    b = backend(start.Parent.Store or start.Parent.Parent.Store)
    session = b.session()
    session.GetItemFromID, session.CompareEntryIDs = opened, lambda x, y: x == y
    for f in {id(f): f for m in [*there, start] for f in m.Parent.Parent.Folders}.values():
        f.Store = f.Store or f.Parent.Store
        f.GetTable = lambda flt, f=f: Rows(m for m in there if m.Parent is f)
        f.PropertyAccessor.GetProperty = lambda name: False
    start.GetConversation = (lambda: 1 / 0) if topic else lambda: NS(GetTable=lambda: Rows(there))
    return b.conversation(start.EntryID, limit, with_deleted)


@pytest.mark.parametrize("topic", [False, True])
def test_a_long_conversation_keeps_its_newest_messages(topic):
    top = mine().root
    clients = top.Folders[1]
    top.Folders = [clients, top.Folders[2]]
    mails = [Mail(str(n), clients, n) for n in range(30)]
    out = conversation(mails[::-2] + mails[::2], mails[29], 10, topic)
    assert [i["id"] for i in out["items"]] == [str(n) for n in range(29, 19, -1)] and out["left_out"] == 20 and not out["unopened"]
    out = conversation(mails, mails[3], 10, topic)  # asked about an old one: it stays in
    assert out["items"][-1] == {"id": "3", "deleted": False, "draft": False, "start": True} and len(out["items"]) == 11
    assert out["left_out"] == 19
    gone = Mail("x", top.Folders[1], 1)  # in Deleted Items, which Outlook leaves out of its conversations
    out = conversation(mails, gone, 10, topic)
    assert out["left_out"] == 20 and out["items"][-1]["id"] == "x" and out["deleted_left_out"] == 0


@pytest.mark.parametrize("missing", ["column", "row", "value"])
def test_a_conversation_whose_rows_do_not_say_their_store(missing):
    clients = mine().root.Folders[1]
    mails = [Mail(str(n), clients, n) for n in range(3)]
    out = conversation(mails, mails[0], 10, no_store_ids=missing)
    assert [i["id"] for i in out["items"]] == ["2", "1", "0"] and out["unopened"] == 0


def test_by_topic_deleted_messages_do_not_push_others_out():
    top = mine().root
    clients, bin_ = top.Folders[1:3]
    top.Folders = [clients, bin_]
    mails = [Mail(str(n), clients, n) for n in range(3)] + [Mail(f"gone{n}", bin_, 50 + n) for n in range(12)]
    out = conversation(mails, mails[0], 5, topic=True)
    assert [i["id"] for i in out["items"]] == ["2", "1", "0", "gone11", "gone10"]
    assert (out["left_out"], out["deleted_left_out"]) == (0, 10) and [i["deleted"] for i in out["items"]] == [False] * 3 + [True] * 2
    out = conversation(mails, mails[2], 5, topic=True, with_deleted=True)  # asked for: the newest of all
    assert [i["id"] for i in out["items"]] == ["gone11", "gone10", "gone9", "gone8", "gone7", "2"] and (out["left_out"], out["deleted_left_out"]) == (2, 7)
    inside = Folder("A deleted folder")
    inside.Parent, bin_.Folders = bin_, [inside]
    clients_and_inside = [Mail("live", clients, 1), Mail("in it", inside, 9)]
    for by_topic in (True, False):
        out = conversation(clients_and_inside, clients_and_inside[0], 5, topic=by_topic)
        assert {i["id"]: i["deleted"] for i in out["items"]} == {"live": False, "in it": True} and out["left_out"] == 0
    bin_.Folders = []
    out = conversation(mails, mails[3], 5, topic=True)  # one in Deleted Items asked about
    assert out["items"][-1]["id"] == "gone0" and (out["left_out"], out["deleted_left_out"]) == (0, 9)


def test_a_conversation_takes_in_messages_kept_in_another_store():
    old = Store("2", Folder("Archive", Folder("2025"), Folder("Deleted Items"))).root
    here = mine().root.Folders[1]
    mails = [Mail("a", here, 3), Mail("b", old.Folders[0], 2), Mail("c", old.Folders[1], 1)]
    for f in old.Folders:
        f.Store = old.Store
    out = conversation(mails, mails[0], 10)
    assert [(i["id"], i["deleted"]) for i in out["items"]] == [("a", False), ("b", False), ("c", True)] and out["unopened"] == 0
    assert conversation(mails, mails[0], 10, lost={"b"})["unopened"] == 1


def test_the_answer_says_what_a_conversation_leaves_out(monkeypatch):
    from ms_outlook_mcp import backend as be
    from ms_outlook_mcp.tools import GetConversation, get_conversation
    fake = NS(conversation=lambda id, limit, with_deleted: {"topic": "plan", "items": [{"id": "1"}, {"id": "2"}], "left_out": 7, "unopened": 1},
              get_message=lambda id, body, n: {"id": id, "sent": f"2026-01-0{id}", "body": "x"})
    monkeypatch.setattr(be, "backend", lambda: fake)
    out = get_conversation(GetConversation(id="1", limit=1))
    assert out["older_left_out"] == 8 and out["could_not_open"] == 1 and [m["id"] for m in out["messages"]] == ["2"]


def test_the_message_asked_about_is_always_shown(monkeypatch):
    from ms_outlook_mcp import backend as be
    from ms_outlook_mcp.tools import GetConversation, get_conversation
    items = [{"id": str(n), "start": n == 2, "deleted": n == 5} for n in range(1, 7)]
    fake = NS(conversation=lambda id, limit, with_deleted: {"topic": "plan", "items": items, "left_out": 1, "deleted_left_out": 4},
              get_message=lambda id, body, n: {"id": id, "sent": f"2026-01-0{id}", "body": "x"})
    monkeypatch.setattr(be, "backend", lambda: fake)
    for limit, deleted, ids, older, hidden in ((3, False, ["2", "4", "6"], 3, 5), (1, False, ["2"], 5, 5), (9, False, ["1", "2", "3", "4", "6"], 1, 5),
                                               (3, True, ["2", "5", "6"], 8, None)):
        out = get_conversation(GetConversation(id="2", limit=limit, include_deleted=deleted))
        assert [m["id"] for m in out["messages"]] == ids and out["older_left_out"] == older and out.get("in_deleted_items") == hidden


# -- the Mac --------------------------------------------------------------------
class Prop:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


class MacFolder:
    def __init__(self, name, *inside):
        self.name, self.mail_folders, self.container, self.account = Prop(name), Prop(list(inside)), None, None

    def join(self, up, acct):
        self.container, self.account = Prop(up), Prop(acct)
        for f in self.mail_folders.get():
            f.join(self, acct)


class Account(MacFolder):
    def __init__(self, name, email, *inside):
        super().__init__(name, *inside)
        self.email_address, self.inbox = Prop(email), Prop(inside[0] if inside else None)
        for f in inside:
            f.join(self, self)


def mac(*accounts, **things):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = MacBackend()
    b._accounts = lambda: [("exchange", a) for a in accounts]
    b.app = lambda: NS(default_account=Prop(accounts[0]), calendars=Prop([]), address_books=Prop([]), task_folders=Prop([]),
                       **{}) if not things else NS(**{"default_account": Prop(accounts[0]), "calendars": Prop([]), "address_books": Prop([]),
                                                     "task_folders": Prop([]), **{k: Prop(v) for k, v in things.items()}})
    return b


def in_account(name, acct):
    f = MacFolder(name)
    f.account = Prop(acct)
    return f


def test_mac_folders_with_a_slash_in_the_name():
    acct = Account("Work/Home", "ben@x.com", MacFolder("Inbox", MacFolder("A/B", MacFolder("50% off")), MacFolder("Q", MacFolder("R")), MacFolder("Q/R")))
    b = mac(acct)
    paths = [f["path"] for f in b.list_folders(None, False, 10)["folders"]]
    assert paths == ["Work%2FHome/Inbox", "Work%2FHome/Inbox/A%2FB", "Work%2FHome/Inbox/A%2FB/50% off", "Work%2FHome/Inbox/Q",
                     "Work%2FHome/Inbox/Q/R", "Work%2FHome/Inbox/Q%2FR"]
    assert [b._folder_path(b._folder(p)[1]) for p in paths] == paths
    for typed in ("Inbox/a%2fb", "ben@x.com/Inbox/A%2FB", "work%2Fhome/inbox/a%2Fb"):
        assert b._folder_path(b._folder(typed)[1]) == paths[1]
    with pytest.raises(OutlookError, match="No folder 'Nope' in 'Work%2FHome/Inbox'. Its folders: 'A%2FB', 'Q', 'Q%2FR'"):
        b._folder("Inbox/Nope")
    with pytest.raises(OutlookError, match="No folder 'Nope' in 'Work%2FHome'"):
        b._folder("ben@x.com/Nope")
    with pytest.raises(OutlookError, match="No folder 'A' in .* A slash in a name is written %2F: 'A%2FB'"):
        b._folder("Inbox/A/B")
    assert b._account("Work/Home") is acct and b._account("Ben@x.com") is acct
    with pytest.raises(OutlookError, match="No account named 'Home'. Accounts: 'Work%2FHome'"):
        b._account("Home")


def test_mac_calendars_contacts_and_tasks_with_a_slash_in_the_name():
    ben, eve = Account("Ben", "ben@x.com"), Account("Eve", "eve@x.com")
    cal, book, todo = in_account("On/Off", eve), in_account("A/B", ben), in_account("Do/Done", eve)
    b = mac(ben, eve, calendars=[in_account("Calendar", ben), cal], address_books=[in_account("Contacts", ben), book], task_folders=[todo])
    for path in ("Eve/On%2FOff", "eve@x.com/on%2Foff"):
        assert b._calendar(path, None) == (eve, cal)
    assert b._calendar(None, None)[0] is ben and b._book("A%2FB") is book and b._book("Ben/A%2FB") is book and b._book(None).name.get() == "Contacts"
    assert b._task_folder("Eve/Do%2FDone") == (eve, todo)
    for path in ("Eve/On/Off", "Eve/On%2FOff/x"):
        with pytest.raises(OutlookError, match="No calendar 'On.* in 'Eve'. There: 'On%2FOff'"):
            b._calendar(path, None)
    with pytest.raises(OutlookError, match="No tasks folder 'Tasks' in 'Ben'. There: none"):
        b._task_folder(None)
    assert [f["path"] for f in b.list_folders("Eve", False, 3)["folders"]] == ["Eve/Do%2FDone", "Eve/On%2FOff"]
    for look, what in ((lambda p: b._calendar(p, None), "calendar"), (b._book, "contacts folder"), (b._task_folder, "tasks folder")):
        with pytest.raises(OutlookError, match=f"No {what} 'Dan/x' in 'Ben'. There: .* No account is named 'Dan' either. Accounts: 'Ben', 'Eve'"):
            look("Dan/x")


def test_mac_accounts_that_share_a_name():
    one, two = Account("Exchange", "ana@x.com", MacFolder("Inbox")), Account("Exchange", "ben@x.com", MacFolder("Inbox"))
    b = mac(one, two)
    with pytest.raises(OutlookError, match="2 accounts go by 'Exchange': 'Exchange' <ana@x.com>, 'Exchange' <ben@x.com>"):
        b._folder("Exchange/Inbox")
    assert b._folder("ben@x.com/Inbox")[0] is two


def test_mac_searches_a_whole_account_and_makes_folders_where_told():
    acct = Account("Ben", "ben@x.com", MacFolder("Inbox", MacFolder("Q")), MacFolder("Sent"))
    b, made, looked = mac(acct), [], []
    app = b.app()
    app.make = lambda new, at, with_properties: made.append(at) or MacFolder("New")
    app.messages = None
    b.app = lambda: app

    def messages(name):
        return type("Messages", (), {"__getitem__": lambda _s, _cond: looked.append(name) or NS(id=Prop([]))})()
    for f in b._all_folders(acct.mail_folders.get()):
        f.messages = messages(f.name.get())
    from ms_outlook_mcp.search import Criteria
    for folder, scope, there in (("Ben", "store", ["Inbox", "Q", "Sent"]), ("ben@x.com/Inbox", "store", ["Inbox", "Q", "Sent"]),
                                 ("Ben/Inbox", "subfolders", ["Inbox", "Q"]), ("Inbox", "folder", ["Inbox"])):
        b.search_messages(Criteria(subject="x"), folder, scope, 5)
        assert looked == there
        looked.clear()
    b.create_folder("Ben", "New")
    b.create_folder("Ben/Inbox", "New")
    assert made == [acct, acct.inbox.get()]


def test_an_odd_date_header_is_no_date(monkeypatch):
    from ms_outlook_mcp import backend as be
    be.parse_headers("Message-ID: <a>\nDate: Mon, 1 Jan 0001 00:00:00\n\n")
    for wrong in (OSError, OverflowError, ValueError):
        monkeypatch.setattr("email.utils.parsedate_to_datetime", lambda text: NS(tzinfo=1, timestamp=lambda: (_ for _ in ()).throw(wrong())))  # noqa: B023
        assert be.parse_headers("Message-ID: <a>\nDate: x\n\n")["date"] is None


def test_a_date_header_without_a_zone_is_utc(monkeypatch):
    import time

    from ms_outlook_mcp import backend as be
    if hasattr(time, "tzset"):  # whatever zone the computer is in
        monkeypatch.setenv("TZ", "Asia/Tokyo")
        time.tzset()
    try:
        dates = [be.parse_headers(f"Date: 1 Dec 2026 {when}\n\n")["date"] for when in ("09:00:00 +0000", "09:00:00 -0000", "09:00:00", "11:00:00 +0200")]
        assert len(set(dates)) == 1 and dates[0] == dt.datetime(2026, 12, 1, 9, tzinfo=dt.timezone.utc).timestamp()
    finally:
        monkeypatch.undo()
        if hasattr(time, "tzset"):
            time.tzset()


def test_a_folder_name_that_is_there_already():
    from ms_outlook_mcp.tools import folder_name
    b, made = backend(mine()), []
    b._folder("Inbox/Q").Folders.append(Folder("kept "))
    inbox = b._folder("Inbox/Q")
    inbox.Folders = type("Folders", (list,), {"Add": lambda self, name, kind: made.append(name) or 1 / 0})(inbox.Folders)
    for name in ("r", "R", "KEPT"):
        with pytest.raises(OutlookError, match="already has a folder"):
            b.create_folder("Inbox/Q", name)
    assert made == [] and folder_name(" New ") == "New"
    for name in (" ", "a/b", "a\\b"):
        with pytest.raises(OutlookError):
            folder_name(name)


def test_mac_conversation_keeps_its_newest_messages():
    pytest.importorskip("appscript")
    from appscript import k
    from ms_outlook_mcp.backend.mac import MacBackend

    def headers(n):
        return (f"Message-ID: <{n}@x>\rReferences: <0@x>\r" + ("" if n in (2, 5) else f"Date: {n + 1} Dec 2026 09:00:00 +0200\r")) if n else \
            "Message-ID: <0@x>\rDate: 1 Dec 2026 09:00:00 +0200\r"
    order = [3, 0, 5, 1, 4, 2]  # folder by folder, in no order; 5 is a draft, without a date
    came = lambda **times: Prop([times.get(f"m{n}", k.missing_value) for n in order])  # noqa: E731
    found = NS(id=Prop(order), subject=Prop(["plan"] * 6), headers=Prop([headers(n) for n in order]), time_received=came())
    folder = NS(id=Prop(9), messages={}, mail_folders=Prop([]))
    folder.messages = type("M", (), {"__getitem__": lambda _s, _t: found})()
    acct = NS(deleted_items=Prop(NS(id=Prop(8))), mail_folders=Prop([folder]))
    b = object.__new__(MacBackend)
    b._message = lambda id: NS(account=Prop(acct), headers=Prop(headers(int(id))), subject=Prop("plan"), id=Prop(int(id)))
    # Message 2, sent from here, has no Date header; Outlook knows when it went. The draft, 5, never did.
    b.app = lambda: NS(messages=NS(ID=lambda n: NS(was_sent=Prop(n != 5), time_sent=Prop(dt.datetime(2026, 12, 3) if n == 2 else None))))
    out = b.conversation("4", 3)
    assert [i["id"] for i in out["items"]] == ["5", "4", "3"] and out["left_out"] == 3 and out["items"][0]["draft"]
    assert [i["id"] for i in b.conversation("0", 3)["items"]] == ["5", "4", "0"]  # the one asked about stays in
    # A sender's clock may be off: message 1 came in last, whatever its Date header says.
    found.time_received = came(m1=dt.datetime(2026, 12, 20), m4=dt.datetime(2026, 11, 1))
    assert [i["id"] for i in b.conversation("4", 4)["items"]] == ["5", "1", "3", "4"]
    slow = type("CommandError", (Exception,), {"errornumber": -1712})
    found.time_received = type("Slow", (), {"get": lambda _s: (_ for _ in ()).throw(slow())})()
    with pytest.raises(slow):
        b.conversation("4", 4)
    assert len(b.conversation("4", 6)["items"]) == 6  # not asked when none is left out
    found.time_received = came()
    known = b.app
    b.app = lambda: NS(messages=NS(ID=lambda n: NS(was_sent=Prop(True), time_sent=found.time_received if n != 2 else type("Slow", (), {"get": lambda _s: (_ for _ in ()).throw(slow())})())))
    with pytest.raises(slow):  # not asked again for every message, each a minute
        b.conversation("4", 4)
    b.app = known
    acct.deleted_items = Prop(NS(id=Prop(9)))  # all of it is in Deleted Items
    out = b.conversation("4", 3)
    assert out["left_out"] == 0 and out["deleted_left_out"] == 3
    trash = NS(id=Prop(8), mail_folders=Prop([]), messages=type("M", (), {"__getitem__": lambda _s, _t: NS(
        id=Prop([7]), subject=Prop(["plan"]), headers=Prop([headers(7)]), time_received=Prop([k.missing_value]))})())
    acct.deleted_items, acct.mail_folders = Prop(NS(id=Prop(8))), Prop([trash, folder])
    out = b.conversation("4", 6)
    assert "7" not in [i["id"] for i in out["items"]] and (out["left_out"], out["deleted_left_out"]) == (0, 1)  # the newest, but deleted
    out = b.conversation("4", 6, True)
    assert "7" in [i["id"] for i in out["items"]] and (out["left_out"], out["deleted_left_out"]) == (1, 0)


class Here(MacFolder):
    """On My Computer: a folder without an account, whose own ones have fixed ids."""

    def __init__(self, name, *inside):
        super().__init__(name, *inside)
        self.mail_folders = type("Folders", (), {"get": lambda _s: list(inside), "id": Prop([f.id.get() for f in inside])})()
        for f in inside:
            f.join(self, k_missing())

    def at(self, n):
        return next(f for f in self.mail_folders.get() if f.id.get() == n)


def k_missing():
    from appscript import k
    return k.missing_value


def here_folder(n, name, *inside, messages=0):
    f = MacFolder(name, *inside)
    f.id, f.count, f.unread_count = Prop(n), lambda each: messages, Prop(0)
    return f


def with_here(acct, here):
    b = mac(acct, on_my_computer=here)
    app = b.app()
    app.mail_folders = NS(ID=lambda n: Prop(here.at(n)))
    app.version = Prop("16")
    b.app = lambda: app
    return b


def test_mac_folders_on_my_computer_go_by_path():
    pytest.importorskip("appscript")
    own = [here_folder(n, name) for n, name in ((1, "Posteingang"), (4, "Entwürfe"), (5, "Deleted Items"))]
    mine_ = here_folder(120, "Old/2020", here_folder(121, "Q"))
    here = Here("Auf meinem Computer", *own, mine_)
    acct = Account("Ben", "ben@x.com", MacFolder("Inbox"))
    b = with_here(acct, here)
    for name in ("On My Computer", "on my computer", "Auf meinem Computer"):
        got, f = b._folder(name + "/Old%2F2020/q")
        assert f is mine_.mail_folders.get()[0] and b._folder_path(f) == "Auf meinem Computer/Old%2F2020/Q" and got.place is here
        paths = [x["path"] for x in b.list_folders(name, False, 5)["folders"]]
        assert paths == ["Auf meinem Computer/" + p for p in ("Posteingang", "Entwürfe", "Deleted Items", "Old%2F2020", "Old%2F2020/Q")]
        assert [b._folder_path(b._folder(p)[1]) for p in paths] == paths
    assert b._folder("On My Computer/Inbox")[1] is own[0] and b._folder("On My Computer/Drafts")[1] is own[1]
    assert [x["path"] for x in b.list_folders(None, False, 1)["folders"]][:2] == ["Ben/Inbox", "Auf meinem Computer/Posteingang"]
    assert b.list_folders("On My Computer", False, 1)["folders"][0]["default"] == "Inbox"
    for path in ("On My Computer/Inbox", "On My Computer/Deleted Items"):
        with pytest.raises(OutlookError, match="one of Outlook's own folders"):
            b.rename_folder(path, "x")
    with pytest.raises(OutlookError, match="Name a folder inside"):
        b._folder("On My Computer")
    made = []
    b.app().make = lambda new, at, with_properties: made.append(at) or here_folder(9, "x")
    b.create_folder("On My Computer", "x")
    b.create_folder("On My Computer/Old%2F2020", "x")
    assert made == [here, mine_]
    with pytest.raises(OutlookError, match="already stands for 'Auf meinem Computer/Posteingang'"):
        b.create_folder("On My Computer", "Inbox")


def test_mac_an_account_goes_before_on_my_computer():
    pytest.importorskip("appscript")
    acct = Account("On My Computer", "ben@x.com", MacFolder("Inbox"))
    b = with_here(acct, Here("On My Computer", here_folder(1, "Inbox")))
    assert b._folder("On My Computer/Inbox")[1] is acct.inbox.get() and b._this_mac("On My Computer") is None
    b = with_here(acct, Here("On My Computer", here_folder(1, "Inbox", messages=3)))  # its paths would open the account's
    assert len(b.status()["stores"]) == 1 and [f["path"] for f in b.list_folders(None, False, 1)["folders"]] == ["On My Computer/Inbox"]


@pytest.mark.parametrize("inside, listed", [((), False), (((1, "Inbox", 0),), False), (((1, "Inbox", 2),), True), (((1, "Inbox", 0), (77, "Mine", 0)), True)])
def test_mac_on_my_computer_is_listed_when_mail_is_kept_there(inside, listed):
    pytest.importorskip("appscript")
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("On My Computer", *(here_folder(n, name, messages=m) for n, name, m in inside)))
    assert [s["name"] for s in b.status()["stores"]] == ["Ben"] + ["On My Computer"] * listed
    assert any(f["path"].startswith("On My") for f in b.list_folders(None, False, 1)["folders"]) is listed


def test_mac_on_my_computer_is_listed_for_a_folder_in_one_of_outlooks():
    pytest.importorskip("appscript")
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("On My Computer", here_folder(1, "Inbox", here_folder(77, "Archive", messages=3))))
    assert [f["path"] for f in b.list_folders(None, False, 2)["folders"]] == ["Ben/Inbox", "On My Computer/Inbox", "On My Computer/Inbox/Archive"]


def test_mac_a_refreshed_list_asks_what_the_inbox_is_called():
    own = MacFolder("Postvak IN")
    b = mac(Account("Ben", "ben@x.com", own, MacFolder("Inbox")))
    assert b.list_folders(None, False, 1)["folders"][1]["path"] == "Ben/%49nbox"
    own.name = Prop("Eingang")
    b._inboxes = dict.fromkeys(b._inboxes, (float("inf"), True))
    assert b.list_folders(None, False, 1)["folders"][1]["path"] == "Ben/Inbox"
    assert b.list_folders(None, False, 1, refresh=True)["folders"][1]["path"] == "Ben/%49nbox"


def test_mac_a_folder_deleted_while_on_my_computer_is_looked_at():
    pytest.importorskip("appscript")
    gone = here_folder(1, "Inbox")
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("On My Computer", gone))
    raising = lambda number: type("Gone", (), {"get": lambda _s: (_ for _ in ()).throw(type("CommandError", (Exception,), {"errornumber": number})())})()  # noqa: E731
    gone.mail_folders = raising(-1728)
    assert [s["name"] for s in b.status()["stores"]] == ["Ben", "On My Computer"]
    gone.mail_folders = raising(-1712)
    with pytest.raises(Exception) as got:
        b.status()
    assert got.value.errornumber == -1712


def test_mac_a_path_that_names_no_place_asks_little_about_on_my_computer(monkeypatch):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend import mac as module
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox"), MacFolder("Clients")), Here("On My Computer", here_folder(1, "Inbox")))
    looked, real = [], module.ThisMac
    monkeypatch.setattr(module, "ThisMac", lambda app: looked.append(1) or real(app))  # with its folders
    assert b._folder("Clients")[1].name.get() == "Clients" and looked == []
    assert b._this_mac("Clients") is None and looked == [] and b._this_mac("On My Computer") and looked == [1]


def test_mac_a_path_whose_way_up_breaks_off_loses_no_folder():
    pytest.importorskip("appscript")
    q = here_folder(121, "Q")
    old = here_folder(120, "Old", q)
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("Auf meinem Computer", old))
    assert b._folder_path(q) == "Auf meinem Computer/Old/Q"
    old.container = type("Busy", (), {"get": lambda _s: 1 / 0})()
    assert b._folder_path(q) == "Auf meinem Computer/Old/Q"


def test_mac_a_message_kept_on_my_computer_is_answered_from_the_default_account():
    pytest.importorskip("appscript")
    acct = Account("Ben", "ben@x.com", MacFolder("Inbox"))
    b = with_here(acct, Here("On My Computer", here_folder(1, "Inbox")))
    kept, normal = NS(account=Prop(k_missing())), NS(account=Prop(acct))
    assert b._writes_from(kept) is acct is b._writes_from(normal) is b._home_of(normal)
    assert b._home_of(kept).name.get() == "On My Computer"
    del b.app().on_my_computer  # as in an Outlook without one
    assert b._home_of(kept) == k_missing() and b._used_here() == []


def test_mac_an_outlook_that_stopped_answering_is_not_one_without_on_my_computer():
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("On My Computer"))
    slow = type("CommandError", (Exception,), {"errornumber": -1712})
    b.app().on_my_computer = type("Slow", (), {"get": lambda _s: (_ for _ in ()).throw(slow())})()
    for ask in (lambda: b._folder("On My Computer/x"), b._this_mac, b._here):
        with pytest.raises(slow):
            ask()
    assert b._folder("Inbox")[1].name.get() == "Inbox"  # which is not asked about it


def test_mac_a_folder_of_the_users_own_called_inbox():
    own, made = MacFolder("Postvak IN", MacFolder("Q")), MacFolder("Inbox", MacFolder("Inbox"))
    acct = Account("Ben", "ben@x.com", own, made)
    b = mac(acct)
    paths = [f["path"] for f in b.list_folders(None, False, 5)["folders"]]
    assert paths == ["Ben/Postvak IN", "Ben/Postvak IN/Q", "Ben/%49nbox", "Ben/%49nbox/Inbox"]
    assert [b._folder_path(b._folder(p)[1]) for p in paths] == paths
    assert b._folder("Ben/Inbox")[1] is own and b._folder("Ben/%49nbox")[1] is made


def test_mac_a_folder_called_inbox_on_my_computer():
    pytest.importorskip("appscript")
    own, made = here_folder(1, "Posteingang", messages=1), here_folder(120, "Inbox", here_folder(121, "Q"))
    b = with_here(Account("Ben", "ben@x.com", MacFolder("Inbox")), Here("Auf meinem Computer", own, made))
    paths = [f["path"] for f in b.list_folders("On My Computer", False, 5)["folders"]]
    assert paths == ["Auf meinem Computer/" + p for p in ("Posteingang", "%49nbox", "%49nbox/Q")]
    assert [b._folder_path(b._folder(p)[1]) for p in paths] == paths
    assert b._folder("On My Computer/Inbox")[1] is own and b._folder("On My Computer/%49nbox")[1] is made


def test_mac_what_the_inbox_is_called_is_not_asked_for_every_message(monkeypatch):
    from ms_outlook_mcp.backend import mac as module
    acct = Account("Ben", "ben@x.com", MacFolder("Postvak IN"), MacFolder("Inbox"))
    b, asked = mac(acct), []
    look = b._default_folder
    monkeypatch.setattr(b, "_default_folder", lambda a, name: asked.append(name) or look(a, name))
    made = acct.mail_folders.get()[1]
    assert [b._folder_path(made) for _ in range(5)] == ["Ben/%49nbox"] * 5 and len(asked) == 1
    now = module.time.monotonic()
    monkeypatch.setattr(module, "time", NS(monotonic=lambda: now + 61))
    assert b._folder_path(made) == "Ben/%49nbox" and len(asked) == 2
    monkeypatch.setattr(b, "_default_folder", lambda a, name: asked.append(name))  # busy
    b._inboxes.clear()
    assert [b._folder_path(made) for _ in range(2)] == ["Ben/Inbox"] * 2 and len(asked) == 4  # not kept


def test_mac_status_names_accounts_as_paths_do():
    acct = Account("Work/Home", "ben@x.com", MacFolder("Inbox"))
    b = mac(acct)
    app = b.app()
    app.version = Prop("16.115")
    b.app = lambda: app
    b._accounts = lambda: [("imap", acct)]
    status = b.status()
    assert status["stores"][0]["name"] == "Work%2FHome" and status["accounts"][0]["name"] == "Work/Home"
    assert b._folder(status["stores"][0]["name"] + "/Inbox")[0] is acct and b._account("Work/Home") is acct and b._account("Work%2FHome") is acct
