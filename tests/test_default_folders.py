"""Sent Items, Drafts and the like by their English names in a mailbox of
another language, on Windows and the Mac, without Outlook."""

from __future__ import annotations

from types import SimpleNamespace as NS

import pytest
from test_folder_paths import Account, Folder, MacFolder, Prop, Store, backend, mac, no_twins  # noqa: F401

from ms_outlook_mcp.backend import DEFAULT_FOLDERS, default_name, win
from ms_outlook_mcp.errors import OutlookError

HEBREW = {"Inbox": "דואר נכנס", "Sent Items": "פריטים שנשלחו", "Drafts": "טיוטות", "Deleted Items": "פריטים שנמחקו",
          "Junk Email": "דואר זבל", "Outbox": "תיבת דואר יוצא"}
# What Outlook calls them: OlDefaultFolders on Windows, the account's properties on the Mac.
CALLED = {"Inbox": (6, "inbox"), "Sent Items": (5, "sent_items"), "Drafts": (16, "drafts"), "Deleted Items": (3, "deleted_items"),
          "Junk Email": (23, "junk_mail"), "Outbox": (4, "outbox")}
PATHS = [(p, name, more) for name in HEBREW for p, more in ((name, ""), (name.upper() + "/2026", "/2026"))] + [("junk e-mail", "Junk Email", "")]


def test_the_names_that_are_known():
    assert list(HEBREW) == list(DEFAULT_FOLDERS) and default_name(" sent ITEMS") == "Sent Items"
    assert [default_name(n) for n in ("Sent", "Trash", "", "Calendar", "פריטים שנשלחו")] == [None] * 5


class Mailbox(Store):
    """A store whose default folders have the names in `names`."""
    ExchangeStoreType = 0

    def __init__(self, sid, name, names, *more):
        self.own = {n: Folder(there, Folder("2026")) for n, there in names.items()}
        super().__init__(sid, Folder(name, *self.own.values(), *more))

    def GetDefaultFolder(self, kind):
        return next(self.own[n] for n, (number, _) in CALLED.items() if number == kind)


ENGLISH = {n: n for n in HEBREW}


@pytest.mark.parametrize("path, name, more", PATHS)
def test_windows_finds_them_in_any_language(path, name, more):
    b = backend(Mailbox("1", "ana@x.com", HEBREW), Mailbox("2", "Team", {**HEBREW, "Drafts": "Concepten"}), Mailbox("3", "Eve", ENGLISH))
    for store, there in (("", f"ana@x.com/{HEBREW[name]}"), ("team/", "Team/" + ("Concepten" if name == "Drafts" else HEBREW[name])), ("Eve/", f"Eve/{name}")):
        assert win.path_of(b._folder(store + path)) == there + more


def test_windows_a_folder_that_has_the_name_comes_first():
    mine = Mailbox("1", "ana@x.com", HEBREW, Folder("Sent Items", Folder("mine")), Folder("Outbox", kind=1))
    b = backend(mine)
    assert win.path_of(b._folder("sent items/mine")) == "ana@x.com/Sent Items/mine" == win.path_of(b._folder("ana@x.com/Sent Items/mine"))
    with pytest.raises(OutlookError, match="No folder '2026' in 'ana@x.com/Sent Items'"):  # it does not look on in the other one
        b._folder("Sent Items/2026")
    listed = {f["path"]: f.get("default") for f in b.list_folders(None, False, 9)["folders"]}
    assert [win.path_of(b._folder(p)) for p in listed] == list(listed) and listed["ana@x.com/Sent Items"] is None
    assert listed["ana@x.com/פריטים שנשלחו"] == "Sent Items"
    b.session().Stores.append(Store("2", Folder("Drafts", Folder("x"))))  # nor before a store that has it
    assert win.path_of(b._folder("Drafts/x")) == "Drafts/x" and win.path_of(b._folder("ana@x.com/Drafts")) == "ana@x.com/טיוטות"


def test_windows_only_a_store_s_own_one_and_only_at_its_top():
    mine, old = Mailbox("1", "ana@x.com", HEBREW), Store("2", Folder("Archive", Folder("2025")))
    b = backend(mine, old)
    for gives in (mine.GetDefaultFolder, lambda kind: 1 / 0):  # another store's, or an error
        old.GetDefaultFolder = gives
        with pytest.raises(OutlookError, match="No folder 'Sent Items' in 'Archive'. Its folders: '2025'"):
            b._folder("Archive/Sent Items")
    with pytest.raises(OutlookError, match="No folder 'Drafts' in 'ana@x.com/דואר נכנס'. Its folders: '2026'"):
        b._folder("Inbox/Drafts")
    mine.own.pop("Junk Email")
    with pytest.raises(OutlookError, match="No folder 'Junk Email' in 'ana@x.com'.*'דואר נכנס'.*No store is named 'Junk Email' either"):
        b._folder("Junk Email")


@pytest.mark.parametrize("name", list(HEBREW))
def test_windows_outlook_s_own_folders_stay_safe(name):
    b = backend(Mailbox("1", "ana@x.com", HEBREW))
    for path in (name, f"ana@x.com/{name.lower()}"):
        for act in (b.folder_contents, b.delete_folder, lambda p: b.rename_folder(p, "x")):
            with pytest.raises(OutlookError, match=f"'ana@x.com/{HEBREW[name]}' is one of Outlook's own folders"):
                act(path)
    with pytest.raises(OutlookError, match=f"'{name}' already stands for 'ana@x.com/{HEBREW[name]}' in paths"):
        b.create_folder("ana@x.com", name)


def test_windows_a_folder_below_one_of_them():
    clients = Folder("Clients")
    mine = Mailbox("1", "ana@x.com", HEBREW, clients)
    b, done = backend(mine), []
    for act in (b.folder_contents, b.delete_folder):
        with pytest.raises(OutlookError, match="already in Deleted Items"):
            act("Deleted Items/2026")
    year = mine.own["Sent Items"].Folders[0]
    year.Delete = lambda: done.append("deleted")
    assert b.delete_folder("Sent Items/2026")["deleted"] == "ana@x.com/פריטים שנשלחו/2026" and done == ["deleted"]
    with pytest.raises(OutlookError, match="'drafts' already stands for 'ana@x.com/טיוטות' in paths"):
        b.rename_folder("Clients", "drafts")
    assert clients.Name == "Clients"
    b.rename_folder("Drafts/2026", "Drafts")  # below the top it takes no one's place
    assert win.path_of(b._folder("Drafts/Drafts")) == "ana@x.com/טיוטות/Drafts"
    inside = mine.own["Inbox"]
    inside.Folders = type("Folders", (list,), {"Add": lambda self, name, kind: done.append(name) or inside.Folders[0]})(inside.Folders)
    b.create_folder("Inbox", "Sent Items")
    assert done[-1] == "Sent Items"


def test_windows_the_tools_that_take_a_mail_folder():
    b = backend(Mailbox("1", "ana@x.com", HEBREW))
    assert b.move_messages([], "Junk Email")["folder"] == "ana@x.com/דואר זבל"
    b.session().GetFolderFromID = lambda id, sid: next(f for p in HEBREW for f in (b._folder(p), b._folder(p + "/2026")) if f.EntryID == id)
    assert [win.path_of(f) for f in b._cached_mail_folders(b._folder("Sent Items"), "subfolders")] == ["ana@x.com/פריטים שנשלחו", "ana@x.com/פריטים שנשלחו/2026"]
    with pytest.raises(OutlookError, match="'ana@x.com/טיוטות' is not a calendar"):
        b._calendar("Drafts", None)


class DataFile(Store):
    """A .pst. It gives a hidden folder without a name as its Inbox, which keeps
    the ids of the others, and makes one of those when it is asked for it."""
    CAN_MAKE = {9: ("Calendar", "36D00102", 1), 10: ("Contacts", "36D10102", 2), 11: ("Journal", "36D20102", 4), 12: ("Notes", "36D30102", 5),
                13: ("Tasks", "36D40102", 3), 16: ("Drafts", "36D70102", 0), 23: ("Junk Email", "36D81102", 0), 25: ("RSS Feeds", "36D90102", 6)}

    def __init__(self, sid, name, *inside, has=None, unnamed=""):
        super().__init__(sid, Folder(name, Folder("Deleted Items", Folder("2026")), *inside))
        self.has, self.hidden = {3: self.root.Folders[0]}, Folder(unnamed)
        self.hidden.Store, self.hidden.PropertyAccessor = self, NS(GetProperty=self.kept)
        for kind, f in (has or {}).items():
            self.has[kind], f.Parent = f, self.root
            self.root.Folders.append(f)

    def kept(self, tag):
        kind = next(k for k, (_, t, _) in self.CAN_MAKE.items() if tag.endswith(t))
        if kind != 23:
            return bytes([kind]) if kind in self.has else 1 / 0  # Outlook raises for a property that isn't there
        return (b"",) * 4 + (bytes([kind]) if kind in self.has else b"", b"") if 16 in self.has or 23 in self.has else 1 / 0

    def GetDefaultFolder(self, kind):
        if kind == 6:
            return self.hidden
        if kind not in self.has:
            name, _, holds = self.CAN_MAKE[kind]
            f = self.has[kind] = Folder(name, kind=holds)
            f.Parent = self.root
            self.root.Folders.append(f)
        return self.has[kind]


def with_files(*files):
    b = backend(Mailbox("1", "ana@x.com", ENGLISH), *files)
    b.session().GetFolderFromID = lambda id, sid: next(f for f in files if f.StoreID == sid).has[int(id, 16)]
    return b


UNNAMED = pytest.mark.parametrize("unnamed", ["", lambda: None], ids=["empty", "method"])  # how the hidden folder's name reads


@UNNAMED
def test_windows_nothing_makes_folders_in_a_data_file(unnamed):
    old = Folder("Old", Folder("Older"))
    file = DataFile("2", "Archive", old, Folder("Inbox", Folder("2025")), Folder("Sent Items"), unnamed=unnamed)
    b = with_files(file)
    b.list_folders(None, False, 9), b.list_folders("Archive", True, 9), b.list_calendars()
    assert win.path_of(b._folder("Archive/Inbox/2025")) == "Archive/Inbox/2025" and win.path_of(b._folder("Archive/sent items")) == "Archive/Sent Items"
    for name in ("Drafts", "Junk Email", "Outbox"):
        with pytest.raises(OutlookError, match=f"No folder '{name}' in 'Archive'. Its folders: 'Deleted Items', 'Old', 'Inbox', 'Sent Items'"):
            b._folder("Archive/" + name)
    b.rename_folder("Archive/Old/Older", "Oldest")
    b.rename_folder("Archive/Old", "Drafts")  # the file has none, so the name is free
    assert [f.Name for f in file.root.Folders] == ["Deleted Items", "Drafts", "Inbox", "Sent Items"] and list(file.has) == [3]
    assert not any(f.get("default") for f in b.list_folders("Archive", False, 9)["folders"])
    for path in ("Archive/Deleted Items", "Archive"):
        with pytest.raises(OutlookError, match="one of Outlook's own folders"):
            b.delete_folder(path)


@UNNAMED
def test_windows_the_ones_a_data_file_has_are_known(unnamed):
    file = DataFile("2", "Archive", has={16: Folder("טיוטות", Folder("x")), 23: Folder("דואר זבל"), 9: Folder("לוח שנה", kind=1)}, unnamed=unnamed)
    b = with_files(file)
    there = [f.Name for f in file.root.Folders]
    assert win.path_of(b._folder("Archive/Drafts/x")) == "Archive/טיוטות/x" and win.path_of(b._folder("Archive/Junk E-mail")) == "Archive/דואר זבל"
    assert {f["path"]: f["default"] for f in b.list_folders("Archive", False, 9)["folders"] if "default" in f} == {"Archive/טיוטות": "Drafts", "Archive/דואר זבל": "Junk Email"}
    assert {c["path"]: c["default"] for c in b.list_calendars()["calendars"]}["Archive/לוח שנה"] is True
    for name in ("טיוטות", "דואר זבל", "לוח שנה"):
        with pytest.raises(OutlookError, match="one of Outlook's own folders"):
            b.delete_folder("Archive/" + name)
    with pytest.raises(OutlookError, match="'Drafts' already stands for 'Archive/טיוטות' in paths"):
        b.create_folder("Archive", "Drafts")
    assert [f.Name for f in file.root.Folders] == there  # Drafts there but no Junk Email: the list of ids has an empty one
    alone = DataFile("3", "Old", has={16: Folder("Drafts")})
    assert with_files(alone)._default_folder(alone, "Junk Email") is None and list(alone.has) == [3, 16]


@pytest.mark.parametrize("kind", [k for k in DataFile.CAN_MAKE if k != 25])
def test_windows_each_of_outlook_s_own_folders_in_a_data_file_stays_safe(kind):
    file = DataFile("2", "Archive", Folder("Mine"), has={kind: Folder("Own", kind=DataFile.CAN_MAKE[kind][2])})
    b = with_files(file)
    assert b._special(file.has[kind]) and not b._special(b._folder("Archive/Mine")) and list(file.has) == [3, kind]


def test_windows_an_account_s_own_data_file_is_asked_outright():
    """A POP or IMAP account's store is a data file too, with an Inbox and all the rest."""
    pop = Mailbox("2", "me@pop.com", HEBREW)
    pop.ExchangeStoreType = 3
    b = backend(Mailbox("1", "ana@x.com", ENGLISH), pop)
    assert win.path_of(b._folder("me@pop.com/Drafts")) == "me@pop.com/טיוטות" and win.path_of(b._folder("me@pop.com/Inbox")) == "me@pop.com/דואר נכנס"
    for name in HEBREW:
        with pytest.raises(OutlookError, match="one of Outlook's own folders"):
            b.delete_folder("me@pop.com/" + name)


def test_windows_its_own_one_may_be_inside_another_folder():
    mine = Mailbox("1", "me@gmail.com", {"Inbox": "Inbox"}, Folder("Drafts", Folder("local")))
    mine.own["Drafts"], mine.own["Sent Items"] = Folder("Drafts"), Folder("Sent Mail")
    gmail = Folder("[Gmail]", mine.own["Drafts"], mine.own["Sent Items"])
    gmail.Parent = mine.root
    mine.root.Folders.append(gmail)
    b = backend(mine)
    listed = {f["path"]: f.get("default") for f in b.list_folders(None, False, 9)["folders"]}
    assert [win.path_of(b._folder(p)) for p in listed] == list(listed) and listed["me@gmail.com/[Gmail]/Sent Mail"] == "Sent Items"
    assert win.path_of(b._folder("Drafts/local")) == "me@gmail.com/Drafts/local" and win.path_of(b._folder("Sent Items")) == "me@gmail.com/[Gmail]/Sent Mail"
    assert not b._special(b._folder("Drafts"))


def test_windows_the_inbox_is_the_one_the_store_gives():
    """An account may deliver to another file's Inbox; the others count only in the store itself."""
    main, pop = Mailbox("1", "ana@x.com", ENGLISH), Mailbox("2", "me@pop.com", {})
    pop.GetDefaultFolder = main.GetDefaultFolder
    b = backend(main, pop)
    assert win.path_of(b._folder("me@pop.com/Inbox")) == "ana@x.com/Inbox"
    with pytest.raises(OutlookError, match="No folder 'Drafts' in 'me@pop.com'"):
        b._folder("me@pop.com/Drafts")


def test_windows_a_folder_can_get_its_name_in_other_capitals():
    b = backend(Mailbox("1", "ana@x.com", HEBREW, Folder("sent items")))
    assert b.rename_folder("ana@x.com/sent items", "Sent Items")["now"] == "ana@x.com/Sent Items"
    with pytest.raises(OutlookError, match="already stands for"):
        b.rename_folder("ana@x.com/Sent Items", "Drafts")


def test_windows_a_folder_that_has_its_own_name_is_found_without_going_through_the_others():
    team = Mailbox("2", "Team", ENGLISH)
    b = backend(Mailbox("1", "ana@x.com", HEBREW), team)
    team.root.Folders = type("Slow", (list,), {"__iter__": lambda self: pytest.fail("went through the folders")})()
    assert win.path_of(b._folder("Team/sent items")) == "Team/Sent Items"


@pytest.mark.parametrize("counts", [False, True])
def test_windows_the_list_says_which_is_which(counts):
    b = backend(Mailbox("1", "ana@x.com", HEBREW, Folder("Clients")), Mailbox("2", "Eve", {**ENGLISH, "Junk Email": "Junk E-mail"}))
    folders = b.list_folders(None, counts, 9)["folders"]
    assert {f["path"]: f["default"] for f in folders if "default" in f} == {f"ana@x.com/{there}": n for n, there in HEBREW.items()}
    assert len(folders) == 25


# -- the Mac --------------------------------------------------------------------
class Name(Prop):
    def set(self, value):
        self.value = value


class MacMailbox(Account):
    def __init__(self, name, names, *more):
        own = {n: MacFolder(there, MacFolder("2026")) for n, there in names.items()}
        super().__init__(name, name.lower() + "@x.com", *own.values(), *more)
        self.container = Prop(pytest.importorskip("appscript").k.missing_value)  # nothing above the top
        self.own = own
        for n, (_, prop) in CALLED.items():
            if n in own:
                setattr(self, prop, Prop(own[n]))
        left = [self]
        while left:
            f = left.pop()
            f.id, f.name = Prop(id(f)), Name(f.name.get())
            left += f.mail_folders.get()


def at(b, path):
    return b._folder_path(b._folder(path)[1])


@pytest.mark.parametrize("path, name, more", PATHS)
def test_mac_finds_them_in_any_language(path, name, more):
    b = mac(MacMailbox("Ben", HEBREW), MacMailbox("Eve", ENGLISH))
    assert at(b, path) == at(b, "ben@x.com/" + path) == f"Ben/{HEBREW[name]}{more}" and at(b, "Eve/" + path) == f"Eve/{name}{more}"


def test_mac_a_folder_that_has_the_name_comes_first():
    b = mac(MacMailbox("Ben", HEBREW, MacFolder("Sent Items", MacFolder("mine"))), Account("Drafts", "eve@x.com", MacFolder("x")))
    assert at(b, "sent items/mine") == "Ben/Sent Items/mine" and at(b, "Drafts/x") == "Drafts/x" and at(b, "Ben/Drafts") == "Ben/טיוטות"
    with pytest.raises(OutlookError, match="No folder '2026' in 'Ben/Sent Items'"):
        b._folder("Sent Items/2026")
    listed = {f["path"]: f.get("default") for f in b.list_folders("Ben", False, 9)["folders"]}
    assert [at(b, p) for p in listed] == list(listed) and listed["Ben/Sent Items"] is None and listed["Ben/פריטים שנשלחו"] == "Sent Items"


def test_mac_only_an_account_s_own_one_and_only_at_its_top():
    ben, pop = MacMailbox("Ben", HEBREW), Account("Pop", "pop@x.com", MacFolder("דואר"))
    b = mac(ben, pop)
    here = MacFolder("Sent Items")
    here.account = Prop("missing value")  # one on this computer
    for gives in (None, Prop(ben.own["Sent Items"]), Prop(here), Prop("missing value")):
        if gives:
            pop.sent_items = gives
        with pytest.raises(OutlookError, match="No folder 'Sent Items' in 'Pop'. Its folders: 'דואר'"):
            b._folder("Pop/Sent Items")
    with pytest.raises(OutlookError, match="No folder 'Drafts' in 'Ben/דואר נכנס'. Its folders: '2026'"):
        b._folder("Inbox/Drafts")


@pytest.mark.parametrize("name", list(HEBREW))
def test_mac_outlook_s_own_folders_stay_safe(name):
    b = mac(MacMailbox("Ben", HEBREW))
    for path in (name, f"Ben/{name.lower()}"):
        for act in (b.folder_contents, b.delete_folder, lambda p: b.rename_folder(p, "x")):
            with pytest.raises(OutlookError, match=f"'Ben/{HEBREW[name]}' is one of Outlook's own folders"):
                act(path)
    with pytest.raises(OutlookError, match=f"'{name}' already stands for 'Ben/{HEBREW[name]}' in paths"):
        b.create_folder("Ben", name)


def test_mac_a_folder_below_one_of_them():
    ben = MacMailbox("Ben", HEBREW, MacFolder("Clients"))
    b, moved = mac(ben), []
    for act in (b.folder_contents, b.delete_folder):
        with pytest.raises(OutlookError, match="already in Deleted Items"):
            act("Deleted Items/2026")
    year = ben.own["Sent Items"].mail_folders.get()[0]
    year.count, year.move = lambda each: 3, lambda to: moved.append(to)
    assert b.delete_folder("Sent Items/2026")["deleted"] == "Ben/פריטים שנשלחו/2026" and moved == [ben.own["Deleted Items"]]
    with pytest.raises(OutlookError, match="'drafts' already stands for 'Ben/טיוטות' in paths"):
        b.rename_folder("Clients", "drafts")
    assert b.rename_folder("Drafts/2026", "Drafts")["now"] == "Ben/טיוטות/Drafts"  # below the top it takes no one's place


def test_mac_the_list_says_which_is_which():
    b = mac(MacMailbox("Ben", HEBREW, MacFolder("Clients")), MacMailbox("Eve", ENGLISH))
    folders = b.list_folders(None, False, 9)["folders"]
    assert {f["path"]: f["default"] for f in folders if "default" in f} == {f"Ben/{there}": n for n, there in HEBREW.items()} and len(folders) == 25


def test_mac_moving_and_searching():
    ben = MacMailbox("Ben", HEBREW)
    b, looked = mac(ben, messages=[]), []
    ben.own["Junk Email"].messages = NS(id=Prop([]))
    assert b.move_messages([], "Junk Email")["folder"] == "Ben/דואר זבל"
    for f in b._all_folders(ben.mail_folders.get()):
        f.messages = type("M", (), {"__getitem__": lambda _s, _t, f=f: looked.append(b._folder_path(f)) or NS(id=Prop([]), time_received=Prop([]))})()
    from ms_outlook_mcp.search import Criteria
    b.search_messages(Criteria(subject="x"), "Sent Items", "subfolders", 5)
    assert looked == ["Ben/פריטים שנשלחו", "Ben/פריטים שנשלחו/2026"]


def test_mac_its_own_one_may_be_inside_another_folder():
    mine = MacMailbox("Ben", {"Inbox": "Inbox"}, MacFolder("Drafts", MacFolder("local")), MacFolder("[Gmail]", MacFolder("Drafts"), MacFolder("Sent Mail")))
    drafts, sent = mine.mail_folders.get()[2].mail_folders.get()
    mine.drafts, mine.sent_items = Prop(drafts), Prop(sent)
    b = mac(mine)
    listed = {f["path"]: f.get("default") for f in b.list_folders(None, False, 9)["folders"]}
    assert [at(b, p) for p in listed] == list(listed) and listed["Ben/[Gmail]/Sent Mail"] == "Sent Items"
    assert at(b, "Drafts/local") == "Ben/Drafts/local" and at(b, "Sent Items") == "Ben/[Gmail]/Sent Mail"


@pytest.mark.parametrize("gives", ["missing", "gone"])
def test_mac_an_account_without_an_inbox_does_not_hide_the_others(gives):
    none = MacMailbox("Old", {}, MacFolder("Mine"))
    none.inbox = Prop(pytest.importorskip("appscript").k.missing_value if gives == "missing" else NS(name=NS(get=lambda: 1 / 0), account=Prop(none)))
    b = mac(MacMailbox("Ben", HEBREW), none)
    assert [f["path"] for f in b.list_folders(None, False, 9)["folders"] if f["path"].startswith("Old/")] == ["Old/Mine"]
    with pytest.raises(OutlookError, match="No folder 'Inbox' in 'Old'. Its folders: 'Mine'"):
        b._folder("Old/Inbox")


def test_mac_a_folder_that_has_its_own_name_is_found_without_going_through_the_others():
    ben = MacMailbox("Ben", HEBREW, MacFolder("Clients"))
    b = mac(ben)
    ben.own["Drafts"].name = Name("Drafts")
    ben.mail_folders = NS(get=lambda: pytest.fail("went through the folders"))
    assert at(b, "drafts/2026") == "Ben/Drafts/2026" and at(b, "Inbox/2026") == f"Ben/{HEBREW['Inbox']}/2026"


def test_mac_names_that_take_no_one_s_place():
    ben = MacMailbox("Ben", HEBREW, MacFolder("sent items"))
    b, made = mac(ben), []
    assert b.rename_folder("Ben/sent items", "Sent Items")["now"] == "Ben/Sent Items"
    app = b.app()
    app.make = lambda new, at, with_properties: made.append(at) or ben.own["Inbox"].mail_folders.get()[0]
    b.app = lambda: app
    b.create_folder("Inbox", "Drafts")  # below the top
    assert made == [ben.own["Inbox"]]
    with pytest.raises(OutlookError, match="'drafts' already stands for 'Ben/טיוטות' in paths"):
        b.create_folder("Ben", "drafts")
