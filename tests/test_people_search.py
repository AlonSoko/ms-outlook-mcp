"""Finding people: the recent-recipients list, matching anywhere, and
resolving what the user typed into one recipient."""

import pytest

from ms_outlook_mcp import autocomplete as ac
from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.tools import call


def test_the_recent_list_is_read_in_outlooks_format():
    blob = ac.build([
        {ac.PR_DISPLAY_NAME: "Ben Cohen", ac.PR_SMTP_ADDRESS: "ben@example.com", ac.PR_DISPLAY_TYPE: 0},
        {ac.PR_DISPLAY_NAME: "26/ Team list", ac.PR_NICK_EMAIL: "team_list@example.com", ac.PR_DISPLAY_TYPE: 1},
        {ac.PR_NICK_EMAIL: "someone@outside.example"},
    ])
    assert ac.recipients(blob) == [
        {"name": "Ben Cohen", "email": "ben@example.com", "group": False},
        {"name": "26/ Team list", "email": "team_list@example.com", "group": True},
        {"name": "someone@outside.example", "email": "someone@outside.example", "group": False},
    ]
    with pytest.raises(ValueError, match="format"):
        ac.parse(b"\0" * 32)


class Entry:
    def __init__(self, name, smtp, user_type=0):
        self.Name, self._smtp, self.AddressEntryUserType, self.Type = name, smtp, user_type, "EX"
        self.Address = "/o=Example/cn=" + name

    @property
    def PropertyAccessor(self):
        smtp = self._smtp
        return type("PA", (), {"GetProperty": lambda _s, tag: smtp})()


class Book:
    def __init__(self, entries):
        self.entries = sorted(entries, key=lambda e: e.Name.casefold())
        self.Count = len(self.entries)
        self.reads = 0

    def Item(self, i):
        self.reads += 1
        return self.entries[i - 1]


class Session:
    def __init__(self, book, recent_blob=None):
        self.book, self.recent_blob = book, recent_blob

    def CreateRecipient(self, text):
        hits = [e for e in self.book.entries if e._smtp.casefold() == text.casefold()]
        return type("R", (), {"Resolve": lambda _s: len(hits) == 1,
                              "AddressEntry": hits[0] if hits else None})()

    def GetGlobalAddressList(self):
        return type("L", (), {"AddressEntries": self.book})()

    def GetDefaultFolder(self, n):
        blob = self.recent_blob
        if n == 10:  # contacts: none match
            return type("F", (), {"Items": type("I", (), {"Restrict": lambda _s, f: []})()})()

        def storage(_s, name, how):
            if blob is None:
                raise RuntimeError("no list")
            return type("S", (), {"PropertyAccessor": type("PA", (), {"GetProperty": lambda _s, t: blob})()})()
        return type("F", (), {"GetStorage": storage})()


def win_backend(session):
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)
    b.session = lambda: session
    b._entry_summary = lambda e: {"name": e.Name, "email": e._smtp, "kind": "group" if e.AddressEntryUserType == 1 else "person"}
    return b


def big_book(monkeypatch):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "GAL_SCAN_LIMIT", 5)  # anything over 5 entries is "large"
    names = [f"Salesop {i}" for i in range(1, 8)] + ["North Dana", "North Eli"]
    entries = [Entry(n, n.replace(" ", "").lower() + "@example.com") for n in names]
    entries.append(Entry("26/ Sales list", "sales_north@example.com", user_type=1))
    return Book(entries)


def test_a_large_book_finds_names_from_their_start_and_says_so(monkeypatch):
    b = win_backend(Session(big_book(monkeypatch)))
    out = b.find_people("north", 20, None, "start")
    assert [p["name"] for p in out["people"]] == ["North Dana", "North Eli"]
    assert all(p["source"] == "address book" for p in out["people"])
    assert "address book (10 entries): names from their start" in out["searched"]
    assert "recent recipients: Outlook keeps none here" in out["searched"]


def test_auto_reads_the_whole_book_when_nothing_starts_with_the_query(monkeypatch):
    book = big_book(monkeypatch)
    b = win_backend(Session(book))
    out = b.find_people("sales_n", 20, None, "auto")  # only in the address of a list named "26/ ..."
    assert [p["email"] for p in out["people"]] == ["sales_north@example.com"]
    assert "address book (10 entries): any part of the name or address" in out["searched"]
    # Something starts with it: no whole-book read.
    out = b.find_people("salesop", 3, None, "auto")
    assert out["count"] == 3 and not any("any part" in s for s in out["searched"] if s.startswith("address book"))


def test_anywhere_matches_inside_a_name(monkeypatch):
    b = win_backend(Session(big_book(monkeypatch)))
    out = b.find_people("les l", 20, None, "anywhere")  # inside "26/ Sales list"; no address check (a space)
    assert [p["name"] for p in out["people"]] == ["26/ Sales list"]


def test_the_scan_stops_at_its_time_limit(monkeypatch):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "GAL_SCAN_SECONDS", -1)
    b = win_backend(Session(big_book(monkeypatch)))
    out = b.find_people("nothing-like-this", 20, None, "anywhere")
    assert out["incomplete"] and any("only the first 0 entries" in s for s in out["searched"])


def test_recent_recipients_come_first_and_match_any_part(monkeypatch):
    book = big_book(monkeypatch)
    blob = ac.build([{ac.PR_DISPLAY_NAME: "26/ Sales list", ac.PR_SMTP_ADDRESS: "sales_north@example.com",
                      ac.PR_DISPLAY_TYPE: 1}])
    b = win_backend(Session(book, blob))
    b._recent_summary = lambda ns, r: {"name": r["name"], "email": r["email"], "kind": "group"}
    out = b.find_people("north", 20, None, "auto")
    assert [(p["name"], p["source"]) for p in out["people"]] == [
        ("26/ Sales list", "recent recipients"), ("North Dana", "address book"), ("North Eli", "address book")]


class People:
    platform = "fake"

    def __init__(self, people, searched=("address book: x",)):
        self.people, self.searched, self.calls = people, list(searched), []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def find_people(self, query, limit, account, match):
        self.calls.append((query, limit, account, match))
        return {"query": query, "count": len(self.people), "people": self.people, "searched": self.searched}


@pytest.fixture
def people():
    def use(found, **kw):
        r = People(found, **kw)
        be.use(r, Worker(budget=2, queue_wait=2))
        return r
    yield use
    be.worker().stop()


def test_nothing_found_says_what_was_compared(people):
    people([], searched=["recent recipients: any part of the name or address", "address book (9 entries): names from their start"])
    out = call("outlook_find_people", {"query": "x"})
    assert out["note"].startswith("No match. Searched recent recipients: any part of the name or address; address book")
    out = call("outlook_resolve_recipient", {"query": "x"})
    assert out["resolved"] is False and out["note"].startswith("No match.")


def test_one_recent_recipient_wins_over_the_address_book(people):
    r = people([{"name": "26/ Team", "email": "team@example.com", "source": "recent recipients"},
                {"name": "Team A", "email": "a@example.com", "source": "address book"},
                {"name": "Team B", "email": "b@example.com", "source": "address book"}])
    out = call("outlook_resolve_recipient", {"query": "team"})
    assert out["resolved"] and out["recipient"]["email"] == "team@example.com"
    assert out["source"] == "recent recipients" and out["others_matching"] == 2
    assert r.calls == [("team", 10, None, "auto")]


def test_an_exact_address_wins(people):
    people([{"name": "Ana", "email": "ana@example.com", "source": "address book"},
            {"name": "Anat", "email": "anat@example.com", "source": "address book"}])
    out = call("outlook_resolve_recipient", {"query": "ANA@example.com"})
    assert out["resolved"] and out["recipient"]["name"] == "Ana"


def test_several_of_the_same_rank_are_candidates(people):
    people([{"name": "Dana A", "email": "a@example.com", "source": "address book"},
            {"name": "Dana B", "email": "b@example.com", "source": "address book"}])
    out = call("outlook_resolve_recipient", {"query": "dana"})
    assert out["resolved"] is False and len(out["candidates"]) == 2 and "ask the user" in out["note"]


def test_an_exchange_name_is_not_taken_for_an_address():
    blob = ac.build([{ac.PR_DISPLAY_NAME: "Ben", ac.PR_NICK_EMAIL: "/o=Example/ou=Group/cn=Recipients/cn=ben"}])
    assert ac.recipients(blob) == [{"name": "Ben", "email": None, "group": False}]


def test_an_unreadable_recent_list_is_not_called_missing(monkeypatch):
    b = win_backend(Session(big_book(monkeypatch), recent_blob=b"\x01" * 40))
    out = b.find_people("north", 20, None, "start")
    assert any("format this server does not know" in s for s in out["searched"])


def test_an_outlook_error_in_the_book_keeps_what_was_found(monkeypatch):
    book = big_book(monkeypatch)
    blob = ac.build([{ac.PR_DISPLAY_NAME: "North Team", ac.PR_SMTP_ADDRESS: "north_team@example.com"}])
    b = win_backend(Session(book, blob))
    b._recent_summary = lambda ns, r: {"name": r["name"], "email": r["email"], "kind": "group"}
    book.Item = lambda i: (_ for _ in ()).throw(RuntimeError("connection lost"))
    out = b.find_people("north", 20, None, "anywhere")
    assert [p["name"] for p in out["people"]] == ["North Team"] and out["incomplete"]
    assert any("stopped at entry 1 by an error from Outlook: connection lost" in s for s in out["searched"])


def test_names_without_an_address_stay_apart(monkeypatch):
    book = Book([Entry("John Smith", ""), Entry("John Smith", "")])
    b = win_backend(Session(book))
    b._entry_summary = lambda e: {"name": e.Name, "kind": "person"}
    for i, e in enumerate(book.entries):
        e.ID = f"entry-{i}"
    assert b.find_people("smith", 20, None, "auto")["count"] == 2


def test_a_pick_from_a_name_start_search_is_flagged(people):
    people([{"name": "Joanna Lee", "email": "jl@example.com", "source": "recent recipients"},
            {"contact_id": "1", "company": "Nna Ltd", "source": "contacts"}],
           searched=["address book (9,000 entries): names from their start"])
    out = call("outlook_resolve_recipient", {"query": "nna"})
    assert out["resolved"] and "check with them" in out["note"]
