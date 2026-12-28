"""Finding people: the recent-recipients list, matching anywhere, and
resolving what the user typed into one recipient."""

import sys
from types import SimpleNamespace as NS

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
    def __init__(self, name, smtp, user_type=0, alias=""):
        self.GetExchangeUser = lambda: type("User", (), {"Alias": alias})()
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
    b._entry_summary = lambda e: be.clean({"name": e.Name, "email": e._smtp, "kind": {1: "group", 11: "group", 10: "contact"}.get(e.AddressEntryUserType, "person")})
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

    def __init__(self, people, searched=("address book: x",), **more):
        self.people, self.searched, self.more, self.calls = people, list(searched), more, []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def find_people(self, query, limit, account, match):
        self.calls.append((query, limit, account, match))
        return {"query": query, "count": len(self.people), "people": self.people, "searched": self.searched, **self.more}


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
    assert r.calls == [("team", 40, None, "auto")]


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
    out = call("outlook_resolve_recipient", {"query": "lee"})
    assert out["resolved"] and "check with them" in out["note"]


def person(name, source="recent recipients", email=None, **kw):
    return {"name": name, "email": email or name.split()[0].casefold() + "@example.com", "source": source, **kw}


@pytest.mark.parametrize("query, found, chosen", [
    ("טל", [person("מיטל ברק", email="m@example.com")], None),                       # only inside a word
    ("טל", [person("מיטל ברק", email="m@example.com"), person("טל כהן", "address book", "t@example.com")], "טל כהן"),
    ("dana", [person("Rami Cohen", "contacts", company="Dana Systems")], None),       # only the company
    ("dana", [person("Danael Cohen"), person("Dana Levi", "address book")], None),    # the recent one fits less well
    ("dana", [person("Dana Levi"), person("Danael Cohen", "address book")], "Dana Levi"),
    ("dana", [person("Dana Levi"), person("Dana Cohen", email="dc@example.com")], None),
    ("levi dana", [person("Dana Levi", "address book")], "Dana Levi"),
    ("dan", [person("Dana Levi", "address book")], "Dana Levi"),                      # the start of a word
    ("levi@exam", [person("Dana", "address book", "dana.levi@example.com")], "Dana"),
    ("example", [person("Ben")], None),                                               # everyone's domain
    ("dlevi", [person("Dana Levi", "address book", matched="by an alias")], "Dana Levi"),
    ("ben", [person("Ruben Katz", "address book"), person("Ben", "address book")], "Ben"),
    # Someone known only by an address: its domain is no name.
    ("dana", [person("billing@dana.com", email="billing@dana.com"), person("Dana Levi", "address book")], "Dana Levi"),
    ("tal", [person("'office@tal.org.il'", email="office@tal.org.il")], None),
    ("billing", [person("billing@dana.com", email="billing@dana.com")], "billing@dana.com"),
    # A company or department in brackets, and a part of a hyphenated name.
    ("dana", [person("Yossi Levi (Dana Systems)"), person("Dana Cohen", "contacts")], "Dana Cohen"),
    ("hr", [person("Levi, Yossi (HR)")], None),
    ("levi (hr)", [person("Yossi Levi (HR)")], "Yossi Levi (HR)"),
    ("ben", [person("Moshe Ben-David"), person("Ben Cohen", "address book")], None),
    ("ben-david", [person("Moshe Ben-David"), person("Ben Cohen", "address book")], "Moshe Ben-David"),
    ("דנה", [person("דנה-לי כהן", email="a@example.com"), person("דנה לוי", "address book", "b@example.com")], None),
    ("o'brien", [person("Pat O\u2019Brien", "address book")], "Pat O\u2019Brien"),
])
def test_only_a_name_that_starts_with_it_is_chosen(people, query, found, chosen):
    people(found)
    out = call("outlook_resolve_recipient", {"query": query})
    assert (out["recipient"]["name"] if out["resolved"] else None) == chosen
    if chosen is None:
        assert len(out["candidates"]) == len(found) and "sk the user" in out["note"]


def test_a_search_cut_at_its_limit_chooses_no_one_from_the_book(people):
    many = [person(f"Daniel {i}", "address book", f"b{i}@example.com") for i in range(39)]
    people([*many, person("Dan Cohen", "contacts")])  # another Dan may come after the limit
    out = call("outlook_resolve_recipient", {"query": "dan"})
    assert not out["resolved"] and out["candidates"][0]["name"] == "Dan Cohen" and out["more_candidates"] == 30
    people([person("Dan Cohen"), *many])
    assert call("outlook_resolve_recipient", {"query": "dan"})["others_matching"] == 39


def test_poor_matches_are_not_counted(people):
    people([person("Dana Levi"), *[person(f"Ron {i}", "contacts", f"r{i}@example.com", company="Dana Systems") for i in range(39)]])
    out = call("outlook_resolve_recipient", {"query": "dana"})
    assert out["recipient"]["name"] == "Dana Levi" and "others_matching" not in out


@pytest.mark.parametrize("query, name, alias, marked", [
    ("dl7", "Dana Levi", "dl7", "by the alias"), ("jmüller", "Jan M", "JMüller", "by the alias"),
    ("old@example.com", "Dana Levi", "dl7", "by another address"), ("old@exa", "Dana Levi", "dl7", None),
    ("haifa", "Dana Levi", "dl7", None),            # by the office, say
    ("dana", "Yossi Levi (Dana Systems)", "yossi", None),
    ("dana", "Dana Levi", "dana", None),            # the name says it
    (" ", "Dana", "dl7", None),
])
def test_what_outlook_finds_by_an_alias_is_marked(monkeypatch, query, name, alias, marked):
    s = Session(Book([Entry(name, "new@example.com", alias=alias)]))
    s.CreateRecipient = lambda text: type("R", (), {"Resolve": lambda _s: True, "AddressEntry": s.book.entries[0]})()
    assert win_backend(s).find_people(query, 20, None, "auto")["people"][0].get("matched") == marked


def test_poor_matches_leave_room_for_the_right_one(monkeypatch):
    recent = ac.build([{ac.PR_DISPLAY_NAME: f"Yordana {i}", ac.PR_SMTP_ADDRESS: f"y{i}@example.com", ac.PR_DISPLAY_TYPE: 0} for i in range(6)])
    b = win_backend(Session(big_book(monkeypatch), recent))
    names = [p["name"] for p in b.find_people("dana", 5, None, "auto")["people"]]
    assert len(names) == 5 and names[-1] == "North Dana"
    assert [p["name"] for p in b.find_people("dana", 5, None, "anywhere")["people"]] == [f"Yordana {i}" for i in range(5)]


def test_no_one_is_chosen_from_a_book_not_read_to_its_end(people):
    levi = person("Levi, Dana", "address book")
    people([levi], incomplete=True)
    out = call("outlook_resolve_recipient", {"query": "dana"})
    assert not out["resolved"] and out["candidates"] == [levi] and "Not every entry was read" in out["note"]
    people([person("Dana Cohen", "contacts"), levi], incomplete=True)  # the user's own contact
    assert call("outlook_resolve_recipient", {"query": "dana"})["resolved"]


def test_a_poor_match_does_not_keep_the_whole_book_unread(monkeypatch):
    from ms_outlook_mcp import autocomplete
    book = big_book(monkeypatch)  # holds "North Dana"; nothing starts with "dana"
    blob = autocomplete.build([{ac.PR_DISPLAY_NAME: "Yordana Katz", ac.PR_SMTP_ADDRESS: "yk@example.com", ac.PR_DISPLAY_TYPE: 0}])
    out = win_backend(Session(book, blob)).find_people("dana", 20, None, "auto")
    assert [p["name"] for p in out["people"]] == ["Yordana Katz", "North Dana"]


def test_a_poor_name_match_does_not_keep_the_addresses_unread(monkeypatch):
    b = win_backend(Session(Book([Entry("Yordana Katz", "yk@example.com"), Entry("D. Cohen", "dana@example.com")])))
    assert {p["name"] for p in b.find_people("dana", 20, None, "auto")["people"]} == {"Yordana Katz", "D. Cohen"}
    recent = ac.build([{ac.PR_DISPLAY_NAME: "Dana Levi", ac.PR_SMTP_ADDRESS: "dl@example.com", ac.PR_DISPLAY_TYPE: 0}])
    b2 = win_backend(Session(b.session().book, recent))  # nor does someone found elsewhere
    assert {p["name"] for p in b2.find_people("dana", 20, None, "auto")["people"]} == {"Dana Levi", "Yordana Katz", "D. Cohen"}
    out = b.find_people("dana", 20, None, "anywhere")  # any match will do
    assert [p["name"] for p in out["people"]] == ["Yordana Katz"] and "addresses were not read" in str(out["searched"])


@pytest.mark.parametrize("query, records, chosen, note", [
    ("dlv7", [("Dana Levi", "dana.levi@example.com")], "Dana Levi", "Tell the user who it is"),        # by the alias, or by the office
    ("dlv7", [("Dana Levi", "dana.levi@example.com"), ("Ben Katz", "bk@example.com")], None, None),
    ("old@example.com", [("Dana Levi", "dana.levi@example.com")], "Dana Levi", None),
    ("dana", [("Dana Levi", "dana.levi@example.com")], "Dana Levi", None),
    ("dana", [("Yossi (Dana Systems)", "y@example.com")], None, None),
])
def test_mac_a_lone_result_of_exchange_is_chosen_and_told(query, records, chosen, note):
    appscript = pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    b.setup_thread = b.teardown_thread = lambda: None
    acct = type("A", (), {"name": type("N", (), {"get": staticmethod(lambda: "Mine")})})()
    b._account, b._book, b._kind = lambda account: acct, lambda *a: None, lambda r: "person"
    b.app = lambda: type("App", (), {"resolve_names": lambda s, a, for_name: [
        {appscript.k.name: n, appscript.k.address: e} for n, e in records]})()
    be.use(b, Worker(budget=2, queue_wait=2))
    try:
        out = call("outlook_resolve_recipient", {"query": query})
    finally:
        be.worker().stop()
    assert (out["recipient"]["name"] if out["resolved"] else None) == chosen
    assert (note in out["note"]) if note else (not out["resolved"] or "note" not in out)


# -- words in any order, accents, and how many ----------------------------------------
@pytest.mark.parametrize("query, name, fits", [
    ("Dana Cohen", "Cohen, Dana", True), ("cohen, dana", "Dana Cohen", True), ("cohen dana", "Dana Levi", False), ("jose alvarez", "Álvarez, José", True),
    ("JOSÉ", "Jose Alvarez", True), ("ana ohen", "Dana Cohen", False), ("na co", "Dana Cohen", True), ("da co", "Dana Cohen", False),
    ("cohen da", "Dana Cohen", True), ("dan levi", "Daniel Levin", False), ("levi dan", "Daniel Levi", True), ("cohen dana", "Dana M. Cohen", True),
    ("dana co", "Dana Levi dana@example.com", False), ("dana@example", "Dana Levi dana@example.com", True), ("\u200f", "Dana", False), (", ;", "Dana", False), ("strasse", "Straße 5", True),
    ("soren", "Søren Łukasz", True), ("lukasz", "Søren Łukasz", True), ("aether oeuvre", "Æther Œuvre", True), ("שלום", "שָׁלוֹם כהן", True), ("istanbul", "İSTANBUL ofisi", True), ("a.b", "axb", False),
    ("ダン", "ダン リー", True), ("ﾀﾞﾝ", "ダン リー", True), ("ダン", "タン ウェイ", False), ("たかた", "たかだ", False), ("이수지", "이수진", False), ("이수", "이수진", True),
    ("Андрей", "Андреи", False), ("Семенов", "Семёнов", True), ("สุดา", "สูดา", False), ("أحمد", "أَحْمَد علي", True), ("Παπας", "Παπάς", True),
])
def test_a_person_is_found_by_words_in_any_order_and_without_accents(query, name, fits):
    assert be.finder(query)(None, name) is fits
    if fits:
        assert be.how_well(query, {"name": name}) <= 3


@pytest.mark.parametrize("query, found, chosen", [
    ("José García", [person("Jose Garcia", email="o@example.com"), person("José García", "address book", "j@example.com")], "José García"),
    ("José", [person("Jose Garcia", email="o@example.com"), person("José Levi", "address book", "j@example.com")], None),
    ("jose", [person("José Levi", email="o@example.com"), person("Jose Garcia", "address book", "j@example.com")], None),
    ("jose garcia", [person("José García", "address book")], "José García"), ("José García", [person("Jose Garcia")], "Jose Garcia"),
    ("José García", [person("Jose\u0301 Garci\u0301a"), person("Jose Garcia", "address book", "o@example.com")], "Jose\u0301 Garci\u0301a"),
    ("müller", [person("Xmuller", "address book")], None),
])
def test_accents_as_typed_come_first(people, query, found, chosen):
    people(found)
    out = call("outlook_resolve_recipient", {"query": query})
    assert (out["recipient"]["name"] if out["resolved"] else None) == chosen


def test_words_may_be_in_the_name_and_the_company():
    hit = be.finder("dana acme")
    assert hit("Dana Levi", "Acme Ltd") and not hit("Dana Levi", None) and not hit() and not hit(object(), 5)


def test_more_is_said_only_when_others_fit_too(monkeypatch):
    book = Book([Entry(f"Dana {i}", f"d{i}@example.com") for i in range(4)] + [Entry("Yordana", "y@example.com")])
    out = win_backend(Session(book)).find_people("dana", 3, None, "auto")
    assert out["count"] == 3 and out["more"] is True and [p["name"] for p in out["people"]] == ["Dana 0", "Dana 1", "Dana 2"]
    for limit in (5, 9):
        out = win_backend(Session(book)).find_people("dana", limit, None, "auto")
        assert out["count"] == 5 and "more" not in out
    out = win_backend(Session(book)).find_people("dana", 4, None, "auto")  # the fifth fits poorly, and takes no one's place
    assert out["more"] and "Yordana" not in [p["name"] for p in out["people"]]
    out = win_backend(Session(book)).find_people("dana", 2, None, "anywhere")
    assert out["count"] == 2 and out["more"]


@pytest.mark.parametrize("query, found", [("dana cohen", ["Cohen, Dana"]), ("Cohen, Dana", ["Cohen, Dana"]), ("ben van dyke", ["Van Dyke, Ben"]), ("levi eli", ["Eli Levi"]), ("cohen dana", ["Cohen, Dana"]), ("van dyke ben", ["Van Dyke, Ben"]),
                                          ("elodie", ["Élodie Roy"]), ("coop", ["Coop A", "Coop B"])])
def test_a_large_book_is_searched_by_the_last_name_too(monkeypatch, query, found):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "GAL_SCAN_LIMIT", 5)
    names = ["Cohen, Dana", "Van Dyke, Ben", "Eli Levi", "Élodie Roy", "Coop A", "Co-op X", "Coop B"] + [f"{c}{c}{c} {i}" for c in "abcdefghijklmnopqrstuvwxyz" for i in range(20)]
    book = Book([Entry(n, f"{i}@example.com") for i, n in enumerate(names)])
    book.entries.sort(key=lambda e: be.fold(e.Name).replace("-", ""))  # as Outlook sorts: signs and accents don't count
    b = win_backend(Session(book))
    out = b.find_people(query, 20, None, "start")
    assert [p["name"] for p in out["people"]] == found and book.reads < 400


def test_a_large_book_is_not_searched_on_once_there_are_enough(monkeypatch):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "GAL_SCAN_LIMIT", 5)
    book = Book([Entry(f"Dana Cohen {i}", f"{i}@example.com") for i in range(50)])
    out = win_backend(Session(book)).find_people("dana cohen", 3, None, "start")
    first = book.reads
    assert out["count"] == 3 and out["more"]
    win_backend(Session(book)).find_people("dana", 3, None, "start")  # one word: no other order to look for
    assert first == book.reads - first


def test_a_large_book_whose_order_is_not_quite_ours(monkeypatch):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "GAL_SCAN_LIMIT", 5)
    for before in range(12):  # wherever the search for the first one lands
        names = [f"Aa {i:02}" for i in range(before)] + ["Coop A", "Co-op X", "Co-op Y", "Coop B"] + [f"Zz {i:02}" for i in range(9)]
        book = Book([Entry(n, f"{i}@example.com") for i, n in enumerate(names)])
        book.entries.sort(key=lambda e: names.index(e.Name))
        out = win_backend(Session(book)).find_people("coop", 20, None, "start")
        assert sorted(p["name"] for p in out["people"]) == ["Coop A", "Coop B"], before
    many = [f"Aa {i}" for i in range(9)] + [f"Dana {i:02}" for i in range(40)] + ["Zz"]
    out = win_backend(Session(Book([Entry(n, f"{i}@example.com") for i, n in enumerate(many)]))).find_people("dana", 50, None, "start")
    assert out["count"] == 40


class Contacts:
    """A contacts folder, by the columns that are asked for."""

    def __init__(self, *rows):
        self.rows, self.asked = rows, 0

    def GetTable(self):
        rows, me = [tuple(r) for r in self.rows], self

        class Table:
            Columns = NS(RemoveAll=lambda: None, Add=lambda c: None)
            Sort = staticmethod(lambda by: None)
            EndOfTable = property(lambda s: not rows)

            def GetArray(self, n):
                me.asked += 1
                out, rows[:n] = tuple(rows[:n]), []
                return out
        return Table()


DN = "/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn="


def contacts_backend(contacts, known=None):
    from ms_outlook_mcp.backend.win import WinBackend
    b = object.__new__(WinBackend)

    def recipient(address):
        if known is None:
            raise RuntimeError("offline")
        return NS(Resolve=lambda: address in known, AddressEntry=NS(Type="EX", GetExchangeUser=lambda: NS(PrimarySmtpAddress=known.get(address))))
    b.session = lambda: NS(CreateRecipient=recipient)
    b._typed_folder = lambda *a: contacts
    return b


def test_a_contact_from_the_address_book_has_its_real_address(monkeypatch):
    from ms_outlook_mcp.backend import win
    monkeypatch.setattr(win, "path_of", lambda f: "ana/Contacts")
    rows = [("1", "Ben Cohen", None, DN + "ben", "Ben Cohen (ben@example.com)", None, None, "IPM.Contact", b"\x00\xef"),
            ("2", "José Levi", "Zürich AG", "jose@example.com", "José Levi (old@example.com)", "1", "2", "IPM.Contact", None),
            ("3", "Team", None, None, None, None, None, "IPM.DistList", None)]
    b = contacts_backend(Contacts(*rows), {DN + "ben": "ben.new@example.com"})
    out = b.list_contacts(None, None, 10, 0)
    assert out["total"] == 3 and out["contacts"] == [
        {"id": "1", "name": "Ben Cohen", "email": "ben@example.com"},
        {"id": "2", "name": "José Levi", "company": "Zürich AG", "email": "jose@example.com", "business_phone": "1", "mobile_phone": "2"},
        {"id": "3", "name": "Team", "kind": "contact group"}]
    ids = lambda **kw: [c["id"] for c in b.list_contacts(None, kw.pop("query", None), kw.pop("limit", 10), kw.pop("offset", 0))["contacts"]]  # noqa: E731
    assert ids(query="ben@ex") == ["1"] and ids(query="levi jose") == ["2"] and ids(query="zurich") == ["2"] and ids(query="team") == ["3"]
    assert ids(query="exchange") == [] and ids(query="old@") == [] and ids(limit=1, offset=1) == ["2"]
    assert b._contact_address(DN + "ben", rows[0][4]) == "ben.new@example.com" == b._contact_address(DN + "ben", "Ben", ask=False)
    # No longer in the address book, offline, or an entry that has no other address either.
    for known in ({}, None, {DN + "ben": ""}, {DN + "ben": DN + "ben"}):
        assert contacts_backend(None, known)._contact_address(DN + "ben", rows[0][4]) == "ben@example.com"
        assert contacts_backend(None, known)._contact_address(DN + "ben", "Ben") == DN + "ben"
    assert b._contact_address("", "") is None


def test_a_contact_in_full_and_among_people_has_its_real_address():
    b = contacts_backend(None, {DN + "ben": "ben@example.com"})
    card = {n: "" for n in ("FullName FirstName LastName CompanyName JobTitle Department Email1Address Email1DisplayName Email2Address Email2DisplayName Email3Address "
                            "Email3DisplayName BusinessTelephoneNumber MobileTelephoneNumber HomeTelephoneNumber BusinessAddress Body Categories").split()}
    root = NS(Name="ana", FolderPath=r"\\ana", Parent=None)
    b._item = lambda id: NS(**{**card, "MessageClass": "IPM.Contact", "Email1Address": DN + "ben", "Email3Address": "b@example.org"}, Parent=root)
    from ms_outlook_mcp.backend import win
    mp = pytest.MonkeyPatch()
    mp.setattr(win, "path_of", lambda f: "ana/Contacts")
    mp.setattr(win, "categories_of", lambda c: [])
    try:
        assert b.get_contact("1")["emails"] == ["ben@example.com", "b@example.org"]
    finally:
        mp.undo()

    class Both(Session):  # Ben is in the address book, and among the contacts
        def GetDefaultFolder(self, n):
            return Contacts(("1", "Ben Cohen", None, DN + "ben", "x", None, None, "IPM.Contact", None), ("2", "Ben Levi", "Acme", "bl@example.com", "x", None, None, "IPM.Contact", b"\x00\xef"),
                            ("3", "Bens", None, None, None, None, None, "IPM.DistList", None)) if n == 10 else super().GetDefaultFolder(n)
    s = Both(Book([Entry("Ben Cohen", "ben@example.com")]))
    b2 = win_backend(s)
    b2._contact_address = b._contact_address
    out = b2.find_people("ben", 20, None, "auto")
    assert [(p["name"], p["source"], p["kind"]) for p in out["people"]] == [("Ben Cohen", "address book", "person"), ("Ben Levi", "contacts", "contact"), ("Bens", "contacts", "contact group")]
    assert [p.get("contact_id") for p in out["people"]] == [None, "00EF", "3"]

    # Outlook's own lookup finds a contact too, by the name and address together.
    s.CreateRecipient = lambda text: NS(Resolve=lambda: True, AddressEntry=Entry("Ben Levi (bl@example.com)", "bl@example.com", user_type=10))
    out = b2.find_people("ben levi", 20, None, "auto")
    assert out["people"] == [{"name": "Ben Levi", "email": "bl@example.com", "company": "Acme", "kind": "contact", "source": "contacts", "contact_id": "00EF"}]
    s.CreateRecipient = lambda text: NS(Resolve=lambda: True, AddressEntry=Entry(text, text, user_type=30))  # an address alone
    assert b2.find_people("BL@example.com", 20, None, "auto")["people"][0]["contact_id"] == "00EF"
    s.CreateRecipient = lambda text: NS(Resolve=lambda: True, AddressEntry=Entry("Bens", "", user_type=11))
    out = b2.find_people("bens", 20, None, "auto")
    assert out["people"] == [{"name": "Bens", "kind": "contact group", "source": "contacts", "contact_id": "3"}]
    s.CreateRecipient = lambda text: NS(Resolve=lambda: True, AddressEntry=Entry("Sales", "bl@example.com", user_type=1))  # a colleagues' group
    assert b2.find_people("sales", 20, None, "auto")["people"][0]["name"] == "Sales"


# -- outlook for mac ------------------------------------------------------------------
@pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")
def test_mac_contacts_by_words_in_any_order(monkeypatch):
    from appscript import k

    from ms_outlook_mcp.backend.mac import MacBackend
    got = lambda v: NS(get=lambda: v)  # noqa: E731
    people = [("José Álvarez", "Zürich AG", "jose@example.com"), ("Dana Cohen", k.missing_value, "dana@example.com"), ("Dan Cohen", k.missing_value, None)]
    ref = NS(id=got([1, 2, 3]), display_name=got([p[0] for p in people]), company=got([p[1] for p in people]), business_phone_number=got([k.missing_value] * 3),
             mobile_number=got([k.missing_value] * 3), email_addresses=got([[{k.address: p[2]}] if p[2] else [] for p in people]))
    b = object.__new__(MacBackend)
    b._account = lambda name: NS(name=got("Ben"), email_address=got("ben@example.com"))
    b._accounts = lambda: [("exchange", b._account(None))]
    b._book = lambda path, acct=None: NS(contacts=ref, account=got(None))
    b._at = lambda acct, book: "Ben/Contacts"
    b.app = lambda: NS(resolve_names=lambda acct, for_name: [])
    names = lambda out: [p["name"] for p in out.get("people", out.get("contacts"))]  # noqa: E731
    for query, found in (("alvarez jose", ["José Álvarez"]), ("cohen, dana", ["Dana Cohen"]), ("zurich", ["José Álvarez"]), ("cohen", ["Dana Cohen", "Dan Cohen"]), ("ohen da", [])):
        assert names(b.find_people(query, 9)) == found and sorted(names(b.list_contacts(None, query, 9, 0))) == sorted(found), query
    out = b.find_people("cohen", 1)
    assert names(out) == ["Dana Cohen"] and out["more"] is True and "more" not in b.find_people("cohen", 2)
    assert b.list_contacts(None, None, 9, 0)["total"] == 3 and names(b.list_contacts(None, "dana@", 9, 0)) == ["Dana Cohen"]
    b.app = lambda: NS(resolve_names=lambda acct, for_name: [{k.name: "Dana Levi", k.address: "new@example.com", k.type: k.missing_value}])
    assert b.find_people("old@example.com", 9)["people"][0]["matched"] == "by another address"
    assert b.find_people("old@exa", 9)["people"][0].get("matched") != "by another address"


@pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")
def test_mac_a_new_business_address_leaves_nothing_of_the_old_one():
    from ms_outlook_mcp.backend.mac import MacBackend
    from ms_outlook_mcp.tools import UpdateContact
    b, done = object.__new__(MacBackend), {}

    class Card:
        def __getattr__(self, name):
            return NS(set=lambda v: done.__setitem__(name, v))
    b._contact, b.get_contact = lambda id: Card(), lambda id: {}
    b.update_contact(UpdateContact(id="1", business_address="5 New Rd"))
    assert done == {"business_street_address": "5 New Rd", "business_city": "", "business_state": "", "business_zip": "", "business_country": ""}
    done.clear()
    b.update_contact(UpdateContact(id="1", job_title="CTO"))
    assert done == {"job_title": "CTO"}
