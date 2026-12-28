"""People, contacts, tasks, categories, signatures and automatic replies in
Outlook for Mac, on a stand-in for its scripting."""

from __future__ import annotations

import datetime as dt
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import tools as T
from ms_outlook_mcp.errors import OutlookError

if sys.platform != "darwin":
    pytest.skip("appscript is on the Mac only", allow_module_level=True)

from appscript import k  # noqa: E402

from ms_outlook_mcp.backend import mac  # noqa: E402

D = dt.datetime


class One:
    """One object: each property is asked for, or set, by itself."""

    def __init__(self, **values):
        self.__dict__.update(values=values, among=None)

    def __getattr__(self, name):
        if name == "properties":
            return NS(get=lambda: {getattr(k, n): v for n, v in self.values.items()})
        if name.startswith("_"):
            raise AttributeError(name)
        return NS(get=lambda: self.values.get(name, k.missing_value), set=lambda value: self.values.update({name: value}))

    def delete(self):
        self.among.remove(self)


class All(list):
    """Every object of a kind: a property is asked for of all at once."""

    def __init__(self, *ones):
        super().__init__(ones)
        for one in ones:
            one.__dict__["among"] = self

    def add(self, one):
        self.append(one)
        one.__dict__["among"] = self
        return one

    def get(self):
        return list(self)

    def ID(self, number):
        found = [one for one in self if one.values.get("id") == number]
        return found[0] if found else NS()  # an error only when it is used

    def __getattr__(self, name):
        if name.startswith("_"):
            raise AttributeError(name)
        return NS(get=lambda: [one.values.get(name, k.missing_value) for one in self])


@pytest.fixture
def b(monkeypatch):
    back = object.__new__(mac.MacBackend)
    app = NS(contacts=All(), tasks=All(), categories=All(One(name="Work", color=[65535, 0, 257]), One(name="Press", color=k.missing_value)), signatures=All(), made=[])

    def make(new, with_properties, at=None):
        kind = {k.contact: app.contacts, k.task: app.tasks, k.category: app.categories, k.signature: app.signatures}[new]
        app.made.append((new, at))
        return kind.add(One(**{"id": 100 + len(kind), **{key.name: value for key, value in with_properties.items()}}))
    app.make = make
    back.app = lambda: app
    back.box = app
    back._account = lambda name: One(name=name or "Me")
    back._accounts = lambda: [("exchange", One(name="Me"))]
    back._at = lambda acct, folder: folder.values["path"]
    back.book = One(path="Me/Contacts", account=One(name="Me"))
    back.book.__dict__["contacts"] = app.contacts
    back.asked = []
    back._book = lambda path=None, acct=None: back.asked.append(path) or back.book
    folder = One(path="Me/Tasks")
    folder.__dict__["tasks"] = app.tasks
    back._task_folder = lambda path: (One(name="Me"), folder)
    return back


# -- a person --------------------------------------------------------------


def found(b, *records):
    b.box.resolve_names = lambda acct, for_name: list(records)
    b._kind = lambda r: "group" if r.get(k.name) == "Editors" else "person"


def test_a_person_and_a_group(b):
    dana = {k.name: "Dana", k.address: "dana@example.com"}
    found(b, dana, k.missing_value)
    out = b.get_person("dana")
    assert (out["name"], out["email"], out["kind"]) == ("Dana", "dana@example.com", "person") and "need Windows" in out["note"]
    found(b, {k.name: "Editors", k.address: "editors@example.com"})
    b.box.expand = lambda r, exchange_account: [dana, k.missing_value]
    out = b.get_person("editors")
    assert out["members"] == [{"name": "Dana", "email": "dana@example.com", "kind": "person"}] and "note" not in out
    b.box.expand = lambda r, exchange_account: None
    assert b.get_person("editors")["members"] == []


def test_no_one_or_more_than_one(b):
    dana = {k.name: "Dana", k.address: "dana@example.com"}
    for records in ((), (dana, dana)):
        found(b, *records)
        with pytest.raises(OutlookError, match="matches no one, or more than one"):
            b.get_person("dana")

    def fails(acct, for_name):
        raise RuntimeError("no such account")
    for answer in (fails, lambda acct, for_name: None):
        b.box.resolve_names = answer
        with pytest.raises(OutlookError, match="matches no one"):
            b.get_person("dana")


# -- a colleague, with a personal mailbox as the default account ------------


@pytest.fixture
def two(b):
    """The account Me, which knows no one, and Work, which knows Chen."""
    me, work = One(name="Me", email_address="me@example.com"), One(name="Work", email_address="ben@example.org")
    b.lookups = []

    def resolve(acct, for_name):
        b.lookups.append((acct.values["name"], for_name))
        return [{k.name: "Chen Wei", k.address: "chen@example.org"}] if acct is work and for_name.startswith("Chen") else []
    b.box.resolve_names = resolve
    b.box.expand = lambda r, exchange_account: []
    b._account = lambda name: {None: me, "Me": me, "Work": work}[name]
    b._accounts = lambda: [("exchange", me), ("exchange", work)]
    b._book = lambda path=None, acct=None: None
    b._kind = lambda r: "person"
    return b


def test_a_colleague_is_found_through_the_other_account(two, monkeypatch):
    monkeypatch.setattr(T.be, "backend", lambda: two)
    out = T.find_people(T.FindPeople(query="Chen"))
    assert [x["email"] for x in out["people"]] == ["chen@example.org"] and out["account"] == "Work" and "account 'Work' does: give it as `account`" in out["note"]
    out = T.resolve_recipient(T.ResolveRecipient(query="Chen"))
    assert out["resolved"] and out["recipient"]["email"] == "chen@example.org" and out["account"] == "Work" and "'Work' does" in out["account_note"]
    assert two.get_person("Chen")["email"] == "chen@example.org"
    two.lookups.clear()
    out = T.find_people(T.FindPeople(query="Chen", account="Me"))  # named, so only that one is asked
    assert out["count"] == 0 and "No match" in out["note"] and "other_account" not in out and two.lookups == [("Me", "Chen")]
    with pytest.raises(OutlookError, match="matches no one"):
        two.get_person("Chen", "Me")
    out = T.find_people(T.FindPeople(query="Chen", account="Work"))
    assert out["count"] == 1 and "note" not in out
    out = T.find_people(T.FindPeople(query="Zoe"))  # no account knows them: the answer is the default one's
    assert out["account"] == "Me" and out["count"] == 0 and two.lookups[-2:] == [("Me", "Zoe"), ("Work", "Zoe")]
    assert "account_note" not in T.resolve_recipient(T.ResolveRecipient(query="Zoe"))


def test_a_draft_says_which_account_knows_a_name(two):
    two._writes_from = lambda msg: two._account(None)
    out = two._known_elsewhere(None, ["Chen", "Zoe"])
    assert "'Chen' is Chen Wei <chen@example.org> in the account 'Work'. To write" in out["unresolved_note"] and "Zoe" not in out["unresolved_note"]
    assert two._known_elsewhere(None, ["Zoe"]) == {} and "first 5" not in out["unresolved_note"]
    assert "Only the first 5 names" in two._known_elsewhere(None, ["Chen"] * 6)["unresolved_note"]
    two.lookups.clear()
    two._known_elsewhere(None, [f"Zoe {i}" for i in range(30)])
    assert len(two.lookups) == 10  # five names, in each account

    class CommandError(Exception):
        errornumber = -1728

    def fails(acct, text):
        raise CommandError
    two._resolve = fails
    assert two._known_elsewhere(None, ["Chen"]) == {}
    CommandError.errornumber = -1712  # Outlook does not answer
    with pytest.raises(CommandError):
        two._known_elsewhere(None, ["Chen"])


def test_a_name_that_the_drafts_account_knows_twice_is_not_looked_for_elsewhere(two):
    two._writes_from = lambda msg: two._account(None)
    two.box.resolve_names = lambda acct, for_name: [{k.name: f"{for_name} {n}", k.address: f"{n}@example.com"} for n in ((1, 2) if acct.values["name"] == "Me" else (3,))]
    assert two._resolve(two._account("Work"), "Dana")[1] == "3@example.com"
    assert two._known_elsewhere(None, ["Dana"]) == {}  # one of the two here is meant


def test_a_group_is_opened_in_the_account_that_knows_it(two):
    two._kind = lambda r: "group"
    two.box.expand = lambda r, exchange_account: [{k.name: exchange_account.values["name"], k.address: "x@example.org"}]
    assert two.get_person("Chen")["members"][0]["name"] == "Work"


def test_out_of_office_in_free_busy(two):
    """Outlook's word for it, seen 2026-12-28, is "oof"."""
    asked = []
    states = ["free", "tentative", "busy", "free", "oof", "free", "out of office", "working elsewhere", "something new"]
    raw = ["ben@example.org", None] + [x for s in states for x in (None, None, s)]
    acct = NS(email_address=NS(get=lambda: "ben@example.org"), query_freebusy=lambda **how: asked.append(how["for_attendees"]) or raw)
    two._accounts = lambda: [("exchange", acct)]
    start = dt.datetime(2027, 1, 4, 9)
    out = two.get_free_busy(["chen@example.org"], start, start + dt.timedelta(minutes=270), 30)
    assert [b["status"] for b in out["people"][0]["busy"]] == ["tentative", "busy", "out_of_office", "out_of_office", "working_elsewhere", "unknown"] and asked == ["chen@example.org"]


# -- contacts --------------------------------------------------------------


def address(*addresses):
    return [{k.address: a, k.type: k.work} for a in addresses]


def test_a_new_contact(b):
    out = b.create_contact(T.CreateContact(first_name="Dana", company="Paper", emails=["a@example.com", "b@example.com"], business_address="1 Main St", notes="Met in May",
                                           categories=["work", "Work", "Press"]))
    c, = b.box.contacts
    assert b.box.made == [(k.contact, b.book)] and c.values["email_addresses"] == address("a@example.com", "b@example.com")
    assert [x.values["name"] for x in c.values["category"]] == ["Work", "Press"]  # Outlook's own spelling, once each
    assert (out["id"], out["first_name"], out["company"], out["emails"], out["business_address"], out["notes"], out["categories"]) == (
        "100", "Dana", "Paper", ["a@example.com", "b@example.com"], "1 Main St", "Met in May", ["Work", "Press"])
    b.create_contact(T.CreateContact(company="Ink", folder="Me/Contacts"))
    assert b.asked == [None, "Me/Contacts"] and "email_addresses" not in b.box.contacts[1].values and "category" not in b.box.contacts[1].values


def test_a_contact_that_can_not_be_made(b):
    with pytest.raises(OutlookError, match="No such categories: 'Home'. outlook_create_category adds one."):
        b.create_contact(T.CreateContact(company="Paper", categories=["Work", "Home"]))
    b._book = lambda path=None, acct=None: None
    for call in (lambda: b.create_contact(T.CreateContact(company="Paper")), lambda: b.list_contacts(None, None, 10, 0)):
        with pytest.raises(OutlookError, match="has no contacts folder"):
            call()
    assert not b.box.contacts


def test_only_the_fields_given_change(b):
    c = b.box.contacts.add(One(id=7, display_name="Dana", first_name="Dana", job_title="Editor", email_addresses=address("a@example.com"), category=[b.box.categories[0]],
                               business_street_address="1 Main St", business_city="Haifa", business_country="Israel"))
    out = b.update_contact(T.UpdateContact(id="7", last_name="Levi", job_title=""))
    assert (out["first_name"], out["last_name"], out["emails"], out["categories"], out["business_address"]) == ("Dana", "Levi", ["a@example.com"], ["Work"], "1 Main St, Haifa, Israel")
    assert "job_title" not in out
    out = b.update_contact(T.UpdateContact(id="7", emails=["c@example.com"], categories=[], business_address="2 Side St, Jaffa"))
    assert (out["emails"], out["business_address"], c.values["category"]) == (["c@example.com"], "2 Side St, Jaffa", [])  # nothing of the old address
    with pytest.raises(OutlookError, match="No such categories"):
        b.update_contact(T.UpdateContact(id="7", last_name="Other", categories=["Home"]))
    assert c.values["last_name"] == "Levi"


def test_contacts_by_name(b):
    b.box.contacts = b.book.__dict__["contacts"] = All(
        One(id=1, display_name="ada", company="Ink", email_addresses=address("ada@example.com", "n@example.com"), business_phone_number="1", mobile_number=k.missing_value),
        One(id=2, display_name="José Levi", company=k.missing_value, email_addresses=[], business_phone_number="", mobile_number="2"),
        One(id=3, display_name=k.missing_value, company="Paper", email_addresses=k.missing_value, business_phone_number=k.missing_value, mobile_number=k.missing_value))
    out = b.list_contacts(None, None, 10, 0)
    assert [c["id"] for c in out["contacts"]] == ["3", "1", "2"] and (out["total"], out["folder"]) == (3, "Me/Contacts")
    assert out["contacts"] == [{"id": "3", "company": "Paper"}, {"id": "1", "name": "ada", "company": "Ink", "email": "ada@example.com", "business_phone": "1"},
                               {"id": "2", "name": "José Levi", "mobile_phone": "2"}]
    assert [c["id"] for c in b.list_contacts(None, None, 1, 1)["contacts"]] == ["1"]
    for query, ids in (("jose", ["2"]), ("n@example", ["1"]), ("paper", ["3"]), ("nobody", [])):
        assert [c["id"] for c in b.list_contacts(None, query, 10, 0)["contacts"]] == ids
    b.box.contacts[:] = []
    assert b.list_contacts(None, None, 10, 0)["contacts"] == []


def test_deleting_a_contact_and_one_that_is_not_there(b):
    b.box.contacts.add(One(id=7, display_name="Dana"))
    assert b.delete_contact("7") == {"deleted": True, "name": "Dana", "where": "Deleted Items"} and not b.box.contacts
    for id in ("7", "x"):
        with pytest.raises(OutlookError, match=f"No contact with id {id}"):
            b.get_contact(id)
        with pytest.raises(OutlookError, match=f"No task with id {id}"):
            b.get_task(id)


# -- tasks -----------------------------------------------------------------


def test_a_new_task(b):
    out = b.create_task(T.CreateTask(subject="Report", start="2027-01-04", due="2027-01-08", reminder="2027-01-07T09:30", priority="high", body="For Dana\n", categories=["work"]))
    t, = b.box.tasks
    assert (t.values["due_date"], t.values["todo_flag"], b.box.made[0][1].values["path"]) == (D(2027, 1, 8), k.not_completed, "Me/Tasks")
    assert out == {"id": "100", "subject": "Report", "due": "2027-01-08", "start": "2027-01-04", "completed": False, "priority": "high", "reminder": "2027-01-07T09:30:00",
                   "body": "For Dana", "categories": ["Work"]}


def test_a_task_is_changed_done_and_opened_again(b):
    b.box.tasks.add(One(id=7, name="Report", due_date=D(2027, 1, 8), priority=k.priority_normal, todo_flag=k.not_completed, category=[b.box.categories[0]]))
    out = b.update_task(T.UpdateTask(id="7", subject="Plan"))
    assert (out["subject"], out["due"], out["completed"], out["categories"]) == ("Plan", "2027-01-08", False, ["Work"])
    assert b.update_task(T.UpdateTask(id="7", completed=True, categories=[]))["completed"] is True
    b.box.tasks[0].values["completed_date"] = D(2027, 1, 5)
    assert b.get_task("7")["completed_on"] == "2027-01-05"
    out = b.update_task(T.UpdateTask(id="7", completed=False))
    assert out["completed"] is False and "completed_on" not in out and "categories" not in out
    with pytest.raises(OutlookError, match="Percent complete isn't kept on the Mac"):
        b.update_task(T.UpdateTask(id="7", subject="Other", percent_complete=40))
    with pytest.raises(OutlookError, match="No such categories"):
        b.update_task(T.UpdateTask(id="7", subject="Other", categories=["Home"]))
    assert b.box.tasks[0].values["name"] == "Plan"
    assert b.delete_task("7") == {"deleted": True, "subject": "Plan", "where": "Deleted Items"} and not b.box.tasks


def test_tasks_by_their_due_date(b):
    def task(id, name, due=k.missing_value, flag=k.not_completed):
        b.box.tasks.add(One(id=id, name=name, due_date=due, start_date=k.missing_value, todo_flag=flag, priority=k.priority_normal))
    for t in ((1, "b"), (2, "late", D(2027, 1, 9)), (3, "a"), (4, "soon", D(2027, 1, 5)), (5, "done", D(2027, 1, 1), k.completed), (6, "done too", D(2027, 1, 2), mac._flag_done())):
        task(*t)
    out = b.list_tasks(None, False, 3)
    assert [t["id"] for t in out["tasks"]] == ["4", "2", "3"] and (out["count"], out["more"], out["folder"]) == (3, True, "Me/Tasks") and "due" not in out["tasks"][2]
    out = b.list_tasks(None, True, 10)
    assert [t["id"] for t in out["tasks"]] == ["5", "6", "4", "2", "3", "1"] and [t["completed"] for t in out["tasks"][:3]] == [True, True, False] and not out["more"]


# -- marks on messages -----------------------------------------------------


@pytest.fixture
def mail(b):
    message = One(is_read=False, todo_flag=k.not_flagged, category=[])

    def look(id):
        if id == "9":
            raise OutlookError("No message with id 9.")
        return message
    b._message = look
    b.message = message
    return b


def test_messages_are_marked_read_each_by_itself(mail):
    out = mail.mark_read(["1", "9"], True)
    assert mail.message.values["is_read"] is True and out["results"] == [{"id": "1", "read": True}]
    assert out["failed"] == [{"id": "9", "error": "No message with id 9."}]


@pytest.mark.parametrize("flag, due, now", [("follow_up", dt.date(2027, 1, 8), k.not_completed), ("follow_up", None, k.not_completed), ("clear", None, k.not_flagged)])
def test_flags(mail, flag, due, now):
    result, = mail.flag_messages(["1"], flag, due)["results"]
    assert mail.message.values["todo_flag"] == now and mail.message.values.get("due_date") == (D(2027, 1, 8) if due else None) and result.get("due") == (due and "2027-01-08")
    mail.flag_messages(["1"], "complete", None)
    assert mail.message.values["todo_flag"] == mac._flag_done()


def test_categories_of_a_message(mail):
    def now():
        return [c.values["name"] for c in mail.message.values["category"]]
    assert mail.set_categories(["1"], ["work", "WORK"], [], None)["results"][0]["categories"] == ["Work"] and now() == ["Work"]
    mail.set_categories(["1"], ["press"], ["work"], None)
    assert now() == ["Press"]
    mail.set_categories(["1"], [], [], ["work", "Work", "press"])
    assert now() == ["Work", "Press"]
    with pytest.raises(OutlookError, match="No such categories: 'Home'"):
        mail.set_categories(["1"], [], [], ["Home"])
    mail.set_categories(["1"], [], [], [])
    assert now() == []


# -- categories ------------------------------------------------------------


def test_the_categories_and_their_colors(b):
    assert b.list_categories()["categories"] == [{"name": "Work", "color": "#ff0001"}, {"name": "Press"}]
    assert b._category_colors(["work", "Press", "Gone"]) == {"work": "#ff0001", "Press": "none", "Gone": "none"}


def test_a_new_category(b):
    assert b.create_category("Home", "blue") == {"created": "Home", "color": "blue"}
    assert b.box.categories[-1].values["color"] == [c * 257 for c in mac.MAC_COLORS["blue"]]
    b.create_category("Plain", "none")
    assert "color" not in b.box.categories[-1].values
    with pytest.raises(OutlookError, match="already a category 'WORK'"):
        b.create_category("WORK", "blue")
    assert len(b.box.categories) == 4


def test_a_category_is_changed_and_deleted(b):
    out = b.update_category("work", "Office", "blue")
    assert (out["name"], out["color"]) == ("Office", "blue") and b.box.categories[0].values["color"] == [c * 257 for c in mac.MAC_COLORS["blue"]]
    assert b.update_category("office", "OFFICE", None) == {"name": "OFFICE", "color": "unchanged", "note": out["note"]}
    with pytest.raises(OutlookError, match="already a category 'press'"):
        b.update_category("OFFICE", "press", None)
    assert b.delete_category("office")["deleted"] == "OFFICE" and len(b.box.categories) == 1
    with pytest.raises(OutlookError, match="No category named 'office'"):
        b.delete_category("office")


# -- signatures ------------------------------------------------------------


def test_signatures(b):
    b.create_signature("Work", "Dana\nEditor & <chief>")
    s, = b.box.signatures
    assert "Editor &amp; &lt;chief&gt;" in s.values["content"]
    s.values["plain_text_content"] = "Dana\nEditor\n\n"
    assert b.list_signatures()["signatures"] == ["Work"] and b._signatures_html() == [mac.body_of(s.values["content"])]
    assert b.get_signature("work") == {"name": "Work", "text": "Dana\nEditor", "html": s.values["content"]}
    assert "Editor &amp;" in b._signature_html("work")
    with pytest.raises(OutlookError, match="already a signature 'WORK'"):
        b.create_signature("WORK", "x")
    with pytest.raises(OutlookError, match="No signature 'Home'. Signatures: 'Work'"):
        b.get_signature("Home")
    with pytest.raises(OutlookError, match="isn't possible on the Mac"):
        b._signature_html("Default")


# -- automatic replies -----------------------------------------------------


@pytest.fixture
def replies(b):
    kept = {k.enabled: False, k.scheduled: True, k.start_on: D(2026, 1, 1), k.end_on: D(2026, 1, 2), k.autoreply_message: "Old\n", k.external_message: "Old, outside",
            k.send_to_external: True, k.send_only_to_known: True}
    b._exchange = b._account
    b.box.query_autoreply_data = lambda acct: b.kept
    b.box.set_autoreply_data = lambda acct, new_data: setattr(b, "kept", new_data)
    b.kept = kept
    return b


def test_automatic_replies_that_are_read(replies):
    out = replies.get_auto_reply(None)
    assert (out["enabled"], out["scheduled"], out["start"], out["message"], out["external"]) == (False, True, "2026-01-01T00:00:00", "Old", "known")
    replies.kept.update({k.send_only_to_known: False, k.scheduled: False})
    out = replies.get_auto_reply(None)
    assert (out["external"], out["start"], out["end"]) == ("all", None, None)


def test_automatic_replies_with_and_without_dates(replies):
    before = replies.kept
    out = replies.set_auto_reply(T.SetAutoReply(enabled=True, message="Away"))
    assert (out["enabled"], out["scheduled"], out["message"], out["external_message"], out["external"]) == (True, False, "Away", "Old, outside", "known")
    assert before[k.enabled] is False  # Outlook's own record is left as it was read
    out = replies.set_auto_reply(T.SetAutoReply(enabled=True, start="2027-01-04T09:00", end="2027-01-08T17:00", external="all", external_message="Back soon"))
    assert (out["scheduled"], out["start"], out["end"], out["external"], out["external_message"], out["message"]) == (
        True, "2027-01-04T09:00:00", "2027-01-08T17:00:00", "all", "Back soon", "Away")
    out = replies.set_auto_reply(T.SetAutoReply(enabled=False, external="none"))
    assert (out["enabled"], out["scheduled"], out["external"]) == (False, True, "none")
