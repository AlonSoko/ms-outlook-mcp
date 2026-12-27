"""People, contacts, tasks and categories on Windows, without Outlook."""

from __future__ import annotations

import datetime as dt
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import tools as T
from ms_outlook_mcp.backend import win
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.errors import OutlookError

UTC, NONE = dt.timezone.utc, dt.datetime(4501, 1, 1, tzinfo=dt.timezone.utc)


class Few(list):
    Count = property(len)

    def Item(self, number):
        return self[number - 1]


@pytest.fixture
def b(monkeypatch):
    monkeypatch.setattr(win, "path_of", lambda f: f.path)
    back = object.__new__(WinBackend)
    back.ns = NS()
    back.session = lambda: back.ns
    back._not_deleted = lambda item: None
    return back


# -- a person --------------------------------------------------------------


def entry(name="Dana", kind="person", **has):
    return NS(Name=name, Address=f"{name.lower()}@example.com", kind=kind, **has)


@pytest.fixture
def book(b):
    b._smtp = lambda e, address=None: e.Address
    b._kind = lambda e: e.kind
    b._of_entry = lambda e, *names: [12]
    b.found = entry()
    b.ns.CreateRecipient = lambda who: NS(Resolve=lambda: b.found is not None, AddressEntry=b.found)
    return b


def broken(*_):
    raise RuntimeError("The operation failed.")


def colleague(**has):
    return NS(**{**dict(JobTitle="Editor", Department="News", OfficeLocation="", BusinessTelephoneNumber="1", FirstName="Dana", LastName="Levi", Alias="dana",
                        CompanyName="", MobileTelephoneNumber="", StreetAddress="1 Main St", City="", StateOrProvince=None, PostalCode="123",
                        GetExchangeUserManager=lambda: NS(Name="Noa", PrimarySmtpAddress="noa@example.com"), GetDirectReports=lambda: Few([entry("Gil")]),
                        GetMemberOfList=lambda: Few([NS(Name="Editors")])), **has})


def test_a_colleague_in_full(book):
    book.found = entry(GetExchangeUser=colleague)
    assert book.get_person("dana") == {
        "name": "Dana", "email": "dana@example.com", "kind": "person", "job_title": "Editor", "department": "News", "phone": "1", "first_name": "Dana",
        "last_name": "Levi", "alias": "dana", "address": "1 Main St, 123", "manager": {"name": "Noa", "email": "noa@example.com"},
        "direct_reports": [{"name": "Gil", "email": "gil@example.com"}], "member_of": ["Editors"]}


@pytest.mark.parametrize("has", [dict(GetExchangeUserManager=broken, GetDirectReports=broken, GetMemberOfList=broken),
                                 dict(GetExchangeUserManager=lambda: None, GetDirectReports=lambda: Few(), GetMemberOfList=lambda: None)])
def test_a_colleague_without_the_people_around(book, has):
    book.found = entry(GetExchangeUser=lambda: colleague(**has))
    out = book.get_person("dana")
    assert out["last_name"] == "Levi" and not {"manager", "direct_reports", "member_of"} & set(out)


@pytest.mark.parametrize("user", [broken, lambda: None])
def test_someone_who_is_not_in_the_organization(book, user):
    book.found = entry(kind="outside address", GetExchangeUser=user)
    assert book.get_person("dana@example.com") == {"name": "Dana", "email": "dana@example.com", "kind": "outside address"}


def test_a_room_says_its_seats(book):
    book.found = entry("Blue", kind="room", GetExchangeUser=broken)
    assert book.get_person("blue")["seats"] == 12


def test_no_one_or_more_than_one(book):
    book.found = None
    with pytest.raises(OutlookError, match="'dan' matches no one, or more than one"):
        book.get_person("dan")


@pytest.mark.parametrize("dl", [lambda: NS(GetExchangeDistributionListMembers=lambda: [entry("Gil")]), lambda: None, broken])
def test_a_group_says_its_members(book, dl):
    book.found = entry("Editors", kind="group", GetExchangeDistributionList=dl, Members=[entry("Gil")])
    assert book.get_person("editors")["members"] == [{"name": "Gil", "email": "gil@example.com", "kind": "person"}]
    book.found = entry("Editors", kind="group", GetExchangeDistributionList=lambda: None, Members=None)
    assert book.get_person("editors")["members"] == []


# -- contacts --------------------------------------------------------------


class Item:
    """An item that is saved, or not, with the properties Outlook has for it."""

    def __init__(self, folder, **has):
        self.__dict__.update({"Parent": folder, "EntryID": "NEW", "Categories": "", "saved": 0, "gone": False, **has})
        self.__dict__["PropertyAccessor"] = NS(SetProperty=lambda name, value: self.__dict__.update(Categories=", ".join(value)))

    def __setattr__(self, name, value):
        assert name in self.__dict__, f"{name} is no property of it"
        self.__dict__[name] = value

    def Save(self):
        self.__dict__["saved"] += 1

    def Delete(self):
        self.__dict__["gone"] = True


def contact(folder, **has):
    names = ("FirstName", "LastName", "CompanyName", "JobTitle", "Department", "BusinessTelephoneNumber", "MobileTelephoneNumber", "HomeTelephoneNumber",
             "BusinessAddress", "Body", "FullName", *(f"Email{n}{x}" for n in (1, 2, 3) for x in ("Address", "DisplayName")))
    return Item(folder, **{"MessageClass": "IPM.Contact", **dict.fromkeys(names, ""), **has})


@pytest.fixture
def people(b):
    """The default contacts folder, one more, and one of mail."""
    made = []

    def add(kind):
        assert kind == 2
        made.append(contact(f))
        return made[-1]
    f = NS(path="Me/Contacts", DefaultItemType=2, Items=NS(Add=add))
    b.made, b.ns.GetDefaultFolder = made, lambda kind: {10: f}[kind]
    b._folder = lambda path: {"Me/Contacts": f, "Me/Inbox": NS(path="Me/Inbox", DefaultItemType=0)}[path]
    b._item = lambda id: next(c for c in made if id in (c.EntryID, "1"))
    return b


def test_a_new_contact(people):
    out = people.create_contact(T.CreateContact(first_name="Dana", company="Paper", emails=["a@example.com", "b@example.com"], business_address="1 Main St\nHaifa",
                                                notes="Met in May", categories=["Work", "work", "Press"]))
    c, = people.made
    assert (c.FirstName, c.CompanyName, c.BusinessAddress, c.Body, c.LastName, c.saved) == ("Dana", "Paper", "1 Main St\nHaifa", "Met in May", "", 1)
    assert (c.Email1Address, c.Email2Address, c.Email3Address, c.Categories) == ("a@example.com", "b@example.com", "", "Work, Press")
    assert (out["id"], out["emails"], out["folder"]) == ("NEW", ["a@example.com", "b@example.com"], "Me/Contacts")


def test_a_contact_goes_to_a_contacts_folder_only(people):
    assert people.create_contact(T.CreateContact(company="Paper", folder="Me/Contacts"))["company"] == "Paper"
    with pytest.raises(OutlookError, match="'Me/Inbox' is not a contacts folder"):
        people.create_contact(T.CreateContact(company="Paper", folder="Me/Inbox"))
    assert len(people.made) == 1


def test_only_the_fields_given_change(people):
    people.made.append(c := contact(None, FirstName="Dana", JobTitle="Editor", Email1Address="a@example.com", Email2Address="b@example.com", Categories="Work"))
    c.Parent = NS(path="Me/Contacts")
    people.update_contact(T.UpdateContact(id="1", last_name="Levi", job_title=""))
    assert (c.FirstName, c.LastName, c.JobTitle, c.Email2Address, c.Categories, c.saved) == ("Dana", "Levi", "", "b@example.com", "Work", 1)
    people.update_contact(T.UpdateContact(id="1", emails=["c@example.com"], categories=[]))
    assert (c.Email1Address, c.Email2Address, c.Categories) == ("c@example.com", "", "")
    with pytest.raises(OutlookError, match="can't be a category"):
        people.update_contact(T.UpdateContact(id="1", last_name="Other", categories=["a;b"]))
    assert (c.LastName, c.saved) == ("Levi", 2)  # refused before anything changed


def test_what_is_not_a_contact(people):
    people.made.append(c := contact(NS(path="Me/Inbox"), Subject="Hi"))
    c.MessageClass = "IPM.Note"
    for call in (people.get_contact, people.delete_contact, lambda id: people.update_contact(T.UpdateContact(id=id, company="x"))):
        with pytest.raises(OutlookError, match=r"That item is not a contact \(IPM.Note\)"):
            call("1")
    assert not c.saved and not c.gone


def test_a_contact_group(people):
    people._smtp = lambda e, address=None: address
    people.made.append(g := Item(NS(path="Me/Contacts"), MessageClass="IPM.DistList", DLName="Press", MemberCount=2,
                                 GetMember=lambda i: NS(Name=f"P{i}", Address=f"p{i}@example.com", AddressEntry=None)))
    assert people.get_contact("1") == {"id": "1", "kind": "contact group", "name": "Press", "folder": "Me/Contacts",
                                       "members": [{"name": "P1", "email": "p1@example.com"}, {"name": "P2", "email": "p2@example.com"}]}
    with pytest.raises(OutlookError, match="not a contact"):  # its fields are not a contact's
        people.update_contact(T.UpdateContact(id="1", company="x"))
    assert people.delete_contact("1") == {"deleted": True, "name": "Press", "where": "Deleted Items"} and g.gone


def test_deleting_a_contact(people):
    people.made.append(c := contact(None, FullName="Dana Levi"))
    assert people.delete_contact("1")["name"] == "Dana Levi" and c.gone


# -- tasks -----------------------------------------------------------------


class Task(Item):
    """A task, and what Outlook does with one that repeats: its turns are a
    week apart, and one that is done or moved is left as a task of its own."""

    def __init__(self, folder, repeats=False, **has):
        super().__init__(folder, **{**dict(MessageClass="IPM.Task", Subject="Report", DueDate=NONE, StartDate=NONE, Status=0, Complete=False, Importance=1, PercentComplete=0,
                                           DateCompleted=NONE, ReminderSet=False, ReminderTime=NONE, Body="", IsRecurring=repeats, moved=False), **has})

    def __setattr__(self, name, value):
        super().__setattr__(name, value)
        if name == "DueDate" and self.IsRecurring:
            self.__dict__["moved"] = True

    def MarkComplete(self):
        assert not self.Complete, "it is done already"
        if self.IsRecurring and self.next:
            self.turn()
        else:
            self.__dict__.update(Complete=True, Status=2, PercentComplete=100, DateCompleted=dt.datetime(2027, 1, 4, tzinfo=UTC))

    def turn(self):
        self.Parent.Items.append(Task(self.Parent, DueDate=self.DueDate, Subject=self.Subject))
        self.__dict__.update(DueDate=self.next, moved=False)

    def Save(self):
        super().Save()
        if self.moved and self.IsRecurring and self.next:
            self.turn()


def day(d):
    return dt.datetime(2027, 1, d, tzinfo=UTC)


@pytest.fixture
def tasks(b):
    class Items(Few):
        def Add(self, kind):
            assert kind == 3
            self.append(Task(f))
            return self[-1]

        def Restrict(self, wanted):
            assert wanted == "[Complete] = False"
            return [t for t in self if not getattr(t, "Complete", False)]
    f = NS(path="Me/Tasks", DefaultItemType=3)
    f.Items = b.all = Items()
    b.f, b.ns.GetDefaultFolder = f, lambda kind: {13: f}[kind]
    b._folder = lambda path: NS(path=path, DefaultItemType=0)
    b._item = lambda id: b.all[0]
    return b


def test_a_new_task(tasks):
    out = tasks.create_task(T.CreateTask(subject="Report", start="2027-01-04", due="2027-01-08", reminder="2027-01-07T09:30", priority="high", body="For Dana", categories=["Work"]))
    t, = tasks.all
    assert (t.StartDate, t.DueDate, t.ReminderTime, t.Importance, t.Categories, t.saved) == (day(4), day(8), dt.datetime(2027, 1, 7, 9, 30, tzinfo=UTC), 2, "Work", 1)
    assert out == {"id": "NEW", "subject": "Report", "due": "2027-01-08", "start": "2027-01-04", "status": out["status"], "completed": False, "priority": "high",
                   "percent_complete": 0, "reminder": "2027-01-07T09:30:00", "body": "For Dana", "categories": ["Work"], "folder": "Me/Tasks"}
    with pytest.raises(OutlookError, match="'Me/Inbox' is not a tasks folder"):
        tasks.create_task(T.CreateTask(subject="Report", folder="Me/Inbox"))


def test_tasks_by_their_due_date(tasks):
    tasks.all += [Task(tasks.f, Subject="b"), Task(tasks.f, Subject="late", DueDate=day(9)), Task(tasks.f, Subject="a"), Task(tasks.f, Subject="soon", DueDate=day(5)),
                  Task(tasks.f, Subject="done", DueDate=day(1), Complete=True, Status=2), NS(MessageClass="IPM.Note")]
    out = tasks.list_tasks(None, False, 3)
    assert [t["subject"] for t in out["tasks"]] == ["soon", "late", "a"] and (out["count"], out["more"], out["folder"]) == (3, True, "Me/Tasks")
    assert "due" not in out["tasks"][2]
    out = tasks.list_tasks(None, True, 10)
    assert [t["subject"] for t in out["tasks"]] == ["done", "soon", "late", "a", "b"] and (out["count"], out["more"]) == (5, False)


def test_only_what_is_given_changes_in_a_task(tasks):
    tasks.all.append(t := Task(tasks.f, DueDate=day(8), Body="For Dana", Categories="Work"))
    out = tasks.update_task(T.UpdateTask(id="1", subject="Plan", percent_complete=40))
    assert (t.Subject, t.DueDate, t.Body, t.Categories, t.PercentComplete, t.Importance, out["id"]) == ("Plan", day(8), "For Dana", "Work", 40, 1, "1") and "note" not in out
    with pytest.raises(OutlookError, match="can't be a category"):
        tasks.update_task(T.UpdateTask(id="1", subject="Other", categories=[" "]))
    assert t.Subject == "Plan"
    t.MessageClass = "IPM.Note"
    for call in (lambda: tasks.update_task(T.UpdateTask(id="1", subject="x")), lambda: tasks.get_task("1"), lambda: tasks.delete_task("1")):
        with pytest.raises(OutlookError, match="not a task"):
            call()
    assert not t.gone


@pytest.mark.parametrize("done", [{"completed": True}, {"percent_complete": 100}, {"completed": True, "percent_complete": 100}])
def test_a_task_is_done_and_opened_again(tasks, done):
    tasks.all.append(t := Task(tasks.f))
    out = tasks.update_task(T.UpdateTask(id="1", **done))
    assert t.Complete and out["completed_on"] == "2027-01-04" and "note" not in out
    assert "note" not in tasks.update_task(T.UpdateTask(id="1", **done))  # done already
    out = tasks.update_task(T.UpdateTask(id="1", completed=False))
    assert (t.Complete, t.Status, t.PercentComplete) == (False, 0, 0) and "completed_on" not in out
    tasks.update_task(T.UpdateTask(id="1", **done))
    tasks.update_task(T.UpdateTask(id="1", completed=False, percent_complete=30))
    assert (t.Complete, t.Status, t.PercentComplete) == (False, 1, 30)


@pytest.mark.parametrize("done", [{"completed": True}, {"completed": True, "percent_complete": 100}])
def test_a_turn_of_a_repeating_task_is_done_once(tasks, done):
    tasks.all.append(t := Task(tasks.f, repeats=True, DueDate=day(4), next=day(11)))
    out = tasks.update_task(T.UpdateTask(id="1", **done))
    assert [x.DueDate for x in tasks.all] == [day(11), day(4)] and out["completed_turn"] == {"due": "2027-01-04"} and t.PercentComplete == 0
    assert "The turn due 2027-01-04 is marked done; the id now stands for the next one, due 2027-01-11, which is open" in out["note"]
    assert "both turns" not in out["note"] and "finished turn's" not in out["note"]


def test_the_last_turn_of_a_repeating_task(tasks):
    tasks.all.append(t := Task(tasks.f, repeats=True, DueDate=day(4), next=None))
    out = tasks.update_task(T.UpdateTask(id="1", completed=True))
    assert t.Complete and out["completed"] and not {"note", "completed_turn"} & set(out)
    tasks.all[:] = [Task(tasks.f, repeats=True, DueDate=day(4), next=None)]
    assert "note" not in tasks.update_task(T.UpdateTask(id="1", due="2027-01-06"))  # none comes after it, so none is split off


def test_a_reminder_that_is_off_is_not_told(tasks):
    tasks.all.append(Task(tasks.f, ReminderTime=day(4)))
    assert "reminder" not in tasks.get_task("1")


def test_what_else_is_changed_with_a_turn_that_is_done(tasks):
    tasks.all.append(t := Task(tasks.f, repeats=True, DueDate=day(4), next=day(11)))
    note = tasks.update_task(T.UpdateTask(id="1", completed=True, subject="Plan", due="2027-01-05"))["note"]
    assert "The turn due 2027-01-05" in note and "both turns" in note and "The new dates are the finished turn's alone" in note


def test_a_turn_that_is_moved_is_a_task_of_its_own(tasks):
    tasks.all.append(t := Task(tasks.f, repeats=True, DueDate=day(4), next=day(11)))
    out = tasks.update_task(T.UpdateTask(id="1", due="2027-01-06"))
    assert [x.DueDate for x in tasks.all] == [day(11), day(6)] and "completed_turn" not in out
    assert "now a task of its own due 2027-01-06" in out["note"] and "the next turn, due 2027-01-11" in out["note"]
    assert "note" not in tasks.update_task(T.UpdateTask(id="1", subject="Plan"))


def test_deleting_a_task(tasks):
    tasks.all.append(t := Task(tasks.f))
    assert tasks.delete_task("1") == {"deleted": True, "subject": "Report", "where": "Deleted Items"} and t.gone


# -- categories ------------------------------------------------------------


@pytest.fixture
def colors(b):
    class List(Few):
        def Add(self, name, color):
            self.append(NS(Name=name, Color=color, CategoryID="{" + name + "}"))

        def Remove(self, id):
            self[:] = [c for c in self if c.CategoryID != id]
    b.ns.Categories = List()
    for name, color in (("Work", T.COLORS.index("red")), ("Press", 0), ("Odd", 99)):
        b.ns.Categories.Add(name, color)
    return b


def names(b):
    return [(c.Name, c.Color) for c in b.ns.Categories]


def test_the_categories_and_their_colors(colors):
    assert colors.list_categories() == {"categories": [{"name": "Work", "color": "red"}, {"name": "Press", "color": T.COLORS[0]}, {"name": "Odd", "color": "99"}]}
    assert colors._category_colors(["work", "Press", "Odd", "Gone"]) == {"work": "red", "Press": T.COLORS[0], "Odd": "99", "Gone": "none"}


def test_a_new_category(colors):
    assert colors.create_category("Home", "blue") == {"created": "Home", "color": "blue"} and names(colors)[-1] == ("Home", T.COLORS.index("blue"))
    with pytest.raises(OutlookError, match="already a category 'WORK'"):
        colors.create_category("WORK", "blue")
    assert len(names(colors)) == 4


def test_a_category_gets_another_name_or_color(colors):
    out = colors.update_category("work", "Office", None)
    assert (out["name"], out["color"]) == ("Office", "red") and "keep it" in out["note"]
    assert colors.update_category("office", "OFFICE", "blue")["name"] == "OFFICE"  # its own name in other letters
    assert colors.update_category("Odd", None, None) == {"name": "Odd", "color": "99"}
    with pytest.raises(OutlookError, match="already a category 'press'"):
        colors.update_category("OFFICE", "press", "red")
    assert names(colors)[0] == ("OFFICE", T.COLORS.index("blue"))
    with pytest.raises(OutlookError, match="No category named 'Gone'"):
        colors.update_category("Gone", "x", None)


def test_deleting_a_category(colors):
    assert colors.delete_category("work")["deleted"] == "Work" and [n for n, _ in names(colors)] == ["Press", "Odd"]
    with pytest.raises(OutlookError, match="No category named 'work'"):
        colors.delete_category("work")


# -- a new signature -------------------------------------------------------


def test_a_new_signature_in_both_forms(b, tmp_path):
    b._signature_dir = lambda: str(tmp_path / "Signatures")
    assert b.create_signature("Work", "Dana\r\nEditor & <chief>\n\nשלום") == {"created": "Work"}
    out = b._read_signature("Work")
    assert out["text"].replace("\r\n", "\n") == "Dana\nEditor & <chief>\n\nשלום" and "Editor &amp; &lt;chief&gt;" in out["html"] and "שלום" in out["html"]
    assert b"\r\0\r" not in (tmp_path / "Signatures" / "Work.txt").read_bytes()  # one end for each line
    for ext in (".htm", ".txt", ".rtf"):
        (tmp_path / "Signatures" / f"Old{ext}").write_text("mine")
        with pytest.raises(OutlookError, match="already a signature 'Old'"):
            b.create_signature("Old", "x")
        assert (tmp_path / "Signatures" / f"Old{ext}").read_text() == "mine"
        (tmp_path / "Signatures" / f"Old{ext}").unlink()
