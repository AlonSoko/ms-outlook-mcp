"""Windows without Outlook: categories, signatures' charsets, repeating tasks."""

from __future__ import annotations

import datetime as dt
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.backend.win import KEYWORDS, WinBackend, categories_of, set_categories_of
from ms_outlook_mcp.errors import OutlookError


class Item:
    """An item as Outlook gives it where the region's list separator is `sep`."""

    def __init__(self, *names, sep=";", accessor=True):
        self.names, self.sep, self.accessor, self.UnRead, self.saved = list(names), sep, accessor, False, 0
        self.EntryID = "1"

    @property
    def Categories(self):
        return (self.sep + " ").join(self.names)

    @Categories.setter
    def Categories(self, text):
        self.names = [n.strip() for n in text.split(self.sep) if n.strip()]

    @property
    def PropertyAccessor(self):
        def get(key):
            assert key == KEYWORDS
            return tuple(self.names)

        def put(key, value):
            assert key == KEYWORDS
            self.names = value
        if not self.accessor:
            raise RuntimeError("not given")
        return NS(GetProperty=get, SetProperty=put)

    def Save(self):
        self.saved += 1


@pytest.mark.parametrize("sep", [",", ";"])
def test_categories_whatever_the_regions_separator(sep):
    m = Item("Red", "Blue", sep=sep)
    assert categories_of(m) == ["Red", "Blue"]
    set_categories_of(m, ["Red", "Blue", "Green"])
    assert m.names == ["Red", "Blue", "Green"]
    set_categories_of(m, [])
    assert categories_of(m) == []
    assert categories_of(Item("Red", "Blue", sep=sep, accessor=False)) == ["Red", "Blue"]


@pytest.mark.parametrize("state, categories", [(2, ["Red"]), (3, []), (3, ["Red"])])
def test_one_occurrence_takes_no_categories(state, categories):
    from ms_outlook_mcp.tools import UpdateEvent
    b = object.__new__(WinBackend)
    b._category_names = lambda: ["Red"]
    b._appointment = lambda id: NS(RecurrenceState=state, EntryID="a moved one's own", Categories="Blue")  # anything else asked of it fails
    with pytest.raises(OutlookError, match="whole series, not on one occurrence; nothing was changed.*series' id: '00AB'"):
        b.update_event(UpdateEvent(id="00AB@2026-12-25T09:00", subject="x", categories=categories))


@pytest.mark.parametrize("has, given", [(["Red", "Blue"], ["blue", "RED"]), ([], [])])
def test_one_occurrence_may_be_given_the_categories_it_has(has, given):
    from ms_outlook_mcp.tools import UpdateEvent
    b, a, put = object.__new__(WinBackend), Item(*has), []
    a.RecurrenceState, a.MeetingStatus = 2, 3
    b._appointment, b._event_result = lambda id: a, lambda a, note: "done"
    b._apply_fields = lambda a, p: put.append((p.reminder_minutes, p.categories))
    assert b.update_event(UpdateEvent(id="00AB@2026-12-25T09:00", reminder_minutes=5, categories=given)) == "done"
    assert put == [(5, None)] and a.saved == 1  # Outlook refuses to set even the same ones


def test_adding_a_category_keeps_the_others_apart():
    b, m = object.__new__(WinBackend), Item("Red", "Blue")
    b._mail, b._category_names = lambda i: m, lambda: ["Red", "Blue", "Green"]
    out = b.set_categories(["1"], ["green"], [], None)
    assert m.names == ["Red", "Blue", "Green"] and m.saved == 1 and out["results"][0]["categories"] == m.names
    b.set_categories(["1"], [], ["Blue"], None)
    assert m.names == ["Red", "Green"]


@pytest.mark.parametrize("value, names", [(None, []), ((), []), ("Red", ["Red"]), (("Red", "Blue"), ["Red", "Blue"])])
def test_categories_in_a_table_row(value, names):
    assert win._names(value) == names


HEBREW = "בברכה, דנה \u2013 מנהלת"


@pytest.mark.parametrize("ext, data", [
    (".txt", HEBREW.encode("utf-16")), (".txt", HEBREW.encode("utf-8")), (".txt", b"\xef\xbb\xbf" + HEBREW.encode("utf-8")),
    (".txt", HEBREW.encode("cp1255")), (".txt", (HEBREW + "!").encode("cp1255")),  # odd and even lengths
    (".htm", f'<meta http-equiv=Content-Type content="text/html; charset=windows-1255"><p>{HEBREW}</p>'.encode("cp1255")),
    (".htm", f'<meta charset="utf-8"><p>{HEBREW}</p>'.encode("utf-8")),
])
def test_a_signature_reads_in_the_encoding_it_was_saved_in(tmp_path, ext, data):
    (tmp_path / ("Work" + ext)).write_bytes(data)
    b = object.__new__(WinBackend)
    b._signature_dir = lambda: str(tmp_path)
    out = b.get_signature("Work")
    assert HEBREW in out["html" if ext == ".htm" else "text"]


def test_a_western_signature_stays_as_it_is(tmp_path):
    (tmp_path / "Work.txt").write_bytes("André Müller\r\nCafé".encode("cp1252"))
    b = object.__new__(WinBackend)
    b._signature_dir = lambda: str(tmp_path)
    assert b.get_signature("Work")["text"].splitlines() == ["André Müller", "Café"]


class Task:
    """A daily task: a turn that is finished or moved to another day becomes a
    task of its own, and this one the next turn, until `turns` run out."""
    MessageClass, Subject, StartDate, Status = "IPM.Task", "Backup", None, 0

    def __init__(self, turns, complete=False):
        self.turns, self.IsRecurring, self.Complete = turns, turns > 0, complete
        self.DueDate = self.due = dt.datetime(2026, 12, 25)
        self.finished, self.percent, self.Parent = 0, 0, NS(Items=NS(Count=1))

    def split(self):
        self.turns -= 1
        self.DueDate = self.due = self.due + dt.timedelta(days=1)
        self.StartDate = None
        self.Parent.Items.Count += 1

    def MarkComplete(self):
        self.finished += 1
        if self.turns > 1:
            self.split()
        else:
            self.Complete = True

    @property
    def PercentComplete(self):
        return self.percent

    @PercentComplete.setter
    def PercentComplete(self, value):
        if value == 100:
            self.MarkComplete()
        else:
            self.percent = value

    def Save(self):
        moved = [d for d in (self.DueDate, self.StartDate) if d and d.replace(tzinfo=None) != self.due]
        if moved and self.turns > 1:
            self.split()


def finish(task, **changes):
    b = object.__new__(WinBackend)
    b._typed_item = lambda id, prefix, label: task
    b.get_task = lambda id: {"id": id, "due": task.DueDate.date().isoformat(), "completed": task.Complete}
    from ms_outlook_mcp.tools import UpdateTask
    return b.update_task(UpdateTask(id="7", **changes))


@pytest.mark.parametrize("how", [{"completed": True}, {"percent_complete": 100}, {"completed": True, "percent_complete": 100}])
def test_finishing_a_repeating_task_says_which_turn_is_done(how):
    task = Task(3)
    out = finish(task, **how)
    assert task.finished == 1 and out["completed_turn"] == {"due": "2026-12-25"} and out["due"] == "2026-12-26"
    assert "The turn due 2026-12-25 is marked done" in out["note"] and "next one, due 2026-12-26, which is open" in out["note"]


@pytest.mark.parametrize("task", [Task(0), Task(1)])
def test_a_plain_task_or_the_last_turn_is_simply_done(task):
    out = finish(task, completed=True)
    assert out["completed"] is True and "note" not in out and "completed_turn" not in out
    finish(task, completed=True)
    assert task.finished == 1  # already done


def test_changes_made_while_marking_a_turn_done_are_in_both():
    assert finish(Task(3), completed=True, subject="new")["note"].endswith("The other changes in this call are in both turns.")
    note = finish(Task(3), completed=True, due="2026-12-30")["note"]
    assert "both" not in note and note.endswith("The new dates are the finished turn's alone.")


@pytest.mark.parametrize("name", ["Work, Urgent", "a;b", " "])
def test_a_name_that_outlook_would_split_or_refuse(name):
    from ms_outlook_mcp.tools import CreateContact, CreateTask
    b, item = object.__new__(WinBackend), Loose()
    before = dict(vars(item))
    for put in (lambda: b._set_task(item, CreateTask(subject="x", categories=["Red", name])),
                lambda: b._set_contact(item, CreateContact(first_name="x", categories=["Red", name]))):
        with pytest.raises(OutlookError, match="can't be a category"):
            put()
    assert vars(item) == before  # Outlook would keep a half made change until something saves it
    b._set_task(item, CreateTask(subject="x", categories=["work ", "Red", "Work"]))
    assert item.names == ["work", "Red"]


def test_one_category_needs_no_second_question():
    m = NS(Categories="קטגוריה אדומה 2")  # no PropertyAccessor
    assert categories_of(m) == ["קטגוריה אדומה 2"] and categories_of(NS(Categories=None)) == []


def test_a_new_date_for_a_repeating_task_says_that_its_turn_was_split_off():
    out = finish(Task(3), due="2026-12-30")
    assert "a task of its own due 2026-12-30" in out["note"] and "next turn, due 2026-12-26" in out["note"]
    assert "a task of its own due 2026-12-26" in finish(Task(3), due="2026-12-26")["note"]  # to the next turn's day
    assert "a task of its own (outlook_list_tasks" in finish(Task(3), start="2026-12-24")["note"]
    for task, change in ((Task(0), {"due": "2026-12-30"}), (Task(3), {"subject": "x"}), (Task(3), {"due": "2026-12-25"}),
                         (Task(3), {"start": "2026-12-25"}), (Task(1), {"due": "2026-12-30"})):  # nothing to split off
        assert "note" not in finish(task, **change)


def test_a_turn_done_with_a_new_date_is_due_on_that_date():
    out = finish(Task(3), completed=True, due="2026-12-30")  # as Outlook then keeps it: one finished turn, on the new date
    assert out["completed_turn"] == {"due": "2026-12-30"} and "The turn due 2026-12-30 is marked done" in out["note"]


def test_part_done_is_not_done():
    task = Task(3)
    assert "note" not in finish(task, percent_complete=50) and task.percent == 50 and not task.finished


@pytest.mark.parametrize("percent, completed", [(50, True), (100, False)])
def test_completed_and_percent_must_agree(percent, completed):
    from ms_outlook_mcp.tools import call
    with pytest.raises(OutlookError, match="say different things"):
        call("outlook_update_task", {"id": "7", "percent_complete": percent, "completed": completed})


class Row(dict):
    __call__ = dict.get


class Table:
    def __init__(self, *rows):
        self.rows, self.Columns = list(rows), NS(Add=self.add)
        self.added, self.GetRowCount = [], lambda: len(rows)

    def add(self, name):
        assert name != "Categories"  # its text depends on the region
        self.added.append(name)

    Sort = MoveToStart = lambda self, *a: None
    EndOfTable = property(lambda self: not self.rows)

    def GetNextRow(self):
        return self.rows.pop(0)


def test_lists_and_searches_read_the_categories_as_a_list():
    from ms_outlook_mcp.search import Criteria
    b, row = object.__new__(WinBackend), Row({"EntryID": "1", "UnRead": False, KEYWORDS: ("Red", "Blue")})
    for look in (lambda: b.list_messages("Inbox", 5, 0, False), lambda: b.search_messages(Criteria(text="x"), "Inbox", "folder", 5)):
        table = Table(row, Row({"EntryID": "2", "UnRead": False}))
        b._folder = lambda path: NS(GetTable=lambda flt: table, FolderPath="\\\\Ana\\Inbox")
        assert [m["categories"] for m in look()["messages"]] == [["Red", "Blue"], []] and KEYWORDS in table.added


class Loose(Item):
    """An item with every property Outlook has, empty."""
    MessageClass, MeetingStatus, RecurrenceState, Attachments, Recipients = "IPM", 0, 0, [], []

    def __getattr__(self, name):
        if name.startswith("_"):
            raise AttributeError(name)
        return NS(FolderPath="\\\\Ana\\Here") if name == "Parent" else 0 if name in ("Complete", "IsRecurring", "ReminderSet") else None


def test_every_kind_of_item_reads_and_writes_categories_as_a_list():
    b, item = object.__new__(WinBackend), Loose("Red", "Blue")
    b._typed_item = lambda *a: item
    assert b._event_row(item)["categories"] == ["Red", "Blue"] and b.get_task("1")["categories"] == ["Red", "Blue"]
    item.MessageClass, b._item = "IPM.Contact", lambda id: item
    assert b.get_contact("1")["categories"] == ["Red", "Blue"]
    from ms_outlook_mcp.tools import CreateContact, CreateTask, UpdateEvent
    for n, put in enumerate((lambda c: b._apply_fields(item, UpdateEvent(id="1", categories=c)),
                             lambda c: b._set_task(item, CreateTask(subject="x", categories=c)),
                             lambda c: b._set_contact(item, CreateContact(first_name="x", categories=c)))):
        put(["Red", "Blue", f"New {n}"])
        assert item.names == ["Red", "Blue", f"New {n}"]


def test_a_finished_task_opens_again():
    task = Task(0, complete=True)
    finish(task, completed=False, percent_complete=30)
    assert task.Complete is False and task.Status == 1 and task.percent == 30
    finish(task, completed=True)
    finish(task, completed=False)
    assert task.Complete is False and task.Status == 0 and task.percent == 0


def test_categories_are_never_taken_for_none():
    m = Item("Red", "Blue")
    type(m).PropertyAccessor, real = property(lambda self: NS(GetProperty=lambda key: None)), type(m).PropertyAccessor
    try:
        assert categories_of(m) == ["Red", "Blue"]
    finally:
        type(m).PropertyAccessor = real
