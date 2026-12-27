"""What the user has in front of them, without Outlook: today's date and the
working week, the selected and open items, and opening one."""

from __future__ import annotations

import datetime as dt
import plistlib
import subprocess
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import week, week_in_xml
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call

SUNDAY_TO_THURSDAY = {"days": ["mon", "tue", "wed", "thu", "sun"], "start": "08:30", "end": "16:00"}
KEPT = """\ufeff<?xml version="1.0" encoding="utf-8"?>\r
<Root xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns="WorkingHours.xsd">\r
  <WorkHoursVersion1>\r
    <TimeZone><Bias>-120</Bias><Standard><Bias>0</Bias><ChangeDate><Time>02:00:00</Time><Date>00/10/05</Date>
      <DayOfWeek>0</DayOfWeek></ChangeDate></Standard><Name>Israel Standard Time</Name></TimeZone>\r
    <TimeSlot>\r<Start>08:30:00</Start>\r<End>16:00:00</End>\r</TimeSlot>\r
    <WorkDays>Sunday Monday Tuesday Wednesday Thursday</WorkDays>\r
  </WorkHoursVersion1>\r
</Root>"""


@pytest.fixture
def fake():
    f = NS(platform="fake", setup_thread=lambda: None, teardown_thread=lambda: None, status=lambda: {"platform": "fake"},
           time_zone=lambda: "Asia/Jerusalem", working_week=lambda: SUNDAY_TO_THURSDAY)
    f.get_free_busy = lambda who, *a: {"people": [{"who": w, "busy": []} for w in who]}
    be.use(f, Worker(budget=2, queue_wait=2))
    yield f
    be.worker().stop()


# -- today and the working week ------------------------------------------------------

def test_the_status_says_what_day_it_is(fake):
    out = call("outlook_get_status", {})
    now = dt.datetime.fromisoformat(out["now"])
    assert abs(now - dt.datetime.now(dt.timezone.utc)) < dt.timedelta(minutes=2)
    assert out["weekday"] == now.strftime("%A") and out["time_zone"] == "Asia/Jerusalem"
    assert out["platform"] == "fake" and out["working_week"] == SUNDAY_TO_THURSDAY


def test_the_status_comes_without_what_cant_be_read(fake):
    fake.working_week = lambda: None
    fake.time_zone = lambda: 1 / 0
    assert set(call("outlook_get_status", {})) == {"platform", "now", "weekday"}


def test_a_week():
    assert week({"sun", "mon"}, 510, 960) == {"days": ["mon", "sun"], "start": "08:30", "end": "16:00"}
    assert week({"mon"}, 0, 1440) == week({"mon"}, 0, 0) == {"days": ["mon"], "start": "00:00", "end": "23:59"}
    assert week({"mon"}, 840, 0) == {"days": ["mon"], "start": "14:00", "end": "23:59"}
    assert week({"mon"}, 1320, 360) == {"days": ["mon"], "start": "22:00", "end": "06:00"}  # a night shift
    # no days, nonsense
    assert week(set(), 540, 1020) is week({"mon"}, 540, 1500) is week({"mon"}, -1, 60) is week({"mon"}, 1440, 60) is None


def test_the_week_a_mailbox_keeps():
    assert week_in_xml(KEPT.lstrip("\ufeff")) == SUNDAY_TO_THURSDAY
    two = KEPT.replace("</TimeSlot>", "</TimeSlot><TimeSlot><Start>17:00:00</Start><End>19:15:00</End></TimeSlot>")
    assert week_in_xml(two.lstrip("\ufeff")) == {**SUNDAY_TO_THURSDAY, "end": "19:15"}
    late = KEPT.replace("16:00:00", "00:00:00").lstrip("\ufeff")
    assert week_in_xml(late)["end"] == "23:59"
    assert week_in_xml(two.replace("19:15:00", "00:00:00").lstrip("\ufeff"))["end"] == "23:59"
    assert week_in_xml("<Root/>") is None


def test_working_hours_set_in_another_time_zone():
    kept = KEPT.lstrip("\ufeff")  # two hours east: Outlook counts minutes behind UTC
    assert week_in_xml(kept, -120) == SUNDAY_TO_THURSDAY
    assert week_in_xml(kept, 480) == {**SUNDAY_TO_THURSDAY, "time_zone": "Israel Standard Time"}
    unnamed = kept.replace("<Name>Israel Standard Time</Name>", "<Name />")
    assert week_in_xml(unnamed, 480)["time_zone"] == "UTC+02:00"
    assert week_in_xml(unnamed.replace("-120", "210"), 480)["time_zone"] == "UTC-03:30"
    assert week_in_xml("<R><TimeSlot><Start>09:00:00</Start><End>17:00:00</End></TimeSlot><WorkDays>Monday</WorkDays></R>", 480) == {
        "days": ["mon"], "start": "09:00", "end": "17:00"}


def windows_week(monkeypatch, kept, registry, bias=-120):
    """A Windows backend whose mailbox keeps `kept`, on a computer with `registry`."""
    class Key:
        __enter__ = __exit__ = lambda *a: None

    def open_key(root, path):
        if registry is None:
            raise FileNotFoundError(path)
        return Key()

    def value(key, name):
        if name not in registry:
            raise FileNotFoundError(name)
        return registry[name], 4
    monkeypatch.setitem(sys.modules, "winreg", NS(HKEY_CURRENT_USER=0, OpenKey=open_key, QueryValueEx=value))

    def prop(name):
        assert name.endswith("0x7C080102")
        if kept is None:
            raise OSError("cannot be found")
        return memoryview(kept.encode())
    b = object.__new__(WinBackend)
    b.app = lambda: NS(TimeZones=NS(CurrentTimeZone=NS(Bias=bias)))
    b.session = lambda: NS(GetDefaultFolder=lambda n: NS(GetStorage=lambda name, how: NS(PropertyAccessor=NS(GetProperty=prop))))
    return b.working_week()


def test_the_working_week_on_windows(monkeypatch):
    registry = {"WorkDay": 124, "CalDefStart": 480, "CalDefEnd": 1020}
    assert windows_week(monkeypatch, KEPT, registry) == SUNDAY_TO_THURSDAY
    assert windows_week(monkeypatch, KEPT, registry, bias=0)["time_zone"] == "Israel Standard Time"
    on_the_computer = {"days": ["mon", "tue", "wed", "thu", "fri"], "start": "08:00", "end": "17:00"}
    assert windows_week(monkeypatch, None, registry) == on_the_computer
    assert windows_week(monkeypatch, "not xml", registry) == on_the_computer
    # a night shift was read well: the computer's copy, which may differ, isn't asked
    night = KEPT.replace("08:30:00", "22:00:00").replace("16:00:00", "06:00:00")
    assert windows_week(monkeypatch, night, registry) == {**SUNDAY_TO_THURSDAY, "start": "22:00", "end": "06:00"}
    assert windows_week(monkeypatch, None, {**registry, "WorkDay": 128 | 2})["days"] == ["sat", "sun"]
    assert windows_week(monkeypatch, None, None) is None and windows_week(monkeypatch, None, {"WorkDay": 124}) is None


def test_the_working_week_on_the_mac(monkeypatch):
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b, kept = object.__new__(MacBackend), {"OLWorkWeek": 62, "OLStartOfWorkDay": 32400, "OLEndOfWorkDay": 61200}

    def run(args, **kw):
        assert args[1:] == ["export", "com.microsoft.Outlook", "-"] and kw["timeout"] <= 5
        if kept is None:
            raise subprocess.CalledProcessError(1, args)
        return NS(stdout=plistlib.dumps(kept))
    monkeypatch.setattr(subprocess, "run", run)
    assert b.working_week() == {"days": ["mon", "tue", "wed", "thu", "fri"], "start": "09:00", "end": "17:00"}
    kept["OLWorkWeek"] = 31  # Sunday to Thursday
    assert b.working_week()["days"] == ["mon", "tue", "wed", "thu", "sun"]
    kept["OLWorkWeek"] = 64
    assert b.working_week()["days"] == ["sat"]
    del kept["OLEndOfWorkDay"]
    assert b.working_week() is None
    kept = None  # macOS doesn't let this program read it
    assert b.working_week() is None
    monkeypatch.setattr("os.readlink", lambda path: "/var/db/timezone/zoneinfo/Asia/Jerusalem")
    assert b.time_zone() == "Asia/Jerusalem"


SUN = dt.date(2027, 1, 3)


def find(**more):
    return call("outlook_find_time", {"people": ["a"], "start": SUN.isoformat(), "end": (SUN + dt.timedelta(days=6)).isoformat(),
                                      "limit": 50, **more})


def test_times_are_looked_for_in_the_users_own_week(fake):
    out = find()
    days = {dt.datetime.fromisoformat(s["start"]).strftime("%a").lower() for s in out["suggestions"]}
    assert days == set(SUNDAY_TO_THURSDAY["days"])
    assert out["looked_in"] == {"days": SUNDAY_TO_THURSDAY["days"], "hours": "08:30-16:00"} and "note" not in out
    assert min(s["start"][11:] for s in out["suggestions"]) == "08:30" and max(s["end"][11:] for s in out["suggestions"]) == "16:00"


def test_what_is_given_goes_before_what_outlook_has(fake):
    assert find(days=["fri"], day_end="12:00")["looked_in"] == {"days": ["fri"], "hours": "08:30-12:00"}
    fake.working_week = lambda: pytest.fail("asked")
    assert find(days=["fri", "mon"], day_start="10:00", day_end="12:00")["looked_in"] == {"days": ["mon", "fri"], "hours": "10:00-12:00"}


def test_a_guess_is_called_one(fake):
    for unread in (lambda: None, lambda: 1 / 0):
        fake.working_week = unread
        out = find()
        assert out["looked_in"] == {"days": ["mon", "tue", "wed", "thu", "fri"], "hours": "09:00-17:00"}
        assert "are a guess" in out["note"]
    assert "are a guess" in find(days=["mon"])["note"]
    assert "note" not in find(days=["mon"], day_start="09:00", day_end="10:00")
    fake.get_free_busy = lambda who, *a: {"people": [{"who": "a", "busy": []}, {"who": "b", "error": "lost"}]}
    note = find(people=["a", "b"])["note"]
    assert "Not checked for b" in note and "are a guess" in note
    # no times at all: nothing to say of who may be busy at them
    note = find(people=["a", "b"], days=[])["note"]
    assert "No time fits" in note and "Not checked" not in note


def test_hours_of_another_time_zone_are_told(fake):
    fake.working_week = lambda: {**SUNDAY_TO_THURSDAY, "time_zone": "Pacific Standard Time"}
    assert "another time zone (Pacific Standard Time)" in find()["note"]
    assert "another time zone" in find(day_start="09:00")["note"]
    assert "note" not in find(day_start="09:00", day_end="15:00")


def test_a_meeting_longer_than_the_day_is_told_the_day(fake):
    with pytest.raises(OutlookError, match=r"longer than the working day \(08:30-16:00\)"):
        find(duration_minutes=480)


def test_hours_that_dont_fit_outlooks_are_told_with_both(fake):
    with pytest.raises(OutlookError, match=r"`day_start` \(18:00\) must be before `day_end` \(16:00, as set in Outlook\)"):
        find(day_start="18:00")
    with pytest.raises(OutlookError, match=r"`day_start` \(08:30, as set in Outlook\) must be before `day_end` \(07:00\)"):
        find(day_end="07:00")
    fake.working_week = lambda: None
    with pytest.raises(OutlookError, match=r"`day_start` \(18:00\) must be before `day_end` \(17:00, the usual\)"):
        find(day_start="18:00")


def test_a_day_until_midnight_has_its_last_half_hour(fake):
    fake.working_week = lambda: {**SUNDAY_TO_THURSDAY, "start": "22:00", "end": "23:59"}
    out = find(max_per_day=20)
    assert max(s["start"][11:] for s in out["suggestions"]) == "23:30" and out["suggestions"][-1]["end"].endswith("T00:00")
    assert out["looked_in"]["hours"] == "22:00-23:59"
    assert len(find(duration_minutes=120)["suggestions"]) == 5
    assert len(find(day_start="00:00", duration_minutes=600)["suggestions"]) >= 5
    with pytest.raises(OutlookError, match="longer than the working day"):
        find(duration_minutes=125)
    # not a minute more than an hour that is given
    ends = {s["end"][11:] for s in find(day_end="23:58", step_minutes=5, duration_minutes=5, max_per_day=20)["suggestions"]}
    assert max(ends) == "23:55" and "00:00" not in ends


def test_a_night_shift_keeps_its_days_and_is_told(fake):
    fake.working_week = lambda: {**SUNDAY_TO_THURSDAY, "start": "22:00", "end": "06:00", "time_zone": "Pacific Standard Time"}
    out = find()
    assert out["looked_in"] == {"days": SUNDAY_TO_THURSDAY["days"], "hours": "09:00-17:00"}
    assert "(22:00-06:00) go past midnight" in out["note"] and "time zone" not in out["note"] and "could not be read" not in out["note"]
    assert "past midnight" in find(day_start="10:00")["note"]
    assert "note" not in find(day_start="22:00", day_end="23:00")
    with pytest.raises(OutlookError, match=r"must be before `day_end` \(17:00, the usual\)"):
        find(day_start="18:00")


# -- what is selected and open, Windows ------------------------------------------------

class Item(NS):
    def __init__(self, kind, id="E1", **kw):
        super().__init__(Class=kind, EntryID=id, Saved=True, MessageClass="IPM.X", **kw)


MAIL = dict(Subject="Plan", Sent=True, SenderName="Ben", ReceivedTime=dt.datetime(2026, 12, 25, 9), UnRead=True)
PLAN = {"kind": "message", "id": "E1", "subject": "Plan", "from": "Ben", "received": "2026-12-25T09:00:00", "unread": True}


class Items(list):
    Count = property(len)

    def Item(self, i):
        return self[i - 1]


def outlook(window=None, items=(), reply=None, explorer=True):
    b = object.__new__(WinBackend)
    main = NS(CurrentFolder=NS(FolderPath="\\\\me\\Inbox"), Selection=Items(items), ActiveInlineResponse=reply) if explorer else None
    b.app = lambda: NS(ActiveWindow=lambda: window, ActiveExplorer=lambda: main)
    return b


def test_the_selected_messages():
    out = outlook(window=NS(Class=34), items=[Item(43, **MAIL)] * 3).selection(2)
    assert out == {"folder": "me/Inbox", "selected_count": 3, "selected": [PLAN, PLAN]}


def test_the_open_item_and_the_reply_being_written():
    draft = Item(43, id="", Subject="Re: Plan", Sent=False)
    out = outlook(NS(Class=35, CurrentItem=Item(43, **MAIL)), reply=draft).selection(5)
    assert out["open"] == PLAN and out["selected"] == [] and out["selected_count"] == 0
    assert out["writing"]["id"] is None and out["writing"]["draft"] is True and "no id" in out["writing"]["note"]


def test_changes_not_saved_are_told():
    item = Item(43, Subject="Plan", Sent=False)
    item.Saved = False
    assert "not saved" in outlook(NS(Class=35, CurrentItem=item)).selection(5)["open"]["note"]


def test_a_mail_opened_from_a_file_is_not_called_unsaved():
    out = outlook(NS(Class=35, CurrentItem=Item(43, id="", **MAIL))).selection(5)["open"]
    assert out["id"] is None and out["from"] == "Ben" and "in no folder" in out["note"] and "Not saved" not in out["note"]
    # a post says nothing of having been sent, a new one too
    out = outlook(NS(Class=35, CurrentItem=Item(45, id="", Subject="Plan", UnRead=False))).selection(5)["open"]
    assert "Not saved" in out["note"]


def test_an_occurrence_being_changed_has_no_id(monkeypatch):
    monkeypatch.setattr("ms_outlook_mcp.backend.win.categories_of", lambda a: [])
    # it already has its new time, which the series doesn't know
    event = Item(26, Subject="Sync", Start=dt.datetime(2027, 1, 4, 15), End=dt.datetime(2027, 1, 4, 16), AllDayEvent=False, Location="",
                 MeetingStatus=0, BusyStatus=2, IsRecurring=True, RecurrenceState=2)
    monkeypatch.setattr(WinBackend, "_event_id", classmethod(lambda cls, a: "E1@2027-01-04T15:00"))
    assert outlook(items=[event]).selection(5)["selected"][0]["id"] == "E1@2027-01-04T15:00"
    event.Saved = False
    out = outlook(items=[event]).selection(5)["selected"][0]
    assert out["id"] is None and out["series_id"] == "E1" and "once they are saved" in out["note"]
    monkeypatch.setattr(WinBackend, "_event_id", classmethod(lambda cls, a: "E1"))
    out = outlook(items=[event]).selection(5)["selected"][0]
    assert out["id"] == "E1" and "not saved yet" in out["note"] and "occurrence" not in out["note"]


class Gone:
    """An item that was deleted or moved meanwhile."""
    def __getattr__(self, name):
        raise RuntimeError("The item has been moved or deleted.")


def test_one_item_that_cant_be_read_doesnt_lose_the_rest():
    out = outlook(NS(Class=35, CurrentItem=Gone()), items=[Item(43, **MAIL), Gone()], reply=Gone()).selection(5)
    assert out["selected"][0] == PLAN and out["selected_count"] == 2
    for lost in (out["selected"][1], out["open"], out["writing"]):
        assert list(lost) == ["error"] and "moved or deleted" in lost["error"]


def test_a_folder_that_cant_be_named_doesnt_lose_the_selection():
    b = outlook()
    b.app = lambda: NS(ActiveWindow=lambda: None, ActiveExplorer=lambda: NS(CurrentFolder=None, Selection=Items([Item(43, **MAIL)]),
                                                                           ActiveInlineResponse=None))
    assert b.selection(5) == {"selected_count": 1, "selected": [PLAN]}


def test_no_window_and_a_view_with_no_list():
    assert outlook(explorer=False).selection(5) == {"note": "No window of Outlook is open."}
    b = outlook()

    class Today:
        CurrentFolder, ActiveInlineResponse = NS(FolderPath="\\\\me"), None
        Selection = property(lambda self: 1 / 0)
    b.app = lambda: NS(ActiveWindow=lambda: None, ActiveExplorer=Today)
    assert b.selection(5) == {"folder": "me", "selected_count": 0, "selected": []}


def test_every_kind_says_what_it_is(monkeypatch):
    monkeypatch.setattr("ms_outlook_mcp.backend.win.categories_of", lambda a: [])
    monkeypatch.setattr(WinBackend, "_event_id", classmethod(lambda cls, a: "E1@2027-01-04T10:00"))
    # an occurrence of a series opened by itself has a message class of its own
    event = Item(26, Subject="Sync", Start=dt.datetime(2027, 1, 4, 10), End=dt.datetime(2027, 1, 4, 11), AllDayEvent=False, Location="",
                 MeetingStatus=0, BusyStatus=2, IsRecurring=True, RecurrenceState=2)
    task = Item(48, Subject="Do", DueDate=None, StartDate=None, Status=0, Complete=False, Importance=1)
    # one added from the address book has Exchange's own address, and the usual one beside it
    contact = Item(40, FullName="Ben Cohen", CompanyName="", Email1Address="/o=ExchangeLabs/cn=abc-ben", Email1DisplayName="Ben (ben@example.com)")
    shown = outlook(items=[event, task, contact, Item(69, DLName="Team"), Item(44, Subject="Note"), Item(53, **MAIL),
                           Item(46, Subject="Undeliverable", UnRead=True), Item(45, Subject="Post", SenderName="Ben", UnRead=False),
                           Item(104, **MAIL), Item(181, **MAIL), Item(49, **MAIL)]).selection(11)["selected"]
    assert [s["kind"] for s in shown] == ["event", "task", "contact", "contact", "other"] + ["message"] * 6
    assert shown[4] == {"kind": "other", "type": "IPM.X", "id": "E1", "subject": "Note"} and shown[7]["from"] == "Ben"
    assert shown[0]["id"] == "E1@2027-01-04T10:00" and shown[0]["series_id"] == "E1"
    assert shown[2] == {"kind": "contact", "id": "E1", "name": "Ben Cohen", "email": "ben@example.com"}
    assert shown[3]["group"] is True and shown[6]["from"] is None


def test_opening_an_item_on_windows():
    done = []
    item = NS(Subject="Plan", MessageClass="IPM.X", Display=lambda: done.append("shown"), GetInspector=NS(Activate=lambda: done.append("in front")))
    b = object.__new__(WinBackend)
    b._item = lambda id: done.append(id) or item
    b._appointment = lambda id: done.append("event " + id) or item
    for kind, classes in {"message": (43, 45, 46, 53), "event": (26,), "contact": (40, 69), "task": (48,)}.items():
        for item.Class in classes:
            done.clear()
            assert b.open_item("E1", kind) == {"opened": True, "subject": "Plan"} and done == ["E1", "shown", "in front"]
    done.clear()
    item.Class = 26
    b.open_item("E1@2027-01-04T10:00", "event")
    assert done == ["event E1@2027-01-04T10:00", "shown", "in front"]
    # an invitation opens as itself, or as the event it is about
    done.clear()
    item.Class = 53
    b.open_item("E1", "event")
    assert done == ["E1", "event E1", "shown", "in front"]
    for item.Class, kind, says in ((26, "message", r'not a message \(IPM.X\). Give `kind` "event"'), (43, "task", '"message"'),
                                   (44, "message", r"not a message \(IPM.X\)\.$"), (48, "contact", '"task"')):
        done.clear()
        with pytest.raises(OutlookError, match=says):
            b.open_item("E1", kind)
        assert done == ["E1"]


# -- the same on the Mac -----------------------------------------------------------------

def mac(windows, selection=None, current=(), selected=(), folder=None):
    """A Mac backend; items are references with properties."""
    appscript = pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    k = appscript.k

    class Prop:
        def __init__(self, value):
            self.value = value

        def get(self):
            return self.value

    class Ref(appscript.reference.Reference):
        def __init__(self, cls, id, **props):
            self.__dict__.update(class_=Prop(cls), id=Prop(id), master=NS(id=Prop(1)), properties=Prop({getattr(k, n): v for n, v in props.items()}))
    b = object.__new__(MacBackend)
    b._folder_path = lambda f: "me/Inbox"

    def ref(x):
        return Ref(getattr(k, x[0]), x[1], **x[2]) if isinstance(x, tuple) else x
    kinds = [NS(class_=Prop(getattr(k, c)), name=Prop(n), visible=Prop(v)) for c, n, v in windows]
    b.app = lambda: NS(windows=Prop(kinds), selection=Prop(ref(selection)), current_messages=Prop([ref(x) for x in current]),
                       selected_objects=Prop([ref(x) for x in selected]), selected_folder=Prop(ref(folder or ("mail_folder", 1, {}))))
    return b


def message(id=7, kind="incoming_message", **more):
    pytest.importorskip("appscript")
    from appscript import k
    return kind, id, {"subject": "Plan", "sender": {k.name: "Ben", k.address: "ben@example.com"},
                      "time_received": dt.datetime(2026, 12, 25, 9), "is_read": False, **more}


MAIN = ("main_window", "Inbox", True)
MAC_PLAN = {**PLAN, "id": "7"}


def test_the_selected_messages_on_the_mac():
    out = mac([MAIN, ("window", "0 Reminders", False)], selected=[message(), message(8), message(9)]).selection(1)
    assert out == {"folder": "me/Inbox", "selected_count": 3, "selected": [MAC_PLAN]}


def test_a_window_in_front_of_the_main_one_on_the_mac():
    window = ("window", "Plan", True)
    assert mac([window, MAIN], selection=message()).selection(5)["open"] == MAC_PLAN
    # in a draft, the selection is the text marked in it
    draft = message(kind="outgoing_message", was_sent=False)
    out = mac([("draft_window", "Plan", True)], selection="some words", current=[draft]).selection(5)
    assert out == {"open": {"kind": "message", "id": "7", "subject": "Plan", "draft": True}}
    # an event's window, or the reminders: Outlook gives only its title
    out = mac([("window", "Sync • Appointment", True), MAIN], selected=[message()]).selection(5)
    assert "open" not in out and out["window"]["title"] == "Sync • Appointment" and out["selected"] == [MAC_PLAN]
    assert "look for that item by its name" in out["window"]["note"]


def test_one_item_that_cant_be_read_doesnt_lose_the_rest_on_the_mac():
    lost = message(8)
    b = mac([("window", "Plan", True), MAIN], selection=lost, selected=[message(), lost])
    read = b._shown
    b._shown = lambda item: read(item) if item.id.get() == 7 else 1 / 0
    b._folder_path = lambda f: 1 / 0
    out = b.selection(5)
    assert "folder" not in out and out["selected_count"] == 2 and out["selected"][0] == MAC_PLAN
    assert list(out["selected"][1]) == list(out["open"]) == ["error"]

    class CommandError(Exception):
        errornumber = -1712

    def hang(item):
        raise CommandError()
    b._shown = hang  # Outlook does not answer: each of the rest would wait as long
    with pytest.raises(CommandError):
        b.selection(5)


def test_a_series_on_the_mac_says_it_is_one():
    pytest.importorskip("appscript")
    times = {"subject": "Sync", "start_time": dt.datetime(2024, 3, 5, 9), "end_time": dt.datetime(2024, 3, 5, 10)}
    series, moved = mac([MAIN], selected=[("calendar_event", 1, {**times, "is_recurring": True, "is_occurrence": False}),
                                          ("calendar_event", 2, {**times, "is_recurring": False, "is_occurrence": True})]).selection(5)["selected"]
    assert series["recurring"] is True and "first time" in series["note"] and "series_id" not in series
    assert moved["series_id"] == "1" and moved["changed_occurrence"] is True and "note" not in moved


def test_a_hidden_outlook_on_the_mac():
    out = mac([("main_window", "Inbox", False)], selected=[message()]).selection(5)
    assert list(out) == ["note"] and "hidden" in out["note"]


def test_every_kind_on_the_mac():
    from datetime import datetime
    pytest.importorskip("appscript")
    from appscript import k
    shown = mac([MAIN], selected=[
        ("calendar_event", 1, {"subject": "Sync", "start_time": datetime(2027, 1, 4, 10), "end_time": datetime(2027, 1, 4, 11)}),
        ("contact", 2, {"display_name": "Ben", "email_addresses": [{k.address: "ben@example.com"}]}),
        ("task", 3, {"name": "Do"}), ("note", 4, {"name": "Milk"}),
        message(5, "outgoing_message", was_sent=True), message(6, "meeting_message")]).selection(9)["selected"]
    assert [(s["kind"], s["id"]) for s in shown] == [("event", "1"), ("contact", "2"), ("task", "3"), ("other", "4"), ("message", "5"), ("message", "6")]
    assert shown[3]["type"] == "note"
    assert shown[0]["start"] == "2027-01-04T10:00:00" and shown[1]["email"] == "ben@example.com" and shown[3]["subject"] == "Milk"
    assert "draft" not in shown[4]


def test_opening_an_item_on_the_mac():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b, done = object.__new__(MacBackend), []
    b.app = lambda: NS(open=lambda item: done.append(item.id), activate=lambda: done.append("in front"))
    name = NS(get=lambda: "Plan")
    b._message = lambda id: NS(id="m" + id, subject=name)
    class Id(str):
        get = str.__str__
    b._event = lambda id, reading=False: NS(id=Id("e" + id), subject=name)
    b._contact = lambda id: NS(id="c" + id, display_name=name)
    b._task = lambda id: NS(id="t" + id, name=name)
    for kind, id in (("message", "m7"), ("event", "e7"), ("contact", "c7"), ("task", "t7")):
        done.clear()
        assert b.open_item("7", kind) == {"opened": True, "subject": "Plan"} and done == [id, "in front"]
    done.clear()

    def occurrence(id):
        if id != "7@2026-12-28T09:00":
            raise OutlookError("no occurrence")
        return b._event("7"), ("start", "end")
    b._to_read = occurrence
    with pytest.raises(OutlookError, match="no occurrence"):
        b.open_item("7@2026-12-29T09:00", "event")
    assert done == []
    out = b.open_item("7@2026-12-28T09:00", "event")
    assert out["opened"] is True and "whole series" in out["note"] and done == ["e7", "in front"]
    from appscript import k
    name.get = lambda: k.missing_value
    assert b.open_item("7", "message") == {"opened": True, "subject": None}


def test_the_tools_pass_their_arguments(fake):
    fake.selection = lambda limit: {"limit": limit}
    fake.open_item = lambda id, kind: {"opened": id, "kind": kind}
    assert call("outlook_get_selection", {}) == {"limit": 25}
    assert call("outlook_open_item", {"id": "7"}) == {"opened": "7", "kind": "message"}
    assert call("outlook_open_item", {"id": "7", "kind": "event"}) == {"opened": "7", "kind": "event"}
    assert call("outlook_open_item", {"id": "7@2026-12-28T09:00"}) == {"opened": "7@2026-12-28T09:00", "kind": "event"}
