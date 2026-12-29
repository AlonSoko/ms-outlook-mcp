"""Classic Outlook on Windows, through COM.

Attaches to the Outlook the user has open and never starts one: an Outlook
started by a program runs hidden and can sit on a sign-in or profile prompt
that no one sees (Phase 0, docs/PROBES.md).
"""

from __future__ import annotations

import contextlib
import datetime as dt
import itertools
import re
import threading
import time
from dataclasses import dataclass
from typing import Any, Iterator

from ..errors import OutlookError, reason, unexpected
from . import DAYS_ONLY, DEFAULT_FOLDERS, default_name, descend, name_from_path, name_in_path, other_inbox, same_name, split_path, written

OL_FOLDER_INBOX = 6
OL_FOLDER_CALENDAR = 9
OL_FOLDER_DELETED = 3
OL_FOLDER_JUNK = 23
OL_NOT_EXCHANGE = 3
# Calendar items, found by their message class: Outlook's own item type is
# not set on an item in Deleted Items, the message class still is.
APPOINTMENTS = '@SQL="http://schemas.microsoft.com/mapi/proptag/0x001A001F" LIKE \'IPM.Appointment%\''
OL_MARK_NO_DATE = 4
OL_MARK_COMPLETE = 5
# Deleted, Outbox, Sent, Inbox, Calendar, Contacts, Journal, Notes, Tasks,
# Drafts, Conflicts, Sync Issues, Local/Server Failures, Junk, RSS, To-Do, Suggested Contacts...
DEFAULT_FOLDER_KINDS = (3, 4, 5, 6, 9, 10, 11, 12, 13, 16, 19, 20, 21, 22, 23, 25, 28, 30)
# Those a data file makes when it is asked for one it doesn't have, with the
# property that holds the folder's id (Junk Email's is the fifth of a list; RSS
# Feeds' is not looked for, since Outlook itself guards that folder).
MADE_WHEN_ASKED = {9: "36D00102", 10: "36D10102", 11: "36D20102", 12: "36D30102", 13: "36D40102", 16: "36D70102", 23: "36D81102", 25: None}
OL_FOLDER_CONTACTS = 10
NEAR = 10  # entries of the address book read before and after those that fit, whose order is not quite ours
GAL_SCAN_LIMIT = 3000  # read an address book this size whole; larger: search by name start
GAL_SCAN_SECONDS = 20  # the longest a whole large address book is read for one search
OL_FOLDER_TASKS = 13
# What an item is, by its Class: mail, posts, reports, requests to do a task,
# invitations and the answers to them are all read as messages.
KINDS = {26: "event", 48: "task", 40: "contact", 69: "contact",
         **dict.fromkeys((43, 45, 46, *range(49, 58), 104, 181), "message")}
PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x"
PR_DISPLAY_TYPE_EX = PROPTAG + "39050003"
PR_ROAMING_XMLSTREAM = "http://schemas.microsoft.com/mapi/proptag/0x7C080102"
PR_ROAMING_BINARYSTREAM = "http://schemas.microsoft.com/mapi/proptag/0x7C090102"
PSETID_ADDRESS = "http://schemas.microsoft.com/mapi/id/{00062004-0000-0000-C000-000000000046}/"
# An item's id in a table of an Exchange mailbox is a short one, which Microsoft
# promises only until Outlook closes. This column has the one the item itself
# gives; a data file has none.
PR_LONG_ID = "http://schemas.microsoft.com/mapi/proptag/0x66700102"
PR_SEARCH_KEY = PROPTAG + "300B0102"  # a message keeps it wherever it goes, unlike its id; its copies have it too
DASL_EMAIL1_SHOWN = PSETID_ADDRESS + "8080001F"
# What a rule can look for and do, by Outlook's numbers (olConditionType, olRuleActionType).
RULE_CONDITIONS = dict(enumerate((
    "unknown", "senders", "subject_contains", "account", "only to me", "my name in To", "importance", "sensitivity", "flagged for action",
    "my name in Cc", "my name in To or Cc", "my name not in To", "sent_to", "body_contains", "words in the subject or body",
    "words in the header", "words in a recipient's address", "words in the sender's address", "category", "automatic reply", "has_attachment",
    "size", "date received", "form", "form's fields", "sender in an address book", "meeting invitation or update", "on this computer only",
    "on another computer", "any category", "from an RSS feed", "from any RSS feed")))
RULE_ACTIONS = dict(enumerate((
    "unknown", "move_to", "categories", "delete", "delete permanently", "copy_to", "forward_to", "forward as an attachment", "redirect_to",
    "reply from the server", "reply with a template", "flag for action", "flag with a color", "clear the flag", "importance", "sensitivity",
    "print", "play a sound", "start an application", "mark as read", "run a script", "stop", "custom action", "new item alert",
    "desktop alert", "notify when read", "notify when delivered", "add to Cc", "defer delivery", "mark as a task", "clear categories")))
IMPORTANCE = {0: "low", 1: "normal", 2: "high"}
TASK_STATUS = {0: "not_started", 1: "in_progress", 2: "completed", 3: "waiting", 4: "deferred"}
RESPONSES = {0: "none", 1: "organizer", 2: "tentative", 3: "accepted", 4: "declined", 5: "not_responded"}
SHOW_AS = {0: "free", 1: "tentative", 2: "busy", 3: "out_of_office", 4: "working_elsewhere"}
WEEK = ("mon", "tue", "wed", "thu", "fri", "sat", "sun")
DAY_MASK = {"sun": 1, "mon": 2, "tue": 4, "wed": 8, "thu": 16, "fri": 32, "sat": 64}
WHICH = ("first", "second", "third", "fourth", "last")  # a pattern's Instance, from 1
# PidLidFInvited: set once a meeting's invitations have gone out.
PROP_FINVITED = "http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8229000B"
# Ours, on a meeting: who was taken off it since it was last sent, so that
# send_meeting can tell them. It stays on the organizer's copy.
PROP_REMOVED = "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/ms-outlook-mcp-removed"
# Who was added since then, after the time of that sending: never invited, so
# taking them off again tells them nothing.
PROP_ADDED = PROP_REMOVED.replace("-removed", "-added")
# "yes" on a series whose days, end or time changed since it was last sent, a new
# end alone too (see _renew_changed).
PROP_NEW_PATTERN = PROP_REMOVED.replace("-removed", "-new-pattern")
MEMBER_NOT_FOUND = -2147352573  # what Outlook then says of a Save or Send that is done
NOT_THERE = -2147467259  # Outlook's own code, within the error, when a series has no occurrence at that time
# PidLidOwnerCriticalChange: when the organizer last sent the meeting.
PROP_LAST_SENT = "http://schemas.microsoft.com/mapi/id/{6ED8DA90-450B-101B-98DA-00AA003F1305}/001A0040"
ITEM_TYPES = {0: "mail", 1: "calendar", 2: "contacts", 3: "tasks", 4: "journal", 5: "notes", 6: "mail"}
STORE_KINDS = {0: "mailbox", 1: "shared mailbox", 2: "public folders", 3: "local file", 4: "additional mailbox"}
CONNECTION_MODES = {700: "cached", 800: "online", 600: "no Exchange", 500: "offline"}
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_STORE_ENTRYID = "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102"
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
PR_ROOM_SEATS = PROPTAG + "08070003"  # PidTagAddressBookRoomCapacity, where the administrator set it
PR_OFFICE = PROPTAG + "3A19001F"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
# Outlook keeps each changed occurrence of a series as a hidden attachment of
# the series; these flags mark it.
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
PR_ATTACHMENT_FLAGS = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
ATTACH_KINDS = {1: "file", 4: "link", 5: "outlook item", 6: "ole object", 7: "cloud file"}
PR_ATTR_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x10F4000B"
PR_SUBFOLDERS = "http://schemas.microsoft.com/mapi/proptag/0x360A000B"
# An item's categories as a list. The text Outlook gives as `Categories` is
# joined with the region's list separator: "," in some, ";" in others.
KEYWORDS = "urn:schemas-microsoft-com:office:office#Keywords"
HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
PR_LAST_VERB = PROPTAG + "10810003"  # what was done last with a message: 102 reply, 103 reply to all, 104 forward
FLAGS = {1: "complete", 2: "follow_up"}  # FlagStatus
# The columns a list of messages is read from.
LISTED = {"id": "EntryID", "subject": "Subject", "kind": "MessageClass", "from": "SenderName", "smtp": PR_SENDER_SMTP_ADDRESS,
          "address": "SenderEmailAddress", "to": "To", "received": "ReceivedTime", "unread": "UnRead", "categories": KEYWORDS,
          "importance": "Importance", "attached": HAS_ATTACHMENT, "verb": PR_LAST_VERB, "flag": "FlagStatus", "due": "TaskDueDate",
          "text": PROPTAG + "3FD9001F"}
# The columns that tell which threads wait for an answer (unanswered.py).
SEEN = {"id": "EntryID", "when": "ReceivedTime", "class": "MessageClass", "flags": PROPTAG + "0E070003", "thread": PROPTAG + "30130102",
        "message": PROPTAG + "1035001F", "answers": PROPTAG + "1042001F", "refs": PROPTAG + "1039001F", "from": "SenderName",
        "smtp": PR_SENDER_SMTP_ADDRESS, "address": "SenderEmailAddress", "for": PROPTAG + "0042001F", "for_smtp": PROPTAG + "5D02001F",
        "for_address": PROPTAG + "0065001F", "to": "To", "cc": "CC", "to_me": PROPTAG + "0057000B", "cc_me": PROPTAG + "0058000B",
        "tracked": PROPTAG + "3016000B", "prefix": PROPTAG + "003D001F",
        "list": PROPTAG + "1045001F", "topic": PROPTAG + "0070001F", "verb": PR_LAST_VERB, "verb_time": PROPTAG + "10820040"}
UNSENT = 8  # in PR_MESSAGE_FLAGS
PART_OF_ADDRESS = {"note": "Outlook for Windows lists the recipients of a message by name, so only mail that shows the address itself was found: "
                           "give a whole address or a name to find the rest."}
NOT_RUNNING = ("Classic Outlook is not running. Open \"Outlook (classic)\" and try again. "
               "This server never starts Outlook itself: a hidden Outlook can wait on a "
               "sign-in no one sees.")
# Windows keeps programs of different levels or users apart: neither the
# running object table nor COM reaches across. COM then waits two minutes and
# leaves a second, hidden Outlook, so it is not even tried.
OTHER_LEVEL = ("Outlook is open, but {} as administrator and {} is not, and Windows keeps the two "
               "apart. {}")
OTHER_USER = ("Outlook is open under another Windows user than this server, and Windows keeps the two "
              "apart. Run both as the same user.")
UNKNOWN = ("Outlook seems to be open, but Windows would not say how it runs, so this server does not try "
           "to connect: that could start a second, hidden Outlook. Run both Outlook and the program that "
           "runs this server normally, not as administrator, as the same user and on the same desktop.")
NO_WINDOW = ("Outlook is running but shows no window here: it is starting, closing, or waiting on a "
             "sign-in or a profile choice, or it is on another desktop than this server. Look at Outlook, "
             "then try again.")
NOT_ANSWERING = ("Outlook is open but not responding. A dialog may be open in it (a sign-in, a password, "
                 "a message box), or it is busy: look at Outlook, then try again.")
OTHER_SESSION = ("Classic Outlook is not running in this Windows session, only in another one (another "
                 "sign-in to this computer, such as remote desktop). Open it in this one.")
OUTLOOK_WINDOW = "rctrl_renwnd32"


def iso(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        if value.year >= 4500:  # Outlook's "none" date
            return None
        return value.replace(tzinfo=None).isoformat(timespec="seconds")
    return str(value)


def com_time(value):
    """A local wall-clock time as pywin32 must be given it.

    pywin32 hands Outlook's local times back labelled UTC, and converts a time
    without a zone from local to UTC on the way in (a 2-hour shift at UTC+2).
    Labelling the local wall-clock time UTC goes through unchanged."""
    if isinstance(value, dt.date) and not isinstance(value, dt.datetime):
        value = dt.datetime.combine(value, dt.time())
    if value.tzinfo is not None:
        value = value.astimezone().replace(tzinfo=None)  # to local wall time
    return value.replace(tzinfo=dt.timezone.utc)


def _day(value) -> dt.date:
    """The date of one of Outlook's times."""
    return dt.date(value.year, value.month, value.day)


def _names(value) -> list[str]:
    """A property that holds a list of texts, as pywin32 gives it."""
    return [str(v) for v in ([value] if isinstance(value, str) else value or ()) if str(v).strip()]


def _cut(value) -> bool:
    """Whether a table may have cut a text: it gives the first 255 signs, an
    emoji being two."""
    return isinstance(value, str) and len(value.encode("utf-16-le", "surrogatepass")) >= 510


def _people(text: str | None) -> list[set[str]]:
    """The people in To or Cc, of each their name and address, in small letters,
    as far as Outlook shows them: "Ben", "'ben@example.com'", "Ben (ben@example.com)"."""
    out = []
    for one in (text or "").casefold().split(";"):
        both = re.fullmatch(r"(.*?)\s*[(<]([^()<>\s]+@[^()<>\s]+)[)>]", one.strip())
        out.append({re.sub(r"^(['\"])(.*)\1$", r"\2", v.strip()) for v in (both.groups() if both else (one,))} - {""})
    return [who for who in out if who]


def categories_of(item) -> list[str]:
    text = str(item.Categories or "").strip()
    if not re.search(r"[^\w\s]", text):  # no separator in it, whatever the region's is
        return [text] if text else []
    try:
        names = _names(item.PropertyAccessor.GetProperty(KEYWORDS))
    except Exception:  # noqa: BLE001 - not on this item
        names = []
    # Outlook refuses a name with either sign, and splits a text at both itself.
    return names or [c.strip() for c in text.replace(";", ",").split(",") if c.strip()]


def set_categories_of(item, names: list[str]) -> None:
    if names:
        item.PropertyAccessor.SetProperty(KEYWORDS, list(names))
    else:
        item.Categories = ""


def plain_names(names: list[str]) -> list[str]:
    """Category names for a contact or a task, which may be new to Outlook."""
    out: dict[str, str] = {}
    for n in names:
        if not n.strip() or re.search("[,;]", n):
            raise OutlookError(f"{n!r} can't be a category: Outlook allows no empty name, and no , or ; in one. "
                               "Give each category by itself in the list.")
        out.setdefault(n.strip().casefold(), n.strip())  # "work", "Work": once
    return list(out.values())


def set_ref(obj, name: str, value) -> None:
    """Set a property that holds an object (a rule action's Folder, say).

    pywin32's late binding sets properties with PROPERTYPUT, which Outlook
    ignores for object properties; they need PROPERTYPUTREF."""
    import pythoncom
    dispid = obj._oleobj_.GetIDsOfNames(name)
    obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUTREF, 0, value._oleobj_)


# How our paths name a store that shares its name with another open one, by
# its StoreID, as (the shared name, ours): Outlook's FolderPath gives both the
# same name. A store may be opened or closed at any time, so `_look`
# (WinBackend._look_at_stores) looks again for a path made more than a second
# after the last look. There is one backend in a process.
_TWINS: dict[str, tuple[str, str]] = {}
_look = None
_looked = float("-inf")
# The name in the folder pane that a store was last seen with, by StoreID.
_SEEN: dict[str, str] = {}
# When a store was asked, by StoreID, whether its own Inbox is called "Inbox",
# and what it said; None: it never did.
_INBOX: dict[str, tuple[float, bool | None]] = {}


def path_of(folder) -> str:
    """Our path for a folder: its FolderPath with "/" ("\\\\Store\\Inbox" -> "Store/Inbox").
    Outlook writes "/", "\\" and "%" in a name as %2F, %5C and %25."""
    global _looked
    names = [name_from_path(n) for n in folder.FolderPath.lstrip("\\").split("\\")]
    store = folder.StoreID if _look is not None or _TWINS else None
    if store is not None and _SEEN.get(store) != names[0].strip():
        _SEEN[store], _looked = names[0].strip(), float("-inf")
    look_at_stores()
    names = [names[0], *(top_name(folder, n, store) for n in names[1:2]), *(name_in_path(n) for n in names[2:])]
    shared, ours = _TWINS.get(store, ("", ""))
    names[0] = ours if shared == name_in_path(names[0]) else name_in_path(names[0])  # not ours: it was renamed since
    return "/".join(names)


def look_at_stores() -> None:
    """Look which stores share a name now, if that was more than a second ago."""
    global _looked
    if _look is not None and time.monotonic() - _looked > 1:
        _looked = time.monotonic()
        try:
            _look()
        except Exception:  # noqa: BLE001 - the names of a moment ago then
            pass


def top_name(folder, name: str, store: str | None = None) -> str:
    """The path name of the folder called `name` at the top of the store that
    `folder` is in. One called "Inbox" is not the store's own when that has
    another name, such as "Posteingang"."""
    if name.strip().casefold() != "inbox":
        return name_in_path(name)
    try:
        own = inbox_is_plain(store or folder.StoreID, lambda: folder.Store)
    except Exception:  # noqa: BLE001 - its store was closed a moment ago
        own = None
    return other_inbox(name) if own is False else name_in_path(name)


def inbox_is_plain(id: str, store) -> bool | None:
    """Whether the Inbox of a store is called "Inbox"; None if it won't say.
    `store()` gives the store, which is asked once a minute, not for each of
    many paths."""
    when, own = _INBOX.get(id, (float("-inf"), None))
    if time.monotonic() - when > 60:
        try:
            called = store().GetDefaultFolder(OL_FOLDER_INBOX).Name
            own = not isinstance(called, str) or called.strip().casefold() in ("", "inbox")
        except Exception:  # noqa: BLE001 - a store without one, or out of reach
            pass
        _INBOX[id] = time.monotonic(), own
    return own


def store_name(store) -> str:
    """The name the folder pane shows (the root folder's), which FolderPath uses."""
    return store.GetRootFolder().Name.strip()


@dataclass(frozen=True)
class OpenStore:
    store: Any
    id: str
    name: str  # as the folder pane shows it; with its file's name when another store has the same one
    names: tuple[str, ...]  # that name alone, then Outlook's "display name", which may differ
    labels: tuple[str, ...]  # the names it may go by where another store has the same one
    why: str | None = None  # why Outlook can't open it now


def code_of(exc) -> str:
    return f"0x{exc.hresult & 0xFFFFFFFF:08X} {exc.strerror or ''}".strip()


@dataclass(frozen=True)
class Process:
    elevated: bool | None  # None, here and below: Windows would not say
    user: str | None
    window: bool | None = False  # Outlook's: a main or an item window
    hung: bool = False
    here: bool = True  # in this Windows session


def outlook_processes() -> tuple[Process, list[Process]]:
    """This process, and every classic Outlook on the computer."""
    import ctypes

    import pywintypes
    import win32api
    import win32con
    import win32gui
    import win32process
    import win32security
    import win32ts

    def elevated(pid: int) -> bool | None:
        try:
            process = win32api.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
            token = win32security.OpenProcessToken(process, win32con.TOKEN_QUERY)
            return bool(win32security.GetTokenInformation(token, win32security.TokenElevation))
        except pywintypes.error:
            return None

    is_hung = ctypes.windll.user32.IsHungAppWindow
    is_hung.argtypes = [ctypes.c_void_p]
    windows: dict[int, bool] = {}  # by process, for Outlook's: one of them hangs
    seen = 0

    def note(hwnd, _):
        nonlocal seen
        seen += 1
        try:
            if win32gui.GetClassName(hwnd) == OUTLOOK_WINDOW:
                pid = win32process.GetWindowThreadProcessId(hwnd)[1]
                windows[pid] = windows.get(pid, False) or bool(is_hung(hwnd))
        except pywintypes.error:  # closed meanwhile
            pass
        return True
    win32gui.EnumWindows(note, None)

    me = win32api.GetCurrentProcessId()
    found: list[Process] = []
    session, user = win32ts.ProcessIdToSessionId(me), None
    for where, pid, name, sid in win32ts.WTSEnumerateProcesses(None, 1, 0):
        owner = win32security.ConvertSidToStringSid(sid) if sid else None
        if pid == me:
            user = owner
        elif name.casefold() == "outlook.exe":
            found.append(Process(elevated(pid), owner, pid in windows if seen else None,
                                 windows.get(pid, False), where == session))
    return Process(elevated(me), user), found


def why_not_attached(me: Process, outlooks: list[Process]) -> str | None:
    """Why the running object table has no Outlook for us; None when one is
    known to be open at our level, so that COM will give us that one."""
    if not outlooks:
        return NOT_RUNNING
    outlooks = [o for o in outlooks if o.here]
    if not outlooks:
        return OTHER_SESSION
    ours = [o for o in outlooks if (o.user, o.elevated) == (me.user, me.elevated)]
    if None in (me.user, me.elevated) or not ours:
        if None in (me.user, me.elevated) or any(None in (o.user, o.elevated) for o in outlooks):
            return UNKNOWN
        if all(o.user != me.user for o in outlooks):
            return OTHER_USER
        if me.elevated:
            return OTHER_LEVEL.format("this server runs", "Outlook",
                                      "Start the program that runs this server (your AI client or its "
                                      "terminal) normally, not as administrator.")
        return OTHER_LEVEL.format("it runs", "this server",
                                  "Close Outlook and open it normally, not as administrator.")
    level = [o for o in ours if o.window]
    if not level:
        return UNKNOWN if any(o.window is None for o in ours) else NO_WINDOW
    if all(o.hung for o in level):
        return NOT_ANSWERING
    return None


class Gone:
    """Messages being deleted, to be found again: Outlook gives each a new id,
    which it does not tell, and may put it in the Deleted Items of another
    mailbox (what is deleted in a shared one goes to the user's own). They are
    known by a key that a message keeps, among those that came there last. A
    copy has the same key, so what was there before is left out."""

    def __init__(self, backend, count: int):
        self.b, self.rows = backend, count + 20
        self.bins: dict[str, tuple[Any, str, set[str]]] = {}  # the folder, its path, what was there before
        self.keys: list[tuple[str, bytes | None]] = []
        self._watch(lambda: backend.session().DefaultStore)

    def _watch(self, store) -> None:
        try:
            bin_ = self.b._deleted_items(store())
            if bin_ is not None and bin_.EntryID not in self.bins:
                self.bins[bin_.EntryID] = bin_, path_of(bin_), {id for id, _ in self._last(bin_)}
        except Exception:  # noqa: BLE001 - what is deleted there is not found again, and that is said
            pass

    def _last(self, bin_) -> list[tuple[str, bytes]]:
        table = bin_.GetTable()
        table.Columns.RemoveAll()
        for name in ("EntryID", PR_LONG_ID, PR_SEARCH_KEY):
            table.Columns.Add(name)
        table.Sort("[LastModificationTime]", True)
        return [(bytes(long).hex().upper() if long else short, bytes(key or b"")) for short, long, key in table.GetArray(self.rows) or ()]

    def delete(self, m, id: str) -> dict[str, Any]:
        came = m.Parent
        out = {"from_folder": path_of(came)}
        self._watch(lambda: came.Store)
        try:
            key = bytes(m.PropertyAccessor.GetProperty(PR_SEARCH_KEY))
        except Exception:  # noqa: BLE001 - as above
            key = None
        m.Delete()
        self.keys.append((id, key))
        return out

    def found(self) -> dict[str, dict[str, Any]]:
        """The new id of each, and the folder it is in now."""
        out = {id: {"where": "Deleted Items", "new_id": None} for id, _ in self.keys}
        left: dict[bytes, list[str]] = {}
        for id, key in reversed(self.keys):  # the last deleted is the first in the folder
            if key:
                left.setdefault(key, []).append(id)
        for wait in (0, 0.2, 0.4, 0.8):  # at once in the test mailboxes; Exchange may take a moment
            if not left:
                break
            time.sleep(wait)
            for bin_, where, before in self.bins.values():
                came: dict[bytes, list[str]] = {}
                try:
                    for new, key in self._last(bin_):
                        if new not in before:
                            came.setdefault(key, []).append(new)
                except Exception:  # noqa: BLE001 - not there to read yet
                    continue
                for key, new in came.items():
                    if len(new) == len(left.get(key, ())):  # of two copies, one that is there alone may be either
                        out |= {id: {"where": where, "new_id": n} for id, n in zip(left.pop(key), new)}
        return out


class WinBackend:
    platform = "windows"

    FOLDER_CACHE_SECONDS = 120
    # Per StoreID: (when, its names, why it can't be opened, its file, its kind).
    # A store out of reach can take long to say so: it isn't asked for every path.
    # The names of the others are read afresh to find a store by its name.
    _named: dict[str, tuple[float, tuple[str, ...], str | None, str, str]] = {}

    def __init__(self) -> None:
        self._mine = threading.local()
        # Per store: (when, [{"path", "id", "type", "mail"}]) for every folder
        # not hidden. Walking a shared mailbox's tree costs a server trip a
        # folder, so a walk is kept for FOLDER_CACHE_SECONDS.
        self._trees: dict[str, tuple[float, tuple[str, bool | None], list[dict[str, Any]]]] = {}
        global _TWINS, _look, _looked, _SEEN, _INBOX
        _TWINS, _look, _looked, _SEEN, _INBOX = {}, self._look_at_stores, float("-inf"), {}, {}

    @property
    def _app(self):
        """This thread's Outlook. A COM object belongs to the thread that got
        it, and a worker given up on (worker.py) may still be getting one."""
        return getattr(self._mine, "app", None)

    @_app.setter
    def _app(self, app) -> None:
        self._mine.app = app

    def setup_thread(self) -> None:
        import pythoncom
        pythoncom.CoInitialize()

    def teardown_thread(self) -> None:
        import pythoncom
        self._app = None
        pythoncom.CoUninitialize()

    # -- connection -------------------------------------------------------
    def app(self):
        if self._app is not None:
            try:
                _ = self._app.Version
                return self._app
            except Exception:  # noqa: BLE001 - Outlook was closed: attach again
                self._app = None
        import pywintypes
        import win32com.client
        try:
            self._app = win32com.client.GetActiveObject("Outlook.Application")
        except pywintypes.com_error as exc:
            # Not in the running object table, which does not mean not running.
            try:
                problem = why_not_attached(*outlook_processes())
            except Exception as why:  # noqa: BLE001 - whatever failed, the first error is what to tell
                problem = (f"Could not connect to Outlook ({code_of(exc)}), and Windows would not say "
                           f"whether it is open ({getattr(why, 'strerror', None) or why}). If it is, try "
                           "again.")
            if problem:
                raise OutlookError(problem) from None
            try:
                # An Outlook is open at our level, and it never runs twice for
                # a user, so this gives that one. Were it closed in the moment
                # since the check, this would start a hidden one. If a dialog
                # holds it, the worker's time limit ends the wait.
                self._app = win32com.client.Dispatch("Outlook.Application")
            except pywintypes.com_error as second:
                raise OutlookError(
                    "Outlook is open, but Windows would not connect to it "
                    f"({code_of(exc)}, then {code_of(second)}). Close Outlook, open it again and "
                    "retry.") from None
        return self._app

    def session(self):
        return self.app().Session

    # -- stores and folders -----------------------------------------------
    def _stores(self):
        return list(self.session().Stores)

    def _open_stores(self) -> list[OpenStore]:
        """Every store in Outlook with the names it goes by. One that can't be
        opened (a server out of reach, a missing file) says why, and does not
        keep the others from being used."""
        from ..errors import unexpected
        now, read = time.monotonic(), []
        for s, sid in self._store_ids():
            hit = self._named.get(sid)
            if hit is None or not hit[2] or now - hit[0] > self.FOLDER_CACHE_SECONDS:
                shown, file, kind = self._about(s, hit)
                # Noted before asking: if Outlook never answers, this call is
                # given up on, and the next one must not wait for it too.
                self._named = {**self._named, sid: (now, (shown,), "It did not answer a moment ago.", file, kind)}
                try:
                    _SEEN[sid] = store_name(s)
                    hit = (now, (_SEEN[sid], shown), None, file, kind)
                except Exception as exc:  # noqa: BLE001
                    hit = (now, (shown,), unexpected(exc), file, kind)
                self._named = {**self._named, sid: hit}
            read.append((s, sid, hit))
        labels = self._labels([(sid, names[0], file, kind) for _s, sid, (_when, names, _why, file, kind) in read])
        return [OpenStore(s, sid, labels[sid][0], names, labels[sid][1:], why)
                for s, sid, (_when, names, why, _file, _kind) in read]

    def _look_at_stores(self) -> None:
        """Which stores share a name now, for the paths in answers. This opens
        no store, as one out of reach would hold up an answer that has nothing
        to do with it: one not opened yet goes by the name its folders were seen
        with, or else its display name."""
        stores = []
        for s, sid in self._store_ids():
            hit = self._named.get(sid)
            shown, file, kind = (hit[1][0], *hit[3:]) if hit else self._about(s, None)
            stores.append((sid, _SEEN.get(sid, shown), file, kind))
        self._labels(stores)

    def _store_ids(self):
        for s in self._stores():
            try:
                yield s, s.StoreID
            except Exception:  # noqa: BLE001 - closed a moment ago
                continue

    @staticmethod
    def _about(s, before) -> tuple[str, str, str]:
        """A store's display name, file and kind, which Outlook knows without
        opening it. The last two never change: they are taken from `before`,
        what is kept of it, if anything is."""
        try:
            shown = str(s.DisplayName).strip()
        except Exception:  # noqa: BLE001
            shown = "unnamed store"
        if before:
            return shown, *before[3:]
        try:
            return shown, str(s.FilePath or ""), STORE_KINDS.get(s.ExchangeStoreType, "store")
        except Exception:  # noqa: BLE001 - told apart by its id then
            return shown, "", "store"

    @staticmethod
    def _labels(stores) -> dict[str, tuple[str, ...]]:
        """{id: (the name to go by, then every label)} for (id, name, file,
        kind) of all stores. A label is the name with the file's name, that with
        its folder, or the whole path. A store that shares its name goes by the
        first label that no other has: none depends on the order of the stores."""
        import hashlib
        import ntpath
        from collections import Counter
        global _TWINS, _looked
        # "Inbox" alone means the default store's, so no store may go by it.
        count = Counter(["inbox", *(name.casefold() for _id, name, _file, _kind in stores)])
        ways: dict[str, list[str]] = {}
        for sid, name, file, kind in stores:
            mark = f"{kind} {hashlib.sha256(sid.encode()).hexdigest()[:6]}"
            what = [ntpath.basename(file), f"{ntpath.basename(file)} in {ntpath.basename(ntpath.dirname(file))}", file] if file else [kind]
            ways[sid] = [f"{name} ({w})" for w in (*what, mark)]
        out, twins = {}, {}
        for sid, name, _file, _kind in stores:
            mine, goes_by = ways[sid], name
            if count[name.casefold()] > 1:
                others = {w.casefold() for other, theirs in ways.items() if other != sid for w in theirs}
                goes_by = next((w for w in mine if w.casefold() not in others), mine[-1])
                twins[sid] = (name_in_path(name), name_in_path(goes_by))
            out[sid] = (goes_by, *mine)
        _TWINS, _looked = twins, time.monotonic()
        return out

    def _store_named(self, *ways):
        """The open store one of whose names fits the first of these ways to
        compare that any does, or None."""
        opens = self._open_stores()
        for fits in ways:
            # Its labels too, though it may not need one now: a path from before
            # may have one.
            for names in (lambda o: (o.name,), lambda o: o.names[:1], lambda o: o.names[1:], lambda o: o.labels):
                hits = [o for o in opens if any(fits(n) for n in names(o))]
                if len(hits) > 1:
                    said = next(n for n in names(hits[0]) if fits(n))
                    raise OutlookError(f"{len(hits)} stores are named {said!r}. Say which: "
                                       + ", ".join(repr(name_in_path(o.name)) for o in hits) + ".")
                if hits:
                    return self._opened(hits[0])
        return None

    def _opened(self, o: OpenStore):
        if o.why:
            try:
                store_name(o.store)  # it may be back
            except Exception as exc:  # noqa: BLE001
                from ..errors import unexpected
                raise OutlookError(f"Outlook can't open the store {o.name!r} now, so nothing in it can be "
                                   f"used. {unexpected(exc)}") from None
            self._named = {k: v for k, v in self._named.items() if k != o.id}
        return o.store

    def _store(self, name: str | None):
        if not name:
            return self.session().DefaultStore
        store = self._store_named(lambda n: n.casefold() == name.strip().casefold(), lambda n: same_name(n, name))
        if store is None:
            raise OutlookError(f"No store named {name!r}. {self._which_stores()}")
        return store

    def _which_stores(self) -> str:
        return "Stores: " + ", ".join(repr(name_in_path(o.name)) + (" (can't be opened now)" if o.why else "")
                                      for o in self._open_stores()) + "."

    def _folder(self, path: str):
        parts = split_path(path)
        if default_name(parts[0]) == "Inbox":
            return self._in_store(self.session().DefaultStore, parts)
        if (store := self._store_named(lambda n: same_name(n, parts[0]))) is not None:
            return self._in_store(store, parts[1:])
        try:
            top = self._in_store(self.session().DefaultStore, parts[:1])
        except OutlookError as exc:
            raise OutlookError(f"{exc} No store is named {name_from_path(parts[0])!r} either. {self._which_stores()}") from None
        return self._below(top, parts[1:])

    @staticmethod
    def _below(folder, parts: list[str]):
        return descend(folder, parts, lambda at: ((f.Name, f) for f in at.Folders), path_of)

    def _in_store(self, store, parts: list[str]):
        """The folder that `parts` lead to in a store. "Inbox" is its default
        inbox, whatever its local name. "Sent Items" and the like are its own
        ones only where no folder has the name, so that a path in an answer
        leads back to its folder."""
        top = store.GetRootFolder()
        name = default_name(parts[0]) if parts else None
        own = self._default_folder(store, name) if name else None
        # Going through the names takes seconds in a shared mailbox, so not when
        # its own one is at the top (Gmail's is not) and has the name.
        if own is not None and (name == "Inbox" or (same_name(own.Name, parts[0]) and path_of(own).count("/") == 1)
                                or not any(same_name(f.Name, parts[0]) for f in top.Folders)):
            top, parts = own, parts[1:]
        return self._below(top, parts)

    @staticmethod
    def _has_name(folder) -> bool:
        """The hidden folder of a data file has none: it reads as "", or fails
        in a way that makes pywin32 give a method instead."""
        name = folder.Name
        return isinstance(name, str) and name != ""

    def _own_folder(self, store, kind: int):
        """A store's default folder of a kind, or None when it has none. A data
        file (.pst) that is no account's would make a missing one when asked, so
        there it is opened by its id, if it has one. Such a file has no Inbox
        and gives a hidden folder without a name instead, which keeps the ids."""
        try:
            if kind in MADE_WHEN_ASKED and store.ExchangeStoreType == OL_NOT_EXCHANGE:
                inbox, tag = store.GetDefaultFolder(OL_FOLDER_INBOX), MADE_WHEN_ASKED[kind]
                if not self._has_name(inbox):
                    if tag is None:
                        return None
                    kept = inbox.PropertyAccessor.GetProperty(PROPTAG + tag)
                    return self.session().GetFolderFromID(bytes(kept[4] if kind == OL_FOLDER_JUNK else kept).hex().upper(), store.StoreID)
            f = store.GetDefaultFolder(kind)
            return f if self._has_name(f) else None
        except Exception:  # noqa: BLE001 - a store without one
            return None

    def _default_folder(self, store, name: str):
        """A store's own folder for one of DEFAULT_FOLDERS, or None: another
        store's does not count."""
        f = self._own_folder(store, DEFAULT_FOLDERS[name][0])
        return f if f is not None and (name == "Inbox" or f.StoreID == store.StoreID) else None

    def _renamed_defaults(self, store) -> dict[str, str]:
        """{entry id: English name} of the default folders with another name."""
        own = {name: self._default_folder(store, name) for name in DEFAULT_FOLDERS}
        return {f.EntryID: name for name, f in own.items() if f is not None and default_name(f.Name) != name}

    def _not_a_default(self, store, name: str) -> None:
        """Refuse a name for a folder at the top of a store that would take the
        place of one of its default folders in paths."""
        known = default_name(name)
        own = self._default_folder(store, known) if known else None
        if own is not None:
            raise OutlookError(f"{name!r} already stands for {path_of(own)!r} in paths; choose another name. Nothing was changed.")

    @staticmethod
    def _flags(folder) -> tuple[bool, bool]:
        """(hidden, has subfolders) in one call: each call is a trip to the
        server for a mailbox that is read live, such as a shared one."""
        try:
            hidden, subs = folder.PropertyAccessor.GetProperties([PR_ATTR_HIDDEN, PR_SUBFOLDERS])
        except Exception:  # noqa: BLE001
            return False, True
        # A missing property comes back as an error code (an int), not a bool.
        return (hidden is True), (subs if isinstance(subs, bool) else True)

    @staticmethod
    def _hidden(folder) -> bool:
        try:
            return bool(folder.PropertyAccessor.GetProperty(PR_ATTR_HIDDEN))
        except Exception:  # noqa: BLE001 - the property is often absent
            return False

    def status(self) -> dict[str, Any]:
        app = self.app()
        ns = app.Session
        out: dict[str, Any] = {
            "platform": self.platform,
            "outlook": "classic Outlook " + str(app.Version),
            "profile": ns.CurrentProfileName,
            "accounts": [{"name": a.DisplayName, "email": a.SmtpAddress} for a in ns.Accounts],
            "stores": [],
        }
        try:
            out["exchange_version"] = ns.ExchangeMailboxServerVersion or None
            out["connection"] = CONNECTION_MODES.get(ns.ExchangeConnectionMode, str(ns.ExchangeConnectionMode))
        except Exception:  # noqa: BLE001 - no Exchange account
            pass
        default = ns.DefaultStore.StoreID
        self._named = {}  # asked how things are: look again
        for o in self._open_stores():
            entry: dict[str, Any] = {"name": name_in_path(o.name), "default": o.id == default}
            try:
                entry["kind"] = STORE_KINDS.get(o.store.ExchangeStoreType, str(o.store.ExchangeStoreType))
                entry["cached"] = bool(o.store.IsCachedExchange)
            except Exception:  # noqa: BLE001 - a store that can't be opened
                pass
            if o.why:
                entry["cannot_open"] = o.why
            out["stores"].append(entry)
        return out

    def time_zone(self) -> str | None:
        return self.app().TimeZones.CurrentTimeZone.ID or None

    def working_week(self) -> dict[str, Any] | None:
        """The days and hours set under File > Options > Calendar: Outlook
        keeps them in the mailbox, and on the computer too."""
        import winreg

        from . import DAYS, week, week_in_xml
        try:
            kept = self.session().GetDefaultFolder(9).GetStorage("IPM.Configuration.WorkHours", 2)  # olIdentifyByMessageClass
            found = week_in_xml(bytes(kept.PropertyAccessor.GetProperty(PR_ROAMING_XMLSTREAM)).decode("utf-8-sig"),
                                self.app().TimeZones.CurrentTimeZone.Bias)
            if found:
                return found
        except Exception:  # noqa: BLE001 - no mailbox on a server, or never set
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Outlook\Options\Calendar") as k:
                bits, start, end = (int(winreg.QueryValueEx(k, n)[0]) for n in ("WorkDay", "CalDefStart", "CalDefEnd"))
        except (OSError, ValueError):
            return None
        # Sunday is 128, Monday 64, down to Saturday, 2
        return week([d for i, d in enumerate(DAYS) if bits & (128 if d == "sun" else 64 >> i)], start, end)

    # -- what the user has in front of them --
    def selection(self, limit: int) -> dict[str, Any]:
        from . import readable
        app = self.app()
        out: dict[str, Any] = {}
        window = app.ActiveWindow()
        if window is not None and window.Class == 35:  # olInspector: a window with one item
            out["open"] = readable(lambda: self._shown(window.CurrentItem))
        main = app.ActiveExplorer()
        if main is not None:
            try:
                out["folder"] = path_of(main.CurrentFolder)
            except Exception:  # noqa: BLE001 - a search over all mailboxes, or a store that is closing
                pass
            try:
                items = main.Selection
                count = items.Count
            except Exception:  # noqa: BLE001 - a view with no list, such as Outlook Today
                count = 0
            out["selected_count"] = count
            out["selected"] = [readable(lambda i=i: self._shown(items.Item(i))) for i in range(1, min(count, limit) + 1)]
            try:
                reply = main.ActiveInlineResponse
            except Exception:  # noqa: BLE001
                reply = None
            if reply is not None:
                out["writing"] = readable(lambda: self._shown(reply))
        if not out:
            out["note"] = "No window of Outlook is open."
        return out

    def _shown(self, item) -> dict[str, Any]:
        """A selected or open item, as a list has it. One not saved yet has no id."""
        from . import clean
        # Not the message class: an open occurrence of a series says IPM.OLE.CLASS.{...}.
        kind = item.Class
        what = KINDS.get(kind, "other")
        if what == "event":
            out = {"kind": "event", **self._event_row(item)}
        elif what == "task":
            out = {"kind": "task", **self._task_row(item)}
        elif what == "contact" and kind == 40:
            out = clean({"kind": "contact", "id": item.EntryID, "name": item.FullName, "company": item.CompanyName,
                         "email": self._contact_address(item.Email1Address, item.Email1DisplayName, ask=False)})
        elif what == "contact":  # a group
            out = {"kind": "contact", "id": item.EntryID, "name": item.DLName, "group": True}
        elif what == "message":
            out = {"kind": "message", "id": item.EntryID, "subject": item.Subject}
            if getattr(item, "Sent", True):
                out |= {"from": getattr(item, "SenderName", None) or None, "received": iso(getattr(item, "ReceivedTime", None)),
                        "unread": bool(item.UnRead)}
            else:
                out["draft"] = True
        else:
            out = {"kind": "other", "type": str(item.MessageClass), "id": item.EntryID, "subject": item.Subject}
        if not item.EntryID:
            out["id"] = None
            out["note"] = ("Opened from a file, or from inside another mail: it is in no folder, so it has no id for the other tools."
                           if what == "message" and getattr(item, "Sent", False) else
                           "Not saved yet, so it has no id: it gets one when the user saves it (Ctrl+S).")
        elif not item.Saved:
            out["note"] = "It has changes the user has not saved yet."
            if "@" in out["id"]:  # made of the time it has now, which may be one of the changes
                out["id"] = None
                out["note"] += " This occurrence of the series has an id again once they are saved."
        return out

    def open_item(self, id: str, kind: str) -> dict[str, Any]:
        item = self._appointment(id) if "@" in id else self._item(id)
        its = KINDS.get(item.Class, "other")
        if (kind, its) == ("event", "message"):
            item = self._appointment(id)  # an invitation: the event it is about
        elif its != kind:
            raise OutlookError(f"That item is not a {kind} ({item.MessageClass})." + (f' Give `kind` "{its}".' if its != "other" else ""))
        item.Display()
        item.GetInspector.Activate()
        return {"opened": True, "subject": item.Subject}

    def _tree(self, s, refresh: bool = False) -> list[dict[str, Any]]:
        """Every visible folder of store `s`, walked once and kept a while.
        "mail": the folder and every folder above it hold mail (what a search
        of the whole store looks in)."""
        # Not what is kept from when the store went by another name, as every
        # path begins with it, or its Inbox did. The store isn't asked for its
        # name once more: finding it, which comes before this, read it.
        store = s.StoreID
        look_at_stores()
        hit = self._trees.get(store)
        if hit and not refresh and time.monotonic() - hit[0] < self.FOLDER_CACHE_SECONDS and hit[1] == self._goes_by(s, store):
            return hit[2]
        _INBOX.pop(store, None)
        root = s.GetRootFolder()
        top = path_of(root)
        out: list[dict[str, Any]] = []
        own = self._renamed_defaults(s)

        def walk(folder, path: str, mail: bool, level: int) -> None:
            for f in folder.Folders:
                hidden, has_subfolders = self._flags(f)
                if hidden:
                    continue
                kind = f.DefaultItemType
                p = f"{path}/{name_in_path(f.Name) if level else top_name(f, f.Name)}"
                entry = f.EntryID
                out.append({"path": p, "id": entry, "type": kind, "mail": mail and kind == 0, "default": own.get(entry)})
                if has_subfolders and level < 50:
                    walk(f, p, mail and kind == 0, level + 1)

        walk(root, top, True, 0)
        self._trees[store] = (time.monotonic(), self._goes_by(s, store), out)
        return out

    @staticmethod
    def _goes_by(s, id: str) -> tuple[str, bool | None]:
        """What the paths of a store depend on: the name they begin with, and
        whether its Inbox is called so, if a folder at the top is."""
        return (_TWINS.get(id, ("", ""))[1] or name_in_path(_SEEN.get(id, "")),
                inbox_is_plain(id, lambda: s) if id in _INBOX else None)

    def forget_folders(self) -> None:
        self._trees.clear()
        _INBOX.clear()

    def list_folders(self, store: str | None, with_counts: bool, depth: int,
                     refresh: bool = False) -> dict[str, Any]:
        from ..errors import unexpected
        if store:
            return {"folders": self._folders_in(self._store(store), with_counts, depth, refresh)}
        folders: list[dict[str, Any]] = []
        closed = []
        if refresh:
            self._named = {}  # one that couldn't be opened may be back
        for o in self._open_stores():
            if o.why:  # found out up to two minutes ago; asking again may be slow
                closed.append({"store": name_in_path(o.name), "error": o.why})
                continue
            try:
                folders += self._folders_in(o.store, with_counts, depth, refresh)
            except Exception as exc:  # noqa: BLE001 - out of reach; the other stores can still be listed
                closed.append({"store": name_in_path(o.name), "error": unexpected(exc)})
        return {"folders": folders, **({"stores_not_opened": closed} if closed else {})}

    def _folders_in(self, s, with_counts: bool, depth: int, refresh: bool) -> list[dict[str, Any]]:
        if not with_counts:
            return [{"path": e["path"], "type": ITEM_TYPES.get(e["type"], "other"), **({"default": e["default"]} if e["default"] else {})}
                    for e in self._tree(s, refresh) if e["path"].count("/") <= depth]
        if refresh:
            _INBOX.pop(s.StoreID, None)
        out: list[dict[str, Any]] = []
        own = self._renamed_defaults(s)

        def walk(folder, path: str, level: int) -> None:
            for f in folder.Folders:
                hidden, has_subfolders = self._flags(f)
                if hidden:
                    continue
                p = f"{path}/{name_in_path(f.Name) if level else top_name(f, f.Name)}"
                out.append({"path": p, "type": ITEM_TYPES.get(f.DefaultItemType, "other"),
                            "items": f.Items.Count, "unread": f.UnReadItemCount,
                            **({"default": own[f.EntryID]} if own and f.EntryID in own else {})})
                if has_subfolders and level + 1 < depth:
                    walk(f, p, level + 1)

        root = s.GetRootFolder()
        walk(root, path_of(root), 0)
        return out

    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool, preview: int = 0) -> dict[str, Any]:
        f = self._mail_folder(folder, posts=True)
        total, rows = self._listed(f.GetTable("[UnRead] = True" if unread_only else ""), offset, limit, preview)
        return {"folder": path_of(f), "total": total, "offset": offset, "messages": rows}

    @staticmethod
    def _listed(table, offset: int, limit: int, preview: int) -> tuple[int, list[dict[str, Any]]]:
        """How many messages a table has, and `limit` of them, newest first, as
        a list tells them. Many rows at once take Outlook 20 ms; one value at a
        time, 1.2 s."""
        from . import names_in_row, preview_of, told, whole_text
        total = table.GetRowCount()
        if total <= offset:
            return total, []
        table.Columns.RemoveAll()
        columns = [c for c in LISTED if preview or c != "text"]
        for c in columns:
            table.Columns.Add(LISTED[c])
        table.Sort("[ReceivedTime]", True)
        rows: list[dict[str, Any]] = []
        while len(rows) < limit and not table.EndOfTable:
            got = table.GetArray(min(offset, 1000) or limit - len(rows))  # it may give fewer than there are
            if not got:
                break
            if offset:
                offset -= len(got)
                continue
            for values in got:
                cut = {c for c, v in zip(columns, values) if _cut(v)}
                m = {c: whole_text(v) if isinstance(v, str) else v for c, v in zip(columns, values)}
                names = (m["to"] or "").split("; ")
                if "to" in cut:
                    names = names[:-1] or names  # the last one may be cut
                rows.append({
                    "id": m["id"], "subject": m["subject"], "from": m["from"],
                    "received": iso(m["received"]), "unread": bool(m["unread"]), "categories": _names(m["categories"]),
                    "importance": IMPORTANCE.get(m["importance"], "normal"), "has_attachments": bool(m["attached"]),
                    "kind": m["kind"],
                    **told(m["from"], m["smtp"] or m["address"], names_in_row(names, "to" in cut),
                           preview_of(m.get("text"), preview, "text" in cut), m["verb"] in (102, 103), m["verb"] == 104,
                           FLAGS.get(m["flag"]), (iso(m["due"]) or "")[:10])})
        return total, rows

    # -- one message ------------------------------------------------------
    def _item(self, id: str):
        ns = self.session()
        try:
            return ns.GetItemFromID(id)
        except Exception:  # noqa: BLE001 - not in the default store
            pass
        for s in self._stores():
            try:
                return ns.GetItemFromID(id, s.StoreID)
            except Exception:  # noqa: BLE001
                continue
        raise OutlookError(f"No message with id {id!r} in any open store. Ids come from "
                           "outlook_list_messages or outlook_search_messages; a message that "
                           "was moved gets a new id in some stores.")

    @staticmethod
    def _of_series(a) -> bool:
        """A changed occurrence Outlook keeps on its series, not a file. Each
        property is read on its own: most attachments have neither."""
        try:
            pa = a.PropertyAccessor
        except Exception:  # noqa: BLE001
            return False
        try:
            if pa.GetProperty(PR_ATTACHMENT_HIDDEN):
                return True
        except Exception:  # noqa: BLE001 - not set
            pass
        try:
            return bool(pa.GetProperty(PR_ATTACHMENT_FLAGS) & 2)  # afException on an event
        except Exception:  # noqa: BLE001 - not set
            return False

    def _attachments(self, m, event: bool = False) -> list[dict[str, Any]]:
        """A message's or event's attachments, by Outlook's own number (from 1).
        For an event, the changed occurrences of its series are left out. One
        that can't be read is in a message's list as such; an event's list is
        what removals are checked against, so there it is an error."""
        attachments: list[dict[str, Any]] = []
        html = None
        try:
            count = m.Attachments.Count
        except Exception as e:  # noqa: BLE001
            if event:
                raise OutlookError(f"Outlook did not list the event's attachments ({reason(e)}).") from None
            return [{"name": "(Outlook did not list the attachments)", "inline": False, "error": reason(e)}]
        for i in range(1, count + 1):
            try:
                a = m.Attachments.Item(i)
                if event and a.Type == 5 and self._of_series(a):  # olEmbeddeditem
                    continue
                # A picture in the body has a Content-ID the body points to
                # ("cid:..."). Outlook for Mac gives every attachment one, so
                # the ID alone does not make it inline.
                inline = False
                try:
                    cid = a.PropertyAccessor.GetProperty(PR_ATTACH_CONTENT_ID)
                    if cid:
                        if html is None:
                            try:
                                html = (m.HTMLBody or "").casefold()
                            except Exception:  # noqa: BLE001 - events have no HTMLBody
                                html = ""
                        inline = f"cid:{cid}".casefold() in html
                except Exception:  # noqa: BLE001
                    pass
                attachments.append({"index": i, "name": a.FileName or a.DisplayName, "size": a.Size,  # as Outlook reports it: a little more than the file
                                    "kind": ATTACH_KINDS.get(a.Type, str(a.Type)), "inline": inline})
            except Exception as e:  # noqa: BLE001
                if event:
                    raise OutlookError(f"Outlook did not list the event's attachments ({reason(e)}).") from None
                attachments.append({"index": i, "name": "(an attachment Outlook can't read)", "inline": False, "error": reason(e)})
        return attachments

    def _attachment_indexes(self, m, wanted: list) -> list[int]:
        """Outlook's numbers of `wanted` (file names, any case, or numbers from
        outlook_get_event), each once; refused, naming what is there, if one is
        missing."""
        if not wanted:
            return []
        names = {x["index"]: str(x["name"]) for x in self._attachments(m, event=True)}
        found, missing = [], []
        for w in wanted:
            if isinstance(w, int):
                (found.append(w) if w in names else missing.append(w))
                continue
            hit = [i for i, n in names.items() if n.casefold() == w.casefold()]
            (found.append(hit[0]) if hit else missing.append(w))
        if missing:
            raise OutlookError("No attachment " + ", ".join(repr(w) for w in missing)
                               + "; nothing was changed. Its attachments: "
                               + (", ".join(f"{i} {n!r}" for i, n in names.items()) or "none") + ".")
        return sorted(set(found))

    @staticmethod
    def _smtp(entry, fallback: str | None = None) -> str | None:
        """The SMTP address of an AddressEntry, also for Exchange users."""
        try:
            if entry is None:
                return fallback
            if entry.Type == "EX":
                user = entry.GetExchangeUser()
                if user is not None:
                    return user.PrimarySmtpAddress
                dl = entry.GetExchangeDistributionList()
                if dl is not None:
                    return dl.PrimarySmtpAddress
            return entry.Address or fallback
        except Exception:  # noqa: BLE001
            return fallback

    def _person(self, recipient) -> dict[str, Any]:
        address = None
        try:
            address = recipient.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        except Exception:  # noqa: BLE001 - not on every recipient
            with contextlib.suppress(Exception):  # one that Outlook didn't find has no entry: an error
                address = self._smtp(recipient.AddressEntry, recipient.Address)
        return {"name": recipient.Name, "email": address}

    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        from . import NO_HTML, cut, join_link
        m = self._item(id)
        cls = str(m.MessageClass)
        sender = None
        try:
            name, address = m.SenderName, m.SenderEmailAddress
        except Exception:  # noqa: BLE001 - items without a sender (notes, some reports)
            name = address = None
        if address and address.lower().startswith("/o="):
            try:
                address = m.PropertyAccessor.GetProperty(PR_SENDER_SMTP_ADDRESS) or address
            except Exception:  # noqa: BLE001 - not stored on every item
                pass
        if name or address:
            entry = None
            try:
                entry = m.Sender
            except Exception:  # noqa: BLE001 - meeting responses have no Sender object
                pass
            if entry is None and address and address.lower().startswith("/o="):
                try:
                    entry = self.session().CreateRecipient(address).AddressEntry
                except Exception:  # noqa: BLE001
                    pass
            sender = {"name": name, "email": self._smtp(entry, address)}
        if not getattr(m, "Sent", True):
            sender = self._written_for(m) or sender
        recipients: dict[str, list] = {"to": [], "cc": [], "bcc": []}
        try:
            for r in m.Recipients:
                key = {1: "to", 2: "cc", 3: "bcc"}.get(r.Type, "to")
                recipients[key].append(self._person(r))
        except Exception:  # noqa: BLE001
            pass
        attachments = self._attachments(m)
        out: dict[str, Any] = {
            "id": id,  # as given: Outlook has a long and a short form of the same id
            "folder": path_of(m.Parent),
            "kind": cls,
            "subject": m.Subject,
            "from": sender,
            **recipients,
            "sent": iso(getattr(m, "SentOn", None)),
            "received": iso(getattr(m, "ReceivedTime", None)),
            "unread": bool(getattr(m, "UnRead", False)),
            "importance": IMPORTANCE.get(getattr(m, "Importance", 1), "normal"),
            "categories": categories_of(m),
            **self._done_with(m),
            "conversation": getattr(m, "ConversationTopic", None),
            "attachments": attachments,
            **self._send_options(m),
        }
        if cls.startswith("IPM.Schedule.Meeting"):
            try:
                appt = m.GetAssociatedAppointment(False)
                if appt is not None:
                    out["meeting"] = {"start": iso(appt.Start), "end": iso(appt.End),
                                      "location": appt.Location, "organizer": appt.Organizer,
                                      "recurring": bool(appt.IsRecurring)}
                    link = join_link(appt.Location, m.Body)
                    if link:
                        out["meeting"]["join_link"] = link
            except Exception:  # noqa: BLE001 - a response has no appointment of its own
                pass
        if body != "none":
            html = self._html(m) if body == "html" else None
            out.update(cut(m.Body if html is None else html, max_chars))
            if body == "html" and html is None:
                out["body_note"] = NO_HTML
        return out

    @staticmethod
    def _done_with(m) -> dict[str, Any]:
        """Whether a message is flagged, and was answered or forwarded, as a list tells it."""
        from . import told
        verb = None
        try:
            verb = m.PropertyAccessor.GetProperty(PR_LAST_VERB)
        except Exception:  # noqa: BLE001 - neither
            pass
        return told(None, None, "", "", verb in (102, 103), verb == 104, FLAGS.get(getattr(m, "FlagStatus", 0)),
                    (iso(getattr(m, "TaskDueDate", None)) or "")[:10])

    # -- conversations ----------------------------------------------------
    def conversation(self, id: str, limit: int, with_deleted: bool = False) -> dict[str, Any]:
        """Outlook's own conversation (Conversation.GetTable: every folder of
        the store); by topic in the store's mail folders where the store keeps
        no conversations (PSTs on old Outlook, some IMAP)."""
        from . import topic
        m = self._item(id)
        store = m.Parent.Store
        conv = None
        try:
            conv = m.GetConversation()
        except Exception:  # noqa: BLE001 - not a message, or the store has no conversations
            pass
        # The newest first, so that a limit leaves out the oldest. Outlook puts
        # messages of other open stores (an archive file) in a conversation
        # too; each opens only with its own store's id.
        rows: list[tuple[str, str]] = []  # (id, its store's id)
        if conv is not None:
            table = conv.GetTable()
            table.Columns.Add("ReceivedTime")
            try:
                table.Columns.Add(PR_STORE_ENTRYID)
            except Exception:  # noqa: BLE001 - not known here: all are taken to be in this store
                pass

            def store_of(row) -> str:
                try:
                    return row.BinaryToString(PR_STORE_ENTRYID) or store.StoreID
                except Exception:  # noqa: BLE001
                    return store.StoreID
            table.Sort("[ReceivedTime]", True)
            there = table.GetRowCount()
            while not table.EndOfTable and len(rows) < limit:
                row = table.GetNextRow()
                rows.append((row("EntryID"), store_of(row)))
            # Every row read is in `rows`, whatever it is, so this is 0 unless
            # the limit cut the table short.
            left_out, deleted_left_out = there - len(rows), 0
        else:
            t = topic(getattr(m, "ConversationTopic", None) or m.Subject)
            flt = "@SQL=" + '"http://schemas.microsoft.com/mapi/proptag/0x0070001F" = ' + "'" + t.replace("'", "''") + "'"
            dated: list[tuple] = []  # (goes first, when, its id, whether it is in Deleted Items)
            left_out = deleted_left_out = 0
            for f in self._mail_folders(store.GetRootFolder(), False):
                table = f.GetTable(flt)
                table.Columns.Add("ReceivedTime")
                table.Sort("[ReceivedTime]", True)
                found = table.GetRowCount()
                if not found:
                    continue
                gone = self._in_deleted(f)
                left_out, deleted_left_out = left_out + (0 if gone else found), deleted_left_out + (found if gone else 0)
                for _ in range(min(found, limit)):
                    if table.EndOfTable:
                        break
                    row = table.GetNextRow()
                    dated.append((with_deleted or not gone, iso(row("ReceivedTime")) or "9999", row("EntryID"), gone))
            for _first, _when, eid, gone in sorted(dated, reverse=True)[:limit]:
                rows.append((eid, store.StoreID))
                left_out, deleted_left_out = left_out - (not gone), deleted_left_out - gone
        ns = self.session()

        def same(a: str, b: str) -> bool:  # a short and a long form of one id compare equal
            try:
                return bool(ns.CompareEntryIDs(a, b))
            except Exception:  # noqa: BLE001
                return a == b
        if not any(same(m.EntryID, x) for x, _sid in rows):  # Outlook leaves Deleted Items out; the message asked about stays in
            rows.append((m.EntryID, store.StoreID))
            if self._in_deleted(m.Parent):  # it was one of those left out
                deleted_left_out -= deleted_left_out > 0
            else:
                left_out -= left_out > 0
        items, unopened = [], 0
        deleted: dict[tuple[str, str], bool] = {}  # by store and folder; a folder inside Deleted Items counts
        for eid, sid in rows:
            try:
                it = ns.GetItemFromID(eid, sid)
            except Exception:  # noqa: BLE001 - gone since the table was read, or its store is out of reach
                unopened += 1
                continue
            if not str(getattr(it, "MessageClass", "")).startswith(("IPM.Note", "IPM.Schedule")):
                continue
            where = (sid, it.Parent.EntryID)
            if where not in deleted:
                deleted[where] = self._in_deleted(it.Parent)
            items.append({"id": eid, "deleted": deleted[where],
                          "draft": not bool(getattr(it, "Sent", True)), "start": same(eid, m.EntryID)})
        return {"topic": topic(getattr(m, "ConversationTopic", None) or m.Subject), "items": items,
                "how": "outlook" if conv is not None else "topic", "left_out": left_out,
                "deleted_left_out": deleted_left_out, "unopened": unopened}

    # -- search -----------------------------------------------------------
    def _mail_folders(self, root, include_root: bool):
        if include_root:
            yield root
        for f in root.Folders:
            if f.DefaultItemType != 0 or self._hidden(f):
                continue
            yield from self._mail_folders(f, True)

    def _cached_mail_folders(self, start, scope: str) -> list:
        """The folders a subfolders or store search looks in, from the kept
        walk; a folder gone since then means a fresh walk."""
        store = start.Store
        for attempt in (0, 1):
            tree = self._tree(store, refresh=attempt == 1)
            if scope == "store":
                chosen = [e for e in tree if e["mail"]]
            else:
                # Without the store's name, which may have changed since the walk.
                top = path_of(start).partition("/")[2]
                chosen = [e for e in tree if e["path"].partition("/")[2].startswith(top + "/" if top else "") and e["type"] == 0]
            try:
                folders = [self.session().GetFolderFromID(e["id"], store.StoreID) for e in chosen]
            except Exception:  # noqa: BLE001 - deleted or moved since the walk
                continue
            return folders if scope == "store" else [start] + folders
        return list(self._mail_folders(start, True)) if scope != "store" else \
            list(self._mail_folders(store.GetRootFolder(), False))

    def _names_of(self, address: str, given: tuple[str, ...] = ()) -> list[str]:
        """The names Outlook may show an address by: its lists have no more of
        the recipients than their names."""
        ns = self.session()
        found = [r["name"] for r in self._recent_recipients(ns)[0] or [] if (r["email"] or "").casefold() == address.casefold()]
        try:
            r = ns.CreateRecipient(address)
            if r.Resolve():
                found.insert(0, r.AddressEntry.Name)
        except Exception:  # noqa: BLE001 - offline, or nobody's
            pass
        names: dict[str, str] = {}
        for n in (*given, *found):
            if n and address.casefold() not in n.casefold():
                names.setdefault(n.casefold(), n)
        return list(names.values())

    def _shown_as(self, address: str, given: tuple[str, ...]) -> tuple[tuple[str, ...], dict[str, str]]:
        """The names to look for besides an address, and a note that tells them."""
        names = tuple(self._names_of(address, given))
        shown = ", ".join(repr(n) for n in names)
        return names, {"note": "Outlook for Windows lists the recipients of a message by name. " + (
            f"This looked for {shown} too: mail that went to them under another name is missing, and mail to a namesake is among it."
            if shown else "No name is known for this address, so only mail that shows the address itself was found: try the person's name.")}

    def search_messages(self, criteria, folder: str, scope: str, limit: int, offset: int = 0, preview: int = 0) -> dict[str, Any]:
        from dataclasses import replace
        from heapq import merge

        from ..search import dasl
        from . import whole_address
        if scope == "store":
            folders = self._cached_mail_folders(self._folder(folder), scope)
        else:
            start = self._mail_folder(folder, posts=True)
            folders = [start] if scope == "folder" else self._cached_mail_folders(start, scope)
        note = {}
        if whole_address(criteria.recipient):
            names, note = self._shown_as(criteria.recipient, criteria.names)
            criteria = replace(criteria, names=names)
        elif "@" in (criteria.recipient or ""):
            note = PART_OF_ADDRESS
        flt = "@SQL=" + dasl(criteria)
        found: list[list[tuple[str, dict[str, Any]]]] = []
        searched = total = 0
        for f in folders:
            try:
                table = f.GetTable(flt)
            except Exception as exc:  # noqa: BLE001
                raise OutlookError(f"Outlook refused the search in {path_of(f)!r}: {reason(exc)}") from None
            searched += 1
            here, rows = self._listed(table, 0, offset + limit, preview)
            total += here
            path, last, hits = path_of(f) if rows else "", "~", []
            for r in rows:
                last = r["received"] or last
                hits.append((last, {"id": r["id"], "folder": path, **r}))
            found.append(hits)
        # Each folder stays in Outlook's own order, which the times don't always
        # show (the hour the clocks go back): sorted by them, the same message
        # could be on two pages, and another on none.
        page = [r for _, r in merge(*found, key=lambda hit: hit[0], reverse=True)][offset:offset + limit]
        return {"folders_searched": searched, "total": total, "offset": offset, "count": len(page),
                "more": total > offset + len(page), **note, "messages": page}

    # -- threads that wait for an answer ----------------------------------
    @staticmethod
    def _addresses(entry) -> set[str]:
        """What mail to and from someone in the address book is addressed to, in
        small letters: Exchange's own address and theirs, aliases included."""
        out = set()
        for ask in (lambda: [entry.Address], lambda: [entry.GetExchangeUser().PrimarySmtpAddress],
                    lambda: [a[5:] for a in entry.GetExchangeUser().PropertyAccessor.GetProperty(PROPTAG + "800F101F")  # PR_EMS_AB_PROXY_ADDRESSES
                             if a[:5].casefold() == "smtp:"]):
            try:
                out |= {(a or "").casefold() for a in ask()}
            except Exception:  # noqa: BLE001 - not on Exchange, or not in the address book now
                pass
        return out - {""}

    def _user(self) -> tuple[set[str], set[str]]:
        """The addresses of the user's accounts, and the names they go by, in
        small letters."""
        addresses, names = set(), set()
        for a in self.session().Accounts:
            for what, ask in ((addresses, lambda: {a.SmtpAddress.casefold()}), (addresses, lambda: self._addresses(a.CurrentUser.AddressEntry)),
                              (names, lambda: {a.CurrentUser.Name.casefold()})):
                try:
                    what |= ask()
                except Exception:  # noqa: BLE001 - an account that is not signed in
                    pass
        return addresses - {""}, names - {""}

    def _owner(self, store) -> set[str]:
        """The addresses and the name, in small letters, of the person or team
        whose Exchange mailbox a store is. Nothing for a store that is none."""
        entry = self._mailbox_of(store)
        try:
            return (self._addresses(entry) | {entry.Name.casefold()}) - {""}
        except Exception:  # noqa: BLE001 - there is none, or it is out of reach
            return set()

    def _mailbox_of(self, store):
        """The entry in the address book of the Exchange mailbox a store is, hidden
        ones too; None for a store that is none, or out of reach."""
        try:
            id = store.PropertyAccessor.GetProperty(PROPTAG + "661B0102")  # PR_MAILBOX_OWNER_ENTRYID
            return self.session().GetAddressEntryFromID(bytes(id).hex().upper())
        except Exception:  # noqa: BLE001 - not on Exchange
            return None

    def unanswered(self, on: str, since: dt.datetime, now: dt.datetime, min_days: int, person: str | None, names: tuple[str, ...],
                   store: str | None, everything: bool, limit: int, offset: int, preview: int) -> dict[str, Any]:
        """All mail folders of the store are read, as an answer may have been
        moved or deleted, and those of the open data files, where it may have been
        filed. For another mailbox than the user's own, the user's Sent Items too:
        that is where Outlook keeps what is sent for it."""
        from .. import unanswered
        from . import whole_address
        s, own = self._store(store), self.session().DefaultStore
        note = {}
        if on == "others" and whole_address(person):
            names, note = self._shown_as(person, names)
        elif on == "others" and "@" in (person or ""):
            note = PART_OF_ADDRESS
        user, called = self._user()
        owner = self._owner(s)
        if owner and not owner & user:  # another's mailbox
            its, called = owner, set()
        else:
            its = user
        places = {"deleted": 3, "junk": 23, "aside": 20, "sent": 5}
        tops = [(place, f.FolderPath) for place, kind in places.items() if (f := self._own_folder(s, kind)) is not None]
        for last_try in (False, True):
            folders = [(f, place) for f in self._cached_mail_folders(s.GetRootFolder(), "store")
                       if (place := next((place for place, top in tops if (f.FolderPath + "\\").startswith(top + "\\")), "")) != "aside"]
            unread: list[str] = []

            def read(f, place: str, since=since, its=its, called=called, unread=unread) -> list:
                try:
                    return self._seen_in(f, place, since, its, called)
                except Exception:  # noqa: BLE001 - a folder the user has no right to, say
                    unread.append(path_of(f))
                    return []
            seen = [m for f, place in folders for m in read(f, place)]
            if folders and len(unread) == len(folders):
                raise OutlookError(f"Outlook refused to list the messages of every mail folder in {name_in_path(s.DisplayName)!r}.")
            for o in self._open_stores():
                if o.id == s.StoreID or o.why:
                    continue
                try:
                    if o.store.ExchangeStoreType == OL_NOT_EXCHANGE or (o.id == own.StoreID and s.ExchangeStoreType == OL_NOT_EXCHANGE):
                        elsewhere = [(f, "elsewhere") for f in self._cached_mail_folders(o.store.GetRootFolder(), "store")]
                    elif o.id == own.StoreID and (sent := self._own_folder(own, 5)) is not None:
                        elsewhere = [(sent, "for it")]
                    else:
                        continue
                    seen += [m for f, place in elsewhere for m in read(f, place)]
                except Exception:  # noqa: BLE001 - a data file that can't be read now
                    unread.append(name_in_path(o.name))
            look, not_checked = self._by_program(10)
            found, left = unanswered.waiting(seen, on, now, min_days, everything, person, names, look)
            page = found[offset:offset + limit]
            rows = self._last_ones(page, preview)
            if last_try or all(w.last.id in rows for w in page):  # else one was moved meanwhile
                break
        messages = unanswered.told([w for w in page if w.last.id in rows], rows, now)
        return {"waiting_on": on, "since": since.date().isoformat(), "total": len(found), "offset": offset, "count": len(messages),
                "more": len(found) > offset + len(page), **({"left_out": left} if left else {}), **note, **({"not_read": unread} if unread else {}),
                **({"not_checked": len(not_checked)} if not_checked else {}), "messages": messages}

    def _seen_in(self, f, place: str, since: dt.datetime, its: set[str], called: set[str]) -> list:
        """What unanswered.py needs of each message of a folder. `its` are the
        addresses of the mailbox, `called` the names of the user if it is theirs.
        The place is "sent" in its own Sent Items, "for it" in the user's when the
        mailbox is another's, "elsewhere" in another store."""
        from ..search import Criteria, dasl
        from ..unanswered import Seen, by_machine, from_mail_system
        from . import topic
        table = f.GetTable("@SQL=" + dasl(Criteria(since=since)))
        if not table.GetRowCount():
            return []
        table.Columns.RemoveAll()
        for c in SEEN.values():
            table.Columns.Add(c)
        out = []
        while not table.EndOfTable:
            got = table.GetArray(1000)
            if not got:
                break
            for values in got:
                m = dict(zip(SEEN, values))
                # All that Outlook has saved has a time: drafts and what was sent too, in a data file as well.
                kind, when = (m["class"] or "").casefold(), iso(m["when"])
                if when is None or not kind.startswith(("ipm.note", "ipm.schedule.", "report.")):
                    continue
                # Sent by a delegate, it is from the one they sent it for, of whom there may be only a name.
                sent_for = (m["for"] or "") not in ("", m["from"])
                smtp, address = ((m[f"for_{x}" if sent_for else x] or "").casefold() for x in ("smtp", "address"))
                author = {smtp, address, m["for"].casefold()} if sent_for else {smtp, address}
                email = smtp if "@" in smtp else address
                by = [{(m[x] or "").casefold() for x in who} - {""} for who in (("from", "smtp", "address"), ("for", "for_smtp", "for_address"))]
                if not sent_for:
                    by = [by[0] | by[1]]
                mine = place in ("sent", "for it") or not author.isdisjoint(its)
                if (m["flags"] or 0) & UNSENT:
                    kind, mine = "draft" if kind.startswith("ipm.note") else "other", True
                elif kind.startswith("report."):
                    kind = "undelivered" if kind.endswith(".ndr") else "other"
                elif kind.startswith("ipm.note.rules."):  # out of the office
                    kind = "automatic"
                elif kind.startswith("ipm.schedule."):
                    kind = "meeting"
                elif from_mail_system(email):
                    kind = "undelivered"
                else:
                    kind = "mail"
                to = [m["to"], m["cc"]]
                if mine and (_cut(m["to"]) or _cut(m["cc"])):
                    try:
                        item = self._item(m["id"])
                        to = [item.To, item.CC]
                    except Exception:  # noqa: BLE001 - it has just gone
                        pass
                to = _people(to[0]) + _people(to[1])
                if mine and kind == "mail" and to and all(who & (called | its) for who in to):  # a note of the user's to themself asks nothing
                    kind = "other"
                links = {("id", x) for x in (m["message"], m["answers"], *re.findall(r"<[^<>]+>", m["refs"] or "")) if x}
                # Without tracking, as in mail that is not on Exchange, the id is
                # made of the topic, and all mail with that subject has the same.
                if m["thread"] and m["tracked"]:
                    links.add(("thread", bytes(m["thread"])))
                replied = ""
                if m["verb"] in (102, 103):  # a time asked for by its number is in UTC
                    at = m["verb_time"]
                    replied = iso(dt.datetime(*at.timetuple()[:6], tzinfo=dt.timezone.utc).astimezone()) if iso(at) else when
                # What was sent as another mailbox gets its answers there. In mail
                # that is not on Exchange the user may have more addresses than
                # those of the accounts.
                exchange = sent_for or address.startswith("/o=")
                other = place == "elsewhere" or (mine and author.isdisjoint(its) and (place == "for it" or exchange))
                out.append(Seen(m["id"], when, links, kind, mine, place if place in ("deleted", "junk") else "elsewhere" if other else "", by, to,
                                True if m["to_me"] else False if m["cc_me"] else None,  # neither: through a group, or in Bcc
                                bool(m["list"]) or by_machine(email), replied, message_id=m["message"] or "",
                                topic=topic(m["topic"]).casefold(), loose=not m["tracked"] and bool(m["answers"] or m["refs"] or m["prefix"]), at=f))
        return out

    def _by_program(self, seconds: float):
        """A function that tells from a message's headers what sort of program
        sent it, if one did, and the ids of those it had no time for: each is a
        message to open, in a shared mailbox one that is read from the server, so
        after so many seconds it looks at no more."""
        from . import parse_headers
        until, not_checked = time.monotonic() + seconds, []

        def look(m) -> str | None:
            if time.monotonic() > until:
                not_checked.append(m.id)
                return None
            try:
                head = parse_headers(self._item(m.id).PropertyAccessor.GetProperty(PROPTAG + "007D001F"))  # PR_TRANSPORT_MESSAGE_HEADERS
            except Exception:  # noqa: BLE001 - from the same organization, or gone
                return None
            return head["by"]
        return look, not_checked

    def _last_ones(self, page: list, preview: int) -> dict[str, dict[str, Any]]:
        """The last message of each of these threads as a search tells it, by id;
        others from the same days may be among them."""
        from ..search import Criteria, dasl
        # Those up to a day apart in one folder are read together.
        together: list[list] = []
        for m in sorted((w.last for w in page), key=lambda m: (id(m.at), m.when)):
            time = dt.datetime.fromisoformat(m.when)
            if together and together[-1][0] is m.at and time - together[-1][2] <= dt.timedelta(days=1):
                together[-1][2] = time
            else:
                together.append([m.at, time, time])
        out = {}
        for f, first, last in together:
            table = f.GetTable("@SQL=" + dasl(Criteria(since=first, until=last + dt.timedelta(minutes=1))))  # whole minutes
            path = path_of(f)
            for r in self._listed(table, 0, table.GetRowCount(), preview)[1]:
                out[r["id"]] = {"id": r["id"], "folder": path, **r}
        return out

    # -- attachments ------------------------------------------------------
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool,
                        event: bool = False) -> dict[str, Any]:
        from . import replacing, target_path
        m = self._appointment(id) if event else self._item(id)
        count = m.Attachments.Count
        if index > count:
            raise OutlookError(f"The {'event' if event else 'message'} has {count} attachment(s); "
                               f"there is no number {index}.")
        a = m.Attachments.Item(index)
        if a.Type in (5, 6):  # an embedded Outlook item or an OLE object
            name = (a.DisplayName or "item") + (".msg" if a.Type == 5 else ".bin")
        else:
            name = a.FileName
        path = target_path(directory, name, overwrite)
        with replacing(path) as left:
            a.SaveAsFile(path)
        import os
        return {"path": path, "size": os.path.getsize(path), **left}

    def save_message(self, id: str, directory: str, fmt: str, overwrite: bool) -> dict[str, Any]:
        import os
        from . import replacing, target_path
        if fmt == "eml":
            raise OutlookError("Outlook for Windows cannot write .eml; save as msg (Outlook's own, "
                               "which it opens again) or pdf.")
        m = self._item(id)
        subject = (m.Subject or "").strip() or "message"
        path = target_path(directory, f"{subject}.{fmt}", overwrite)
        with replacing(path) as left:  # SaveAs over a file would ask or fail
            if fmt == "pdf":
                self._save_pdf(m, path)
            else:
                m.SaveAs(path, {"msg": 9, "html": 5, "txt": 0}[fmt])  # olMSGUnicode, olHTML, olTXT
        return {"path": path, "size": os.path.getsize(path), "format": fmt, **left}

    @staticmethod
    def _save_pdf(m, path: str) -> None:
        """Outlook's own HTML (with its From/To/Subject block) printed by Word."""
        import os
        import tempfile
        import pythoncom
        import win32com.client
        try:
            word = win32com.client.GetActiveObject("Word.Application")
            started = False
        except Exception:  # noqa: BLE001 - Word not running
            try:
                word = win32com.client.DispatchEx("Word.Application")
            except Exception:  # noqa: BLE001
                raise OutlookError("Saving as PDF needs Word, which is not installed; save as "
                                   "html or msg instead.") from None
            started = True
        with tempfile.TemporaryDirectory(prefix="ms-outlook-mcp-") as tmp:
            doc = None
            try:
                src = os.path.join(tmp, "message.htm")
                m.SaveAs(src, 5)
                doc = word.Documents.Open(src, False, True, False, Visible=False)  # ConfirmConversions, ReadOnly, AddToRecent
                doc.ExportAsFixedFormat(path, 17)  # wdExportFormatPDF
            finally:
                try:
                    if doc is not None:
                        doc.Close(0)  # wdDoNotSaveChanges
                finally:
                    if started:  # else it stays, hidden
                        with contextlib.suppress(Exception):  # it would hide what went wrong
                            word.Quit(0)
                    del doc, word
                    pythoncom.CoFreeUnusedLibraries()

    def message_file_text(self, path: str) -> str:
        """The text of a saved .msg: Outlook opens it without showing it."""
        m = self.session().OpenSharedItem(path)
        try:
            head = []
            sender = getattr(m, "SenderName", "") or ""
            address = self._smtp(getattr(m, "Sender", None), getattr(m, "SenderEmailAddress", ""))
            if address:
                sender += f" <{address}>"
            for label, value in (("From", sender), ("To", getattr(m, "To", "")),
                                 ("Cc", getattr(m, "CC", "")), ("Date", iso(getattr(m, "SentOn", None))),
                                 ("Subject", m.Subject)):
                if value:
                    head.append(f"{label}: {value}")
            names = [m.Attachments.Item(i).FileName or m.Attachments.Item(i).DisplayName
                     for i in range(1, m.Attachments.Count + 1)]
            if names:
                head.append("Attachments: " + ", ".join(names))
            return "\n".join(head) + "\n\n" + (m.Body or "").strip()
        finally:
            try:
                m.Close(1)  # olDiscard
            except Exception:  # noqa: BLE001
                pass
            del m

    # -- writing mail -----------------------------------------------------
    def _account(self, name: str):
        for a in self.session().Accounts:
            if name.casefold() in (str(a.DisplayName).casefold(), str(a.SmtpAddress).casefold()):
                return a
        raise OutlookError(f"No account named {name!r}. Accounts: "
                           + ", ".join(repr(str(a.SmtpAddress)) for a in self.session().Accounts))

    @staticmethod
    def _add_recipients(m, people: list[str], kind: int) -> None:
        from . import parse_recipient
        for text in people:
            name, address = parse_recipient(text)
            r = m.Recipients.Add(address)
            r.Type = kind

    def _add_more(self, m, people: list[str], kind: int) -> list[str]:
        """Add people to a draft's own; a note for each who is on it already,
        and Outlook would put there twice."""
        from . import FIELDS, already_on, fitting, parse_recipient, person_key
        there: list[dict[str, Any]] = []
        fields, notes = [], []
        for r in m.Recipients:
            if not r.Resolved:  # given in the same call
                r.Resolve()
            if r.Type in (1, 2, 3):
                there.append(self._person(r))
                fields.append(FIELDS[r.Type - 1])
        for text in people:
            at = next(iter(fitting(text, there, part=False)), None)
            if at is None:
                r = m.Recipients.Add(parse_recipient(text)[1])
                r.Type = kind
                r.Resolve()
                person = self._person(r)
                at = next((i for i, x in enumerate(there) if person_key(x) == person_key(person)), None)
                if at is None:
                    there.append(person)
                    fields.append(FIELDS[kind - 1])
                    continue
                r.Delete()
            notes.append(already_on(there[at], fields[at]))
        return notes

    def _people_on(self, m) -> dict[str, list[str]]:
        """Who is in To, Cc and Bcc, with the address Outlook found for each: the
        name alone does not show that it took another Dana."""
        from . import FIELDS, as_recipient
        out: dict[str, list[str]] = {field: [] for field in FIELDS}
        for r in m.Recipients:
            if r.Type in (1, 2, 3):
                person = self._person(r)
                out[FIELDS[r.Type - 1]].append(as_recipient(person["name"], person["email"]))
        return out

    def _from_whom(self, m, who: dict[str, Any] | None) -> dict[str, str]:
        """The `from` of an answer about a draft, `who` being what `_written_for`
        says; and `account`, where one of the user's other accounts sends it for
        someone else."""
        from . import as_recipient
        if who is None:
            try:
                acct = m.SendUsingAccount or self._first_account()
                who = {"name": str(acct.DisplayName), "email": str(acct.SmtpAddress)}
            except Exception:  # noqa: BLE001 - Outlook has no account
                return {}
        return {"from": as_recipient(who["name"], who["email"]), **({"account": who["account"]} if "account" in who else {})}

    @staticmethod
    def _save(m, attachments: list[str]) -> list[str]:
        """Attach, look everyone up, and save. Who was not found."""
        for path in attachments:
            m.Attachments.Add(path)
        unresolved = [r.Name for r in m.Recipients if not r.Resolved and not r.Resolve()]
        m.Save()
        return unresolved

    def _saved(self, m, unresolved: list[str]) -> dict[str, Any]:
        """The answer about a draft that was just saved. An error now would read as
        if it was not, and the same call again would make another."""
        out = {"id": m.EntryID, "sent": False}
        try:
            out |= {"folder": path_of(m.Parent), "subject": m.Subject, **self._from_whom(m, self._written_for(m)),
                    **self._people_on(m), "attachments": m.Attachments.Count, **self._send_options(m)}
        except Exception as exc:  # noqa: BLE001 - told
            out["note"] = f"The draft is saved, but Outlook did not tell what is in it ({unexpected(exc)}). Read it with outlook_get_message."
        if unresolved:
            out["unresolved"] = unresolved
        return out

    def _finish(self, m, attachments: list[str]) -> dict[str, Any]:
        return self._saved(m, self._save(m, attachments))

    @staticmethod
    @contextlib.contextmanager
    def _new(m):
        """A new message that fails on the way is dropped: Outlook would keep it,
        never saved, in a window that nobody sees. The text of a forwarded
        invitation has it saved before the rest: that one goes to Deleted Items."""
        try:
            yield
        except Exception:
            with contextlib.suppress(Exception):
                m.Close(1)  # olDiscard
            with contextlib.suppress(Exception):
                if m.EntryID:
                    m.Delete()
            raise

    NO_DATE = dt.datetime(4501, 1, 1)  # Outlook's "none" for a date
    SENSITIVITY = ("normal", "personal", "private", "confidential")

    def _options(self, m, p) -> list[str]:
        changed = []
        if p.send_at is not None:
            m.DeferredDeliveryTime = com_time(p.send_at)
            changed.append("send_at")
        if getattr(p, "cancel_delay", False):
            m.DeferredDeliveryTime = com_time(self.NO_DATE)
            changed.append("send_at")
        if p.read_receipt is not None:
            m.ReadReceiptRequested = p.read_receipt
            changed.append("read_receipt")
        if p.delivery_receipt is not None:
            m.OriginatorDeliveryReportRequested = p.delivery_receipt
            changed.append("delivery_receipt")
        if p.sensitivity:
            m.Sensitivity = self.SENSITIVITY.index(p.sensitivity)
            changed.append("sensitivity")
        return changed

    def _send_options(self, m) -> dict[str, Any]:
        out: dict[str, Any] = {}
        try:
            when = m.DeferredDeliveryTime
            if when is not None and when.year < 4500:
                out["send_at"] = iso(when)
            if m.ReadReceiptRequested:
                out["read_receipt"] = True
            if m.OriginatorDeliveryReportRequested:
                out["delivery_receipt"] = True
            if m.Sensitivity:
                out["sensitivity"] = self.SENSITIVITY[m.Sensitivity]
        except Exception:  # noqa: BLE001 - not a mail item
            pass
        return out

    def _first_account(self):
        """The account of the default store (Outlook's default for new mail)."""
        ns = self.session()
        try:
            default = ns.DefaultStore.StoreID
            for a in ns.Accounts:
                try:
                    if a.DeliveryStore.StoreID == default:
                        return a
                except Exception:  # noqa: BLE001
                    continue
            return ns.Accounts.Item(1)
        except Exception:  # noqa: BLE001
            return None

    def _account_of(self, m):
        """The account whose mailbox holds item `m`."""
        try:
            store = m.Parent.Store.StoreID
            for a in self.session().Accounts:
                try:
                    if a.DeliveryStore.StoreID == store:
                        return a
                except Exception:  # noqa: BLE001
                    continue
        except Exception:  # noqa: BLE001
            pass
        return self._first_account()

    def _named_signature(self, name: str) -> tuple[str, list[str]]:
        """A signature's HTML, from its .htm file (else its .txt), and notes;
        an empty line above it."""
        from . import EMPTY_LINE, as_signature
        html, notes = self._signature_body(name)
        return EMPTY_LINE + as_signature(html), notes

    def _signatures_html(self) -> list[str]:
        """Every signature Outlook has, for finding one in a draft: with its
        pictures, which the draft has too when Outlook added it."""
        from . import body_of, text_to_html
        out = []
        for name in self.list_signatures()["signatures"]:
            try:
                sig = self._read_signature(name)
                out.append(body_of(sig["html"]) if "html" in sig else text_to_html(sig["text"]))
            except Exception:  # noqa: BLE001 - a file that can't be read
                continue
        return out

    def _signature_body(self, name: str) -> tuple[str, list[str]]:
        from . import body_of, text_to_html
        sig = self.get_signature(name)
        if "html" in sig:
            html = body_of(sig["html"])
            notes = []
            if "<img" in html.lower() or "<v:imagedata" in html.lower():
                notes.append("The signature's pictures were left out (they are files beside it); "
                             "\"default\" lets Outlook add the signature with its pictures.")
                html = re.sub(r"<img[^>]*>", "", html, flags=re.IGNORECASE)
            return html, notes
        return text_to_html(sig["text"]), []

    def _profile_signature(self, account, reply: bool) -> str | None:
        """The signature an account's profile settings name for new messages
        or for replies and forwards (where Outlook keeps it when signatures
        do not roam with Microsoft 365, as with Exchange on-premises)."""
        import winreg
        try:
            profile = self.session().CurrentProfileName
            names = {str(account.SmtpAddress).casefold(), str(account.DisplayName).casefold()}
        except Exception:  # noqa: BLE001
            return None
        base = (r"Software\Microsoft\Office\16.0\Outlook\Profiles" + "\\" + profile
                + r"\9375CFF0413111d3B88A00104B2A6676")
        want = "Reply-Forward Signature" if reply else "New Signature"
        try:
            k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base)
        except OSError:
            return None
        for i in range(winreg.QueryInfoKey(k)[0]):
            try:
                s = winreg.OpenKey(k, winreg.EnumKey(k, i))
                name = winreg.QueryValueEx(s, "Account Name")[0]
                name = name.decode("utf-16-le") if isinstance(name, bytes) else str(name)
                if name.rstrip("\0").casefold() not in names:
                    continue
                v = winreg.QueryValueEx(s, want)[0]
            except OSError:
                continue
            v = v.decode("utf-16-le") if isinstance(v, bytes) else str(v)
            return v.rstrip("\0") or None
        return None

    def _default_signature(self, m, account, reply: bool) -> tuple[str | None, list[str]]:
        """Put the account's default signature in. Outlook's own insertion
        first (it knows signatures that roam with Microsoft 365); else the
        signature the profile names. Returns HTML to add ourselves (None when
        Outlook added it) and notes."""
        if self._html(m) is not None and self._outlook_signature(m):
            return None, []
        name = self._profile_signature(account, reply) if account is not None else None
        if name:
            return self._named_signature(name)
        return "", [("Outlook has no reply signature for this account" if reply else
                     "Outlook has no default signature for this account") + "; none was added."]

    def _outlook_signature(self, m) -> bool:
        """Let Outlook put its own signature in: creating the item's inspector
        (never shown) adds the account's default one. Whether one was added:
        an empty one, or the one in the message a reply quotes, is none."""
        from . import signature_added
        before = m.HTMLBody or ""
        m.GetInspector  # noqa: B018 - the property get is what adds it
        return signature_added(before, m.HTMLBody or "")

    @staticmethod
    def _html(item) -> str | None:
        """An item's HTML; None for invitations and cancellations, of which
        Outlook gives none: the property isn't there (an AttributeError). A COM
        error is something else, a refused prompt or a lost connection."""
        try:
            return item.HTMLBody or ""
        except AttributeError:
            return None

    def _write_above(self, item, fragment: str) -> None:
        """Put HTML above the text of a forwarded invitation, which only the
        editor of its (never shown) window can change. That has no way to take
        HTML, so a new message, never saved, lays it out."""
        from . import _text_lines, with_body
        before, window, why, left = item.Body, None, "", "no draft was made"
        page = self.app().CreateItem(0)
        try:
            # _template opens the page's editor. The user's default signature, if any,
            # is put in then, and goes with the text that is replaced here.
            page.HTMLBody = with_body(self._template(page), fragment)
            window = item.GetInspector
            window.WordEditor.Range(0, 0).FormattedText = page.GetInspector.WordEditor.Content.FormattedText
            window.Close(0)  # olSave: only then does the item have what its editor has
            if item.Body != before or not any(x.strip() for x in _text_lines(fragment)[0]):
                return  # of a picture alone, `Body` shows nothing
        except Exception as exc:  # noqa: BLE001 - told below, once nothing is left of the draft
            why = f" ({unexpected(exc)})"
            if window is not None:
                with contextlib.suppress(Exception):  # closed already
                    window.Close(1)  # olDiscard
        finally:
            with contextlib.suppress(Exception):
                page.Close(1)
        with contextlib.suppress(Exception):
            if item.EntryID:  # saved
                left = "the draft without it is still in Drafts"
                item.Delete()
                left = "the draft without it is in Deleted Items"
        raise OutlookError(f"Outlook did not take the text above the invitation{why}; {left}. "
                           "Forward it without `body` and `signature`, and the user can write the text in Outlook.")

    @staticmethod
    def _template(m) -> str:
        """Outlook's own HTML for a new item: its styles carry the user's compose
        font, which bare HTML lacks (Outlook then shows Times New Roman).
        Creating the inspector (never shown) makes Outlook write it."""
        m.GetInspector  # noqa: B018
        return m.HTMLBody or ""

    def _mailbox(self, who: str) -> tuple[str, str] | None:
        """The name and address of the Exchange mailbox (or group) someone means by
        a name or an address. One open here may be hidden from the address book,
        and Outlook then takes a name that begins the same: its own name wins."""
        from . import is_address
        ns, entry = self.session(), None
        for _ in range(2):
            r = ns.CreateRecipient(who if entry is None else entry.Address)
            entry = r.AddressEntry if r.Resolve() else None
            if entry is None or entry.Type == "EX" or not is_address(entry.Address):
                break  # else a contact of the user's: whose address is it?
        found = entry if entry is not None and entry.Type == "EX" else None
        if not is_address(who) and (found is None or str(found.Name).casefold() != who.casefold()):
            for s in ns.Stores:
                try:
                    same = str(s.DisplayName).casefold() == who.casefold()
                except Exception:  # noqa: BLE001 - one that can't be opened now
                    continue
                if same and (its := self._mailbox_of(s)) is not None:
                    found = its
        address = self._smtp(found) if found is not None else None
        return (found.Name, address) if is_address(address) else None

    def _sender(self, who: str) -> tuple[Any, str, str | None]:
        """What makes a draft one from `who`: one of the user's accounts, or the
        address of the mailbox to send for; and a note. Outlook takes any words
        for the latter, and once it is sent only a report says they were wrong."""
        from . import parse_recipient, whole_address
        who = parse_recipient(who)[1]
        if who.casefold() == "me":
            return None, "", None
        accounts = list(self.session().Accounts)
        for a in accounts:
            if who.casefold() in (str(a.DisplayName).casefold(), str(a.SmtpAddress).casefold()):
                return a, "", None
        if found := self._mailbox(who):
            for a in accounts:  # by another name or address of theirs
                if str(a.SmtpAddress).casefold() == found[1].casefold():
                    return a, "", None
            return None, found[1], (None if who.casefold() in (str(found[0]).casefold(), found[1].casefold()) else
                                    f"Outlook took {who!r} as {found[0]} <{found[1]}>: make sure that is the mailbox the user means.")
        if whole_address(who):
            return None, who, (f"Outlook does not know {who} as an Exchange mailbox, as when the address book hides it. "
                               "The draft is from it all the same; have the user check the address.")
        raise OutlookError(f"Outlook knows no Exchange mailbox {who!r}, or more than one. Give its address "
                           "(outlook_find_people lists who matches). Nothing was made or changed.")

    def writes_for(self, who: str | None, account: str | None) -> dict[str, Any]:
        """Whom drafts would be from, before any is made."""
        from . import as_recipient
        acct, address, note = self._sender(who or "me")
        if acct is None and not address:
            acct = self._account(account) if account else self._first_account()
            if acct is None:
                return {}
        name, address = (acct.DisplayName, acct.SmtpAddress) if acct is not None else (self._mailbox(address) or (address, address))
        return {"from": as_recipient(name, address), **({"notes": [note]} if note else {})}

    def _write_for(self, m, sender: tuple[Any, str, str | None], left: str = "; no draft was made") -> None:
        """Make a draft one from whom `_sender` found."""
        acct, address, _ = sender
        if acct is not None:
            self._send_from(m, acct, left)
        if not address and not str(m.MessageClass).startswith("IPM.Note"):
            return  # a forwarded invitation: it is the user's, and has no such property
        try:
            m.SentOnBehalfOfName = address
            now = m.SentOnBehalfOfName or ""
        except Exception as exc:  # noqa: BLE001 - a forwarded invitation, again
            raise OutlookError(f"Outlook lets programs choose no sender for this message ({reason(exc)}){left}. "
                               "Leave out `from_mailbox`, and the user can choose it in Outlook, under From.") from exc
        if now.casefold() != address.casefold():
            raise OutlookError(f"Outlook did not take {address!r} as the sender{left}.")

    def _written_for(self, m) -> dict[str, Any] | None:
        """Whom an unsent message is from, unless that is the user, through the
        default account. A reply to a message in a shared mailbox is that
        mailbox's from the start."""
        try:
            name = m.SentOnBehalfOfName or ""
        except Exception:  # noqa: BLE001 - a forwarded invitation
            name = ""
        try:
            first, acct = self._first_account(), m.SendUsingAccount
            own = str(first.SmtpAddress).casefold() if first is not None else None
            other = acct is not None and own is not None and str(acct.SmtpAddress).casefold() != own
        except Exception:  # noqa: BLE001 - nothing to tell apart
            own, other = None, False
        out: dict[str, Any] | None = None
        if name:
            out = {"name": name, "email": None}
            try:
                found = self._mailbox(name)
            except Exception:  # noqa: BLE001 - it is told as Outlook has it
                found = None
            if found and ("@" in name or name.startswith("/") or found[0].casefold() == name.casefold()):
                out = {"name": found[0], "email": found[1]}
            elif "@" in name:
                out["email"] = name
            if (out["email"] or "").casefold() == own:
                out = None
        if other:
            address = str(acct.SmtpAddress)
            out = {**out, "account": address} if out else {"name": str(acct.DisplayName), "email": address}
        return out

    @staticmethod
    def _send_from(m, acct, left: str = "; no draft was made") -> None:
        """Set the account a message goes out from, and check that it took:
        a plain property put is ignored without an error."""
        same, why = False, ""
        try:
            set_ref(m, "SendUsingAccount", acct)
            now = m.SendUsingAccount
            same = now is not None and all(str(getattr(now, x)).casefold() == str(getattr(acct, x)).casefold()
                                           for x in ("SmtpAddress", "DisplayName"))  # two can share an address
        except Exception as exc:  # noqa: BLE001 - Outlook's own words, below
            why = f" ({reason(exc)})"
        if not same:
            raise OutlookError(f"Outlook did not take {str(acct.SmtpAddress)!r} as the account to send from{why}{left}.")

    def create_draft(self, p) -> dict[str, Any]:
        from . import add_below, body_of, insert_html_on_top, text_to_html, with_body
        sender = self._sender(p.from_mailbox) if p.from_mailbox else None
        m = self.app().CreateItem(0)
        with self._new(m):
            if p.account:
                self._send_from(m, self._account(p.account))
            if sender:
                self._write_for(m, sender)
            m.Subject = p.subject
            body = p.body if p.body_format == "html" else text_to_html(p.body)
            whole = p.body_format == "html" and "<body" in body.lower()  # a document of the caller's own
            notes: list[str] = []
            sig = ""
            done = False
            if p.signature and p.signature.casefold() == "default":
                acct = (sender and sender[0]) or (self._account(p.account) if p.account else self._first_account())
                sig, notes = self._default_signature(m, acct, reply=False)
                if sig is None:  # Outlook added its own, in its template: our text goes above it
                    m.HTMLBody = insert_html_on_top(m.HTMLBody, body_of(body))
                    done = True
            elif p.signature:
                sig, notes = self._named_signature(p.signature)
            if not done:
                if whole:
                    m.HTMLBody = add_below(body, sig) if sig else body
                else:
                    m.HTMLBody = with_body(self._template(m), body + (sig or ""))
            m.Importance = {"low": 0, "normal": 1, "high": 2}[p.importance]
            self._add_recipients(m, p.to, 1)
            self._add_recipients(m, p.cc, 2)
            self._add_recipients(m, p.bcc, 3)
            self._options(m, p)
            out = self._finish(m, p.attachments)
            if sender and sender[2]:
                notes = [*notes, sender[2]]
            if notes:
                out["notes"] = notes
            return out

    def respond(self, p, how: str, to: list[str]) -> dict[str, Any]:
        from . import _image_sources, insert_html_on_top, person_key, text_to_html
        m = self._item(p.id)
        if not str(m.MessageClass).startswith("IPM.Note") and not str(m.MessageClass).startswith("IPM.Schedule"):
            raise OutlookError(f"Only messages can be replied to or forwarded, not {m.MessageClass}.")
        sender = self._sender(p.from_mailbox) if p.from_mailbox else None
        r = {"reply": m.Reply, "reply_all": m.ReplyAll, "forward": m.Forward}[how]()
        with self._new(r):
            if sender:
                self._write_for(r, sender)
            if to:
                self._add_recipients(r, to, 1)
            cc = getattr(p, "cc", None)
            if cc:
                self._add_recipients(r, cc, 2)
            fragment = (p.body if p.body_format == "html" else text_to_html(p.body)) if p.body else ""
            notes: list[str] = []
            if p.signature and p.signature.casefold() == "default":  # Outlook puts its own above the quote
                sig, notes = self._default_signature(r, (sender and sender[0]) or self._account_of(m), reply=True)
                fragment += sig or ""
            elif p.signature:
                sig, notes = self._named_signature(p.signature)
                fragment += sig
            html = self._html(r)
            if fragment and html is None:
                self._write_above(r, fragment)
                if _image_sources(fragment):
                    notes.append("Outlook keeps no linked pictures in a forwarded invitation: those in `body` are not in the draft.")
            elif fragment:
                r.HTMLBody = insert_html_on_top(html, fragment)
            out = self._finish(r, p.attachments)
            if sender and sender[2]:
                notes = [*notes, sender[2]]
            if how == "reply_all" and (its := self._written_for(r)) and (its["email"] or its["name"]).casefold() in {
                    person_key(self._person(x)) for x in r.Recipients}:
                notes = [*notes, f"{its['name']} is among the recipients too, as Outlook keeps it there, so it gets a copy of its own reply."]
            if notes:
                out["notes"] = notes
            return out

    def _draft(self, id: str):
        m = self._item(id)
        if bool(getattr(m, "Sent", True)) or not str(m.MessageClass).startswith(
                ("IPM.Note", "IPM.Schedule.Meeting.Request", "IPM.Schedule.Meeting.Canceled")):  # forwarded, of a meeting
            raise OutlookError("That item is not an unsent draft, so it was left alone.")
        return m

    def update_draft(self, p) -> dict[str, Any]:
        begun: list[bool] = []  # once the draft is being changed: whether all of it was saved before
        try:
            return self._change_draft(p, begun)
        except Exception as exc:
            if not begun:
                raise
            why = str(exc) if isinstance(exc, OutlookError) else unexpected(exc)
        # Out here the error is gone, and with it what still referred to the draft.
        raise OutlookError(f"{why.rstrip().rstrip('.')}. {self._take_back(p.id, begun[0])}")

    def _take_back(self, id: str, was_saved: bool) -> str:
        """Undo a change that failed halfway, and say so. Outlook keeps an item
        with its unsaved changes as long as a window or anything here refers to
        it, and the next change would save these too."""
        import gc
        try:
            m = self._item(id)
            if not m.Saved:
                if not was_saved:  # to drop ours is to drop theirs
                    return ("The draft had changes the user had not saved, so what was changed of it before that is not taken back: "
                            "it is in Outlook's window, not saved. Have the user look at the draft there first.")
                seen = self._in_sight(m.EntryID)
                m.Close(1)  # olDiscard; the window too
                m = None
                gc.collect()
                m = self._item(id)
                if seen:
                    m.Display(False)
            if m.Saved:
                return "Nothing was changed."
        except Exception:  # noqa: BLE001 - said below
            pass
        return "The draft may be changed in part, not saved: have the user look at it in Outlook before anything else is done with it."

    def _in_sight(self, id: str) -> bool:
        """Whether an item is open in a window the user has: Outlook makes one
        that is never shown for a program that writes."""
        import pythoncom
        import win32gui
        for window in self.app().Inspectors:
            try:
                if window.CurrentItem.EntryID == id and win32gui.IsWindowVisible(
                        window._oleobj_.QueryInterface(pythoncom.IID_IOleWindow).GetWindow()):
                    return True
            except Exception:  # noqa: BLE001 - one that is closing
                continue
        return False

    def _change_draft(self, p, begun: list[bool]) -> dict[str, Any]:
        from . import FIELDS, edit_html_text, moves, on_draft, rewrite, text_to_html, topic, with_body
        m = self._draft(p.id)
        document = self._html(m) if p.edits or p.body is not None else ""
        if document is None:
            raise OutlookError("Outlook gives programs no way to change the text of a forwarded invitation; nothing was "
                               "changed. Discard this draft and forward the invitation again with the new text.")
        changed: list[str] = []
        kept, note, notes = [], None, []
        names = {str(a.FileName).casefold(): a for a in m.Attachments}
        missing = [n for n in p.remove_attachments if n.casefold() not in names]
        if missing:
            raise OutlookError("The draft has no attachment named " + ", ".join(repr(n) for n in missing)
                               + "; nothing was changed. Its attachments: "
                               + (", ".join(repr(str(a.FileName)) for a in m.Attachments) or "none") + ".")
        sender = self._sender(p.from_mailbox) if p.from_mailbox else None
        people = [self._person(r) for r in m.Recipients] if p.remove_recipients else []
        off = sorted({n for who in p.remove_recipients for n in on_draft(who, people)})
        moved, add = moves(p, [people[n] for n in off])
        if p.edits:  # first, so a failed edit leaves the draft untouched
            html, counts = edit_html_text(document, p.edits, notes)
        if p.body is not None:
            new = p.body if p.body_format == "html" else text_to_html(p.body)
            # into the draft's own HTML, which keeps its styles (fonts)
            if p.whole:
                new = new if "<body" in new.lower() else with_body(document, new)
            else:
                # 22 bytes in a new message, 5 more for each reply or forward.
                try:
                    reply = len(m.ConversationIndex or "") > 44
                except Exception:  # noqa: BLE001 - not every store has one
                    reply = False
                subject = (m.Subject or "").strip()
                reply = reply or topic(subject) != subject
                new, kept, note = rewrite(document, new, self._signatures_html, reply)
        begun.append(bool(getattr(m, "Saved", True)))  # from here on, what fails is taken back
        if sender:
            self._write_for(m, sender, "")
            changed.append("from")
            notes += filter(None, [sender[2]])
        if p.subject is not None:
            m.Subject = p.subject
            changed.append("subject")
        gone = [m.Recipients.Item(n + 1) for n in off]
        other = {FIELDS[r.Type - 1] for r in gone} | set(moved.values())
        for i, field in moved.items():  # which leaves everyone in their place
            gone[i].Type = FIELDS.index(field) + 1
        for i in range(len(off) - 1, -1, -1):  # from the end, for the same
            if i not in moved:
                m.Recipients.Remove(off[i] + 1)
        for kind, field in enumerate(FIELDS, 1):
            people, more = getattr(p, field), add[field]
            if people is not None:
                for i in range(m.Recipients.Count, 0, -1):
                    if m.Recipients.Item(i).Type == kind:
                        m.Recipients.Remove(i)
                self._add_recipients(m, people, kind)
            there = self._add_more(m, more, kind) if more else []
            notes += there
            if people is not None or len(there) < len(more) or field in other:
                changed.append(field)
        if p.importance:
            m.Importance = {"low": 0, "normal": 1, "high": 2}[p.importance]
            changed.append("importance")
        if p.body is not None:
            m.HTMLBody = new
            changed.append("body")
        if p.edits:
            m.HTMLBody = html
            changed.append("body")
        changed += self._options(m, p)
        for name in p.remove_attachments:
            for i in range(m.Attachments.Count, 0, -1):
                if str(m.Attachments.Item(i).FileName).casefold() == name.casefold():
                    m.Attachments.Remove(i)
                    break
        if p.remove_attachments or p.attach:
            changed.append("attachments")
        unresolved = self._save(m, p.attach)
        begun.clear()  # it is saved, so nothing is taken back
        out = self._saved(m, unresolved)
        out["changed"] = changed
        if kept:
            out["kept"] = kept
        if note or notes:
            out["notes"] = [*filter(None, [note]), *notes]
        if p.edits:
            out["edits"] = counts
        return out

    def send_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        people = list(m.Recipients)
        if not people:
            raise OutlookError("The draft has no recipients; nothing was sent.")
        bad = [r.Name for r in people if not r.Resolved and not r.Resolve()]
        if bad:
            raise OutlookError("Outlook cannot resolve " + ", ".join(repr(b) for b in bad)
                               + "; nothing was sent. Fix the addresses in the draft first.")
        sender = self._written_for(m)
        out = {"sent": True, "subject": m.Subject, **self._from_whom(m, sender), **self._people_on(m), **self._send_options(m)}
        self._settle(m)
        m.Send()
        out["note"] = "Handed to Outlook; it leaves the Outbox at the next send/receive."
        if "send_at" in out:
            out["note"] = f"Handed to Outlook; delivery is delayed until {out['send_at']} (local time)."
        if sender and (sender["email"] or "").casefold() not in self._user()[0]:
            out["note"] += (f" Exchange refuses it if the user may not send for {sender['name']}: "
                            "an \"Undeliverable\" report then comes to the Inbox.")
        return out

    @staticmethod
    def _settle(m) -> None:
        """A draft whose (never shown) inspector was made, for Outlook's fonts or
        signature, is refused by Send ("The parameter is incorrect") until an
        inspector is closed with save; a saved draft gets no new signature."""
        try:
            m.GetInspector.Close(0)  # olSave
        except Exception:  # noqa: BLE001 - Send reports any real problem
            pass

    def discard_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        self._not_deleted(m)
        from . import NOT_FOUND_AGAIN
        subject, gone = m.Subject, Gone(self, 1)
        came = gone.delete(m, id)
        out = {"discarded": True, "subject": subject, **came, **gone.found()[id]}
        return out if out["new_id"] else {**out, "note": NOT_FOUND_AGAIN}

    # -- calendar ---------------------------------------------------------
    def _calendar(self, calendar: str | None, owner: str | None):
        ns = self.session()
        if owner:
            r = ns.CreateRecipient(owner)
            if not r.Resolve():
                raise OutlookError(f"Outlook cannot find {owner!r} in the address book.")
            try:
                f = ns.GetSharedDefaultFolder(r, OL_FOLDER_CALENDAR)
                path = f.FolderPath
            except Exception:  # noqa: BLE001
                path = ""
            if not path:
                # Without permission Outlook hands back an empty folder, not an error (Phase 0).
                raise OutlookError(f"No access to {r.Name}'s calendar. They can share it with "
                                   "you in Outlook (Calendar permissions), or use outlook_get_free_busy.")
            return f
        if calendar:
            f = self._folder(calendar)
            if f.DefaultItemType != 1:
                raise OutlookError(f"{path_of(f)!r} is not a calendar.")
            return f
        return ns.GetDefaultFolder(OL_FOLDER_CALENDAR)

    @staticmethod
    def _original_start(a):
        """When an occurrence of a series was first planned to start: its own
        start, unless it was moved (an exception), then the series knows."""
        if a.RecurrenceState == 3:  # olApptException
            rp = a.GetRecurrencePattern()
            for i in range(1, rp.Exceptions.Count + 1):
                ex = rp.Exceptions.Item(i)
                if not ex.Deleted and ex.AppointmentItem.Start == a.Start:
                    return ex.OriginalDate
        return a.Start

    @staticmethod
    def _event_folder(a):
        """The calendar an event is in; an occurrence's parent is its series."""
        return a.Parent.Parent if a.RecurrenceState in (2, 3) else a.Parent

    @classmethod
    def _event_id(cls, a) -> str:
        """An occurrence of a series: the series' id, "@" and the occurrence's
        first planned start; anything else: its own id."""
        if a.RecurrenceState in (2, 3):  # olApptOccurrence, olApptException
            return f"{a.EntryID}@{iso(cls._original_start(a))[:16]}"
        return a.EntryID

    @classmethod
    def _event_row(cls, a) -> dict[str, Any]:
        status = a.MeetingStatus
        row = {
            "id": cls._event_id(a),
            "subject": a.Subject,
            "start": iso(a.Start), "end": iso(a.End),
            "all_day": bool(a.AllDayEvent),
            "location": a.Location or None,
            "meeting": status != 0,
            "organizer": a.Organizer if status != 0 else None,
            "my_response": RESPONSES.get(a.ResponseStatus, str(a.ResponseStatus)) if status != 0 else None,
            "show_as": SHOW_AS.get(a.BusyStatus, str(a.BusyStatus)),
            "recurring": bool(a.IsRecurring),
            "cancelled": status in (5, 7),
            "categories": categories_of(a),
        }
        if a.RecurrenceState in (2, 3):
            row["series_id"] = a.EntryID
            if a.RecurrenceState == 3:
                row["changed_occurrence"] = True
        return row

    def list_events(self, start, end, calendar, owner, limit) -> dict[str, Any]:
        from ..search import utc
        f = self._calendar(calendar, owner)
        items = f.Items
        items.IncludeRecurrences = True
        items.Sort("[Start]")
        flt = (f'@SQL="urn:schemas:calendar:dtstart" < \'{utc(end)}\' '
               f'AND "urn:schemas:calendar:dtend" > \'{utc(start)}\'')
        found = items.Restrict(flt)
        events = []
        a = found.GetFirst()
        while a is not None and len(events) < limit:
            events.append(self._event_row(a))
            a = found.GetNext()
        out = {"calendar": path_of(f), "count": len(events), "more": a is not None, "events": events}
        used = sorted({c for e in events for c in e["categories"]}, key=str.casefold)
        if used:
            out["category_colors"] = self._category_colors(used)
        return out

    def _calendars(self) -> list[tuple[Any, bool]]:
        """(folder, is its store's default) for every calendar in the open
        stores: those at the top of a store and those inside a calendar.
        Deleted Items is left out."""
        out: list[tuple[Any, bool]] = []
        for s in self._stores():
            try:
                root = s.GetRootFolder()
            except Exception:  # noqa: BLE001 - a store that isn't reachable now
                continue
            own = self._own_folder(s, OL_FOLDER_CALENDAR)
            default = own.EntryID if own is not None else None
            bin_ = self._deleted_items(s)
            skip = bin_.EntryID if bin_ is not None else None

            def walk(folders):
                for f in folders:
                    try:
                        if f.EntryID == skip:
                            continue
                        if f.DefaultItemType == 1:  # olAppointmentItem
                            out.append((f, f.EntryID == default))
                            walk(f.Folders)
                    except Exception:  # noqa: BLE001 - a folder that can't be read
                        continue

            walk(root.Folders)
        return out

    def list_calendars(self) -> dict[str, Any]:
        cals = [{"path": path_of(f), "default": d} for f, d in self._calendars()]
        return {"count": len(cals), "calendars": cals}

    def search_events(self, p, since, until) -> dict[str, Any]:
        from ..search import Criteria, dasl, like, quote, utc
        # Outlook ignores filters on the description and the categories once
        # it expands occurrences (IncludeRecurrences), so the criteria go to
        # the stored items first. A series that matches is then listed
        # occurrence by occurrence: one pass over the dates' occurrences, in
        # order, keeping those of the matched series (renamed ones included).
        parts = []
        crit = dasl(Criteria(text=p.text, subject=p.subject, category=p.category))
        if crit:
            parts.append(crit)
        if p.location:
            parts.append(like("urn:schemas:calendar:location", p.location))
        flt = "@SQL=" + " AND ".join(parts)
        window = ("@SQL=" f'"urn:schemas:calendar:dtstart" < {quote(utc(until))} AND '
                  f'"urn:schemas:calendar:dtend" > {quote(utc(since))}')
        lo, hi = since.isoformat(timespec="seconds"), until.isoformat(timespec="seconds")
        folders = [self._calendar(p.calendar, None)] if p.calendar else [f for f, _ in self._calendars()]
        events, more = [], False
        for f in folders:
            path, rows, series = path_of(f), [], set()
            found = f.Items.Restrict(flt)
            a = found.GetFirst()
            while a is not None:
                if a.IsRecurring:
                    series.add(a.EntryID)
                else:
                    start, end = iso(a.Start) or "", iso(a.End) or ""
                    if start[:19] < hi and end[:19] > lo:
                        rows.append(self._event_row(a))
                a = found.GetNext()
            if series:
                occ = f.Items
                occ.IncludeRecurrences = True  # before the sort, or a series shows once
                occ.Sort("[Start]")
                each, n = occ.Restrict(window), 0
                o = each.GetFirst()
                while o is not None and n <= p.limit:  # in order: the first ones are the earliest
                    if o.IsRecurring and o.EntryID in series:
                        rows.append(self._event_row(o))
                        n += 1
                    o = each.GetNext()
            for row in rows:
                row["calendar"] = path
            events += rows
        events.sort(key=lambda e: e["start"] or "")
        more = more or len(events) > p.limit
        events = events[:p.limit]
        out = {"searched": [path_of(f) for f in folders], "since": iso(since), "until": iso(until),
               "count": len(events), "more": more, "events": events}
        used = sorted({c for e in events for c in e["categories"]}, key=str.casefold)
        if used:
            out["category_colors"] = self._category_colors(used)
        return out

    def _appointment(self, id: str):
        if "@" in id:  # one occurrence of a series (from outlook_list_events)
            series, _, when = id.partition("@")
            try:
                at = dt.datetime.fromisoformat(when)
            except ValueError:
                raise OutlookError(f"{id!r} is not an event id.") from None
            master = self._appointment(series)
            if not master.IsRecurring:
                raise OutlookError("That event is not a recurring series.")
            rp = master.GetRecurrencePattern()
            try:
                return rp.GetOccurrence(com_time(at))
            except Exception:  # noqa: BLE001 - COM: none planned then, or it was moved
                pass
            for i in range(1, rp.Exceptions.Count + 1):  # a moved occurrence
                ex = rp.Exceptions.Item(i)
                if not ex.Deleted and iso(ex.OriginalDate)[:16] == when[:16]:
                    return ex.AppointmentItem
            raise OutlookError(f"The series has no occurrence planned for {when} (it may have "
                               "been deleted). List the events again for current ids.")
        item = self._item(id)
        cls = str(item.MessageClass)
        if cls.startswith("IPM.Schedule.Meeting"):
            appt = item.GetAssociatedAppointment(True)
            if appt is None:
                raise OutlookError("That meeting message has no event in the calendar (it may be "
                                   "a cancellation or an answer).")
            return appt
        if not cls.startswith("IPM.Appointment"):
            raise OutlookError(f"That item is not an event ({cls}).")
        try:
            gone = self._in_deleted(item.Parent)
        except Exception:  # noqa: BLE001 - an item without a plain folder parent
            gone = False
        if gone:
            raise OutlookError("That event is in Deleted Items; nothing was done. "
                               "outlook_restore_event puts it back in a calendar.")
        return item

    @staticmethod
    def _entry_kind(r) -> str:
        """"unresolved" (no entry matches the text), "outside address" (a
        plain address, not in the address book), or "person" for the rest."""
        try:
            if not r.Resolved and not r.Resolve():
                return "unresolved"
            e = r.AddressEntry
            if e is None or e.AddressEntryUserType == 30:  # olSmtpAddressEntry: a one-off
                return "outside address"
        except Exception:  # noqa: BLE001
            return "unresolved"
        return "person"

    def _check_in_address_book(self, people: list[str]) -> None:
        """Refuse, before anything changes, attendees the address book doesn't have."""
        from . import parse_recipient
        bad = []
        for text in people:
            kind = self._entry_kind(self.session().CreateRecipient(parse_recipient(text)[1]))
            if kind != "person":
                bad.append(f"{text!r} ({kind})")
        if bad:
            raise OutlookError("Not in the address book: " + ", ".join(bad) + "; nothing was "
                               "changed. outlook_find_people looks people up; leave "
                               "address_book_only out to invite an outside address.")

    def _attendee(self, r, members: bool = True) -> dict[str, Any]:
        """One attendee: name, address, required/optional/room, and what is
        behind the address: a mailbox, room or group in the address book (a
        group with its member count), a contact, or an outside address Outlook
        only stores as text (what Ctrl+K would have turned into an entry)."""
        out = self._person(r)
        out["email"] = out["email"] or None  # "" for a name nothing matched
        out["type"] = {1: "required", 2: "optional", 3: "room"}.get(r.Type, str(r.Type))
        kind = self._entry_kind(r)
        if kind != "person":
            out["kind"] = kind
        else:
            e = r.AddressEntry
            out["kind"] = self._kind(e)
            if out["kind"] == "group" and members:
                try:
                    dl = e.GetExchangeDistributionList()
                    listing = dl.GetExchangeDistributionListMembers() if dl is not None else e.Members
                    out["members"] = listing.Count if listing is not None else None
                except Exception:  # noqa: BLE001 - members not readable
                    pass
        return out

    def get_event(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        from . import NO_HTML, cut, join_link
        a = self._appointment(id)
        out = self._event_row(a)
        if "@" not in id:
            out["id"] = id  # as given: a meeting message id stays one
        out["calendar"] = path_of(self._event_folder(a))
        attendees = []
        for r in a.Recipients:
            person = self._attendee(r)
            person["response"] = RESPONSES.get(r.MeetingResponseStatus, str(r.MeetingResponseStatus))
            attendees.append(person)
        out["attendees"] = attendees
        out["attachments"] = self._attachments(a, event=True)
        out["i_organize"] = a.MeetingStatus == 1 or (a.MeetingStatus != 0 and a.ResponseStatus == 1)
        out["invitations_sent"] = a.MeetingStatus == 1 and self._was_sent(a)
        out["reminder_minutes"] = a.ReminderMinutesBeforeStart if a.ReminderSet else -1
        out["private"] = a.Sensitivity == 2
        text, link = None, join_link(out["location"])
        if body != "none":
            text = a.Body
        elif not link:
            with contextlib.suppress(Exception):  # nobody asked for the text: only the link is looked for
                text = a.Body
        link = link or join_link(text)
        if link:
            out["join_link"] = link
        if out["categories"]:
            out["category_colors"] = self._category_colors(out["categories"])
        if a.IsRecurring:
            out["recurrence"] = self._recurrence_of(a)
        if body != "none":
            out.update(cut(text, max_chars))
            if body == "html":
                out["body_note"] = NO_HTML
        return out

    @staticmethod
    def _was_sent(a) -> bool:
        try:
            return bool(a.PropertyAccessor.GetProperty(PROP_FINVITED))
        except Exception:  # noqa: BLE001
            return False

    @staticmethod
    def _never_sent(a) -> bool:
        """Outlook says that no invitation of this meeting was sent, and no one
        answered one; a meeting made by another program may not say."""
        try:
            return a.PropertyAccessor.GetProperty(PROP_FINVITED) is False and not any(
                r.MeetingResponseStatus in (2, 3, 4) for r in a.Recipients)
        except Exception:  # noqa: BLE001
            return False

    def _apply_fields(self, a, p) -> None:
        if p.subject is not None:
            a.Subject = p.subject
        if p.all_day is not None:
            a.AllDayEvent = p.all_day
        if p.start is not None:
            a.Start = com_time(p.start)
        if p.end is not None:
            a.End = com_time(p.end)
        if p.location is not None:
            a.Location = p.location
        if p.body is not None:
            a.Body = p.body
        if p.show_as is not None:
            a.BusyStatus = {v: k for k, v in SHOW_AS.items()}[p.show_as]
        if p.reminder_minutes is not None:
            if p.reminder_minutes < 0:
                a.ReminderSet = False
            else:
                a.ReminderSet = True
                a.ReminderMinutesBeforeStart = p.reminder_minutes
        if p.categories is not None:
            set_categories_of(a, p.categories)
        if p.private is not None:
            a.Sensitivity = 2 if p.private else 0

    def _clocks(self, a) -> tuple[Any, Any]:
        """Two functions: from local time to the clock of the event's own time
        zone, and back. A pattern has its days and its time by that clock,
        everything else in Outlook is local: they differ for a series that was
        made in another time zone."""
        zones = self.app().TimeZones
        here, own = zones.CurrentTimeZone, None if a.AllDayEvent else a.StartTimeZone
        if own is None or own.ID == here.ID:
            return (lambda x: x.replace(tzinfo=None),) * 2
        own = zones.Item(own.ID)  # not the event's, see _afresh

        def turn(one, other):
            return lambda x: zones.ConvertTime(com_time(x.replace(tzinfo=None)), one, other).replace(tzinfo=None)
        return turn(here, own), turn(own, here)

    @staticmethod
    def _series_times(a, rp, p, was: dt.date, moves: bool, there, here) -> tuple[dt.time, int] | None:
        """The new time of day, by the series' own clock (_clocks), and length in
        minutes of a whole series, or None when they stay as they are. Everything Outlook would refuse, or do
        besides, is refused here, before anything changes. `moves`: a new
        pattern comes with it, so it may start on another date."""
        clock, length = rp.StartTime, int(rp.Duration)
        first = dt.datetime(was.year, was.month, was.day, clock.hour, clock.minute)
        if p.all_day is not None and p.all_day != bool(a.AllDayEvent):
            raise OutlookError("Outlook doesn't let a program turn a whole series into all-day events or back; "
                               "nothing was changed. Delete the series and create it anew.")
        start = there(com_time(p.start)) if p.start else first
        if start.date() != was and not moves:
            raise OutlookError(f"For a whole series only the time of day can change, so `start` keeps the date the series "
                               f"starts on, {here(first):%Y-%m-%d}; nothing was changed. To move one occurrence, use its own id; for "
                               "other days, or another first date, say in `recurrence` how it repeats.")
        end = there(com_time(p.end)) if p.end else start + dt.timedelta(minutes=length)
        minutes = int((end - start).total_seconds() // 60)
        if minutes != length and not 0 < minutes <= max(1440, length):  # one without a length keeps none
            raise OutlookError(f"`end` must be after `start` and within a day of it. The series starts "
                               f"{here(start):%Y-%m-%dT%H:%M}; nothing was changed.")
        if (start.time(), minutes) == (first.time(), length):
            return None
        if a.AllDayEvent:
            raise OutlookError("This is a series of all-day events: its time can't be changed; nothing was changed.")
        return start.time(), minutes

    def _series_change(self, a, p) -> dict[str, Any] | None:
        """What changes in a series' pattern, or None if nothing does. All
        that can be refused is refused here, before anything changes."""
        from ..recurrence import planned
        rp, r = a.GetRecurrencePattern(), p.recurrence
        there, here = self._clocks(a)
        now, was = self._rhythm(rp), _day(rp.PatternStartDate)
        rhythm, first = None, was
        asked = there(com_time(p.start)).date() if p.start else was
        moves = bool(r and r.new_days and asked != was)
        begins = next(planned(was, **now)) if r else None  # a pattern may start on a day it doesn't have
        if r and r.new_days:
            rhythm = self._new_rhythm(r, asked if p.start else begins, now, moves)
            first = next(planned(asked, **{**rhythm, "interval": 1}))
            if first == was and rhythm == now:  # the pattern it has, said again
                rhythm = None
        times = self._series_times(a, rp, p, was, moves, there, here)
        ends = None if rp.NoEndDate else _day(rp.PatternEndDate)
        end = None
        if r and (r.count or r.until or r.no_end):
            begins = first if rhythm else begins
            if r.until and r.until < begins:
                raise OutlookError(f"`until` is before the series' first day, {begins}; nothing was changed. outlook_delete_event "
                                   "removes a whole series, and outlook_cancel_meeting one whose invitations were sent.")
            same = ends is None if r.no_end else ends is not None and (r.until == ends or r.count == rp.Occurrences)
            if rhythm or not same:
                end = {"count": r.count, "until": r.until}
        elif rhythm and ends:
            raise OutlookError(f"The series ends on {ends}, after {rp.Occurrences} times. With other days, say where it ends "
                               "now: `until`, `count` or `no_end` in `recurrence`. Nothing was changed.")
        elif rhythm:
            end = {"count": None, "until": None}
        if not (rhythm or times or end):
            return None
        kept, faults = [], []
        clock = dt.time(rp.StartTime.hour, rp.StartTime.minute)
        if rp.Exceptions.Count:
            changed, last = self._changed_ones(a, rp, there), ends
            changed += self._hidden_deleted(rp, now, was, ends, changed, lambda d: here(dt.datetime.combine(d, clock)))
            pattern, far = dict(rhythm or now), max((d for one in changed for d in (one["day"], one["to"])), default=first)
            beyond = end and ends and far > ends and not (end["until"] and end["until"] <= ends)  # moved past the end, which is further on now
            if rhythm:
                pattern["week"] = self._week_start()
            elif beyond or end and end["count"]:  # its days are looked at, so they have to be known
                pattern["week"] = self._week_start_of(rp, now, was, ends, {one["day"] for one in changed}, lambda d: here(dt.datetime.combine(d, clock)))
            if end:
                if end["count"]:  # Outlook would add one for each that was deleted
                    end["until"] = next(itertools.islice(planned(first, **pattern), end["count"] - 1, None), None)
                    if end["until"] is None:
                        raise OutlookError(f"The calendar ends before that pattern has come {end['count']} times; nothing was changed.")
                last = end["until"]
            kept = [one for one in changed if last is None or min(one["day"], one["to"]) <= last]
            on: set[dt.date] = set()
            if (rhythm or beyond) and kept:  # the days of the new pattern, as far as the changed ones go
                on = set(itertools.takewhile(lambda d: d <= min(far, last or far), planned(first, **pattern)))
            others = on - {one["day"] for one in kept}  # those that were changed too made room before
            for one in kept:
                if one.get("gone"):  # it can't be read, which is said already
                    continue
                low, high = sorted((one["day"], one["to"]))
                if last and one["day"] > last:
                    one["gone"], one["why"] = True, [f"it was moved to {one['to']}, but its own day is after the new end"]
                elif rhythm and one["day"] not in on:  # a deleted one is off the calendar all the same
                    one["gone"], one["why"] = True, [] if one["deleted"] else ["the new pattern has nothing on that day"]
                elif any(low <= d <= high for d in others):
                    one["gone"], one["why"] = True, [f"it was moved to {one['to']}, on or past another day of the new pattern"]
            faults = [one for one in kept if one["why"]]
            if faults and not p.reset_changed_occurrences:
                today = dt.date.today()
                faults.sort(key=lambda one: (one["day"] < today, one["day"]))
                said = "; ".join(f"{one['day']} ({'deleted' if one['deleted'] else 'changed'}): {', '.join(one['why'])}" for one in faults[:10])
                raise OutlookError(f"{len(faults)} occurrence(s) of this series were moved, changed or deleted and can't be kept as they are: "
                                   f"{said}{'; and others' if len(faults) > 10 else ''}. Nothing was changed. If the user agrees, make the "
                                   "call again with reset_changed_occurrences true: the others are kept.")
        clock = times[0] if times else clock
        return {"rhythm": rhythm, "first": first, "times": times, "end": end, "kept": kept,
                "at": lambda day: here(dt.datetime.combine(day, clock))}

    def _week_start(self) -> str:
        """The first day of the week in Outlook's options, which a new pattern
        takes. An event that is never saved tells it: from a Sunday on, how many
        days are left in its week."""
        a = self.app().CreateItem(1)
        a.Start = com_time(dt.datetime(2027, 1, 10, 9))
        rp = a.GetRecurrencePattern()
        rp.RecurrenceType, rp.DayOfWeekMask, rp.Interval = 1, 127, 2
        rp.PatternEndDate = com_time(dt.date(2027, 1, 16))
        return WEEK[(WEEK.index("sun") + rp.Occurrences) % 7]

    def _week_start_of(self, rp, now: dict[str, Any], was: dt.date, ends: dt.date | None, changed: set[dt.date], at) -> str:
        """The first day of the week a series was made with, which it keeps.
        Outlook doesn't tell it, only which days the series has."""
        from ..recurrence import planned
        if now["every"] != "week" or now["interval"] == 1 or len(now["days"]) == 1:
            return "sun"  # any gives the same
        own = self._week_start()
        for week in (own, *(d for d in WEEK if d != own)):
            days = itertools.takewhile(lambda d: ends is None or d <= ends, planned(was, **now, week=week))
            days = (d for d in itertools.islice(days, len(changed) + 14) if d not in changed)
            if all(self._has(rp, at(d)) for d in itertools.islice(days, 2 * len(now["days"]))):
                return week
        raise OutlookError("The days of this series could not be worked out, and its changed occurrences would be lost; "
                           "nothing was changed. Change the series in Outlook.")

    @staticmethod
    def _has(rp, when: dt.datetime) -> bool:
        """Whether a series has an occurrence that starts then. Any other error
        than that it has none is raised: a busy Outlook deletes nothing."""
        try:
            rp.GetOccurrence(com_time(when))
            return True
        except Exception as exc:  # noqa: BLE001
            if (getattr(exc, "excepinfo", None) or [None])[-1] != NOT_THERE:
                raise
            return False

    @staticmethod
    def _exceptions(rp, there) -> list[tuple[dt.date, Any]]:
        """The occurrences that were moved, changed or deleted, each once, with
        the day it had. One that was moved past another changed one is in
        Outlook's list twice: as deleted too."""
        found = [(ex.Deleted, ex) for ex in map(rp.Exceptions.Item, range(1, rp.Exceptions.Count + 1))]
        found = [(gone, _day(ex.OriginalDate) if gone else there(ex.OriginalDate).date(), ex) for gone, ex in found]
        changed = {day for gone, day, _ in found if not gone}
        return [(day, ex) for gone, day, ex in found if not (gone and day in changed)]

    # What one occurrence may have of its own and can be given again, in this
    # order: whole days change the times, and the minutes turn a reminder on.
    OWN = ("AllDayEvent", "Start", "Duration", "Subject", "Location", "BusyStatus", "Importance", "ReminderMinutesBeforeStart", "ReminderSet")

    def _changed_ones(self, a, rp, there) -> list[dict[str, Any]]:
        """The occurrences that were moved, changed or deleted, with what each
        has of its own: any change of the pattern makes Outlook drop them all.
        `why` says what can't be given again, `answers` who answered for that
        day in another way than for the series."""
        def people(x):
            return sorted((str(r.Name), r.Type) for r in x.Recipients)

        def files(x):
            return sorted(f["name"] for f in self._attachments(x, event=True))

        def answers(x):
            known = {2: "tentative", 3: "accepted", 4: "declined"}
            return {(str(r.Name), known[r.MeetingResponseStatus]) for r in x.Recipients if r.MeetingResponseStatus in known}

        out, series = [], {n: getattr(a, n) for n in self.OWN if n not in ("Start", "Duration")}
        text, who, has, said = (a.Body or "").strip(), people(a), files(a), answers(a)
        for day, ex in self._exceptions(rp, there):
            one = {"day": day, "to": day, "deleted": bool(ex.Deleted), "own": {}, "why": [], "answers": []}
            out.append(one)
            if ex.Deleted:
                continue
            try:
                o = ex.AppointmentItem
                own = {n: getattr(o, n) for n in series if getattr(o, n) != series[n]}
                if o.Start != ex.OriginalDate:
                    own["Start"], own["Duration"], one["to"] = o.Start, o.Duration, there(o.Start).date()
                elif int(o.Duration) != int(rp.Duration):
                    own["Duration"] = o.Duration
                if "ReminderMinutesBeforeStart" in own:  # these turn it on
                    own["ReminderSet"] = o.ReminderSet
                if (o.Body or "").strip() != text:
                    own["Body"] = o.Body or ""
                    one["why"].append("it has its own description, which would come back as plain text")
                if files(o) != has:
                    one["why"].append("it has its own attachments")
                if people(o) != who:
                    one["why"].append("it has its own attendees")
                one["own"] = {n: own[n] for n in (*self.OWN, "Body") if n in own}
                one["answers"] = [f"{name} {answer}" for name, answer in sorted(answers(o) - said)]
            except Exception as exc:  # noqa: BLE001 - one that can't be read
                one["gone"], one["why"] = True, [f"it can't be read ({reason(exc)})"]
        return out

    def _hidden_deleted(self, rp, now, was, ends, changed, at) -> list[dict[str, Any]]:
        """The deleted occurrences that Outlook's list leaves out: one is gone
        from it once another was moved back past it. They would be on the
        calendar again, and in the way of the one that was moved."""
        from ..recurrence import planned
        known = {one["day"] for one in changed}
        passed = [sorted((one["day"], one["to"])) for one in changed if one["day"] != one["to"]]
        if not passed:
            return []
        out, far = [], min(filter(None, (max(high for _, high in passed), ends)))  # past the end there is none
        unsure = {low + dt.timedelta(days=n) for low, high in passed for n in range((high - low).days + 1)} - known
        week = self._week_start_of(rp, now, was, ends, known | unsure, at)
        for day in itertools.takewhile(lambda d: d <= far, planned(was, **now, week=week)):
            if day in unsure and not self._has(rp, at(day)):
                out.append({"day": day, "to": day, "deleted": True, "own": {}, "why": [], "answers": []})
        return out

    def _keep(self, id: str, kept: list[dict[str, Any]], at) -> list[dict[str, Any]]:
        """Move, change and delete again the occurrences that were, now that
        the series has its new pattern; `at` gives the time of each day. Returns
        those not as they were. Outlook moves none on or past another one, so
        the deleted ones go first, and one that it refuses waits for the others."""
        waiting = sorted((one for one in kept if not one.get("gone") and (one["deleted"] or one["own"])), key=lambda one: not one["deleted"])
        while waiting:
            refused = []
            for one in waiting:
                o = None
                try:
                    o = self._afresh(id).GetRecurrencePattern().GetOccurrence(com_time(at(one["day"])))
                    if one["deleted"]:
                        o.Delete()
                    else:
                        for name, value in one["own"].items():
                            setattr(o, name, value)
                        o.Save()
                except Exception as exc:  # noqa: BLE001 - the others are still kept
                    one["refused"] = f"Outlook did not take it ({reason(exc)})"
                    refused.append(one)
                del o
            if len(refused) == len(waiting):
                break
            waiting = refused
        else:
            refused = []
        left = []
        for one in kept:
            lost, own = one.get("gone") or one in refused, one["own"]
            why = one["why"] + ([one["refused"]] if one in refused else [])
            if why:
                had = {"start": iso(own["Start"]) if "Start" in own else None, "minutes": own.get("Duration"),
                       "subject": own.get("Subject"), "location": own.get("Location")} if lost else {}
                left.append({"date": str(one["day"]), "was": "deleted" if one["deleted"] else "changed", "why": "; ".join(why),
                             **({"had": had} if (had := {k: v for k, v in had.items() if v is not None}) else {})})
        return left

    def _add_attendees(self, a, people, kind) -> None:
        from . import parse_recipient
        for text in people:
            r = a.Recipients.Add(parse_recipient(text)[1])
            r.Type = kind

    @staticmethod
    def _places_once(a) -> None:
        """For a meeting with a room, before it is saved. Outlook adds the rooms to
        the location when a recipient is resolved, any of them, also those it says
        already: so all are resolved here, and then each room is kept once."""
        everyone = list(a.Recipients)
        if not any(r.Type == 3 for r in everyone):
            return
        for r in everyone:
            r.Resolved or r.Resolve()
        rooms, said, kept = {r.Name.casefold() for r in everyone if r.Type == 3}, str(a.Location or "").split(";"), []
        for place in said:
            name = place.strip().casefold()
            if name not in rooms or name not in (x.strip().casefold() for x in kept):
                kept.append(place)
        if len(kept) < len(said):
            a.Location = ";".join(kept)

    def _event_result(self, a, note: str | None = None, invited: bool = False) -> dict[str, Any]:
        """`invited`: this call invited people, so their groups are counted and
        outside addresses get a note; otherwise only what each attendee is."""
        place = a.Location
        unresolved = [r.Name for r in a.Recipients if not r.Resolved and not r.Resolve()]
        if a.Location != place:  # trying a name adds the rooms again (see _places_once), and the next save would keep them
            a.Location = place
        out = self._event_row(a)
        out["calendar"] = path_of(self._event_folder(a))
        from . import OUTSIDE_NOTE
        out["attendees"] = [self._attendee(r, members=invited) for r in a.Recipients]
        outside = [x["email"] or x["name"] for x in out["attendees"] if x["kind"] == "outside address"]
        if outside and invited:
            out["outside_addresses_note"] = OUTSIDE_NOTE.format(who=", ".join(outside))
        out["reminder_minutes"] = a.ReminderMinutesBeforeStart if a.ReminderSet else -1
        out["attachments"] = self._attachments(a, event=True)
        if out["categories"]:
            out["category_colors"] = self._category_colors(out["categories"])
        if unresolved:
            out["unresolved"] = unresolved
        if note:
            out["note"] = note
        return out

    def create_event(self, p) -> dict[str, Any]:
        if p.address_book_only:
            self._check_in_address_book([*p.attendees, *p.optional_attendees, *p.rooms])
        if p.categories:
            p = p.model_copy(update={"categories": self._check_categories(p.categories)})
        if p.calendar:
            a = self._calendar(p.calendar, None).Items.Add(1)
        else:
            a = self.app().CreateItem(1)
        self._apply_fields(a, p)
        meeting = bool(p.attendees or p.optional_attendees or p.rooms)
        if meeting:
            a.MeetingStatus = 1
            self._add_attendees(a, p.attendees, 1)
            self._add_attendees(a, p.optional_attendees, 2)
            self._add_attendees(a, p.rooms, 3)
        if p.rooms:
            self._places_once(a)
        if p.recurrence:
            self._recur(a, p.recurrence, p.start)  # local already, whatever offset was given
        self._add_files(a, p.attachments)  # a new item: nothing is saved if this fails
        a.Save()
        out = self._event_result(a, "Saved, NOT sent: outlook_send_meeting sends the invitations."
                                 if meeting else None, invited=meeting)
        if p.recurrence:
            out["recurrence"] = self._recurrence_of(a)
        if p.reminder_minutes is None and out["reminder_minutes"] >= 0:
            out["reminder_defaulted"] = True  # Outlook's own default, not the caller's
        return out

    @staticmethod
    def _how_often(rp) -> tuple[str, int]:
        every = {0: "day", 1: "week", 2: "month", 3: "month", 5: "year", 6: "year"}.get(rp.RecurrenceType, str(rp.RecurrenceType))
        if every == "year":  # Outlook counts years in months
            return ("month", rp.Interval) if rp.Interval % 12 else (every, rp.Interval // 12)
        return every, rp.Interval

    @classmethod
    def _rhythm(cls, rp) -> dict[str, Any]:
        """Which days a series falls on, as the tools say it."""
        every, interval = cls._how_often(rp)
        out, kind = {"every": every, "interval": interval}, rp.RecurrenceType
        if kind in (1, 3, 6):
            out["days"] = [d for d in WEEK if rp.DayOfWeekMask & DAY_MASK[d]]
        if kind in (3, 6):
            out["which"] = WHICH[rp.Instance - 1]
        if kind in (2, 5):
            out["day_of_month"] = rp.DayOfMonth
        if every == "year":
            out["month"] = rp.MonthOfYear
        return out

    def _recurrence_of(self, a) -> dict[str, Any]:
        rp = a.GetRecurrencePattern()
        try:
            changed = len(self._exceptions(rp, self._clocks(a)[0])) if rp.Exceptions.Count else 0
        except Exception:  # noqa: BLE001 - by then the change is saved: only a count
            changed = rp.Exceptions.Count
        return {**self._rhythm(rp),
                "from": iso(rp.PatternStartDate)[:10],
                "until": None if rp.NoEndDate else iso(rp.PatternEndDate)[:10],
                "count": None if rp.NoEndDate else rp.Occurrences,
                "changed_occurrences": changed}

    @staticmethod
    def _new_rhythm(r, day: dt.date, now: dict[str, Any] | None = None, moves: bool = False) -> dict[str, Any]:
        """The days asked for, for a series that starts on `day` or after it.
        Without `every`, or with the one it has, the rest stays as `now`; but
        `every` alone is every single one, and with `moves`, another first day,
        it says the days anew."""
        from ..tools import rhythm_fault
        out = dict(now or {}) if r.every is None or now and r.every == now["every"] and not moves else {}
        every = r.every or out["every"]
        days, which = [d for d in WEEK if d in r.days] or out.get("days"), r.which or out.get("which")
        fault = rhythm_fault(every, days, which)
        if fault:
            raise OutlookError(f"The series repeats every {every} now, and {fault}. Say it whole, with `every`; nothing was changed.")
        new = {"every": every, "interval": r.interval or (1 if r.every else out["interval"])}
        if every == "week":
            new["days"] = days or [WEEK[day.weekday()]]
        elif which:
            new.update(days=days, which=which)
        elif every != "day":
            new["day_of_month"] = day.day if moves else out.get("day_of_month", day.day)
        if every == "year":
            new["month"] = day.month if moves else out.get("month", day.month)
        return new

    @classmethod
    def _begins(cls, r, day: dt.date) -> tuple[dict[str, Any], dt.date]:
        """A new series' days, and the first of them from `day` on."""
        from ..recurrence import planned
        rhythm = cls._new_rhythm(r, day)
        first = next(planned(day, **{**rhythm, "interval": 1}))
        if r.until and r.until < first:
            raise OutlookError(f"The first day of that pattern is {first}, after `until`; nothing was changed.")
        return rhythm, first

    @staticmethod
    def _set_rhythm(rp, every, interval, days=(), which=None, day_of_month=None, month=None) -> None:
        # Outlook counts years in months. An interval set after the month of a
        # "last Thursday of November" makes it January.
        kind = {"day": 0, "week": 1, "month": 3 if which else 2, "year": 6 if which else 5}[every]
        rp.RecurrenceType = kind
        if which:
            rp.Interval = interval * (12 if every == "year" else 1)
            rp.Instance = WHICH.index(which) + 1
        if days:
            rp.DayOfWeekMask = sum(DAY_MASK[d] for d in days)
        if day_of_month:
            rp.DayOfMonth = day_of_month
        if month:
            rp.MonthOfYear = month
        if not which:
            rp.Interval = interval * (12 if every == "year" else 1)

    @staticmethod
    def _set_end(rp, count, until) -> None:
        """`until` with a `count`: the day it has to come to."""
        if count:
            rp.Occurrences = count
        if until and not (count and _day(rp.PatternEndDate) == until):
            rp.PatternEndDate = com_time(until)
        if not (count or until):
            rp.NoEndDate = True

    @classmethod
    def _recur(cls, a, r, start, begins=None) -> None:
        """Make an event a series, from the first day of the pattern on. `start`
        is local, without an offset: Params in tools makes every time so.
        `begins`: what _begins said, if it was asked before."""
        rhythm, first = begins or cls._begins(r, start.date())
        rp = a.GetRecurrencePattern()
        cls._set_rhythm(rp, **rhythm)
        if first != start.date():  # Outlook would keep a first date on which nothing happens
            rp.PatternStartDate = com_time(first)
        cls._set_end(rp, r.count, r.until)

    @staticmethod
    def _add_files(a, paths: list[str]) -> None:
        """Attach `paths`; if Outlook refuses one, take off the ones it took."""
        before = a.Attachments.Count
        for path in paths:
            try:
                a.Attachments.Add(path)
            except Exception as e:  # noqa: BLE001
                for i in range(a.Attachments.Count, before, -1):
                    a.Attachments.Remove(i)
                raise OutlookError(f"Outlook did not attach {path!r} ({reason(e)}); nothing was changed.") from None

    def _own(self, id: str, a=None):
        a = a if a is not None else self._appointment(id)
        if a.MeetingStatus == 5:  # olMeetingCanceled: your own, cancelled
            raise OutlookError("This meeting was cancelled, so it can't be changed or sent again.")
        if a.MeetingStatus not in (0, 1):
            raise OutlookError("You did not organize this meeting, so it can't be changed here; "
                               "answer it with outlook_respond_to_meeting.")
        return a

    def update_event(self, p) -> dict[str, Any]:
        from ..tools import INVITED_NOTE, not_organizer
        a = self._appointment(p.id)
        if p.categories is not None and a.RecurrenceState in (2, 3):
            if {n.casefold() for n in p.categories} != {n.casefold() for n in categories_of(a)}:
                raise OutlookError("Outlook keeps categories on a whole series, not on one occurrence; nothing was changed. "
                                   f"To set them on all of it, use the series' id: {p.id.partition('@')[0]!r}.")
            p = p.model_copy(update={"categories": None})  # the ones it has
        if p.categories:
            p = p.model_copy(update={"categories": self._check_categories(p.categories)})
        if a.MeetingStatus in (3, 7):  # received, or received and then cancelled
            not_organizer(p)
            # The refusals are all checked above. A COM failure part of the way
            # leaves the item changed in memory (Close(olDiscard) did not undo it
            # when tried), so nothing that can be refused may come after this.
            self._apply_fields(a, p)
            a.Save()
            return self._event_result(a, INVITED_NOTE)
        self._own(p.id, a)  # yours (0, 1); anything else is refused
        plan = None
        if p.recurrence and a.RecurrenceState in (2, 3):
            raise OutlookError("How it repeats belongs to the whole series, not to one occurrence; nothing was changed. "
                               f"Use the series' id: {p.id.partition('@')[0]!r}.")
        if p.recurrence and a.RecurrenceState == 0:  # an event that is to repeat from now on
            if not p.recurrence.every:
                raise OutlookError("This event doesn't repeat, so there is no pattern to change; nothing was changed. To make it "
                                   "a series, say `every` in `recurrence`.")
            begins = self._begins(p.recurrence, self._clocks(a)[0](com_time(p.start) if p.start else a.Start).date())
        if (p.start or p.end or p.all_day is not None or p.recurrence) and a.RecurrenceState == 1:  # a whole series
            plan = self._series_change(a, p)
            p = p.model_copy(update={"start": None, "end": None, "all_day": None, "recurrence": None})
        elif p.all_day is None and any(t and t.time() != dt.time() for t in (p.start, p.end)) and a.AllDayEvent:
            raise OutlookError(DAYS_ONLY)
        # Everything that can be refused is checked before the first change:
        # Outlook keeps a changed item in memory even when it is not saved, and
        # the next save would write a half-made change.
        # Added and removed in one call (the same text, whatever its case):
        # neither happens.
        removing = list(dict.fromkeys(w.casefold() for w in p.remove_attendees))
        adding = [x for x in dict.fromkeys(p.add_attendees) if x.casefold() not in removing]
        cancelled = {x.casefold() for x in p.add_attendees}
        gone = []
        for who in p.remove_attendees:
            if who.casefold() in cancelled:
                continue
            idx = [i for i in range(1, a.Recipients.Count + 1)
                   if who.casefold() in (a.Recipients.Item(i).Name.casefold(), str(self._person(a.Recipients.Item(i))["email"]).casefold())]
            if not idx:
                raise OutlookError(f"{who!r} is not an attendee; nothing was changed.")
            gone.append(idx[0])
        gone = sorted(set(gone), reverse=True)  # from the end, so the others keep their place
        sent = bool(gone or adding) and self._was_sent(a)
        if sent and gone and len(gone) == a.Recipients.Count and not adding:
            raise OutlookError("That leaves no one in a meeting whose invitations were sent, and Outlook would tell "
                               "no one; nothing was changed. outlook_cancel_meeting cancels it and tells them.")
        if p.address_book_only:
            self._check_in_address_book(adding)
        detach = self._attachment_indexes(a, p.remove_attachments)
        detached = [str(a.Attachments.Item(i).FileName or a.Attachments.Item(i).DisplayName) for i in detach]
        # Files first: adding is what can still fail (a file Outlook won't
        # take), and the files added so far are taken off again if it does.
        self._add_files(a, p.add_attachments)
        # The first invitations take the changed dates along, with a new pattern too.
        flag = plan and a.MeetingStatus == 1 and not self._never_sent(a)
        # From here on nothing is refused: the numbers and fields were checked
        # above, so only an unexpected Outlook error can stop what follows.
        for i in reversed(detach):  # from the end, so the others keep their place
            a.Attachments.Remove(i)
        if plan:  # the pattern holds a series' times: Outlook refuses them on the event itself
            rp = a.GetRecurrencePattern()
            if plan["rhythm"]:
                self._set_rhythm(rp, **plan["rhythm"])
                rp.PatternStartDate = com_time(plan["first"])
            if plan["times"]:
                rp.StartTime = com_time(dt.datetime.combine(plan["first"], plan["times"][0]))
                rp.Duration = plan["times"][1]
            if plan["end"]:  # last: Outlook moves the end when the days change
                self._set_end(rp, **plan["end"])
            del rp
        self._apply_fields(a, p)
        if p.recurrence:
            self._recur(a, p.recurrence, self._clocks(a)[0](a.Start), begins)
        untold = []
        if sent:  # noted before anyone is taken off, so no one is without a note
            added, was = self._added(a), self._keys(a)
            untold = [x for x in (self._person(a.Recipients.Item(i)) for i in gone) if self._key(x) not in added]
            if untold:
                self._set_removed(a, [*self._removed(a), *map(self._key, untold)])
        if adding:
            a.MeetingStatus = 1
            self._add_attendees(a, adding, 1)
            if sent:
                self._set_added(a, [*added, *(x for x in self._keys(a) if x not in was)])
        for i in gone:
            a.Recipients.Remove(i)
        if adding or gone or p.location:
            self._places_once(a)
        if flag:
            a.PropertyAccessor.SetProperty(PROP_NEW_PATTERN, "yes")
        try:
            a.Save()
        except Exception as exc:  # noqa: BLE001
            if not plan or getattr(exc, "hresult", None) != MEMBER_NOT_FOUND:
                raise
            a.Save()  # see _renew_changed: it is saved, with the changed dates gone already
        left = []
        if plan and plan["kept"]:
            del a  # see _afresh
            left = self._keep(p.id, plan["kept"], plan["at"])
            a = self._afresh(p.id)
        note = ("Saved, NOT sent: attendees see the change after outlook_send_meeting."
                if a.MeetingStatus == 1 and a.Recipients.Count else None)
        if untold:
            note += (" It also tells " + ", ".join(x["name"] for x in untold) + " that the meeting is off for them; "
                     "sending it from Outlook's own window would not.")
        if plan and plan["kept"] and note and self._was_sent(a):
            again = sum(one["deleted"] and one["day"] >= dt.date.today() and not one.get("gone") for one in plan["kept"])
            if again:
                note += f" Outlook then also sends a cancellation, again, for each upcoming date that is deleted ({again})."
        answers = [f"{who} {one['day']}" for one in plan["kept"] for who in one["answers"]] if plan else []
        if answers:
            note = " ".join(filter(None, [note, f"Answers given for one date alone are not kept: {', '.join(answers)}."]))
        if plan and (plan["times"] or plan["rhythm"]) or p.recurrence:
            note = " ".join(filter(None, [note, "The occurrences have new ids: list the events again."]))
        out = self._event_result(a, note, invited=bool(adding))
        if plan or p.recurrence:
            out["recurrence"] = self._recurrence_of(a)
        if left:
            out["not_kept"] = left
        if detached:
            out["removed_attachments"] = detached
        return out

    @staticmethod
    def _new_pattern(a) -> bool:
        """Whether a series got other days, another end or time since it was sent."""
        try:
            return a.PropertyAccessor.GetProperty(PROP_NEW_PATTERN) == "yes"
        except Exception:  # noqa: BLE001 - not there
            return False

    @staticmethod
    def _removed(a) -> list[str]:
        """Who was taken off this meeting and not told yet."""
        try:
            kept = str(a.PropertyAccessor.GetProperty(PROP_REMOVED))
        except Exception:  # noqa: BLE001 - not there: no one
            return []
        return [x for x in kept.split("\n") if x]

    @staticmethod
    def _set_removed(a, who: list[str]) -> None:
        a.PropertyAccessor.SetProperty(PROP_REMOVED, "\n".join(dict.fromkeys(who)))

    @staticmethod
    def _key(person: dict[str, Any]) -> str:
        return (person["email"] or person["name"]).casefold()

    def _keys(self, a) -> list[str]:
        """How each attendee is known: by address, so those just added are
        looked up first."""
        for r in a.Recipients:
            if not r.Resolved:
                r.Resolve()
        return [self._key(self._person(r)) for r in a.Recipients]

    @staticmethod
    def _last_sent(a) -> str:
        try:
            return str(a.PropertyAccessor.GetProperty(PROP_LAST_SENT))
        except Exception:  # noqa: BLE001 - not there, on a meeting from another program
            return ""

    def _added(self, a) -> list[str]:
        """Who was added since the meeting was last sent, from here or from
        Outlook's window."""
        try:
            when, *who = str(a.PropertyAccessor.GetProperty(PROP_ADDED)).split("\n")
        except Exception:  # noqa: BLE001 - not there: no one
            return []
        return who if when == self._last_sent(a) else []

    def _set_added(self, a, who: list[str]) -> None:
        a.PropertyAccessor.SetProperty(PROP_ADDED, "\n".join([self._last_sent(a), *dict.fromkeys(who)]))

    def _at(self, a, who: str) -> int:
        """The place of an attendee in a meeting, 0 if not there."""
        return next((i for i in range(a.Recipients.Count, 0, -1)
                     if self._key(self._person(a.Recipients.Item(i))) == who.casefold()), 0)

    def _afresh(self, id: str):
        """Your event, opened anew: Outlook keeps one copy while anything here
        refers to it, and only on a new one does Send see who was taken off. So
        callers drop theirs first; an error's traceback may still hold one."""
        import gc
        gc.collect()
        return self._own(id)

    def _not_there(self, id: str, removed: list[str]) -> list[str]:
        """Those removed who were not invited again since."""
        a = self._afresh(id)
        return [x for x in removed if not self._at(a, x)]

    def _put_back(self, id: str, who: list[str]) -> None:
        """Make those removed attendees again, and save."""
        a = self._afresh(id)
        for x in who:
            r = a.Recipients.Add(x)
            r.Type = 1
            r.Resolve()
        lost = [x for x in who if not self._at(a, x)]
        if lost:  # nothing is saved
            raise OutlookError("Outlook no longer finds " + ", ".join(lost) + ".")
        self._set_removed(a, [])
        a.Save()

    def _take_off(self, id: str, who: list[str], send: bool) -> None:
        a = self._afresh(id)
        for x in who:
            i = self._at(a, x)
            if i:
                a.Recipients.Remove(i)
            elif send:  # it would go to the others, as an update
                raise OutlookError(f"Outlook no longer shows {x} in the meeting.")
        if send:
            self._send(a)  # only to those just taken off, as a cancellation
        else:
            self._set_removed(a, who)
            a.Save()

    def _tell_removed(self, id: str, removed: list[str]) -> dict[str, Any]:
        """Send a cancellation to those update_event took off the meeting. Once
        that was saved, Outlook sends them nothing by itself, so they are put
        back, saved, and taken off again in the same step as the sending."""
        who: list[str] = []
        try:
            who = self._not_there(id, removed)
            self._put_back(id, who)
            if who:
                self._take_off(id, who, send=True)
            return {"told_removed": who} if who else {}
        except Exception as exc:  # noqa: BLE001 - the meeting itself is sent: say what was not
            why = reason(exc)
        try:
            if who:
                self._take_off(id, who, send=False)
        except Exception:  # noqa: BLE001 - said below
            why += " They may be attendees again: check the meeting."
        return {"removed_not_told": who or removed, "removed_not_told_reason": why}

    def _send(self, a) -> None:
        """Send a meeting. For some series Outlook calls it an error, "Member not
        found", and has sent it (see _renew_changed): it is one only if nothing
        went out."""
        series, before = a.RecurrenceState == 1, self._last_sent(a)
        try:
            a.Send()
        except Exception as exc:  # noqa: BLE001
            if not series or getattr(exc, "hresult", None) != MEMBER_NOT_FOUND or self._last_sent(a) == before:
                raise

    def send_meeting(self, id: str) -> dict[str, Any]:
        a = self._own(id)
        if a.MeetingStatus != 1 or a.Recipients.Count == 0:
            raise OutlookError("That event has no attendees, so there is nothing to send.")
        self._places_once(a)
        bad = [r.Name for r in a.Recipients if not r.Resolved and not r.Resolve()]
        if bad:
            raise OutlookError("Outlook cannot resolve " + ", ".join(repr(b) for b in bad) + "; nothing was sent.")
        from . import reach
        out = {"sent": True, "subject": a.Subject, "start": iso(a.Start), "to": [r.Name for r in a.Recipients]}
        try:  # an extra for the result: it must never stop the send
            out["reach"] = reach([self._attendee(r) for r in a.Recipients])
        except Exception:  # noqa: BLE001
            pass
        removed = self._removed(a)
        # Unknown counts as outside: one mail too many rather than a date missed.
        abroad = "reach" not in out or "outside_addresses" in out["reach"]
        renew = a.RecurrenceState == 1 and self._new_pattern(a)
        self._send(a)
        del a  # see _afresh
        if renew:
            try:
                out.update(self._renew_changed(id, abroad))
            except Exception as exc:  # noqa: BLE001 - the series itself is sent: say what was not
                if abroad:
                    out["changed_dates_not_sent"] = [reason(exc)]
        if removed:
            out.update(self._tell_removed(id, removed))
        return out

    def _renew_changed(self, id: str, send: bool) -> dict[str, Any]:
        """Once a series with a new pattern or end was sent, Outlook takes its
        moved and changed dates for ones as planned: it no longer sends them
        along with the series, and when a moved one is sent by itself, every
        later `Send` and the next `Save` of the series are errors, though done.
        With their start set anew those to come are changed ones again, and go
        along with every sending after this one, also to someone added later. `send`:
        send each by itself now, as an outside calendar has them at their usual
        time; in the same organization the update of the series brought them."""
        a = self._afresh(id)
        rp, there, upcoming, sent, failed, done = a.GetRecurrencePattern(), self._clocks(a)[0], [], [], [], True
        for day, ex in self._exceptions(rp, there) if rp.Exceptions.Count else ():
            if ex.Deleted:  # Outlook itself sends these cancellations
                continue
            try:
                start = ex.AppointmentItem.Start
                if max(start, ex.OriginalDate).replace(tzinfo=None) >= dt.datetime.now():
                    upcoming.append((day, start))
            except Exception as exc:  # noqa: BLE001 - the series is sent, and so are the others
                failed.append(f"{day} ({reason(exc)})")
            del ex
        del a, rp
        for day, start in upcoming:  # by its time: Outlook can crash on sending one from the list
            o = None
            try:
                o = self._afresh(id).GetRecurrencePattern().GetOccurrence(start)
                o.Start = o.Start
                o.Save()
            except Exception:  # noqa: BLE001 - it can still be sent
                o, done = None, False
            try:
                if send:
                    (o or self._afresh(id).GetRecurrencePattern().GetOccurrence(start)).Send()
                    sent.append(str(day))
            except Exception as exc:  # noqa: BLE001
                failed.append(f"{day} ({reason(exc)})")
            o = None
        if done and not failed:  # else the next send tries them all again
            try:
                a = self._afresh(id)
                a.PropertyAccessor.SetProperty(PROP_NEW_PATTERN, "")
                a.Save()
            except Exception:  # noqa: BLE001 - as said
                pass
        return {**({"changed_dates_sent": sent} if sent else {}), **({"changed_dates_not_sent": failed} if failed and send else {})}

    def cancel_meeting(self, id: str, message: str) -> dict[str, Any]:
        a = self._own(id)
        if a.MeetingStatus != 1 or a.Recipients.Count == 0:
            raise OutlookError("That event has no attendees: delete it with outlook_delete_event.")
        one = a.RecurrenceState in (2, 3)
        where = "Only this occurrence is gone: it does not go to Deleted Items and can't be brought back from here." if one else "The event is in Deleted Items."
        if self._never_sent(a):  # Outlook would send even so, and they'd wonder
            out = {"cancelled": True, "subject": a.Subject, "start": iso(a.Start), "told": [],
                   "note": "Its invitations were never sent, so no one was told. " + where}
            a.Delete()
            return out
        removed, told = self._removed(a), {}
        if removed:
            del a  # see _afresh
            told = self._tell_removed(id, removed)
            a = self._own(id)
        out = {"cancelled": True, "subject": a.Subject, "start": iso(a.Start), "told": [r.Name for r in a.Recipients], **told}
        a.MeetingStatus = 5  # olMeetingCanceled
        if message:
            a.Body = message
        self._send(a)
        if one:  # it is off the calendar; deleting it too opens a message box that waits for someone
            out["note"] = where
        else:
            a.Delete()
        return out

    def _deleted_event(self, id: str):
        """An event in Deleted Items, by an id from outlook_list_deleted_events."""
        try:
            item = self._item(id)
        except OutlookError:
            raise OutlookError(f"No event with id {id!r}. outlook_list_deleted_events lists "
                               "the events in Deleted Items, with their ids.") from None
        if not str(item.MessageClass).startswith("IPM.Appointment"):
            raise OutlookError(f"That item is not an event ({item.MessageClass}).")
        try:
            there = self._in_deleted(item.Parent)
        except Exception:  # noqa: BLE001 - its folder can't be read
            raise OutlookError("Outlook can't tell which folder that event is in; nothing was "
                               "done. outlook_list_deleted_events lists the events in "
                               "Deleted Items.") from None
        if not there:
            raise OutlookError("That event is not in Deleted Items; nothing was done. Only an "
                               "event already deleted is restored or deleted for good: "
                               "outlook_delete_event without `permanent` deletes it first.")
        return item

    def _deleted_rows(self, bin_, subject: str | None = None, contains: bool = False,
                      skipped: list | None = None):
        """The events in one Deleted Items folder, as (start, subject, item),
        with only the start and subject read. `subject` narrows the search in
        Outlook: exactly that subject, or with `contains` any containing it.
        An item that can't be read goes in `skipped` instead."""
        flt = APPOINTMENTS
        # Narrowed in Outlook unless the text has "[", which LIKE may read as a
        # set of characters and so miss subjects. % and _ only widen the match,
        # and the caller checks each subject itself.
        if subject is not None and not (contains and "[" in subject):
            text = subject.replace("'", "''")
            flt += (" AND \"urn:schemas:httpmail:subject\" "
                    + (f"LIKE '%{text}%'" if contains else f"= '{text}'"))
        for a in bin_.Items.Restrict(flt):
            try:
                yield iso(a.Start) or "", a.Subject or "", a
            except Exception:  # noqa: BLE001 - one item Outlook can't read
                if skipped is not None:
                    skipped.append(1)

    def list_deleted_events(self, subject: str | None, since, until, limit: int) -> dict[str, Any]:
        lo = since.isoformat(timespec="seconds") if since else ""
        hi = until.isoformat(timespec="seconds") if until else "9999"
        found: list[dict[str, Any]] = []
        skipped: list[int] = []
        unreachable: list[str] = []
        for s in self._stores():
            try:
                bin_ = s.GetDefaultFolder(OL_FOLDER_DELETED)
            except Exception:  # noqa: BLE001 - no Deleted Items here, or not reachable now
                try:
                    unreachable.append(s.DisplayName)
                except Exception:  # noqa: BLE001
                    unreachable.append("a store")
                continue
            try:
                for start, subj, a in self._deleted_rows(bin_, subject or None, True, skipped):
                    if subject and subject.casefold() not in subj.casefold():
                        continue
                    if not lo <= start < hi:
                        continue
                    try:  # the whole row only for the events that match
                        row = self._event_row(a)
                        row["id"] = a.EntryID
                        row["folder"] = path_of(a.Parent)
                    except Exception:  # noqa: BLE001
                        skipped.append(1)
                        continue
                    found.append(row)
            except Exception:  # noqa: BLE001 - a store that isn't reachable now
                try:
                    unreachable.append(path_of(bin_))
                except Exception:  # noqa: BLE001
                    unreachable.append("a Deleted Items folder")
        found.sort(key=lambda r: (r["start"] or "", r["subject"] or ""))
        out: dict[str, Any] = {"count": min(len(found), limit), "more": len(found) > limit,
                               "events": found[:limit]}
        if skipped:
            out["skipped"] = len(skipped)
            out["note"] = (f"{len(skipped)} item(s) in Deleted Items could not be read and are "
                           "not listed: look in Outlook for the event you expect.")
        if unreachable:
            out["unreachable"] = unreachable  # not searched: the event may be there
        return out

    def restore_event(self, id: str, calendar: str | None) -> dict[str, Any]:
        a = self._deleted_event(id)
        if calendar:
            dest = self._calendar(calendar, None)
        else:
            dest = self._own_folder(a.Parent.Store, OL_FOLDER_CALENDAR)
            if dest is None:
                raise OutlookError(f"{path_of(a.Parent)!r} is in a store without a calendar: say where the event goes with `calendar`.")
        subject, start = a.Subject, iso(a.Start)
        moved = a.Move(dest)
        return {"restored": True, "id": moved.EntryID, "subject": subject, "start": start,
                "calendar": path_of(dest)}

    def delete_event(self, id: str, send_response: bool | None = None,
                     permanent: bool = False) -> dict[str, Any]:
        if permanent:
            a = self._deleted_event(id)
            subject = a.Subject
            a.Delete()
            return {"deleted": True, "subject": subject, "where": "removed from Deleted Items",
                    "note": "Outlook no longer shows it. An Exchange mailbox may keep it in "
                            "Recoverable Items for a while, where Outlook's Recover Deleted "
                            "Items can still reach it."}
        a = self._appointment(id)
        if a.MeetingStatus == 1 and a.Recipients.Count and self._was_sent(a):
            raise OutlookError("This meeting's invitations were sent: cancel it with "
                               "outlook_cancel_meeting so the attendees are told.")
        if a.MeetingStatus == 3 and a.ResponseStatus != 4:  # invited: removing it is declining it
            from . import invited_removal
            entry = a.EntryID  # read now: declining moves the item, and the handle goes stale

            def gone():
                if "@" in id:
                    return True  # a declined occurrence leaves its series
                try:
                    return self._in_deleted(self._item(entry).Parent)
                except Exception:  # noqa: BLE001 - not in any store any more
                    return True
            if "@" in id:  # an occurrence: it never goes to Deleted Items
                return invited_removal(self, id, send_response, gone)
            seen = self._before_delete(a)
            out = invited_removal(self, id, send_response, gone)
            if out.get("deleted"):
                self._after_delete(out, seen)
            return out
        subject = a.Subject
        if a.RecurrenceState in (2, 3):
            start = iso(a.Start)
            a.Delete()
            return {"deleted": True, "subject": subject, "occurrence": start,
                    "note": "Only this occurrence; the rest of the series stays. It does not go to "
                            "Deleted Items: to bring it back, change the series in Outlook."}
        seen = self._before_delete(a)
        a.Delete()
        out = {"deleted": True, "subject": subject, "where": "Deleted Items"}
        self._after_delete(out, seen)
        return out

    def _before_delete(self, a) -> dict[str, Any]:
        """What a delete's answer needs, read while the event is still there:
        the calendar it is in, and what Deleted Items holds by its subject now,
        to tell the new one apart afterwards. None of it stops the delete."""
        seen: dict[str, Any] = {"subject": "", "bins": [], "calendar": None}
        try:
            seen["subject"] = a.Subject or ""
            seen["calendar"] = path_of(self._event_folder(a))
        except Exception:  # noqa: BLE001
            seen["calendar"] = None
        try:
            seen["start"], seen["bins"] = iso(a.Start), self._bins_for(a)
            seen["before"] = {x.EntryID for b in seen["bins"]
                              for _s, _t, x in self._deleted_rows(b, seen["subject"])}
        except Exception:  # noqa: BLE001
            seen["bins"] = []
        return seen

    def _after_delete(self, out: dict[str, Any], seen: dict[str, Any]) -> None:
        """Adds to a delete's answer the event's calendar and its id in
        Deleted Items, for outlook_restore_event, or says why one is missing."""
        missing = []
        if seen["calendar"]:
            out["calendar"] = seen["calendar"]
        else:
            missing.append("the calendar it was in couldn't be read (a restore without "
                           "`calendar` goes to the default calendar)")
        new = (self._find_deleted(seen["bins"], seen["subject"], seen["start"], seen["before"])
               if seen["bins"] else None)
        if new:
            out["id"] = new
        else:
            missing.append("its id in Deleted Items couldn't be told apart "
                           "(outlook_list_deleted_events finds it there)")
        if missing:
            note = "; ".join(missing)
            out["note"] = (out["note"] + " " if out.get("note") else "") + note[0].upper() + note[1:] + "."

    def _bins_for(self, a) -> list:
        """The Deleted Items an event may go to: its own mailbox's, and for an
        event in a shared or delegated calendar, the user's own too."""
        bins = []
        for store in (a.Parent.Store, self.session().DefaultStore):
            b = self._deleted_items(store)
            if b is not None and all(b.EntryID != x.EntryID for x in bins):
                bins.append(b)
        return bins

    def _find_deleted(self, bins: list, subject: str, start: str, before: set) -> str | None:
        """The id an event just deleted has in Deleted Items: the one event
        there with its subject and start that wasn't there before. (A plain
        appointment's GlobalAppointmentID is made up anew at each read, so it
        can't be matched.) Exchange may take a moment to put it there."""
        # Found at once in the test mailboxes; a slow mailbox gets about 2.7 s.
        for tries_left in range(9, -1, -1):
            try:
                new = [x.EntryID for b in bins for s, _t, x in self._deleted_rows(b, subject or "")
                       if s == start and x.EntryID not in before]
            except Exception:  # noqa: BLE001 - not there to read yet
                new = []
            if len(new) == 1:
                return new[0]
            if len(new) > 1:
                return None  # can't tell which: outlook_list_deleted_events lists them
            if tries_left:
                time.sleep(0.3)
        return None

    def respond_to_meeting(self, id: str, response: str, comment: str, send: bool) -> dict[str, Any]:
        a = self._appointment(id)
        if a.MeetingStatus != 3:
            raise OutlookError("This is not a meeting you were invited to.")
        code = {"accept": 3, "tentative": 2, "decline": 4}[response]
        subject, start = a.Subject, iso(a.Start)
        reply = a.Respond(code, True)
        if reply is None:  # the organizer asked for no answers: Outlook makes none
            if response != "decline":
                a.Save()
            return {"response": response, "subject": subject, "start": start, "organizer_told": False,
                    "note": "The organizer asked for no answers, so none was sent."}
        if send:
            if comment:
                reply.Body = comment
            reply.Send()
        else:
            try:
                reply.Close(1)  # olDiscard: the calendar keeps the answer
            except Exception:  # noqa: BLE001
                pass
            if response != "decline":
                a.Save()
        return {"response": response, "subject": subject, "start": start, "organizer_told": send}

    def get_free_busy(self, people, start, end, interval) -> dict[str, Any]:
        from . import busy_blocks, common_free, slot_codes
        ns = self.session()
        out, codes = [], []
        for who in people:
            r = ns.CreateRecipient(who)
            if not r.Resolve():
                out.append({"who": who, "error": "not found in the address book"})
                continue
            try:
                spans = self._busy_spans(r, start, end)
                s = slot_codes(spans, start, end, interval)
            except Exception as exc:  # noqa: BLE001
                out.append({"who": r.Name, "error": f"no free/busy information ({unexpected(exc)})"})
                continue
            if set(s) == {"?"}:
                out.append({"who": r.Name, "error": "no free/busy information for this time"})
                continue
            codes.append(s)
            out.append({"who": r.Name, "busy": busy_blocks(s, start, interval)})
        return {"start": start.isoformat(timespec="minutes"), "end": end.isoformat(timespec="minutes"),
                "interval_minutes": interval, "people": out,
                "all_free": common_free(codes, start, interval) if codes else []}

    @staticmethod
    def _busy_spans(r, start, end) -> list[tuple]:
        """When a person is not free from `start` to `end`; what Outlook gives no
        answer for is unknown, not free. It answers for 29 days from the midnight
        it is given, and leaves out, as if it were free, what is over by midnight
        UTC of the first day and what begins on the last one (measured at UTC+3,
        2026-12-29). So each question starts a day early, and days 2 to 27 of its
        answer count. Day 28 was complete too: it is the margin for other time
        zones, which were not tried; none is more than 14 hours from UTC. Of a
        shorter answer, which was never seen, all but the last day counts."""
        from . import busy_spans, clock_after
        # Fine enough to show where a meeting starts. In a longer step Outlook
        # gives one digit for all that is in it.
        step = 1 if (start.minute % 5 or end.minute % 5) else 5
        day, spans = dt.datetime.combine(start.date(), dt.time()), []
        while day < end:
            first = day - dt.timedelta(days=1)
            codes = r.FreeBusy(com_time(first), step, True)
            until = dt.datetime.combine(clock_after(first, len(codes) * step).date(), dt.time())
            until -= dt.timedelta(days=2 if until - first > dt.timedelta(days=27) else 1)
            spans += busy_spans(codes, first, step)
            if until <= day:
                return [*spans, (max(day, start), end, "?")]
            day = until
        return spans

    @staticmethod
    def _of_entry(entry, *props: str) -> list[Any]:
        """Properties of an address book entry, None for one it doesn't have,
        for which Outlook gives an error's number."""
        try:
            got = entry.PropertyAccessor.GetProperties(list(props))
        except Exception:  # noqa: BLE001 - an entry that is out of reach
            return [None] * len(props)
        return [None if isinstance(v, int) and v < 0 else v for v in got]

    def list_rooms(self, seats: int | None = None) -> dict[str, Any]:
        from . import clean
        ns = self.session()
        rooms = None
        for al in ns.AddressLists:
            if str(al.Name).casefold() == "all rooms":
                rooms = al
                break
        if rooms is None:
            raise OutlookError("The address book has no \"All Rooms\" list, so rooms can't be "
                               "listed; a room's name or address still works in outlook_create_event.")
        found = []
        for e in rooms.AddressEntries:
            email, holds, where = self._of_entry(e, PR_SMTP_ADDRESS, PR_ROOM_SEATS, PR_OFFICE)
            found.append(clean({"name": e.Name, "email": email or self._smtp(e, e.Address), "seats": holds or None, "location": where}))
        if seats is None:
            return {"rooms": found}
        known = sorted((r for r in found if "seats" in r), key=lambda r: r["seats"])
        out: dict[str, Any] = {"rooms": [r for r in known if r["seats"] >= seats]}
        if len(known) < len(found):
            out["seats_not_known"] = [r for r in found if "seats" not in r]
        if known and not out["rooms"]:
            out["note"] = f"The largest room whose size is known is {known[-1]['name']}, with {known[-1]['seats']} seats."
        return out

    # -- people -----------------------------------------------------------
    @staticmethod
    def _kind(entry) -> str:
        t = entry.AddressEntryUserType
        if t in (1, 11):  # Exchange or Outlook distribution list
            return "group"
        try:
            dtype = entry.PropertyAccessor.GetProperty(PR_DISPLAY_TYPE_EX) & 0xFF
            if dtype == 7:
                return "room"
            if dtype == 8:
                return "equipment"
        except Exception:  # noqa: BLE001 - not on every kind of entry
            pass
        return "contact" if t == 10 else "person"

    def _entry_summary(self, entry) -> dict[str, Any]:
        from . import clean
        out = {"name": entry.Name, "email": self._smtp(entry, entry.Address), "kind": self._kind(entry)}
        if out["kind"] == "room":
            out["seats"] = self._of_entry(entry, PR_ROOM_SEATS)[0] or None
        if out["kind"] in ("person", "room"):
            try:
                u = entry.GetExchangeUser()
            except Exception:  # noqa: BLE001
                u = None
            if u is not None:
                out.update(job_title=u.JobTitle, department=u.Department, office=u.OfficeLocation,
                           phone=u.BusinessTelephoneNumber)
        return clean(out)

    def _recent_recipients(self, ns) -> tuple[list[dict[str, Any]] | None, str]:
        """Outlook's recent recipients (the To box's suggestions), and what
        was searched; None when there is no list, or none this server reads."""
        import struct
        from ..autocomplete import recipients
        try:
            # 2: olIdentifyByMessageClass. A missing list comes back new and
            # unsaved, and reading it then fails: nothing is created.
            st = ns.GetDefaultFolder(OL_FOLDER_INBOX).GetStorage("IPM.Configuration.Autocomplete", 2)
            blob = bytes(st.PropertyAccessor.GetProperty(PR_ROAMING_BINARYSTREAM))
        except Exception:  # noqa: BLE001 - no list
            return None, "recent recipients: Outlook keeps none here"
        try:
            return recipients(blob), "recent recipients: any part of the name or address"
        except (ValueError, struct.error, UnicodeError):
            return None, "recent recipients: not read, the list is in a format this server does not know"

    def _recent_summary(self, ns, r: dict[str, Any]) -> dict[str, Any]:
        """A recent recipient with what the address book knows of it."""
        from . import clean
        if r.get("email"):
            try:
                rr = ns.CreateRecipient(r["email"])
                if rr.Resolve() and rr.AddressEntry.Type == "EX":
                    return self._entry_summary(rr.AddressEntry)
            except Exception:  # noqa: BLE001 - keep what the list says
                pass
        return clean({"name": r["name"], "email": r.get("email"), "kind": "group" if r["group"] else "person"})

    @staticmethod
    def _book_address(entry) -> str:
        """The SMTP address of an address book entry, read cheaply."""
        try:
            if entry.Type == "EX":
                return entry.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or ""
            return entry.Address or ""
        except Exception:  # noqa: BLE001
            return ""

    @staticmethod
    def _other_name(entry, q: str) -> str | None:
        """What Outlook found an entry by, when its name and address don't say: an
        older address or the alias. It also looks at the office, which is no name."""
        from . import fold, whole_address
        if whole_address(q):
            return "by another address"
        for kind in ("GetExchangeUser", "GetExchangeDistributionList"):
            try:
                if q and fold(str(getattr(entry, kind)().Alias)).startswith(q):
                    return "by the alias"
            except Exception:  # noqa: BLE001 - not of that kind, or not on Exchange
                continue
        return None

    def find_people(self, query: str, limit: int, account: str | None = None,
                    match: str = "auto") -> dict[str, Any]:
        import time
        from . import Matches, clean, finder, fold, how_well
        ns = self.session()
        q, hit = fold(query), finder(query)
        by_address = q.isascii() and not any(c.isspace() for c in q)
        found = Matches(query, limit, any_match=match == "anywhere")
        seen: dict[str, dict[str, Any]] = {}
        groups: dict[str, dict[str, Any]] = {}  # of the user's own contacts, as Outlook's lookup gives one: just a name
        searched: list[str] = []
        incomplete = False

        def add(person: dict[str, Any], source: str, entry=None) -> None:
            # The same address is the same recipient; without one, the same entry.
            email = person.get("email")
            if email:
                k = email.casefold()
            else:
                try:
                    k = "id|" + entry.ID if entry is not None else ""
                except Exception:  # noqa: BLE001
                    k = ""
                k = k or "|".join(str(person.get(f) or "") for f in ("name", "kind", "contact_id")).casefold()
            person["source"] = source
            name = (person.get("name") or "").casefold()
            had = seen.get(k) or (groups.pop(name, None) if person.get("kind") == "contact group" else None)
            if had is None:
                if found.add(person):
                    seen[k] = person
                    if person.get("kind") == "group" and not email:
                        groups[name] = person
            elif source == "contacts" and had["source"] == "address book" and (
                    had.get("kind") == "contact" or not had.get("email") or had["name"].casefold() == k):
                had.update(person)  # Outlook looked it up in the contacts, or knew the address alone: now with its id

        # Outlook's recent recipients: what the user actually writes to.
        recent, what = self._recent_recipients(ns)
        searched.append(what)
        if recent is not None:
            for r in recent:
                if found.full:
                    break
                if hit(r["name"], r.get("email")):
                    add(self._recent_summary(ns, r), "recent recipients")

        try:
            r = ns.CreateRecipient(query)
            if r.Resolve():  # an address, an alias, or a name only one entry matches
                person = self._entry_summary(r.AddressEntry)
                how = self._other_name(r.AddressEntry, q) if how_well(query, person) > 2 else None
                if how:
                    person["matched"] = how
                add(person, "address book", r.AddressEntry)
        except Exception:  # noqa: BLE001 - not resolved: the searches below still run
            pass

        try:
            gal = ns.GetGlobalAddressList().AddressEntries
            n = gal.Count
        except Exception:  # noqa: BLE001 - no address book (a PST-only profile)
            gal, n = None, 0
            searched.append("address book: none in this profile")

        def scan() -> None:
            """Every entry, any part of the name, within a time limit; then, if
            no name matched, the addresses (a second COM read per entry)."""
            nonlocal incomplete
            t0 = time.monotonic()
            passes = ("name", "address") if by_address else ("name",)
            ran = []
            for which in passes:
                ran.append(which)
                matched, before = False, found.good
                for i in range(1, n + 1):
                    if found.full:
                        break
                    if time.monotonic() - t0 > GAL_SCAN_SECONDS:
                        incomplete = True
                        searched.append(f"address book ({n:,} entries): any part of the {which}, but only "
                                        f"the first {i - 1:,} entries in the {GAL_SCAN_SECONDS} s allowed")
                        return
                    try:
                        e = gal.Item(i)
                        if hit(e.Name if which == "name" else self._book_address(e)):
                            matched = True
                            add(self._entry_summary(e), "address book", e)
                    except Exception as ex:  # noqa: BLE001 - keep what was found so far
                        incomplete = True
                        searched.append(f"address book ({n:,} entries): any part of the {which}, stopped "
                                        f"at entry {i:,} by an error from Outlook: {ex}")
                        return
                if found.good > before or (matched and match == "anywhere"):
                    break  # names matched: no need for the addresses
            searched.append(f"address book ({n:,} entries): any part of the " + " or ".join(ran)
                            + (" (names matched, so addresses were not read)" if len(ran) < len(passes) else ""))

        prefix_only = gal is not None and n > GAL_SCAN_LIMIT and match != "anywhere"
        if gal is not None and not prefix_only:
            scan()
        elif prefix_only:
            # A large book (sorted by name): the names that start with the query, or
            # with its words turned around or with a comma. GetNext after Item(text) does not
            # continue from that entry, so this finds the first by bisection and reads
            # on from there. The book's own order sees some signs differently, so the
            # names may begin a little earlier, and have others among them.
            words = [w for w in re.split(r"[\s,;]+", q) if w]
            parts = [(" ".join(words[:i]), " ".join(words[i:])) for i in range(1, len(words))] if len(words) < 5 else []
            try:
                for start in dict.fromkeys([q, *(x for a, b in parts for x in (f"{a}, {b}", f"{b}, {a}", f"{b} {a}"))]):
                    if found.full:
                        break
                    lo, hi = 1, n + 1
                    while lo < hi:
                        mid = (lo + hi) // 2
                        if fold(gal.Item(mid).Name) < start:
                            lo = mid + 1
                        else:
                            hi = mid
                    last = lo
                    for i in range(max(1, lo - NEAR), min(n, lo + 500) + 1):
                        if i > last + NEAR or found.full:
                            break
                        e = gal.Item(i)
                        if fold(e.Name).startswith(start):
                            last = max(i, lo)
                            add(self._entry_summary(e), "address book", e)
            except Exception as ex:  # noqa: BLE001 - keep what was found so far
                incomplete = True
                searched.append(f"address book ({n:,} entries): names from their start, stopped by "
                                f"an error from Outlook: {ex}")
                prefix_only = False  # reported; no whole-book read after an error

        # Your own contacts, by any part of the name, company or address.
        try:
            f = ns.GetDefaultFolder(OL_FOLDER_CONTACTS)
            searched.append("contacts: any part of the name, company or address")
            for c in self._contact_rows(f, query):
                if found.full:
                    break
                add(clean({"name": c["name"], "email": self._contact_address(c["email"], c["shown"], ask=False), "kind": c["kind"] or "contact",
                           "company": c["company"], "contact_id": c["lasting_id"]}), "contacts")
        except Exception:  # noqa: BLE001
            pass

        if prefix_only:
            if match == "auto" and not found.good:
                scan()  # nothing starts with it: read the whole book after all
            else:
                searched.append(f"address book ({n:,} entries): names from their start")
        people = found.people()
        out = {"query": query, "count": len(people), "people": people, "searched": searched}
        if found.more:
            out["more"] = True
        if incomplete:
            out["incomplete"] = True
        return out

    def get_person(self, who: str, account: str | None = None) -> dict[str, Any]:
        from . import clean
        r = self.session().CreateRecipient(who)
        if not r.Resolve():
            raise OutlookError(f"{who!r} matches no one, or more than one entry: "
                               "outlook_find_people lists the matches; give an address.")
        e = r.AddressEntry
        out = self._entry_summary(e)
        if out["kind"] == "group":
            members = []
            try:
                dl = e.GetExchangeDistributionList()
                entries = dl.GetExchangeDistributionListMembers() if dl is not None else e.Members
            except Exception:  # noqa: BLE001
                entries = e.Members
            for m in entries or []:
                members.append(clean({"name": m.Name, "email": self._smtp(m, m.Address), "kind": self._kind(m)}))
            out["members"] = members
            return out
        try:
            u = e.GetExchangeUser()
        except Exception:  # noqa: BLE001
            u = None
        if u is not None:
            out.update(clean({
                "first_name": u.FirstName, "last_name": u.LastName, "alias": u.Alias,
                "company": u.CompanyName, "mobile_phone": u.MobileTelephoneNumber,
                "address": ", ".join(x for x in (u.StreetAddress, u.City, u.StateOrProvince,
                                                 u.PostalCode) if x),
            }))
            try:
                m = u.GetExchangeUserManager()
                if m is not None:
                    out["manager"] = {"name": m.Name, "email": m.PrimarySmtpAddress}
            except Exception:  # noqa: BLE001
                pass
            try:
                reports = u.GetDirectReports()
                if reports is not None and reports.Count:
                    out["direct_reports"] = [{"name": d.Name, "email": self._smtp(d, d.Address)} for d in reports]
            except Exception:  # noqa: BLE001
                pass
            try:
                groups = u.GetMemberOfList()
                if groups is not None and groups.Count:
                    out["member_of"] = [g.Name for g in groups]
            except Exception:  # noqa: BLE001
                pass
        return out

    # -- contacts ---------------------------------------------------------
    def _typed_folder(self, path: str | None, default: int, kind: int, label: str):
        if not path:
            return self.session().GetDefaultFolder(default)
        f = self._folder(path)
        if f.DefaultItemType != kind:
            raise OutlookError(f"{path_of(f)!r} is not a {label} folder.")
        return f

    def _typed_item(self, id: str, prefix: str, label: str):
        item = self._item(id)
        if not str(item.MessageClass).startswith(prefix):
            raise OutlookError(f"That item is not a {label} ({item.MessageClass}).")
        return item

    def list_contacts(self, folder, query, limit, offset) -> dict[str, Any]:
        from . import clean
        f = self._typed_folder(folder, OL_FOLDER_CONTACTS, 2, "contacts")
        found = list(self._contact_rows(f, query))
        rows = [clean({**c, "email": self._contact_address(c["email"], c["shown"], ask=False), "shown": None, "lasting_id": None}) for c in found[offset:offset + limit]]
        return {"folder": path_of(f), "total": len(found), "offset": offset, "contacts": rows}

    @staticmethod
    def _contact_rows(f, query: str | None) -> Iterator[dict[str, Any]]:
        """The contacts of a folder by name, those that fit `query`. They are
        compared here: to Outlook's own filter "Jose" is not "José"."""
        from . import finder
        hit = finder(query) if query else None
        table = f.GetTable()
        cols = table.Columns
        cols.RemoveAll()
        for c in ("EntryID", "FullName", "CompanyName", "Email1Address", DASL_EMAIL1_SHOWN, "BusinessTelephoneNumber", "MobileTelephoneNumber",
                  "MessageClass", PR_LONG_ID):
            cols.Add(c)
        table.Sort("[FileAs]")
        while not table.EndOfTable:
            for id, name, company, email, shown, business, mobile, cls, lasting in table.GetArray(200):
                # Exchange's own address of a colleague says nothing; what is shown for it has the real one.
                if hit is None or hit(name, company, shown if str(email or "").startswith("/") else email):
                    yield {"id": id, "lasting_id": bytes(lasting).hex().upper() if lasting else id, "name": name, "company": company, "email": email, "shown": shown, "business_phone": business,
                           "mobile_phone": mobile, "kind": "contact group" if str(cls).startswith("IPM.DistList") else None}

    def _contact_address(self, address: str | None, shown: str | None, ask: bool = True) -> str | None:
        """A contact's e-mail address. One added from the address book has
        Exchange's own, "/o=ExchangeLabs/...": the address that stands for now,
        or the one shown with it, "Ben Cohen (ben@example.com)". Asking takes
        8 ms, too long for a list of contacts."""
        if not address or not address.startswith("/"):
            return address or None
        m = re.search(r"[^\s()<>]+@[^\s()<>]+", shown or "")
        if ask or not m:
            try:
                r = self.session().CreateRecipient(address)
                now = self._smtp(r.AddressEntry) if r.Resolve() else ""
                if now and not now.startswith("/"):
                    return now
            except Exception:  # noqa: BLE001 - offline, or no longer there
                pass
        return m[0] if m else address

    def get_contact(self, id: str) -> dict[str, Any]:
        from . import clean
        c = self._item(id)
        if not str(c.MessageClass).startswith(("IPM.Contact", "IPM.DistList")):
            raise OutlookError(f"That item is not a contact ({c.MessageClass}).")
        if str(c.MessageClass).startswith("IPM.DistList"):
            members = []
            for i in range(1, c.MemberCount + 1):
                m = c.GetMember(i)
                members.append({"name": m.Name, "email": self._smtp(m.AddressEntry, m.Address)})
            return {"id": id, "kind": "contact group", "name": c.DLName, "members": members,
                    "folder": path_of(c.Parent)}
        emails = [self._contact_address(address, shown) for address, shown in (
            (c.Email1Address, c.Email1DisplayName), (c.Email2Address, c.Email2DisplayName), (c.Email3Address, c.Email3DisplayName)) if address]
        return clean({
            "id": id, "kind": "contact", "name": c.FullName, "first_name": c.FirstName,
            "last_name": c.LastName, "company": c.CompanyName, "job_title": c.JobTitle,
            "department": c.Department, "emails": emails,
            "business_phone": c.BusinessTelephoneNumber, "mobile_phone": c.MobileTelephoneNumber,
            "home_phone": c.HomeTelephoneNumber, "business_address": c.BusinessAddress,
            "notes": c.Body,
            "categories": categories_of(c),
            "folder": path_of(c.Parent),
        })

    @staticmethod
    def _set_contact(c, p) -> None:
        categories = None if p.categories is None else plain_names(p.categories)  # may refuse, so before any change
        simple = {"first_name": "FirstName", "last_name": "LastName", "company": "CompanyName",
                  "job_title": "JobTitle", "department": "Department",
                  "business_phone": "BusinessTelephoneNumber", "mobile_phone": "MobileTelephoneNumber",
                  "home_phone": "HomeTelephoneNumber", "business_address": "BusinessAddress",
                  "notes": "Body"}
        for field, prop in simple.items():
            value = getattr(p, field)
            if value is not None:
                setattr(c, prop, value)
        if p.emails is not None:
            for n in (1, 2, 3):
                setattr(c, f"Email{n}Address", p.emails[n - 1] if n <= len(p.emails) else "")
        if categories is not None:
            set_categories_of(c, categories)

    def create_contact(self, p) -> dict[str, Any]:
        f = self._typed_folder(p.folder, OL_FOLDER_CONTACTS, 2, "contacts")
        c = f.Items.Add(2)  # olContactItem, in that folder
        self._set_contact(c, p)
        c.Save()
        return self.get_contact(c.EntryID)

    def update_contact(self, p) -> dict[str, Any]:
        c = self._typed_item(p.id, "IPM.Contact", "contact")
        self._set_contact(c, p)
        c.Save()
        return self.get_contact(p.id)

    def delete_contact(self, id: str) -> dict[str, Any]:
        c = self._item(id)
        if not str(c.MessageClass).startswith(("IPM.Contact", "IPM.DistList")):
            raise OutlookError(f"That item is not a contact ({c.MessageClass}).")
        self._not_deleted(c)
        name = c.FullName if str(c.MessageClass).startswith("IPM.Contact") else c.DLName
        c.Delete()
        return {"deleted": True, "name": name, "where": "Deleted Items"}

    # -- tasks ------------------------------------------------------------
    @staticmethod
    def _task_row(t) -> dict[str, Any]:
        from . import clean
        return clean({
            "id": t.EntryID, "subject": t.Subject,
            "due": (iso(t.DueDate) or "")[:10] or None,
            "start": (iso(t.StartDate) or "")[:10] or None,
            "status": TASK_STATUS.get(t.Status, str(t.Status)),
            "completed": bool(t.Complete),
            "priority": IMPORTANCE.get(t.Importance, "normal"),
        })

    def list_tasks(self, folder, include_completed, limit) -> dict[str, Any]:
        f = self._typed_folder(folder, OL_FOLDER_TASKS, 3, "tasks")
        items = f.Items
        if not include_completed:
            items = items.Restrict("[Complete] = False")
        tasks = []
        for t in items:
            if not str(t.MessageClass).startswith("IPM.Task"):
                continue
            tasks.append(self._task_row(t))
        # Due first, by date; then those without a due date.
        tasks.sort(key=lambda t: (t.get("due") is None, t.get("due") or "", t.get("subject") or ""))
        return {"folder": path_of(f), "count": min(len(tasks), limit), "more": len(tasks) > limit,
                "tasks": tasks[:limit]}

    def get_task(self, id: str) -> dict[str, Any]:
        from . import clean
        t = self._typed_item(id, "IPM.Task", "task")
        out = self._task_row(t)
        out["id"] = id
        out.update(clean({
            "percent_complete": t.PercentComplete,
            "completed_on": (iso(t.DateCompleted) or "")[:10] or None if t.Complete else None,
            "reminder": iso(t.ReminderTime) if t.ReminderSet else None,
            "body": t.Body,
            "categories": categories_of(t),
            "folder": path_of(t.Parent),
        }))
        return out

    @staticmethod
    def _set_task(t, p) -> None:
        categories = None if p.categories is None else plain_names(p.categories)  # may refuse, so before any change
        if p.subject is not None:
            t.Subject = p.subject
        if p.start is not None:
            t.StartDate = com_time(p.start)
        if p.due is not None:
            t.DueDate = com_time(p.due)
        if p.reminder is not None:
            t.ReminderSet = True
            t.ReminderTime = com_time(p.reminder)
        if p.priority is not None:
            t.Importance = {"low": 0, "normal": 1, "high": 2}[p.priority]
        if p.body is not None:
            t.Body = p.body
        if categories is not None:
            set_categories_of(t, categories)

    def create_task(self, p) -> dict[str, Any]:
        f = self._typed_folder(p.folder, OL_FOLDER_TASKS, 3, "tasks")
        t = f.Items.Add(3)  # olTaskItem
        self._set_task(t, p)
        t.Save()
        return self.get_task(t.EntryID)

    def update_task(self, p) -> dict[str, Any]:
        t = self._typed_item(p.id, "IPM.Task", "task")
        self._set_task(t, p)
        finish = (p.completed is True or p.percent_complete == 100) and not t.Complete
        repeats, due = bool(t.IsRecurring), iso(t.DueDate)
        dated = repeats and not finish and (p.due or p.start) is not None
        there = t.Parent.Items.Count if dated else 0
        if finish:  # once: MarkComplete and 100 percent would each finish a turn of a repeating task
            t.MarkComplete()
        elif p.percent_complete is not None:
            t.PercentComplete = p.percent_complete
        if p.completed is False and t.Complete:
            t.Complete = False
            t.Status = 1 if (p.percent_complete or 0) > 0 else 0
            if p.percent_complete is None:
                t.PercentComplete = 0
        t.Save()
        out = self.get_task(p.id)
        if finish and repeats and not t.Complete:
            # Outlook moves a repeating task on to its next turn, under the
            # same id, and keeps the finished turn as a task of its own. A new
            # due date given in the same call is that turn's (docs/PROBES.md),
            # so `due`, read after it was set, names the turn that is done.
            out["completed_turn"] = {"due": due[:10] if due else None}
            out["note"] = ("This task repeats. The turn" + (f" due {due[:10]}" if due else "") + " is marked done; the id "
                           "now stands for the next one" + (f", due {out['due']}" if out.get("due") else "")
                           + ", which is open. Mark it again only when that one is done too.")
            if any(x is not None for x in (p.subject, p.body, p.categories, p.priority)):
                out["note"] += " The other changes in this call are in both turns."
            if p.start or p.due:
                out["note"] += " The new dates are the finished turn's alone."
        elif dated and t.Parent.Items.Count > there:  # a turn moved to another day becomes a task of its own
            out["note"] = ("This task repeats. Outlook gave the new date to this turn alone, now a task of its own"
                           + (f" due {p.due.isoformat()}" if p.due else "") + " (outlook_list_tasks shows it); the id now "
                           "stands for the next turn" + (f", due {out['due']}" if out.get("due") else "")
                           + ". Making the change again would split that one off too.")
        return out

    def delete_task(self, id: str) -> dict[str, Any]:
        t = self._typed_item(id, "IPM.Task", "task")
        self._not_deleted(t)
        subject = t.Subject
        t.Delete()
        return {"deleted": True, "subject": subject, "where": "Deleted Items"}

    # -- organizing mail --------------------------------------------------
    def _mail(self, id: str):
        item = self._item(id)
        try:
            kind = item.Parent.DefaultItemType
        except Exception:  # noqa: BLE001
            kind = 0
        if kind == 1:
            raise OutlookError("That is an event: set its categories with outlook_update_event, "
                               "which also works on a meeting you were invited to.")
        if kind != 0:
            raise OutlookError("That item is not in a mail folder; use the calendar, contact or task tools.")
        return item

    def mark_read(self, ids, read) -> dict[str, Any]:
        from . import each

        def work(i):
            m = self._mail(i)
            if bool(m.UnRead) == read:
                m.UnRead = not read
                m.Save()
            return {"read": read}
        return each(ids, work)

    def flag_messages(self, ids, flag, due) -> dict[str, Any]:
        from . import each

        def work(i):
            m = self._mail(i)
            if not getattr(m, "Sent", True):
                raise OutlookError("A draft can't be flagged until it is sent (Outlook's rule).")
            if flag == "clear":
                m.ClearTaskFlag()
            elif flag == "complete":
                m.MarkAsTask(OL_MARK_COMPLETE)
            else:
                m.MarkAsTask(OL_MARK_NO_DATE)
                if due:
                    m.TaskStartDate = com_time(min(due, dt.date.today()))
                    m.TaskDueDate = com_time(due)
            m.Save()
            out = {"flag": flag}
            if due:
                out["due"] = due.isoformat()
            return out
        return each(ids, work)

    def _category_colors(self, names) -> dict[str, str]:
        """Each name's color in Outlook's list; "none" for a name not in it."""
        from ..tools import COLORS
        have = {str(c.Name).casefold(): c.Color for c in self.session().Categories}
        out = {}
        for n in names:
            color = have.get(n.casefold())
            out[n] = (COLORS[color] if color is not None and 0 <= color < len(COLORS)
                      else "none" if color is None else str(color))
        return out

    def _category_names(self) -> list[str]:
        return [c.Name for c in self.session().Categories]

    def _check_categories(self, names) -> list[str]:
        """The names in Outlook's own spelling; a name Outlook doesn't have is
        refused. Names match whatever their case, so "work" is saved as "Work"."""
        have = {n.casefold(): n for n in self._category_names()}
        missing = [n for n in names if n.casefold() not in have]
        if missing:
            raise OutlookError("No such categories: " + ", ".join(repr(n) for n in missing)
                               + ". outlook_create_category adds one.")
        return list(dict.fromkeys(have[n.casefold()] for n in names))  # "work", "Work": once

    def set_categories(self, ids, add, remove, replace) -> dict[str, Any]:
        from . import each, merge_categories
        add = self._check_categories(add)
        if replace is not None:
            replace = self._check_categories(replace)

        def work(i):
            m = self._mail(i)
            current = categories_of(m)
            new = merge_categories(current, add, remove, replace)
            if new != current:
                set_categories_of(m, new)
                m.Save()
            return {"categories": new}
        return each(ids, work)

    def _mail_folder(self, path: str, posts: bool = False):
        """The folder, which must be for mail; to look in, one of posts will do."""
        f = self._folder(path)
        if f.DefaultItemType not in ((0, 6) if posts else (0,)):
            kind = ITEM_TYPES.get(f.DefaultItemType)
            tool = {"calendar": "events", "contacts": "contacts", "tasks": "tasks"}.get(kind)
            raise OutlookError(f"{path_of(f)!r} is not a mail folder." + (f" outlook_list_{tool} lists what is in it." if tool else ""))
        return f

    def move_messages(self, ids, folder) -> dict[str, Any]:
        from . import each, told_once
        dest = self._mail_folder(folder)

        def work(i):
            m = self._mail(i)
            if m.Parent.EntryID == dest.EntryID:
                return {"new_id": i, "note": "already there"}
            came = path_of(m.Parent)
            return {"new_id": m.Move(dest).EntryID, "from_folder": came}
        out = each(ids, work)
        out["folder"] = path_of(dest)
        return told_once(out, "from_folder")

    def _deleted_items(self, store):
        try:
            return store.GetDefaultFolder(OL_FOLDER_DELETED)
        except Exception:  # noqa: BLE001
            return None

    def _in_deleted(self, folder) -> bool:
        bin_ = self._deleted_items(folder.Store)
        if bin_ is None:
            return False
        f = folder
        for _ in range(30):  # Deleted Items itself or a folder inside it
            if f.EntryID == bin_.EntryID:
                return True
            try:
                f = f.Parent
                f.EntryID
            except Exception:  # noqa: BLE001 - reached the store
                return False
        return False

    def _not_deleted(self, item) -> None:
        try:
            gone = self._in_deleted(item.Parent)
        except Exception as exc:  # noqa: BLE001 - (a mailbox with no Deleted Items of its own does not come here)
            raise OutlookError(f"Outlook can't say which folder that is in, so it was not deleted: {reason(exc)}") from None
        if gone:
            raise OutlookError("Already in Deleted Items: deleting it again is permanent, "
                               "which is left to you in Outlook.")

    def delete_messages(self, ids) -> dict[str, Any]:
        from . import NOT_FOUND_AGAIN, each, told_once
        gone = Gone(self, len(ids))

        def work(i):
            m = self._mail(i)
            self._not_deleted(m)
            return gone.delete(m, i)
        out = each(ids, work)
        found = gone.found()
        for r in out["results"]:
            r |= found[r["id"]]
        if any(r["new_id"] is None for r in out["results"]):
            out["note"] = NOT_FOUND_AGAIN
        return told_once(out, "from_folder", "where")

    def list_categories(self) -> dict[str, Any]:
        from ..tools import COLORS
        out = []
        for c in self.session().Categories:
            color = c.Color
            out.append({"name": c.Name, "color": COLORS[color] if 0 <= color < len(COLORS) else str(color)})
        return {"categories": out}

    def create_category(self, name, color) -> dict[str, Any]:
        from ..tools import COLORS
        if name.casefold() in {n.casefold() for n in self._category_names()}:
            raise OutlookError(f"There is already a category {name!r}.")
        self.session().Categories.Add(name, COLORS.index(color))
        return {"created": name, "color": color}

    def _category(self, name: str):
        for c in self.session().Categories:
            if str(c.Name).casefold() == name.casefold():
                return c
        raise OutlookError(f"No category named {name!r} (outlook_list_categories lists them).")

    def update_category(self, name, new_name, color) -> dict[str, Any]:
        from ..tools import COLORS
        c = self._category(name)
        if new_name and new_name.casefold() != name.casefold() and \
                new_name.casefold() in {n.casefold() for n in self._category_names()}:
            raise OutlookError(f"There is already a category {new_name!r}.")
        if new_name:
            c.Name = new_name
        if color:
            c.Color = COLORS.index(color)
        return {"name": c.Name, "color": COLORS[c.Color] if 0 <= c.Color < len(COLORS) else str(c.Color),
                **({"note": "Messages filed under the old name keep it; Outlook shows it as a "
                    "category not in the list."} if new_name and new_name != name else {})}

    def delete_category(self, name) -> dict[str, Any]:
        c = self._category(name)
        real = c.Name
        self.session().Categories.Remove(c.CategoryID)
        return {"deleted": real, "note": "Messages that have it keep the name, without a color, "
                "as a category not in the list."}

    def _special(self, folder) -> bool:
        """Outlook's own folders (Inbox, Sent Items, Calendar...) or a store's root."""
        store = folder.Store
        if folder.EntryID == store.GetRootFolder().EntryID:
            return True
        own = (self._own_folder(store, kind) for kind in DEFAULT_FOLDER_KINDS)
        return any(f is not None and f.EntryID == folder.EntryID for f in own)

    def create_folder(self, parent, name) -> dict[str, Any]:
        p = self._folder(parent)
        at_top = p.EntryID == p.Store.GetRootFolder().EntryID
        if not at_top and p.DefaultItemType != 0:
            raise OutlookError(f"{path_of(p)!r} is not a mail folder.")
        if any(f.Name.strip().casefold() == name.casefold() for f in p.Folders):
            raise OutlookError(f"{path_of(p)!r} already has a folder {name!r}.")
        if at_top:
            self._not_a_default(p.Store, name)
        f = p.Folders.Add(name, OL_FOLDER_INBOX)  # a mail folder
        self.forget_folders()
        return {"created": path_of(f)}

    def rename_folder(self, folder, name) -> dict[str, Any]:
        f = self._folder(folder)
        if self._special(f):
            raise OutlookError(f"{path_of(f)!r} is one of Outlook's own folders; it can't be renamed here.")
        old = path_of(f)
        if old.count("/") == 1 and default_name(name) != default_name(f.Name):
            self._not_a_default(f.Store, name)
        f.Name = name
        self.forget_folders()
        return {"renamed": old, "now": path_of(f)}

    def _deletable(self, folder):
        f = self._folder(folder)
        if self._special(f):
            raise OutlookError(f"{path_of(f)!r} is one of Outlook's own folders; it can't be deleted.")
        if self._in_deleted(f.Parent) or self._in_deleted(f):
            raise OutlookError("That folder is already in Deleted Items: deleting it again is "
                               "permanent, which is left to you in Outlook.")
        return f

    def folder_contents(self, folder) -> dict[str, Any]:
        """How much a folder that may be deleted holds, its subfolders included."""
        f = self._deletable(folder)
        items, inside, left = 0, 0, [f]
        while left:
            x = left.pop()
            try:
                items += x.Items.Count
                more = list(x.Folders)
            except Exception as exc:  # noqa: BLE001
                raise OutlookError(f"Outlook can't say how much is in {path_of(x)!r}, so nothing was deleted: {reason(exc)}") from None
            left += more
            inside += len(more)
        return {"folder": path_of(f), "items": items, "subfolders": inside}

    def delete_folder(self, folder) -> dict[str, Any]:
        f = self._deletable(folder)
        path, count = path_of(f), f.Items.Count
        f.Delete()
        self.forget_folders()
        return {"deleted": path, "items": count, "where": "Deleted Items"}

    # -- mailbox settings -------------------------------------------------
    # Classic Outlook has no supported way to read or set automatic replies:
    # the old way (PR_OOF_STATE on the store plus the hidden "OofTemplate" item
    # in the Inbox) is accepted and reads back, but Exchange Online never sent
    # a reply (2026-12-17). Saying so beats a setting that silently does nothing.
    NO_AUTO_REPLY = ("Automatic replies can't be {what} from classic Outlook on Windows: "
                     "Outlook's scripting has no working way to reach them. Use File > "
                     "Automatic Replies in Outlook.")

    def get_auto_reply(self, account) -> dict[str, Any]:
        raise OutlookError(self.NO_AUTO_REPLY.format(what="read"))

    def set_auto_reply(self, p) -> dict[str, Any]:
        raise OutlookError(self.NO_AUTO_REPLY.format(what="set"))

    def _moves_to_deleted(self, r) -> bool:
        """Exchange keeps a rule's "delete" as a move to Deleted Items."""
        try:
            a = r.Actions.MoveToFolder
            if not a.Enabled or a.Folder is None:
                return False
            bin_ = self._deleted_items(a.Folder.Store)
            return bin_ is not None and a.Folder.EntryID == bin_.EntryID
        except Exception:  # noqa: BLE001
            return False

    @staticmethod
    def _rule_parts(parts, kind: str, names: dict[int, str], values: dict[str, Any]) -> dict[str, Any]:
        """What is turned on in a rule's conditions, exceptions or actions: with its
        value where `values` reads one, and the names of the rest in `other`."""
        out: dict[str, Any] = {}
        other = []
        for x in parts:
            name = "unknown"
            try:
                if not x.Enabled:
                    continue
                name = names.get(getattr(x, kind), name)
                if name in values:
                    out[name] = values[name]()
                else:
                    other.append(name)
            except Exception:  # noqa: BLE001 - such as a folder that is gone
                other.append(name + " (can't be read)")
        return {**out, **({"other": other} if other else {})}

    def _rule_summary(self, r) -> dict[str, Any]:
        from . import clean

        def conditions(c) -> dict[str, Any]:
            return self._rule_parts(c, "ConditionType", RULE_CONDITIONS, {
                "senders": lambda: [x.Name for x in c.From.Recipients], "sent_to": lambda: [x.Name for x in c.SentTo.Recipients],
                "subject_contains": lambda: list(c.Subject.Text), "body_contains": lambda: list(c.Body.Text), "has_attachment": lambda: True})
        a = r.Actions
        actions = self._rule_parts(a, "ActionType", RULE_ACTIONS, {
            "move_to": lambda: path_of(a.MoveToFolder.Folder), "copy_to": lambda: path_of(a.CopyToFolder.Folder),
            "categories": lambda: list(a.AssignToCategory.Categories), "delete": lambda: True, "stop": lambda: True,
            "forward_to": lambda: [x.Name for x in a.Forward.Recipients], "redirect_to": lambda: [x.Name for x in a.Redirect.Recipients]})
        if "move_to" in actions and self._moves_to_deleted(r):
            del actions["move_to"]
            actions["delete"] = True
        return clean({
            "name": r.Name, "enabled": bool(r.Enabled), "order": r.ExecutionOrder,
            "kind": "send" if r.RuleType == 1 else "receive",
            "runs_on_server": not bool(r.IsLocalRule),
            "conditions": conditions(r.Conditions), "exceptions": conditions(r.Exceptions) or None, "actions": actions,
        })

    def list_rules(self, store) -> dict[str, Any]:
        s = self._store(store)
        rules = s.GetRules()
        return {"store": s.DisplayName, "rules": [self._rule_summary(r) for r in rules]}

    def _rule(self, rules, name: str):
        found = [r for r in rules if r.Name.casefold() == name.casefold()]
        if not found:
            raise OutlookError(f"No rule {name!r}. Rules: " + (", ".join(repr(r.Name) for r in rules) or "none"))
        if len(found) > 1:
            raise OutlookError(f"{len(found)} rules are named {name!r}; rename them in Outlook first.")
        return found[0]

    def create_rule(self, p) -> dict[str, Any]:
        from ..tools import check_run_now
        s = self._store(p.store)
        if p.categories:
            p = p.model_copy(update={"categories": self._check_categories(p.categories)})
        move = self._mail_folder(p.move_to) if p.move_to else None
        copy = self._mail_folder(p.copy_to) if p.copy_to else None
        if p.run_now and (p.move_to or p.delete):
            check_run_now(s.GetDefaultFolder(OL_FOLDER_INBOX).Items.Count, p.confirmed_count, "delete" if p.delete else "move")
        rules = s.GetRules()
        if any(r.Name.casefold() == p.name.casefold() for r in rules):
            raise OutlookError(f"There is already a rule {p.name!r}.")
        senders, sent_to = self._rule_people(p.senders), self._rule_people(p.sent_to)
        r = rules.Create(p.name, 0)  # olRuleReceive
        self._set_rule(r, senders=senders, sent_to=sent_to, subject_contains=p.subject_contains,
                       body_contains=p.body_contains, has_attachment=p.has_attachment or None,
                       move=move, copy=copy, categories=p.categories, delete=p.delete or None,
                       stop=p.stop or None)
        r.Enabled = p.enabled
        try:
            rules.Save(False)
        except Exception as exc:  # noqa: BLE001 - drop the unsaved rule, report Outlook's reason
            try:
                rules.Remove(p.name)
            except Exception:  # noqa: BLE001
                pass
            raise OutlookError(f"Outlook refused the rule: {reason(exc)}") from None
        out = self._rule_summary(self._rule(s.GetRules(), p.name))
        if p.run_now:
            inbox = s.GetDefaultFolder(OL_FOLDER_INBOX)
            try:
                self._rule(s.GetRules(), p.name).Execute(True, inbox)
                out["ran_on"] = path_of(inbox)
            except Exception as exc:  # noqa: BLE001 - an error alone would have it made again
                out["not_run"] = (f"The rule is saved, but running it on the Inbox failed: {reason(exc)}. Some messages may have been "
                                  "taken already. Don't create it again: it can be run from Outlook's own Rules window.")
        return out

    def _rule_people(self, people: list[str] | None) -> list[str] | None:
        """Addresses for names, resolved one by one: Recipients.ResolveAll inside
        a rule opens Outlook's "Check Names" dialog for a name it doesn't know."""
        if people is None:
            return None
        out, unresolved = [], []
        for who in people:
            r0 = self.session().CreateRecipient(who)
            if r0.Resolve():
                out.append(self._smtp(r0.AddressEntry, r0.Address) or who)
            else:
                unresolved.append(who)
        if unresolved:
            raise OutlookError("Outlook cannot find " + ", ".join(repr(u) for u in unresolved)
                               + " (outlook_find_people looks names up); the rule was not changed.")
        return out

    @staticmethod
    def _set_rule(r, *, senders=None, sent_to=None, subject_contains=None, body_contains=None,
                  has_attachment=None, move=None, clear_move=False, copy=None, clear_copy=False,
                  categories=None, delete=None, stop=None) -> None:
        """Set the parts given (None leaves a part as it is; an empty list or
        False turns it off)."""
        c, a = r.Conditions, r.Actions
        for cond, people in ((c.From, senders), (c.SentTo, sent_to)):
            if people is None:
                continue
            while cond.Recipients.Count:
                cond.Recipients.Remove(1)
            for who in people:
                cond.Recipients.Add(who)
            if people:
                cond.Recipients.ResolveAll()
            cond.Enabled = bool(people)
        for cond, words in ((c.Subject, subject_contains), (c.Body, body_contains)):
            if words is None:
                continue
            if words:
                cond.Text = list(words)
            cond.Enabled = bool(words)
        if has_attachment is not None:
            c.HasAttachment.Enabled = has_attachment
        for act, folder, clear in ((a.MoveToFolder, move, clear_move), (a.CopyToFolder, copy, clear_copy)):
            if folder is not None:
                set_ref(act, "Folder", folder)
                act.Enabled = True
            elif clear:
                act.Enabled = False
        if categories is not None:
            if categories:
                a.AssignToCategory.Categories = list(categories)
            a.AssignToCategory.Enabled = bool(categories)
        if delete is not None:
            a.Delete.Enabled = delete
        if stop is not None:
            a.Stop.Enabled = stop

    def update_rule(self, p) -> dict[str, Any]:
        s = self._store(p.store)
        rules = s.GetRules()
        r = self._rule(rules, p.name)
        if p.new_name and p.new_name.casefold() != r.Name.casefold() and \
                any(x.Name.casefold() == p.new_name.casefold() for x in rules):
            raise OutlookError(f"There is already a rule {p.new_name!r}.")
        if p.categories:
            p = p.model_copy(update={"categories": self._check_categories(p.categories)})
        move = self._mail_folder(p.move_to) if p.move_to else None
        copy = self._mail_folder(p.copy_to) if p.copy_to else None
        c, a = r.Conditions, r.Actions
        stop_type = a.Stop.ActionType

        def acts() -> bool:  # does anything but stop
            return any(x.Enabled and x.ActionType != stop_type for x in a)
        # A rule may be for every message, only stop, or do what Outlook tells no program.
        chose, acted, stopped = any(x.Enabled for x in c), acts(), a.Stop.Enabled
        self._set_rule(r, senders=self._rule_people(p.senders), sent_to=self._rule_people(p.sent_to),
                       subject_contains=p.subject_contains, body_contains=p.body_contains,
                       has_attachment=p.has_attachment, move=move, clear_move=p.move_to == "",
                       copy=copy, clear_copy=p.copy_to == "", categories=p.categories,
                       delete=p.delete, stop=p.stop)
        if p.delete is False and self._moves_to_deleted(r):
            r.Actions.MoveToFolder.Enabled = False
        if p.delete and self._moves_to_deleted(r):
            pass  # already deletes
        elif p.delete and p.move_to is None and r.Actions.MoveToFolder.Enabled:
            raise OutlookError("The rule moves messages to a folder; `delete` would move them "
                               "too. Give move_to \"\" with it. Nothing was changed.")
        if p.enabled is not None:
            r.Enabled = p.enabled
        if p.order is not None:
            r.ExecutionOrder = min(p.order, rules.Count)
        if p.new_name:
            r.Name = p.new_name
        if chose and not any(x.Enabled for x in c):
            raise OutlookError("The rule would have no condition left, so it would act on every "
                               "message; nothing was changed.")
        if not acts() and (acted or stopped and not a.Stop.Enabled):
            raise OutlookError("The rule would have no action left (only \"stop\"); nothing was "
                               "changed. To stop it, turn it off with enabled false or delete it.")
        if a.Delete.Enabled and a.MoveToFolder.Enabled and not self._moves_to_deleted(r):
            raise OutlookError("`delete` and `move_to` both move the message; keep one. Nothing "
                               "was changed.")
        name = r.Name
        try:
            rules.Save(False)
        except Exception as exc:  # noqa: BLE001
            raise OutlookError(f"Outlook refused the change, so nothing was changed: {reason(exc)}") from None
        return self._rule_summary(self._rule(s.GetRules(), name))

    def enable_rule(self, store, name, enabled) -> dict[str, Any]:
        s = self._store(store)
        rules = s.GetRules()
        r = self._rule(rules, name)
        r.Enabled = enabled
        rules.Save(False)
        return {"name": r.Name, "enabled": enabled}

    def delete_rule(self, store, name) -> dict[str, Any]:
        s = self._store(store)
        rules = s.GetRules()
        r = self._rule(rules, name)
        summary = self._rule_summary(r)
        rules.Remove(r.Name)
        rules.Save(False)
        return {"deleted": summary}

    # -- signatures (files Outlook keeps in %APPDATA%\Microsoft\Signatures) --
    @staticmethod
    def _signature_dir():
        import os
        return os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Signatures")

    def list_signatures(self) -> dict[str, Any]:
        import os
        d = self._signature_dir()
        names = set()
        if os.path.isdir(d):
            for f in os.listdir(d):
                stem, ext = os.path.splitext(f)
                if ext.lower() in (".htm", ".html", ".txt", ".rtf"):
                    names.add(stem)
        return {"signatures": sorted(names, key=str.casefold)}

    def get_signature(self, name) -> dict[str, Any]:
        # Only one of those listed: the name becomes a file's, and one such as
        # "..\\notes" would be a file elsewhere.
        names = self.list_signatures()["signatures"]
        real = name if name in names else next((n for n in names if n.casefold() == name.strip().casefold()), None)
        if real is None:
            raise OutlookError(f"No signature {name!r}. Signatures: " + ", ".join(repr(n) for n in names))
        return self._read_signature(real)

    def _read_signature(self, name: str) -> dict[str, Any]:
        """The files of a signature, by its name from list_signatures."""
        import os

        from ..extract import decode
        out: dict[str, Any] = {"name": name}

        def read(ext):
            path = os.path.join(self._signature_dir(), name + ext)
            if not os.path.isfile(path):
                return None
            with open(path, "rb") as f:
                return decode(f.read(), html=ext == ".htm")
        text, html = read(".txt"), read(".htm")
        if text is None and html is None:
            raise OutlookError(f"The signature {name!r} has no .txt or .htm file to read.")
        if text is not None:
            out["text"] = text.rstrip()
        if html is not None:
            out["html"] = html
        return out

    def create_signature(self, name, text) -> dict[str, Any]:
        import os
        from . import text_to_html
        d = self._signature_dir()
        os.makedirs(d, exist_ok=True)
        if any(os.path.exists(os.path.join(d, name + ext)) for ext in (".htm", ".txt", ".rtf")):
            raise OutlookError(f"There is already a signature {name!r}; it was left alone.")
        with open(os.path.join(d, name + ".txt"), "w", encoding="utf-16", newline="\r\n") as f:
            f.write(text.replace("\r\n", "\n"))
        with open(os.path.join(d, name + ".htm"), "w", encoding="utf-8") as f:
            f.write('<html><head><meta charset="utf-8"></head><body>' + text_to_html(text) + "</body></html>")
        return {"created": name}
