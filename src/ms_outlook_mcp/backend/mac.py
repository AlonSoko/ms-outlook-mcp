"""Legacy Outlook for Mac, through Apple Events.

New Outlook for Mac cannot be scripted: its accounts are invisible to Apple
Events. The server checks for it and says how to switch back.

Lists are read in bulk (one Apple Event per property for many messages):
576 subjects took 24 ms that way and 4.8 s one message at a time. In a big
folder that is done for the page asked for, not for all of it.
"""

from __future__ import annotations

import contextlib
import datetime as dt
import itertools
import re
import subprocess
import time
from types import SimpleNamespace
from typing import Any

from ..errors import OutlookError, no_answer, reason, unexpected
from ..recurrence import WHICH, Unclear, around, begins, changed, closest, identity, occurrences, pattern, planned_at
from ..search import words
from . import descend, name_in_path, other_inbox, same_name, split_path, written
from . import CHANGED_ONES, DAYS_ONLY, DEFAULT_FOLDERS, UNCHECKED_ONES, as_signature, body_of, default_name

APP_NAME = "Microsoft Outlook"
ACCOUNT_KINDS = ("exchange_accounts", "imap_accounts", "pop_accounts")
ON_MY_COMPUTER = "On My Computer"
# The ids of On My Computer's own folders, which no property names.
LOCAL_FOLDERS = {"inbox": 1, "outbox": 2, "sent_items": 3, "drafts": 4, "deleted_items": 5, "junk_mail": 6}
LOCAL_DELETED_ITEMS = LOCAL_FOLDERS["deleted_items"]
NO_SUCH_OBJECT = -1728
NO_SUCH_DATE = -10008  # `get occurrence of`, for a time at which a series has none
# Outlook takes a series further apart, and Exchange does not: it then takes no
# other new event of that calendar either, until the series is deleted.
MOST_MONTHS = 996
NOT_RUNNING = ("Outlook is not running. Open Outlook and try again; this server never "
               "starts it itself.")
NEW_OUTLOOK = ("Outlook is in New Outlook mode, which cannot be scripted. Switch to legacy "
               "Outlook: in Outlook choose Outlook > Legacy Outlook (or turn off \"New "
               "Outlook\" in the Help menu), then try again.")


# Outlook's category colors as 8-bit RGB, for making a category on the Mac.
MAC_COLORS = {
    "red": (232, 83, 80), "orange": (244, 152, 45), "peach": (255, 202, 76), "yellow": (255, 241, 0),
    "green": (74, 182, 63), "teal": (64, 189, 149), "olive": (133, 154, 82), "blue": (50, 103, 184),
    "purple": (97, 61, 180), "maroon": (163, 78, 120), "steel": (196, 204, 221), "dark_steel": (140, 156, 189),
    "gray": (196, 196, 196), "dark_gray": (165, 165, 165), "black": (28, 28, 28), "dark_red": (175, 30, 37),
    "dark_orange": (177, 79, 13), "dark_peach": (171, 123, 5), "dark_yellow": (153, 148, 0),
    "dark_green": (53, 121, 43), "dark_teal": (46, 125, 100), "dark_olive": (95, 108, 58),
    "dark_blue": (42, 81, 145), "dark_purple": (80, 50, 143), "dark_maroon": (130, 55, 95),
}


def _flag_done():
    # "completed" names three enumerators in the dictionary; appscript picks
    # another one, so the to-do flag's is given by its code.
    import aem
    return aem.AEEnum(b"FlCo")


def _priority(value) -> str:
    import appscript
    k = appscript.k
    return {k.priority_high: "high", k.priority_low: "low"}.get(value, "normal")


def title_of(subject) -> str:
    """An event's title, "" for one without: Outlook gives its "missing value"."""
    return subject if isinstance(subject, str) else ""


def iso(value: Any) -> str | None:
    if isinstance(value, dt.datetime):
        return value.replace(tzinfo=None).isoformat(timespec="seconds")
    return None


# No time zone's midnight is further than this from ours.
ZONES = dt.timedelta(hours=26)


def whole_days(start, end, all_day, zone) -> tuple:
    """The times of an event, an all-day one's as midnights of its days. Once
    such an event was on an Exchange server it is kept in UTC: its days then
    start at 02:00 here, or at 19:00 on the day before."""
    import appscript
    offset = zone.get(appscript.k.offset) if isinstance(zone, dict) else None
    if all_day is not True or not isinstance(offset, int):
        return start, end

    def midnight(t):
        if not isinstance(t, dt.datetime) or t.time() == dt.time():
            return t
        try:
            there = t.astimezone(dt.timezone.utc).replace(tzinfo=None) + dt.timedelta(seconds=offset)
            near = dt.datetime.combine(there + dt.timedelta(hours=12), dt.time())
        except (ValueError, OverflowError, OSError):  # a time no computer has
            return t
        # An hour off: Outlook gives one offset, also when the clocks change on the way.
        return near if abs(there - near) <= dt.timedelta(hours=1) else t
    return midnight(start), midnight(end)


def zone_of(zone) -> dt.tzinfo | None:
    """An event's time zone as Outlook gives it; None if it can't be told."""
    import appscript
    from zoneinfo import ZoneInfo
    if not isinstance(zone, dict):
        return None
    try:
        return ZoneInfo(zone.get(appscript.k.name))
    except Exception:  # noqa: BLE001 - it has none, or one the system doesn't know
        offset = zone.get(appscript.k.offset)
        return dt.timezone(dt.timedelta(seconds=offset)) if isinstance(offset, int) and abs(offset) < 86400 else None


def midnight_there(day: dt.datetime, zone) -> dt.datetime:
    """The time here at which a day begins in an event's zone."""
    there = zone_of(zone)
    return day if there is None else day.replace(tzinfo=there).astimezone().replace(tzinfo=None)


def _times_of(ev, p=None) -> tuple:
    """An event's start and end, from its properties `p` if they are read."""
    import appscript
    k = appscript.k
    p = p if p is not None else _OneByOne(ev)
    all_day = p.get(k.all_day_flag)
    return whole_days(p.get(k.start_time), p.get(k.end_time), all_day, p.get(k.timezone) if all_day is True else None)


def _flag(value) -> str | None:
    import appscript
    return "follow_up" if value == appscript.k.not_completed else "complete" if value in (appscript.k.completed, _flag_done()) else None


# What a list tells of a message is made of these, and of its text.
LISTED = ("subject", "sender", "is_read", "category", "priority", "todo_flag", "due_date", "replied_to", "replied_to_all", "forwarded")
PEOPLE = "to_recipients.email_address", "cc_recipients.email_address", "bcc_recipients.email_address"


def _ask(ref, prop: str):
    """A property of a message, or of all in `ref`; "a.b" is b of its a."""
    for name in prop.split("."):
        ref = getattr(ref, name)
    return ref.get()


class _OneByOne:
    """An item's properties by their keywords, each asked for when it is wanted."""

    def __init__(self, item):
        self.item = item

    def __getitem__(self, key):
        return _ask(self.item, str(key).partition(".")[2])

    def get(self, key, default=None):
        try:
            return self[key]
        except Exception as exc:  # noqa: BLE001
            if getattr(exc, "errornumber", None) != -1728:
                raise
            self.item.id.get()  # the item is there still, only without this one
            return default


def _properties(item):
    """All properties of an item, in one question. Those of a message hold its
    `source`, with the attachments: where they are of megabytes that is too much
    for one answer (-1741)."""
    try:
        return item.properties.get()
    except Exception as exc:  # noqa: BLE001
        if getattr(exc, "errornumber", None) != -1741:
            raise
        return _OneByOne(item)


def _spans(places: list[int], apart: int = 6) -> list[tuple[int, int]]:
    """Stretches (first, one past the last) that hold all these ascending
    places. Two with fewer than `apart` others between them share one: each of
    those takes Outlook 6 ms (0.4 ms for each question), and a message by itself 33."""
    out: list[tuple[int, int]] = []
    for i in places:
        if out and i - out[-1][1] < apart:
            out[-1] = (out[-1][0], i + 1)
        else:
            out.append((i, i + 1))
    return out


def is_running() -> bool:
    return subprocess.run(["pgrep", "-xq", APP_NAME], check=False).returncode == 0


def is_new_outlook() -> bool:
    r = subprocess.run(["defaults", "read", "com.microsoft.Outlook", "IsRunningNewOutlook"],
                       capture_output=True, text=True, check=False)
    return r.stdout.strip() == "1"


# HTML to a paginated A4 PDF with macOS's own text engine (AppKit through
# JavaScript for Automation): no extra packages, no other app.
HTML_TO_PDF = r"""
ObjC.import('AppKit');
function run(argv) {
  const data = $.NSData.dataWithContentsOfFile(argv[0]);
  const opts = $({ NSDocumentType: $.NSHTMLTextDocumentType, NSCharacterEncoding: $(4) });
  const text = $.NSAttributedString.alloc.initWithHTMLOptionsDocumentAttributes(data, opts, null);
  if (!text || text.isNil()) throw new Error('could not read the HTML');
  const info = $.NSPrintInfo.sharedPrintInfo.copy;
  info.paperSize = $.NSMakeSize(595, 842);
  info.topMargin = 50; info.bottomMargin = 50; info.leftMargin = 50; info.rightMargin = 50;
  info.horizontalPagination = $.NSFitPagination; info.verticallyCentered = false;
  info.dictionary.setObjectForKey($.NSPrintSaveJob, $.NSPrintJobDisposition);
  info.dictionary.setObjectForKey($.NSURL.fileURLWithPath(argv[1]), $.NSPrintJobSavingURL);
  const view = $.NSTextView.alloc.initWithFrame($.NSMakeRect(0, 0, 495, 742));
  view.textStorage.setAttributedString(text);
  const op = $.NSPrintOperation.printOperationWithViewPrintInfo(view, info);
  op.showsPrintPanel = false; op.showsProgressPanel = false;
  if (!op.runOperation) throw new Error('printing failed');
  return 'ok';
}
"""


class ThisMac:
    """On My Computer, with the folders and names that an account has."""

    def __init__(self, app) -> None:
        self.place = app.on_my_computer.get()
        self.name, self.mail_folders = self.place.name, self.place.mail_folders
        inside = set(self.mail_folders.id.get())
        for prop, n in LOCAL_FOLDERS.items():
            if n in inside:
                setattr(self, prop, app.mail_folders.ID(n))


class MacBackend:
    platform = "macos"

    def __init__(self) -> None:
        self._app = None
        self._inboxes: dict[Any, tuple[float, bool]] = {}  # what _own_inbox found, and when
        # The events made here or waited for by _settled: when, and whether the server was done (None: not waited for yet).
        self._fresh: dict[int, tuple[float, bool | None]] = {}

    def setup_thread(self) -> None:
        pass

    def teardown_thread(self) -> None:
        self._app = None

    def app(self):
        if not is_running():
            raise OutlookError(NOT_RUNNING)
        if is_new_outlook():
            raise OutlookError(NEW_OUTLOOK)
        if self._app is None:
            import appscript
            self._app = appscript.app(APP_NAME)
        return self._app

    # -- accounts and folders ---------------------------------------------
    def _accounts(self) -> list[tuple[str, Any]]:
        """(kind, account) for every account: `every account` errors (-1728)."""
        ol = self.app()
        out = []
        for kind in ACCOUNT_KINDS:
            for a in getattr(ol, kind).get():
                out.append((kind.split("_")[0], a))
        return out

    def _account(self, name: str | None):
        accounts = self._accounts()
        if not accounts:
            raise OutlookError("Outlook has no mail account.")
        if name is None:
            try:
                default = self.app().default_account.get()
                default.name.get()
                return default
            except Exception:  # noqa: BLE001 - no default set
                return accounts[0][1]
        acct = self._account_named(lambda n: n.casefold() == name.strip().casefold(), lambda n: same_name(n, name))
        if acct is None:
            raise OutlookError(f"No account named {name!r}. {self._which_accounts()}")
        return acct

    def _which_accounts(self) -> str:
        return "Accounts: " + ", ".join(repr(name_in_path(a.name.get())) for _, a in self._accounts()) + "."

    def _account_named(self, *ways):
        """The account whose name or address fits the first of these ways to
        compare that any does, or None."""
        accounts = [(a, str(a.name.get()), str(a.email_address.get())) for _, a in self._accounts()]
        for fits in ways:
            for which in (1, 2):
                hits = [a for a in accounts if fits(a[which])]
                if len(hits) > 1:
                    raise OutlookError(f"{len(hits)} accounts go by {hits[0][which]!r}: "
                                       + ", ".join(f"{name!r} <{email}>" for _a, name, email in hits)
                                       + ". Use the name or address that only one of them has; if they share both, give "
                                         "one another name in Outlook (Tools > Accounts).")
                if hits:
                    return hits[0][0]
        return None

    def _here(self) -> str:
        """The name of On My Computer, which is in Outlook's language."""
        try:
            return str(self.app().on_my_computer.get().name.get())
        except Exception as exc:  # noqa: BLE001 - this Outlook has none
            if no_answer(exc):
                raise
            return ON_MY_COMPUTER

    def _this_mac(self, named: str | None = None) -> ThisMac | None:
        """On My Computer; with `named`, only if that is its name in Outlook or in
        English, and no account's."""
        if named is not None and (not any(same_name(n, named) for n in (ON_MY_COMPUTER, self._here()))
                                  or self._account_named(lambda n: same_name(n, named)) is not None):
            return None
        try:
            return ThisMac(self.app())
        except Exception as exc:  # noqa: BLE001 - this Outlook has none
            if no_answer(exc):
                raise
            return None

    def _used_here(self) -> list[ThisMac]:
        """On My Computer when mail is kept there: a folder of the user's own, or
        a message or a folder in one of Outlook's. Not when an account has its name: its
        paths would open the account's folders."""
        import appscript
        here = self._this_mac(name_in_path(self._here()))
        try:
            used = here and (not set(here.mail_folders.id.get()) <= set(LOCAL_FOLDERS.values())
                             or any(f.mail_folders.get() or f.count(each=appscript.k.message) for f in here.mail_folders.get()))
        except Exception as exc:  # noqa: BLE001 - one was deleted meanwhile, so there were some
            if no_answer(exc):
                raise
            used = True
        return [here] if used else []

    def _home_of(self, m):
        """The account a message is in, or On My Computer."""
        import appscript
        acct = m.account.get()
        return acct if acct != appscript.k.missing_value else self._this_mac() or acct

    def _writes_from(self, m):
        """The account that a reply to a message, or a draft, is written from:
        the default one for what is On My Computer."""
        import appscript
        acct = m.account.get()
        return acct if acct != appscript.k.missing_value else self._account(None)

    def _top_of(self, parts: list[str]):
        """As _account_of, for a path of mail folders: On My Computer too, by
        its name in Outlook or in English."""
        acct, rest = self._account_of(parts)
        here = self._this_mac(parts[0]) if acct is None and default_name(parts[0]) != "Inbox" else None
        return (here, parts[1:]) if here else (acct, rest)

    def _account_of(self, parts: list[str]):
        """(the account a path starts with, the parts after it); (None, parts)
        when the path starts with no account's name or address."""
        if parts[0].casefold() == "inbox":  # the default account's
            return None, parts
        acct = self._account_named(lambda n: same_name(n, parts[0]))
        return (None, parts) if acct is None else (acct, parts[1:])

    @staticmethod
    def _default_of(acct, prop: str):
        """An account's own calendar, contacts or tasks folder, whatever its
        name is in the mailbox's language; None if it has none."""
        try:
            f = getattr(acct, prop).get()
            return f if isinstance(f.name.get(), str) else None
        except Exception:  # noqa: BLE001 - an account without one, or with no such property
            return None

    def _in_account(self, path: str | None, usual: str, things, what: str, prop: str):
        """(account, folder) for a calendar, contacts or tasks folder, which
        lies right in its account; the default account's own one if no path is
        given. `usual`, its name in English, stands for the account's own one
        where no folder has that name."""
        parts = split_path(path) if path else [usual]
        acct, rest = self._account_of(parts) if len(parts) > 1 else (None, parts)
        named = acct is not None
        if not named:
            acct = self._account(None)
        own = self._default_of(acct, prop) if len(rest) == 1 and same_name(usual, rest[0]) else None
        if own is not None and not path:
            return acct, own
        names = []
        for t in things.get():
            try:
                if t.account.get() != acct:
                    continue
                name = t.name.get()
            except Exception:  # noqa: BLE001 - On My Computer: no account
                continue
            if len(rest) == 1 and same_name(name, rest[0]):
                return acct, t
            names.append(name)
        if own is not None:
            return acct, own
        raise OutlookError(f"No {what} {'/'.join(rest)!r} in {acct.name.get()!r}. There: {written(names, rest[0])}"
                           + ("" if named or len(parts) < 2 else f" No account is named {parts[0]!r} either. {self._which_accounts()}"))

    @staticmethod
    def _at(acct, thing) -> str:
        """Our path for a calendar, contacts or tasks folder of an account."""
        return f"{name_in_path(acct.name.get())}/{name_in_path(thing.name.get())}"

    def _folder(self, path: str):
        parts = split_path(path)
        acct, parts = self._top_of(parts)
        if acct is None:
            acct = self._account(None)
        if not parts:
            raise OutlookError("Name a folder inside the account, such as \"<account>/Inbox\".")
        # "Inbox" is the account's own one, whatever its local name. "Sent Items"
        # and the like are only where no folder has the name, so that a path in
        # an answer leads back to its folder.
        top, name = acct, default_name(parts[0])
        own = self._default_folder(acct, name) if name else None
        if own is not None and (name == "Inbox" or (same_name(own.name.get(), parts[0]) and self._folder_path(own).count("/") == 1)
                                or not any(same_name(f.name.get(), parts[0]) for f in acct.mail_folders.get())):
            top, parts = own, parts[1:]
        return acct, descend(top, parts, lambda at: ((str(f.name.get()), f) for f in at.mail_folders.get()),
                             lambda at: name_in_path(acct.name.get()) if at is acct else self._folder_path(at))

    def _own_inbox(self, acct) -> bool:
        """Whether "Inbox" at the top of an account, or of On My Computer (None),
        is its own one, so not when that has another name. Kept a minute: a long
        conversation asks for each of its messages."""
        when, is_own = self._inboxes.get(acct, (float("-inf"), True))
        if time.monotonic() - when > 60:
            own = self._default_folder(self._this_mac() if acct is None else acct, "Inbox")
            if own is None:  # it may have been busy: ask again next time
                return True
            name = own.name.get()
            is_own = not isinstance(name, str) or default_name(name) == "Inbox"
            self._inboxes[acct] = time.monotonic(), is_own
        return is_own

    @staticmethod
    def _default_folder(acct, name: str):
        """An account's own folder for one of DEFAULT_FOLDERS, or None: another
        account's, or one on this computer, does not count."""
        try:
            f = getattr(acct, DEFAULT_FOLDERS[name][1]).get()
            f.name.get()  # fails when the account has none: Outlook gives "missing value", or one that isn't there
            return f if name == "Inbox" or isinstance(acct, ThisMac) or f.account.get() == acct else None
        except Exception:  # noqa: BLE001 - an account without one
            return None

    def _renamed_defaults(self, acct) -> dict[str, str]:
        """{path: English name} of the default folders with another name."""
        own = {name: self._default_folder(acct, name) for name in DEFAULT_FOLDERS}
        return {self._folder_path(f): name for name, f in own.items() if f is not None and default_name(str(f.name.get())) != name}

    def _not_a_default(self, acct, name: str) -> None:
        """Refuse a name for a folder at the top of an account that would take
        the place of one of its default folders in paths."""
        known = default_name(name)
        own = self._default_folder(acct, known) if known else None
        if own is not None:
            raise OutlookError(f"{name!r} already stands for {self._folder_path(own)!r} in paths; choose another name. "
                               "Nothing was changed.")

    NO_365 = ("Since October 2026 Microsoft is turning off EWS, by which legacy Outlook for Mac reaches an organization's Microsoft 365 "
              "mailboxes, and in April 2027 it is gone. Until then such an account works only where the organization's administrator "
              "has EWS on; otherwise it shows only what was here before, and nothing new arrives or leaves. "
              "An account on an organization's own Exchange server works until October 2029.")
    # Microsoft's own mailboxes for people, all one service. With one at outlook.com it did still connect in December 2026.
    PERSONAL = re.compile(r"@(outlook|hotmail|live|msn|windowslive)\.(com|[a-z]{2}|com?\.[a-z]{2})$", re.IGNORECASE)

    def status(self) -> dict[str, Any]:
        ol = self.app()
        accounts = []
        for kind, a in self._accounts():
            entry = {"name": a.name.get(), "email": a.email_address.get(), "kind": kind}
            if kind == "exchange":
                try:
                    entry["exchange_version"] = a.server_version.get()
                except Exception:  # noqa: BLE001
                    pass
            accounts.append(entry)
        return {
            "platform": self.platform,
            "outlook": "legacy Outlook " + str(ol.version.get()),
            **({"note": self.NO_365} if any(a["kind"] == "exchange" and not self.PERSONAL.search(str(a["email"])) for a in accounts) else {}),
            "accounts": accounts,
            # On the Mac each account is its own store.
            "stores": [{"name": name_in_path(a["name"]), "kind": a["kind"] + " account"} for a in accounts]
            + [{"name": name_in_path(h.name.get()), "kind": "on this computer"} for h in self._used_here()],
        }

    def time_zone(self) -> str | None:
        import os
        try:
            return os.readlink("/etc/localtime").partition("zoneinfo/")[2] or None
        except OSError:
            return None

    def working_week(self) -> dict[str, Any] | None:
        """The days and hours set in Outlook's Calendar settings. They are in
        its own folder, which macOS keeps from programs without Full Disk
        Access: `defaults` then finds nothing, and no question is asked."""
        import plistlib

        from . import DAYS, week
        try:
            kept = plistlib.loads(subprocess.run(["/usr/bin/defaults", "export", "com.microsoft.Outlook", "-"],
                                                 capture_output=True, check=True, timeout=5).stdout)
            bits, start, end = (int(kept[n]) for n in ("OLWorkWeek", "OLStartOfWorkDay", "OLEndOfWorkDay"))
        except Exception:  # noqa: BLE001 - not to be read, or never changed
            return None
        # Sunday is 1, Monday 2, up to Saturday, 64; the hours are in seconds
        return week([d for i, d in enumerate(DAYS) if bits & (1 if d == "sun" else 2 << i)], start // 60, end // 60)

    # -- what the user has in front of them --
    def selection(self, limit: int) -> dict[str, Any]:
        import appscript

        from . import readable
        k = appscript.k
        ol = self.app()
        shown = [w for w in ol.windows.get() if w.visible.get() is True]
        if not shown:
            return {"note": "No window of Outlook is showing: they are closed, or Outlook is hidden."}
        out: dict[str, Any] = {}
        if shown[0].class_.get() != k.main_window:
            # In a window of its own: the item, or in a draft the text marked in it.
            item = ol.selection.get()
            if not isinstance(item, appscript.reference.Reference):
                item = next(iter(ol.current_messages.get() or []), None)
            if item is not None:
                out["open"] = readable(lambda: self._shown(item))
            else:
                out["window"] = {"title": shown[0].name.get(),
                                 "note": "Outlook gives only the title of the window in front. If it is an event's or a "
                                         "task's, look for that item by its name; else the user may mean what is selected."}
        if any(w.class_.get() == k.main_window for w in shown):
            folder = ol.selected_folder.get()
            if isinstance(folder, appscript.reference.Reference):
                try:
                    out["folder"] = self._folder_path(folder)
                except Exception:  # noqa: BLE001 - of no account; the selection is there all the same
                    pass
            items = ol.selected_objects.get()
            items = items if isinstance(items, list) else []
            out["selected_count"] = len(items)
            out["selected"] = [readable(lambda i=i: self._shown(i)) for i in items[:limit]]
        return out

    def _shown(self, item) -> dict[str, Any]:
        """A selected or open item, as a list has it."""
        import appscript

        from . import clean
        k = appscript.k
        p = _properties(item)

        def text(key):
            return p[key] if isinstance(p.get(key), str) else None
        what, id = item.class_.get(), str(item.id.get())
        if what == k.calendar_event:
            start, end = _times_of(item, p)
            out = clean({"kind": "event", "id": id, "subject": text(k.subject), "start": iso(start),
                         "end": iso(end), "all_day": bool(p.get(k.all_day_flag)), "location": text(k.location)})
            if p.get(k.is_occurrence) is True:  # moved or changed by itself
                return {**out, "recurring": True, "series_id": str(item.master.id.get()), "changed_occurrence": True}
            if p.get(k.is_recurring) is True:
                out |= {"recurring": True, "note": "The whole series: `start` is its first time, and Outlook does not say which of its "
                                                   "occurrences the user has in front of them. Ask them, or see outlook_list_events."}
            return out
        if what == k.contact:
            emails = [m.get(k.address) for m in (p.get(k.email_addresses) or []) if isinstance(m, dict)]
            return clean({"kind": "contact", "id": id, "name": text(k.display_name), "company": text(k.company),
                          "email": next(iter(emails), None)})
        if what == k.task:
            return clean({"kind": "task", "id": id, "subject": text(k.name), "due": self._day(p.get(k.due_date))})
        if what not in (k.message, k.incoming_message, k.outgoing_message, k.meeting_message):
            return clean({"kind": "other", "type": str(what).partition(".")[2], "id": id, "subject": text(k.name)})
        out = {"kind": "message", "id": id, "subject": text(k.subject)}
        if what == k.outgoing_message and p.get(k.was_sent) is not True:
            return {**out, "draft": True}
        sender = p.get(k.sender)
        sender = self._address(sender) if isinstance(sender, dict) else {}
        return {**out, "from": sender.get("name") or sender.get("email"), "received": iso(p.get(k.time_received) or p.get(k.time_sent)),
                "unread": p.get(k.is_read) is False}

    def open_item(self, id: str, kind: str) -> dict[str, Any]:
        import appscript
        one = kind == "event" and "@" in id
        item = self._to_read(id)[0] if kind == "event" else {"message": self._message, "contact": self._contact, "task": self._task}[kind](id)
        if kind == "event" and item.id.get() == appscript.k.missing_value:  # an invitation whose event is gone
            item = self._message(id)
        ol = self.app()
        ol.open(item)
        ol.activate()
        name = (item.display_name if kind == "contact" else item.name if kind == "task" else item.subject).get()
        out = {"opened": True, "subject": name if isinstance(name, str) else None}
        if one:
            out["note"] = "This is the window of the whole series: programs can't open one occurrence in Outlook for Mac."
        return out

    def list_folders(self, store: str | None, with_counts: bool, depth: int,
                     refresh: bool = False) -> dict[str, Any]:
        import appscript
        if refresh:
            self._inboxes.clear()
        if store:
            accts = [self._this_mac(store) or self._account(store)]
        else:
            accts = [a for _, a in self._accounts()] + self._used_here()
        out: list[dict[str, Any]] = []

        def walk(folders, path: str, level: int) -> None:
            names = [f.name.get() for f in folders]
            for f, name in zip(folders, names):
                other = not level and default_name(str(name)) == "Inbox" and not self._own_inbox(None if isinstance(a, ThisMac) else a)
                p = f"{path}/{(other_inbox if other else name_in_path)(str(name))}"
                entry: dict[str, Any] = {"path": p, "type": "mail", **({"default": own[p]} if p in own else {})}
                if with_counts:
                    entry["items"] = f.count(each=appscript.k.message)
                    entry["unread"] = f.unread_count.get()
                out.append(entry)
                if level + 1 < depth:
                    walk(f.mail_folders.get(), p, level + 1)

        for a in accts:
            own = self._renamed_defaults(a)
            walk(a.mail_folders.get(), name_in_path(a.name.get()), 0)
            for kind, books in (("contacts", self.app().address_books.get()),
                                ("tasks", self.app().task_folders.get())):
                for b in books:
                    try:
                        if b.account.get() == a:
                            out.append({"path": self._at(a, b), "type": kind})
                    except Exception:  # noqa: BLE001 - On My Computer
                        continue
            # Calendars belong to the account but are not mail folders.
            for c in self.app().calendars.get():
                try:
                    name = c.name.get()
                    if c.account.get() == a and isinstance(name, str) and name:
                        out.append({"path": self._at(a, c), "type": "calendar"})
                except Exception:  # noqa: BLE001 - local calendars have no account
                    continue
        return {"folders": out}

    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool, preview: int = 0) -> dict[str, Any]:
        acct, f = self._folder(folder)
        total, rows = self._steady(lambda: self._newest(f, limit, offset, unread_only, preview))
        return {"folder": self._folder_path(f), "total": total, "offset": offset, "messages": rows}

    @staticmethod
    def _steady(read):
        """What `read` gives; again when it gives None, as the folder changed
        between two of its questions."""
        for _ in range(4):
            got = read()
            if got is not None:
                return got
        raise OutlookError("The folder kept changing while it was read, as when much mail comes in. Try again in a moment.")

    def _newest(self, f, limit: int, offset: int, unread_only: bool, preview: int):
        """(how many there are, a page of them) newest first; None if the folder
        changed meanwhile. One property of a whole folder is one question to
        Outlook, but takes 0.5 s for 10,000 messages, so only the times are
        read so; the rest is read for the page alone, by its place in the
        folder."""
        msgs = f.messages
        times = msgs.time_received.get()
        read = msgs.is_read.get() if unread_only else [False] * len(times)
        if unread_only and (len(read) != len(times) or msgs.time_received.get() != times):  # one came and one went
            return None
        order = [i for i in range(len(times)) if not read[i]]
        order.sort(key=lambda i: iso(times[i]) or "", reverse=True)  # Outlook's own order, but for messages without a time
        page = order[offset:offset + limit]
        whole = None
        # Where neighbours have the same time, or none as drafts do, the times
        # don't show that messages moved up or down a place; their ids do.
        if any(len({iso(x) for x in near}) < len(near) for near in (times[max(a - 1, 0):z + 1] for a, z in _spans(sorted(page)))):
            whole = msgs.id.get()
            if len(whole) != len(times):
                return None
        rows = self._rows_at(f, page, preview, self._category_names(), times, whole)
        if rows is None or unread_only and not all(rows[i]["unread"] for i in page):  # read meanwhile
            return None
        return len(order), [rows[i] for i in page]

    def _rows_at(self, f, places: list[int], preview: int, names, was: list | None, whole: list | None) -> dict[int, dict[str, Any]] | None:
        """The messages at these places of a folder, by place, as a list tells
        them; None if the folder changed since `was`, the times of all of them,
        or `whole`, their ids, was read. Those near each other are read by their
        places, with a question for each property; the others one by one."""
        msgs, rows = f.messages, {}
        groups = [[i for i in places if first <= i < last] for first, last in _spans(sorted(places))]
        alone = [i for g in groups if len(g) <= 3 for i in g]
        if whole is None and len(alone) * 1500 > len(was):  # the ids of 1,500 take the time a stretch loses
            whole = msgs.id.get()
            if len(whole) != len(was):
                return None
        if whole is not None and alone:
            there = f.id.get()
            for i in alone:
                row = self._look(whole[i], there, preview, names)
                if row is None or (was and row["received"] != iso(was[i])):
                    return None
                rows[i] = row
        for here in map(sorted, groups):
            first, last = here[0], here[-1] + 1
            if first in rows:
                continue
            part = msgs[first + 1:last]  # counted from 1, and the last one is in it
            texts: dict[int, Any] = {}
            try:
                ids, times, to, files, *cols = (_ask(part, prop) for prop in ("id", "time_received", PEOPLE[0], "attachments", *LISTED))
                # A long text takes 5 ms: not of those between two on the page.
                for a, z in _spans(here, 1) if preview else ():
                    texts.update(zip(range(a, z), msgs[a + 1:z].plain_text_content.get()))
                again = part.id.get()
            except Exception as exc:  # noqa: BLE001
                if getattr(exc, "errornumber", None) == -1719:  # no such place any more
                    return None
                raise
            if ids != again or any(len(c) != len(ids) for c in (times, to, files, *cols)):
                return None
            if (was and times != was[first:last]) or (whole and ids != whole[first:last]):
                return None
            for i in here:
                n = i - first
                rows[i] = self._row(ids[n], times[n], {p: c[n] for p, c in zip(LISTED, cols)}, to[n], files[n], texts.get(i), preview, names)
        return rows

    def _row(self, id, received, p: dict, to, files, text, preview: int, names) -> dict[str, Any]:
        """A message as a list tells it, from its properties by their names."""
        import appscript

        from . import clean, names_in_row, preview_of, told
        s, people = self._address(p["sender"]), [self._address(r) for r in to or []]
        sender, due = s["name"] or s["email"] or "", p["due_date"]
        out = {"id": str(id), "subject": p["subject"] if p["subject"] != appscript.k.missing_value else "", "from": sender,
               "received": iso(received), "unread": not p["is_read"], "categories": [names(c) for c in p["category"] or []],
               **clean({"importance": _priority(p["priority"]).replace("normal", ""), "has_attachments": bool(files) or None}),
               **told(sender, s["email"], names_in_row([r["name"] or r["email"] for r in people]),
                      preview_of(text if isinstance(text, str) else "", preview), p["replied_to"] is True or p["replied_to_all"] is True,
                      p["forwarded"] is True, _flag(p["todo_flag"]), due.date().isoformat() if isinstance(due, dt.datetime) else None)}
        return out

    def _columns(self, ref, *props: str, sure: bool = True) -> tuple[list, ...]:
        """The ids of some messages and these properties of each. `sure` asks
        for the ids again after, so that no row holds two messages; with a
        test that takes Outlook a second or two more."""
        def read():
            ids = ref.id.get()
            cols = [_ask(ref, prop) for prop in props] if ids else [[] for _ in props]
            return (ids, *cols) if all(len(x) == len(ids) for x in cols) and (not sure or ref.id.get() == ids) else None
        return self._steady(read)

    def _look(self, id, folder: int, preview: int, names) -> dict[str, Any] | None:
        """One message as a list tells it; None when it isn't in the folder with
        this id any more."""
        import appscript
        k = appscript.k
        m = self.app().messages.ID(id)
        try:
            if m.folder.id.get() != folder:
                return None
            p = _properties(m)
            return self._row(id, p.get(k.time_received), {name: p.get(getattr(k, name)) for name in LISTED}, _ask(m, PEOPLE[0]),
                             m.attachments.get(), p.get(k.plain_text_content), preview, names)
        except Exception as exc:  # noqa: BLE001
            if getattr(exc, "errornumber", None) != -1728:
                raise
            try:
                m.id.get()
            except Exception:  # noqa: BLE001
                return None
            raise  # it is there, and something else is wrong

    def _category_names(self):
        """A function that gives a category's name. Outlook is asked for all of
        them once, when the first is needed, not once for each message."""
        known: dict = {}
        asked = False

        def name(category) -> str:
            nonlocal asked
            if not asked:
                asked = True
                cats = self.app().categories
                refs, names = cats.get(), cats.name.get()
                if len(refs) == len(names):  # none was made or deleted in between
                    known.update(zip(refs, names))
            if category not in known:
                known[category] = category.name.get()
            return known[category]
        return name

    # -- one message ------------------------------------------------------
    def _message(self, id: str):
        try:
            n = int(id)
        except ValueError:
            raise OutlookError(f"{id!r} is not a message id on the Mac (they are numbers).") from None
        m = self.app().messages.ID(n)
        try:
            m.subject.get()
        except Exception:  # noqa: BLE001
            raise OutlookError(f"No message with id {id}. Ids come from outlook_list_messages "
                               "or outlook_search_messages.") from None
        return m

    @staticmethod
    def _address(record) -> dict[str, Any]:
        import appscript
        k = appscript.k
        if not isinstance(record, dict):
            return {"name": None, "email": None}
        return {"name": record.get(k.name), "email": record.get(k.address)}

    def _folder_path(self, f) -> str:
        names = []
        node = f
        for _ in range(30):
            try:
                name = node.name.get()
                if not isinstance(name, str):
                    break
                names.append(name)
                node = node.container.get()
            except Exception:  # noqa: BLE001 - reached the account
                break
        try:
            acct = f.account.get()
            account = acct.name.get()
        except Exception:  # noqa: BLE001
            acct, account = None, self._here()
        if names and names[-1] == account:
            names.pop()
        top = [name_in_path(n) for n in reversed(names)]
        if top and default_name(names[-1]) == "Inbox" and not self._own_inbox(acct):
            top[0] = other_inbox(names[-1])
        return "/".join([name_in_path(account), *top])

    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        import appscript
        from . import cut, join_link, told
        k = appscript.k
        m = self._message(id)
        p = _properties(m)
        due = p.get(k.due_date)

        def people(ref):
            try:
                return [self._address(r) for r in ref.email_address.get()]
            except Exception:  # noqa: BLE001
                return []

        atts = []
        try:
            names = m.attachments.name.get()
            sizes = m.attachments.file_size.get()
            for i, (n, s) in enumerate(zip(names, sizes), 1):
                atts.append({"index": i, "name": n, "size": s})
        except Exception:  # noqa: BLE001
            pass
        out: dict[str, Any] = {
            "id": str(p.get(k.id, id)),
            "folder": self._folder_path(m.folder.get()),
            "subject": p.get(k.subject) if p.get(k.subject) != k.missing_value else "",
            "from": self._address(p.get(k.sender)),
            "to": people(m.to_recipients),
            "cc": people(m.cc_recipients),
            "bcc": people(m.bcc_recipients),
            "sent": iso(p.get(k.time_sent)),
            "received": iso(p.get(k.time_received)),
            "unread": not p.get(k.is_read, True),
            "importance": {k.priority_low: "low", k.priority_high: "high"}.get(p.get(k.priority), "normal"),
            "categories": [c.name.get() for c in (p.get(k.category) or [])],
            **told(None, None, "", "", p.get(k.replied_to) is True or p.get(k.replied_to_all) is True, p.get(k.forwarded) is True,
                   _flag(p.get(k.todo_flag)), due.date().isoformat() if isinstance(due, dt.datetime) else None),
            "attachments": atts,
        }
        if p.get(k.is_partially_downloaded):
            out["partially_downloaded"] = True
        if p.get(k.is_meeting):
            try:
                ev = m.meeting.get()
                place, (start, end) = ev.location.get(), _times_of(ev)
                out["meeting"] = {"start": iso(start), "end": iso(end),
                                  "location": place if isinstance(place, str) and place else None, "recurring": bool(ev.is_recurring.get())}
                link = join_link(out["meeting"]["location"], markup=p.get(k.content))
                if link:
                    out["meeting"]["join_link"] = link
            except Exception:  # noqa: BLE001 - responses and cancellations
                pass
        if body != "none":
            text = p.get(k.content) if body == "html" else p.get(k.plain_text_content)
            out.update(cut(text if isinstance(text, str) else "", max_chars))
        return out

    def _headers_of(self, f, ref, ids: list, subjects: list, about: str) -> list:
        """The headers of the messages `ref` finds in a folder. A short subject
        is part of thousands of others: when those are too much for one answer,
        only the ones on the same topic are read, and of these the newest
        thousand (Outlook takes 11 ms for each). None for all that were not."""
        from . import topic
        try:
            return ref.headers.get()
        except Exception as exc:  # noqa: BLE001
            if getattr(exc, "errornumber", None) != -1741:
                raise
        same = [id for id, subject in zip(ids, subjects) if isinstance(subject, str) and topic(subject) == about]
        wanted = set(sorted(same)[-1000:])  # the ids grow
        found: dict = {}

        def read():
            found.clear()
            now = f.messages.id.get()
            for a, z in _spans([i for i, id in enumerate(now) if id in wanted]):
                part = self._parts(f.messages, a, z, "id", "headers")
                if part is None:
                    return None
                found.update(zip(*part))
            return True if f.messages.id.get() == now else None  # else the places were others'
        self._steady(read)
        return [found.get(id) for id in ids]

    # -- search -----------------------------------------------------------
    def _all_folders(self, folders):
        for f in folders:
            yield f
            yield from self._all_folders(f.mail_folders.get())

    def conversation(self, id: str, limit: int, with_deleted: bool = False) -> dict[str, Any]:
        """Legacy Outlook's scripting has no conversations: messages of the
        account with the same topic, linked by Message-ID, In-Reply-To,
        References or Thread-Index (thread_of)."""
        import appscript
        from . import parse_headers, thread_of, topic
        its = appscript.its
        m = self._message(id)
        acct = self._home_of(m)
        head = parse_headers(m.headers.get())
        t = topic(m.subject.get()) or ""
        try:
            deleted = acct.deleted_items.get().id.get()
        except Exception:  # noqa: BLE001
            deleted = None
        found: dict[str, dict] = {}
        refs, same_subject, older = [], False, 0
        if t:
            for f in self._all_folders(acct.mail_folders.get()):
                ref = f.messages[its.subject.contains(t)]
                ids = ref.id.get()
                if not ids:
                    continue
                refs.append(ref)
                fid = f.id.get()
                subjects = ref.subject.get()
                for mid, subj, hdr in zip(ids, subjects, self._headers_of(f, ref, ids, subjects, t)):
                    if hdr is None:  # not read: only those on the same subject were, and not the oldest of them
                        same_subject = True
                        older += topic(subj if isinstance(subj, str) else "") == t
                        continue
                    h = parse_headers(hdr if isinstance(hdr, str) else "")
                    if topic(subj if isinstance(subj, str) else "") != t and h["topic"] != (head["topic"] or t):
                        continue
                    found[str(mid)] = {**h, "deleted": fid == deleted}
        me = str(m.id.get())
        found.setdefault(me, {**head, "deleted": False})
        keys = thread_of(me, found)
        # The newest first, so that the limit leaves out the oldest, and first
        # of all those in Deleted Items, unless they are asked for. By the time
        # they came in: the sender's own, in the headers, may be wrong.
        came: dict[str, Any] = {}

        def when(key):
            for ask in (lambda: came[key].timestamp(), lambda: found[key]["date"] + 0,
                        lambda: self.app().messages.ID(int(key)).time_sent.get().timestamp()):
                try:
                    return ask()
                except Exception as exc:  # noqa: BLE001 - one that was sent from here, or a draft
                    if no_answer(exc):
                        raise
            return float("inf")
        if len(keys) > limit:  # else the order does not matter
            for ref in refs:  # a folder at a time, not a message
                ids, times = self._columns(ref, "time_received")
                came.update(zip(map(str, ids), times))
            keys.sort(key=lambda k: (with_deleted or not found[k]["deleted"], when(k)), reverse=True)
        kept = keys[:limit]
        if me not in kept:
            kept[-1:] = [me]
        out = [k for k in keys if k not in kept]
        items = []
        for key in kept:
            draft = False
            try:
                draft = not self.app().messages.ID(int(key)).was_sent.get()
            except Exception:  # noqa: BLE001 - an incoming message has no `was sent`
                pass
            items.append({"id": key, "deleted": found[key]["deleted"], "draft": draft, "start": key == me})
        return {"topic": t, "items": items, "how": "headers", "same_subject_only": same_subject, "not_looked_at": older,
                "left_out": sum(not found[k]["deleted"] for k in out),
                "deleted_left_out": sum(found[k]["deleted"] for k in out)}

    def search_messages(self, criteria, folder: str, scope: str, limit: int, offset: int = 0, preview: int = 0) -> dict[str, Any]:
        import appscript
        from . import whole_address
        its = appscript.its
        acct, rest = self._top_of(split_path(folder)) if scope == "store" else (None, None)
        if acct is None or rest:
            acct, start = self._folder(folder)
        if scope == "folder":
            folders = [start]
        elif scope == "subfolders":
            folders = list(self._all_folders([start]))
        else:
            folders = list(self._all_folders(acct.mail_folders.get()))

        c = criteria
        cond = None

        def both(a, b):
            return b if a is None else a.AND(b)
        for w in words(c.text):
            cond = both(cond, its.subject.contains(w).OR(its.plain_text_content.contains(w)))
        if c.subject:
            cond = both(cond, its.subject.contains(c.subject))
        since, until = (t.replace(tzinfo=None) if t else None for t in (c.since, c.until))
        # Outlook runs a test on the whole folder again for each question about
        # `ref` (1 to 2 s for 6,600 messages; a property of all of them takes
        # 0.3 s). So only the words are left to its tests, with the rest to
        # narrow them down, and the details are read for the messages in the
        # answer only.
        if cond is not None:
            if since:
                cond = both(cond, its.time_received >= since)
            if until:
                cond = both(cond, its.time_received < until)
            if c.unread_only:
                cond = both(cond, its.is_read == False)  # noqa: E712 - an Apple Event test
        asked = [("is_read", c.unread_only and cond is None), ("sender", c.sender), ("category", c.category),
                 ("attachments", c.has_attachments), ("todo_flag", c.flag), ("priority", c.importance),
                 *((prop, c.recipient) for prop in PEOPLE)]
        asked = [prop for prop, wanted in asked if wanted]
        names = self._category_names()

        def of(who: str, person) -> bool:
            return any(who.casefold() in (v or "").casefold() for v in self._address(person).values())

        def to(who: str, person) -> bool:  # "li@x.com" is not "ali@x.com"
            return who.casefold() in [(v or "").strip("'").casefold() for v in self._address(person).values()] if whole_address(who) else of(who, person)

        def fits(received, row: dict) -> bool:
            if (since or until) and not isinstance(received, dt.datetime):  # a draft has none
                return False
            if (since and received < since) or (until and received >= until) or row.get("is_read"):
                return False
            if c.sender and not of(c.sender, row["sender"]):
                return False
            if c.recipient and not any(to(c.recipient, r) for prop in PEOPLE for r in row[prop] or []):
                return False
            if (c.flag and _flag(row["todo_flag"]) != c.flag) or (c.importance and _priority(row["priority"]) != c.importance):
                return False
            if c.category and c.category not in [names(x) for x in (row["category"] or [])]:
                return False
            return bool(row["attachments"]) if c.has_attachments else True
        found = []
        for f in folders:
            if cond is None:
                ids, times, *cols = self._columns(f.messages, "time_received", *asked)
                rest = dict(zip(ids, zip(*cols)))
            else:
                ids, times = self._columns(f.messages[cond], "time_received", sure=False)
                every, *cols = self._columns(f.messages, *asked) if ids and asked else ([],)
                rest = dict(zip(every, zip(*cols)))
            for mid, received in zip(ids, times):
                if asked and mid not in rest:  # it came or went in between
                    continue
                if fits(received, dict(zip(asked, rest.get(mid, ())))):
                    found.append((iso(received), mid, f))
        found.sort(key=lambda hit: hit[0] or "", reverse=True)
        # One message takes 33 ms, so many of one folder are read by their places.
        details, paths = {}, {}
        for f in {id(f): f for _, _, f in found[offset:offset + limit]}.values():
            wanted = {mid for _, mid, g in found[offset:offset + limit] if g is f}
            if len(wanted) > 20:
                details.update(self._steady(lambda: self._by_place(f, wanted, preview, names)))
        messages, looked = [], offset
        for looked, (_, mid, f) in enumerate(found[offset:], offset + 1):
            if id(f) not in paths:
                paths[id(f)] = self._folder_path(f), f.id.get()
            path, there = paths[id(f)]
            m = details.get(mid) or self._look(mid, there, preview, names)
            if m is None:  # moved or deleted since it was found
                continue
            messages.append({"id": m.pop("id"), "folder": path, **m})
            if len(messages) == limit:
                break
        return {"folders_searched": len(folders), "total": len(found), "offset": offset, "count": len(messages),
                "more": looked < len(found), "messages": messages}

    def _by_place(self, f, wanted: set, preview: int, names) -> dict | None:
        """Those of these messages of a folder that are near each other in it, by
        id; None if the folder changed meanwhile."""
        ids = f.messages.id.get()
        places = [i for i, mid in enumerate(ids) if mid in wanted]
        near = [[i for i in places if a <= i < z] for a, z in _spans(places)]
        rows = self._rows_at(f, [i for group in near if len(group) > 3 for i in group], preview, names, None, ids)
        return None if rows is None else {ids[i]: row for i, row in rows.items()}

    # -- threads that wait for an answer ----------------------------------
    def unanswered(self, on: str, since: dt.datetime, now: dt.datetime, min_days: int, person: str | None, names: tuple[str, ...],
                   store: str | None, everything: bool, limit: int, offset: int, preview: int) -> dict[str, Any]:
        """All mail folders of the account are read, as an answer may have been
        moved or deleted, and those On My Computer, where it may have been filed."""
        from .. import unanswered
        acct = (self._this_mac(store) or self._account(store)) if store else self._account(None)
        user = {str(a.email_address.get()).casefold() for _, a in self._accounts()}
        places = {}
        for place, name in (("deleted", "Deleted Items"), ("junk", "Junk Email"), ("sent", "Sent Items")):
            if (own := self._default_folder(acct, name)) is not None:
                places[own.id.get()] = place

        def folders(at, place: str):
            for f in at:
                here = places.get(f.id.get(), place)
                yield f, here
                yield from folders(f.mail_folders.get(), here)

        known: dict[int, tuple[list, list]] = {}

        def read():
            seen = []
            here = self._used_here() if not isinstance(acct, ThisMac) else [a for _, a in self._accounts()]
            for f, place in [*folders(acct.mail_folders.get(), ""), *((f, "elsewhere") for a in here for f in self._all_folders(a.mail_folders.get()))]:
                seen += self._steady(lambda f=f, place=place: self._seen_in(f, place, since, now, user, known))
            found, left = unanswered.waiting(seen, on, now, min_days, everything, person, names)
            page = found[offset:offset + limit]
            by_folder: dict[int, list] = {}
            for w in page:
                by_folder.setdefault(id(w.last.at[0]), []).append(w.last.at)
            rows, called = {}, self._category_names()
            for ats in by_folder.values():
                f, _, times = ats[0]
                got = self._rows_at(f, [i for _, i, _ in ats], preview, called, times, None)
                if got is None:
                    return None
                path = self._folder_path(f)
                rows.update({r["id"]: {"id": r["id"], "folder": path, **r} for r in got.values()})
            if any(w.last.id not in rows for w in page):
                return None
            return found, left, page, rows
        found, left, page, rows = self._steady(read)
        return {"waiting_on": on, "since": since.date().isoformat(), "total": len(found), "offset": offset, "count": len(page),
                "more": len(found) > offset + len(page), **({"left_out": left} if left else {}),
                "messages": unanswered.told(page, rows, now)}

    def _seen_in(self, f, place: str, since: dt.datetime, now: dt.datetime, user: set[str], known: dict[int, tuple[list, list]]) -> list | None:
        """What unanswered.py needs of each message of a folder since then; None
        if the folder changed meanwhile. `known` keeps it by the folder's id, with
        the times of its messages: a folder that has not changed is not read again."""
        import appscript

        from . import links_of, parse_headers, topic
        from ..unanswered import Seen, by_machine, from_mail_system
        k, msgs, folder = appscript.k, f.messages, f.id.get()
        times = msgs.time_received.get()
        if folder in known and known[folder][0] == times:
            return known[folder][1]
        whens = [iso(t) for t in times]
        if None in whens:  # what was sent from here has only the other; a draft has neither
            sent = msgs.time_sent.get()
            if len(sent) != len(times):
                return None
            whens = [w or iso(t) for w, t in zip(whens, sent)]
        first, out = since.isoformat(), []
        for a, z in _spans([i for i, w in enumerate(whens) if w is None or w >= first]):
            ask = ("id", "class_", "was_sent", "subject", "sender", *PEOPLE[:2], "replied_to", "replied_to_all")
            if (z - a) * 8 > len(times):  # of some by their places, it takes Outlook eight times as long for each
                def read(*props, a=a, z=z):
                    cols = [_ask(msgs, prop) for prop in props]
                    return [col[a:z] for col in cols] if all(len(col) == len(times) for col in cols) else None
            else:
                def read(*props, a=a, z=z):
                    return self._parts(msgs, a, z, *props)
            got, heads, after = read(*ask), self._parts(msgs, a, z, "headers"), read("id", "time_received")
            if got is None or heads is None or after != [got[0], times[a:z]]:
                return None
            for i, (id, what, sent, subject, sender, to, cc, replied, to_all, headers) in enumerate(zip(*got, heads[0]), a):
                if whens[i] is not None and whens[i] < first:
                    continue
                s, head = self._address(sender), parse_headers(headers if isinstance(headers, str) else "")
                people = [[self._address(r) for r in rs or []] for rs in (to, cc)]
                addresses = [{str(r["email"]).casefold() for r in rs if r["email"]} for rs in people]
                email = str(s["email"] or "")
                mine = sent is True or place == "sent" or email.casefold() in user
                kind = "mail"
                if sent is False:
                    kind, mine = "draft", True
                elif whens[i] is None:
                    continue
                elif head["by"] or from_mail_system(email):
                    kind = head["by"] or "undelivered"
                elif what == k.meeting_message:
                    kind = "meeting"
                elif mine and any(addresses) and addresses[0] | addresses[1] <= user:  # a note of the user's to themself
                    kind = "other"
                when = whens[i] or now.isoformat()
                by, *went_to = [{str(v).casefold() for v in who.values() if v} for who in (s, *people[0], *people[1])]
                out.append(Seen(str(id), when, links_of(head), kind, mine, "" if place == "sent" else place, [by], went_to,
                                True if addresses[0] & user else False if addresses[1] & user else None, head["bulk"] or by_machine(email),
                                when if replied is True or to_all is True else "", message_id=head["mid"] or "",
                                topic=topic(head["topic"] or (subject if isinstance(subject, str) else "")).casefold(), at=(f, i, times)))
        known[folder] = (times, out)
        return out

    def _parts(self, msgs, a: int, z: int, *props: str) -> list[list] | None:
        """These properties of the messages at the places a to z, 200 at a time:
        Outlook can't give the headers of thousands at once. None if there are
        fewer by now."""
        if z - a > 200:
            parts = [self._parts(msgs, i, min(i + 200, z), *props) for i in range(a, z, 200)]
            return None if None in parts else [sum(cols, []) for cols in zip(*parts)]
        try:
            got = [_ask(msgs[a + 1:z], prop) for prop in props]
        except Exception as exc:  # noqa: BLE001
            if getattr(exc, "errornumber", None) == -1719:  # no such place any more
                return None
            if getattr(exc, "errornumber", None) != -1741 or z - a < 2:  # too much for one answer
                raise
            mid = (a + z) // 2
            parts = [self._parts(msgs, a, mid, *props), self._parts(msgs, mid, z, *props)]
            return None if None in parts else [x + y for x, y in zip(*parts)]
        return got if all(len(col) == z - a for col in got) else None

    # -- attachments ------------------------------------------------------
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool,
                        event: bool = False) -> dict[str, Any]:
        import os
        import mactypes
        from . import replacing, target_path
        m = self._to_read(id)[0] if event else self._message(id)
        atts = m.attachments.get()
        if index > len(atts):
            raise OutlookError(f"The {'event' if event else 'message'} has {len(atts)} attachment(s); "
                               f"there is no number {index}.")
        a = atts[index - 1]
        path = target_path(directory, a.name.get(), overwrite)
        with replacing(path) as left:
            a.save(in_=mactypes.File(path))
            if not os.path.exists(path):
                raise OutlookError(f"Outlook did not write {path}. If Outlook asked for access to the "
                                   "folder, allow it and try again.")
        return {"path": path, "size": os.path.getsize(path), **left}

    def message_file_text(self, path: str) -> str:
        raise OutlookError("Outlook for Mac cannot open .msg files (a Windows Outlook format). "
                           "Save it with outlook_save_attachment instead.")

    def save_message(self, id: str, directory: str, fmt: str, overwrite: bool) -> dict[str, Any]:
        import os
        import subprocess
        import tempfile
        from . import printable_html, printable_text, replacing, target_path
        if fmt == "msg":
            raise OutlookError(".msg is Outlook for Windows' format; on the Mac save as eml.")
        m = self._message(id)
        subject = m.subject.get()
        subject = subject if isinstance(subject, str) and subject.strip() else "message"
        path = target_path(directory, f"{subject}.{fmt}", overwrite)
        with replacing(path) as left:
            if fmt == "eml":
                source = m.source.get()
                if not isinstance(source, str) or not source.strip():
                    raise OutlookError("Outlook has no source for this message (a draft not saved to "
                                       "the server yet?); save it as html or pdf.")
                with open(path, "w", encoding="utf-8", newline="") as f:
                    f.write(source.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n"))
            elif fmt == "txt":
                info = self.get_message(id, "text", 10_000_000)
                with open(path, "w", encoding="utf-8") as f:
                    f.write(printable_text(info, info.get("body")))
            else:
                info = self.get_message(id, "html", 10_000_000)
                page = printable_html(info, info.get("body"))
                if fmt == "html":
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(page)
                else:
                    with tempfile.TemporaryDirectory(prefix="ms-outlook-mcp-") as tmp:
                        src, script = os.path.join(tmp, "message.html"), os.path.join(tmp, "pdf.js")
                        with open(src, "w", encoding="utf-8") as f:
                            f.write(page)
                        with open(script, "w", encoding="utf-8") as f:
                            f.write(HTML_TO_PDF)
                        done = subprocess.run(["/usr/bin/osascript", "-l", "JavaScript", script, src, path],
                                              capture_output=True, timeout=60)
                        if done.returncode != 0 or not os.path.exists(path):
                            raise OutlookError("macOS could not make the PDF: "
                                               + done.stderr.decode(errors="replace").strip()[-300:])
        return {"path": path, "size": os.path.getsize(path), "format": fmt, **left}

    # -- writing mail -----------------------------------------------------
    def _entries(self, acct, name: str, needed: bool = False) -> list:
        """What an account's directory has for a name (EWS ResolveNames); nothing
        too when Outlook gave no answer, unless the answer is `needed`."""
        try:
            return self.app().resolve_names(acct, for_name=name) or []
        except Exception as exc:  # noqa: BLE001 - not an Exchange account, or no directory
            if needed and no_answer(exc):
                raise
            return []

    def _resolve(self, acct, text: str) -> tuple[str | None, str | None]:
        """(name, address) for a recipient; address None if Outlook cannot find one."""
        import appscript
        from . import is_address, parse_recipient
        name, address = parse_recipient(text)
        if is_address(address):
            return name, address
        found = self._entries(acct, address)
        if len(found) == 1:
            k = appscript.k
            return found[0].get(k.name) or address, found[0].get(k.address)
        return address, None

    def _add_recipients(self, msg, acct, people: list[str], kind, there: list[tuple[dict[str, Any], str]] | None = None,
                        notes: list[str] | None = None) -> list[str]:
        """Those Outlook finds no address for stay in the draft by name, as on
        Windows: the user sees them there, and send_draft refuses. `there` are
        who is on it already, with their field: they are left out, with a note."""
        import appscript
        from . import already_on, fitting, person_key
        k = appscript.k
        unresolved = []
        for text in people:
            at = next(iter(fitting(text, [x for x, _ in there], part=False)), None) if there is not None else None
            name, address = self._resolve(acct, text) if at is None else (None, None)
            person = {"name": name or address or text, "email": address}
            if there is not None:
                if at is None:
                    at = next((i for i, (x, _) in enumerate(there) if person_key(x) == person_key(person)), None)
                if at is not None:
                    notes.append(already_on(*there[at]))
                    continue
                there.append((person, {k.to_recipient: "to", k.cc_recipient: "cc", k.bcc_recipient: "bcc"}[kind]))
            if address is None:
                unresolved.append(text)
                record = {k.name: text}
            else:
                record = {k.address: address}
                if name:
                    record[k.name] = name
            self.app().make(new=kind, at=msg, with_properties={k.email_address: record})
        return unresolved

    def _attach(self, msg, paths: list[str]) -> None:
        import appscript
        import mactypes
        for path in paths:
            self.app().make(new=appscript.k.attachment, at=msg,
                            with_properties={appscript.k.file: mactypes.File(path)})

    def _people_in(self, ref) -> list[dict[str, Any]]:
        """The name and address of each of a message's To, Cc or Bcc recipients."""
        return [self._address(r) for r in ref.email_address.get()]

    @staticmethod
    def _from_whom(account) -> dict[str, str]:
        """The `from` of an answer. Without it if Outlook doesn't say: an error
        here would read as if the draft had failed, and a new one be deleted."""
        from . import as_recipient
        try:
            acct = account()
            return {"from": as_recipient(acct.name.get(), acct.email_address.get())}
        except Exception as exc:  # noqa: BLE001 - such as no account at all, for a draft On My Computer
            if no_answer(exc):
                raise
            return {}

    def _other_sender(self, msg) -> dict[str, str]:
        """The `from` of a draft that the user gave another sender in Outlook,
        such as a shared mailbox."""
        from . import as_recipient, is_address
        try:
            p = self._address(msg.sender.get())
            own = str(self._writes_from(msg).email_address.get()).casefold()
        except Exception as exc:  # noqa: BLE001 - it has none, or no account
            if no_answer(exc):
                raise
            return {}
        email = (p or {}).get("email") or ""
        return {"from": as_recipient(p.get("name"), email)} if is_address(email) and email.casefold() != own else {}

    def _summary(self, msg, unresolved: list[str]) -> dict[str, Any]:
        from . import as_recipient

        def shown(ref):
            return [as_recipient(p["name"], p["email"]) for p in self._people_in(ref)]
        out = {"id": str(msg.id.get()), "folder": self._folder_path(msg.folder.get()),
               "subject": msg.subject.get() or "", **(self._other_sender(msg) or self._from_whom(lambda: self._writes_from(msg))),
               "to": shown(msg.to_recipients),
               "cc": shown(msg.cc_recipients), "bcc": shown(msg.bcc_recipients),
               "attachments": len(msg.attachments.get()), "sent": False}
        if unresolved:
            out["unresolved"] = unresolved
            out |= self._known_elsewhere(msg, unresolved)
        return out

    def _known_elsewhere(self, msg, names: list[str]) -> dict[str, str]:
        """Whom of the names that a draft's account doesn't know another one does.
        Not of those it knows several of: one of these is meant."""
        from . import as_recipient, parse_recipient
        known = []
        try:
            own = self._writes_from(msg)
            others = self._others(own)
            for text in names[:5]:  # each one is a question to a server
                if others and self._entries(own, parse_recipient(text)[1]):
                    continue
                for a in others:
                    name, address = self._resolve(a, text)
                    if address:
                        known.append(f"{text!r} is {as_recipient(name, address)} in the account {name_in_path(a.name.get())!r}")
                        break
        except Exception as exc:  # noqa: BLE001 - the draft is there all the same
            if no_answer(exc):
                raise
        return {"unresolved_note": "; ".join(known) + ". To write to them from this draft, give the address; a new message can also be "
                                   "written from that account, with `account` in outlook_create_draft."
                                   + (" Only the first 5 names were looked up there." if len(names) > 5 else "")} if known else {}

    @staticmethod
    def _no_options(p) -> None:
        asked = [n for n in ("send_at", "read_receipt", "delivery_receipt", "sensitivity")
                 if getattr(p, n, None) is not None] + (["cancel_delay"] if getattr(p, "cancel_delay", False) else [])
        if asked:
            raise OutlookError(", ".join(asked) + (" isn't" if len(asked) == 1 else " aren't")
                               + " possible on the Mac: legacy Outlook's scripting has no delayed "
                               "delivery, receipts or sensitivity. Nothing was changed; set them in "
                               "Outlook's message window, or use Windows.")

    def _sender(self, who: str, acct=None) -> tuple[Any, dict | None, str | None]:
        """What makes a draft one from `who`: the account it goes through (None:
        the one it has), the sender to put on it (None: that account's own), and
        a note. `acct` is the draft's account; None for a new one, which can be
        made in any. Outlook takes any words for a sender, and once it is sent
        only an error in its own window says that they were wrong. What was
        found is kept for a minute, for the drafts of a whole list."""
        key, found = (who.casefold(), None if acct is None else str(acct.email_address.get())), self.__dict__.setdefault("_senders", {})
        if key not in found or time.monotonic() - found[key][0] > 60:
            found[key] = time.monotonic(), self._look_up_sender(who, acct)
        return found[key][1]

    def _look_up_sender(self, who: str, acct) -> tuple[Any, dict | None, str | None]:
        import appscript
        from . import as_recipient, parse_recipient, whole_address
        k = appscript.k
        who = parse_recipient(who)[1]
        if who.casefold() == "me":
            return None, None, None
        own = self._account_named(lambda n: n.casefold() == who.casefold(), lambda n: same_name(n, who))
        if own is not None:
            return own, None, None
        domain = who.rpartition("@")[2].casefold()
        places = [a for kind, a in self._accounts() if kind == "exchange"]
        first = acct if acct is not None else self._account(None)
        places.sort(key=lambda a: (str(a.email_address.get()).rpartition("@")[2].casefold() != domain, a != first))
        for a in places:
            found = [(str(e.get(k.name) or e.get(k.address)), e.get(k.address)) for e in self._entries(a, who, needed=True) if e.get(k.address)]
            found = [x for x in found if who.casefold() in (x[0].casefold(), x[1].casefold())] or found
            if len(found) > 1:  # one of these is meant, not one that another account knows
                raise OutlookError(f"Outlook knows more than one mailbox {who!r}: " + ", ".join(as_recipient(*x) for x in found[:10])
                                   + (", and more" if len(found) > 10 else "") + ". Give the address of the one that is meant. Nothing was made or changed.")
            if found:
                (name, address), named = found[0], who.casefold() in (found[0][0].casefold(), found[0][1].casefold())
                own = self._account_named(lambda n: n.casefold() == address.casefold())  # by another name or address of theirs
                if own is not None:
                    return own, None, None
                return a, {k.name: name, k.address: address}, (None if named else f"Outlook took {who!r} as {as_recipient(name, address)}: "
                                                               "make sure that is the mailbox the user means.")
        if whole_address(who):
            near = places[0] if places and str(places[0].email_address.get()).rpartition("@")[2].casefold() == domain else acct
            return near, {k.name: who, k.address: who}, (f"Outlook does not know {who} as an Exchange mailbox, as when the address book hides it. "
                                                         "The draft is from it all the same; have the user check the address.")
        raise OutlookError(f"Outlook knows no Exchange mailbox {who!r}. Give its address "
                           "(outlook_find_people lists who matches). Nothing was made or changed.")

    def _write_for(self, m, sender: tuple[Any, dict | None, str | None]) -> None:
        """Make a draft one from whom `_sender` found."""
        import appscript
        k = appscript.k
        acct, record, _ = sender
        if acct is not None and m.account.get() != acct:
            m.account.set(acct)
        if record is None:
            own = self._writes_from(m)
            record = {k.name: own.name.get(), k.address: own.email_address.get()}
        m.sender.set(record)
        now = self._address(m.sender.get())["email"]
        if str(now).casefold() != str(record[k.address]).casefold():
            raise OutlookError(f"Outlook did not take {record[k.address]!r} as the sender.")

    def writes_for(self, who: str | None, account: str | None) -> dict[str, Any]:
        """Whom drafts would be from, before any is made."""
        import appscript
        from . import as_recipient
        k = appscript.k
        acct, record, note = self._sender(who or "me", self._account(account) if account else None)
        if record is not None:
            return {"from": as_recipient(record[k.name], record[k.address]), **({"notes": [note]} if note else {})}
        acct = acct if acct is not None else self._account(account)
        return self._from_whom(lambda: acct)

    def create_draft(self, p) -> dict[str, Any]:
        self._no_options(p)
        import appscript
        from . import text_to_html
        k = appscript.k
        sender = self._sender(p.from_mailbox, self._account(p.account) if p.account else None) if p.from_mailbox else None
        acct = sender[0] if sender and sender[0] is not None else self._account(p.account)
        html = p.body if p.body_format == "html" else text_to_html(p.body, inline=True)
        if p.signature:
            html += self._signature_html(p.signature)
        # Made inside the account's Drafts: made anywhere else, Outlook keeps it in
        # the DEFAULT account's Drafts even when `account` names another one.
        msg = self.app().make(new=k.outgoing_message, at=acct.drafts.get(), with_properties={
            k.subject: p.subject, k.content: html, k.account: acct,
            k.priority: {"low": k.priority_low, "normal": k.priority_normal, "high": k.priority_high}[p.importance]})
        with self._whole(msg):
            unresolved = []
            if sender and sender[1]:
                self._write_for(msg, sender)
            for people, kind in ((p.to, k.to_recipient), (p.cc, k.cc_recipient), (p.bcc, k.bcc_recipient)):
                unresolved += self._add_recipients(msg, acct, people, kind)
            self._attach(msg, p.attachments)
            return self._noted(self._summary(msg, unresolved), sender)

    @staticmethod
    def _noted(out: dict[str, Any], sender) -> dict[str, Any]:
        return {**out, "notes": [sender[2]]} if sender and sender[2] else out

    @contextlib.contextmanager
    def _whole(self, draft):
        """A draft that fails on the way goes to Deleted Items, or trying again
        makes a second one. Not when Outlook gave no answer: it may still be at it."""
        try:
            yield
        except Exception as exc:
            if not no_answer(exc):
                with contextlib.suppress(Exception):
                    draft.delete()
            raise

    def respond(self, p, how: str, to: list[str]) -> dict[str, Any]:
        import appscript
        from . import insert_html_on_top, text_to_html
        k = appscript.k
        self._no_options(p)
        m = self._message(p.id)
        sig = self._signature_html(p.signature) if p.signature else ""  # before making anything
        acct = self._writes_from(m)
        sender = self._sender(p.from_mailbox, acct) if p.from_mailbox else None
        if how == "forward":
            r = m.forward(opening_window=False)
        else:
            r = m.reply_to(opening_window=False, reply_to_all=(how == "reply_all"))
        with self._whole(r):
            r = self._into_drafts(r, acct)
        with self._whole(r):
            if sender:
                self._write_for(r, sender)
                acct = sender[0] if sender[0] is not None else acct  # the one that names are looked up in
            unresolved = self._add_recipients(r, acct, to, k.to_recipient) if to else []
            cc = getattr(p, "cc", None)
            if cc:
                unresolved += self._add_recipients(r, acct, cc, k.cc_recipient)
            fragment = (p.body if p.body_format == "html" else text_to_html(p.body, inline=True)) if p.body else ""
            fragment += sig
            if fragment:
                r.content.set(insert_html_on_top(self._html_of(r), fragment))
            self._attach(r, p.attachments)
            out = self._noted(self._summary(r, unresolved), sender)
            if how == "reply_all" and sender and sender[1]:
                name, address = sender[1][k.name], sender[1][k.address].casefold()
                if any(str(x["email"]).casefold() == address for ref in (r.to_recipients, r.cc_recipients) for x in self._people_in(ref)):
                    out["notes"] = [*out.get("notes", []),
                                    f"{name} is among the recipients too, as Outlook keeps it there, so it gets a copy of its own reply."]
            return out

    @staticmethod
    def _html_of(m) -> str:
        """A draft's HTML. Outlook answers a plain-text message in plain text,
        and as HTML that has no lines, and no address where "<address>" is."""
        from . import html_of_plain
        content = m.content.get() or ""
        return html_of_plain(content) if m.has_html.get() is False else content

    def _into_drafts(self, msg, acct):
        """Move a reply or forward from "Temporary Items" into the account's Drafts.

        The move gives it a new id and returns nothing, so the new item is the
        one in Drafts that was not there before."""
        drafts = acct.drafts.get()
        before = set(drafts.messages.id.get())
        msg.move(to=drafts)
        try:
            new = [i for i in drafts.messages.id.get() if i not in before]
        except Exception as exc:  # noqa: BLE001
            if no_answer(exc):
                raise
            raise OutlookError("Outlook made the reply and moved it to Drafts, but then didn't say which one it is "
                               f"({reason(exc)}). Look for it in Outlook's Drafts before making another.") from exc
        if len(new) != 1:
            raise OutlookError("Outlook made the reply but it did not arrive in Drafts; "
                               "look for it in Outlook's Drafts, \"Temporary Items\" and Deleted Items.")
        return self.app().messages.ID(new[0])

    def _draft(self, id: str):
        m = self._message(id)
        try:
            sent = m.was_sent.get()
        except Exception:  # noqa: BLE001 - not an outgoing message
            sent = True
        if sent:
            raise OutlookError("That item is not an unsent draft, so it was left alone.")
        return m

    def update_draft(self, p) -> dict[str, Any]:
        """Each change is saved at once here, and none can be taken back: when
        one fails, what was changed before it is said."""
        changed: list[str] = []
        try:
            return self._change_draft(p, changed)
        except Exception as exc:
            if not changed or no_answer(exc):
                raise
            why = str(exc) if isinstance(exc, OutlookError) else unexpected(exc)
            raise OutlookError(f"{why.rstrip().rstrip('.')}. This was changed on the draft before that: " + ", ".join(dict.fromkeys(changed))
                               + " (the last of them perhaps only in part). Read the draft before going on.") from exc

    def _change_draft(self, p, changed: list[str]) -> dict[str, Any]:
        import appscript
        from . import FIELDS, edit_html_text, moves, on_draft, rewrite, text_to_html, topic
        k = appscript.k
        self._no_options(p)
        m = self._draft(p.id)
        kept, note, notes = [], None, []
        sender = self._sender(p.from_mailbox, self._writes_from(m)) if p.from_mailbox else None
        atts = m.attachments.get()
        names = [str(a.name.get()) for a in atts]
        missing = [n for n in p.remove_attachments if n.casefold() not in {x.casefold() for x in names}]
        if missing:
            raise OutlookError("The draft has no attachment named " + ", ".join(repr(n) for n in missing)
                               + "; nothing was changed. Its attachments: "
                               + (", ".join(repr(n) for n in names) or "none") + ".")
        if p.edits:  # first, so a failed edit leaves the draft untouched
            html, counts = edit_html_text(self._html_of(m), p.edits, notes)
        if p.body is not None:
            new = p.body if p.body_format == "html" else text_to_html(p.body, inline=True)
            if not p.whole:
                subject = (m.subject.get() or "").strip()  # all there is here to tell a reply; its quote has an element or headers
                new, kept, note = rewrite(self._html_of(m), new, self._signatures_html, topic(subject) != subject)
        acct = (sender[0] if sender and sender[0] is not None else self._writes_from(m) if any(getattr(p, f) or getattr(p, f"add_{f}") for f in FIELDS) else None)  # for finding people by name
        rows = [(m.to_recipients, k.to_recipient), (m.cc_recipients, k.cc_recipient), (m.bcc_recipients, k.bcc_recipient)]
        off: list[tuple[int, int, Any]] = []  # who is taken off: the field, the place in it, and Outlook's record
        if p.remove_recipients:
            places = [(f, n, record) for f, (ref, _) in enumerate(rows) for n, record in enumerate(ref.email_address.get())]
            people = [self._address(record) for *_, record in places]
            off = [places[i] for i in sorted({i for who in p.remove_recipients for i in on_draft(who, people)})]
        moved, add = moves(p, [self._address(record) for *_, record in off])
        unresolved: list[str] = []
        # `changed` has each field before it is touched, for when that fails.
        if sender:
            changed.append("from")
            self._write_for(m, sender)
            notes += filter(None, [sender[2]])
        if p.subject is not None:
            changed.append("subject")
            m.subject.set(p.subject)
        for i, field in moved.items():  # added first: if that fails, nobody is lost
            changed.append(field)
            self.app().make(new=rows[FIELDS.index(field)][1], at=m, with_properties={k.email_address: off[i][2]})
        for f, n, _ in sorted(off, key=lambda x: (x[0], -x[1])):  # from the end of each, so the others keep their place
            changed.append(FIELDS[f])
            rows[f][0].get()[n].delete()
        for field, (ref, kind) in zip(FIELDS, rows):
            people, more = getattr(p, field), add[field]
            if people is not None:
                changed.append(field)
                for r in reversed(ref.get()):
                    r.delete()
                unresolved += self._add_recipients(m, acct, people, kind)
            if more:
                there = [(x, f) for f, (r, _) in zip(FIELDS, rows) for x in self._people_in(r)]
                said = len(notes)
                changed.append(field)
                unresolved += self._add_recipients(m, acct, more, kind, there, notes)
                if len(notes) - said == len(more):  # all of them were there
                    changed.pop()
        if p.importance:
            changed.append("importance")
            m.priority.set({"low": k.priority_low, "normal": k.priority_normal,
                            "high": k.priority_high}[p.importance])
        if p.body is not None or p.edits:
            changed.append("body")
            m.content.set(new if p.body is not None else html)
        if p.remove_attachments or p.attach:
            changed.append("attachments")
        for name in p.remove_attachments:
            for a in m.attachments.get():
                if str(a.name.get()).casefold() == name.casefold():
                    a.delete()
                    break
        self._attach(m, p.attach)
        changed[:] = dict.fromkeys(changed)
        out = self._summary(m, unresolved)
        out["changed"] = changed
        if kept:
            out["kept"] = kept
        if note or notes:
            out["notes"] = [*filter(None, [note]), *notes]
        if p.edits:
            out["edits"] = counts
        return out

    def send_draft(self, id: str) -> dict[str, Any]:
        import appscript
        from . import is_address
        m = self._draft(id)
        summary = self._summary(m, [])
        if not (summary["to"] or summary["cc"] or summary["bcc"]):
            raise OutlookError("The draft has no recipients; nothing was sent.")
        k = appscript.k
        people = [r for ref in (m.to_recipients, m.cc_recipients, m.bcc_recipients) for r in ref.email_address.get()]
        bad = []
        for r in people:
            r = r if isinstance(r, dict) else {k.type: k.unresolved_address}
            address = r.get(k.address)
            if not isinstance(address, str) or not address:
                # Outlook gives every recipient a type, in replies too: this one
                # for all but groups from the user's contacts, which need no address.
                if r.get(k.type) == k.unresolved_address:
                    bad.append(r.get(k.name) or "?")
            elif not is_address(address.strip()) and ("@" in address or "/" not in address):
                # Several in one, or a name; Exchange's own ("/o=Org/cn=ana") has slashes.
                bad.append(address)
        if bad:
            raise OutlookError("Outlook has no address for " + ", ".join(repr(b) for b in bad)
                               + "; nothing was sent. Fix the addresses in the draft first.")
        others = bool(self._other_sender(m))
        m.send()
        return {"sent": True, "subject": summary["subject"], **({"from": summary["from"]} if "from" in summary else {}), "to": summary["to"],
                "cc": summary["cc"], "bcc": summary["bcc"],
                "note": "Handed to Outlook. The first send by a script makes Outlook ask "
                        "whether to allow it: if this one does not arrive, look at Outlook."
                        + (" Its sender is not the account's own address: Outlook puts it back in Drafts if the account may "
                           "not send for that one." if others else "")}

    def discard_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        from . import NOT_FOUND_AGAIN
        self._not_deleted(m.folder.get())
        out = {"discarded": True, "subject": m.subject.get() or "", **self._delete(m, id, self._paths())}
        return out if out["new_id"] else {**out, "note": NOT_FOUND_AGAIN}

    # -- calendar ---------------------------------------------------------
    WINDOWS_ONLY = ("{what} isn't possible on the Mac: legacy Outlook's scripting cannot send "
                    "meeting invitations. Do it in Outlook itself, or from Windows.")

    def _calendar(self, calendar: str | None, owner: str | None):
        if owner:
            raise OutlookError("Reading someone else's calendar isn't available on the Mac; "
                               "use outlook_get_free_busy.")
        return self._in_account(calendar, "Calendar", self.app().calendars, "calendar", "default_calendar")

    @staticmethod
    def _show_as(value) -> str:
        import appscript
        k = appscript.k
        return {k.free: "free", k.tentative: "tentative", k.busy: "busy",
                k.out_of_office: "out_of_office"}.get(value, "busy")

    def list_events(self, start, end, calendar, owner, limit) -> dict[str, Any]:
        import appscript
        its = appscript.its
        acct, cal = self._calendar(calendar, owner)
        # Outlook has a series as one event, at its first time.
        # The times asked for are wider, for the all-day events that Outlook keeps in UTC.
        events = [r for r in self._event_rows(cal.calendar_events[(its.start_time < end + ZONES).AND(its.end_time > start - ZONES)], acct)
                  if (not r["recurring"] or "series_id" in r) and self._within(r, start, end)]
        series = cal.calendar_events[(its.is_recurring == True).AND(its.start_time < end + ZONES)]  # noqa: E712 - an appscript test
        unclear, last = [], self._last_days(series)
        for row in self._event_rows(series, acct):
            if "series_id" in row:  # a changed occurrence, listed above
                continue
            if row["id"] in last and row["start"] and row["end"]:
                length = dt.datetime.fromisoformat(row["end"]) - dt.datetime.fromisoformat(row["start"])
                if last[row["id"]] + length + dt.timedelta(days=1) < start:  # long over
                    continue
            try:
                times = self._occurrences(row["id"], start, end)
            except Unclear as why:
                unclear.append(f"{row['subject']!r} (id {row['id']}: {why})")
                if self._within(row, start, end):
                    events.append(row)
                continue
            events += [{**row, "id": self._occurrence_id(row["id"], s), "start": iso(s), "end": iso(e), "series_id": row["id"]}
                       for s, e in times]
        events.sort(key=lambda x: x["start"] or "")
        out = {"calendar": self._at(acct, cal), "count": min(len(events), limit),
               "more": len(events) > limit, "events": events[:limit]}
        notes = []
        if unclear:
            notes.append("The times of these series could not be worked out, so they are listed at their first time at "
                         "most; look in Outlook for the others: " + "; ".join(unclear) + ".")
        if notes:
            out["note"] = " ".join(notes)
        return out

    @staticmethod
    def _within(row, start, end) -> bool:
        return (row["start"] or "") < iso(end) and (row["end"] or "") > iso(start)

    @staticmethod
    def _last_days(series) -> dict[str, dt.datetime]:
        """{id: its last day} of the series that end on a day: one question for
        all of them, where the times of each one take 8 ms."""
        import appscript
        k = appscript.k
        out = {}
        try:
            for i, pattern in zip(series.id.get(), series.recurrence.get()):
                until = pattern[k.end_date].get(k.data_) if isinstance(pattern, dict) and k.end_date in pattern else None
                if isinstance(until, dt.datetime):
                    out[str(i)] = until
        except Exception:  # noqa: BLE001 - it only saves time
            return {}
        return out

    @staticmethod
    def _occurrence_id(series: str, start) -> str:
        return f"{series}@{iso(start)[:16]}"

    def _occurrences(self, series: str, start, end) -> list[tuple[dt.datetime, dt.datetime]]:
        """(start, end) of a series' occurrences between two times."""
        ev = self.app().calendar_events.ID(int(series))
        try:
            text, begins, all_day = ev.icalendar_data.get(), ev.start_time.get(), ev.all_day_flag.get() is True
            zone = ev.timezone.get() if all_day else None
        except Exception as exc:  # noqa: BLE001 - one bad series must not hide the others
            raise Unclear(f"Outlook does not give its pattern ({exc})") from None
        if not isinstance(text, str):
            raise Unclear("Outlook does not give its pattern")
        try:
            if not all_day:
                return occurrences(text, start, end, begins)
            days = [whole_days(s, e, True, zone) for s, e in occurrences(text, start - ZONES, end + ZONES, begins)]
            return [(s, e) for s, e in days if s < end and e > start]
        except (ValueError, OverflowError, OSError) as exc:  # a time no computer has, such as after the year 9999
            raise Unclear(f"it has a time that can't be worked out ({exc})") from None

    SERIES_NOTE = ("On the Mac a series that matches is listed once, at its first time; "
                   "outlook_list_events lists its occurrences. A change or deletion through its id "
                   "applies to the whole series.")

    def _calendars(self) -> list[tuple[Any, Any, bool]]:
        """(account, calendar, is the account's default) for every account's
        calendars."""
        import appscript
        own: dict = {}
        out = []
        for c in self.app().calendars.get():
            try:
                acct, name = c.account.get(), c.name.get()
                if not isinstance(name, str) or not name or acct == appscript.k.missing_value:
                    continue  # On My Computer: no account to name it by
                if acct not in own:
                    own[acct] = self._default_of(acct, "default_calendar")
                out.append((acct, c, c == own[acct] if own[acct] is not None else name == "Calendar"))
            except Exception:  # noqa: BLE001 - local calendars have no account
                continue
        return out

    def list_calendars(self) -> dict[str, Any]:
        cals = [{"path": self._at(a, c), "default": d} for a, c, d in self._calendars()]
        return {"count": len(cals), "calendars": cals}

    def search_events(self, p, since, until) -> dict[str, Any]:
        import appscript
        its = appscript.its
        cond = None

        def both(a, b):
            return a if b is None else (b if a is None else a.AND(b))
        for w in words(p.text):
            cond = both(cond, its.subject.contains(w).OR(its.plain_text_content.contains(w)))
        if p.subject:
            cond = both(cond, its.subject.contains(p.subject))
        if p.location:
            cond = both(cond, its.location.contains(p.location))
        s, u = since - ZONES, until + ZONES  # local times, as Outlook takes them; wider, as in list_events
        # a series is listed at its first time, so one begun before `since` still counts
        when = (its.start_time < u).AND(its.end_time > s).OR(
            (its.is_recurring == True).AND(its.start_time < u))  # noqa: E712 - an appscript test
        cond = both(cond, when)
        if p.calendar:
            acct, cal = self._calendar(p.calendar, None)
            cals = [(acct, cal)]
        else:
            cals = [(a, c) for a, c, _ in self._calendars()]
        searched = [self._at(a, c) for a, c in cals]
        wanted = None
        if p.category:
            wanted = [c for c in self.app().categories.get() if c.name.get().casefold() == p.category.casefold()]
            if not wanted:
                cals = []  # no such category: nothing can match
        events = []
        for acct, cal in cals:
            path = self._at(acct, cal)
            ref = cal.calendar_events[cond]
            rows = self._event_rows(ref, acct)
            if wanted:  # read in one go, in the same order as the rows
                by_id = dict(zip(ref.id.get(), ref.category.get()))
                # Outlook can hold two categories of one name (one per account)
                rows = [r for r in rows if any(c in wanted for c in (by_id.get(int(r["id"])) or []))]
            for row in rows:
                if self._within(row, since, until) or (row["recurring"] and "series_id" not in row and (row["start"] or "") < iso(until)):
                    row["calendar"] = path
                    events.append(row)
        events.sort(key=lambda x: x["start"] or "")
        return {"searched": searched,
                "since": iso(since), "until": iso(until), "count": min(len(events), p.limit),
                "more": len(events) > p.limit, "events": events[:p.limit], "note": self.SERIES_NOTE}

    def _event_rows(self, ref, acct) -> list[dict[str, Any]]:
        import appscript
        k = appscript.k
        ids = ref.id.get()
        cols = [ref.subject.get(), ref.start_time.get(), ref.end_time.get(), ref.all_day_flag.get(),
                ref.location.get(), ref.organizer.get(), ref.free_busy_status.get(), ref.is_recurring.get(),
                ref.timezone.get(), ref.attendees.get()]
        # An occurrence that was moved or changed is an event of its own.
        masters = ref.master.get() if any(ref.is_occurrence.get()) else [k.missing_value] * len(ids)
        series: dict = {}
        me = acct.email_address.get().casefold()
        events = []
        for i, eid in enumerate(ids):
            subject, s, e, allday, loc, org, fbs, rec, zone, invited = (c[i] for c in cols)
            organizer = org if isinstance(org, str) and org else None
            mine = organizer is not None and me in organizer.casefold()
            s, e = whole_days(s, e, allday, zone)
            events.append({"id": str(eid), "subject": title_of(subject), "start": iso(s), "end": iso(e),
                           "all_day": bool(allday), "location": loc if isinstance(loc, str) and loc else None,
                           # In an Exchange account every event has an organizer, those without anyone invited too.
                           "meeting": organizer is not None and (not mine or bool(isinstance(invited, list) and invited)),
                           "organizer": organizer,
                           "i_organize": mine,
                           "show_as": self._show_as(fbs), "recurring": bool(rec)})
            if masters[i] != k.missing_value:
                if masters[i] not in series:
                    series[masters[i]] = str(masters[i].id.get())
                events[-1].update(recurring=True, series_id=series[masters[i]], changed_occurrence=True)
        return events

    def _event(self, id: str, reading: bool = False):
        """The event of an id. That of an invitation has its own, unless it is
        gone from the calendar: then, for `reading`, what the invitation says."""
        if "@" in id:
            raise OutlookError("On the Mac one occurrence of a meeting can't be answered: Outlook would never send the answer. Nothing was "
                               f"changed. Answer it in Outlook, or the whole series with its id: {id.partition('@')[0]!r}.")
        try:
            n = int(id)
        except ValueError:
            raise OutlookError(f"{id!r} is not an event id on the Mac (they are numbers).") from None
        ev = self.app().calendar_events.ID(n)
        try:
            ev.subject.get()
            return ev
        except Exception:  # noqa: BLE001 - maybe a meeting message
            pass
        m = self.app().messages.ID(n)
        try:
            copy = m.meeting.get() if m.is_meeting.get() else None
            if copy is not None:
                copy.start_time.get()  # there is one
        except Exception as exc:  # noqa: BLE001
            if no_answer(exc):
                raise
            copy = None
        if copy is None:
            raise OutlookError(f"No event with id {id}. Ids come from outlook_list_events.")
        ev = self._in_calendar(m, copy)
        if ev is None and not reading:
            raise OutlookError("That meeting message has no event in the calendar (it may be a cancellation or an answer, or the event was "
                               "deleted); nothing was changed. If the invitation has only just come in, Outlook may still be fetching the "
                               "event: try again in a minute. One that stays without it can only be answered in Outlook.")
        return copy if ev is None else ev

    @staticmethod
    def _identity(ev) -> tuple | None:
        """What an event is known by; None when Outlook gives no text of it."""
        try:
            return identity(ev.icalendar_data.get())
        except Exception as exc:  # noqa: BLE001 - one that can't be read
            if no_answer(exc):
                raise
            return None

    def _in_calendar(self, m, copy):
        """The event in the calendar that the `meeting` of the invitation `m`
        stands for, or None. That one is a copy: to accept or change it does
        nothing, and gives no error. The same meeting can be in the calendar of
        another account that was invited too, and it is not the one to answer."""
        import appscript
        its, near, events = appscript.its, dt.timedelta(minutes=1), self.app().calendar_events
        own, acct = self._identity(copy), m.account.get()
        if not own:
            return None
        start = copy.start_time.get()
        for test in ((its.start_time > start - near).AND(its.start_time < start + near), its.subject == copy.subject.get()):
            known = acct != appscript.k.missing_value
            found = (ev for ev in events[test].get() if self._identity(ev) == own and (not known or ev.account.get() == acct))
            found = list(itertools.islice(found, 1 if known else 2))
            if len(found) > 1:  # moved to On My Computer: no telling whose it was
                return None
            if found:
                return found[0]
        return None

    def _to_read(self, id: str):
        """(event, None), or for one occurrence of a series (the series, the
        occurrence's start and end)."""
        series, at, when = id.partition("@")
        if not at:
            return self._event(id, reading=True), None
        ev = self._event(series)
        try:
            start = dt.datetime.strptime(when, "%Y-%m-%dT%H:%M")
        except ValueError:
            start = None
        try:
            near = self._occurrences(series, start - dt.timedelta(minutes=1), start + dt.timedelta(minutes=1)) if start else []
        except Unclear as why:
            raise OutlookError(f"The times of the series {series!r} could not be worked out ({why}); look in Outlook, or read "
                               "the whole series with its id.") from None
        for times in near:
            if self._occurrence_id(series, times[0]) == id:
                return ev, times
        raise OutlookError(f"The series {series!r} has no occurrence at {when!r}, or it was moved or changed since. "
                           "outlook_list_events gives the ids.")

    def get_event(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        import appscript
        from . import cut, join_link
        k = appscript.k
        ev, when = self._to_read(id)
        p = _properties(ev)

        def own_id(ev):  # an invitation whose event is gone has none: k.missing_value
            own = ev.id.get()
            return id if own in (None, k.missing_value) else str(own)
        attendees = []
        for a in ev.attendees.get():
            entry = self._address(a.email_address.get())
            try:
                entry["type"] = {k.optional_attendee_type: "optional", k.resource_attendee_type: "room"}.get(a.type.get(), "required")
            except Exception:  # noqa: BLE001
                pass
            try:
                status = a.status.get()
                entry["response"] = {k.accepted: "accepted", k.declined: "declined", k.tentative: "tentative",
                                     k.not_responded: "not_responded", k.no_response: "none"}.get(status, str(status))
            except Exception:  # noqa: BLE001 - not readable for every attendee
                entry["response"] = "unknown"
            attendees.append(entry)
        org = p.get(k.organizer)
        start, end = when or _times_of(ev, p)
        out: dict[str, Any] = {
            "id": id if when else own_id(ev), "subject": title_of(p.get(k.subject)), "start": iso(start), "end": iso(end),
            "all_day": bool(p.get(k.all_day_flag)), "location": p.get(k.location) or None,  # k.missing_value counts as false
            "organizer": org if isinstance(org, str) and org else None,
            "show_as": self._show_as(p.get(k.free_busy_status)),
            "recurring": bool(p.get(k.is_recurring)),
            "reminder_minutes": p.get(k.reminder_time) if p.get(k.has_reminder) else -1,
            "private": bool(p.get(k.is_private)),
            "categories": [c.name.get() for c in (p.get(k.category) or [])],
            "attendees": attendees,
            "attachments": self._event_attachments(ev),
        }
        if when:
            out["series_id"] = id.partition("@")[0]
        elif p.get(k.master, k.missing_value) != k.missing_value:
            out.update(recurring=True, series_id=str(p[k.master].id.get()), changed_occurrence=True)
        if out["categories"]:
            out["category_colors"] = self._category_colors(out["categories"])
        link = join_link(out["location"], markup=p.get(k.content))
        if link:
            out["join_link"] = link
        if out["recurring"]:
            try:
                of = p[k.master] if p.get(k.master, k.missing_value) != k.missing_value else ev
                out["recurrence"] = pattern(of.icalendar_data.get())
            except Exception as exc:  # noqa: BLE001 - a rule that isn't known
                if no_answer(exc):
                    raise
                out["recurrence"] = {"note": "How it repeats can't be read here; Outlook shows it."}
        if body != "none":
            text = p.get(k.content) if body == "html" else p.get(k.plain_text_content)
            out.update(cut(text if isinstance(text, str) else "", max_chars))
        return out

    @staticmethod
    def _event_attachments(ev) -> list[dict[str, Any]]:
        names, sizes = ev.attachments.name.get(), ev.attachments.file_size.get()
        return [{"index": i, "name": n, "size": s} for i, (n, s) in enumerate(zip(names, sizes), 1)]

    def _add_files(self, ev, paths: list[str]) -> None:
        """Attach `paths`; if Outlook refuses one, take off the ones it took."""
        before = len(ev.attachments.get())
        for path in paths:
            try:
                self._attach(ev, [path])
            except Exception as e:  # noqa: BLE001
                for a in reversed(ev.attachments.get()[before:]):
                    a.delete()
                raise OutlookError(f"Outlook did not attach {path!r} ({reason(e)}); nothing was changed.") from None

    @staticmethod
    def _attachment_picks(ev, wanted: list) -> list:
        """The attachments `wanted` names (file names, any case, or indexes from
        1), in Outlook's order, each once; refused if one is missing."""
        atts = ev.attachments.get()
        names = [a.name.get() for a in atts]
        found, missing = set(), []
        for w in wanted:
            if isinstance(w, int):
                (found.add(w) if 1 <= w <= len(names) else missing.append(w))
                continue
            hit = [i for i, n in enumerate(names, 1) if n.casefold() == w.casefold()]
            (found.add(hit[0]) if hit else missing.append(w))
        if missing:
            raise OutlookError("No attachment " + ", ".join(repr(w) for w in missing)
                               + "; nothing was changed. Its attachments: "
                               + (", ".join(f"{i} {n!r}" for i, n in enumerate(names, 1)) or "none") + ".")
        return [(names[i - 1], atts[i - 1]) for i in sorted(found)]

    def _precheck(self, p) -> dict:
        """Refuse what the Mac can't set, before anything is made or changed.
        Gives the categories asked for, by name folded, as Outlook's objects."""
        if p.show_as == "working_elsewhere":
            raise OutlookError("\"working_elsewhere\" isn't available on the Mac.")
        if not p.categories:
            return {}
        cats = {c.name.get().casefold(): c for c in self.app().categories.get()}
        missing = [c for c in p.categories if c.casefold() not in cats]
        if missing:
            raise OutlookError("No such categories: " + ", ".join(repr(c) for c in missing)
                               + ". outlook_create_category adds one.")
        return cats

    def _into_this_zone(self, ev, p) -> None:
        """Keep an event in this computer's time zone from now on. Refused when
        Outlook doesn't take it and the event's own is another one."""
        import appscript
        k, here = appscript.k, self.time_zone()
        try:
            if here:
                ev.timezone.set({k.name: here})
                return
        except Exception as exc:  # noqa: BLE001 - a zone Outlook doesn't know
            if no_answer(exc):
                raise
        zone = ev.timezone.get()
        offset = zone.get(k.offset) if isinstance(zone, dict) else None
        if isinstance(offset, int) and offset != p.start.astimezone().utcoffset().total_seconds():
            raise OutlookError(f"Outlook keeps this event in another time zone ({zone.get(k.name)}) and did not take this computer's ({here or 'unknown'}), "
                               "so its new days would be hours off for everyone else. "
                               + ("Only its attachments were changed" if p.add_attachments or p.remove_attachments else "Nothing was changed")
                               + "; change the days in Outlook itself.")

    @staticmethod
    def _shown_as(name: str | None):
        import appscript
        return getattr(appscript.k, name) if name else None

    def _set_fields(self, ev, p, cats=None) -> None:
        import appscript
        k = appscript.k
        if cats is None:
            cats = self._precheck(p)
        whole = (p.start is not None or p.all_day is not None) and ev.all_day_flag.get() is True
        # In another zone, such as the UTC in which Outlook keeps an all-day event that was on the server, midnight
        # here would go there as 02:00. So does the event as it is, if it is only told again that it is all-day.
        if p.start is not None and (whole or p.all_day):  # before the times: it moves those of a timed event
            self._into_this_zone(ev, p)
        if p.subject is not None:
            ev.subject.set(p.subject)
        if p.all_day is not None and p.all_day is not whole:
            ev.all_day_flag.set(p.all_day)
        if p.start is not None:
            ev.start_time.set(p.start)
        if p.end is not None:
            ev.end_time.set(p.end)
        if p.location is not None:
            ev.location.set(p.location)
        if p.body is not None:
            ev.plain_text_content.set(p.body)
        if p.show_as is not None:
            ev.free_busy_status.set(self._shown_as(p.show_as))
        if p.reminder_minutes is not None:
            if p.reminder_minutes < 0:
                ev.has_reminder.set(False)
            else:
                ev.has_reminder.set(True)
                ev.reminder_time.set(p.reminder_minutes)
        if p.private is not None:
            ev.is_private.set(p.private)
        if p.categories is not None:
            ev.category.set([cats[c.casefold()] for c in p.categories])

    def create_event(self, p) -> dict[str, Any]:
        import appscript
        k = appscript.k
        if p.attendees or p.optional_attendees or p.rooms:
            raise OutlookError(self.WINDOWS_ONLY.format(what="Inviting people or rooms"))
        acct, cal = self._calendar(p.calendar, None)
        cats = self._precheck(p)  # before anything is made
        series, start = None, p.start
        if p.recurrence:
            series, first = self._recurrence(p.recurrence, p.start.date(), p.end - p.start)
            start = dt.datetime.combine(first, p.start.time())
        ev = self.app().make(new=k.calendar_event, at=cal, with_properties={
            k.subject: p.subject, k.start_time: start, k.end_time: start + (p.end - p.start)})
        try:
            self._fresh[ev.id.get()] = time.monotonic(), None
            if series:
                self._repeat(ev, series)
            self._add_files(ev, p.attachments)
            self._set_fields(ev, p.model_copy(update={"subject": None, "start": None, "end": None}), cats)
        except Exception as exc:
            if not no_answer(exc):  # then Outlook may still be at it
                try:
                    settled = self._settled(ev, 0)
                    ev.delete()
                except Exception as then:  # noqa: BLE001 - what went wrong first is told first
                    raise OutlookError(f"{reason(exc).rstrip('.')}. But the unfinished event may still be there ({reason(then).rstrip('.')}): "
                                       "look for it with outlook_list_events and delete it.") from exc
                if not settled:
                    raise OutlookError(f"{reason(exc).rstrip('.')}. {self.NOT_SETTLED.format(what='what was made of it may come back')}") from exc
            raise
        out = self.get_event(str(ev.id.get()), "none", 0)
        if p.reminder_minutes is None and out["reminder_minutes"] >= 0:
            out["reminder_defaulted"] = True  # Outlook's own default, not the caller's
        return out

    @staticmethod
    def _recurrence(r, day: dt.date, length: dt.timedelta) -> tuple[dict, dt.date]:
        """A pattern as Outlook takes it, and the first date on it from `day` on.
        One whose dates overlap Outlook takes too, and Exchange never gets it."""
        import appscript
        k = appscript.k
        rhythm, first = begins(r, day)
        apart = closest(r, rhythm, first)
        if apart and length > dt.timedelta(days=apart):
            raise OutlookError(f"Each occurrence has to be over when the next one starts, {apart} day{'s' if apart > 1 else ''} later, and this one lasts longer; "
                               "nothing was made. An event of several days in a row is a single event, without `recurrence`.")
        every, interval, which = rhythm["every"], rhythm["interval"], rhythm.get("which")
        out = {k.start_date: dt.datetime.combine(first, dt.time()),
               k.end_date: {k.end_type: k.end_numbered_type, k.data_: r.count} if r.count else
                           {k.end_type: k.end_date_type, k.data_: dt.datetime.combine(r.until, dt.time())} if r.until else {k.end_type: k.no_end_type}}
        yearly = every == "year" and interval == 1
        if every == "year" and not yearly:  # which Outlook takes in months only
            interval *= 12
            if interval > MOST_MONTHS:
                raise OutlookError(f"Exchange takes no series with more than {MOST_MONTHS // 12} years from one time to the next; nothing was made.")
        out[k.occurrence_interval] = interval
        if every in ("day", "week"):
            out[k.recurrence_type] = {"day": k.daily, "week": k.weekly}[every]
        elif which:
            out.update({k.recurrence_type: k.relative_yearly if yearly else k.relative_monthly, k.ordinal: WHICH.index(which) + 1})
        else:
            out.update({k.recurrence_type: k.absolute_yearly if yearly else k.absolute_monthly, k.day_of_month: rhythm["day_of_month"]})
        if yearly:
            out[k.month_number] = rhythm["month"]
        if rhythm.get("days"):
            out[k.days_of_week] = {getattr(k, name): name[:3] in rhythm["days"] for name in
                                   ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")}
        return out, first

    @staticmethod
    def _repeat(ev, series: dict) -> None:
        try:
            ev.recurrence.set(series)
        except Exception as exc:  # noqa: BLE001
            if no_answer(exc):
                raise
            raise OutlookError(f"Outlook did not take that pattern ({reason(exc)}); nothing was made.") from exc

    def _own(self, id: str, ev=None):
        ev = ev if ev is not None else self._event(id)
        if ev.attendees.get():
            if self._invited(ev):
                raise OutlookError("You did not organize this meeting: answer it with outlook_respond_to_meeting.")
            raise OutlookError(self.WINDOWS_ONLY.format(what="Changing a meeting with attendees"))
        return ev

    def _invited(self, ev) -> bool:
        """A meeting someone else organized, with you among its attendees."""
        org = ev.organizer.get()
        return bool(ev.attendees.get() and isinstance(org, str) and org
                    and ev.account.get().email_address.get().casefold() not in org.casefold())

    @staticmethod
    def _with_end(ev, p, date: SimpleNamespace | None = None):
        """The change with the start and end it leads to; `date` is the one
        occurrence to change, where `ev` is its series or itself. Outlook for Mac moves the
        start alone, takes an end before the start and keeps the hours of an event
        made all-day; on Windows an event keeps its length, and is made whole days.
        A series' first date is refused as on Windows: a new one would drop the
        occurrences before it."""
        if p.start is None and p.end is None and p.all_day is None:
            return p
        first, last = date.times if date else _times_of(ev)
        if p.all_day is None and ev.all_day_flag.get() and any(t and t.time() != dt.time() for t in (p.start, p.end)):
            raise OutlookError(DAYS_ONLY)
        # What it keeps when the times are left alone: its days, or for a timed one Outlook's own times.
        length, was = last - first, (first, last)
        if p.all_day is False and not (date and date.event is None):
            was = ev.start_time.get(), ev.end_time.get()
        if p.all_day:  # every day it touches
            length = dt.timedelta(days=max(1, (last.date() - first.date()).days + (last.time() != dt.time())))
            first = dt.datetime.combine(first, dt.time())
        start = first if p.start is None else p.start
        end = start + length if p.end is None else p.end
        if p.end is not None and end <= start:
            raise OutlookError(f"`end` must be after the start, which is {iso(start)}; nothing was changed.")
        series = not date and ev.is_recurring.get()
        if series:
            if start.date() != first.date():
                raise OutlookError("For a whole series only the time of day can change, so `start` keeps the date the series "
                                   f"starts on, {first:%Y-%m-%d}; nothing was changed. To move one occurrence, give its own id, from outlook_list_events.")
            if end - start > max(dt.timedelta(days=1), length):
                raise OutlookError(f"`end` must be within a day of `start`. The series starts {iso(start)[:16]}; "
                                   "nothing was changed.")
        # A series' changed occurrences go back when Outlook is given a time, also the one it has.
        if (start, end) == was and not p.reset_changed_occurrences:
            return p.model_copy(update={"start": None, "end": None})
        if series and not p.reset_changed_occurrences:
            try:
                moved = changed(ev.icalendar_data.get())
            except Exception:  # noqa: BLE001 - Outlook gives no text of some, or one that can't be read
                raise OutlookError(UNCHECKED_ONES) from None
            if moved:
                raise OutlookError(CHANGED_ONES.format(moved))
        return p.model_copy(update={"start": start, "end": end})

    # -- one occurrence of a series ----------------------------------------
    def _to_change(self, id: str) -> tuple[Any, SimpleNamespace | None]:
        """(event, None), or for one occurrence of a series (the series, the
        occurrence: when it was `planned` to begin, None if that can't be told,
        its `times` now, when it begins `at` by the series' text, its own `event`
        if it was changed before, and the start `wanted` for it)."""
        import appscript
        if "@" in id:
            series, times = self._to_read(id)
            if self._invited(series):
                raise OutlookError("This is one occurrence of a meeting you were invited to. On the Mac only the whole series can be changed, "
                                   f"answered or removed here, with its id: {id.partition('@')[0]!r}; nothing was changed. For this one, use Outlook.")
            return series, SimpleNamespace(planned=times[0], times=times, at=times[0], event=None, wanted=None)
        ev = self._event(id)
        series = ev.master.get() if ev.is_occurrence.get() is True else appscript.k.missing_value
        if series == appscript.k.missing_value or self._invited(ev):
            return ev, None
        date = SimpleNamespace(planned=None, times=_times_of(ev), at=None, event=ev, wanted=None)
        for date.at in dict.fromkeys((date.times[0], ev.start_time.get())):  # one of whole days can be in another zone than its series
            with contextlib.suppress(Unclear):
                date.planned = self._worked_out(series, planned_at, date.at)
            if date.planned:
                break
        return series, date

    @staticmethod
    def _worked_out(series, what, at):
        """`around` or `planned_at`, for the occurrence of a series that begins at `at` now."""
        zone = series.timezone.get() if series.all_day_flag.get() is True else None
        text = series.icalendar_data.get()
        if not isinstance(text, str):
            raise Unclear("Outlook does not give its pattern")
        try:
            return what(text, at, lambda start, end: whole_days(start, end, zone is not None, zone))
        except (ValueError, OverflowError, OSError) as exc:
            raise Unclear(f"it has a time that can't be worked out ({exc})") from None

    def _in_order(self, series, date, start, end) -> None:
        """Refuse a place that Exchange does not give an occurrence. Outlook for
        Mac would show it there, and nobody else ever would. The days are those
        of the series' own time zone (tried 2026-12-29)."""
        zone = zone_of(series.timezone.get())
        day = lambda t: t.astimezone(zone).date()  # noqa: E731
        try:
            if not date.planned:
                raise Unclear("it does not have this one")
            before, after = self._worked_out(series, around, date.at)
        except Unclear as why:
            raise OutlookError(f"The other times of this series could not be worked out ({why}), and Exchange doesn't take every new time "
                               "for one of them; nothing was changed. Move it in Outlook.") from None
        if (before and (day(start) <= day(before[0]) or start < before[1])) or (after and (day(start) >= day(after[0]) or end > after[0])):
            raise OutlookError("Exchange keeps the occurrences of a series in order and on different days, so this one has to stay "
                               + " and ".join([*([f"after the one of {iso(before[0])[:16]}"] if before else []),
                                               *([f"before the one of {iso(after[0])[:16]}"] if after else [])])
                               + "; nothing was changed. To have it at that time all the same, delete this occurrence and make a single event there.")

    def _occurrence(self, series, date):
        """One occurrence as an event of its own, which Outlook makes when it is
        asked for it; None if the series has none then."""
        try:
            ev = series.get_occurrence_of(at=date.planned)
        except Exception as exc:  # noqa: BLE001
            if getattr(exc, "errornumber", None) != NO_SUCH_DATE:
                raise
            return None
        found = _times_of(ev)[0]
        if found not in (date.planned, date.times[0], date.wanted):
            raise OutlookError(f"Outlook gave another occurrence for this one ({iso(found)[:16]}), which was left alone. Do it in Outlook.")
        return ev

    @staticmethod
    def _days_here(series, *days) -> None:
        """Refuse one occurrence of whole days when its series is kept in a time
        zone where they begin at another time: Outlook then takes the wrong
        day, and deletes that one (tried 2026-12-29)."""
        import appscript
        zone = series.timezone.get()
        if any(d is not None and midnight_there(d, zone) != d for d in days):
            raise OutlookError(f"This series is kept in another time zone ({zone.get(appscript.k.name)}), and for whole days there Outlook gives scripts "
                               "the wrong occurrence; nothing was changed. Change this one in Outlook.")

    def _syncs(self, ev) -> bool:
        """Whether an event is in an Exchange calendar."""
        acct = ev.account.get()
        return any(kind == "exchange" and a == acct for kind, a in self._accounts())

    NOT_SETTLED = ("Outlook's server may still have been busy with this event, so {what}. "
                   "See with outlook_list_events how it is in a minute.")

    def _settled(self, ev, quiet: float = 2) -> bool:
        """Wait until the server is done with an event that was made or changed
        in the last minute, and say whether it surely is. It answers for about a
        second after it has the event, and each answer undoes what was changed
        meanwhile. One that is deleted before the server has it comes back.
        Neither gives an error. What is changed after that stays, so an event is
        waited for once (all tried 2026-12-30). One the server didn't get in
        time is only looked at again, and the others are given less time."""
        import appscript
        began = time.monotonic()
        self._fresh = {i: v for i, v in self._fresh.items() if began - v[0] < 60}
        try:
            if not self._syncs(ev):
                return True
            number = ev.id.get()
            made_here, done = number in self._fresh, self._fresh.get(number, (0, None))[1]
            if done:
                return True
            to_get_there = 0 if done is False else 3 if any(d is False for _, d in self._fresh.values()) else 10
            was = None
            while True:
                now = there, at = ev.exchange_id.get(), ev.modification_date.get()
                # Only at first, and not for one made here: with an answer comes the date of the server's clock.
                if was is None and not made_here and isinstance(at, dt.datetime) and dt.datetime.now() - at > dt.timedelta(minutes=1):
                    return True
                if now != was:
                    was, since = now, time.monotonic()
                has_it = there not in (None, "", appscript.k.missing_value)
                if has_it and time.monotonic() - since >= quiet:
                    if quiet:
                        self._fresh[number] = time.monotonic(), True
                    return True
                if time.monotonic() - began >= (10 if has_it else to_get_there):
                    break
                time.sleep(0.1)
            self._fresh[number] = time.monotonic(), False  # offline, say
        except Exception as exc:  # noqa: BLE001 - what it doesn't tell is no reason not to go on
            if no_answer(exc):
                raise
        return False

    @staticmethod
    def _sent_up(ev, seconds: float = 4) -> None:
        """Wait until Exchange has an event, or for as long as that takes when
        Outlook is connected. A change made before that can be lost."""
        import appscript
        until = time.monotonic() + seconds
        while ev.exchange_id.get() in (None, "", appscript.k.missing_value) and time.monotonic() < until:
            time.sleep(0.2)

    def _set_date(self, ev, p, date) -> None:
        """The change to one occurrence: its times in one go, for the server to
        get no half of them, and the rest one by one. Outlook ignores all of
        them together, without an error (tried 2026-12-29)."""
        import appscript
        k = appscript.k
        whole = ev.all_day_flag.get() is True
        times = {} if p.all_day in (None, whole) else {k.all_day_flag: p.all_day}
        if p.start is not None:
            if (whole if p.all_day is None else p.all_day) and midnight_there(p.start, ev.timezone.get()) != p.start:
                self._into_this_zone(ev, p)
            times.update({k.start_time: p.start, k.end_time: p.end})
        if times:
            ev.properties.set(times)
            date.set = True
        self._set_fields(ev, p.model_copy(update=dict.fromkeys(("start", "end", "all_day", "categories", "private"))), {})

    def _stays(self, ev, p, seconds: float = 1.5) -> bool:
        """Whether a change to an occurrence is there, and still there a moment
        later: what Outlook gets from the server meanwhile can undo it."""
        import appscript

        def said(text):
            return text.split() if isinstance(text, str) else []

        def now():
            return {"times": _times_of(ev), "all_day": ev.all_day_flag.get() is True, "subject": said(ev.subject.get()), "location": said(ev.location.get()),
                    "body": said(ev.plain_text_content.get()), "show_as": ev.free_busy_status.get(),
                    "reminder": ev.reminder_time.get() if ev.has_reminder.get() is True else None}
        want = {"times": (p.start, p.end) if p.start is not None else None, "all_day": p.all_day, "show_as": self._shown_as(p.show_as),
                **{name: said(getattr(p, name)) if getattr(p, name) is not None else None for name in ("subject", "location", "body")}}
        is_, until = now(), time.monotonic() + seconds
        if any(is_[name] != value for name, value in want.items() if value is not None) or (
                p.reminder_minutes is not None and is_["reminder"] != (p.reminder_minutes if p.reminder_minutes >= 0 else None)):
            return False
        while time.monotonic() < until:
            time.sleep(0.15)
            if now() != is_:
                return False
        return appscript.k.missing_value not in is_["times"]

    TRIES = 4

    def _change_date(self, p, series, date) -> dict[str, Any]:
        """Change one occurrence of a series."""
        id, ev = str(series.id.get()), date.event
        if p.recurrence:
            raise OutlookError("How it repeats belongs to the whole series, not to one occurrence; nothing was changed. " f"Use the series' id: {id!r}.")
        has = ev if ev is not None else series
        for one in {id: series, p.id: has}.values():  # an occurrence can have attendees that its series doesn't
            self._own(p.id, one)
        whole = [name for name, other in (
            ("categories", p.categories is not None
             and {c.casefold() for c in p.categories} != {c.name.get().casefold() for c in has.category.get()}),
            ("private", p.private is not None and p.private is not (has.is_private.get() is True)),
            ("attachments", p.add_attachments or p.remove_attachments)) if other]
        if whole:
            raise OutlookError(f"On the Mac {' and '.join(whole)} can't be set on one occurrence, only on the whole series: Outlook doesn't keep "
                               f"{'it' if whole == ['private'] else 'them'} there. Nothing was changed. The series' id: {id!r}.")
        self._precheck(p.model_copy(update={"categories": None}))
        p = self._with_end(has, p, date)
        whole = has.all_day_flag.get() is True if p.all_day is None else p.all_day
        self._days_here(series, *([date.planned] if series.all_day_flag.get() is True else []), *([p.start] if whole else []))
        syncs = self._syncs(series)
        if p.start is not None:
            if syncs:
                self._in_order(series, date, p.start, p.end)
            date.wanted = p.start  # where it can be at a second try
        if syncs:
            self._sent_up(series)
        date.set = False
        for n in range(self.TRIES):
            if ev is None:
                ev = date.planned and self._occurrence(series, date)
                if not ev and n:
                    break
                if not ev:
                    raise OutlookError("Outlook gives scripts no such occurrence of the series, so nothing was changed. Change it in Outlook.")
            try:
                if syncs:
                    self._sent_up(ev)
                self._set_date(ev, p, date)
                if self._stays(ev, p):
                    return {**self.get_event(str(ev.id.get()), "none", 0), "note": "Only this occurrence changed. It has an id of its own now."}
            except Exception as exc:  # noqa: BLE001
                if getattr(exc, "errornumber", None) != NO_SUCH_OBJECT:
                    if not date.set or no_answer(exc):
                        raise
                    why = str(exc) if isinstance(exc, OutlookError) else unexpected(exc)
                    raise OutlookError(f"{why.rstrip('.')}. This occurrence has its new times all the same, but perhaps not the rest: "
                                       "see with outlook_list_events how it is now.") from exc
                ev = None  # it got another id from the server
        raise OutlookError("Outlook did not keep the change to this occurrence, as can happen while it gets other changes from the server. "
                           "See with outlook_list_events how it is now, and try again.")

    def _delete_date(self, series, date) -> dict[str, Any]:
        """Delete one occurrence of a series. Outlook tells the server of it only
        with a change to the series, unless the occurrence is so new that the
        server doesn't know it: it would be gone here alone, and for everyone
        else be where it was (tried 2026-12-29). So the series gets its own
        subject again, which leaves its other occurrences as they are."""
        ev, subject = date.event, title_of((date.event or series).subject.get())
        out = {"deleted": True, "subject": subject, "occurrence": iso(date.times[0]),
               "note": "Only this occurrence; the rest of the series stays. It can't be brought back from here."}
        if not date.planned:
            if not self._syncs(series):  # no one else has it
                ev.delete()
                return out
            raise OutlookError("The text of its series does not have this occurrence, so it could not be made sure that the server hears of the deletion; "
                               "nothing was deleted. Delete it in Outlook.")
        if series.all_day_flag.get() is True:
            self._days_here(series, date.planned)
        if self._syncs(series):
            self._sent_up(series)
        for n in range(self.TRIES + 1):
            if ev is None:
                ev = self._occurrence(series, date)
                if not ev and n:
                    return out
                if not ev:
                    raise OutlookError("Outlook gives scripts no such occurrence of the series, so nothing was deleted. Delete it in Outlook.")
            if n == self.TRIES:
                break
            try:
                ev.delete()
            except Exception as exc:  # noqa: BLE001
                if getattr(exc, "errornumber", None) != NO_SUCH_OBJECT:
                    raise
            ev = None
            time.sleep(0.3)
            try:
                series.subject.set(title_of(series.subject.get()))  # it doesn't take back the value it gives for none
            except Exception as exc:  # noqa: BLE001
                if no_answer(exc):
                    raise
                raise OutlookError(f"{unexpected(exc).rstrip('.')}. This occurrence is deleted on this Mac, but the server may not have heard of it: "
                                   "any change to its series tells it, also the same subject again.") from exc
            time.sleep(1)
        raise OutlookError("Outlook did not keep the deletion of this occurrence, as can happen while it gets other changes from the server. "
                           "See with outlook_list_events whether it is there, and try again.")

    def update_event(self, p) -> dict[str, Any]:
        from ..tools import INVITED_NOTE, not_organizer
        ev, date = self._to_change(p.id)
        if date is None and self._invited(ev):
            not_organizer(p)
            cats = self._precheck(p)
            settled = self._settled(ev)
            self._set_fields(ev, p, cats)
            out = self.get_event(str(ev.id.get()), "none", 0)
            out["note"] = INVITED_NOTE if settled else f"{INVITED_NOTE} {self.NOT_SETTLED.format(what='this change may not stay')}"
            return out
        if p.add_attendees or p.remove_attendees:
            raise OutlookError(self.WINDOWS_ONLY.format(what="Changing attendees"))
        if date:
            return self._change_date(p, ev, date)
        if p.recurrence:
            raise OutlookError("How an event repeats can't be changed on the Mac yet; change it in Outlook. Nothing was changed.")
        self._own(p.id, ev)
        # Everything that can be refused, before the wait and the first change.
        cats, asked = self._precheck(p), p
        p, detach = self._with_end(ev, asked), self._attachment_picks(ev, asked.remove_attachments)
        settled = self._settled(ev)
        if ev.id.get() in self._fresh:  # its times and files are now the ones that stay
            p, detach = self._with_end(ev, asked), self._attachment_picks(ev, asked.remove_attachments)
        self._add_files(ev, p.add_attachments)  # what can still fail, undone if it does
        # From here on nothing is refused: only an unexpected Outlook error can stop it.
        for _, a in reversed(detach):  # from the end: Outlook's references are by position
            a.delete()
        self._set_fields(ev, p, cats)
        out = self.get_event(str(ev.id.get()), "none", 0)
        if detach:
            out["removed_attachments"] = [n for n, _ in detach]
        if not settled:
            out["note"] = self.NOT_SETTLED.format(what="this change may not stay")
        return out

    def send_meeting(self, id: str) -> dict[str, Any]:
        raise OutlookError(self.WINDOWS_ONLY.format(what="Sending invitations"))

    def cancel_meeting(self, id: str, message: str) -> dict[str, Any]:
        raise OutlookError(self.WINDOWS_ONLY.format(what="Cancelling a meeting"))

    # Outlook for Mac shows its scripts no event once it is deleted: it is in
    # no calendar, and Deleted Items lists only messages (tried 2026-12-21).
    DELETED_EVENTS = ("Outlook for Mac doesn't show deleted events to scripts: in Outlook, open "
                      "Deleted Items to restore one or delete it for good.")

    def list_deleted_events(self, subject, since, until, limit) -> dict[str, Any]:
        raise OutlookError(self.DELETED_EVENTS)

    def restore_event(self, id: str, calendar: str | None) -> dict[str, Any]:
        raise OutlookError(self.DELETED_EVENTS)

    def delete_event(self, id: str, send_response: bool | None = None,
                     permanent: bool = False) -> dict[str, Any]:
        if permanent:
            raise OutlookError(self.DELETED_EVENTS)
        ev, date = self._to_change(id)
        if date is None and self._invited(ev):  # removing it is declining it
            from . import invited_removal

            def gone():
                try:
                    ev.subject.get()
                    return False
                except Exception:  # noqa: BLE001 - no longer there
                    return True
            return invited_removal(self, id, send_response, gone)
        for one in [ev] + ([date.event] if date and date.event is not None else []):  # an occurrence can have attendees that its series doesn't
            org = one.organizer.get()
            if isinstance(org, str) and org and one.attendees.get():
                raise OutlookError("This is a meeting you organized: cancel it from Windows or in "
                                   "Outlook so the attendees are told.")
        if date:
            return self._delete_date(ev, date)
        subject = title_of(ev.subject.get())
        settled = self._settled(ev, 0)
        ev.delete()
        return {"deleted": True, "subject": subject, "where": "Deleted Items",
                **({} if settled else {"note": self.NOT_SETTLED.format(what="it may come back")})}

    def respond_to_meeting(self, id: str, response: str, comment: str, send: bool) -> dict[str, Any]:
        ev = self._event(id)
        subject, start = title_of(ev.subject.get()), iso(_times_of(ev)[0])
        command = {"accept": ev.accept_meeting, "tentative": ev.accept_tentatively_meeting,
                   "decline": ev.decline_meeting}[response]
        kwargs = {"sending_response": send}
        if comment and send:
            kwargs["comment"] = comment
        command(**kwargs)
        return {"response": response, "subject": subject, "start": start, "organizer_told": send}

    def get_free_busy(self, people, start, end, interval) -> dict[str, Any]:
        from . import busy_blocks, common_free
        accounts = [a for kind, a in self._accounts() if kind == "exchange"]
        if not accounts:
            raise OutlookError("Free/busy needs an Exchange or Microsoft 365 account in Outlook.")

        def account_for(address: str):
            # Ask through the account in the person's own organization.
            domain = address.rpartition("@")[2].casefold()
            for a in accounts:
                if a.email_address.get().rpartition("@")[2].casefold() == domain:
                    return a
            return self._account(None)
        codes_by = {"free": "0", "tentative": "1", "busy": "2", "oof": "3", "out of office": "3", "working elsewhere": "4"}
        out, codes = [], []
        for who in people:
            name, address = who, None
            for a in accounts:  # a name is looked up in each organization's directory
                name, address = self._resolve(a, who)
                if address is not None:
                    break
            if address is None:
                out.append({"who": who, "error": "not found in the address book"})
                continue
            # One person per query: several at once come back "no info".
            try:
                raw = account_for(address).query_freebusy(for_attendees=address, range_start_time=start.replace(tzinfo=None),
                                                          range_end_time=end.replace(tzinfo=None), interval=interval)
            except Exception as exc:  # noqa: BLE001 - of this person; the others may have an answer
                if no_answer(exc):
                    raise
                out.append({"who": name or address, "error": f"no free/busy information ({unexpected(exc)})"})
                continue
            statuses = raw[4::3] if isinstance(raw, list) else []
            if not statuses or all(s == "no info" for s in statuses):
                out.append({"who": name or address, "error": "no free/busy information"})
                continue
            s = "".join(codes_by.get(x, "?") for x in statuses)
            codes.append(s)
            out.append({"who": name or address, "busy": busy_blocks(s, start, interval)})
        return {"start": start.isoformat(timespec="minutes"), "end": end.isoformat(timespec="minutes"),
                "interval_minutes": interval, "people": out,
                "all_free": common_free(codes, start, interval) if codes else []}

    def list_rooms(self, seats=None) -> dict[str, Any]:
        raise OutlookError("Listing rooms isn't available on the Mac. A room's address still "
                           "works in outlook_get_free_busy.")

    # -- people -----------------------------------------------------------
    @staticmethod
    def _kind(record) -> str:
        import appscript
        k = appscript.k
        t = record.get(k.type)
        if t in (k.public_group_address, k.private_group_address):
            return "group"
        if t == k.contact_address:
            return "contact"
        return "person"

    def _others(self, acct) -> list:
        """The accounts besides this one."""
        own = str(acct.email_address.get()).casefold()
        return [a for _, a in self._accounts() if str(a.email_address.get()).casefold() != own]

    def find_people(self, query: str, limit: int, account: str | None = None,
                    match: str = "auto") -> dict[str, Any]:
        acct = self._account(account)
        out = self._people_of(acct, query, limit, match)
        if account is None and not out["people"]:
            # A colleague, asked for while the personal mailbox is the default account.
            for other in self._others(acct):
                found = self._people_of(other, query, limit, match)
                if found["people"]:
                    return {**found, "other_account": name_in_path(other.name.get())}
        return out

    def _people_of(self, acct, query: str, limit: int, match: str) -> dict[str, Any]:
        import appscript
        from . import BY_LOOKUP, Matches, clean, finder, how_well, whole_address
        k = appscript.k
        found, seen = Matches(query, limit, any_match=match == "anywhere"), set()
        try:  # the organization's directory (EWS ResolveNames)
            records = self.app().resolve_names(acct, for_name=query) or []
        except Exception:  # noqa: BLE001 - not an Exchange account
            records = []
        for r in records:
            if not isinstance(r, dict) or found.full:
                continue
            key = (r.get(k.address) or "").casefold()
            if key in seen:
                continue
            seen.add(key)
            person = clean({"name": r.get(k.name), "email": r.get(k.address), "kind": self._kind(r),
                            "source": "address book"})
            fit = how_well(query, person)
            if len(records) == 1 and fit > 2:
                if whole_address(query.strip()):
                    person["matched"] = "by another address"
                elif fit == 4 and len(query.split()) == 1:
                    person["matched"] = BY_LOOKUP
            found.add(person)
        # The account's own contacts.
        book = self._book(None, acct)
        hit = finder(query)
        if book is not None:
            ref = book.contacts
            ids = ref.id.get()
            if ids:
                names, companies, mails = ref.display_name.get(), ref.company.get(), ref.email_addresses.get()
                for i, cid in enumerate(ids):
                    if found.full:
                        break
                    addrs = [m.get(k.address) for m in (mails[i] or []) if isinstance(m, dict)]
                    if not hit(names[i], companies[i], *addrs):
                        continue
                    if addrs and addrs[0].casefold() in seen:
                        continue
                    found.add(clean({"name": names[i], "email": addrs[0] if addrs else None, "kind": "contact",
                                        "company": companies[i] if isinstance(companies[i], str) else None,
                                        "contact_id": str(cid), "source": "contacts"}))
        searched = ["address book: Exchange's name lookup, which matches names, aliases and "
                    "addresses from the start of a word",
                    "contacts: any part of the name, company or address",
                    "recent recipients: not readable in Outlook for Mac"]
        people = found.people()
        return {"query": query, "account": acct.name.get(), "count": len(people), "people": people,
                "searched": searched, **({"more": True} if found.more else {})}

    def get_person(self, who: str, account: str | None = None) -> dict[str, Any]:
        import appscript
        k = appscript.k
        asked, records = self._account(account), []
        for acct in itertools.chain([asked], self._others(asked) if account is None else ()):
            try:
                records = self.app().resolve_names(acct, for_name=who) or []
            except Exception:  # noqa: BLE001 - not an Exchange account
                records = []
            records = [r for r in records if isinstance(r, dict)]
            if records:
                break
        if len(records) != 1:
            raise OutlookError(f"{who!r} matches no one, or more than one entry: "
                               "outlook_find_people lists the matches; give an address.")
        r = records[0]
        out = {"name": r.get(k.name), "email": r.get(k.address), "kind": self._kind(r)}
        if out["kind"] == "group":
            members = self.app().expand(r, exchange_account=acct) or []
            out["members"] = [{"name": m.get(k.name), "email": m.get(k.address), "kind": self._kind(m)}
                              for m in members if isinstance(m, dict)]
        else:
            out["note"] = ("On the Mac the directory gives only the name and address; "
                           "job title, manager and the rest need Windows.")
        return out

    # -- contacts ---------------------------------------------------------
    def _book(self, path: str | None, acct=None):
        """An account's contacts folder ("address book"); None when it has none."""
        if path:
            return self._in_account(path, "Contacts", self.app().address_books, "contacts folder", "default_address_book")[1]
        if acct is None:
            acct = self._account(None)
        own = self._default_of(acct, "default_address_book")
        if own is not None:
            return own
        for b in self.app().address_books.get():
            try:
                if b.account.get() == acct and same_name(b.name.get(), "Contacts"):
                    return b
            except Exception:  # noqa: BLE001
                continue
        return None

    def _contact(self, id: str):
        try:
            c = self.app().contacts.ID(int(id))
            c.display_name.get()
            return c
        except Exception:  # noqa: BLE001
            raise OutlookError(f"No contact with id {id}. Ids come from outlook_list_contacts.") from None

    def list_contacts(self, folder, query, limit, offset) -> dict[str, Any]:
        import appscript
        from . import clean, finder
        k = appscript.k
        book = self._book(folder) if folder else self._book(None)
        if book is None:
            raise OutlookError("The default account has no contacts folder; name one with `folder`.")
        ref = book.contacts
        ids = ref.id.get()
        rows = []
        if ids:
            cols = [ref.display_name.get(), ref.company.get(), ref.email_addresses.get(),
                    ref.business_phone_number.get(), ref.mobile_number.get()]
            hit = finder(query) if query else None
            for i, cid in enumerate(ids):
                name, company, mails, bphone, mobile = (c[i] for c in cols)
                addrs = [m.get(k.address) for m in (mails or []) if isinstance(m, dict)]
                if hit and not hit(name, company, *addrs):
                    continue
                rows.append(clean({"id": str(cid), "name": name if isinstance(name, str) else None,
                                   "company": company if isinstance(company, str) else None,
                                   "email": addrs[0] if addrs else None,
                                   "business_phone": bphone if isinstance(bphone, str) else None,
                                   "mobile_phone": mobile if isinstance(mobile, str) else None}))
        rows.sort(key=lambda r: (r.get("name") or "").casefold())
        return {"folder": self._at(book.account.get(), book), "total": len(rows),
                "offset": offset, "contacts": rows[offset:offset + limit]}

    def get_contact(self, id: str) -> dict[str, Any]:
        import appscript
        from . import clean
        k = appscript.k
        c = self._contact(id)
        p = c.properties.get()

        def text(key):
            v = p.get(key)
            return v if isinstance(v, str) and v else None
        addrs = [m.get(k.address) for m in (p.get(k.email_addresses) or []) if isinstance(m, dict)]
        street = ", ".join(x for x in (text(k.business_street_address), text(k.business_city),
                                       text(k.business_state), text(k.business_zip),
                                       text(k.business_country)) if x)
        cats = p.get(k.category) or []
        return clean({
            "id": id, "kind": "contact", "name": text(k.display_name), "first_name": text(k.first_name),
            "last_name": text(k.last_name), "company": text(k.company), "job_title": text(k.job_title),
            "department": text(k.department), "emails": addrs,
            "business_phone": text(k.business_phone_number), "mobile_phone": text(k.mobile_number),
            "home_phone": text(k.home_phone_number), "business_address": street or None,
            "notes": (text(k.plain_text_note) or "").rstrip() or None,
            "categories": [x.name.get() for x in cats] if isinstance(cats, list) else [],
        })

    def _categories(self, names: list[str]):
        """Outlook's categories of these names, whatever their case, once each."""
        cats = {c.name.get().casefold(): c for c in self.app().categories.get()}
        missing = [n for n in names if n.casefold() not in cats]
        if missing:
            raise OutlookError("No such categories: " + ", ".join(repr(c) for c in missing) + ". outlook_create_category adds one.")
        return [cats[n] for n in dict.fromkeys(n.casefold() for n in names)]

    def _contact_props(self, p) -> dict:
        import appscript
        k = appscript.k
        props = {}
        simple = {"first_name": k.first_name, "last_name": k.last_name, "company": k.company,
                  "job_title": k.job_title, "department": k.department,
                  "business_phone": k.business_phone_number, "mobile_phone": k.mobile_number,
                  "home_phone": k.home_phone_number, "business_address": k.business_street_address,
                  "notes": k.plain_text_note}
        for field, key in simple.items():
            value = getattr(p, field)
            if value is not None:
                props[key] = value
        if p.emails is not None:
            props[k.email_addresses] = [{k.address: a, k.type: k.work} for a in p.emails]
        return props

    def create_contact(self, p) -> dict[str, Any]:
        import appscript
        k = appscript.k
        book = self._book(p.folder) if p.folder else self._book(None)
        if book is None:
            raise OutlookError("The default account has no contacts folder; name one with `folder`.")
        cats = self._categories(p.categories) if p.categories else None
        props = self._contact_props(p)
        emails = props.pop(k.email_addresses, None)
        c = self.app().make(new=k.contact, at=book, with_properties=props)
        if emails:
            c.email_addresses.set(emails)
        if cats:
            c.category.set(cats)
        return self.get_contact(str(c.id.get()))

    def update_contact(self, p) -> dict[str, Any]:
        c = self._contact(p.id)
        cats = self._categories(p.categories) if p.categories else None
        for key, value in self._contact_props(p).items():
            getattr(c, key.name).set(value)
        if p.business_address is not None:  # it is the whole address, and went into the street
            for rest in (c.business_city, c.business_state, c.business_zip, c.business_country):
                rest.set("")
        if p.categories is not None:
            c.category.set(cats or [])
        return self.get_contact(p.id)

    def delete_contact(self, id: str) -> dict[str, Any]:
        c = self._contact(id)
        name = c.display_name.get()
        c.delete()
        return {"deleted": True, "name": name, "where": "Deleted Items"}

    # -- tasks ------------------------------------------------------------
    def _task_folder(self, path: str | None):
        return self._in_account(path, "Tasks", self.app().task_folders, "tasks folder", "default_task_folder")

    def _task(self, id: str):
        try:
            t = self.app().tasks.ID(int(id))
            t.name.get()
            return t
        except Exception:  # noqa: BLE001
            raise OutlookError(f"No task with id {id}. Ids come from outlook_list_tasks.") from None

    @staticmethod
    def _day(v) -> str | None:
        return v.date().isoformat() if hasattr(v, "date") else None

    def list_tasks(self, folder, include_completed, limit) -> dict[str, Any]:
        import appscript
        from . import clean
        k = appscript.k
        acct, tf = self._task_folder(folder)
        ref = tf.tasks
        ids = ref.id.get()
        tasks = []
        if ids:
            cols = [ref.name.get(), ref.due_date.get(), ref.start_date.get(), ref.todo_flag.get(), ref.priority.get()]
            for i, tid in enumerate(ids):
                name, due, start, flag, prio = (c[i] for c in cols)
                done = flag in (k.completed, _flag_done())
                if done and not include_completed:
                    continue
                tasks.append(clean({"id": str(tid), "subject": name, "due": self._day(due), "start": self._day(start),
                                    "completed": done, "priority": _priority(prio)}))
        tasks.sort(key=lambda t: (t.get("due") is None, t.get("due") or "", t.get("subject") or ""))
        return {"folder": self._at(acct, tf), "count": min(len(tasks), limit),
                "more": len(tasks) > limit, "tasks": tasks[:limit]}

    def get_task(self, id: str) -> dict[str, Any]:
        import appscript
        from . import clean
        k = appscript.k
        t = self._task(id)
        p = t.properties.get()
        done = p.get(k.todo_flag) in (k.completed, _flag_done())
        cats = p.get(k.category) or []
        body = p.get(k.plain_text_content)
        return clean({
            "id": id, "subject": p.get(k.name) or "", "due": self._day(p.get(k.due_date)),
            "start": self._day(p.get(k.start_date)), "completed": done,
            "priority": _priority(p.get(k.priority)),
            "completed_on": self._day(p.get(k.completed_date)) if done else None,
            "reminder": iso(p.get(k.reminder_date_time)) if hasattr(p.get(k.reminder_date_time), "year") else None,
            "body": body.rstrip() if isinstance(body, str) else None,
            "categories": [x.name.get() for x in cats] if isinstance(cats, list) else [],
        })

    def _task_props(self, p) -> dict:
        import appscript
        import datetime as dt
        k = appscript.k
        props = {}
        if p.subject is not None:
            props[k.name] = p.subject
        if p.start is not None:
            props[k.start_date] = dt.datetime.combine(p.start, dt.time())
        if p.due is not None:
            props[k.due_date] = dt.datetime.combine(p.due, dt.time())
        if p.reminder is not None:
            props[k.reminder_date_time] = p.reminder.replace(tzinfo=None)
        if p.priority is not None:
            props[k.priority] = {"low": k.priority_low, "normal": k.priority_normal, "high": k.priority_high}[p.priority]
        if p.body is not None:
            props[k.plain_text_content] = p.body
        return props

    def create_task(self, p) -> dict[str, Any]:
        import appscript
        k = appscript.k
        acct, tf = self._task_folder(p.folder)
        cats = self._categories(p.categories) if p.categories else None
        props = self._task_props(p)
        props[k.todo_flag] = k.not_completed
        t = self.app().make(new=k.task, at=tf, with_properties=props)
        if cats:
            t.category.set(cats)
        return self.get_task(str(t.id.get()))

    def update_task(self, p) -> dict[str, Any]:
        import appscript
        k = appscript.k
        if p.percent_complete is not None:
            raise OutlookError("Percent complete isn't kept on the Mac; use `completed`.")
        t = self._task(p.id)
        cats = self._categories(p.categories) if p.categories else None
        for key, value in self._task_props(p).items():
            getattr(t, key.name).set(value)
        if p.categories is not None:
            t.category.set(cats or [])
        if p.completed is not None:
            t.todo_flag.set(_flag_done() if p.completed else k.not_completed)
        return self.get_task(p.id)

    def delete_task(self, id: str) -> dict[str, Any]:
        t = self._task(id)
        name = t.name.get() or ""
        t.delete()
        return {"deleted": True, "subject": name, "where": "Deleted Items"}

    # -- organizing mail --------------------------------------------------
    def mark_read(self, ids, read) -> dict[str, Any]:
        from . import each

        def work(i):
            self._message(i).is_read.set(read)
            return {"read": read}
        return each(ids, work)

    def flag_messages(self, ids, flag, due) -> dict[str, Any]:
        import appscript
        from . import each
        k = appscript.k

        def work(i):
            m = self._message(i)
            if flag == "clear":
                m.todo_flag.set(k.not_flagged)
            elif flag == "complete":
                m.todo_flag.set(_flag_done())
            else:
                m.todo_flag.set(k.not_completed)
                if due:
                    m.due_date.set(dt.datetime.combine(due, dt.time()))
            out = {"flag": flag}
            if due:
                out["due"] = due.isoformat()
            return out
        return each(ids, work)

    def set_categories(self, ids, add, remove, replace) -> dict[str, Any]:
        from . import each, merge_categories
        cats = {c.name.get(): c for c in self.app().categories.get()}
        by_fold = {n.casefold(): c for n, c in cats.items()}
        missing = [n for n in list(add) + list(replace or []) if n.casefold() not in by_fold]
        if missing:
            raise OutlookError("No such categories: " + ", ".join(repr(n) for n in missing)
                               + ". outlook_create_category adds one.")

        # Outlook's own spelling, once each, as on Windows.
        add = list(dict.fromkeys(by_fold[n.casefold()].name.get() for n in add))
        if replace is not None:
            replace = list(dict.fromkeys(by_fold[n.casefold()].name.get() for n in replace))

        def work(i):
            m = self._message(i)
            current = [c.name.get() for c in (m.category.get() or [])]
            new = merge_categories(current, add, remove, replace)
            if new != current:
                m.category.set([by_fold[n.casefold()] for n in new])
            return {"categories": [by_fold[n.casefold()].name.get() for n in new]}
        return each(ids, work)

    @staticmethod
    def _account_id(folder):
        """The id of a folder's account; None on On My Computer."""
        import appscript
        acct = folder.account.get()
        return None if acct == appscript.k.missing_value else acct.id.get()

    def _mail_folder(self, path: str):
        acct, f = self._folder(path)
        if f is None:
            raise OutlookError("Name a mail folder inside the account.")
        return acct, f

    def move_messages(self, ids, folder) -> dict[str, Any]:
        from . import each, told_once
        acct, dest = self._mail_folder(folder)
        path = self._paths()
        there = dest.id.get()
        home = self._account_id(dest)
        # The ids in the folder, which take long to read in a big one. A move
        # within the account keeps the message's id (but out of "Temporary
        # Items"), so there they are read once; else right before each move, as
        # mail may come in.
        before: set[int] | None = None

        def is_there(i) -> bool:
            try:
                return self.app().messages.ID(int(i)).folder.get().id.get() == there
            except Exception as exc:  # noqa: BLE001
                if getattr(exc, "errornumber", None) == -1728:  # no message has that id now
                    return False
                raise

        def work(i):
            nonlocal before
            m = self._message(i)
            if is_there(i):
                return {"new_id": i, "note": "already there"}
            at = m.folder.get()
            if before is None or self._account_id(at) != home:
                before = set(dest.messages.id.get())
            came = {"from_folder": path(at)}
            m.move(to=dest)
            if is_there(i):  # as it is within an account
                before.add(int(i))
                return {"new_id": i, **came}
            # Moving returns nothing: the new id is the one that was not in the
            # folder before.
            new, before = set(dest.messages.id.get()) - before, None
            if len(new) != 1:
                return {"new_id": None, **came, "note": "moved, but its new id could not be told apart"}
            return {"new_id": str(new.pop()), **came}
        out = each(ids, work)
        out["folder"] = self._folder_path(dest)
        return told_once(out, "from_folder")

    def _paths(self):
        """The path of a folder, asked for once: it takes a question for each
        folder above it."""
        known: dict[Any, str] = {}

        def path(folder) -> str:
            id = folder.id.get()
            if id not in known:
                known[id] = self._folder_path(folder)
            return known[id]
        return path

    def _delete(self, m, id: str, path) -> dict[str, Any]:
        """Delete a message that is not in Deleted Items yet, and say where it
        came from and is now. It keeps its id there."""
        out = {"from_folder": path(m.folder.get()), "where": "Deleted Items", "new_id": None}
        m.delete()
        try:
            out |= {"where": path(self.app().messages.ID(int(id)).folder.get()), "new_id": id}
        except Exception:  # noqa: BLE001 - it is deleted all the same
            pass
        return out

    def _special_folders(self, acct) -> dict[str, Any]:
        out = {}
        for name in ("inbox", "sent_items", "drafts", "deleted_items", "junk_mail", "outbox"):
            try:
                f = getattr(acct, name).get()
                out[name] = f
            except Exception:  # noqa: BLE001 - not every account has every one
                continue
        return out

    def _in_deleted(self, folder) -> bool:
        """Whether a folder is Deleted Items or lies in it. An error when Outlook
        doesn't say, since what is deleted from there is gone."""
        import appscript
        none = appscript.k.missing_value
        acct = folder.account.get()
        if acct == none:  # on this computer
            bin_ = self.app().mail_folders.ID(LOCAL_DELETED_ITEMS)
            if bin_.container.get() != self.app().on_my_computer.get():
                raise OutlookError("Outlook doesn't say which folder is Deleted Items on this computer")
            bin_id = LOCAL_DELETED_ITEMS
        else:
            bin_ = acct.deleted_items.get()
            if bin_ == none:
                raise OutlookError("the account names no Deleted Items folder")
            bin_id = bin_.id.get()
        node = folder
        while node != none:  # above the topmost folder there is nothing
            if node.id.get() == bin_id:
                return True
            try:
                node = node.container.get()
            except Exception as exc:  # noqa: BLE001
                if getattr(exc, "errornumber", None) != NO_SUCH_OBJECT:
                    raise
                return False  # the folder is there, and nothing above it
        return False

    def _not_deleted(self, folder, what: str = "Already in Deleted Items: deleting it again") -> None:
        """Refuse to delete for good what is in Deleted Items. Contacts and
        tasks need no such check here: once deleted, scripts can't reach them."""
        try:
            gone = self._in_deleted(folder)
        except Exception as exc:  # noqa: BLE001
            if no_answer(exc):
                raise
            raise OutlookError("Outlook can't say whether that is in Deleted Items, where deleting is permanent, so it was not "
                               f"deleted: {exc if isinstance(exc, OutlookError) else unexpected(exc)}") from None
        if gone:
            raise OutlookError(f"{what} is permanent, which is left to you in Outlook.")

    def delete_messages(self, ids) -> dict[str, Any]:
        from . import NOT_FOUND_AGAIN, each, told_once
        path = self._paths()

        def work(i):
            m = self._message(i)
            self._not_deleted(m.folder.get())
            return self._delete(m, i, path)
        out = each(ids, work)
        if any(r["new_id"] is None for r in out["results"]):
            out["note"] = NOT_FOUND_AGAIN
        return told_once(out, "from_folder", "where")

    def _category_colors(self, names) -> dict[str, str]:
        """Each name's color as RGB, as outlook_list_categories gives it."""
        cats = self.app().categories
        have = {}
        for name, color in zip(cats.name.get(), cats.color.get()):
            if isinstance(color, (list, tuple)) and len(color) == 3:  # 16-bit RGB
                have[name.casefold()] = "#" + "".join(f"{c >> 8:02x}" for c in color)
        return {n: have.get(n.casefold(), "none") for n in names}

    def list_categories(self) -> dict[str, Any]:
        out = []
        cats = self.app().categories
        for name, color in zip(cats.name.get(), cats.color.get()):
            entry = {"name": name}
            if isinstance(color, (list, tuple)) and len(color) == 3:  # 16-bit RGB
                entry["color"] = "#" + "".join(f"{c >> 8:02x}" for c in color)
            out.append(entry)
        return {"categories": out, "note": "On the Mac categories are shared by every account; "
                                           "colors are given as RGB."}

    def create_category(self, name, color) -> dict[str, Any]:
        import appscript
        k = appscript.k
        if name.casefold() in {n.casefold() for n in self.app().categories.name.get()}:
            raise OutlookError(f"There is already a category {name!r}.")
        props = {k.name: name}
        rgb = MAC_COLORS.get(color)
        if rgb:
            props[k.color] = [c * 257 for c in rgb]
        self.app().make(new=k.category, with_properties=props)
        return {"created": name, "color": color}

    def _category(self, name: str):
        for c in self.app().categories.get():
            n = c.name.get()
            if n.casefold() == name.casefold():
                return c, n
        raise OutlookError(f"No category named {name!r} (outlook_list_categories lists them).")

    def update_category(self, name, new_name, color) -> dict[str, Any]:
        c, real = self._category(name)
        if new_name and new_name.casefold() != real.casefold() and \
                new_name.casefold() in {n.casefold() for n in self.app().categories.name.get()}:
            raise OutlookError(f"There is already a category {new_name!r}.")
        if new_name:
            c.name.set(new_name)
        if color:
            rgb = MAC_COLORS.get(color)
            if rgb:
                c.color.set([v * 257 for v in rgb])
        return {"name": c.name.get(), "color": color or "unchanged",
                "note": "Messages that have it carry the new name and color."}

    def delete_category(self, name) -> dict[str, Any]:
        c, real = self._category(name)
        c.delete()
        return {"deleted": real, "note": "Taken off every message that had it (on the Mac "
                "categories are shared by every account)."}

    def _check_not_special(self, acct, f, what: str) -> None:
        fid = f.id.get()
        for name, sf in self._special_folders(acct).items():
            if sf.id.get() == fid:
                raise OutlookError(f"{self._folder_path(f)!r} is one of Outlook's own folders; "
                                   f"it can't be {what}.")

    def create_folder(self, parent, name) -> dict[str, Any]:
        import appscript
        k = appscript.k
        acct, rest = self._top_of(split_path(parent))
        if acct is not None and not rest:  # the account's top level
            pool, at = acct.mail_folders.get(), acct
        else:
            acct, p = self._mail_folder(parent)
            pool, at = p.mail_folders.get(), p
        if any(f.name.get().strip().casefold() == name.casefold() for f in pool):
            raise OutlookError(f"{parent!r} already has a folder {name!r}.")
        if at is acct:
            self._not_a_default(acct, name)
        f = self.app().make(new=k.mail_folder, at=at.place if isinstance(at, ThisMac) else at, with_properties={k.name: name})
        return {"created": self._folder_path(f)}

    def rename_folder(self, folder, name) -> dict[str, Any]:
        acct, f = self._mail_folder(folder)
        self._check_not_special(acct, f, "renamed")
        old = self._folder_path(f)
        if old.count("/") == 1 and default_name(name) != default_name(str(f.name.get())):
            self._not_a_default(acct, name)
        f.name.set(name)
        return {"renamed": old, "now": self._folder_path(f)}

    def _deletable(self, folder):
        acct, f = self._mail_folder(folder)
        self._check_not_special(acct, f, "deleted")
        self._not_deleted(f, "That folder is already in Deleted Items: deleting it again")
        return acct, f

    def folder_contents(self, folder) -> dict[str, Any]:
        """How much a folder that may be deleted holds, its subfolders included."""
        import appscript
        _, f = self._deletable(folder)
        items, inside, left = 0, 0, [f]
        while left:
            x = left.pop()
            try:
                items += x.count(each=appscript.k.message)
                more = list(x.mail_folders.get() or [])
            except Exception as exc:  # noqa: BLE001
                raise OutlookError(f"Outlook can't say how much is in {self._folder_path(x)!r}, so nothing was deleted: {reason(exc)}") from None
            left += more
            inside += len(more)
        return {"folder": self._folder_path(f), "items": items, "subfolders": inside}

    def delete_folder(self, folder) -> dict[str, Any]:
        import appscript
        acct, f = self._deletable(folder)
        path, count = self._folder_path(f), f.count(each=appscript.k.message)
        # A plain `delete` of a folder is permanent on the Mac (no undo);
        # moving it into Deleted Items keeps it recoverable, as on Windows.
        f.move(to=acct.deleted_items.get())
        return {"deleted": path, "items": count, "where": "Deleted Items"}

    # -- mailbox settings -------------------------------------------------
    def _exchange(self, account: str | None):
        acct = self._account(account)
        kind = next((k for k, a in self._accounts() if a == acct), None)
        if kind != "exchange":
            raise OutlookError(f"{acct.name.get()!r} is not an Exchange or Microsoft 365 account; "
                               "automatic replies are an Exchange setting.")
        return acct

    @staticmethod
    def _auto_reply_out(acct, data) -> dict[str, Any]:
        import appscript
        k = appscript.k
        external = "none"
        if data.get(k.send_to_external):
            external = "known" if data.get(k.send_only_to_known) else "all"
        scheduled = bool(data.get(k.scheduled))
        return {
            "account": acct.name.get(), "enabled": bool(data.get(k.enabled)),
            "scheduled": scheduled,
            "start": iso(data.get(k.start_on)) if scheduled else None,
            "end": iso(data.get(k.end_on)) if scheduled else None,
            "message": (data.get(k.autoreply_message) or "").rstrip(),
            "external": external,
            "external_message": (data.get(k.external_message) or "").rstrip(),
        }

    def get_auto_reply(self, account) -> dict[str, Any]:
        acct = self._exchange(account)
        return self._auto_reply_out(acct, self.app().query_autoreply_data(acct))

    def set_auto_reply(self, p) -> dict[str, Any]:
        import appscript
        k = appscript.k
        acct = self._exchange(p.account)
        # Outlook takes only the whole record back, edited; dict()
        # makes a copy, so the record read is never changed in place.
        data = dict(self.app().query_autoreply_data(acct))
        data[k.enabled] = p.enabled
        if p.message is not None:
            data[k.autoreply_message] = p.message
        if p.external_message is not None:
            data[k.external_message] = p.external_message
        if p.external is not None:
            data[k.send_to_external] = p.external != "none"
            data[k.send_only_to_known] = p.external == "known"
        if p.start is not None:
            data[k.scheduled] = True
            data[k.start_on] = p.start.replace(tzinfo=None)
            data[k.end_on] = p.end.replace(tzinfo=None)
        elif p.enabled:
            data[k.scheduled] = False  # on, with no dates: until turned off
        self.app().set_autoreply_data(acct, new_data=data)
        return self._auto_reply_out(acct, self.app().query_autoreply_data(acct))

    NO_RULES = ("Rules can't be read or changed from legacy Outlook on the Mac (its scripting "
                "has no rules). Use Outlook's Rules settings, or Windows.")

    def list_rules(self, store) -> dict[str, Any]:
        raise OutlookError(self.NO_RULES)

    def create_rule(self, p) -> dict[str, Any]:
        raise OutlookError(self.NO_RULES)

    def enable_rule(self, store, name, enabled) -> dict[str, Any]:
        raise OutlookError(self.NO_RULES)

    def update_rule(self, p) -> dict[str, Any]:
        raise OutlookError(self.NO_RULES)

    def delete_rule(self, store, name) -> dict[str, Any]:
        raise OutlookError(self.NO_RULES)

    def _signature_html(self, name: str) -> str:
        if name.casefold() == "default":
            raise OutlookError("signature \"default\" isn't possible on the Mac: legacy Outlook's "
                               "scripting does not say which signature is an account's default. "
                               "Give its name (outlook_list_signatures); nothing was changed.")
        return ('<p class=MsoNormal style="margin:0">&nbsp;</p>'
                + as_signature(body_of(self._signature(name).content.get() or "")))

    def _signatures_html(self) -> list[str]:
        """Every signature Outlook has, for finding one in a draft."""
        return [body_of(s) for s in self.app().signatures.content.get() if isinstance(s, str)]

    def _signature(self, name: str):
        for s in self.app().signatures.get():
            if s.name.get().casefold() == name.casefold():
                return s
        raise OutlookError(f"No signature {name!r}. Signatures: "
                           + ", ".join(repr(n) for n in self.app().signatures.name.get()))

    def list_signatures(self) -> dict[str, Any]:
        return {"signatures": list(self.app().signatures.name.get()),
                "note": "On the Mac signatures are shared by every account."}

    def get_signature(self, name) -> dict[str, Any]:
        s = self._signature(name)
        text = s.plain_text_content.get()
        return {"name": s.name.get(), "text": text.rstrip() if isinstance(text, str) else "",
                "html": s.content.get()}

    def create_signature(self, name, text) -> dict[str, Any]:
        import appscript
        from . import text_to_html
        k = appscript.k
        if name.casefold() in {n.casefold() for n in self.app().signatures.name.get()}:
            raise OutlookError(f"There is already a signature {name!r}; it was left alone.")
        self.app().make(new=k.signature, with_properties={k.name: name, k.content: text_to_html(text, inline=True)})
        return {"created": name}
