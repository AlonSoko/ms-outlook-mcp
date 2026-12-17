"""Classic Outlook on Windows, through COM.

Attaches to the Outlook the user has open and never starts one: an Outlook
started by a program runs hidden and can sit on a sign-in or profile prompt
that no one sees (Phase 0, docs/PROBES.md).
"""

from __future__ import annotations

import datetime as dt
from typing import Any

from ..errors import OutlookError
from . import split_path

OL_FOLDER_INBOX = 6
ITEM_TYPES = {0: "mail", 1: "calendar", 2: "contacts", 3: "tasks", 4: "journal", 5: "notes", 6: "mail"}
STORE_KINDS = {0: "mailbox", 1: "shared mailbox", 2: "public folders", 3: "local file", 4: "additional mailbox"}
CONNECTION_MODES = {700: "cached", 800: "online", 600: "no Exchange", 500: "offline"}
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
ATTACH_KINDS = {1: "file", 4: "link", 5: "outlook item", 6: "ole object", 7: "cloud file"}
PR_ATTR_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x10F4000B"
HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
NOT_RUNNING = ("Classic Outlook is not running. Open \"Outlook (classic)\" and try again. "
               "This server never starts Outlook itself: a hidden Outlook can wait on a "
               "sign-in no one sees.")


def iso(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, dt.datetime):
        if value.year >= 4500:  # Outlook's "none" date
            return None
        return value.replace(tzinfo=None).isoformat(timespec="seconds")
    return str(value)


def path_of(folder) -> str:
    """Our path for a folder: its FolderPath with "/" ("\\\\Store\\Inbox" -> "Store/Inbox")."""
    return folder.FolderPath.lstrip("\\").replace("\\", "/")


def store_name(store) -> str:
    """The name the folder pane shows (the root folder's), which FolderPath uses."""
    return store.GetRootFolder().Name.strip()


class WinBackend:
    platform = "windows"

    def __init__(self) -> None:
        self._app = None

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
        except pywintypes.com_error:
            raise OutlookError(NOT_RUNNING) from None
        return self._app

    def session(self):
        return self.app().Session

    # -- stores and folders -----------------------------------------------
    def _stores(self):
        return list(self.session().Stores)

    def _store(self, name: str | None):
        if name is None:
            return self.session().DefaultStore
        for s in self._stores():
            if name.casefold() in (s.DisplayName.strip().casefold(), s.GetRootFolder().Name.strip().casefold()):
                return s
        raise OutlookError(f"No store named {name!r}. Stores: "
                           + ", ".join(repr(store_name(s)) for s in self._stores()))

    def _folder(self, path: str):
        parts = split_path(path)
        names = {}
        for s in self._stores():
            names[s.DisplayName.strip().casefold()] = s
            names[s.GetRootFolder().Name.strip().casefold()] = s
        store = names.get(parts[0].casefold())
        if store is not None:
            parts = parts[1:]
        else:
            store = self.session().DefaultStore
        folder = store.GetRootFolder()
        if not parts:
            return folder
        # "Inbox" in a store is its default inbox, whatever its local name.
        if parts[0].casefold() == "inbox":
            try:
                folder = store.GetDefaultFolder(OL_FOLDER_INBOX)
                parts = parts[1:]
            except Exception:  # noqa: BLE001 - a store without an inbox
                pass
        for name in parts:
            match = None
            for f in folder.Folders:
                if f.Name.casefold() == name.casefold():
                    match = f
                    break
            if match is None:
                have = ", ".join(repr(f.Name) for f in folder.Folders) or "none"
                raise OutlookError(f"No folder {name!r} in {path_of(folder)!r}. Its folders: {have}.")
            folder = match
        return folder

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
        for s in self._stores():
            out["stores"].append({
                "name": store_name(s),
                "kind": STORE_KINDS.get(s.ExchangeStoreType, str(s.ExchangeStoreType)),
                "default": s.StoreID == default,
                "cached": bool(s.IsCachedExchange),
            })
        return out

    def list_folders(self, store: str | None, with_counts: bool, depth: int) -> list[dict[str, Any]]:
        stores = [self._store(store)] if store else self._stores()
        out: list[dict[str, Any]] = []

        def walk(folder, path: str, level: int) -> None:
            for f in folder.Folders:
                if self._hidden(f):
                    continue
                p = f"{path}/{f.Name}"
                entry: dict[str, Any] = {"path": p, "type": ITEM_TYPES.get(f.DefaultItemType, "other")}
                if with_counts:
                    entry["items"] = f.Items.Count
                    entry["unread"] = f.UnReadItemCount
                out.append(entry)
                if level + 1 < depth:
                    walk(f, p, level + 1)

        for s in stores:
            walk(s.GetRootFolder(), store_name(s), 0)
        return out

    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool) -> dict[str, Any]:
        f = self._folder(folder)
        table = f.GetTable("[UnRead] = True" if unread_only else "")
        cols = table.Columns
        for name in ("SenderName", "ReceivedTime", "UnRead", "Categories", "Importance"):
            cols.Add(name)
        cols.Add(HAS_ATTACHMENT)
        table.Sort("[ReceivedTime]", True)
        total = table.GetRowCount()
        rows: list[dict[str, Any]] = []
        skipped = 0
        while not table.EndOfTable and len(rows) < limit:
            row = table.GetNextRow()
            if skipped < offset:
                skipped += 1
                continue
            rows.append({
                "id": row("EntryID"),
                "subject": row("Subject"),
                "from": row("SenderName"),
                "received": iso(row("ReceivedTime")),
                "unread": bool(row("UnRead")),
                "categories": [c.strip() for c in (row("Categories") or "").split(",") if c.strip()],
                "importance": ("low", "normal", "high")[row("Importance") or 1],
                "has_attachments": bool(row(HAS_ATTACHMENT)),
                "kind": row("MessageClass"),
            })
        return {"folder": path_of(f), "total": total, "offset": offset, "messages": rows}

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
            address = self._smtp(recipient.AddressEntry, recipient.Address)
        return {"name": recipient.Name, "email": address}

    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        from . import cut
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
        recipients: dict[str, list] = {"to": [], "cc": [], "bcc": []}
        try:
            for r in m.Recipients:
                key = {1: "to", 2: "cc", 3: "bcc"}.get(r.Type, "to")
                recipients[key].append(self._person(r))
        except Exception:  # noqa: BLE001
            pass
        attachments = []
        try:
            for i in range(1, m.Attachments.Count + 1):
                a = m.Attachments.Item(i)
                inline = False
                try:
                    inline = bool(a.PropertyAccessor.GetProperty(PR_ATTACH_CONTENT_ID))
                except Exception:  # noqa: BLE001
                    pass
                attachments.append({"index": i, "name": a.FileName or a.DisplayName, "size": a.Size,  # as Outlook reports it: a little more than the file
                                    "kind": ATTACH_KINDS.get(a.Type, str(a.Type)), "inline": inline})
        except Exception:  # noqa: BLE001
            pass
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
            "importance": ("low", "normal", "high")[getattr(m, "Importance", 1) or 1],
            "categories": [c.strip() for c in (m.Categories or "").split(",") if c.strip()],
            "conversation": getattr(m, "ConversationTopic", None),
            "attachments": attachments,
        }
        if cls.startswith("IPM.Schedule.Meeting"):
            try:
                appt = m.GetAssociatedAppointment(False)
                if appt is not None:
                    out["meeting"] = {"start": iso(appt.Start), "end": iso(appt.End),
                                      "location": appt.Location, "organizer": appt.Organizer,
                                      "recurring": bool(appt.IsRecurring)}
            except Exception:  # noqa: BLE001 - a response has no appointment of its own
                pass
        if body != "none":
            text = m.HTMLBody if body == "html" else m.Body
            out.update(cut(text, max_chars))
        return out

    # -- search -----------------------------------------------------------
    def _mail_folders(self, root, include_root: bool):
        if include_root:
            yield root
        for f in root.Folders:
            if f.DefaultItemType != 0 or self._hidden(f):
                continue
            yield from self._mail_folders(f, True)

    def search_messages(self, criteria, folder: str, scope: str, limit: int) -> dict[str, Any]:
        from ..search import dasl
        start = self._folder(folder)
        if scope == "folder":
            folders = [start]
        elif scope == "subfolders":
            folders = list(self._mail_folders(start, True))
        else:
            folders = list(self._mail_folders(start.Store.GetRootFolder(), False))
        flt = "@SQL=" + dasl(criteria)
        found: list[dict[str, Any]] = []
        searched = 0
        for f in folders:
            try:
                table = f.GetTable(flt)
            except Exception as exc:  # noqa: BLE001
                raise OutlookError(f"Outlook refused the search in {path_of(f)!r}: {exc}") from None
            searched += 1
            for name in ("SenderName", "ReceivedTime", "UnRead", "Categories"):
                table.Columns.Add(name)
            table.Sort("[ReceivedTime]", True)
            n = 0
            while not table.EndOfTable and n < limit:
                row = table.GetNextRow()
                n += 1
                found.append({
                    "id": row("EntryID"), "folder": path_of(f), "subject": row("Subject"),
                    "from": row("SenderName"), "received": iso(row("ReceivedTime")),
                    "unread": bool(row("UnRead")),
                    "categories": [c.strip() for c in (row("Categories") or "").split(",") if c.strip()],
                })
        found.sort(key=lambda r: r["received"] or "", reverse=True)
        return {"folders_searched": searched, "count": min(len(found), limit),
                "more": len(found) > limit, "messages": found[:limit]}

    # -- attachments ------------------------------------------------------
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool) -> dict[str, Any]:
        from . import target_path
        m = self._item(id)
        count = m.Attachments.Count
        if index > count:
            raise OutlookError(f"The message has {count} attachment(s); there is no number {index}.")
        a = m.Attachments.Item(index)
        if a.Type in (5, 6):  # an embedded Outlook item or an OLE object
            name = (a.DisplayName or "item") + (".msg" if a.Type == 5 else ".bin")
        else:
            name = a.FileName
        path = target_path(directory, name, overwrite)
        a.SaveAsFile(path)
        import os
        return {"path": path, "size": os.path.getsize(path)}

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

    def _finish(self, m, attachments: list[str]) -> dict[str, Any]:
        for path in attachments:
            m.Attachments.Add(path)
        unresolved = []
        for r in m.Recipients:
            if not r.Resolved and not r.Resolve():
                unresolved.append(r.Name)
        m.Save()
        out = {"id": m.EntryID, "folder": path_of(m.Parent), "subject": m.Subject,
               "to": [r.Name for r in m.Recipients if r.Type == 1],
               "cc": [r.Name for r in m.Recipients if r.Type == 2],
               "bcc": [r.Name for r in m.Recipients if r.Type == 3],
               "attachments": m.Attachments.Count, "sent": False}
        if unresolved:
            out["unresolved"] = unresolved
        return out

    def create_draft(self, p) -> dict[str, Any]:
        from . import text_to_html
        m = self.app().CreateItem(0)
        if p.account:
            acct = self._account(p.account)
            try:
                m.SendUsingAccount = acct
            except Exception:  # noqa: BLE001 - pywin32 can need the raw property put
                m._oleobj_.Invoke(*(64209, 0, 8, 0, acct))  # SendUsingAccount
        m.Subject = p.subject
        m.HTMLBody = p.body if p.body_format == "html" else text_to_html(p.body)
        m.Importance = {"low": 0, "normal": 1, "high": 2}[p.importance]
        self._add_recipients(m, p.to, 1)
        self._add_recipients(m, p.cc, 2)
        self._add_recipients(m, p.bcc, 3)
        return self._finish(m, p.attachments)

    def respond(self, p, how: str, to: list[str]) -> dict[str, Any]:
        from . import insert_html_on_top, text_to_html
        m = self._item(p.id)
        if not str(m.MessageClass).startswith("IPM.Note") and not str(m.MessageClass).startswith("IPM.Schedule"):
            raise OutlookError(f"Only messages can be replied to or forwarded, not {m.MessageClass}.")
        r = {"reply": m.Reply, "reply_all": m.ReplyAll, "forward": m.Forward}[how]()
        if to:
            self._add_recipients(r, to, 1)
        cc = getattr(p, "cc", None)
        if cc:
            self._add_recipients(r, cc, 2)
        if p.body:
            fragment = p.body if p.body_format == "html" else text_to_html(p.body)
            r.HTMLBody = insert_html_on_top(r.HTMLBody, fragment)
        return self._finish(r, p.attachments)

    def _draft(self, id: str):
        m = self._item(id)
        if bool(getattr(m, "Sent", True)) or not str(m.MessageClass).startswith("IPM.Note"):
            raise OutlookError("That item is not an unsent draft, so it was left alone.")
        return m

    def send_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        people = list(m.Recipients)
        if not people:
            raise OutlookError("The draft has no recipients; nothing was sent.")
        bad = [r.Name for r in people if not r.Resolved and not r.Resolve()]
        if bad:
            raise OutlookError("Outlook cannot resolve " + ", ".join(repr(b) for b in bad)
                               + "; nothing was sent. Fix the addresses in the draft first.")
        out = {"sent": True, "subject": m.Subject, "to": [r.Name for r in people if r.Type == 1],
               "cc": [r.Name for r in people if r.Type == 2], "bcc": [r.Name for r in people if r.Type == 3]}
        m.Send()
        out["note"] = "Handed to Outlook; it leaves the Outbox at the next send/receive."
        return out

    def discard_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        subject = m.Subject
        m.Delete()
        return {"discarded": True, "subject": subject, "where": "Deleted Items"}
