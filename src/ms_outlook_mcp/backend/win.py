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
