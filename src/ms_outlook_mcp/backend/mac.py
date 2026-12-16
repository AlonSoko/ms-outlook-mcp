"""Legacy Outlook for Mac, through Apple Events.

New Outlook for Mac cannot be scripted: its accounts are invisible to Apple
Events (Phase 0). The server checks for it and says how to switch back.

Lists are read in bulk (one Apple Event per property for a whole folder):
576 subjects took 24 ms that way and 4.8 s one message at a time.
"""

from __future__ import annotations

import datetime as dt
import subprocess
from typing import Any

from ..errors import OutlookError
from . import split_path

APP_NAME = "Microsoft Outlook"
ACCOUNT_KINDS = ("exchange_accounts", "imap_accounts", "pop_accounts")
NOT_RUNNING = ("Outlook is not running. Open Outlook and try again; this server never "
               "starts it itself.")
NEW_OUTLOOK = ("Outlook is in New Outlook mode, which cannot be scripted. Switch to legacy "
               "Outlook: in Outlook choose Outlook > Legacy Outlook (or turn off \"New "
               "Outlook\" in the Help menu), then try again.")


def iso(value: Any) -> str | None:
    if isinstance(value, dt.datetime):
        return value.replace(tzinfo=None).isoformat(timespec="seconds")
    return None


def is_running() -> bool:
    return subprocess.run(["pgrep", "-xq", APP_NAME], check=False).returncode == 0


def is_new_outlook() -> bool:
    r = subprocess.run(["defaults", "read", "com.microsoft.Outlook", "IsRunningNewOutlook"],
                       capture_output=True, text=True, check=False)
    return r.stdout.strip() == "1"


class MacBackend:
    platform = "macos"

    def __init__(self) -> None:
        self._app = None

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
            return accounts[0][1]
        for _, a in accounts:
            if name.casefold() in (a.name.get().casefold(), a.email_address.get().casefold()):
                return a
        raise OutlookError(f"No account named {name!r}. Accounts: "
                           + ", ".join(repr(a.name.get()) for _, a in accounts))

    def _folder(self, path: str):
        parts = split_path(path)
        accounts = self._accounts()
        acct = None
        for _, a in accounts:
            if parts[0].casefold() in (a.name.get().casefold(), a.email_address.get().casefold()):
                acct, parts = a, parts[1:]
                break
        if acct is None:
            acct = self._account(None)
        if not parts:
            raise OutlookError("Name a folder inside the account, such as \"<account>/Inbox\".")
        folders = acct.mail_folders.get()
        if parts[0].casefold() == "inbox":
            folder, parts = acct.inbox.get(), parts[1:]
        else:
            folder = None
        for name in parts:
            pool = folders if folder is None else folder.mail_folders.get()
            match = next((f for f in pool if f.name.get().casefold() == name.casefold()), None)
            if match is None:
                have = ", ".join(repr(f.name.get()) for f in pool) or "none"
                raise OutlookError(f"No folder {name!r} there. Folders: {have}.")
            folder = match
        return acct, folder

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
            "accounts": accounts,
            # On the Mac each account is its own store.
            "stores": [{"name": a["name"], "kind": a["kind"] + " account"} for a in accounts],
        }

    def list_folders(self, store: str | None, with_counts: bool, depth: int) -> list[dict[str, Any]]:
        import appscript
        accts = [self._account(store)] if store else [a for _, a in self._accounts()]
        out: list[dict[str, Any]] = []

        def walk(folders, path: str, level: int) -> None:
            names = [f.name.get() for f in folders]
            for f, name in zip(folders, names):
                p = f"{path}/{name}"
                entry: dict[str, Any] = {"path": p, "type": "mail"}
                if with_counts:
                    entry["items"] = f.count(each=appscript.k.message)
                    entry["unread"] = f.unread_count.get()
                out.append(entry)
                if level + 1 < depth:
                    walk(f.mail_folders.get(), p, level + 1)

        for a in accts:
            walk(a.mail_folders.get(), a.name.get(), 0)
            # Calendars belong to the account but are not mail folders.
            for c in self.app().calendars.get():
                try:
                    name = c.name.get()
                    if c.account.get() == a and isinstance(name, str) and name:
                        out.append({"path": f"{a.name.get()}/{name}", "type": "calendar"})
                except Exception:  # noqa: BLE001 - local calendars have no account
                    continue
        return out

    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool) -> dict[str, Any]:
        import appscript
        k = appscript.k
        acct, f = self._folder(folder)
        msgs = f.messages
        ids = msgs.id.get()
        if not ids:
            return {"folder": f"{acct.name.get()}/{f.name.get()}", "total": 0, "offset": offset, "messages": []}
        subjects = msgs.subject.get()
        senders = msgs.sender.get()
        received = msgs.time_received.get()
        read = msgs.is_read.get()
        cats = msgs.category.get()
        rows = []
        for i in range(len(ids)):
            if unread_only and read[i]:
                continue
            s = senders[i] if isinstance(senders[i], dict) else {}
            rows.append({
                "id": str(ids[i]),
                "subject": subjects[i] if subjects[i] != k.missing_value else "",
                "from": s.get(k.name) or s.get(k.address) or "",
                "received": iso(received[i]),
                "unread": not read[i],
                "categories": [c.name.get() for c in (cats[i] or [])],
            })
        rows.sort(key=lambda r: r["received"] or "", reverse=True)
        return {"folder": f"{acct.name.get()}/{f.name.get()}", "total": len(rows),
                "offset": offset, "messages": rows[offset:offset + limit]}
