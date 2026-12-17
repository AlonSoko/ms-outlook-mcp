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
            try:
                default = self.app().default_account.get()
                default.name.get()
                return default
            except Exception:  # noqa: BLE001 - no default set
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
            account = f.account.get().name.get()
        except Exception:  # noqa: BLE001
            account = "On My Computer"
        if names and names[-1] == account:
            names.pop()
        return "/".join([account] + list(reversed(names)))

    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]:
        import appscript
        from . import cut
        k = appscript.k
        m = self._message(id)
        p = m.properties.get()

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
            "attachments": atts,
        }
        if p.get(k.is_partially_downloaded):
            out["partially_downloaded"] = True
        if p.get(k.is_meeting):
            try:
                ev = m.meeting.get()
                out["meeting"] = {"start": iso(ev.start_time.get()), "end": iso(ev.end_time.get()),
                                  "location": ev.location.get(), "recurring": bool(ev.is_recurring.get())}
            except Exception:  # noqa: BLE001 - responses and cancellations
                pass
        if body != "none":
            text = p.get(k.content) if body == "html" else p.get(k.plain_text_content)
            out.update(cut(text if isinstance(text, str) else "", max_chars))
        return out

    # -- search -----------------------------------------------------------
    def _all_folders(self, folders):
        for f in folders:
            yield f
            yield from self._all_folders(f.mail_folders.get())

    def search_messages(self, criteria, folder: str, scope: str, limit: int) -> dict[str, Any]:
        import appscript
        its, k = appscript.its, appscript.k
        parts = split_path(folder)
        if scope == "store" and len(parts) == 1 and parts[0].casefold() != "inbox":
            acct, start = self._account(parts[0]), None
        else:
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
        if c.text:
            cond = both(cond, its.subject.contains(c.text).OR(its.plain_text_content.contains(c.text)))
        if c.subject:
            cond = both(cond, its.subject.contains(c.subject))
        if c.since:
            cond = both(cond, its.time_received >= c.since.replace(tzinfo=None))
        if c.until:
            cond = both(cond, its.time_received < c.until.replace(tzinfo=None))
        if c.unread_only:
            cond = both(cond, its.is_read == False)  # noqa: E712 - an Apple Event test
        found = []
        for f in folders:
            ref = f.messages if cond is None else f.messages[cond]
            ids = ref.id.get()
            if not ids:
                continue
            subjects, senders, received, read = (ref.subject.get(), ref.sender.get(),
                                                 ref.time_received.get(), ref.is_read.get())
            cats = ref.category.get() if c.category else [None] * len(ids)
            atts = ref.attachments.get() if c.has_attachments else [None] * len(ids)
            path = self._folder_path(f)
            for i, mid in enumerate(ids):
                who = self._address(senders[i])
                if c.sender and not any(c.sender.casefold() in (v or "").casefold() for v in who.values()):
                    continue
                if c.category and c.category not in [x.name.get() for x in (cats[i] or [])]:
                    continue
                if c.has_attachments and not atts[i]:
                    continue
                found.append({"id": str(mid), "folder": path,
                              "subject": subjects[i] if subjects[i] != k.missing_value else "",
                              "from": who["name"] or who["email"], "received": iso(received[i]),
                              "unread": not read[i]})
        found.sort(key=lambda r: r["received"] or "", reverse=True)
        return {"folders_searched": len(folders), "count": min(len(found), limit),
                "more": len(found) > limit, "messages": found[:limit]}

    # -- attachments ------------------------------------------------------
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool) -> dict[str, Any]:
        import os
        import mactypes
        from . import target_path
        m = self._message(id)
        atts = m.attachments.get()
        if index > len(atts):
            raise OutlookError(f"The message has {len(atts)} attachment(s); there is no number {index}.")
        a = atts[index - 1]
        path = target_path(directory, a.name.get(), overwrite)
        if overwrite and os.path.exists(path):
            os.remove(path)
        a.save(in_=mactypes.File(path))
        if not os.path.exists(path):
            raise OutlookError(f"Outlook did not write {path}. If Outlook asked for access to the "
                               "folder, allow it and try again.")
        return {"path": path, "size": os.path.getsize(path)}

    # -- writing mail -----------------------------------------------------
    def _resolve(self, acct, text: str) -> tuple[str | None, str | None]:
        """(name, address) for a recipient; address None if Outlook cannot find one."""
        import appscript
        from . import parse_recipient
        name, address = parse_recipient(text)
        if "@" in address:
            return name, address
        try:  # a name: ask the directory (EWS ResolveNames)
            found = self.app().resolve_names(acct, for_name=address)
        except Exception:  # noqa: BLE001 - not an Exchange account, or no directory
            found = []
        if len(found) == 1:
            k = appscript.k
            return found[0].get(k.name) or address, found[0].get(k.address)
        return address, None

    def _add_recipients(self, msg, acct, people: list[str], kind) -> list[str]:
        import appscript
        k = appscript.k
        unresolved = []
        for text in people:
            name, address = self._resolve(acct, text)
            if address is None:
                unresolved.append(text)
                continue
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

    def _summary(self, msg, unresolved: list[str]) -> dict[str, Any]:
        def names(ref):
            out = []
            for r in ref.email_address.get():
                a = self._address(r)
                out.append(a["name"] or a["email"])
            return out
        out = {"id": str(msg.id.get()), "folder": self._folder_path(msg.folder.get()),
               "subject": msg.subject.get(), "to": names(msg.to_recipients),
               "cc": names(msg.cc_recipients), "bcc": names(msg.bcc_recipients),
               "attachments": len(msg.attachments.get()), "sent": False}
        if unresolved:
            out["unresolved"] = unresolved
        return out

    def create_draft(self, p) -> dict[str, Any]:
        import appscript
        from . import text_to_html
        k = appscript.k
        acct = self._account(p.account)
        html = p.body if p.body_format == "html" else text_to_html(p.body)
        # Made inside the account's Drafts: made anywhere else, Outlook keeps it in
        # the DEFAULT account's Drafts even when `account` names another one.
        msg = self.app().make(new=k.outgoing_message, at=acct.drafts.get(), with_properties={
            k.subject: p.subject, k.content: html, k.account: acct,
            k.priority: {"low": k.priority_low, "normal": k.priority_normal, "high": k.priority_high}[p.importance]})
        unresolved = []
        for people, kind in ((p.to, k.to_recipient), (p.cc, k.cc_recipient), (p.bcc, k.bcc_recipient)):
            unresolved += self._add_recipients(msg, acct, people, kind)
        self._attach(msg, p.attachments)
        return self._summary(msg, unresolved)

    def respond(self, p, how: str, to: list[str]) -> dict[str, Any]:
        import appscript
        from . import insert_html_on_top, text_to_html
        k = appscript.k
        m = self._message(p.id)
        acct = m.account.get()
        if how == "forward":
            r = m.forward(opening_window=False)
        else:
            r = m.reply_to(opening_window=False, reply_to_all=(how == "reply_all"))
        r = self._into_drafts(r, acct)
        unresolved = self._add_recipients(r, acct, to, k.to_recipient) if to else []
        cc = getattr(p, "cc", None)
        if cc:
            unresolved += self._add_recipients(r, acct, cc, k.cc_recipient)
        if p.body:
            fragment = p.body if p.body_format == "html" else text_to_html(p.body)
            r.content.set(insert_html_on_top(r.content.get() or "", fragment))
        self._attach(r, p.attachments)
        return self._summary(r, unresolved)

    def _into_drafts(self, msg, acct):
        """Move a reply or forward from "Temporary Items" into the account's Drafts.

        The move gives it a new id and returns nothing, so the new item is the
        one in Drafts that was not there before."""
        drafts = acct.drafts.get()
        before = set(drafts.messages.id.get())
        msg.move(to=drafts)
        new = [i for i in drafts.messages.id.get() if i not in before]
        if len(new) != 1:
            raise OutlookError("Outlook made the reply but it did not arrive in Drafts; "
                               "look for it in Outlook's \"Temporary Items\".")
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

    def send_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        summary = self._summary(m, [])
        if not (summary["to"] or summary["cc"] or summary["bcc"]):
            raise OutlookError("The draft has no recipients; nothing was sent.")
        m.send()
        return {"sent": True, "subject": summary["subject"], "to": summary["to"],
                "cc": summary["cc"], "bcc": summary["bcc"],
                "note": "Handed to Outlook. The first send by a script makes Outlook ask "
                        "whether to allow it: if this one does not arrive, look at Outlook."}

    def discard_draft(self, id: str) -> dict[str, Any]:
        m = self._draft(id)
        subject = m.subject.get()
        m.delete()
        return {"discarded": True, "subject": subject, "where": "Deleted Items"}
