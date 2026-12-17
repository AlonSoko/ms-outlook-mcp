"""The platform half that talks to Outlook, chosen once per process.

Both halves answer the same calls with the same plain shapes (dicts, lists,
strings, ISO dates), so the tools never see COM or Apple Events.

Folders are addressed by path: "<store>/<folder>/<subfolder>", where <store>
is a store or account name as `status` lists it. A path without a known
store is looked up in the default store, so "Inbox" works.
"""

from __future__ import annotations

import sys
from typing import Any, Protocol

from .worker import Worker


class Backend(Protocol):
    platform: str

    def setup_thread(self) -> None: ...
    def teardown_thread(self) -> None: ...
    def status(self) -> dict[str, Any]: ...
    def list_folders(self, store: str | None, with_counts: bool, depth: int) -> list[dict[str, Any]]: ...
    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool) -> dict[str, Any]: ...
    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]: ...
    def search_messages(self, criteria: Any, folder: str, scope: str, limit: int) -> dict[str, Any]: ...
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool) -> dict[str, Any]: ...
    def create_draft(self, p: Any) -> dict[str, Any]: ...
    def respond(self, p: Any, how: str, to: list[str]) -> dict[str, Any]: ...
    def send_draft(self, id: str) -> dict[str, Any]: ...
    def discard_draft(self, id: str) -> dict[str, Any]: ...


_backend: Backend | None = None
_worker: Worker | None = None


def backend() -> Backend:
    global _backend
    if _backend is None:
        if sys.platform == "win32":
            from .win import WinBackend
            _backend = WinBackend()
        elif sys.platform == "darwin":
            from .mac import MacBackend
            _backend = MacBackend()
        else:
            from ..errors import OutlookError
            raise OutlookError("Outlook can be driven only on Windows and macOS.")
    return _backend


def worker() -> Worker:
    global _worker
    if _worker is None:
        b = backend()
        _worker = Worker(setup=b.setup_thread, teardown=b.teardown_thread)
    return _worker


def use(b: Backend, w: Worker | None = None) -> None:
    """Install a backend (and worker) in place of the platform's: for tests."""
    global _backend, _worker
    _backend, _worker = b, w or Worker(setup=b.setup_thread, teardown=b.teardown_thread)


def split_path(path: str) -> list[str]:
    parts = [p.strip() for p in path.replace("\\", "/").split("/")]
    parts = [p for p in parts if p]
    if not parts:
        from ..errors import OutlookError
        raise OutlookError("A folder path is needed, such as \"Inbox\" or "
                           "\"<store>/Inbox/Projects\" (store names are in outlook_get_status).")
    return parts


def safe_file_name(name: str) -> str:
    """An attachment's name made safe as a file name on either platform."""
    import re
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip(" .")
    return name or "attachment"


def target_path(directory: str, name: str, overwrite: bool) -> str:
    import os
    from ..errors import OutlookError
    path = os.path.join(directory, safe_file_name(name))
    if os.path.exists(path) and not overwrite:
        raise OutlookError(f"{path} already exists. Pass overwrite true to replace it, or choose another folder.")
    return path


def cut(text: str | None, max_chars: int) -> dict:
    text = text or ""
    return {"body": text[:max_chars], "body_length": len(text), "truncated": len(text) > max_chars}


def text_to_html(text: str) -> str:
    """Plain text as HTML paragraphs: blank lines split paragraphs, newlines are <br>."""
    import html
    paras = [p for p in text.replace("\r\n", "\n").split("\n\n")]
    return "".join("<p>" + html.escape(p).replace("\n", "<br>") + "</p>" for p in paras if p.strip())


def insert_html_on_top(document: str, fragment: str) -> str:
    """`fragment` placed at the start of an HTML document's body."""
    import re
    m = re.search(r"<body[^>]*>", document, flags=re.IGNORECASE)
    if m is None:
        return fragment + document
    return document[:m.end()] + fragment + document[m.end():]


def parse_recipient(text: str) -> tuple[str | None, str]:
    """"Name <a@b>" -> ("Name", "a@b"); "a@b" -> (None, "a@b"); "Name" -> (None, "Name")."""
    import re
    text = text.strip()
    m = re.fullmatch(r"\s*\"?([^\"<]*?)\"?\s*<([^<>]+)>\s*", text)
    if m:
        return (m.group(1).strip() or None), m.group(2).strip()
    return None, text
