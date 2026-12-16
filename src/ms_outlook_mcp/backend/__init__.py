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
