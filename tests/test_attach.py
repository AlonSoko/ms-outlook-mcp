"""Attaching to Outlook on Windows when the running object table has none."""

import sys
import types

import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.errors import OutlookError

P = win.Process
ME = P(False, "S-1")
OPEN = P(False, "S-1", True)


@pytest.mark.parametrize("me, outlooks, says", [
    (ME, [], "Classic Outlook is not running"),
    (ME, [P(True, "S-1", True)], "it runs as administrator and this server is not"),
    (ME, [P(None, None, True)], "it runs as administrator and this server is not"),
    (P(True, "S-1"), [OPEN], "this server runs as administrator and Outlook is not"),
    (ME, [P(False, "S-2", True)], "under another Windows user"),
    (ME, [P(False, "S-1", False)], "has no window yet"),
    (ME, [OPEN], None),
    (P(True, "S-1"), [P(True, "S-1", True)], None),
    (ME, [P(True, "S-1", True), OPEN], None),
])
def test_the_reason(me, outlooks, says):
    got = win.why_not_attached(me, outlooks)
    assert got is None if says is None else says in got


class ComError(Exception):
    def __init__(self, hresult, strerror):
        self.hresult, self.strerror = hresult, strerror


@pytest.fixture
def com(monkeypatch):
    """pywin32 whose running object table has no Outlook."""
    client = types.ModuleType("win32com.client")
    client.dispatched = 0

    def get_active(_):
        raise ComError(-2147221021, "Operation unavailable")

    def dispatch(_):
        client.dispatched += 1
        if client.fail:
            raise client.fail
        return types.SimpleNamespace(Version="16.0")
    client.fail, client.GetActiveObject, client.Dispatch = None, get_active, dispatch
    package = types.ModuleType("win32com")
    package.client = client
    monkeypatch.setitem(sys.modules, "win32com", package)
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    monkeypatch.setitem(sys.modules, "pywintypes", types.SimpleNamespace(com_error=ComError))
    return client


def test_an_open_outlook_is_attached_the_other_way(com, monkeypatch):
    monkeypatch.setattr(win, "outlook_processes", lambda: (ME, [OPEN]))
    b = win.WinBackend()
    assert b.app().Version == "16.0" and b.app() and com.dispatched == 1


@pytest.mark.parametrize("outlooks", [[], [P(True, "S-1", True)], [P(False, "S-1", False)]])
def test_nothing_is_started_when_that_could_start_an_outlook(com, monkeypatch, outlooks):
    monkeypatch.setattr(win, "outlook_processes", lambda: (ME, outlooks))
    with pytest.raises(OutlookError):
        win.WinBackend().app()
    assert com.dispatched == 0


def test_both_errors_are_told(com, monkeypatch):
    monkeypatch.setattr(win, "outlook_processes", lambda: (ME, [OPEN]))
    com.fail = ComError(-2146959355, "Server execution failed")
    with pytest.raises(OutlookError, match="0x800401E3 Operation unavailable, then 0x80080005"):
        win.WinBackend().app()
