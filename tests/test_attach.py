"""Attaching to Outlook on Windows when the running object table has none."""

import sys
import threading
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
    # Only a sure thing is tried: COM could start a hidden Outlook otherwise.
    (ME, [P(None, None, True)], "would not say how it runs"),
    (ME, [P(None, "S-1", True)], "would not say how it runs"),
    (ME, [P(False, "S-1", None)], "would not say how it runs"),
    (P(None, "S-1"), [OPEN], "would not say how it runs"),
    (P(None, None), [P(None, None, True)], "would not say how it runs"),
    (ME, [P(None, "S-1", True), OPEN], None),
    (ME, [P(False, "S-1", True, hung=True)], "open but not responding"),
    (ME, [P(False, "S-1", True, here=False)], "only in another one"),
    (P(True, "S-1"), [OPEN], "this server runs as administrator and Outlook is not"),
    (ME, [P(False, "S-2", True)], "under another Windows user"),
    (ME, [P(False, "S-1", False)], "shows no window here"),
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


@pytest.mark.parametrize("outlooks", [[], [P(True, "S-1", True)], [P(False, "S-1", False)],
                                      [P(False, "S-1", True, hung=True)]])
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


class Win32Error(Exception):
    def __init__(self, winerror, strerror="x"):
        self.winerror, self.strerror = winerror, strerror


@pytest.fixture
def windows(monkeypatch):
    """pywin32's process and window calls, for this process (1) and an Outlook (2)."""
    w = types.SimpleNamespace(classes={10: "Other", 11: win.OUTLOOK_WINDOW}, denied=None, hung=set(),
                              processes=[(1, 1, "python.exe", "S-1"), (1, 2, "OUTLOOK.EXE", "S-1")])

    def open_process(access, inherit, pid):
        if pid == 2 and w.denied:
            raise Win32Error(w.denied)
        return pid

    def class_name(hwnd):
        if w.classes[hwnd] is None:
            raise Win32Error(1400, "Invalid window handle.")
        return w.classes[hwnd]

    def enum_processes(server, version, reserved):
        if w.processes is None:
            raise Win32Error(5, "Access is denied.")
        return w.processes
    fakes = {
        "pywintypes": dict(error=Win32Error, com_error=ComError),
        "win32api": dict(OpenProcess=open_process, GetCurrentProcessId=lambda: 1),
        "win32con": dict(TOKEN_QUERY=8),
        "win32gui": dict(EnumWindows=lambda f, x: [f(h, x) for h in w.classes], GetClassName=class_name),
        "win32process": dict(GetWindowThreadProcessId=lambda hwnd: (0, 2)),
        "win32security": dict(OpenProcessToken=lambda p, a: p, GetTokenInformation=lambda t, i: 0,
                              TokenElevation=20, ConvertSidToStringSid=lambda s: s),
        "win32ts": dict(ProcessIdToSessionId=lambda pid: 1, WTSEnumerateProcesses=enum_processes),
    }
    for name, members in fakes.items():
        monkeypatch.setitem(sys.modules, name, types.SimpleNamespace(**members))
    import ctypes

    def is_hung(hwnd):
        return hwnd in w.hung
    user32 = types.SimpleNamespace(IsHungAppWindow=is_hung)
    monkeypatch.setattr(ctypes, "windll", types.SimpleNamespace(user32=user32), raising=False)
    return w


def test_what_windows_says_of_the_processes(windows):
    assert win.outlook_processes() == (P(False, "S-1"), [P(False, "S-1", True)])
    # One window that hangs is enough: the others share its thread.
    windows.classes[12], windows.hung = win.OUTLOOK_WINDOW, {12}
    assert win.outlook_processes()[1] == [P(False, "S-1", True, hung=True)]
    windows.denied = 5
    assert win.outlook_processes()[1][0].elevated is None
    windows.processes[1] = (2, 2, "outlook.exe", None)
    assert win.outlook_processes()[1][0].here is False


def test_a_window_closed_while_listed_is_passed_over(windows):
    windows.classes = {11: None}
    assert win.outlook_processes()[1][0].window is False
    windows.classes = {}
    assert win.outlook_processes()[1][0].window is None


def test_windows_refusing_the_check_is_told_plainly(com, windows):
    windows.processes = None
    with pytest.raises(OutlookError, match="would not say whether it is open .Access is denied"):
        win.WinBackend().app()
    assert com.dispatched == 0


def test_a_connection_given_up_on_does_not_replace_the_new_ones(com, monkeypatch):
    """A worker that timed out in Dispatch gets its Outlook after a new worker has one."""
    monkeypatch.setattr(win, "outlook_processes", lambda: (ME, [OPEN]))
    monkeypatch.setitem(sys.modules, "pythoncom", types.SimpleNamespace(CoUninitialize=lambda: None))
    b, dispatch, go, waiting = win.WinBackend(), com.Dispatch, threading.Event(), threading.Event()

    def slow(name):
        waiting.set()
        go.wait(5)
        return dispatch(name)
    com.Dispatch = slow

    def given_up():
        b.app()
        b.teardown_thread()
    old = threading.Thread(target=given_up)
    old.start()
    assert waiting.wait(5)
    com.Dispatch = dispatch
    mine = b.app()
    go.set()
    old.join(5)
    assert com.dispatched == 2 and b.app() is mine and com.dispatched == 2


def test_an_outlook_that_was_closed_is_attached_again(com, monkeypatch):
    monkeypatch.setattr(win, "outlook_processes", lambda: (ME, [OPEN]))
    b = win.WinBackend()
    del b.app().Version
    assert b.app().Version == "16.0" and com.dispatched == 2
