"""The script that stops Outlook's security prompts (offline/win/outlook-prompts).

It sets policies, which needs an administrator and changes the computer. So
the tests that set and remove them run only on GitHub's Windows machines,
which are thrown away afterwards and run as administrator; elsewhere only what
changes nothing runs. What Outlook makes of the policies was checked by hand.
"""

import importlib.util
import os
import subprocess
import sys
from pathlib import Path

import pytest

OFFLINE = Path(__file__).resolve().parent.parent / "offline"
SCRIPTS = [OFFLINE / "win" / name for name in ("outlook-prompts.cmd", "outlook-prompts.ps1")]
KEY = r"Software\Policies\Microsoft\Office\16.0\Outlook\Security"
OURS = r"Software\ms-outlook-mcp\OutlookPrompts"
READING = {"AdminSecurityMode": 3, "PromptOOMAddressInformationAccess": 2,
           "PromptOOMAddressBookAccess": 2, "PromptOOMSaveAs": 2}
SENDING = {"PromptOOMSend": 2, "PromptOOMMeetingTaskRequestResponse": 2}

windows = pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
throwaway = pytest.mark.skipif(sys.platform != "win32" or os.environ.get("GITHUB_ACTIONS") != "true",
                               reason="sets policies: only on GitHub's Windows machines")


def test_the_bundles_copies_say_the_same(tmp_path):
    """build.py fills templates and refuses a leftover @NAME@; these have none.
    Plain ASCII: Windows PowerShell reads a file without a BOM in the system's
    code page."""
    spec = importlib.util.spec_from_file_location("build", OFFLINE / "build.py")
    build = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(build)
    for script in SCRIPTS:
        build.fill(script, tmp_path / script.name, {}, crlf=True)
        made = (tmp_path / script.name).read_bytes()
        assert made.isascii() and b"\r\n" in made
        assert made.replace(b"\r\n", b"\n") == script.read_bytes().replace(b"\r\n", b"\n")


def run(*args):
    return subprocess.run(["cmd", "/c", str(SCRIPTS[0]), *args], stdin=subprocess.DEVNULL,
                          capture_output=True, text=True, timeout=60)


def values(path=KEY):
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
            return {name: value for name, value, _ in
                    (winreg.EnumValue(key, i) for i in range(winreg.QueryInfoKey(key)[1]))}
    except FileNotFoundError:
        return {}


def put(name, value):
    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, KEY) as key:
        winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, value)


@pytest.fixture
def clean():
    import winreg

    def clear():
        for path in (KEY, OURS):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
            except FileNotFoundError:
                pass
    clear()
    yield
    clear()


@windows
def test_status_shows_every_setting():
    done = run("-Status")
    assert done.returncode == 0, done.stdout + done.stderr
    assert all(name in done.stdout for name in {**READING, **SENDING})


@windows
@pytest.mark.parametrize("sid", ["nobody", "S-1---", "S-1-5-21-1-2-3-4"])
def test_a_sid_that_is_no_signed_in_user_is_refused(sid):
    done = run("-Yes", "-Sid", sid)
    assert done.returncode == 2 and "SID" in done.stdout, done.stdout + done.stderr


@throwaway
def test_it_sets_what_reading_needs_and_undo_removes_it(clean):
    assert run("-Yes").returncode == 0
    assert values() == READING == values(OURS)
    assert "Already set" in run("-Yes").stdout
    assert run("-Undo", "-Yes").returncode == 0
    assert values() == {} == values(OURS)


@throwaway
def test_sending_is_approved_only_when_asked(clean):
    assert run("-Yes", "-Send").returncode == 0
    assert values() == {**READING, **SENDING}
    assert run("-Undo", "-Yes").returncode == 0
    assert values() == {}


@throwaway
def test_a_policy_set_to_something_else_stops_it(clean):
    put("PromptOOMAddressBookAccess", 0)
    done = run("-Yes")
    assert done.returncode == 2 and "PromptOOMAddressBookAccess = 0" in done.stdout
    assert values() == {"PromptOOMAddressBookAccess": 0} and values(OURS) == {}


@throwaway
def test_undo_leaves_what_it_did_not_set(clean):
    put("PromptOOMAddressBookAccess", 2)  # there before
    assert run("-Yes").returncode == 0
    put("PromptOOMSaveAs", 1)  # changed by someone since
    assert run("-Undo", "-Yes").returncode == 0
    assert values() == {"PromptOOMAddressBookAccess": 2, "PromptOOMSaveAs": 1}
