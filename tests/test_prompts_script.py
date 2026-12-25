"""The script that stops Outlook's security prompts (offline/win/outlook-prompts),
and that the bundle's scripts run from any folder.

The first sets policies, which needs an administrator and changes the computer. So
the tests that set and remove them run only on GitHub's own Windows machines,
which are thrown away afterwards and run as administrator; elsewhere only what
changes nothing runs. Checked by hand only: what Outlook makes of the policies,
and starting itself again through the UAC prompt, which no test can answer.
"""

import importlib.util
import os
import re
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
throwaway = pytest.mark.skipif(sys.platform != "win32" or os.environ.get("RUNNER_ENVIRONMENT") != "github-hosted",
                               reason="sets policies: only on GitHub's own Windows machines")


def load_build():
    spec = importlib.util.spec_from_file_location("build", OFFLINE / "build.py")
    build = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(build)
    return build


def test_the_bundles_copies_say_the_same(tmp_path):
    """build.py fills templates and refuses a leftover @NAME@; these have none.
    Plain ASCII: Windows PowerShell reads a file without a BOM in the system's
    code page."""
    build = load_build()
    for script in SCRIPTS:
        build.fill(script, tmp_path / script.name, {}, crlf=True)
        made = (tmp_path / script.name).read_bytes()
        assert made.isascii() and b"\r\n" in made
        assert made.replace(b"\r\n", b"\n") == script.read_bytes().replace(b"\r\n", b"\n")


def test_the_launchers_can_stand_in_any_folder():
    """Read from their text, since they run on Windows only (the next test runs them)."""
    for name in ("run.cmd.in", "check.cmd.in", "outlook-prompts.cmd"):
        script = (OFFLINE / "win" / name).read_text(encoding="utf-8")
        assert script.index("setlocal DisableDelayedExpansion\n") < script.index("%~dp0"), name
        for line in script.splitlines():
            assert not re.search(r"%~dp0|%HERE%", re.sub(r'"[^"]*"', "", line)), f"{name}: {line} (not in quotes)"
    # cmd takes the quotes off "C:\R & D\..." when it stands right after /c.
    for name in ("win/README.txt.in", "smoke.py"):
        text = (OFFLINE / name).read_text(encoding="utf-8")
        starts = re.findall(r'(?:cmd /c |"/c", )(\S+)', text)
        assert len(starts) == 2 and {s.strip('",') for s in starts} == {"call"}, name


@pytest.fixture
def odd_folder(tmp_path):
    """The bundle's scripts in a folder whose name cmd could trip over.
    `python` in it leads to this Python."""
    import _winapi

    folder = tmp_path / "Tools (x86)" / "a b & c!"
    folder.mkdir(parents=True)
    build = load_build()
    values = {"@NAME@": "x", "@MODULE@": "not_there"}
    for script in ("run.cmd.in", "check.cmd.in", *(s.name for s in SCRIPTS)):
        build.fill(OFFLINE / "win" / script, folder / script.removesuffix(".in"), values, crlf=True)
    (folder / "check.py").write_text("print('check.py ran')", encoding="utf-8")
    _winapi.CreateJunction(sys.base_prefix, str(folder / "python"))
    yield folder
    os.rmdir(folder / "python")  # the link alone


@windows
@pytest.mark.parametrize("by_path", [True, False])
@pytest.mark.parametrize("script, args, says", [
    ("run.cmd", [], "No module named 'not_there'"), ("check.cmd", [], "check.py ran"),
    ("outlook-prompts.cmd", ["-Status"], "AdminSecurityMode")])
def test_a_launcher_runs_in_a_folder_with_an_odd_name(odd_folder, script, args, says, by_path):
    """By its path, as a client starts it; and in its folder, from a cmd with
    delayed expansion on, which takes a ! for its own."""
    start = ["/c", "call", str(odd_folder / script)] if by_path else ["/v:on", "/c", f".\\{script}"]
    done = subprocess.run(["cmd", *start, *args], cwd=None if by_path else odd_folder, stdin=subprocess.DEVNULL,
                          capture_output=True, text=True, timeout=60)
    assert says in done.stdout + done.stderr, done.stdout + done.stderr


def run(*args):
    return subprocess.run(["cmd", "/c", "call", str(SCRIPTS[0]), *args], stdin=subprocess.DEVNULL,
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
    """No values under either key; what was there is put back afterwards."""
    import winreg

    def replace(path, wanted):
        for name in values(path):
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_SET_VALUE) as key:
                winreg.DeleteValue(key, name)
        for name, (value, kind) in wanted.items():
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as key:
                winreg.SetValueEx(key, name, 0, kind, value)

    def typed(path):
        found = {}
        for name in values(path):
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                found[name] = winreg.QueryValueEx(key, name)
        return found

    before = {path: typed(path) for path in (KEY, OURS)}
    for path in before:
        replace(path, {})
    yield
    for path, wanted in before.items():
        replace(path, wanted)


@windows
def test_status_shows_every_setting():
    done = run("-Status")
    assert done.returncode == 0, done.stdout + done.stderr
    assert all(name in done.stdout for name in {**READING, **SENDING})


@windows
@pytest.mark.parametrize("sid", ["nobody", "S-1---", "SY", "S-1-5-18", "S-1-5-21-1-2-3-4"])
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
