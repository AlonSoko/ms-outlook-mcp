"""The script that stops Outlook's security prompts (offline/win/outlook-prompts).

Setting policies needs an administrator and changes the machine, so the tests
run only what changes nothing; the rest was checked by hand against Outlook.
"""

import re
import subprocess
import sys
from pathlib import Path

import pytest

WIN = Path(__file__).resolve().parent.parent / "offline" / "win"
PS1, CMD = WIN / "outlook-prompts.ps1", WIN / "outlook-prompts.cmd"


def test_plain_ascii():
    """Windows PowerShell reads a file without a BOM in the system's code page."""
    assert PS1.read_bytes().isascii() and CMD.read_bytes().isascii()


def test_sending_is_approved_only_when_asked():
    body = PS1.read_text(encoding="ascii")
    default = re.search(r"\$wanted = \[ordered\]@\{(.*?)\n\}", body, re.DOTALL).group(1)
    assert set(re.findall(r"^\s+(\w+)\s+=", default, re.MULTILINE)) == {
        "AdminSecurityMode", "PromptOOMAddressInformationAccess", "PromptOOMAddressBookAccess", "PromptOOMSaveAs"}
    assert "if ($Send) { foreach ($n in $sending.Keys)" in body


def test_the_bundle_takes_both():
    build = (WIN.parent / "build.py").read_text(encoding="utf-8")
    assert f'"{CMD.name}", "{PS1.name}"' in build


def run(*args, answer=""):
    return subprocess.run(["cmd", "/c", str(CMD), *args], input=answer, capture_output=True, text=True, timeout=60)


@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
def test_status_shows_every_setting():
    done = run("-Status")
    assert done.returncode == 0, done.stdout + done.stderr
    for name in ("AdminSecurityMode", "PromptOOMAddressInformationAccess", "PromptOOMSaveAs", "PromptOOMSend"):
        assert name in done.stdout


@pytest.mark.skipif(sys.platform != "win32", reason="Windows only")
def test_a_wrong_sid_is_refused():
    done = run("-Yes", "-Sid", "nobody")
    assert done.returncode == 2 and "Not a user's SID" in done.stdout
