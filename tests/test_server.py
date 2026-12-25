"""What the server says of itself: its instructions in each mode, and what its
command line prints."""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
from pathlib import Path

import pytest

from ms_outlook_mcp.server import build
from ms_outlook_mcp.tools import TOOLS

CATALOG = {"outlook_describe", "outlook_run", "outlook_run_steps"}


def instructions(mode):
    server = build(mode)
    lowlevel = getattr(server, "_lowlevel_server", None) or server._mcp_server
    return lowlevel.create_initialization_options().instructions


def named(text):
    return set(re.findall(r"\boutlook_[a-z_]+", text))


def test_catalog_mode_says_first_how_to_reach_the_tools():
    first, rest = instructions("catalog").split("\n\n", 1)
    assert named(first) == CATALOG
    assert "Wherever these instructions name another tool, run it that way." in " ".join(first.split())
    assert named(rest) and named(rest) <= set(TOOLS)


def test_full_mode_names_only_the_tools_it_lists():
    said = instructions("full")
    assert said == instructions("catalog").split("\n\n", 1)[1]
    assert named(said) <= set(TOOLS) and "steps of one" not in said  # there is no run of steps


def test_the_descriptions_name_only_real_tools():
    for tool in TOOLS.values():
        words = [tool.description, *(f.description or "" for f in tool.params.model_fields.values())]
        assert named(" ".join(words)) <= set(TOOLS) | CATALOG, tool.name


# -- the command line ------------------------------------------------------------------
NAME = "תיבת הדואר של אנה 📬"
CHECK = """
import sys
import ms_outlook_mcp.backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.server import main

class Fake:
    platform = "fake"
    def setup_thread(self): pass
    def teardown_thread(self): pass
    def status(self):
        if "fails" in sys.argv:
            raise OutlookError({name!r})
        return {{"stores": [{{"name": {name!r}}}]}}

be.use(Fake(), Worker())
main()
""".format(name=NAME)


def run(code, *args, encoding):
    return subprocess.run([sys.executable, "-c", code, *args], capture_output=True, timeout=60, env={
        **os.environ, "PYTHONIOENCODING": encoding, "PYTHONUTF8": "0",
        "PYTHONPATH": os.pathsep.join(p for p in sys.path if p)})


# A file or a pipe on Windows: the code page of Western Europe, of Israel, of an old console.
@pytest.mark.parametrize("encoding", ["cp1252", "cp1255", "cp437:strict", "ascii", "utf-8"])
def test_check_prints_a_name_the_output_has_no_letters_for(encoding):
    done = run(CHECK, "--check", encoding=encoding)
    assert done.returncode == 0, done.stderr.decode(errors="replace")
    assert json.loads(done.stdout.decode(encoding.split(":")[0])) == {"stores": [{"name": NAME}]}
    assert (NAME.encode() in done.stdout) == (encoding == "utf-8")


def test_check_prints_an_error_the_output_has_no_letters_for():
    done = run(CHECK, "--check", "fails", encoding="cp1252:strict")
    assert done.returncode == 1 and done.stderr.splitlines()[-1].startswith(b"error: \\u05ea"), done.stderr
    assert not done.stdout


def test_version_is_printed_in_any_encoding():
    done = run(CHECK, "--version", encoding="cp1252")
    assert done.returncode == 0 and done.stdout.startswith(b"ms-outlook-mcp ")


def test_the_bundles_check_prints_a_folder_the_output_has_no_letters_for():
    """check.py's own part, before it loads the server."""
    script = (Path(__file__).parent.parent / "offline" / "check.py.in").read_text(encoding="utf-8")
    steps = script.split("import @MODULE@")[0]
    done = run(f"import sys\nsys.executable = {NAME!r}\nexec({steps!r})", encoding="cp1252")
    assert done.returncode == 0 and b"ok    Python: " in done.stdout and b"at \\u05ea" in done.stdout, done
