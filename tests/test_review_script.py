"""The review check (.github/scripts/post-review.sh), with a stand-in for gh.

It has to fail on an Important finding, unless the label lets it pass, and on
a review that is not whole: one was cut off after "7 findings (2 🔴 Important,
5 🟡 Nit... ", listed nothing, and passed.
"""

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parent.parent / ".github" / "scripts" / "post-review.sh"
SHA = "3eaa1db0000000000000000000000000000000ff"
HEADER = "## Code review of 3eaa1db\n\n"
RED, NIT, OLD = "🔴 Important", "🟡 Nit", "🟣 Pre-existing"

# The script runs on GitHub's Linux machines.
pytestmark = pytest.mark.skipif(sys.platform == "win32" or not shutil.which("jq"), reason="needs bash and jq")

GH = """#!/bin/sh
case "$1 $2" in
  "api repos/a/b/issues/7/comments") cat comments.json ;;
  "pr view") cat labels ;;
  "pr comment") for last; do :; done; cp "$last" posted.md ;;
  *) echo "gh $*: not expected" >&2; exit 9 ;;
esac
"""


def listed(*marks):
    return "\n".join(f"{n}. {mark} `a.py:{n}`: something, with 3 issues of its own." for n, mark in enumerate(marks, 1)) + "\n"


def check(folder, review=None, session=None, label=False, recheck=False):
    """The script's exit code and words, for a posted review or a session's last text."""
    (folder / "bin").mkdir()
    (folder / "bin" / "gh").write_text(GH, encoding="utf-8")
    (folder / "bin" / "gh").chmod(0o755)
    posted = [] if review is None else [{"user": {"login": "claude[bot]"}, "body": review}]
    (folder / "comments.json").write_text(json.dumps(posted), encoding="utf-8")
    (folder / "labels").write_text("bug\nreview-override\n" if label else "bug\n", encoding="utf-8")
    (folder / "log.json").write_text(json.dumps([{"type": "result", "result": session}]), encoding="utf-8")
    done = subprocess.run([str(SCRIPT)], cwd=folder, capture_output=True, encoding="utf-8", timeout=30, env={
        **os.environ, "PATH": f"{folder / 'bin'}{os.pathsep}{os.environ['PATH']}", "GITHUB_REPOSITORY": "a/b", "PR": "7",
        "SHA": SHA, "REVIEW_OUTCOME": "success", "EXECUTION_FILE": str(folder / "log.json"), "RECHECK": "1" if recheck else ""})
    assert "not expected" not in done.stderr, done.stderr
    return done.returncode, done.stdout


@pytest.mark.parametrize("text", [
    "No findings.",
    "Code review found no issues.",
    "The diff has no real defects, so I'm returning no findings.",
    "It touches three files. I found nothing wrong with it.",
    "0 findings.",
    "3 findings (3 🟡 Nit):\n\n" + listed(NIT, NIT, NIT),
    "2 findings (0 🔴 Important, 2 🟡 Nit):\n\n" + listed(NIT, NIT),
    "2 findings (1 🟣 Pre-existing, 1 🟡 Nit):\n\n" + listed(OLD, NIT),
    "**1 finding** (1 🟡 Nit):\n\n1. **Nit** `a.py:1`: something.",
    "1 finding (1 🟡 Nit):\n\n- 🟡 Nit `a.py:1`: something.",
    "The PR has no blocking bugs, only nits. I read the 2 issues it closes.\n\n" + listed(NIT, NIT),
])
def test_a_whole_review_without_important_findings_passes(tmp_path, text):
    code, said = check(tmp_path, HEADER + text)
    assert code == 0 and "No Important findings in the review of 3eaa1db" in said, said


IMPORTANT = ["2 findings (1 🔴 Important, 1 🟡 Nit):\n\n" + listed(RED, NIT),
             "One of these has to be fixed.\n\n" + listed(NIT, RED),
             "1 finding:\n\n1. **Important** `a.py:1`: something.",
             "1 finding (1 🔴 Important):\n\n- 🔴 Important `a.py:1`: something."]


@pytest.mark.parametrize("text", IMPORTANT)
def test_an_important_finding_fails(tmp_path, text):
    code, said = check(tmp_path, HEADER + text)
    assert code == 1 and "::error::1 Important finding(s)" in said, said


@pytest.mark.parametrize("recheck", [False, True])
def test_the_label_lets_important_findings_pass(tmp_path, recheck):
    code, said = check(tmp_path, HEADER + IMPORTANT[0], recheck=recheck, label=True)
    assert code == 0 and "passed anyway: the pull request has the label review-override" in said, said


CUT_OFF = "7 findings (2 🔴 Important, 5 🟡 Nit... \n\n"  # as it was posted


@pytest.mark.parametrize("text, says", [
    (CUT_OFF, "counts 7 finding(s), 2 of them Important, but it lists 0, 0 of them"),
    ("7 findings (2 🔴 Important, 5 🟡 Nit):\n\n" + listed(NIT, NIT, NIT), "but it lists 3, 0 of them"),
    ("Found 3 issues:\n\n" + listed(NIT, NIT), "counts 3 finding(s), 0 of them Important, but it lists 2"),
    ("**2 findings** (2 **Important**):\n\n" + listed(RED, NIT), "2 of them Important, but it lists 2, 1 of them"),
    ("7 fin", "does not say that there are none"),
    ("I read the diff and the tests.", "does not say that there are none"),
    ("", "has no text"),
    (" \n\n", "has no text"),
])
def test_a_review_that_is_not_whole_fails(tmp_path, text, says):
    code, said = check(tmp_path, HEADER + text)
    assert code == 1 and says in said and "Re-run the review" in said, said


def test_the_label_does_not_let_a_cut_off_review_pass(tmp_path):
    code, said = check(tmp_path, HEADER + CUT_OFF, label=True, recheck=True)
    assert code == 1 and "cut off" in said and "review-override does not help here" in said, said


def test_a_review_that_was_not_posted_is_posted_from_the_session(tmp_path):
    code, said = check(tmp_path, session="1 finding (1 🔴 Important):\n\n" + listed(RED))
    assert code == 1 and "1 Important finding(s)" in said, said
    assert (tmp_path / "posted.md").read_text(encoding="utf-8").startswith(HEADER + "1 finding (1 🔴")


@pytest.mark.parametrize("session", [None, "", "\n"])
def test_a_session_without_text_posts_nothing_and_fails(tmp_path, session):
    code, said = check(tmp_path, session=session)
    assert code == 1 and "ended without any text" in said, said
    assert not (tmp_path / "posted.md").exists()
