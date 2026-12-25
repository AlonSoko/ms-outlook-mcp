"""What keeps the workflows safe, read from their text: actions pinned to a
commit, no token left in a checkout without a reason, no text from outside in
a shell, and the names of the checks a merge waits for."""

import re
from pathlib import Path

import pytest

FOLDER = Path(__file__).resolve().parent.parent / ".github" / "workflows"
WORKFLOWS = {p.name: p.read_text(encoding="utf-8") for p in sorted(FOLDER.glob("*.yml"))}
each = pytest.mark.parametrize("name", list(WORKFLOWS))


def blocks(text, start):
    """The lines that match `start`, each with the lines set further in below it."""
    lines = text.split("\n")
    for i, line in enumerate(lines):
        if re.match(start, line):
            depth = len(line) - len(line.lstrip())
            end = next((j for j in range(i + 1, len(lines))
                        if lines[j].strip() and len(lines[j]) - len(lines[j].lstrip()) <= depth), len(lines))
            yield "\n".join(lines[i:end])


def test_every_action_is_pinned_to_one_commit():
    pins = {}
    for name, text in WORKFLOWS.items():
        for used in re.findall(r"^\s*(?:- )?uses: (.+)$", text, re.MULTILINE):
            if used.startswith("./.github/workflows/"):
                continue
            pin = re.fullmatch(r"([\w.-]+/[\w./-]+)@([0-9a-f]{40})  # (v\d+\.\d+\.\d+)", used)
            assert pin, f"{name}: {used} is not pinned as owner/action@<commit>  # vX.Y.Z"
            pins.setdefault(pin[1], set()).add((pin[2], pin[3]))
    assert "actions/checkout" in pins
    assert not {action: found for action, found in pins.items() if len(found) > 1}


@each
def test_a_checkout_keeps_the_token_only_with_a_reason(name):
    """actions/checkout leaves it in the checkout unless told not to."""
    for step in blocks(WORKFLOWS[name], r"\s*- uses: actions/checkout@"):
        kept = re.search(r"persist-credentials: (.+)", step)
        assert kept, f"{name}: {step}"
        if kept[1] != "false":
            assert name in ("publish.yml", "claude.yml") and "#" in step.split("\n", 1)[1], f"{name}: {step}"


@each
def test_no_text_from_outside_reaches_a_shell(name):
    """${{ }} is filled in before the shell reads the script, so a title or a
    branch name in it would be run. It goes through "env" instead."""
    for script in blocks(WORKFLOWS[name], r"\s*(?:- )?run: "):
        for filled in re.findall(r"\$\{\{(.*?)\}\}", script):
            assert re.fullmatch(r" matrix\.\w+ ", filled), f"{name}: ${{{{{filled}}}}} in {script}"


def test_the_review_of_a_fork_has_only_what_it_needs():
    fork = WORKFLOWS["claude-code-review-fork.yml"]
    assert "ref:" not in fork and "id-token" not in re.sub(r"#.*", "", fork)  # the base branch's files
    (given,) = blocks(fork, r"\s*permissions:")
    assert re.findall(r"^ +([\w-]+: \w+)", given, re.MULTILINE) == ["contents: read", "pull-requests: write"]


def test_the_checks_a_merge_waits_for_keep_their_names():
    tests = WORKFLOWS["test.yml"]
    assert "    name: pytest (Windows, ${{ matrix.label }})\n" in tests and "    name: pytest (macOS)\n" in tests
    assert re.findall(r"- label: (.+)", tests) == ["locked", "mcp 1.x"]
    assert "\n  review:\n" in WORKFLOWS["claude-code-review.yml"]
    assert "\n  review-fork:\n" in WORKFLOWS["claude-code-review-fork.yml"]
