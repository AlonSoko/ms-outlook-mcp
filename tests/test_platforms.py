"""A tool or argument that one platform always refuses says so in its
description: a client reads that, not the backend."""

from __future__ import annotations

import ast
import inspect
import re
import textwrap
from pathlib import Path

import pytest

import ms_outlook_mcp.backend as be
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import TOOLS


def refused_by(platform):
    """The backend's methods that only raise. Read from the source, so each
    platform's are known on both."""
    source = (Path(be.__file__).parent / f"{platform}.py").read_text(encoding="utf-8")
    methods = [n for c in ast.parse(source).body if isinstance(c, ast.ClassDef) for n in c.body if isinstance(n, ast.FunctionDef)]
    return {m.name for m in methods if isinstance(next((s for s in m.body if not isinstance(s, ast.Expr)), None), ast.Raise)}


def always_calls(tool):
    """The backend's methods a tool calls whatever its arguments."""
    body = ast.parse(textwrap.dedent(inspect.getsource(tool.run))).body[0].body
    always = [ast.unparse(s) for s in body if not isinstance(s, (ast.If, ast.With, ast.For))]
    return set(re.findall(r"\bbe\.backend\(\)\.(\w+)\(", "\n".join(always)))


@pytest.mark.parametrize("backend, words, one_of_them, only", [
    ("mac", "Windows only", "outlook_send_meeting", "win32"), ("win", "Mac only", "outlook_get_auto_reply", "darwin")])
def test_a_tool_one_platform_always_refuses_says_so_and_is_listed_only_on_the_other(backend, words, one_of_them, only):
    refused = refused_by(backend)
    never_there = {name for name, tool in TOOLS.items() if always_calls(tool) & refused}
    assert one_of_them in never_there
    assert never_there == {name for name, tool in TOOLS.items() if tool.only == only}
    assert never_there == {name for name, tool in TOOLS.items() if re.search(rf"(^|\. ){words}\b", " ".join(tool.description.split()))}


WHEN = {"subject": "x", "start": "2026-12-29T10:00", "end": "2026-12-29T10:30"}


@pytest.mark.parametrize("tool, given", [
    ("outlook_create_event", {**WHEN, "attendees": ["ana@example.com"]}),
    ("outlook_create_event", {**WHEN, "optional_attendees": ["ana@example.com"]}),
    ("outlook_create_event", {**WHEN, "rooms": ["Aurora"]}),
    ("outlook_create_event", {**WHEN, "recurrence": {"every": "week"}}),
    ("outlook_create_event", {**WHEN, "show_as": "working_elsewhere"}),
    ("outlook_list_events", {"start": WHEN["start"], "end": WHEN["end"], "owner": "ana@example.com"}),
    ("outlook_delete_event", {"id": "1", "permanent": True}),
    ("outlook_create_draft", {"read_receipt": True}),
    ("outlook_create_draft", {"delivery_receipt": True}),
    ("outlook_create_draft", {"sensitivity": "private"}),
    ("outlook_create_draft", {"send_at": "2099-01-01T09:00"}),
    ("outlook_update_draft", {"id": "1", "cancel_delay": True}),
    ("outlook_create_draft", {"from_mailbox": "Team Support"}),
    ("outlook_update_draft", {"id": "1", "from_mailbox": "me"}),
    ("outlook_reply", {"id": "1", "from_mailbox": "Team Support"}),
    ("outlook_create_drafts", {"subject": "x", "body": "x", "rows": [{"to": "ben@example.com"}], "preview": True, "from_mailbox": "Team Support"}),
    ("outlook_forward", {"id": "1", "to": ["ben@example.com"], "from_mailbox": "Team Support"}),
    ("outlook_update_task", {"id": "1", "percent_complete": 40}),
])
def test_an_argument_the_mac_refuses_says_so(monkeypatch, tool, given):
    """Refused before Outlook is asked for anything: there is none here."""
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    mac = object.__new__(MacBackend)
    mac.app = lambda: pytest.fail("Outlook was asked")
    monkeypatch.setattr(mac, "_calendar", lambda calendar, owner: MacBackend._calendar(mac, calendar, owner) if owner else (None, None))
    monkeypatch.setattr(be, "_backend", mac)
    asked = TOOLS[tool].params(**given)
    with pytest.raises(OutlookError, match="Mac"):
        TOOLS[tool].run(asked)
    argument = list(given)[-1]
    assert "Windows only" in TOOLS[tool].params.model_fields[argument].description, argument
