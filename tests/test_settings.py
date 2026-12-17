"""Phase 7 without Outlook: argument checks for auto replies, rules, signatures."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call


class Recorder:
    platform = "fake"

    def __init__(self):
        self.calls = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def __getattr__(self, name):
        def record(*args):
            self.calls.append((name, *args))
            return {"ok": True}
        return record


@pytest.fixture
def rec():
    r = Recorder()
    be.use(r, Worker(budget=2, queue_wait=2))
    yield r
    be.worker().stop()


def test_auto_reply_schedule_needs_both_ends_in_order(rec):
    with pytest.raises(OutlookError, match="both"):
        call("outlook_set_auto_reply", {"enabled": True, "start": "2026-12-20T09:00"})
    with pytest.raises(OutlookError, match="before"):
        call("outlook_set_auto_reply", {"enabled": True, "start": "2026-12-20T09:00", "end": "2026-12-19T09:00"})
    with pytest.raises(ValidationError):
        call("outlook_set_auto_reply", {"enabled": True, "external": "friends"})
    assert rec.calls == []
    call("outlook_set_auto_reply", {"enabled": False})
    assert rec.calls[0][0] == "set_auto_reply"


def test_a_rule_needs_a_condition_and_an_action(rec):
    with pytest.raises(OutlookError, match="condition"):
        call("outlook_create_rule", {"name": "r", "move_to": "Inbox/x"})
    with pytest.raises(OutlookError, match="action"):
        call("outlook_create_rule", {"name": "r", "subject_contains": ["x"]})
    with pytest.raises(OutlookError, match="give one"):
        call("outlook_create_rule", {"name": "r", "subject_contains": ["x"], "delete": True, "move_to": "Inbox/x"})
    with pytest.raises(ValidationError):
        call("outlook_create_rule", {"name": "r", "subject_contains": ["x"], "delete": True, "forward_to": ["a"]})
    assert rec.calls == []
    call("outlook_create_rule", {"name": "r", "senders": ["Ben"], "categories": ["c"]})
    (name, p), = rec.calls
    assert name == "create_rule" and p.senders == ["Ben"] and p.enabled


def test_signature_names_are_file_safe(rec):
    for bad in ("a/b", "a:b", "a*b", 'a"b'):
        with pytest.raises(OutlookError, match="can't contain"):
            call("outlook_create_signature", {"name": bad, "text": "x"})
    with pytest.raises(ValidationError):
        call("outlook_create_signature", {"name": "ok", "text": ""})
    assert rec.calls == []


def test_windows_refuses_auto_replies_plainly():
    from ms_outlook_mcp.backend.win import WinBackend
    w = WinBackend.__new__(WinBackend)
    with pytest.raises(OutlookError, match="File > Automatic Replies"):
        w.get_auto_reply(None)
    with pytest.raises(OutlookError, match="File > Automatic Replies"):
        w.set_auto_reply(None)
