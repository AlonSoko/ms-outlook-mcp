"""Phase 5 without Outlook: argument checks for people, contacts and tasks."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import clean
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import TOOLS, call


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


def test_reading_tools_are_read_only():
    for name in ("outlook_find_people", "outlook_resolve_recipient", "outlook_get_person", "outlook_list_contacts",
                 "outlook_get_contact", "outlook_list_tasks", "outlook_get_task"):
        assert TOOLS[name].read_only
    for name in ("outlook_create_contact", "outlook_update_contact", "outlook_delete_contact",
                 "outlook_create_task", "outlook_update_task", "outlook_delete_task"):
        assert not TOOLS[name].read_only


def test_find_people_passes_the_account(rec):
    call("outlook_find_people", {"query": "Ana", "account": "x@example.com"})
    assert rec.calls == [("find_people", "Ana", 20, "x@example.com", "auto")]
    with pytest.raises(ValidationError):
        call("outlook_find_people", {"query": ""})


def test_a_contact_needs_something_to_go_by(rec):
    with pytest.raises(OutlookError, match="name, a company or an address"):
        call("outlook_create_contact", {"notes": "x"})
    with pytest.raises(ValidationError):
        call("outlook_create_contact", {"first_name": "A", "emails": ["a", "b", "c", "d"]})
    call("outlook_create_contact", {"company": "Acme"})
    assert rec.calls[0][0] == "create_contact"


def test_task_dates_must_be_in_order(rec):
    with pytest.raises(OutlookError, match="after"):
        call("outlook_create_task", {"subject": "x", "start": "2026-12-20", "due": "2026-12-19"})
    with pytest.raises(OutlookError, match="after"):
        call("outlook_update_task", {"id": "1", "start": "2026-12-20", "due": "2026-12-19"})
    with pytest.raises(ValidationError):
        call("outlook_update_task", {"id": "1", "percent_complete": 101})
    with pytest.raises(ValidationError):
        call("outlook_create_task", {"subject": "x", "priority": "urgent"})
    assert rec.calls == []


def test_clean_drops_empty_values_only():
    assert clean({"a": None, "b": "", "c": [], "d": {}, "e": 0, "f": False, "g": "x"}) == {
        "e": 0, "f": False, "g": "x"}
