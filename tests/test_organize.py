"""Phase 6 without Outlook: per-id results, category merging, argument checks."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import each, merge_categories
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


def test_each_reports_every_id():
    def work(i):
        if i == "bad":
            raise OutlookError("no such message")
        if i == "boom":
            raise RuntimeError("COM said no")
        return {"new_id": i + "2"}
    out = each(["a", "bad", "b", "boom"], work)
    assert out["done"] == 2
    assert out["results"] == [{"id": "a", "new_id": "a2"}, {"id": "b", "new_id": "b2"}]
    assert out["failed"] == [{"id": "bad", "error": "no such message"},
                             {"id": "boom", "error": "RuntimeError: COM said no"}]
    assert "failed" not in each(["a"], work)


def test_merge_categories():
    assert merge_categories(["A", "B"], ["c", "a"], ["b"], None) == ["A", "c"]
    assert merge_categories(["A"], [], [], ["X", "X", "Y"]) == ["X", "Y"]
    assert merge_categories(["A"], [], [], []) == []


def test_category_arguments(rec):
    with pytest.raises(OutlookError, match="not both"):
        call("outlook_set_categories", {"ids": ["1"], "add": ["a"], "replace": []})
    with pytest.raises(OutlookError, match="Nothing to do"):
        call("outlook_set_categories", {"ids": ["1"]})
    call("outlook_set_categories", {"ids": ["1"], "replace": []})
    assert rec.calls == [("set_categories", ["1"], [], [], [])]


def test_ids_are_one_to_a_hundred(rec):
    with pytest.raises(ValidationError):
        call("outlook_mark_read", {"ids": []})
    with pytest.raises(ValidationError):
        call("outlook_delete_messages", {"ids": [str(i) for i in range(101)]})


def test_due_goes_with_follow_up_only(rec):
    with pytest.raises(OutlookError, match="follow_up"):
        call("outlook_flag_messages", {"ids": ["1"], "flag": "clear", "due": "2026-12-20"})
    call("outlook_flag_messages", {"ids": ["1"], "flag": "follow_up", "due": "2026-12-20"})
    assert rec.calls[0][:3] == ("flag_messages", ["1"], "follow_up")


def test_folder_names_and_colors(rec):
    for name in ("a/b", "a\\\\b"):
        with pytest.raises(OutlookError, match="can't contain"):
            call("outlook_create_folder", {"parent": "Inbox", "name": name})
        with pytest.raises(OutlookError, match="can't contain"):
            call("outlook_rename_folder", {"folder": "Inbox/x", "name": name})
    with pytest.raises(ValidationError):
        call("outlook_create_category", {"name": "x", "color": "pink"})
    assert rec.calls == []
