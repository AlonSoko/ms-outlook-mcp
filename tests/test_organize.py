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
                             {"id": "boom", "error": "Outlook reported: RuntimeError: COM said no"}]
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


class Mailbox:
    """Messages by id; records what was moved or deleted."""

    def __init__(self):
        self.changed = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def get_message(self, id, body, max_chars):
        if id == "gone":
            raise OutlookError("No message with that id.")
        return {"subject": f"s{id}", "from": {"name": "Ana", "email": "ana@example.com"},
                "received": "2026-12-18T09:00:00", "folder": "Inbox", "body": "x"}

    def move_messages(self, ids, folder):
        self.changed.append(("move", ids, folder))
        return {"done": len(ids)}

    def delete_messages(self, ids):
        self.changed.append(("delete", ids))
        return {"done": len(ids)}


@pytest.fixture
def box(monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_CONFIRM_OVER", raising=False)
    b = Mailbox()
    be.use(b, Worker(budget=2, queue_wait=2))
    yield b
    be.worker().stop()


def test_dry_run_lists_and_changes_nothing(box):
    out = call("outlook_delete_messages", {"ids": ["1", "gone", "1"], "dry_run": True})
    assert out["count"] == 2 and out["would"] == "move to Deleted Items" and box.changed == []
    assert out["results"] == [{"id": "1", "subject": "s1", "from": "ana@example.com",
                               "received": "2026-12-18T09:00:00", "folder": "Inbox"}]
    assert out["failed"][0]["id"] == "gone" and "to_go_ahead" not in out
    many = call("outlook_move_messages", {"ids": [str(i) for i in range(11)], "folder": "Inbox/Old",
                                          "dry_run": True})
    assert "confirmed_count 11" in many["to_go_ahead"] and many["folder"] == "Inbox/Old"


def test_more_than_ten_need_the_count(box):
    ten = [str(i) for i in range(10)]
    call("outlook_delete_messages", {"ids": ten + ["0"]})          # duplicates do not count
    assert box.changed == [("delete", ten)]
    eleven = ten + ["10"]
    for tool, extra in (("outlook_delete_messages", {}), ("outlook_move_messages", {"folder": "X"})):
        with pytest.raises(OutlookError, match="Nothing was changed") as e:
            call(tool, {"ids": eleven, **extra})
        assert "confirmed_count 11" in str(e.value)
        with pytest.raises(OutlookError, match=r"\(confirmed_count is 12\)"):
            call(tool, {"ids": eleven, "confirmed_count": 12, **extra})
        call(tool, {"ids": eleven, "confirmed_count": 11, **extra})
    assert box.changed[1:] == [("delete", eleven), ("move", eleven, "X")]


def test_threshold_setting(box, monkeypatch):
    monkeypatch.setenv("OUTLOOK_MCP_CONFIRM_OVER", "0")
    with pytest.raises(OutlookError, match="more than 0 at once"):
        call("outlook_delete_messages", {"ids": ["1"]})
    monkeypatch.setenv("OUTLOOK_MCP_CONFIRM_OVER", "100")
    call("outlook_delete_messages", {"ids": [str(i) for i in range(100)]})
    monkeypatch.setenv("OUTLOOK_MCP_CONFIRM_OVER", "lots")
    with pytest.raises(OutlookError, match="whole number"):
        call("outlook_delete_messages", {"ids": ["1"]})


def test_small_tools_check_their_arguments(rec, tmp_path):
    with pytest.raises(OutlookError, match="Nothing to change"):
        call("outlook_update_category", {"name": "x"})
    with pytest.raises(OutlookError, match="Nothing to change"):
        call("outlook_update_rule", {"name": "x"})
    with pytest.raises(OutlookError, match="not an existing folder"):
        call("outlook_save_message", {"id": "1", "directory": str(tmp_path / "nope")})
    call("outlook_update_rule", {"name": "x", "delete": False})
    call("outlook_save_message", {"id": "1", "directory": str(tmp_path), "format": "txt"})
    assert rec.calls[-1] == ("save_message", "1", str(tmp_path), "txt", False)


def test_printed_header():
    from ms_outlook_mcp.backend import printable_html, printable_text
    m = {"from": {"name": "Ana", "email": "ana@x.com"}, "sent": "2026-12-18T09:00:00",
         "to": [{"name": None, "email": "ben@x.com"}], "cc": [], "subject": "a < b",
         "attachments": [{"name": "r.pdf"}, {"name": "logo.png", "inline": True}]}
    assert printable_text(m, "Hi") == ("From: Ana <ana@x.com>\nSent: 2026-12-18 09:00:00\nTo: ben@x.com\n"
                                       "Subject: a < b\nAttachments: r.pdf\n\nHi")
    page = printable_html(m, "<html><head><style>p{x:1}</style></head><body><p>Hi</p></body></html>")
    assert "<b>Subject:</b> a &lt; b" in page and "<style>p{x:1}</style>" in page and page.endswith("<p>Hi</p></body></html>")
