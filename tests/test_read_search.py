"""Phase 2 without Outlook: search filters, argument checks, attachment paths."""

from __future__ import annotations

import datetime as dt

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import cut, safe_file_name, target_path
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.search import Criteria, dasl, quote, utc
from ms_outlook_mcp.tools import call


def test_dasl_quotes_and_combines():
    assert quote("O'Brien") == "'O''Brien'"
    f = dasl(Criteria(text="budget", unread_only=True))
    assert f.startswith('("urn:schemas:httpmail:subject" LIKE \'%budget%\' OR ')
    assert f.endswith(' AND "urn:schemas:httpmail:read" = 0')
    assert dasl(Criteria()) == ""


def test_dasl_sender_looks_at_name_and_both_addresses():
    f = dasl(Criteria(sender="ana"))
    for prop in ("fromname", "fromemail", "0x5D01001F"):
        assert prop in f


def test_dasl_dates_are_utc():
    when = dt.datetime(2026, 12, 1, 9, 0, tzinfo=dt.timezone(dt.timedelta(hours=2)))
    assert utc(when) == "2026-12-01 07:00"
    assert "'2026-12-01 07:00'" in dasl(Criteria(since=when))


def test_file_names_and_targets(tmp_path):
    assert safe_file_name('a/b\\c:d*?"<>|.txt') == "a_b_c_d______.txt"
    assert safe_file_name(" .. ") == "attachment"
    (tmp_path / "x.txt").write_text("old")
    with pytest.raises(OutlookError, match="already exists"):
        target_path(str(tmp_path), "x.txt", overwrite=False)
    assert target_path(str(tmp_path), "x.txt", overwrite=True) == str(tmp_path / "x.txt")


def test_cut_reports_the_full_length():
    assert cut("abcdef", 4) == {"body": "abcd", "body_length": 6, "truncated": True}
    assert cut(None, 4) == {"body": "", "body_length": 0, "truncated": False}


class Recorder:
    platform = "fake"

    def __init__(self):
        self.calls = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def search_messages(self, criteria, folder, scope, limit, offset, preview):
        self.calls.append((criteria, folder, scope, limit))
        return {"messages": []}

    def save_attachment(self, id, index, directory, overwrite, event=False):
        self.calls.append((id, index, directory, overwrite))
        return {"path": directory}


@pytest.fixture
def rec():
    r = Recorder()
    be.use(r, Worker(budget=2, queue_wait=2))
    yield r
    be.worker().stop()


def test_search_needs_a_criterion_and_ordered_dates(rec):
    with pytest.raises(OutlookError, match="at least one criterion"):
        call("outlook_search_messages", {"folder": "Inbox"})
    with pytest.raises(OutlookError, match="before `until`"):
        call("outlook_search_messages", {"since": "2026-12-02", "until": "2026-12-01"})
    call("outlook_search_messages", {"subject": "x", "since": "2026-12-01", "scope": "store"})
    criteria, folder, scope, limit = rec.calls[-1]
    assert criteria.subject == "x" and criteria.since == dt.datetime(2026, 12, 1)
    assert (folder, scope, limit) == ("Inbox", "store", 25)


def test_save_attachment_needs_an_existing_absolute_folder(rec, tmp_path):
    with pytest.raises(OutlookError, match="not an existing folder"):
        call("outlook_save_attachment", {"id": "1", "index": 1, "directory": "relative/dir"})
    with pytest.raises(OutlookError, match="not an existing folder"):
        call("outlook_save_attachment", {"id": "1", "index": 1, "directory": str(tmp_path / "nope")})
    call("outlook_save_attachment", {"id": "1", "index": 2, "directory": str(tmp_path)})
    assert rec.calls[-1] == ("1", 2, str(tmp_path), False)


def saver(save, subject="Plan"):
    """A backend whose message writes with `save(path)`."""
    from ms_outlook_mcp.backend import win
    b = object.__new__(win.WinBackend)
    b._item = lambda id: type("Message", (), {"Subject": subject, "SaveAs": lambda _s, path, kind: save(path)})()
    return lambda fmt="msg": b.save_message("1", str(b.where), fmt, True), b


def names(folder):
    return sorted(p.name for p in folder.iterdir())


@pytest.mark.parametrize("wrote, error", [("half", RuntimeError), ("", RuntimeError), ("", None)])
def test_the_old_file_stays_when_the_new_one_fails(tmp_path, wrote, error):
    old = tmp_path / "Plan.msg"
    old.write_text("old")

    def write(path):
        assert path == str(old) and not old.exists() and len(names(tmp_path)) == 1  # moved aside
        if wrote:
            old.write_text(wrote)
        if error:
            raise error("The disk is full.")
    save, b = saver(write)
    b.where = tmp_path
    with pytest.raises(error or OutlookError, match="disk is full" if error else "was not written.*as it was"):
        save()
    assert old.read_text() == "old" and names(tmp_path) == ["Plan.msg"]


def test_a_new_file_takes_the_old_ones_place(tmp_path):
    """An HTML file's pictures are in a folder named after it."""
    def write(path):
        folder = tmp_path / "Plan_files"
        folder.mkdir(exist_ok=True)
        for p in (tmp_path / "Plan.html", folder / "image001.png"):
            p.write_text(text)
        assert path == str(tmp_path / "Plan.html")
    save, b = saver(write)
    b.where = tmp_path
    for text in ("one", "two"):
        assert save("html") == {"path": str(tmp_path / "Plan.html"), "size": 3, "format": "html"}
        assert (tmp_path / "Plan.html").read_text() == text and names(tmp_path) == ["Plan.html", "Plan_files"]


def test_a_file_that_cant_be_replaced_is_left_alone(tmp_path, monkeypatch):
    import os
    from ms_outlook_mcp.backend import replacing
    old = tmp_path / "a.pdf"
    old.write_text("old")

    def locked(a, b):
        raise PermissionError(13, "The process cannot access the file")
    with monkeypatch.context() as m:
        m.setattr(os, "rename", locked)
        with pytest.raises(OutlookError, match="as it was. Is it open in another program"), replacing(str(old)):
            raise AssertionError("not reached")
    old.chmod(0o444)
    with pytest.raises(OutlookError, match="read-only"), replacing(str(old)):
        raise AssertionError("not reached")
    old.chmod(0o644)
    (tmp_path / "b.pdf").mkdir()
    with pytest.raises(OutlookError, match="is a folder"), replacing(str(tmp_path / "b.pdf")):
        raise AssertionError("not reached")
    assert old.read_text() == "old" and names(tmp_path) == ["a.pdf", "b.pdf"]
    # The half-written new file is held by something: the old one is not lost.
    monkeypatch.setattr(os, "replace", locked)
    with pytest.raises(OutlookError, match=r"boom.*The file that was there is now .*a \(old \w{6}\)\.pdf"), replacing(str(old)):
        raise RuntimeError("boom")
    assert [p.read_text() for p in tmp_path.glob("a (old*")] == ["old"]


def test_an_old_file_that_stays_behind_is_told(tmp_path, monkeypatch):
    import os
    import time

    def held(path):
        raise PermissionError(13, "in use")
    monkeypatch.setattr(os, "remove", held)
    monkeypatch.setattr(time, "sleep", lambda s: None)
    (tmp_path / "A long enough name.msg").write_text("old")
    save, b = saver(lambda path: (tmp_path / "A long enough name.msg").write_text("new"), "A long enough name")
    b.where = tmp_path
    note = save()["note"]
    assert "could not be deleted, and is now" in note
    old = next(p for p in tmp_path.iterdir() if "(old " in p.name)
    assert str(old) in note and old.read_text() == "old" and len(old.name) == len("A long enough name.msg")
