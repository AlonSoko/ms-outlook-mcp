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

    def search_messages(self, criteria, folder, scope, limit):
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
