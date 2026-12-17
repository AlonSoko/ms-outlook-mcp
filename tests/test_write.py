"""Phase 3 without Outlook: the send gate, argument checks, HTML helpers."""

from __future__ import annotations

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import insert_html_on_top, parse_recipient, text_to_html
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import SEND_ENV, TOOLS, call


class Recorder:
    platform = "fake"

    def __init__(self):
        self.calls = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def create_draft(self, p):
        self.calls.append(("create", p))
        return {"id": "d1"}

    def respond(self, p, how, to):
        self.calls.append((how, p.id, to))
        return {"id": "d2"}

    def send_draft(self, id):
        self.calls.append(("send", id))
        return {"sent": True}

    def discard_draft(self, id):
        self.calls.append(("discard", id))
        return {"discarded": True}


@pytest.fixture
def rec(monkeypatch):
    monkeypatch.delenv(SEND_ENV, raising=False)
    r = Recorder()
    be.use(r, Worker(budget=2, queue_wait=2))
    yield r
    be.worker().stop()


def test_sending_is_off_unless_the_server_allows_it(rec, monkeypatch):
    with pytest.raises(OutlookError, match="Sending is turned off"):
        call("outlook_send_draft", {"id": "d1"})
    assert rec.calls == []
    for off in ("", "0", "no", "false"):
        monkeypatch.setenv(SEND_ENV, off)
        with pytest.raises(OutlookError, match="Sending is turned off"):
            call("outlook_send_draft", {"id": "d1"})
    monkeypatch.setenv(SEND_ENV, "1")
    assert call("outlook_send_draft", {"id": "d1"}) == {"sent": True}
    assert rec.calls == [("send", "d1")]


def test_only_send_draft_can_send():
    # Every other writing tool only makes drafts: none takes a "send" argument.
    for name in ("outlook_create_draft", "outlook_reply", "outlook_forward"):
        assert "send" not in TOOLS[name].params.model_fields


def test_attachments_must_be_existing_files(rec, tmp_path):
    with pytest.raises(OutlookError, match="not a file"):
        call("outlook_create_draft", {"to": ["a@b.c"], "attachments": ["relative.txt"]})
    with pytest.raises(OutlookError, match="not a file"):
        call("outlook_reply", {"id": "m", "attachments": [str(tmp_path)]})
    f = tmp_path / "a.txt"
    f.write_text("x")
    call("outlook_create_draft", {"to": ["a@b.c"], "attachments": [str(f)]})
    assert rec.calls[-1][0] == "create"


def test_reply_forward_pass_how_and_recipients(rec):
    call("outlook_reply", {"id": "m1", "reply_all": True})
    call("outlook_forward", {"id": "m1", "to": ["x@y.z"]})
    assert rec.calls == [("reply_all", "m1", []), ("forward", "m1", ["x@y.z"])]
    with pytest.raises(OutlookError, match="at least one recipient"):
        call("outlook_forward", {"id": "m1", "to": []})


def test_parse_recipient():
    assert parse_recipient("Ben Cohen <ben@x.y>") == ("Ben Cohen", "ben@x.y")
    assert parse_recipient('"Cohen, Ben" <ben@x.y>') == ("Cohen, Ben", "ben@x.y")
    assert parse_recipient(" ben@x.y ") == (None, "ben@x.y")
    assert parse_recipient("Ben") == (None, "Ben")


def test_text_to_html_escapes_and_keeps_lines():
    assert text_to_html("Hi <Ben>,\n\nLine 1\nLine 2\n\n\n") == "<p>Hi &lt;Ben&gt;,</p><p>Line 1<br>Line 2</p>"
    assert text_to_html("a\r\n\r\nb") == "<p>a</p><p>b</p>"


def test_insert_html_on_top():
    assert insert_html_on_top("<html><BODY lang=en><p>old</p></body>", "<p>new</p>") == \
        "<html><BODY lang=en><p>new</p><p>old</p></body>"
    assert insert_html_on_top("<p>old</p>", "<p>new</p>") == "<p>new</p><p>old</p>"
