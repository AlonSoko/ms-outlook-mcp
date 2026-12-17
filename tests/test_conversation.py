"""outlook_get_conversation without Outlook: topics, quotes, thread links."""

from __future__ import annotations

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import new_text, parse_headers, thread_of, topic
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.tools import call


@pytest.mark.parametrize("subject, expected", [
    ("RE: FW: Re[2]: [omcp-probe] hi", "[omcp-probe] hi"),
    ("AW: Antw: SV: budget", "budget"),
    ("Fwd:  Re : x", "x"),
    ("השב: תשובה: דוח", "דוח"),
    ("Reply needed: x", "Reply needed: x"),
    ("Review: plan", "Review: plan"),
    ("", ""),
])
def test_topic_drops_reply_and_forward_prefixes(subject, expected):
    assert topic(subject) == expected


@pytest.mark.parametrize("body, new, cut", [
    ("Sounds good.\r\n\r\nFrom: Ana Ruiz <ana@x.com>\r\nSent: Thursday, 17 December 2026 08:38\r\n"
     "To: Ben\r\nSubject: hi\r\n\r\nold", "Sounds good.", True),
    ("ok\r\n________________________________\r\nFrom: a\r\n", "ok", True),
    ("Yes.\n\n-----Original Message-----\nFrom: x", "Yes.", True),
    ("Fine\n\nOn Mon, 14 Dec 2026, Ana <a@x.com> wrote:\n> old", "Fine", True),
    ("Sure\rFrom: Ana Ruiz <ana@x.com>\rDate: Thursday, 17 December 2026 at 8:38\rTo: Ben\r", "Sure", True),
    ("תודה\n\nמאת: Ana <a@x.com>\nנשלח: יום חמישי 17 דצמבר 2026 08:38\nאל: Ben\nנושא: hi\n", "תודה", True),
    ("Note: this is fine.\nTime: 10:30\nok", "Note: this is fine.\nTime: 10:30\nok", False),
    ("", "", False),
])
def test_new_text_cuts_the_quoted_message(body, new, cut):
    assert new_text(body) == (new, cut)


def test_parse_headers_reads_bare_cr_and_thread_index():
    h = parse_headers("From: a\rThread-Topic: hi\rThread-Index: AQIDBAUGBwgJCgsMDQ4PEBESExQVFhcYGRob\r"
                      "Message-ID: <m2@x>\rIn-Reply-To: <m1@x>\rReferences: <m0@x>\r <m1@x>\r")
    assert h["mid"] == "<m2@x>" and h["irt"] == "<m1@x>" and h["refs"] == ["<m0@x>", "<m1@x>"]
    assert h["topic"] == "hi" and h["index"] == bytes(range(1, 23)).hex()
    assert parse_headers("")["mid"] is None and parse_headers(None)["refs"] == []


def test_thread_of_follows_links_and_keeps_drafts():
    msgs = {
        "a": {"mid": "<1>"},                       # the first message
        "b": {"mid": "<2>", "irt": "<1>"},         # a reply to it
        "c": {"mid": "<3>", "refs": ["<1>", "<2>"]},
        "d": {"mid": "<4>", "irt": "<3>"},         # linked only through c
        "x": {"mid": "<9>", "irt": "<8>"},         # same subject, another thread
        "draft": {},                               # an unsent draft: no headers yet
    }
    assert thread_of("d", msgs) == ["a", "b", "c", "d", "draft"]
    assert thread_of("x", msgs) == ["x", "draft"]
    assert thread_of("draft", msgs) == list(msgs)   # nothing to go by: the topic decides


class Fake:
    platform = "fake"

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def conversation(self, id, limit):
        return {"topic": "hi", "items": [{"id": "3"}, {"id": "1"}, {"id": "2", "deleted": True}, {"id": "5", "deleted": True, "start": True},
                                          {"id": "4", "draft": True}]}

    def get_message(self, id, body, max_chars):
        msgs = {
            "1": {"sent": "2026-12-01T09:00:00+00:00", "body": "Hello\r\n"},
            "2": {"sent": "2026-12-02T09:00:00+00:00", "body": "deleted one"},
            "3": {"sent": "2026-12-03T09:00:00+00:00",
                  "body": "Yes!\r\n\r\nFrom: A <a@x.com>\r\nSent: 1 Dec 2026 09:00\r\nTo: B\r\nSubject: hi\r\nHello",
                  "attachments": [{"name": "a.pdf"}, {"name": "logo.png", "inline": True}]},
            "4": {"sent": None, "received": None, "body": "draft text"},
            "5": {"sent": "2026-12-02T10:00:00+00:00", "body": "asked about, in Deleted Items"},
        }
        m = dict(msgs[id], id=id, subject="hi")
        if body == "none":
            m.pop("body")
        return m


@pytest.fixture
def fake():
    be.use(Fake(), Worker(budget=2, queue_wait=2))
    yield
    be.worker().stop()


def test_conversation_oldest_first_without_quotes_or_deleted(fake):
    r = call("outlook_get_conversation", {"id": "3"})
    assert [m["id"] for m in r["messages"]] == ["1", "5", "3", "4"]   # the one asked about stays; the draft last
    assert r["in_deleted_items"] == 1
    m3 = r["messages"][2]
    assert m3["body"] == "Yes!" and m3["quoted_removed"] and m3["attachments"] == ["a.pdf"]
    assert r["messages"][3]["draft"] is True


def test_conversation_options(fake):
    r = call("outlook_get_conversation", {"id": "3", "include_deleted": True, "body": "full", "limit": 2})
    assert [m["id"] for m in r["messages"]] == ["3", "4"] and r["older_left_out"] == 3
    assert "From: A" in r["messages"][0]["body"]
    r = call("outlook_get_conversation", {"id": "3", "body": "none"})
    assert "body" not in r["messages"][0]
