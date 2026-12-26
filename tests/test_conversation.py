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
    ("Yes.\n\n---------- Forwarded message ---------\nVon: Ana <ana@x.com>\nDate: x", "Yes.", True),
    ("Ja\n\nVon: Ruiz, Ana\nGesendet: Donnerstag, 17. Dezember 2026 08:38\nAn: Ben\nBetreff: hi", "Ja", True),
    ("Joo\n\nLähettäjä: Ana [mailto:ana@x.com]\nAika: 17.12.2026 8.38\nKenelle: Ben\nAihe: hi", "Joo", True),
    ("תודה\n\n-----הודעה מקורית-----\n\u200fמאת: Ana\nx", "תודה", True),
    ("תודה\n\n\u200fמאת:\u200f Ana Ruiz\n\u200fנשלח: יום חמישי 17 דצמבר 2026 08:38\n\u200fאל: Ben\n\u200fנושא: hi", "תודה", True),
    ("好\n\n发件人： Ana\n发送时间： 2026年12月17日 8:38\n收件人： Ben\n主题： hi", "好", True),
    ("Ок\n\n-----Непозната дума-----\nОт: Ана\nИзпратено: x", "Ок", True),  # Outlook's line, a word not in the list
    ("OK\n\nFrom: Ana Ruiz\nSent: Thursday, December 17, 2026 8:38 AM\nTo: " + ";\n".join(f"Person {n}, A" for n in range(30))
     + "\nCc: Dan <dan@x.com>;\n Eli Levi\nSubject: hi", "OK", True),
    ("Thanks\n\nBegin forwarded message:\n\nFrom: Ana <a@x.com>\nSubject: hi\nDate: 17 December 2026 at 8:38\nTo: Ben", "Thanks", True),
    ("OK\n\nFrom: Ana Ruiz\nSent: 12/17/26 8:38 AM\nTo: Ben\nSubject: hi", "OK", True),
    ("OK\n\nFrom: Ana Ruiz\nTo: Ben\nDate: 17 December, 8:38\nSubject:", "OK", True),
    ("OK\n\n**From:** Ana\n**Sent:** Thursday, December 17, 2026 8:38 AM\n**To:** Ben; Dan;\n Chen Wei; Eli\n**Subject:** hi", "OK", True),
    ("Oui\n\n-----Message d\u2019origine-----\nx", "Oui", True),
    ("D'accord\n\nDe\u00a0: Ana Ruiz\nEnvoyé\u00a0: 17 décembre 2026 8 h 38\nÀ\u00a0: Ben\nObjet\u00a0: hi", "D'accord", True),
    ("Thanks\n\n-------- Original Message --------\nSubject: Re: plan\nDate: Thu, 17 Dec 2026 08:38:00 +0200\n"
     "From: Ana <ana@x.com>\nTo: Ben\n\nx", "Thanks", True),  # Thunderbird
    ("Da\n________________________________\nExpeditor: Ana Ruiz\nx", "Da", True),
    ("ตกลง\n\nผู้ส่ง: Ana\nส่งเมื่อ: 17 ธันวาคม 2026 08:38\nถึง: Ben\nเรื่อง: hi", "ตกลง", True),
    ("", "", False),
    # The message's own text, not a quote:
    *((x, x, False) for x in (
        "Let's meet.\nDate: 17 December 2026\nTime: 10:30\nPlace: Room 2\nSee you",
        "Contact: ben@x.com\nPhone: 555 0100\nHours: 9:00 to 17:00\nBye",
        "Hi\n--- Notes ---\nBuy milk",
        "See you there.\nOrganizer: Ben <ben@x.com>\nWhen: 17 Dec 10:30\nWhere: Room 2",
        "See you there.\nOrganizer: ben@x.com\nWhen: 17 Dec 2026 10:30\nWhere: Room 2\nAgenda: budget",
        "See you.\n-----Agenda-----\nTime: 10:30\nRoom: 2\nHost: Ben\nTopic: budget 2026",
        "Join us\n________________________________\nMeeting ID: 123 456\nPasscode: 2026",
        "Flight\nFrom: Tel Aviv\nDate: 17 Dec 2026 10:30\nTo: Paris\nConfirmed",
        "Rates\nFrom: 17 Dec\nTo: 24 Dec\nPrice: 1,200 for 2026",
        "Flight details\nFrom: Tel Aviv\nTo: Paris\nDate: 17 Dec 2026 10:30\nConfirmed",
        "Hi\n-- Route --\nFrom: A\nTo: B\nSeat: 12",
        "Hi Ana,\nCan you check this before I send it?\n\nFrom: Ben Cohen\nTo: Dana Levi\nSubject: Our offer\n\nDear Dana, 500.\n\nIs it right?",
        "TO: All staff\nFROM: Ben Cohen\nDATE: 12/17/26\nSUBJECT: Office closed Friday\n\nThe office is closed.",
        "Cześć,\nOd: poniedziałek\nDo: środa\nTemat: szkolenie\nPotwierdź",
        "From: John Smith <john@example.com>\nSubject: Prices\n\nMessage Body:\nHello, how much is it?",
        "Hi Dana,\nFrom: 10:00\nTo: 11:00\nSubject: Math\nRoom: 5",
        "On Tuesday you wrote:\n> can we meet?\nYes, at 10.",
        "Hi\n-- Route --\nFrom: A\nTo: B\nCost: 1.25 in 2026\nSeat: 12",
        "Hi\n--- People ---\nHost: Ben <ben@x.com>\nRoom: 2",
        "Hi\n-------- Agenda --------\nTime: 10:30\nRoom: 2\nHost: Ben",
        "Join us\n________________________________\nMicrosoft Teams meeting\nMeeting ID: 123 456",
        "From: the whole team\nThank you!",
    )),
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

    def conversation(self, id, limit, with_deleted=False):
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


def test_conversation_goes_by_when_mail_came_in(fake, monkeypatch):
    """The last one's sender has a clock that is years off."""
    came = {"1": "2026-12-01T09:01:00+00:00", "2": None, "3": "2026-12-03T09:01:00+00:00", "4": None, "5": "2026-12-02T10:01:00+00:00"}
    plain = Fake.get_message
    monkeypatch.setattr(Fake, "get_message", lambda self, id, body, n: {**plain(self, id, body, n), "received": came[id], **({"sent": "2001-01-01T00:00:00+00:00"} if id == "3" else {})})
    r = call("outlook_get_conversation", {"id": "5", "limit": 3})
    assert [m["id"] for m in r["messages"]] == ["5", "3", "4"]


def test_conversation_options(fake):
    r = call("outlook_get_conversation", {"id": "3", "include_deleted": True, "body": "full", "limit": 3})
    assert [m["id"] for m in r["messages"]] == ["5", "3", "4"] and r["older_left_out"] == 2
    assert "From: A" in r["messages"][1]["body"]
    r = call("outlook_get_conversation", {"id": "3", "body": "none"})
    assert "body" not in r["messages"][0]
