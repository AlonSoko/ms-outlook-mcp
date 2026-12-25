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
    for name in ("outlook_create_draft", "outlook_reply", "outlook_forward", "outlook_update_draft"):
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
    P = "<p class=MsoNormal>"
    E = "<p class=MsoNormal>&nbsp;</p>"   # Outlook's blank line between paragraphs
    assert text_to_html("Hi <Ben>,\n\nLine 1\nLine 2\n\n\n") == f"{P}Hi &lt;Ben&gt;,</p>{E}{P}Line 1<br>Line 2</p>"
    assert text_to_html("a\r\n\r\nb") == f"{P}a</p>{E}{P}b</p>"
    assert text_to_html("one") == f"{P}one</p>"


def test_insert_html_on_top():
    assert insert_html_on_top("<html><BODY lang=en><p>old</p></body>", "<p>new</p>") == \
        "<html><BODY lang=en><p>new</p><p>old</p></body>"
    assert insert_html_on_top("<p>old</p>", "<p>new</p>") == "<p>new</p><p>old</p>"


# -- outlook_update_draft --------------------------------------------------------

from ms_outlook_mcp.backend import edit_html_text  # noqa: E402
from ms_outlook_mcp.tools import TextEdit  # noqa: E402


def E(find, replace, every=False, **kw):
    return TextEdit(find=find, replace=replace, every=every, **kw)


DOC = ("<html><head><style>p.Mso {font: Calibri} Thanks</style></head>"
       "<body lang=EN><p class=MsoNormal>Hi Ana,<o:p></o:p></p>"
       "<p class=MsoNormal>Thanks for the report.\r\nWe meet on&nbsp;Monday at 10.</p>"
       "<p>Caf&eacute; &amp; cake &#8211; Ben&#39;s treat</p>"
       "<div style='border-top:solid'><b>From:</b> Ana<br><b>Subject:</b> Thanks</div></body></html>")


def test_edits_change_text_and_keep_the_rest():
    out, counts = edit_html_text(DOC, [E("on Monday at 10", "on Tuesday at 11")])
    assert counts == [1]
    assert "on Tuesday at 11" in out and "Monday" not in out
    assert out.replace("on Tuesday at 11", "") == DOC.replace("on&nbsp;Monday at 10", "")


def test_spacing_in_find_matches_wrapped_lines():
    out, _ = edit_html_text(DOC, [E("report. We meet", "report. Let's meet")])
    assert "report. Let&#x27;s meet" in out or "report. Let's meet" in out


def test_entities_in_the_document_match_plain_characters():
    out, _ = edit_html_text(DOC, [E("Café & cake – Ben's treat", "Tea <3")])
    assert "<p>Tea &lt;3</p>" in out


def test_text_inside_tags_or_the_head_is_never_changed():
    with pytest.raises(OutlookError, match="appears 2 times"):
        edit_html_text(DOC, [E("Thanks", "Thank you")])   # body twice; <style> and tags not counted
    out, counts = edit_html_text(DOC, [E("Thanks", "Thank you", every=True)])
    assert counts == [2] and "Calibri} Thanks</style>" in out
    with pytest.raises(OutlookError, match="not in the draft"):
        edit_html_text(DOC, [E("solid", "dashed")])          # only in an attribute
    with pytest.raises(OutlookError, match="not in the draft"):
        edit_html_text(DOC, [E("From: Ana", "From: Ben")])   # runs across </b>


QUOTES = {
    "outlook": "<div><div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'><p class=MsoNormal><b>From:</b> Ana<o:p></o:p></p></div></div><p>{}</p>",
    "outlook, no element known": "<div style='border-top:1px'><p><b>From:</b> Ana &lt;ana@example.com&gt;<br><b>Sent:</b> Thursday, December 17, 2026 8:38 AM<br>"
                                 "<b>To:</b> Ben<br><b>Subject:</b> Plan</p></div><p>{}</p>",
    "hebrew": "<div><p dir=RTL><b>מאת:</b> דנה<br><b>נשלח:</b> יום חמישי 17 דצמבר 2026 08:38<br><b>אל:</b> בן<br><b>נושא:</b> תוכנית</p></div><p>{}</p>",
    "web": '<div id="appendonsend"></div><hr><div id="divRplyFwdMsg" dir="ltr"><b>From:</b> Ana</div><div>{}</div>',
    "gmail": '<div class="gmail_quote gmail_quote_container"><div dir="ltr" class="gmail_attr">On Thu, Dec 17, 2026 at 8:38\u202fAM Ana &lt;<a href="mailto:a">a</a>&gt; wrote:<br></div>'
             "<blockquote>{}</blockquote></div>",
    "apple": '<div><br><blockquote type="cite"><div>On 17 Dec 2026, at 8:38, Ana wrote:</div>{}</blockquote></div>',
    "plain text": "<p>-----Original Message-----<br>From: Ana<br>Sent: x</p><p>{}</p>",
}


@pytest.mark.parametrize("kind", QUOTES)
def test_edits_leave_the_quoted_message_as_it_was(kind):
    doc = "<html><body><p>The price is 500.</p>" + QUOTES[kind].replace("{}", "The price is 400, not 500.") + "</body></html>"
    out, counts = edit_html_text(doc, [E("500", "600")])
    assert counts == [1] and out == doc.replace("500", "600", 1)
    assert edit_html_text(doc, [E("500", "600", every=True)]) == (out, [1])
    with pytest.raises(OutlookError, match=r"only in the quoted earlier message.*it starts at '\S"):
        edit_html_text(doc, [E("400", "300")])
    assert edit_html_text(doc, [E("400", "300", quoted=True)])[0] == doc.replace("400", "300")


LINE = "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'><p>{}</p></div>"


@pytest.mark.parametrize("before, after", [
    ('<blockquote type="cite"><p>They wrote 400.</p><blockquote type="cite">400</blockquote></blockquote>', ""),     # a reply below the quote
    ('<div>On 17/12/2026 8:38, Ana wrote:</div><blockquote type="cite">400</blockquote>', '<blockquote type="cite">400</blockquote><p>Ben</p>'),
    (LINE.format("&nbsp;"), ""),                                     # the headers of a forwarded message, deleted
    ('<p>Hi</p><div id="appendonsend"></div>', ""),                  # Outlook on the web leaves it in new messages
    ('<div id="divRplyFwdMsg"></div>', ""),
])
def test_text_after_a_quote_is_the_users_own(before, after):
    doc = f"<html><body>{before}<p>The price is 500.</p>{after}</body></html>"
    assert edit_html_text(doc, [E("500", "600")]) == (doc.replace("500", "600"), [1])
    if "400" in before:
        with pytest.raises(OutlookError, match="only in the quoted earlier message"):
            edit_html_text(doc, [E("400", "300", every=True)])


@pytest.mark.parametrize("line", [
    "<div style=\"font-family:'Calibri';border:none;border-top:solid #E1E1E1 1.0pt\">",
    "<div style='font-family:\"Calibri\";border:none;border-top:solid #B5C4DF 1.0pt'>",
    '<div id="mail-editor-reference-message-container">',      # Outlook for Mac
])
def test_outlooks_line_is_found_after_a_font_and_markers(line):
    head = "L\u00e4hett\u00e4j\u00e4: Ana<br>L\u00e4hetetty: torstai<br>Aihe: x"
    doc = f"<!DOCTYPE html><body><p>500</p>{line}<![if !supportLists]><p>{head}</p><![endif]></div><p>500</p></body>"
    assert edit_html_text(doc, [E("500", "600")])[0] == doc.replace("500", "600", 1)


def test_the_headers_below_outlooks_line_may_be_in_any_language():
    doc = "<p>500</p>" + LINE.format("Lähettäjä: Ana<br>Lähetetty: torstai<br>Aihe: x") + "<p>500</p>"
    assert edit_html_text(doc, [E("500", "600")])[0] == doc.replace("500", "600", 1)


def test_edits_reach_all_of_a_message_with_no_quote():
    doc = "<body><p>Hi</p><!-- From: x --><p>From: 10:00<br>To: 11:00<br>Subject: Maths<br>Room: 5</p><div style='border-top:solid red 1pt'>See you</div></body>"
    assert edit_html_text(doc, [E("See you", "Bye")])[1] == [1]


def test_edits_are_all_or_none(rec):
    with pytest.raises(OutlookError, match="not in the draft"):
        edit_html_text(DOC, [E("Hi Ana", "Hello Ana"), E("nowhere", "x")])


def test_update_draft_checks_its_arguments(rec, tmp_path):
    rec.update_draft = lambda p: rec.calls.append(("update", p)) or {"id": p.id}
    with pytest.raises(OutlookError, match="Nothing to change"):
        call("outlook_update_draft", {"id": "d1"})
    with pytest.raises(OutlookError, match="not both"):
        call("outlook_update_draft", {"id": "d1", "body": "x", "edits": [{"find": "a", "replace": "b"}]})
    with pytest.raises(OutlookError, match="empty"):
        call("outlook_update_draft", {"id": "d1", "edits": [{"find": "  ", "replace": "b"}]})
    with pytest.raises(OutlookError, match="not a file"):
        call("outlook_update_draft", {"id": "d1", "attach": ["rel.txt"]})
    assert rec.calls == []
    call("outlook_update_draft", {"id": "d1", "to": []})       # clearing To is a change
    assert rec.calls[-1][1].to == [] and rec.calls[-1][1].cc is None


# -- delayed delivery, receipts, sensitivity ---------------------------------------

def test_send_options_are_checked(rec):
    import datetime as dt
    rec.update_draft = lambda p: rec.calls.append(("update", p)) or {"id": p.id}
    past = (dt.datetime.now() - dt.timedelta(minutes=5)).isoformat(timespec="minutes")
    soon = (dt.datetime.now() + dt.timedelta(hours=2)).isoformat(timespec="minutes")
    with pytest.raises(OutlookError, match="not in the future"):
        call("outlook_create_draft", {"to": ["a@b.c"], "send_at": past})
    with pytest.raises(OutlookError, match="not in the future"):
        call("outlook_update_draft", {"id": "d1", "send_at": "2020-01-01T09:00:00+00:00"})
    with pytest.raises(OutlookError, match="not both"):
        call("outlook_update_draft", {"id": "d1", "send_at": soon, "cancel_delay": True})
    with pytest.raises(Exception, match="sensitivity"):
        call("outlook_create_draft", {"to": ["a@b.c"], "sensitivity": "secret"})
    assert rec.calls == []
    call("outlook_create_draft", {"to": ["a@b.c"], "send_at": soon, "read_receipt": True,
                                  "delivery_receipt": False, "sensitivity": "confidential"})
    p = rec.calls[-1][1]
    assert p.read_receipt is True and p.delivery_receipt is False and p.sensitivity == "confidential"
    for change in ({"cancel_delay": True}, {"read_receipt": False}, {"sensitivity": "normal"}):
        call("outlook_update_draft", {"id": "d1", **change})   # each is a change on its own
    assert len(rec.calls) == 4


def test_the_mac_refuses_send_options_before_changing_anything():
    from types import SimpleNamespace as NS
    from ms_outlook_mcp.backend.mac import MacBackend
    with pytest.raises(OutlookError, match="send_at, sensitivity aren't possible on the Mac"):
        MacBackend._no_options(NS(send_at=1, read_receipt=None, delivery_receipt=None, sensitivity="private"))
    with pytest.raises(OutlookError, match="cancel_delay isn't possible"):
        MacBackend._no_options(NS(send_at=None, read_receipt=None, delivery_receipt=None,
                                  sensitivity=None, cancel_delay=True))
    MacBackend._no_options(NS(send_at=None, read_receipt=None, delivery_receipt=None, sensitivity=None))


# -- right to left, signatures, instructions ------------------------------------

from ms_outlook_mcp.backend import add_below, body_of, right_to_left  # noqa: E402


@pytest.mark.parametrize("text, rtl", [
    ("שלום Ana", True), ("Hi אנה", False), ("مرحبا", True), ("  «שלום»", True),
    ("123 שלום", True), ("123", False), ("", False),
])
def test_right_to_left_goes_by_the_first_letter_with_a_direction(text, rtl):
    assert right_to_left(text) is rtl


def test_text_to_html_sets_each_paragraph_its_direction():
    html = text_to_html("שלום Ana,\nמה שלומך?\n\nThanks,\nBen")
    assert html == ('<p class=MsoNormal dir="rtl" style="direction:rtl;text-align:right">שלום Ana,<br>מה שלומך?</p>'
                    "<p class=MsoNormal>&nbsp;</p><p class=MsoNormal>Thanks,<br>Ben</p>")


def test_body_of_and_add_below():
    doc = "<html><head><style>x</style></head><body lang=EN><p>a</p></body></html>"
    assert body_of(doc) == "<p>a</p>" and body_of("<p>b</p>") == "<p>b</p>"
    assert add_below(doc, "<p>sig</p>") == doc.replace("</body>", "<p>sig</p></body>")
    assert add_below("<p>a</p>", "<p>s</p>") == "<p>a</p><p>s</p>"


def test_signature_is_offered_where_mail_is_written():
    for name in ("outlook_create_draft", "outlook_reply", "outlook_forward"):
        assert "signature" in TOOLS[name].params.model_fields


def test_instructions_name_only_real_tools():
    import re
    from ms_outlook_mcp.server import INSTRUCTIONS
    named = set(re.findall(r"outlook_[a-z_]+", INSTRUCTIONS))
    assert named and named <= set(TOOLS)
    assert {"outlook_get_conversation", "outlook_update_draft"} <= named


def test_with_body_keeps_outlooks_styles():
    from ms_outlook_mcp.backend import with_body
    doc = "<html><head><style>p.MsoNormal{font-family:Aptos}</style></head><body lang=EN-US><p class=MsoNormal><o:p>&nbsp;</o:p></p></body></html>"
    assert with_body(doc, "<p>x</p>") == ("<html><head><style>p.MsoNormal{font-family:Aptos}</style></head>"
                                          "<body lang=EN-US><p>x</p></body></html>")
    assert with_body("", "<p>x</p>") == "<p>x</p>"


def test_text_to_html_inline_for_the_mac():
    html = text_to_html("שלום\n\nHi", inline=True)
    assert html == ('<p class=MsoNormal dir="rtl" style="margin:0;direction:rtl;text-align:right;'
                    'font-family:Arial,sans-serif">שלום</p>'
                    '<p class=MsoNormal style="margin:0">&nbsp;</p>'
                    '<p class=MsoNormal style="margin:0">Hi</p>')
