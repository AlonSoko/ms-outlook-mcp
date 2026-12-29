"""Everyday mistakes, without Outlook: a new text in a draft keeps the signature
and the quoted message, a default signature that adds nothing is said, an
invitation is forwarded with text, find_time with no calendar to look in, and a
date alone as an end."""

from __future__ import annotations

import datetime as dt
import re
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import EMPTY_LINE, as_signature, body_of, has_signature, rewrite, signature_added, text_to_html
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import TOOLS, UpdateDraft, call

NEW = text_to_html("New text\n\nmore")
BLANK = "<p class=MsoNormal><o:p>&nbsp;</o:p></p>"
SIG = "<p class=MsoNormal>Regards,<br>Ana <b>Test</b></p>"
# As classic Outlook writes them: its own signature, and the message a reply quotes,
# which has its sender's signature.
AUTO = ("<p class=MsoNormal><a name=\"_MailAutoSig\"><span style='mso-no-proof:yes'>Regards<o:p></o:p></span></a></p>"
        "<p class=MsoNormal><span style='mso-bookmark:_MailAutoSig'>Ana<o:p></o:p></span></p>")
QUOTE = ("<div><div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'><p class=MsoNormal><b>"
         "<span style='font-size:11.0pt'>From:</span></b><span> Ben &lt;ben@example.com&gt;<br><b>Sent:</b> Monday, "
         "December 21, 2026 9:00 AM<br><b>To:</b> Ana<br><b>Subject:</b> Plan</span></p></div></div>"
         "<p class=MsoNormal>Old words <a name=\"_MailAutoSig\">Ben's own</a></p>")
MAC_QUOTE = ('<span id="OLK_SRC_BODY_SECTION"><div style="BORDER-TOP: #b5c4df 1pt solid"><span style="font-weight:bold">From: </span>'
             ' Ben &lt;ben@example.com&gt;<br><span>Date: </span> Monday, 21 December 2026 at 10:47<br><span>To: </span> Ana<br>'
             '<span>Subject: </span> Plan<br></div><div>Old words</div></span>')


def P(text):
    return f"<p class=MsoNormal>{text}<o:p></o:p></p>"


def doc(body):
    return f"<html><head><style>p.MsoNormal {{}}</style></head><body lang=EN-US>{body}</body></html>"


def words(body, new=NEW, signatures=(), reply=False):
    out, kept, _ = rewrite(doc(body), new, signatures, reply)
    assert out.startswith("<html><head><style>p.MsoNormal {}</style></head><body lang=EN-US>") and out.endswith("</body></html>")
    return body_of(out), kept


# -- a new text ------------------------------------------------------------------

def test_the_whole_text_goes_when_there_is_nothing_else():
    assert words(P("Old text")) == (NEW, [])


@pytest.mark.parametrize("body, stays, kept", [
    (P("Hi") + P("Old") + EMPTY_LINE + as_signature(SIG), EMPTY_LINE + as_signature(SIG), ["signature"]),
    (P("Old") + BLANK + AUTO, BLANK + AUTO, ["signature"]),
    (P("Old") + BLANK + QUOTE, BLANK + QUOTE, ["quoted message"]),
    (P("Old") + BLANK + AUTO + BLANK + QUOTE, BLANK + AUTO + BLANK + QUOTE, ["signature", "quoted message"]),
    (P("Old") + as_signature(SIG) + MAC_QUOTE, as_signature(SIG) + MAC_QUOTE, ["signature", "quoted message"]),
    (BLANK + QUOTE, BLANK + QUOTE, ["quoted message"]),  # nothing written yet
    ("Old<br>words" + EMPTY_LINE + as_signature(SIG), EMPTY_LINE + as_signature(SIG), ["signature"]),
])
def test_the_signature_and_the_quoted_message_stay(body, stays, kept):
    assert words(body) == (NEW + stays, kept)


def test_the_element_around_it_all_stays_whole():
    """Outlook has a message in one <div>: it must still open and close."""
    top = "<div class=WordSection1>"
    out, _ = words(top + P("Hi") + BLANK + P("Old") + BLANK + AUTO + BLANK + QUOTE + "</div>")
    assert out == NEW + top + BLANK + AUTO + BLANK + QUOTE + "</div>"


@pytest.mark.parametrize("old", [
    "<table><tr><td>a</td><td>&nbsp;</td></tr></table>", "<ul><li>Old</li><li></li></ul>",
    "<p class=MsoNormal><img src='cid:1'></p>", "<p class=MsoNormal>Old<br></p>", "<p>Old<p>words",
    "<p class=MsoNormal><![if !vml]><img src='cid:1'><![endif]></p>", "<p>Old <span><b>words</b></span>&nbsp;</p>"])
def test_nothing_of_the_old_text_is_left(old):
    assert words(P("Hi") + old + EMPTY_LINE + as_signature(SIG)) == (NEW + EMPTY_LINE + as_signature(SIG), ["signature"])


def test_a_signature_without_a_mark_is_known_by_its_text():
    body = P("Old") + P("Regards,") + P("Ana&nbsp;Test") + BLANK + QUOTE
    asked = []
    out, kept = words(body, signatures=lambda: asked.append(1) or ["<p>Ana Test</p>", SIG, "<img src=x>", ""])
    assert out == NEW + P("Regards,") + P("Ana&nbsp;Test") + BLANK + QUOTE and kept == ["signature", "quoted message"]
    assert words(body)[0] == NEW + BLANK + QUOTE  # Outlook has no such signature: the user's own words
    # only the end of the user's text is one, and Outlook is not asked when there is a mark
    assert words(P("Regards,") + P("Ana Test") + P("PS"), signatures=[SIG]) == (NEW, [])
    words(P("Old") + as_signature(SIG), signatures=lambda: pytest.fail("asked"))
    assert asked == [1]


LOGO = "<table><tr><td><img src='cid:1'></td><td>Ana Test<br><a href='https://example.com'>Example</a></td></tr></table>"


def test_a_signature_in_the_new_text_is_not_there_twice():
    """The draft's stays: it has the pictures and links."""
    new, signed = text_to_html("New"), text_to_html("New\n\nAna Test\nExample")
    for sig in (EMPTY_LINE + as_signature(LOGO), EMPTY_LINE + LOGO):
        assert words(P("Old") + sig, signed, [LOGO]) == (new + sig, ["signature"])
        assert words(P("Old") + sig + BLANK + QUOTE, signed, [LOGO]) == (new + sig + BLANK + QUOTE, ["signature", "quoted message"])
    # text right below it, with only a line break between them
    assert words(P("Old") + AUTO + "\r\n\r\nOld PS<br>", text_to_html("New\n\nRegards\nAna")) == (
        new + AUTO + "\r\n\r\n<br>", ["signature"])
    # words that only look like it
    assert words(P("Old") + as_signature(SIG), text_to_html("Ask Ana Test"))[0] == text_to_html("Ask Ana Test") + as_signature(SIG)


def test_a_quoted_message_in_the_new_text_is_not_there_twice():
    assert words(P("Old") + BLANK + QUOTE, P("New") + QUOTE) == (P("New") + BLANK + QUOTE, ["quoted message"])
    # as plain text: the draft's has the formatting
    text = "New\n\n-----Original Message-----\nFrom: Ben\nSent: Monday\nTo: Ana\nSubject: Plan\n\nOld words"
    quote = ("<div><p>-----Original Message-----</p><p><b>From:</b> Ben<br><b>Sent:</b> Monday<br><b>To:</b> Ana<br><b>Subject:</b> Plan</p>"
             "<p>Old <i>words</i> <img src='cid:9'></p><p>And more</p></div>")
    assert words(P("Old") + BLANK + quote, text_to_html(text), reply=True) == (text_to_html("New") + BLANK + quote, ["quoted message"])
    # the whole body, as outlook_get_message gives it, with other words on top
    text = ("New\n\nRegards,\nAna Test\n\nFrom: Ben <ben@example.com>\nSent: Monday, December 21, 2026 9:00 AM\nTo: Ana\n"
            "Subject: Plan\n\nOld words, some changed")
    draft = "<div class=WordSection1>" + P("Old") + as_signature(SIG) + BLANK + QUOTE + "</div>"
    out, kept = words(draft, text_to_html(text))
    assert (out, kept) == (text_to_html("New") + draft.replace(P("Old"), ""), ["signature", "quoted message"])
    assert "was left out" in rewrite(doc(draft), text_to_html(text))[2]
    assert rewrite(doc(draft), text_to_html(text.replace(", some changed", " Ben's own")))[2] is None
    apple = "<blockquote type=\"cite\"><div>On 21 Dec 2026, at 9:00, Ben wrote:</div><div>Old words</div></blockquote>"
    assert words(P("Old") + apple + "<ul><li>Old</li><li>below</li><li>it</li></ul>", P("New") + apple) == (P("New") + apple, ["quoted message"])
    boxed = words(P("Old") + BLANK + QUOTE, "<div>" + P("New") + QUOTE + "</div>")[0]
    assert boxed.count("<div") == boxed.count("</div") and boxed.count("Subject:") == 1


def cited(who, *lines):
    return f'<blockquote type="cite"><div>On 21 Dec 2026, at 9:00, {who} wrote:</div>' + "".join(f"<div>{x}</div>" for x in lines) + "</blockquote>"


def test_a_quoted_message_with_changes_does_not_change_the_drafts():
    ben, own = cited("Ben", "One", "Two", "Three"), cited("Ben", "One", "Two", "[...]")
    chen, kept = cited("Chen", "Four"), ["quoted message"]
    for body, new, out in ((P("Old") + ben, own, ben), (P("Old") + ben + chen, own, ben + chen), (P("Old") + ben + chen, own + chen, ben + chen),
                           (ben + P("Old"), own, None)):
        assert words(body, P("New") + new) == (P("New") + out if out else ben + P("New"), kept)
        assert "was left out" in rewrite(doc(body), P("New") + new)[2]
    assert words(P("Old") + ben + as_signature(SIG), P("New") + own + SIG) == (P("New") + ben + as_signature(SIG), ["signature", *kept])
    # what is written below it is the caller's own
    assert words(P("Old") + ben + P("Old"), P("New") + ben + P("below")) == (P("New") + P("below") + ben, kept)


def test_a_message_the_user_cites_is_not_the_quoted_one():
    """A second text for the same draft: its own "On ... wrote:" counted as the
    quoted message, down to the end, and the signature went with it."""
    first = ("As you wrote:\n\nOn 12 December 2026 Ben wrote:\nWe accept the price.\nWe need delivery by May.\nPlease send the "
             "contract.\nBen\n\nSo here it is.")
    second = first.replace("So here it is.", "So here it is, signed.")
    for below in (AUTO, AUTO + BLANK + QUOTE):
        draft = words(P("Old") + BLANK + below, text_to_html(first))[0]
        assert words(draft, text_to_html(second), reply=QUOTE in below)[0] == text_to_html(second) + BLANK + below
        out = rewrite(doc(draft), text_to_html("Short"))
        assert body_of(out[0]) == text_to_html("Short") + BLANK + below
        assert (out[2] is None) == (QUOTE in below) and (out[2] is None or "had an earlier message in it" in out[2])


def test_a_quoted_message_known_by_its_text_alone():
    """As in a plain-text reply. What `new` has below it may be the caller's own."""
    head = "On 12 December 2026 Ben wrote:"
    quote, same = P(head) + P("We accept.") + P("Ben"), f"New\n\n{head}\nWe accept.\nBen"
    assert words(P("Old") + quote, text_to_html(same + "\n\nSo do we"), reply=True) == (text_to_html("New\n\nSo do we") + quote, ["quoted message"])
    assert "told only by its line" in rewrite(doc(P("Old") + quote), NEW, (), True)[2]
    # above a signature it is one the user cites, in a reply without the original
    out, kept, note = rewrite(doc(P("As you wrote:") + quote + as_signature(SIG)), NEW, (), True)
    assert body_of(out) == NEW + as_signature(SIG) and kept == ["signature"] and note.startswith("The text that was replaced had")
    out, kept, note = rewrite(doc(P("Old") + quote), text_to_html(same))
    assert (body_of(out), kept, note) == (text_to_html(same), [], None)  # not a reply: the user's own, and none of it is lost


@pytest.mark.parametrize("above", ["On 21 Dec 2026, at 9:00, Ben wrote:", "Begin forwarded message:"])
def test_the_line_above_a_quoted_message_is_part_of_it(above):
    quote = f"<div>{above}</div><blockquote type=\"cite\"><div>One</div></blockquote>"
    assert words(P("Old") + quote) == (NEW + quote, ["quoted message"])
    two = cited("Ben", "One", above) + "<blockquote type=\"cite\"><div>Two</div></blockquote>"
    assert words(P("Old") + two) == (NEW + two, ["quoted message"])
    first, second = be.quotes_in_html(two, marked=True)
    assert first[1] == second[0]  # the first one's last line is not the second's


HEADS = "From: Ben <ben@example.com>\nSent: Monday, December 21, 2026 9:00 AM\nTo: Ana\nSubject: Plan\n"


def test_words_of_the_quoted_message_in_the_callers_own_text():
    """Only what starts as the quoted message does is it once more."""
    asked = QUOTE.replace("Old words", "Hi Ana,</p><p>What is the price?</p><p>When can you deliver?</p><p>Who signs?</p><p>Thanks")
    gmail = "<div class=gmail_quote>On Mon, Dec 21, 2026 at 9:00 Ana wrote:<blockquote><p>Hi Ben,</p><p>Any news?</p><p>Thanks,<br>Ana</p></blockquote></div>"
    short = "<div class=gmail_quote>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<blockquote>Thanks!</blockquote></div>"
    for quote, new in ((asked, "Hi Ana,\n\nWhat is the price?\n100.\n\nWhen can you deliver?\nIn May.\n\nWho signs?\nDana."),
                       (gmail, "Hi Ben,\n\nI will call you.\n\nThanks,\nAna"), (short, "Thanks!"),
                       (asked, HEADS.replace("21, 2026 9:00", "14, 2026 8:15") + "\nHi Ana,\n\nWhich of the two?")):
        out, kept, note = rewrite(doc(P("Old") + quote), text_to_html(new), (), True)
        assert (body_of(out), kept) == (text_to_html(new) + quote, ["quoted message"])
        assert (note is not None and "not in the draft twice" in note) == new.startswith("From:")
    # a part of its first line, or one line of its headers, is no repeat either
    offer = short.replace("Thanks!", "<p>Thanks for the offer!</p>")
    for quote, new in (offer, "On Mon, Dec 21, 2026 at 9:00 Ben wrote:\nThanks"), (asked, "Sent: Monday, December 21, 2026 9:00 AM\nTo: Ana"):
        assert words(P("Old") + quote, text_to_html(new), reply=True)[0] == text_to_html(new) + quote
    # what is below a repeat, where the message has an end, is the caller's own too
    below = "New\n\nOn Mon, Dec 21, 2026 at 9:00 Ana wrote:\nHi Ben,\nAny news?\nThanks,\nAna\n\nNot yet.\nThanks,\nBen"
    assert words(P("Old") + gmail, text_to_html(below))[0] == text_to_html("New\n\nNot yet.\nThanks,\nBen") + gmail


@pytest.mark.parametrize("answer", ["Yes.", "No.", "OK.", "\u05db\u05df.", "10.", "2)", "\u00a7", "o"])
def test_a_short_answer_is_not_a_list_mark(answer):
    head = "On Mon, Dec 21, 2026 at 9:00 Ben wrote:"
    gmail = f"<div class=gmail_quote>{head}<blockquote><p>Hi Ana,</p><p>Can you come?</p><p>And Dan?</p><p>Ben</p></blockquote></div>"
    for said, left in ((f"{head}\nHi Ana,\nCan you come?\n\n{answer}\n\nAnd Dan?\n\n{answer}\n\nBen", f"{answer}\n\nAnd Dan?\n\n{answer}\n\nBen"),
                       (f"New\n\n{head}\nHi Ana,\nCan you come?\nAnd Dan?\nBen\n\n{answer}", f"New\n\n{answer}"),
                       (f"{head}\n{answer}", f"{head}\n{answer}"), (head, head)):
        out = rewrite(doc(P("Old") + gmail), text_to_html(said), (), True)[0]
        assert body_of(out) == text_to_html(left) + gmail, said


def test_a_linked_picture_in_a_repeated_message():
    """As plain text it is only its address."""
    quote = ("<div class=gmail_quote>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<blockquote><p>Hi</p><p><a href=\"https://example.com/x\">"
             "<img src=\"cid:1\"></a></p><p>Bye</p></blockquote></div>")
    said = "New\n\nOn Mon, Dec 21, 2026 at 9:00 Ben wrote:\nHi\n<https://example.com/x>\nBye"
    out, _, note = rewrite(doc(P("Old") + quote), text_to_html(said), (), True)
    assert body_of(out) == text_to_html("New") + quote and note is None
    for own in ("<mailto:ana@example.com>", "<tel:+97231234567>", "<file:///plan.docx>", "<https://example.com/y>"):
        assert "was left out" in rewrite(doc(P("Old") + quote), text_to_html(said + "\n" + own), (), True)[2], own


@pytest.mark.parametrize("line", ["-- Ana --", "--- Prices from 1 January ---"])
def test_words_between_dashes_above_a_repeated_message(line):
    out = rewrite(doc(P("Old") + QUOTE), text_to_html(f"New\n\n{line}\n\n{HEADS}\nOld words Ben's own"), (), True)[0]
    assert body_of(out) == text_to_html(f"New\n\n{line}") + QUOTE
    own = "<div class=gmail_quote><div class=gmail_attr>--- Nachricht ---<br>From: Ben &lt;ben@example.com&gt;<br>Date: Mon, Dec 21, 2026 at 9:00<br>Subject: Plan</div>One</div>"
    said = "New\n\n--- Nachricht ---\nFrom: Ben <ben@example.com>\nDate: Mon, Dec 21, 2026 at 9:00\nSubject: Plan\nOne"
    assert body_of(rewrite(doc(P("Old") + own), text_to_html(said), (), True)[0]) == text_to_html("New") + own


@pytest.mark.parametrize("quote", [
    "<div class=gmail_quote><div class=gmail_attr>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<br></div><blockquote class=gmail_quote><div>One</div><div>Two</div></blockquote></div>",
    "<blockquote type=\"cite\"><div>On 21 Dec 2026, at 9:00, Ben wrote:</div><br><div>One</div><div>Two</div></blockquote>",
    "<div class=\"yahoo_quoted\"><div>On Monday, December 21, 2026 at 9:00 AM, Ben wrote:</div><div>One</div><div>Two</div></div>"])
def test_a_quoted_message_cut_short_at_its_top(quote):
    """Known by its element and the dated line. Without the element it is the
    caller's: a line cited to answer it."""
    out, kept, note = rewrite(doc(P("Old") + quote), P("New") + quote.replace("<div>One</div>", "<div>[...]</div>"), (), True)
    assert body_of(out) == P("New") + quote and kept == ["quoted message"] and "was left out" in note
    cites = text_to_html(be._text_lines(quote)[0][0] + "\nWhen?\n\nIn May.")
    out, _, note = rewrite(doc(P("Old") + quote), cites, (), True)
    assert body_of(out) == cites + quote and "not in the draft twice" in note


@pytest.mark.parametrize("line", ["_" * 32, "-----Original Message-----", "Begin forwarded message:"])
def test_the_line_above_a_repeated_message_goes_with_it(line):
    """Else the signature above it was not the end of the text, and stayed."""
    draft = as_signature(SIG) + BLANK + QUOTE
    for heads in (HEADS, HEADS.replace(" <ben@example.com>", "")):
        new = f"New\n\nRegards,\nAna Test\n{line}\n{heads}\nOld words Ben's own"
        out, kept, note = rewrite(doc(P("Old") + draft), text_to_html(new))
        assert body_of(out) == text_to_html("New") + draft and (note is None) == (heads == HEADS)


def test_headers_with_no_element_start_the_quoted_message():
    """In any draft, also above an older message that has one."""
    latest = text_to_html(HEADS + "\nThe latest words")
    for body in (latest, latest + QUOTE, "<p>-----Original Message-----</p>" + latest):
        for reply in (True, False):
            assert words(P("Old") + as_signature(SIG) + body, reply=reply) == (NEW + as_signature(SIG) + body, ["signature", "quoted message"])
    cites = text_to_html("As you wrote:\n\nOn 12 December 2026 Ben wrote:\nWe accept.")
    assert words(cites + latest, reply=True) == (NEW + latest, ["quoted message"])


@pytest.mark.parametrize("above, part", [("Am 21.12.2026 um 09:00 schrieb Ben Cohen &lt;ben@example.com&gt;:", True),
                                         ("\u200fבתאריך 21 בדצמ׳ 2026, בשעה 9:00, מאת Ben:", True), ("See the plan:", False)])
def test_the_line_above_a_quoted_message_in_any_language(above, part):
    quote = "<blockquote type=\"cite\"><div>One</div></blockquote>"
    assert words(P("Old") + f"<div>{above}</div>" + quote) == (NEW + (f"<div>{above}</div>" if part else "") + quote, ["quoted message"])
    assert words(P("Old") + quote, P("New") + quote) == (P("New") + quote, ["quoted message"])


@pytest.mark.parametrize("page, look", [
    ("<html dir=\"rtl\" lang='he'><body>{}</body></html>", " dir=\"rtl\" lang=\"he\""), ("<html dir=ltr><body dir=\"rtl\">{}</body></html>", " dir=\"rtl\""),
    ("<html lang=EN-US><body>{}</body></html>", "")])
def test_the_direction_of_a_document_of_the_callers_own(page, look):
    old = P("Old") + QUOTE.replace("<p class=MsoNormal>Old", "<p dir=\"rtl\" lang=\"he\">Old")
    out = words(old, page.format("<p>שלום</p>"))[0]
    assert out.startswith(f"<div{look}><p>שלום</p></div>" if look else "<p>שלום</p>")


def test_pictures_and_links_of_the_callers_own_do_not_vanish_unsaid():
    chart, sig = "<p><img src='cid:chart'></p>", "<p><img src='cid:logo'></p><p>Ana Test</p>"
    out, _, note = rewrite(doc(P("Old") + as_signature(sig)), P("New") + chart + "<p>Ana Test</p>")
    assert body_of(out) == P("New") + chart + as_signature(sig) and note is None
    gmail = "<div class=gmail_quote>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<blockquote>One</blockquote></div>"
    out, _, note = rewrite(doc(P("Old") + gmail), P("New") + "<p>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<br>One</p>" + chart)
    assert body_of(out) == P("New") + chart + gmail and note is None
    for draft, new in ((as_signature(sig), "<p>Ana Test</p>" + chart), (as_signature(sig), as_signature("<p>Ana Test</p>" + chart)),
                       (as_signature(sig), text_to_html("Ana Test <https://example.com/book>")), (QUOTE, QUOTE + chart)):
        out, _, note = rewrite(doc(P("Old") + draft), P("New") + new)
        assert body_of(out) == P("New") + draft and "was left out" in note


def test_the_signature_of_a_message_the_new_text_quotes_is_not_the_users():
    other = P("See:") + QUOTE.replace("Ben", "Chen")
    assert words(P("Old") + AUTO, other) == (other + AUTO, ["signature"])


def test_the_draft_as_plain_text_is_known_again():
    """Outlook's plain text has "text <address>" for a link and nothing for a picture; spaces and marks differ."""
    rich = QUOTE.replace("Old words", "See <a href='https://example.com/plan'>the plan</a><img src='cid:7'><table><tr><td>A</td></tr></table>")
    text = ("New\n\nFrom: Ben <ben@example.com>\nSent: Monday, December 21, 2026 9:00 AM\nTo: Ana\nSubject: Plan\n\n"
            "See the plan <https://example.com/plan>[cid:image001.png@01DD]\nA\nBen's own")
    out, kept, note = rewrite(doc(P("Old") + rich), text_to_html(text), (), True)
    assert (body_of(out), kept, note) == (text_to_html("New") + rich, ["quoted message"], None)
    text = "New\n\nFrom: Ben <ben@example.com>\nDate: Monday, 21 December 2026 at 10:47\nTo: Ana\nSubject: Plan\n\nOld words"
    assert words(P("Old") + MAC_QUOTE, text_to_html(text)) == (text_to_html("New") + MAC_QUOTE, ["quoted message"])
    marks = MAC_QUOTE.replace("From:", "\u200fFrom:").replace("Subject:", "\u200fSubject:")
    assert words(P("Old") + marks, text_to_html(text)) == (text_to_html("New") + marks, ["quoted message"])


def test_the_signature_is_known_again_in_other_forms():
    name = "<p><b>Ana</b> <b><i>Test</i></b><br>Call <a href='tel:1'>1</a>, <a href='https://example.com/'>visit us</a></p>"
    for sig in (as_signature(name), as_signature(LOGO + name)):
        words_of = ("Ana Test Example\n" if LOGO in sig else "") + "Ana Test\nCall 1 <tel:1>, visit us <https://example.com/>"
        assert words(P("Old") + sig, text_to_html("New\n\n" + words_of.replace("Test Example", "Test\nExample"))) == (
            text_to_html("New") + sig, ["signature"])


@pytest.mark.parametrize("sig, known", [(as_signature(LOGO), ()), (as_signature("<p><img src='cid:1'></p>"), ()), (LOGO, [LOGO]),
                                        ("<p><img src='cid:1'></p><p>Ana Test</p>", ["<p><img src='cid:9'></p><p>Ana Test</p>"]),
                                        (AUTO.replace("Regards", "<img src='cid:1'>"), ())])
def test_the_drafts_own_html_given_back(sig, known):
    for below in ("", BLANK + QUOTE):
        old = "<div class=WordSection1>" + P("Old") + BLANK + sig + below + "</div>"
        out, kept = words(old, doc(old.replace("Old", "New", 1)), known)
        assert out.count("cid:1") == 1 and out.count("<table") == old.count("<table") and "New" in out and P("Old") not in out
        assert out.count("Subject:") == old.count("Subject:") and out.count("<style") == 0 and out.count("<div") == out.count("</div")
        assert rewrite(doc(old), doc(old.replace("Old", "New", 1)), known)[2] is None


def test_a_signature_with_other_words_is_left_out_and_said():
    out, kept, note = rewrite(doc(P("Old") + as_signature(SIG)), P("New") + as_signature("<p>Best, Ana</p>"))
    assert body_of(out) == P("New") + as_signature(SIG) and "was left out" in note


def test_a_signature_that_is_a_picture():
    banner = "<p class=MsoNormal><img src='cid:banner'></p>"
    assert words(P("Old") + banner, signatures=["", "<img src='cid:x'>"]) == (NEW + banner, ["signature"])
    assert words(P("Old") + banner, signatures=["", SIG]) == words(P("Old") + banner) == (NEW, [])
    assert words(P("Old"), signatures=["<img src='cid:x'>"]) == (NEW, [])


def test_text_in_more_than_one_place_is_told():
    for body in (P("Old") + as_signature(SIG) + P("Old PS"), P("Old") + cited("Ben", "One") + P("Old"),
                 P("Old") + as_signature(SIG) + P("Old PS") + BLANK + QUOTE):
        assert "took the place of all of it" in rewrite(doc(body), NEW)[2]


def test_another_message_quoted_in_the_new_text_changes_nothing_below():
    for new in (text_to_html("As you said:\n\nOn 12 December Ben wrote:\nWe accept.\n\nSo do we."),
                P("See:") + "<blockquote type=\"cite\">We accept.</blockquote>",
                text_to_html("From: Chen\nSent: Friday\nTo: Ana\nSubject: Other\n\nYes")):
        assert words(P("Old") + as_signature(SIG) + BLANK + QUOTE, new) == (new + as_signature(SIG) + BLANK + QUOTE,
                                                                            ["signature", "quoted message"])


def test_text_below_a_quote_or_signature_is_the_users_own():
    gmail = "<div class=gmail_quote>On Mon, Dec 21, 2026 at 9:00 Ben wrote:<blockquote>old</blockquote></div>"
    assert words(gmail + "<p>below</p>" + as_signature(SIG)) == (gmail + NEW + as_signature(SIG), ["signature", "quoted message"])
    assert words("<p>above</p>" + gmail + "<p>below</p>") == (NEW + gmail, ["quoted message"])
    assert words(P("Old") + as_signature(SIG) + P("PS")) == (NEW + as_signature(SIG), ["signature"])


def test_an_element_that_ends_in_the_old_text_still_ends():
    top = "<div class=WordSection1>"
    assert words(top + P("Old") + as_signature(SIG) + "</div>" + P("PS")) == (NEW + top + as_signature(SIG) + "</div>", ["signature"])


def test_text_below_outlooks_signature_goes_too():
    assert words(P("Old") + BLANK + AUTO + P("Old PS") + BLANK + QUOTE) == (NEW + BLANK + AUTO + BLANK + QUOTE, ["signature", "quoted message"])
    table = ("<table><tr><td><p><a name=\"_MailAutoSig\"><img src='cid:1'></a></p></td><td><p><span style='mso-bookmark:_MailAutoSig'>Ana"
             "</span></p></td><td><p>&nbsp;</p></td></tr></table><p><span style='mso-bookmark:_MailAutoSig'></span></p>")
    assert words(P("Old") + table + P("Old PS")) == (NEW + table, ["signature"])


def test_every_part_of_outlooks_signature_is_marked():
    """As Outlook wrote it (docs/PROBES.md): only the line typed below has no mark."""
    mark = "<span style='mso-bookmark:_MailAutoSig'>"
    sig = ("<p class=MsoNormal><a name=\"_MailAutoSig\">Ben Smith<o:p></o:p></a></p>"
           f"<p class=MsoNormal>{mark}<b style='mso-bidi-font-weight:normal'>Example Ltd<o:p></o:p></b></span></p>"
           f"<p class=MsoNormal>{mark}<span style='mso-no-proof:yes'><img width=10 src=\"cid:image001.png\"></span><o:p></o:p></span></p>"
           f"<p class=MsoNormal>{mark}</span><a href=\"https://example.com/\">{mark}Visit us</span>{mark}</span></a>{mark}<o:p></o:p></span></p>")
    after = f"{mark}</span><p class=MsoNormal>PS after<o:p></o:p></p>"
    out, kept = words("<div class=WordSection1>" + P("Old") + sig + after + "</div>")
    assert sig in out and "Old" not in out and "PS" not in out and kept == ["signature"]


def test_a_quote_without_words_stays_the_drafts_own(monkeypatch):
    bare = "<blockquote type=\"cite\"><img src=\"cid:1\"></blockquote>"
    monkeypatch.setattr("ms_outlook_mcp.backend.quotes_in_html", lambda d, marked=False: [(d.index("<blockquote"), d.index("</body>") if "</body>" in d else len(d))])
    assert bare in rewrite(doc(P("Old") + bare), NEW + cited("Ben", "One"))[0]


def test_an_empty_mark_is_no_signature():
    assert words("<p><a name=\"_MailAutoSig\"></a>Old hi</p><p>Old more</p>") == (NEW, [])


@pytest.mark.parametrize("mark", ["<div data-id=\"Signature\">Old</div>", "<p><a data-name=_MailAutoSig>Old</a></p>"])
def test_an_attribute_that_ends_like_a_mark(mark):
    assert words(P("Old") + mark) == (NEW, []) and not has_signature(doc(mark))


def test_what_only_looks_like_a_mark():
    assert words("<!-- <div id=\"Signature\"> -->" + P("Old") + "<div id=\"signature-help\">Old</div>")[1] == []


def test_a_logo_above_the_words_of_a_signature_stays():
    for sig in (LOGO, "<p><img src='cid:1'></p><p>Ana Test</p>"):
        assert words(P("Old <img src='cid:0'>") + sig, signatures=[sig, "<p>Test</p>"]) == (NEW + sig, ["signature"])
    assert words(P("Old") + "<p><img src='cid:2'></p><p>Ana</p>", signatures=["<p>Ana</p>"]) == (NEW + "<p>Ana</p>", ["signature"])


def test_letters_that_grow_when_made_small():
    body = "<p>Old İstanbul İİ</p>" + as_signature("<p>İpek</p>")
    assert words(body) == (NEW + as_signature("<p>İpek</p>"), ["signature"])


def test_it_is_said_when_there_was_nothing_to_replace():
    assert "inside the quoted message is still there" in rewrite(doc(BLANK + QUOTE), NEW)[2]
    assert rewrite(doc(P("Old") + BLANK + QUOTE), NEW)[2] is rewrite(doc(BLANK), NEW)[2] is None


def test_a_long_word_after_a_lone_bracket_takes_no_time():
    import time
    t = time.monotonic()
    words("<" + "a" * 40_000)
    assert time.monotonic() - t < 2


def test_a_document_of_the_callers_own_leaves_the_drafts_look():
    """What stays was written with the draft's styles and direction."""
    old = doc(P("Old") + EMPTY_LINE + as_signature(SIG)).replace("lang=EN-US", "lang=HE dir=rtl")
    page = "<html><head><style>p.x {color:red}</style><style>p.MsoNormal {}</style></head><body lang=HE dir=\"ltr\" bgcolor=red><p class=x>mine</p></body></html>"
    out, kept, _ = rewrite(old, page)
    assert out == ("<html><head><style>p.MsoNormal {}</style><style>p.x {color:red}</style></head><body lang=HE dir=rtl>"
                   f"<div dir=\"ltr\"><p class=x>mine</p></div>{EMPTY_LINE}{as_signature(SIG)}</body></html>") and kept == ["signature"]
    assert rewrite(P("Old") + as_signature(SIG), page)[0].startswith("<style>p.x")


class Draft:
    """A Windows draft, or with no HTML a forwarded invitation."""
    Sent, Subject, EntryID, Parent, MessageClass, ConversationIndex = False, "Plan", "d1", None, "IPM.Note", "0" * 44

    def __init__(self, html=None, **kw):
        self.Attachments, self.Recipients = NS(Count=0, __iter__=lambda: iter(())), []
        if html is not None:
            self.HTMLBody = html
        self.__dict__.update(kw)

    def Save(self):
        self.saved = True


def windows(monkeypatch, item, signatures=()):
    b = object.__new__(WinBackend)
    b._item = lambda id: item
    b.list_signatures = lambda: {"signatures": list(signatures)}
    b._save, b._saved = lambda m, files: [], lambda m, unresolved: {"id": m.EntryID}
    b._options = lambda m, p: []
    item.Attachments = []
    return b


def test_a_new_body_on_windows(monkeypatch):
    m = Draft(doc(P("Old") + EMPTY_LINE + as_signature(SIG)))
    b = windows(monkeypatch, m)
    assert b.update_draft(UpdateDraft(id="d1", body="New text\n\nmore")) == {"id": "d1", "changed": ["body"], "kept": ["signature"]}
    assert body_of(m.HTMLBody) == NEW + EMPTY_LINE + as_signature(SIG)
    assert b.update_draft(UpdateDraft(id="d1", body="New text\n\nmore", whole=True)) == {"id": "d1", "changed": ["body"]}
    assert body_of(m.HTMLBody) == NEW
    m.HTMLBody = doc(BLANK + QUOTE)
    assert "still there" in b.update_draft(UpdateDraft(id="d1", body="New"))["notes"][0]


def test_signatures_that_cant_be_read_are_passed_over(monkeypatch):
    b = windows(monkeypatch, Draft(""), ["broken", "Ana"])
    b._read_signature = lambda name: {"html": doc(LOGO)} if name == "Ana" else 1 / 0
    assert b._signatures_html() == [LOGO]


def test_a_signature_outlook_added_keeps_its_logo(monkeypatch):
    """The files are read once, however many places a signature may be in."""
    m, read = Draft(doc(P("Old") + cited("Ben", "One") + P("Old") + cited("Chen", "Two") + LOGO)), []
    b = windows(monkeypatch, m, ["Ana"])
    b._read_signature = lambda name: read.append(name) or {"html": doc(LOGO)}
    b.update_draft(UpdateDraft(id="d1", body="New"))
    assert body_of(m.HTMLBody).endswith(cited("Chen", "Two") + LOGO) and read == ["Ana"]


def test_an_open_paragraph_leaves_nothing_behind():
    assert words("<p>Old") == (NEW, []) and words("<div><p>Old</div>") == (NEW, [])
    assert rewrite("<p>Old", NEW)[0] == NEW


def test_whole_needs_a_body():
    with pytest.raises(OutlookError, match="`whole` goes with `body`"):
        TOOLS["outlook_update_draft"].run(UpdateDraft(id="d1", whole=True, subject="x"))


def test_a_reply_whose_quote_is_not_recognised(monkeypatch):
    """The new text takes its place, so the answer has to say so."""
    odd = "<p>Skrifað af Ana:</p><p>Their words</p><div id=\"Signature\"><p>Ana</p></div>"
    for index, page, said in (("0" * 54, odd, True), ("0" * 44, odd, False), ("0" * 54, QUOTE, False)):
        m = Draft(doc(P("Old") + page), ConversationIndex=index)
        out = windows(monkeypatch, m).update_draft(UpdateDraft(id="d1", body="New"))
        assert any("no quoted message was found" in n for n in out.get("notes", [])) is said
    m = Draft(doc(P("Old") + QUOTE), ConversationIndex="0" * 54)  # one that the caller cuts short is not missing
    out = windows(monkeypatch, m).update_draft(UpdateDraft(id="d1", body="New" + QUOTE.replace("</p>", " [...]</p>"), body_format="html"))
    assert "[...]" not in m.HTMLBody and out["kept"] == ["quoted message"] and "was left out" in out["notes"][0] and len(out["notes"]) == 1
    out = windows(monkeypatch, Draft(doc(P("Old")), ConversationIndex="0" * 54)).update_draft(UpdateDraft(id="d1", body="New", whole=True))
    assert "notes" not in out


def test_a_draft_of_which_outlook_does_not_tell_whether_it_is_a_reply(monkeypatch):
    """Taken for a new message, and what that did is said."""
    class Untold(Draft):
        @property
        def ConversationIndex(self):
            raise RuntimeError("not supported by this store")
    page = doc(P("Old") + "<p>On Mon, Dec 21, 2026 at 9:00 Ben wrote:</p><p>One</p>")
    out = windows(monkeypatch, Untold(page)).update_draft(UpdateDraft(id="d1", body="New"))
    assert out["changed"] == ["body"] and "make the draft again" in out["notes"][0]
    for kind in (Untold, Draft):  # the subject may tell
        m = kind(page, Subject="RE: Plan")
        out = windows(monkeypatch, m).update_draft(UpdateDraft(id="d1", body="New"))
        assert out["kept"] == ["quoted message"] and "One" in m.HTMLBody and "Old" not in m.HTMLBody


@pytest.mark.parametrize("quote, cut", [
    ("<table><tr><td>Q1</td><td>100</td></tr><tr><td>Q2</td><td>200</td></tr></table><ol><li>Sign</li><li>Send</li></ol>",
     "Q1\t100\nQ2\t200\n\n  1.  Sign\n  2.  Send"),
    ("<ul><li>Sign</li><li>Send</li></ul>", "\u2022 Sign\n\u2022 Send"),
    ("<p>We accept the price that you gave us last week, and need delivery by May.</p>",
     "We accept the price that you gave us last\nweek, and need delivery by May.")])
def test_a_repeated_message_as_plain_text_has_it(quote, cut):
    """A row in one line, marks before the items, long lines wrapped."""
    quote = f"<blockquote type=\"cite\"><div>On 21 Dec 2026, at 9:00, Ben wrote:</div><p>Hi Ana,</p>{quote}<p>Thanks,<br>Ben</p></blockquote>"
    said = "New\n\nOn 21 Dec 2026, at 9:00, Ben wrote:\nHi Ana,\n" + cut + "\nThanks,\nBen"
    out, kept, note = rewrite(doc(P("Old") + quote), text_to_html(said), (), True)
    assert (body_of(out), kept, note) == (text_to_html("New") + quote, ["quoted message"], None)
    # with a line of it left out it is that message still, and with one changed the rest may be an answer
    out, _, note = rewrite(doc(P("Old") + quote), text_to_html(said.replace(cut + "\n", "")), (), True)
    assert body_of(out) == text_to_html("New") + quote and "was left out" in note
    out, _, note = rewrite(doc(P("Old") + quote + "<p>Old</p>"), text_to_html(said.replace("Hi Ana,", "Hi Ana,\nmine")), (), True)
    assert "mine" in out and ("not in the draft twice" in note) == (quote.count("<li>") > 2)


def test_the_headers_of_a_repeated_message_with_one_left_out():
    quote = QUOTE.replace("<b>Subject:</b>", "<b>Cc:</b> Chen; Dan<br><b>Subject:</b>")
    assert "Cc:" in quote
    out, _, note = rewrite(doc(P("Old") + as_signature(SIG) + BLANK + quote), text_to_html("New\n\nRegards,\nAna Test\n" + HEADS + "\nOld words"), (), True)
    assert body_of(out) == text_to_html("New") + as_signature(SIG) + BLANK + quote and "was left out" in note


@pytest.mark.parametrize("last", ["The meeting moved to 14:30, details below:", "The price is 12.50 per unit, as Ben wrote:",
                                  "--- Ben's message ---", "On 12 December 2026 Ben wrote:"])
def test_the_users_last_line_above_a_quoted_message(last):
    """Only Apple Mail has a line of its own above the element."""
    gmail = "<div class=gmail_quote><div class=gmail_attr>On Mon, Dec 21, 2026 at 9:00 Ben wrote:</div><blockquote class=gmail_quote>One</blockquote></div>"
    apple = "<blockquote type=\"cite\"><div>On 21 Dec 2026, at 9:00, Ben wrote:</div><div>One</div></blockquote>"
    forward = "<div class=gmail_quote><div class=gmail_attr>---------- Forwarded message ---------<br>From: Ben</div>One</div>"
    for quote in (QUOTE, MAC_QUOTE, *((gmail, apple, forward) if not last.startswith("On ") else ())):
        assert words(P("Hi") + P(last) + quote, reply=True) == (NEW + quote, ["quoted message"]), quote


def test_a_divider_above_a_quoted_message_is_part_of_it():
    assert words(P("Old") + P("-----Original Message-----") + QUOTE) == (NEW + P("-----Original Message-----") + QUOTE, ["quoted message"])


def test_a_plain_text_draft_of_the_mac():
    """As Outlook answers a plain-text message."""
    text = "Hello\r\rOn 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:\r\r    Hi Ana,\r    \r    What is the price?\r      > 100\r    "
    page = be.html_of_plain(text)
    lines = be._text_lines(page)[0]
    assert lines == ["Hello", "On 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:", "Hi Ana,", "What is the price?", "> 100"]
    assert "\xa0\xa0&gt; 100" in page and be.quotes_in_html(page, marked=True) == [(page.index("<span id="), len(page))]
    out, kept, note = rewrite(page, NEW, (), False)
    assert out == NEW + page[page.index("<p class=MsoNormal style=\"margin:0\">&nbsp;"):] and kept == ["quoted message"] and note is None
    # answers between its lines and below it, and one more quoted message above it: nothing of the original goes
    ben = "On 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:\r\r    Hi Ana,\r    Can you come?\r\rYes.\r\r    And the price?\r\r100\r\r    Ben"
    hebrew = ben.replace("On 26", "\u05d1\u05ea\u05d0\u05e8\u05d9\u05da 26").replace(" wrote:", " \u05db\u05ea\u05d1:")
    dan = "Dan told me:\r\rOn 24/12/2026, 9:00, \"Dan\" <dan@example.com> wrote:\r\r    We agree.\r\rSo it is fine.\r\r"
    for draft in (ben, "Hello\r\r" + ben, dan + ben, hebrew, "Agenda for 5:\r\r    first\r\r" + ben, "Call 050, on 5 Jan 2027, cc <ana2026@example.com>:\r" + ben,
                  hebrew.replace(":\r\r", ":\rSee below.\r"), hebrew.replace(":\r\r", ":\r"), hebrew.replace(" <ben@example.com>", ""),
                  hebrew.replace(":\r\r    ", ":\r\u200f\r\u200f    ").replace(" <ben@example.com>", ""),
                  hebrew.replace("    Ben", "    -----Original Message-----\r    From: Ana\r    Sent: 1/1/2026 9:00\r    To: Ben\r    Subject: Plan\r\r    older\r    Ben").replace(":\r\r", ":\rSee below.\r"),
                  ben + "\r\rOn the 28th I bring:\r    the contract"):
        out, kept, _ = rewrite(be.html_of_plain(draft), NEW)
        left = [x.strip("\u200f ") for x in be._text_lines(out)[0]]
        assert kept == ["quoted message"] and left[0] == "New text" and not {"Hello", "Dan told me:", "Agenda for 5:", "Call 050, on 5 Jan 2027, cc <ana2026@example.com>:"} & {*left}
        assert [x for x in ("Hi Ana,", "Can you come?", "Yes.", "And the price?", "100", "Ben") if x not in left] == []
    flat = be.html_of_plain("Hello\r\rOn 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:\r\rHi Ana,\rBen")
    assert be._text_lines(rewrite(flat, NEW)[0])[0][-2:] == ["Hi Ana,", "Ben"]
    other = be.html_of_plain(text.replace("On 26", "Le 26").replace("wrote:", "a \u00e9crit\u00a0:"))
    assert rewrite(other, NEW)[1] == ["quoted message"]
    heads = be.html_of_plain("Hello\r\r" + HEADS.replace("\n", "\r") + "\rTheir words")
    assert rewrite(heads, NEW)[1] == ["quoted message"] and rewrite(heads, NEW)[0].endswith("Their words</p></span>")
    for own in ("", "Hello\r\rThe 2 plans:\r    first\rand more", "One line", "Hello\rThe 2 plans\r    first", "The plan:\r    first", "Agenda for 10:\r    first\r    second", "At 9:00 see below:",
                "The plan:\r\r    first", "At 9:00 I bring:\r\rthe contract", "Two lists\r\r    By 9:00:\r\r    the contract",
                "Agenda for 5:\r\r    first\r\rthanks", "Write to desk 2 <desk@example.com>:\rthanks",
                "Call 050 <dan@example.com>\r    or Ben", "28/12/2026 10:00, Dan <dan@example.com>\r    or Ben",
                "28/12/2026 10:00, Dan <dan@example.com>:\rthanks", "28/12/2026 10:00, room 4:\r    first", "28/12/2026 10:00, room 4:\r\rfirst\r    second",
                "Hello\r    24/12/2026, 9:00, Dan <dan@example.com>:\r\r        We agree."):
        assert "OLK_SRC" not in be.html_of_plain(own) and be._text_lines(be.html_of_plain(own))[0] == [x.strip() for x in own.split("\r") if x]


QUOTED = 'On 26/12/2026, 0:24, "Ben" <ben@example.com> wrote:'


@pytest.mark.parametrize("below, inside, beside", [
    ("\r\r    hello\r    there\r\rThanks!", ["hello<br>there"], ["Thanks!"]),
    ("\r\r    a\r\r        deeper\rYes.\r    c", ["a</p>", "\xa0" * 4 + "deeper", "c</p>"], ["Yes."]),
    ("\rSee below.\r\r    a", ["a</p>"], ["See below."]),
    ("\r\r\u200f    \u05e9\u05dc\u05d5\u05dd\r    - x", ["\u200f\u05e9\u05dc\u05d5\u05dd<br>- x"], [])])
def test_answers_between_quoted_lines_keep_the_layout(below, inside, beside):
    page = be.html_of_plain("Hi\r\r" + QUOTED + below)
    moved = "".join(re.findall(r'<div style="margin-left:30px">(.*?)</div>', page, re.S))
    assert all(x in moved for x in inside) and not any(x in moved for x in beside)
    assert ('</div><p class=MsoNormal style="margin:0">&nbsp;' in page) == ("\r\rThanks!" in below)  # the empty line between them
    quote = page.partition("OLK_SRC_BODY_SECTION")[2]
    assert all(x in quote for x in beside) and "\xa0" * 4 not in quote.replace("\xa0" * 4 + "deeper", "")


def test_an_unmarked_signature_with_other_spaces():
    typed = "<p>Regards, </p><p>Ana&nbsp; Test </p>"
    out, kept, _ = rewrite(doc(P("Old") + typed), NEW, [P("Regards,") + P("Ana Test")])
    assert (body_of(out), kept) == (NEW + typed, ["signature"])


def test_a_new_body_on_the_mac():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend

    class Prop:
        def __init__(self, value):
            self.value = value

        def get(self):
            return self.value

        def set(self, value):
            self.value = value
    m = NS(attachments=Prop([]), account=Prop(None), to_recipients=None, cc_recipients=None, bcc_recipients=None, content=Prop(doc(P("Old") + P("Regards,") + P("Ana Test") + MAC_QUOTE)),
           subject=Prop("Re: Plan"), has_html=Prop(True))
    b = object.__new__(MacBackend)
    b._draft, b._attach, b._summary = lambda id: m, lambda *a: None, lambda *a: {"id": "1"}
    b.app = lambda: NS(signatures=NS(content=Prop([doc(SIG), None])))
    out = b.update_draft(UpdateDraft(id="1", body="New"))
    assert out == {"id": "1", "changed": ["body"], "kept": ["signature", "quoted message"]}
    assert body_of(m.content.value) == text_to_html("New", inline=True) + P("Regards,") + P("Ana Test") + MAC_QUOTE
    b.update_draft(UpdateDraft(id="1", body="New", whole=True))
    assert m.content.value == text_to_html("New", inline=True)
    # no quote in a reply is worth a word, and none in a new message is not
    assert "no quoted message was found" in b.update_draft(UpdateDraft(id="1", body="New"))["notes"][0]
    m.subject = Prop("Plan")
    assert "notes" not in b.update_draft(UpdateDraft(id="1", body="New"))
    # one in plain text, as Outlook answers a plain-text message
    m.has_html, plain = Prop(False), "Old\r\rOn 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:\r\r    Their words\r"
    for change, first in ({"body": "New"}, "New"), ({"edits": [{"find": "Old", "replace": "New"}]}, "New"):
        m.content = Prop(plain)
        b.update_draft(UpdateDraft(id="1", **change))
        assert be._text_lines(m.content.value)[0] == [first, "On 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:", "Their words"]
    m.content = Prop(plain[5:])
    b._message = lambda id: NS(account=Prop(None), reply_to=lambda **kw: m)
    b._into_drafts, b._add_recipients = lambda r, acct: r, lambda *a: []
    b.respond(NS(id="1", body="New", body_format="text", signature=None, attachments=[], from_mailbox=None), "reply", [])
    assert be._text_lines(m.content.value)[0] == ["New", "On 26/12/2026, 0:24, \"Ben\" <ben@example.com> wrote:", "Their words"]
    b._signature = lambda name: NS(content=Prop(doc(SIG)))
    assert b._signature_html("Ana").endswith(as_signature(SIG))


# -- the default signature ---------------------------------------------------------

def test_a_signature_is_one_with_something_in_it():
    before = BLANK + "<p>&gt; A quote nobody knows</p>" + AUTO  # with its sender's signature
    assert not signature_added(doc(before), doc(BLANK + before))
    assert signature_added(doc(before), doc(BLANK + AUTO + before))
    assert signature_added(doc(BLANK), doc("<a name=_MailAutoSig><img src=x></a>")) and not signature_added(doc(BLANK), doc(P("Hi")))
    unmarked = QUOTE.replace("_MailAutoSig", "x")  # Outlook's below it counts, when no mark was there before
    assert signature_added(doc(unmarked), doc(unmarked + AUTO)) and not signature_added(doc(QUOTE), doc(P("x") + QUOTE))
    assert not signature_added(doc(unmarked), doc(P("x") + unmarked + "<p><a name=\"_MailAutoSig\"></a></p>"))
    assert has_signature(doc(BLANK + AUTO + QUOTE)) and has_signature(doc("<a name=_MailAutoSig><img src=x></a>"))
    for none in (BLANK, BLANK + QUOTE, "<p><a name=\"_MailAutoSig\"></a>&nbsp;</p>", "<p><a name=\"_MailAutoSig\"></a></p>" + QUOTE):
        assert not has_signature(doc(none)), none


UNKNOWN = "<p>&gt; A quote nobody knows</p>" + AUTO


@pytest.mark.parametrize("quote, after, note", [(QUOTE, BLANK + QUOTE, True), (QUOTE, AUTO + QUOTE, False),
                                                (UNKNOWN, BLANK + UNKNOWN, True), (UNKNOWN, AUTO + UNKNOWN, False)])
def test_a_reply_says_when_outlook_added_no_signature(quote, after, note):
    """The quoted message's own signature was taken for one just added."""
    b = object.__new__(WinBackend)
    b._profile_signature = lambda account, reply: None

    class Reply:
        HTMLBody = doc(quote)

        @property
        def GetInspector(self):
            self.HTMLBody = doc(after)
    html, notes = b._default_signature(Reply(), object(), reply=True)
    assert (html, notes) == (("", ["Outlook has no reply signature for this account; none was added."]) if note else (None, []))


@pytest.fixture
def fake():
    f = NS(platform="fake", setup_thread=lambda: None, teardown_thread=lambda: None,
           working_week=lambda: {"days": ["mon", "tue", "wed", "thu", "fri"], "start": "09:00", "end": "17:00"})
    be.use(f, Worker(budget=2, queue_wait=2))
    yield f
    be.worker().stop()


def test_a_mail_merge_passes_on_what_was_said_of_the_signature(fake):
    fake.writes_for = lambda who, account: {}
    fake.create_draft = lambda p: {"id": p.to[0], "to": p.to, "notes": ["Outlook has no default signature for this account; none was added."]}
    args = {"subject": "s", "body": "b", "rows": [{"to": "a@example.com"}, {"to": "b@example.com"}], "signature": "default"}
    assert call("outlook_create_drafts", args)["notes"] == ["Outlook has no default signature for this account; none was added."]
    fake.create_draft = lambda p: {"id": "1", "to": p.to}
    assert "notes" not in call("outlook_create_drafts", args)


def test_a_mail_merge_says_once_that_another_account_knows_the_names(fake):
    fake.writes_for = lambda who, account: {}
    fake.create_draft = lambda p: {"id": "1", "to": p.to, **({"unresolved": p.to, "unresolved_note": f"{p.to[0]} is in 'Work'."} if p.to[0] != "Zoe" else {"unresolved": p.to})}
    merge = lambda *names: call("outlook_create_drafts", {"subject": "s", "body": "b", "rows": [{"to": n} for n in names]}).get("unresolved_note")  # noqa: E731
    first = merge("Zoe", "Ana", "Ben", "Chen")
    assert "Ana is in 'Work'." in first and "Ben" not in first and first.count("Row") == 1 and first.endswith("rows too: 3, 4.") and first.startswith("Row 2: ")
    assert merge("Zoe", "Ana") == "Row 2: Ana is in 'Work'." and merge("Zoe") is None


# -- invitations -------------------------------------------------------------------

class Editor:
    """The Word editor of an item's window: text goes to the top of its body."""

    def __init__(self, item):
        self.item, self.Content = item, NS(FormattedText=item)

    def Range(self, a, b):
        assert (a, b) == (0, 0)
        editor = self

        class Top:
            def __setattr__(self, name, page):
                assert name == "FormattedText"
                editor.item.typed = editor.item.takes(page)
        return Top()


class Invitation(Draft):
    MessageClass, Body = "IPM.Schedule.Meeting.Request", "-----Original Appointment-----"
    takes = staticmethod(lambda page: page.HTMLBody)

    @property
    def GetInspector(self):
        return NS(WordEditor=Editor(self), Close=self.close)

    def close(self, how):
        """Outlook takes over what was typed when the window closes, not before."""
        assert how == 0
        self.Body = self.typed + self.Body

    def Delete(self):
        Invitation.deleted = True

    def Forward(self):
        return Invitation(takes=self.takes)

    Reply = ReplyAll = None


class Page(Draft):
    closed = None

    @property
    def GetInspector(self):
        return NS(WordEditor=Editor(self))

    def Close(self, how):
        Page.closed = how


def test_an_invitation_is_forwarded_with_text(monkeypatch):
    it = Invitation(Sent=True)
    b, out = windows(monkeypatch, it), []
    b._finish = lambda m, files: out.append(m) or {"id": "f1"}
    b._add_recipients = lambda *a: None
    b.app = lambda: NS(CreateItem=lambda kind: Page(doc("")))
    b._account_of = lambda m: None
    b._named_signature = lambda name: (as_signature(SIG), [])
    p = NS(id="1", body="Please join", body_format="text", signature="Ana", attachments=[], from_mailbox=None)
    assert b.respond(p, "forward", ["x@example.com"]) == {"id": "f1"}
    assert out[-1].Body == doc(text_to_html("Please join") + as_signature(SIG)) + Invitation.Body and Page.closed == 1
    # its default signature: Outlook has no HTML to add one to
    p.signature = "default"
    assert "none was added" in b.respond(p, "forward", ["x@example.com"])["notes"][0]
    p.body = p.signature = ""
    b.respond(p, "forward", ["x@example.com"])
    assert out[-1].Body == Invitation.Body
    it.takes, p.body, p.body_format = (lambda page: ""), "<p><img src='https://example.com/logo.png'></p>", "html"
    note = b.respond(p, "forward", ["x@example.com"])["notes"][0]  # nothing of it is in the item's text
    assert "keeps no linked pictures" in note and out.pop().Body == Invitation.Body
    p.body, p.body_format = "Please join", "text"
    with pytest.raises(OutlookError, match="did not take the text above the invitation; the draft without it is in Deleted Items"):
        b.respond(p, "forward", ["x@example.com"])
    assert Invitation.deleted and len(out) == 3
    with monkeypatch.context() as stuck, pytest.raises(OutlookError, match="the draft without it is still in Drafts"):
        stuck.setattr(Invitation, "Delete", lambda self: 1 / 0)
        b.respond(p, "forward", ["x@example.com"])
    with monkeypatch.context() as gone, pytest.raises(OutlookError, match="above the invitation; no draft was made"):
        gone.setattr(Invitation, "EntryID", property(lambda self: 1 / 0), raising=False)
        b.respond(p, "forward", ["x@example.com"])
    p.body, it.takes = "Please join", Invitation.takes  # and a page that does not close stops nothing
    with monkeypatch.context() as held:
        held.setattr(Page, "Close", lambda self, how: 1 / 0)
        b.respond(p, "forward", ["x@example.com"])
    assert out.pop().Body.endswith(Invitation.Body)
    it.takes = lambda page: ""
    # an error on the way leaves no draft and no window either
    for saved in ("", "E9"):
        Invitation.deleted, closed = False, []

        class Locked(Invitation):
            EntryID = saved
            GetInspector = property(lambda self: NS(WordEditor=NS(Range=None), Close=lambda how: closed.append(how) or 1 / 0))
        it.Forward = Locked
        with pytest.raises(OutlookError, match=r"above the invitation \(.*\); " + ("the .* is in Deleted" if saved else "no draft was made")):
            b.respond(p, "forward", ["x@example.com"])
        assert Invitation.deleted is bool(saved) and closed == [1] and Page.closed == 1 and len(out) == 3


def test_a_forwarded_invitation_is_a_draft(monkeypatch):
    m = Invitation(Recipients=NS(Count=0))
    b = windows(monkeypatch, m)
    b._add_recipients = lambda *a: None
    assert b.update_draft(UpdateDraft(id="1", subject="New"))["changed"] == ["subject"] and m.Subject == "New"
    for change in ({"body": "x"}, {"edits": [{"find": "a", "replace": "b"}]}):
        with pytest.raises(OutlookError, match="text of a forwarded invitation; nothing was changed"):
            b.update_draft(UpdateDraft(id="1", subject="Other", **change))
    assert m.Subject == "New"
    m.Sent = True  # one that came in
    with pytest.raises(OutlookError, match="not an unsent draft"):
        b.update_draft(UpdateDraft(id="1", subject="Other"))


def test_an_unsent_answer_to_a_meeting_is_no_draft(monkeypatch):
    m = Invitation()
    m.MessageClass = "IPM.Schedule.Meeting.Resp.Pos"
    with pytest.raises(OutlookError, match="not an unsent draft"):
        windows(monkeypatch, m).update_draft(UpdateDraft(id="1", subject="Other"))


def test_an_invitations_html_is_its_text_and_says_so(monkeypatch):
    m = Invitation(Sent=True, Parent=NS(FolderPath="\\\\x\\Inbox"), SenderName=None, SenderEmailAddress=None, Categories="")
    m.GetAssociatedAppointment = lambda add: None
    b = windows(monkeypatch, m)
    b._attachments, b._send_options = lambda m: [], lambda m: {}
    monkeypatch.setattr("ms_outlook_mcp.backend.win.categories_of", lambda m: [])
    out = b.get_message("1", "html", 1000)
    assert out["body"] == Invitation.Body and "no HTML" in out["body_note"]
    assert "body_note" not in b.get_message("1", "text", 1000)
    m.HTMLBody = "<p>x</p>"
    out = b.get_message("1", "html", 1000)
    assert out["body"] == "<p>x</p>" and "body_note" not in out


# -- find_time -----------------------------------------------------------------------

DAY = dt.datetime.combine(dt.date.today() + dt.timedelta(days=7 - dt.date.today().weekday()), dt.time())  # a Monday


HIDES = {"elsewhere": {"status": "working_elsewhere", "may_hide_meetings": True}, "silent": {"status": "unknown"}}


def find(fake, people, **more):
    fake.get_free_busy = lambda who, start, end, step: {"people": [
        {"who": w, "error": "not found"} if w in ("lost", "gone") else
        {"who": w, "busy": [{"start": start.isoformat(), "end": end.isoformat(), **HIDES[w]}]} if w in HIDES else
        {"who": w, "busy": []} for w in who]}
    return call("outlook_find_time", {"people": people, "start": DAY.isoformat(), "end": DAY.date().isoformat(), **more})


def test_no_time_is_suggested_when_no_calendar_can_be_seen(fake):
    for people in (["lost"], ["lost", "gone"]):
        with pytest.raises(OutlookError, match="cannot see the calendar of anyone in `people`.*Ask them"):
            find(fake, people, optional=["ana"])
    # and the error names those it is about, not everyone who could not be checked
    with pytest.raises(OutlookError) as e:
        find(fake, ["lost", "lost"], optional=["gone"], rooms=["gone"])
    assert "suggest: lost: not found. Ask" in str(e.value)
    with pytest.raises(OutlookError) as e:  # nor someone who is in both lists
        find(fake, ["lost", "gone"], optional=["Lost", "lost"], rooms=["r"])
    assert "suggest: lost: not found; gone: not found. Ask" in str(e.value)
    with pytest.raises(OutlookError) as e:
        find(fake, ["ana"], optional=["lost"], rooms=["gone"])
    assert str(e.value).endswith("rooms' calendars: gone: not found")


def test_someone_working_elsewhere_is_not_taken_as_free(fake):
    """Outlook for Windows hides their meetings: no time is sure."""
    out = find(fake, ["ana", "elsewhere"])
    assert out["suggestions"] == [] and "unknown" not in out
    assert "For elsewhere, some of this time is marked \"working elsewhere\"" in out["note"] and "ana" not in out["note"]
    out = find(fake, ["ana", "silent"])
    assert out["suggestions"] == [] and "For silent, Outlook doesn't say whether" in out["note"] and "marked" not in out["note"]
    fake.get_free_busy = lambda who, start, end, step: {"people": [{"who": w, "busy": [
        {"start": start.isoformat(), "end": end.isoformat(), "status": "busy"}]} for w in who]}
    out = call("outlook_find_time", {"people": ["ana"], "start": DAY.isoformat(), "end": DAY.date().isoformat()})
    assert "No time fits" in out["note"] and "ana" not in out["note"]


def test_someone_not_checked_is_named(fake):
    out = find(fake, ["ana", "lost"])
    assert out["suggestions"] and [u["who"] for u in out["unknown"]] == ["lost"]
    assert out["note"] == "Not checked for lost: they may be busy at these times."
    assert "note" not in find(fake, ["ana"])


# -- a date alone as an end ------------------------------------------------------------

ENDS = [("outlook_search_messages", "until", {}), ("outlook_list_events", "end", {"start": "2026-12-25"}),
        ("outlook_search_events", "until", {}), ("outlook_list_deleted_events", "until", {}),
        ("outlook_get_free_busy", "end", {"people": ["a"], "start": "2026-12-25"}),
        ("outlook_find_time", "end", {"people": ["a"], "start": "2026-12-25"}),
        ("outlook_set_auto_reply", "end", {"enabled": True})]


@pytest.mark.parametrize("tool, field, args", ENDS)
def test_an_end_on_a_day_takes_that_day_in(tool, field, args):
    kind = TOOLS[tool].params
    assert "whole day" in kind.model_fields[field].description
    for given, read in (("2026-12-31", dt.datetime(2027, 1, 1)), (" 2026-12-25 ", dt.datetime(2026, 12, 26)),
                        ("2026-12-25T00:00", dt.datetime(2026, 12, 25)), ("2026-12-25T10:30", dt.datetime(2026, 12, 25, 10, 30)),
                        ("9999-12-31", dt.datetime(9999, 12, 31))):
        assert getattr(kind(**args, **{field: given}), field) == read, given
    with pytest.raises(ValueError):
        kind(**args, **{field: "2026-02-30"})


def test_a_start_and_an_event_keep_their_times():
    from ms_outlook_mcp.tools import CreateEvent, ListEvents
    assert ListEvents(start="2026-12-25", end="2026-12-25").start == dt.datetime(2026, 12, 25)
    assert CreateEvent(subject="x", start="2026-12-25", end="2026-12-26", all_day=True).end == dt.datetime(2026, 12, 26)


@pytest.mark.parametrize("tool, days, args", [
    ("outlook_list_events", 366, {}), ("outlook_get_free_busy", 42, {"people": ["a"]}), ("outlook_find_time", 31, {"people": ["a"]}),
    ("outlook_search_events", 5 * 366, {"text": "x"})])
def test_the_longest_range_can_end_with_a_day(fake, tool, days, args):
    fake.list_events = fake.search_events = lambda *a: {"events": []}
    first, last = ("since", "until") if tool == "outlook_search_events" else ("start", "end")
    fake.get_free_busy = lambda who, *a: {"people": [{"who": w, "busy": []} for w in who]}
    until = DAY.date() + dt.timedelta(days=days)
    assert call(tool, {first: DAY.date().isoformat(), last: until.isoformat(), **args})
    with pytest.raises(OutlookError, match="at most"):
        call(tool, {first: DAY.date().isoformat(), last: (until + dt.timedelta(days=1)).isoformat(), **args})
    # with a time of day there is no extra day
    assert call(tool, {first: DAY.date().isoformat(), last: f"{until}T09:00", **args})
    with pytest.raises(OutlookError, match="at most"):
        call(tool, {first: DAY.date().isoformat(), last: f"{until + dt.timedelta(days=1)}T09:00", **args})


def test_one_calendar_outlook_refuses_on_the_mac():
    """The others' answers stay; Outlook that does not answer at all is another matter."""
    pytest.importorskip("appscript")
    from datetime import datetime

    from ms_outlook_mcp.backend.mac import MacBackend

    class CommandError(Exception):
        errornumber = -2700

        def __str__(self):
            return "Command failed:\n\t\tOSERROR: -2700\n\t\tMESSAGE: Signaled by user scripts"

    def query(for_attendees, **kw):
        if for_attendees.startswith("lost"):
            raise CommandError()
        return ["x"] * 4 + ["busy", "x", "x", "free", "x", "x"]
    b = object.__new__(MacBackend)
    account = NS(email_address=NS(get=lambda: "me@example.com"), query_freebusy=query)
    b._accounts = lambda: [("exchange", account)]
    span = datetime(2027, 1, 4, 9), datetime(2027, 1, 4, 10), 30
    lost, seen = b.get_free_busy(["lost@example.com", "ana@example.com"], *span)["people"]
    assert lost == {"who": "lost@example.com", "error": "no free/busy information (Outlook reported: Signaled by user scripts (-2700))"}
    assert [x["status"] for x in seen["busy"]] == ["busy"]
    CommandError.errornumber = -1712
    with pytest.raises(CommandError):
        b.get_free_busy(["lost@example.com"], *span)
