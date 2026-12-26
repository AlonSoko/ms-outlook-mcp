"""Small things of mail: what a search looks for, what a list shows, and what a
draft that failed leaves behind. Without Outlook."""

from __future__ import annotations

import datetime as dt
import re
import sys
from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import edit_html_text, win
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.errors import OutlookError, reason, unexpected
from ms_outlook_mcp.search import Criteria, dasl, words
from ms_outlook_mcp.tools import SearchEvents, SearchMessages, UpdateDraft, search_events, search_messages

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="appscript's names")


def E(find, replace, every=False, quoted=False):
    return NS(find=find, replace=replace, every=every, quoted=quoted)


@pytest.mark.parametrize("text, found", [
    ("budget january", ["budget", "january"]), ('"budget for january" Ana', ["budget for january", "Ana"]),
    ("\u201cthe  plan\u201d now", ["the plan", "now"]), ("Q3 - budget, please!", ["Q3", "budget", "please"]),
    ('\u05d0\u05e8\u05d4"\u05d1 "\u05d3\u05d5"\u05d7 \u05e9\u05e0\u05ea\u05d9"', ['\u05d0\u05e8\u05d4"\u05d1', '\u05d3\u05d5"\u05d7 \u05e9\u05e0\u05ea\u05d9']),
    ("Ben ben Ben x", ["Ben", "x"]), ("\u20ac \"&\"", ["\u20ac", "&"]), ('"U.S." U.K. ("ok.")', ["U.S.", "U.K", "ok."]), ('"open', ["open"]), ('""', []), ('5" screen 6"', ["5", "screen", "6"]), ('"\u05d3\u05d5"\u05d7', ['\u05d3\u05d5"\u05d7']),
    ('"for january", "next year"', ["for january", "next year"]), ('("annual report"),"plan" Ana', ["annual report", "plan", "Ana"]),
    ('"next\nyear". 5" "a""b c"', ["next year", "5", "a", "b c"]), ("\u201ePlan B\u201c \u00abPlan C\u00bb", ["Plan B", "Plan C"]),
    ("\u05f4\u05d3\u05d5\u05d7 \u05d0\u05f4\u05d1 1\u05f4 \u05d0\u05e8\u05d4\u05f4\u05d1", ["\u05d3\u05d5\u05d7 \u05d0\u05f4\u05d1 1", "\u05d0\u05e8\u05d4\u05f4\u05d1"]), ("C++ v1.5.", ["C++", "v1.5"]), ("  ", []), (None, []),
])
def test_the_words_of_a_search(text, found):
    assert words(text) == found


def test_each_word_may_be_in_the_subject_or_the_body():
    f = dasl(Criteria(text="budget O'Brien"))
    assert f.count(" OR ") == 2 and f.count(" AND ") == 1 and "'%budget%'" in f and "'%O''Brien%'" in f
    for none in ("  ", '" "'):
        with pytest.raises(OutlookError, match="at least one criterion"):
            search_messages(SearchMessages(text=none))
        with pytest.raises(OutlookError, match="Give text, subject"):
            search_events(SearchEvents(text=none))
    long = " ".join(f"w{i}" for i in range(13))
    with pytest.raises(OutlookError, match="13 words.*12 at most.*double quotes"):
        dasl(Criteria(text=long))
    assert dasl(Criteria(text=long[:-4])).count(" OR ") == 12 and dasl(Criteria(text=f'"{long}"')).count(" OR ") == 1


def test_a_colleagues_exchange_address_does_not_match_a_word():
    f = dasl(Criteria(sender="exchange"))
    assert """"urn:schemas:httpmail:fromemail" LIKE '%exchange%' AND NOT("urn:schemas:httpmail:fromemail" LIKE '/o=%')""" in f
    for asked in ("/o=ExchangeLabs/cn=ana", "/O=EXCHANGELABS/OU=x", "o=ExchangeLabs", "/cn=Recipients/cn=ana", "CN=ana", "ou=x"):
        assert "NOT" not in dasl(Criteria(sender=asked))  # it was asked for
    for other in ("foo=bar@x.com", "ana@x.com", "SRS0=a=do=x.com=ana@y.com"):
        assert "NOT" in dasl(Criteria(sender=other))


def test_spaces_around_a_sender_are_not_looked_for(monkeypatch):
    from ms_outlook_mcp import tools
    asked = []
    monkeypatch.setattr(tools.be, "backend", lambda: NS(search_messages=lambda c, *a: asked.append(c.sender) or {}))
    search_messages(SearchMessages(sender=" ana@x.com\n"))
    assert asked == ["ana@x.com"]
    with pytest.raises(OutlookError, match="at least one criterion"):
        search_messages(SearchMessages(sender="  "))


def test_how_many_words_a_search_takes_is_said():
    for model in (SearchMessages, SearchEvents):
        assert "12 at most" in model.model_fields["text"].description


class Table:
    def __init__(self, rows):
        self.rows, self.Columns = rows, NS(Add=lambda name: None)
        self.Sort = lambda *a: None

    EndOfTable = property(lambda self: not self.rows)

    def GetRowCount(self):
        return len(self.rows)

    def GetNextRow(self):
        return self.rows.pop(0).get


def test_low_importance_is_told(monkeypatch):
    monkeypatch.setattr(win, "path_of", lambda f: "Inbox")
    b = object.__new__(WinBackend)
    b._folder = lambda path: NS(GetTable=lambda flt: Table([{"Importance": n} for n in (0, 1, 2, None)]))
    assert [m["importance"] for m in b.list_messages("Inbox", 9, 0, False)["messages"]] == ["low", "normal", "high", "normal"]
    for n, name in enumerate(("low", "normal", "high")):
        b._item = lambda id: NS(MessageClass="IPM.Note", Sender=None, SenderName="", SenderEmailAddress="", Recipients=[], Attachments=NS(Count=0), Parent=None,
                                Subject="x", Importance=n, Categories="", PropertyAccessor=None, Body="")
        assert b.get_message("1", "none", 100)["importance"] == name


def folder(name, hidden=False, *inside):
    def prop(key):
        if key != win.PR_ATTR_HIDDEN:
            raise AttributeError(key)
        return hidden
    return NS(Name=name, DefaultItemType=0, Folders=list(inside), PropertyAccessor=NS(GetProperty=prop))


def test_a_search_passes_over_hidden_folders():
    b = object.__new__(WinBackend)
    top = folder("Top", False, folder("Inbox", False, folder("Old"), folder("Sync", True)), folder("Junk rules", True))
    assert [f.Name for f in b._mail_folders(top, False)] == ["Inbox", "Old"]


class Files(list):
    Count = property(len)

    def Item(self, n):
        f = self[n - 1]
        if isinstance(f, Exception):
            raise f
        return f


def refusal(words):
    exc = RuntimeError(-2147352567, "Exception occurred.")
    exc.excepinfo = (4096, "Microsoft Outlook", words + "\r\n", None, 0, -2147024891)
    return exc


def test_an_attachment_that_cant_be_read_does_not_hide_the_others():
    def file(name):
        return NS(FileName=name, DisplayName=name, Size=5, Type=1, PropertyAccessor=None)
    b, m = object.__new__(WinBackend), NS(Attachments=Files([file("a.pdf"), refusal("Access denied."), file("b.pdf")]))
    first, broken, last = b._attachments(m)
    assert (first["name"], last["name"], last["index"]) == ("a.pdf", "b.pdf", 3)
    assert broken == {"index": 2, "name": "(an attachment Outlook can't read)", "inline": False, "error": "Access denied."}

    class Unread:
        @property
        def Count(self):
            raise refusal("Access denied.")
    assert b._attachments(NS(Attachments=Unread())) == [{"name": "(Outlook did not list the attachments)", "inline": False, "error": "Access denied."}]
    with pytest.raises(OutlookError, match=r"attachments \(Access denied\.\)\.$"):
        b._attachments(m, event=True)  # what is removed is checked against this list


def test_outlooks_own_words_for_an_error():
    assert reason(refusal("Access denied.")) == "Access denied." and unexpected(refusal("Access denied.")) == "Outlook reported: Access denied."
    assert reason(RuntimeError("no access")) == "no access" and reason(KeyError()) == "KeyError" and unexpected(RuntimeError("x")) == "Outlook reported: RuntimeError: x"
    for said in (None, "  "):
        silent = refusal("")
        silent.excepinfo, silent.hresult, silent.strerror = (4096, "Microsoft Outlook", said, None, 0, -2147221233), -2147352567, "Exception occurred."
        assert reason(silent) == "Exception occurred (0x8004010F)"
        silent.excepinfo = None
        assert unexpected(silent) == "Outlook reported: Exception occurred (0x80020009)"
    b = object.__new__(WinBackend)
    b._folder = lambda path: NS(FolderPath=r"\\Ana\Inbox", GetTable=lambda flt: (_ for _ in ()).throw(refusal("Cannot parse condition.")))
    with pytest.raises(OutlookError, match=r": Cannot parse condition\.$"):
        b.search_messages(Criteria(text="x"), "Inbox", "folder", 5)


PAGE = "<html><body><p>The price is 500.</p><blockquote type=\"cite\"><p>500 or 400?</p></blockquote></body></html>"


def test_an_edit_keeps_its_line_breaks():
    for line in ("\n", "\r\n", "\r"):
        out = edit_html_text(PAGE, [E("500.", f"600.{line}{line}Not <700>.")])[0]
        assert "<p>The price is 600.<br><br>Not &lt;700&gt;.</p>" in out
        # those `find` has at its ends, or in a line the document wraps, are no new lines
        out = edit_html_text(PAGE, [E(f"{line}The price{line}is 500.{line}", f"{line}The price{line}is 600.{line}{line}Not 700.{line}")])[0]
        assert "<p>The price is 600.<br><br>Not 700.</p>" in out
        assert "<p>The price is <br>600.<br></p>" in edit_html_text(PAGE, [E("500.", f"{line}600.{line}")])[0]
        # but one more than `find` has is
        assert "<p>The price is <br>600.<br><br></p>" in edit_html_text(PAGE, [E(f"{line}500.{line}", f"{line * 2}600.{line * 3}")])[0]
        assert "<p>The price is 600.</p>" in edit_html_text(PAGE, [E(f"{line * 2}500.{line}", f"{line}600.")])[0]
        # with spaces beside them too
        for find, new in ((f"500.{line}  ", f"600.{line}  "), (f" {line}500.", f" {line}600."), (f"500. {line}", f"600.{line}"), (f"500.{line}\t", "600.")):
            assert "<p>The price is" in (out := edit_html_text(PAGE, [E(find, new)])[0]) and "<br>" not in out


def test_an_edit_tells_what_it_left_in_the_quote():
    for edit, said in ((E("500", "600"), 1), (E("500", "600", True), 1), (E("500", "600", True, True), 0), (E("The price", "It"), 0)):
        notes = []
        edit_html_text(PAGE, [edit], notes)
        assert len(notes) == said and all("'500' is in the quoted earlier message too" in n for n in notes)


def test_the_answer_of_an_edit_on_windows():
    b, m = object.__new__(WinBackend), NS(HTMLBody=PAGE, Attachments=[], Sent=False, MessageClass="IPM.Note")
    b._item, b._options, b._finish = lambda id: m, lambda m, p: [], lambda m, files: {"id": "1"}
    out = b.update_draft(UpdateDraft(id="1", edits=[{"find": "500", "replace": "600"}]))
    assert out["edits"] == [1] and "quoted earlier message too" in out["notes"][0] and "500 or 400" in m.HTMLBody and "is 600" in m.HTMLBody
    assert "notes" not in b.update_draft(UpdateDraft(id="1", edits=[{"find": "600", "replace": "700"}]))


class Got:
    """A property or an item of Outlook for Mac."""
    def __init__(self, value=None, **parts):
        self.value, self.deleted = value, 0
        self.__dict__.update(parts)

    def get(self):
        return self.value

    def set(self, value):
        self.value = value

    def delete(self):
        self.deleted += 1


@pytest.fixture
def mac():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    b.draft = Got(content=Got(PAGE), has_html=Got(True), subject=Got("Plan"), account=Got(), attachments=Got([]),
                  to_recipients=Got([]), cc_recipients=Got([]), bcc_recipients=Got([]))
    b.message = Got(account=Got(), reply_to=lambda **kw: Got(), forward=lambda **kw: Got())
    b.app = lambda: NS(make=lambda **kw: b.draft)
    b._account = lambda name: Got(drafts=Got())
    b._message = lambda id: b.message
    b._into_drafts = lambda r, acct: b.draft
    b._draft = lambda id: b.draft
    b._summary = lambda m, unresolved: {"id": "1"}
    b._add_recipients = lambda *a: []
    b._attach = lambda m, files: None
    return b


@mac_only
def test_a_draft_that_fails_on_the_mac_is_taken_back(mac):
    class CommandError(Exception):
        errornumber = -1712
    new = NS(send_at=None, read_receipt=None, delivery_receipt=None, sensitivity=None, account="ben", body="Hi", body_format="text", signature=None,
             subject="Plan", importance="normal", to=["x@example.com"], cc=[], bcc=[], attachments=["a.pdf"], id="1")
    makes = (lambda: mac.create_draft(new), lambda: mac.respond(new, "reply", []), lambda: mac.respond(new, "forward", ["x@example.com"]))
    for make in makes:
        assert make() == {"id": "1"} and mac.draft.deleted == 0

    def refuse(*a):
        raise RuntimeError("no such file")
    mac._attach = refuse
    for n, make in enumerate(makes, 1):
        with pytest.raises(RuntimeError, match="no such file"):
            make()
        assert mac.draft.deleted == n

    def silent(*a):  # it may still be at it
        raise CommandError()
    mac._attach = silent
    for make in makes:
        with pytest.raises(CommandError):
            make()
    assert mac.draft.deleted == len(makes)

    made = Got()  # and one that never came to Drafts
    mac.message = Got(account=Got(), reply_to=lambda **kw: made, forward=lambda **kw: made)
    mac._into_drafts = refuse
    for n, make in enumerate(makes[1:], 1):
        with pytest.raises(RuntimeError, match="no such file"):
            make()
        assert made.deleted == n


@mac_only
def test_a_draft_is_changed_in_an_outlook_without_accounts(mac):
    from appscript import k

    def none(name):
        raise OutlookError("Outlook has no mail account.")
    mac._account, mac.draft.account = none, Got(k.missing_value)  # a draft kept on On My Computer
    assert mac.update_draft(UpdateDraft(id="1", subject="New"))["changed"] == ["subject"]
    with pytest.raises(OutlookError, match="no mail account"):  # to find a person by name
        mac.update_draft(UpdateDraft(id="1", subject="Newer", cc=["Ana"]))
    assert mac.draft.subject.value == "New"


@mac_only
def test_the_answer_of_an_edit_on_the_mac(mac):
    out = mac.update_draft(UpdateDraft(id="1", edits=[{"find": "500", "replace": "600\n700"}]))
    assert "quoted earlier message too" in out["notes"][0] and "is 600<br>700." in mac.draft.content.value


@mac_only
def test_the_words_of_a_search_on_the_mac():
    from ms_outlook_mcp.backend.mac import MacBackend
    b, asked = object.__new__(MacBackend), []

    class Messages:
        def __getitem__(self, test):
            asked.append(str(test))
            return self
    b._folder = lambda path: (None, NS(messages=Messages()))
    b._category_names, b.app = lambda: str, lambda: NS(messages=None)
    b._columns = lambda ref, *names, sure: [[]] * (len(names) + 1)
    b.search_messages(Criteria(text='budget "next year"'), "Inbox", "folder", 5)
    b._calendars = lambda: [(None, NS(calendar_events=Messages()), True)]
    b._at, b._event_rows = lambda acct, cal: "Ben/Calendar", lambda ref, acct: []
    day = dt.datetime(2026, 12, 1)
    b.search_events(SearchEvents(text='budget "next year"'), day, day + dt.timedelta(1))
    for test in asked:
        assert re.findall(r"plain_text_content\.contains\(u?'([^']*)'\)", test) == ["budget", "next year"]
    assert len(asked) == 2


@mac_only
def test_a_reply_that_drafts_does_not_show_is_not_left_unsaid():
    """It is in Drafts, but Outlook would not say which one it is."""
    from ms_outlook_mcp.backend.mac import MacBackend
    b, asked, moved = object.__new__(MacBackend), [], []
    slow = type("CommandError", (Exception,), {"errornumber": -1712})

    def ids(error):
        def get():
            asked.append(1)
            if len(asked) % 2 == 0:
                raise error
            return [1]
        return get
    for error, expected in ((RuntimeError("busy"), OutlookError), (slow(), slow)):
        drafts = NS(messages=NS(id=NS(get=ids(error))))
        with pytest.raises(expected) as got:
            b._into_drafts(NS(move=lambda to: moved.append(to)), NS(drafts=NS(get=lambda: drafts)))
        assert expected is slow or "Look for it in Outlook's Drafts before making another" in str(got.value) and "(busy)" in str(got.value)
    assert len(moved) == 2
