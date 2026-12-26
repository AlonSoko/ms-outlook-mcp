"""outlook_list_unanswered without Outlook: which threads wait, and what each
backend reads of a message."""

import datetime as dt
import re
import sys
from types import SimpleNamespace as NS

import pytest

import ms_outlook_mcp.backend as be
from ms_outlook_mcp.backend import links_of, parse_headers, win
from ms_outlook_mcp.backend.win import LISTED, PROPTAG, SEEN, WinBackend
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.search import Criteria, dasl
from ms_outlook_mcp.tools import call
from ms_outlook_mcp.unanswered import Seen, by_machine, threads, told, waiting

NOW = dt.datetime(2026, 12, 26, 12)
mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="needs appscript")


def at(days: float) -> str:
    return (NOW - dt.timedelta(days=days)).isoformat(timespec="seconds")


def ana(days, thread="t", to="ben", **more):
    """The user wrote this, so many days ago."""
    id = more.pop("id", f"a{days:g}")
    return Seen(id, at(days), {thread}, mine=True, to=[{n} for n in to.split()], **{"by": [{"ana ruiz", "ana@example.com"}], "topic": thread, **more})


def ben(days, thread="t", who="ben", **more):
    id = more.pop("id", f"b{days:g}")
    return Seen(id, at(days), {thread}, **{"by": [{who, f"{who}@example.com"}], "to": [{"ana ruiz"}], "topic": thread, "to_me": True, **more})


def ids(on, *seen, **more):
    return [w.last.id for w in waiting(seen, on, NOW, **more)[0]]


# -- threads ----------------------------------------------------------------
def test_messages_that_share_a_link_through_others_are_one_thread():
    a, b, c = Seen("a", at(3), {1}), Seen("b", at(2), {1, 2}), Seen("c", at(1), {2})
    other, alone = Seen("x", at(1), {9}), Seen("y", at(1), set())
    assert [[m.id for m in t] for t in threads([c, other, b, a, alone])] == [["a", "b", "c"], ["x"], ["y"]]


def test_a_draft_or_a_report_without_links_goes_to_the_last_thread_of_its_topic():
    early, late, after = ana(9, "one", id="early"), ana(5, "two", id="late"), ana(1, "three", id="after")
    for m in (early, late, after):
        m.topic = "plan"
    for kind in ("draft", "undelivered"):
        m = Seen("d", at(3), {"its own"}, kind=kind, topic="plan")
        assert {t[0].id: [x.id for x in t[1:]] for t in threads([early, late, after, m])} == {"early": [], "late": ["d"], "after": []}
        assert all(m not in t for t in threads([early, Seen("d", at(3), set(), kind=kind, topic="other")]))
        assert [len(t) for t in threads([ana(9, "", id="none"), Seen("d", at(3), set(), kind=kind, topic="")])] == [1]
    linked = Seen("d", at(3), {"one"}, kind="draft", topic="plan")
    assert [m.id for m in threads([early, late, linked])[0]] == ["early", "d"]
    assert threads([Seen("d", at(3), {"x"}, kind="draft", topic="a new one")]) == []


# -- who hasn't answered the user --------------------------------------------
@pytest.mark.parametrize("answer, listed", [
    (ben(2), False), (ben(2, place="deleted"), False), (ben(2, place="elsewhere"), False), (ben(2, kind="meeting"), False),
    (ben(2, bulk=True), False), (ben(2, to_me=None), False), (ben(4), True),
    (ben(2, place="junk"), True), (ben(2, kind="automatic"), True), (ben(2, kind="undelivered"), True), (ben(2, kind="other"), True),
    (ben(2, "another"), True)])
def test_what_counts_as_an_answer_to_the_user(answer, listed):
    assert ("a3" in ids("others", ana(3), answer)) is listed


@pytest.mark.parametrize("asked", [
    ana(3, place="deleted"), ana(3, place="elsewhere"), ana(3, kind="meeting"), ana(3, kind="other"), ana(3, kind="draft"), ben(3)])
def test_what_asks_nothing_of_others(asked):
    assert ids("others", asked) == []


def test_what_was_written_since_the_last_answer():
    found, left = waiting([ana(9), ben(8), ana(6), ana(4), ana(2), ana(1, "u", id="u")], "others", NOW)
    assert [(w.last.id, w.first.id, w.days(NOW)) for w in found] == [("u", "u", 1), ("a2", "a6", 6)] and left == {}
    assert found[1].more == {"waiting_since": at(6), "unanswered_messages": 3} and found[0].more == {}


def test_an_automatic_reply_before_a_reminder_does_not_start_the_wait_anew():
    look = {"away": "automatic", "away2": "automatic"}.get
    seen = ana(6), ben(5.999, id="away"), ana(1), ben(0.999, id="away2")
    w, = waiting(seen, "others", NOW, min_days=3, look=lambda m: look(m.id))[0]
    assert w.days(NOW) == 6 and w.more == {"waiting_since": at(6), "unanswered_messages": 2, "automatic_reply": "away2"}
    w, = waiting((ana(6), ben(5.999, id="yes"), ana(1), ben(0.999, id="away2")), "others", NOW, look=lambda m: look(m.id))[0]
    assert w.days(NOW) == 1 and w.more == {"automatic_reply": "away2"}
    asked = []
    assert ids("others", ana(6), ben(4), ana(1), look=lambda m: asked.append(m.id)) == ["a1"] and asked == []  # it took its time


def test_the_users_own_mail_from_a_mailing_list_is_no_answer():
    seen = ana(3, message_id="<x>"), ben(2.999, who="ana via team", message_id="<x>", id="copy")
    assert ids("others", *seen) == ["a3"] and ids("user", *seen) == []
    assert ids("user", ana(3, to="team", message_id="<x>", place="elsewhere"), ben(3, who="ana", message_id="<x>")) == ["b3"]  # what they wrote to a shared mailbox
    assert ids("others", ana(3), ben(2)) == []  # no ids to tell by


def test_an_answer_whose_links_lead_nowhere_goes_by_its_topic():
    first, other = ana(9, "one", id="first"), ana(4, "two", id="other")
    first.topic = other.topic = "invoice"

    def loose(days, id, link):
        return ben(days, link, id=id, topic="invoice", loose=True)
    new = ben(3, "three", id="new", topic="invoice")
    assert [[m.id for m in t] for t in threads([first, other, loose(5, "a", "x"), loose(2, "b", "y"), loose(1, "c", "y"), new])] == [
        ["first", "a"], ["other"], ["new", "b", "c"]]
    assert [[m.id for m in t] for t in threads([loose(5, "a", "x"), loose(4.5, "b", "y"), first.__class__("z", at(1), {"z"}, topic="z", loose=True)])] == [["a", "b"], ["z"]]
    assert [[m.id for m in t] for t in threads([first, loose(8, "a", "one"), other, loose(1, "b", "one")])] == [["first", "a", "b"], ["other"]]
    assert [[m.id for m in t] for t in threads([first, loose(1, "late", "one"), other, loose(3, "a", "x")])] == [["first", "late"], ["other", "a"]]
    assert [[m.id for m in t] for t in threads([first, loose(5, "a", "x"), loose(4, "b", "y")])] == [["first", "a", "b"]]
    order = [ana(9, "one", topic="t"), ana(1, "one", topic="t"), ben(5, "x", topic="t", loose=True)]
    assert [m.id for m in threads(order)[0]] == ["a9", "b5", "a1"]


def test_an_answer_to_someone_the_user_brought_in_is_none_to_the_question():
    question, passed_on = ben(5), ana(4, to="dana")
    away, dana = ben(3.9, who="dana", id="away", kind="automatic"), ben(3, who="dana", id="d3")
    assert ids("user", question, passed_on, away) == ["b5"]
    assert ids("user", question, passed_on, dana, ana(2, to="dana")) == ["b5"]
    assert ids("user", question, passed_on, dana, ana(2)) == ids("user", question, passed_on, dana, ana(2, to="dana ben")) == []
    assert ids("user", question, passed_on, ben(3, who="dana", id="d3", replied=at(2))) == ["b5"]
    # Known by name when they were asked, they answer with their address too.
    assert ids("user", question, passed_on, dana, ana(2, to="dana@example.com")) == ["b5"]
    # Who joins in on their own is no such one, and an answer to one is to all.
    assert ids("user", question, ben(4, who="dana", id="d4"), ana(3)) == ids("user", question, ben(4, who="dana", id="d4"), ana(3, to="dana")) == []
    # A forward that was never sent brought nobody in.
    assert ids("user", question, ana(4.5, to="dana", kind="draft"), ben(4, who="dana", id="d4"), ana(3, to="dana")) == []
    # The user asked both, and has answered one.
    both = ana(6, to="ben dana"), ben(5), ben(4, who="dana", id="d4")
    assert ids("user", *both, ana(3)) == ["d4"] and ids("user", *both, ana(3, to="ben dana")) == []
    assert ids("user", question, ben(4, who="dana", id="d4"), ana(3, to="dana"), person="ben") == ["b5"]


def test_who_was_asked_may_answer_from_another_address():
    home, other = [{"ben cohen", "b@home.org"}], [{"chen", "chen@example.com"}]
    for to, names in (([{"ben cohen", "ben@example.com"}], ()), ([{"ben cohen"}], ("Ben Cohen",))):
        q = ana(3)
        q.to = to
        assert ids("others", q, ben(2, by=home), person="ben@example.com", names=names) == []
        q.person = True
        assert ids("others", q, ben(2, by=other), person="ben@example.com", names=names) == ["a3"]
    assert ids("user", ben(2, by=home), person="ben@example.com", names=("Ben Cohen",)) == []
    namesake = ana(3, to="chen", by=[{"ben cohen", "me@example.com"}])  # the user has the same name
    assert ids("others", namesake, person="ben@example.com", names=("Ben Cohen",)) == []


def test_an_answer_without_links_goes_only_to_a_thread_its_writer_is_in():
    def answer(who, days=2, **more):
        return ben(days, "x", who=who, id="re", topic="invoice", loose=True, **more)
    to_ben, to_chen = ana(5, "one", topic="invoice", id="to ben"), ana(3, "two", to="chen", topic="invoice", id="to chen")
    assert ids("others", to_ben, to_chen, answer("ben")) == ["to chen"] and ids("others", to_ben, to_chen, answer("chen")) == ["to ben"]
    assert ids("others", to_ben, to_chen, answer("dana")) == ["to chen", "to ben"] and ids("user", to_ben, answer("dana")) == ["re"]
    asks = ben(5, "one", topic="invoice", id="asks")
    mine = ana(2, "x", topic="invoice", loose=True, id="mine")
    assert len(threads([asks, mine])) == 1 and len(threads([asks, ana(2, "x", to="dana", topic="invoice", loose=True)])) == 2
    assert ids("user", asks, mine) == [] and ids("user", asks, ana(2, "x", to="dana", topic="invoice", loose=True)) == ["asks"]


def test_what_the_user_deletes_deals_with_what_its_writer_asked():
    chen = ben(2, who="chen", id="c2", place="deleted")
    assert ids("user", ben(3), chen) == ["b3"]
    assert ids("user", ben(4), ben(3, place="deleted"), ben(2, who="chen", id="c2")) == ["c2"]
    assert ids("user", ben(4, place="deleted"), ben(3), chen, everything=True) == ["b3"]
    assert ids("user", ben(4), ben(2, id="away", kind="automatic", place="deleted")) == ["b4"]


def test_the_headers_of_the_newest_threads_are_looked_at_first():
    asked = []
    waiting([ben(d, str(d)) for d in (3, 1, 2)], "user", NOW, look=lambda m: asked.append(m.id))
    assert asked == ["b1", "b2", "b3"]
    asked.clear()  # and those that are too recent not at all
    waiting([ben(d, str(d)) for d in (3, 1, 2)], "user", NOW, min_days=2, look=lambda m: asked.append(m.id))
    assert asked == ["b2", "b3"]


def test_what_is_left_out_has_waited_as_long_too():
    seen = ben(6, "a", bulk=True), ben(1, "b", bulk=True), ben(6, "c", to_me=False), ben(1, "d", to_me=False)
    assert waiting(seen, "user", NOW, min_days=5)[1] == {"automatic": 1, "only_copied": 1}


def test_a_namesake_is_known_by_their_address():
    ask = {"person": "ben@example.com", "names": ("Ben",)}
    namesake = [{"ben", "ben@other.org"}]
    assert ids("user", ben(3, "a"), ben(2, "b", by=namesake), **ask) == ["b3"] and ids("user", ben(2, by=[{"ben", "/o=org/cn=ben"}]), **ask) == ["b2"]
    a, b = ana(3, "a"), ana(2, "b")
    b.to = [*namesake, {"chen"}]
    assert ids("others", a, b, **ask) == ["a3"]


def test_a_copy_of_a_message_is_not_another_one():
    w, = waiting([ana(2, message_id="<x>"), ana(2, id="copy", message_id="<x>")], "others", NOW)[0]
    assert w.more == {}


def test_what_else_is_told_of_a_thread_that_waits():
    seen = [ben(5, kind="automatic", id="old"), ana(3), ben(2.9, kind="automatic", id="away"), ben(2.8, kind="undelivered", id="ndr"),
            ben(2, place="junk", id="junk"), Seen("mine", at(1), {"t"}, kind="draft", mine=True)]
    w, = waiting(seen, "others", NOW)[0]
    assert w.more == {"automatic_reply": "away", "undelivered": "ndr", "answer_in_junk": "junk", "draft": "mine"}
    assert waiting([ana(3), Seen("mine", at(1), {"t"}, kind="draft", mine=True, place="deleted")], "others", NOW)[0][0].more == {}
    assert waiting([ana(9), ben(8.9, kind="automatic", id="old"), ben(8), ana(3)], "others", NOW)[0][0].more == {}


def test_a_quick_answer_is_looked_at_and_a_late_one_is_not():
    asked = []

    def look(m):
        asked.append(m.id)
        return "automatic" if m.id == "away" else None
    quick = dt.timedelta(minutes=15) / dt.timedelta(days=1)
    w, = waiting([ana(3), ben(3 - quick, id="away")], "others", NOW, look=look)[0]
    assert w.more == {"automatic_reply": "away"} and asked == ["away"]
    assert ids("others", ana(3), ben(3 - quick, id="yes"), look=look) == [] and asked == ["away", "yes"]
    assert ids("others", ana(3), ben(3, id="away"), look=look) == ["a3"] and ids("others", ana(3), ben(3), look=look) == []  # in the same second
    asked[2:] = []
    assert ids("others", ana(3), ben(3 - quick * 1.1, id="away"), look=look) == [] and len(asked) == 2
    assert ids("others", ana(3), ben(3 - quick, id="away"), ben(2, id="real"), look=look) == [] and len(asked) == 2
    assert ids("others", ana(3), ben(3 - quick, id="away", kind="meeting"), look=look) == [] and len(asked) == 2


# -- what the user hasn't answered --------------------------------------------
@pytest.mark.parametrize("answer, listed", [
    (ana(2), False), (ana(2, place="deleted"), False), (ana(2, place="elsewhere"), False), (ana(2, kind="meeting"), False), (ana(4), True),
    (ana(2, to=""), False),               # to someone, Outlook doesn't say whom
    (ana(2, to="chen"), True),            # passed on
    (ana(2, to="chen ben@example.com"), False), (ana(2, kind="other"), True), (ana(2, kind="draft"), True)])
def test_what_counts_as_an_answer_of_the_user(answer, listed):
    assert ("b3" in ids("user", ben(3), answer)) is listed


def test_outlook_knows_when_the_user_answered():
    assert ids("user", ben(3, replied=at(2))) == [] and ids("user", ben(3, replied=at(3))) == []
    assert ids("user", ben(5, replied=at(4)), ben(1)) == ["b1"]
    assert ids("user", ben(5), ben(3, replied=at(2)), ben(4)) == []  # all of them


@pytest.mark.parametrize("seen, listed, left", [
    ([ben(3)], ["b3"], {}), ([ben(3, to_me=None)], ["b3"], {}),
    ([ben(3, to_me=False)], [], {"only_copied": 1}), ([ben(3, bulk=True)], [], {"automatic": 1}), ([ben(3, bulk=True, to_me=False)], [], {"automatic": 1}),
    ([ben(3, place="deleted")], [], {}), ([ben(3, place="junk")], [], {}), ([ben(3, place="elsewhere")], [], {}), ([ben(3, place="elsewhere", bulk=True)], [], {}),
    ([ben(3, kind="automatic")], [], {"automatic": 1}), ([ana(4), ben(3, kind="automatic")], [], {"automatic": 1}), ([ben(3), ben(2, kind="automatic")], ["b3"], {}), ([ben(3, kind="undelivered")], [], {}), ([ben(3, kind="meeting")], [], {}),
    ([ben(3), ben(2, place="deleted")], [], {}),            # the last one deleted: dealt with
    ([ben(4), ben(3, place="deleted"), ben(2, place="junk")], [], {}),
    ([ben(3, place="deleted"), ben(2)], ["b2"], {}), ([ben(3), ben(2, to_me=False)], ["b3"], {}), ([ben(3), ben(2, bulk=True)], ["b3"], {})])
def test_what_waits_for_the_user(seen, listed, left):
    found, out = waiting(seen, "user", NOW)
    assert [w.last.id for w in found] == listed and out == left


def test_everything_takes_in_newsletters_and_copies():
    seen = ben(3, "a", bulk=True), ben(2, "b", to_me=False), ben(1, "c", place="deleted"), ben(4, "d", kind="automatic")
    assert ids("user", *seen, everything=True) == ["b2", "b3", "b4"]
    assert waiting(seen, "user", NOW, everything=True, look=lambda m: "automatic")[1] == {}


def test_the_headers_of_what_waits_for_the_user_are_looked_at():
    def look(m):
        return "automatic" if m.id.startswith("bot") else None
    found, left = waiting([ben(3, "a", id="bot1"), ben(3, "b"), ben(2, "b", id="bot2"), ben(1, "b", id="bot3")], "user", NOW, look=look)
    assert [w.last.id for w in found] == ["b3"] and left == {"automatic": 1}


def test_for_the_user_only_a_draft_is_told_besides():
    seen = [ben(3), ben(2.9, kind="automatic", id="x"), ben(2, place="junk", id="j"), Seen("d", at(1), {"t"}, kind="draft", mine=True)]
    assert waiting(seen, "user", NOW)[0][0].more == {"draft": "d"}


# -- a person, and how long ---------------------------------------------------
@pytest.mark.parametrize("person, names, listed", [
    ("chen", (), ["a3"]), ("CHEN", (), ["a3"]), ("he", (), ["a3"]), ("ben", (), []), ("dana", (), []),
    ("wei@example.com", (), []), ("wei@example.com", ("Chen",), ["a3"]), ("chen@example.com", (), []), ("recipients", (), [])])
def test_only_what_one_person_was_asked(person, names, listed):
    """Ben has answered and Chen has not."""
    assert ids("others", ana(3, to="ben chen /o=org/cn=recipients/cn=chen"), ben(2), person=person, names=names) == listed


def test_only_what_one_person_asks():
    seen = ben(3, "a"), ben(2, "b", "chen", id="c2"), ben(1, "c", id="c1", who="reuben")
    assert ids("user", *seen, person="Ben@Example.com") == ["b3"] and ids("user", *seen, person="chen") == ["c2"]
    assert ids("user", *seen, person="ben") == ["c1", "b3"]
    assert ids("user", ben(3), ana(2, to="chen"), ben(1, who="chen", id="c1"), person="ben") == ["b3"]


def test_an_automatic_reply_of_someone_else_is_not_the_persons():
    seen = [ana(3, to="ben chen"), ben(2.9, who="dana", kind="automatic", id="x"), ben(2.8, who="dana", place="junk", id="j"), ben(2.7, who="postmaster", kind="undelivered", id="n")]
    assert waiting(seen, "others", NOW, person="chen")[0][0].more == {"undelivered": "n"}


def test_only_what_has_waited_long_enough():
    seen = ana(5, "a"), ana(1, "a"), ana(4.5, "b"), ana(3.9, "c")  # reminded yesterday, and still without an answer
    assert ids("others", *seen, min_days=5) == ["a1"] and ids("others", *seen, min_days=4) == ["a1", "a4.5"]
    assert waiting([ana(-0.1)], "others", NOW)[0][0].days(NOW) == 0


def test_told():
    found, _ = waiting([ana(6), ana(2)], "others", NOW)
    for received in (at(2), None):
        assert told(found, {"a2": {"id": "a2", "received": received}}, NOW) == [
            {"id": "a2", "received": at(2), "waiting_days": 6, "waiting_since": at(6), "unanswered_messages": 2}]


@pytest.mark.parametrize("address, machine", [
    ("no-reply@x.com", True), ("noreply@x.com", True), ("do_not_reply@x.com", True), ("DoNotReply@x.com", True), ("calendar-noreply@x.com", True),
    ("no.reply+42@x.com", True), ("notifications@x.com", True), ("alert@x.com", True), ("bounces+a=b@x.com", True), ("newsletter@x.com", True),
    ("ben@x.com", False), ("noah@x.com", False), ("norepl@x.com", False), ("ben@no-reply.com", False), ("alerta@x.com", False), ("", False), (None, False)])
def test_addresses_nobody_reads(address, machine):
    assert by_machine(address) is machine


@pytest.mark.parametrize("headers, by, bulk", [
    ("Subject: a", None, False), ("", None, False), ("Auto-Submitted: no", None, False), ("Auto-Submitted: auto-replied", "automatic", False),
    ("Auto-Submitted: Auto-Generated; x=y", "automatic", False), ("Auto-Submitted: no (by hand)", None, False), ("X-Autoreply: yes", "automatic", False), ("X-Autorespond: a", "automatic", False),
    ("List-Unsubscribe: <https://a>", None, True), ("Precedence: bulk", None, True), ("Precedence: List", None, True), ("Precedence: normal", None, False),
    ('Content-Type: multipart/report; report-type="delivery-status"', "undelivered", False),
    ("Content-Type: multipart/report;\r report-type=disposition-notification\rAuto-Submitted: auto-replied", "other", False)])
def test_headers_tell_what_a_program_sent(headers, by, bulk):
    h = parse_headers(headers)
    assert (h["by"], h["bulk"]) == (by, bulk)


def test_the_links_of_a_message():
    assert links_of({"mid": "<a>", "irt": "<b>", "refs": ["<c>"], "index": "x"}) == {("id", "<a>"), ("id", "<b>"), ("id", "<c>"), ("index", "x")}
    assert links_of({"mid": None, "irt": None, "refs": [], "index": None}) == set()


# -- the tool -----------------------------------------------------------------
class Asked:
    def setup_thread(self): ...
    def teardown_thread(self): ...

    def unanswered(self, *a):
        self.got = a
        return {"messages": []}


def test_the_tool_asks_the_backend(monkeypatch):
    b = Asked()
    monkeypatch.setattr(be, "_backend", b)
    monkeypatch.setattr(be, "_worker", None)
    call("outlook_list_unanswered", {})
    on, since, now, min_days, person, names, store, everything, limit, offset, preview = b.got
    assert (on, min_days, person, names, store, everything, limit, offset, preview) == ("others", 0, None, (), None, False, 25, 0, 150)
    assert abs(now - dt.datetime.now()) < dt.timedelta(minutes=1) and now.microsecond == 0
    assert since == dt.datetime.combine(now.date() - dt.timedelta(days=30), dt.time())
    call("outlook_list_unanswered", {"waiting_on": "user", "person": "Ben Cohen <ben@example.com>", "days": 7, "min_days": 6, "store": "S",
                                     "include_all": True, "limit": 5, "offset": 10, "preview_chars": 0})
    assert b.got[0] == "user" and b.got[3:] == (6, "ben@example.com", ("Ben Cohen",), "S", True, 5, 10, 0)
    call("outlook_list_unanswered", {"person": "  "})
    assert b.got[4] is None
    with pytest.raises(OutlookError, match="less than `days`"):
        call("outlook_list_unanswered", {"days": 7, "min_days": 7})


# -- Windows --------------------------------------------------------------------
ANA_EX = "/O=ORG/CN=RECIPIENTS/CN=ana"


class Table:
    """The table of a folder's messages that a filter with dates gives."""

    def __init__(self, rows, flt, log):
        def within(when):
            utc = when and when.astimezone(dt.timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
            return utc and all(utc >= t if how == ">=" else utc < t for how, t in re.findall(r"datereceived\" (>=|<) '([^']+)'", flt))
        self.rows, self.names, self.at = [r for r in rows if within(r["ReceivedTime"])], ["EntryID"], 0
        self.Columns = NS(RemoveAll=self.names.clear, Add=self.names.append)
        self.Sort = lambda by, down: self.rows.sort(key=lambda r: r["ReceivedTime"], reverse=down)
        self.GetRowCount = lambda: len(self.rows)
        log.append(flt)

    EndOfTable = property(lambda self: self.at >= len(self.rows))

    def GetArray(self, n):
        part = self.rows[self.at:self.at + min(n, 2)]  # fewer than asked for
        self.at += len(part)
        return tuple(tuple(r.get(name) for name in self.names) for r in part)


def row(id, days, who="ben", to="Ana Ruiz", thread=b"t", **more):
    sender = {"from": "Ana Ruiz", "address": ANA_EX, "for": "Ana Ruiz", "for_address": ANA_EX} if who == "ana" else \
        {"from": who.title(), "address": f"{who}@example.com", "smtp": f"{who}@example.com", "for": who.title(), "for_smtp": f"{who}@example.com"}
    known = {**sender, "id": id, "when": NOW - dt.timedelta(days=days), "class": "IPM.Note", "flags": 1, "to": to, "cc": "", "topic": "Plan",
             "thread": memoryview(thread), "tracked": True, "message": f"<{id}>", **more}
    return {**{SEEN[k]: v for k, v in known.items()}, "Subject": known.get("subject", "Plan"), LISTED["importance"]: 1}


def folder(path, *rows, log=None):
    log = [] if log is None else log
    return NS(FolderPath="\\\\" + path.replace("/", "\\"), rows=list(rows), log=log, path=path,
              GetTable=lambda flt, rows=rows: Table(rows, flt, log))


def entry(address, *smtp, **more):
    """Someone in Exchange's address book; the first address is their main one."""
    proxies = ["SIP:x@example.com", *(("SMTP:" if i == 0 else "smtp:") + a for i, a in enumerate(smtp))]
    return NS(Address=address, GetExchangeUser=lambda: NS(PrimarySmtpAddress=smtp[0], PropertyAccessor=NS(GetProperty=lambda tag: proxies)), **more)


def outlook(monkeypatch, folders, others=(), owner=(), headers=None, kind=0, recipients=None):
    """A Windows Outlook; `folders` are those of the store asked for, `others`
    (name, kind of store, its folders)."""
    monkeypatch.setattr(win, "path_of", lambda f: f.path)
    b = object.__new__(WinBackend)
    stores = {"Ana": NS(StoreID="Ana", DisplayName="Ana", ExchangeStoreType=kind, folders=folders, GetRootFolder=lambda: "Ana")}
    for name, k, fs in others:
        stores[name] = NS(StoreID=name, ExchangeStoreType=k, folders=fs, GetRootFolder=lambda name=name: name)
    accounts = [NS(SmtpAddress="Ana@example.com", CurrentUser=NS(AddressEntry=entry(ANA_EX, "Ana@example.com", "Aliased@example.com"), Name="Ana Ruiz"))]
    b.session = lambda: NS(DefaultStore=stores.get("Own", stores["Ana"]), Accounts=accounts)
    b._store = lambda name: stores["Ana"]
    b._owner = lambda store: set(owner) if store.StoreID == "Ana" else set()
    b._open_stores = lambda: [NS(id=i, name=i, why=None, store=s) for i, s in stores.items()] + [NS(id="Lost", name="Lost", why="gone", store=None)]
    tops = {3: "Deleted Items", 23: "Junk Email", 20: "Sync Issues", 5: "Sent Items"}
    b._own_folder = lambda store, k: next((f for f in store.folders if f.path.partition("/")[2] == tops[k]), None)
    b._cached_mail_folders = lambda root, scope: stores[root].folders
    b.opened = []

    def item(id):
        b.opened.append(id)
        if id in (recipients or {}):
            return NS(**recipients[id])
        if id not in (headers or {}):
            raise ValueError("no such property")
        return NS(PropertyAccessor=NS(GetProperty=lambda tag: headers[id] if tag == PROPTAG + "007D001F" else None))
    b._item = item
    return b


def ask(b, on="others", **more):
    a = {"min_days": 0, "person": None, "names": (), "store": None, "everything": False, "limit": 25, "offset": 0, "preview": 0, **more}
    return b.unanswered(on, NOW - dt.timedelta(days=30), NOW, **a)


def test_windows_tells_who_has_not_answered(monkeypatch):
    sent = folder("Ana/Sent Items", row("q", 3, "ana", "Ben; Chen"), row("done", 3, "ana", "Ben", b"u"))
    b = outlook(monkeypatch, [folder("Ana/Inbox"), sent, folder("Ana/Deleted Items/Old", row("yes", 2, thread=b"u"))])
    r = ask(b)
    assert {k: v for k, v in r.items() if k != "messages"} == {
        "waiting_on": "others", "since": "2026-11-26", "total": 1, "offset": 0, "count": 1, "more": False}
    assert r["messages"] == [{"id": "q", "folder": "Ana/Sent Items", "subject": "Plan", "from": "Ana Ruiz", "received": at(3), "unread": False,
                              "categories": [], "importance": "normal", "has_attachments": False, "kind": "IPM.Note", "to": "Ben; Chen", "waiting_days": 3}]
    assert "datereceived" in sent.log[0] and sent.log[0] != sent.log[1]  # the page alone is read again


def test_windows_reads_for_a_page_only_the_days_its_messages_are_from(monkeypatch):
    log, times = [], (1, 1.5, 9, 9.9, 20)
    rows = [row(f"q{t}", t, "ana", "Ben", str(t).encode()) for t in times]
    b = outlook(monkeypatch, [folder("Ana/Sent Items", *rows, log=log), folder("Ana/Work", row("w", 9.5, "ana", "Ben", b"w"))])
    assert [m["id"] for m in ask(b)["messages"]] == ["q1", "q1.5", "q9", "w", "q9.9", "q20"]
    day = dt.timedelta(days=1)
    assert log[1:] == ["@SQL=" + dasl(Criteria(since=NOW - a * day, until=NOW - z * day + dt.timedelta(minutes=1))) for a, z in ((20, 20), (9.9, 9), (1.5, 1))]


def test_windows_a_message_in_the_middle_of_a_minute(monkeypatch):
    b = outlook(monkeypatch, [folder("Ana/Sent Items", row("q", 3 - 20 / 86400, "ana", "Ben"), row("p", 3 - 59 / 86400, "ana", "Ben", b"u"))])
    r = ask(b)
    assert [m["id"] for m in r["messages"]] == ["p", "q"] and r["total"] == r["count"] == 2


def test_windows_pages_and_reads_each_folder_once_for_a_page(monkeypatch):
    log = []
    sent = folder("Ana/Sent Items", *(row(f"q{i}", i, "ana", "Ben", bytes([i])) for i in range(1, 8)), log=log)
    b = outlook(monkeypatch, [sent])
    r = ask(b, limit=3, offset=2)
    assert [m["id"] for m in r["messages"]] == ["q3", "q4", "q5"] and (r["total"], r["count"], r["more"]) == (7, 3, True)
    page = Criteria(since=NOW - dt.timedelta(days=5), until=NOW - dt.timedelta(days=3) + dt.timedelta(minutes=1))
    assert log == ["@SQL=" + dasl(c) for c in (Criteria(since=NOW - dt.timedelta(days=30)), page)]
    assert ask(b, limit=3, offset=4)["more"] is False


def seen(monkeypatch, place="", its=("ana@example.com", ANA_EX.casefold()), called=("ana ruiz",), **more):
    more = {"id": "x", "days": 3, **more}
    f = folder("Ana/F", row(**more))
    got = outlook(monkeypatch, [f])._seen_in(f, place, NOW - dt.timedelta(days=30), set(its), set(called))
    return got[0] if got else None


@pytest.mark.parametrize("more, kind, mine", [
    ({}, "mail", False), ({"who": "ana", "to": "Ben"}, "mail", True), ({"class": "IPM.Note.SMIME.MultipartSigned"}, "mail", False),
    ({"class": "IPM.Schedule.Meeting.Request"}, "meeting", False), ({"class": "IPM.Note.Rules.OofTemplate.Microsoft"}, "automatic", False),
    ({"class": "REPORT.IPM.Note.NDR"}, "undelivered", False), ({"class": "REPORT.IPM.Note.IPNRN"}, "other", False), ({"class": "REPORT.IPM.Note.DR"}, "other", False),
    ({"who": "postmaster"}, "undelivered", False), ({"who": "ana", "flags": 9, "to": "Ben"}, "draft", True), ({"who": "ben", "flags": 8}, "draft", True),
    ({"class": "IPM.Schedule.Meeting.Request", "flags": 8}, "other", True),
    ({"who": "ana", "to": "Ana Ruiz"}, "other", True), ({"who": "ana", "to": "Ana Ruiz", "cc": "Ben"}, "mail", True), ({"who": "ana", "to": ""}, "mail", True),
    ({"who": "ana", "to": "'ana@example.com'"}, "other", True), ({"who": "ana", "to": "Ana Ruiz; Ben"}, "mail", True), ({"flags": None}, "mail", False)])
def test_windows_what_kind_of_message_it_is(monkeypatch, more, kind, mine):
    m = seen(monkeypatch, **more)
    assert (m.kind, m.mine) == (kind, mine)


@pytest.mark.parametrize("more", [{"class": "IPM.Appointment"}, {"class": "IPM.Contact"}, {"class": None}, {"when": None}])
def test_windows_what_is_no_message(monkeypatch, more):
    assert seen(monkeypatch, **more) is None


def test_windows_what_it_reads_of_a_message(monkeypatch):
    m = seen(monkeypatch, to="Ana Ruiz; Chen Wei", cc="Dana", answers="<a>", refs="<b> <c> <cut", to_me=False, list="<https://stop>", topic="RE: Plan")
    assert m.links == {("id", "<x>"), ("id", "<a>"), ("id", "<b>"), ("id", "<c>"), ("thread", b"t")}
    assert m.by == [{"ben", "ben@example.com"}] and m.to == [{"ana ruiz"}, {"chen wei"}, {"dana"}] and m.to_me is None and m.bulk and not m.loose
    assert (m.when, m.message_id, m.topic, m.place, m.replied) == (at(3), "<x>", "plan", "", "")
    m = seen(monkeypatch, thread=b"", message=None, topic=None)
    assert m.links == set() and m.topic == "" and not m.bulk
    assert seen(monkeypatch, who="no-reply").bulk and seen(monkeypatch, who="no-reply", smtp=None).bulk


@pytest.mark.parametrize("to_me, cc_me, told", [(True, False, True), (True, True, True), (False, True, False), (False, False, None), (None, None, None)])
def test_windows_a_member_of_a_group_is_not_only_copied(monkeypatch, to_me, cc_me, told):
    assert seen(monkeypatch, to_me=to_me, cc_me=cc_me).to_me is told


def test_windows_the_conversation_id_counts_only_where_exchange_keeps_track(monkeypatch):
    m = seen(monkeypatch, tracked=None)
    assert m.links == {("id", "<x>")} and not m.loose
    for more in ({"prefix": "RE: "}, {"answers": "<a>"}, {"refs": "<a>"}):
        assert seen(monkeypatch, tracked=False, **more).loose and not seen(monkeypatch, **more).loose
    # All mail with one subject has the same id there. Ben has answered; Chen writes of something else.
    q, yes, chen = row("q", 5, "ana", "Ben", tracked=None), row("yes", 4, answers="<q>", tracked=None), row("c", 3, "chen", tracked=None)
    b = outlook(monkeypatch, [folder("Ana/Sent Items", q), folder("Ana/Inbox", chen)])
    assert [m["id"] for m in ask(b)["messages"]] == ["q"] and [m["id"] for m in ask(b, "user")["messages"]] == ["c"]
    b = outlook(monkeypatch, [folder("Ana/Sent Items", {**q, SEEN["message"]: None}), folder("Ana/Inbox", yes, chen)])  # the sent copy has no id
    assert ask(b)["messages"] == [] and [m["id"] for m in ask(b, "user")["messages"]] == ["c", "yes"]


@pytest.mark.parametrize("text, people", [
    (None, []), (" ; ", []), ("Ben; Chen Wei", [{"ben"}, {"chen wei"}]), ("'ben@example.com'", [{"ben@example.com"}]), ('"Ben Cohen"', [{"ben cohen"}]),
    ("Ben Cohen (Ben@example.com)", [{"ben cohen", "ben@example.com"}]), ("'Ben' <ben@example.com>; X", [{"ben", "ben@example.com"}, {"x"}]),
    ("<ben@example.com>", [{"ben@example.com"}]), ("Ben (Sales)", [{"ben (sales)"}]), ("O'Neil", [{"o'neil"}]),
    ("נטע צ'", [{"נטע צ'"}]), ("''", []), ("'Ben'; Dana'", [{"ben"}, {"dana'"}])])
def test_windows_the_people_a_message_went_to(text, people):
    assert win._people(text) == people


def test_windows_a_long_list_of_recipients_is_read_whole(monkeypatch):
    many = "; ".join(f"Colleague {i}" for i in range(30))
    assert not win._cut("x" * 254) and win._cut("x" * 255) and win._cut("\U0001F600" * 127 + "x") and not win._cut(None)
    q = row("q", 3, "ana", many[:255])
    whole = {"q": {"To": many + "; Chen Wei", "CC": "Dana"}}
    b = outlook(monkeypatch, [folder("Ana/Sent Items", q, row("p", 3, "ana", "Ben", b"u"))], recipients=whole)
    assert [m["id"] for m in ask(b, person="chen")["messages"]] == ["q"] == [m["id"] for m in ask(b, person="dana")["messages"]]
    assert set(b.opened) == {"q"}
    b = outlook(monkeypatch, [folder("Ana/Sent Items", {**q, SEEN["to"]: "Ben", SEEN["cc"]: many[:255]})], recipients={"q": {"To": "Ben", "CC": many + "; Chen"}})
    assert [m["id"] for m in ask(b, person="chen")["messages"]] == ["q"]
    b = outlook(monkeypatch, [folder("Ana/Sent Items", q)])  # it can't be opened
    assert [m["id"] for m in ask(b, person="colleague 3")["messages"]] == ["q"]
    b = outlook(monkeypatch, [folder("Ana/Inbox", row("x", 3, to=many[:255]))])
    assert [m["id"] for m in ask(b, "user")["messages"]] == ["x"] and b.opened == ["x"]  # only for its headers


def test_windows_a_folder_that_can_not_be_read(monkeypatch):
    sent, closed = folder("Ana/Sent Items", row("q", 3, "ana", "Ben")), folder("Ana/Private")
    closed.GetTable = lambda flt: 1 / 0
    r = ask(outlook(monkeypatch, [sent, closed]))
    assert [m["id"] for m in r["messages"]] == ["q"] and r["not_read"] == ["Ana/Private"]
    b = outlook(monkeypatch, [sent], [("File", 3, None)])
    walk = b._cached_mail_folders
    b._cached_mail_folders = lambda root, scope: 1 / 0 if root == "File" else walk(root, scope)
    r = ask(b)
    assert [m["id"] for m in r["messages"]] == ["q"] and r["not_read"] == ["File"]
    with pytest.raises(OutlookError, match="every mail folder in 'Ana'"):
        ask(outlook(monkeypatch, [closed, folder("Ana/Sync Issues", row("s", 3))]))


@pytest.mark.parametrize("verb, told", [(102, True), (103, True), (104, False), (None, False)])
def test_windows_knows_when_the_user_replied(monkeypatch, verb, told):
    when = dt.datetime(2026, 12, 25, 10, tzinfo=dt.timezone.utc)
    here = when.astimezone().replace(tzinfo=None).isoformat(timespec="seconds")
    assert seen(monkeypatch, verb=verb, verb_time=when).replied == (here if told else "")
    assert seen(monkeypatch, verb=verb).replied == (at(3) if told else "")
    assert seen(monkeypatch, verb=verb, verb_time=dt.datetime(4501, 1, 1)).replied == (at(3) if told else "")  # Outlook's "none"


SUPPORT = {"for": "Support", "for_address": "/o=org/cn=support"}


@pytest.mark.parametrize("place, its, more, told", [
    ("sent", "ana", {"who": "ana", "to": "Ben"}, (True, "")), ("sent", "ana", {"who": "old-alias", "to": "Ben"}, (True, "")),
    ("sent", "ana", {"who": "ana", "to": "Ben", **SUPPORT}, (True, "elsewhere")),              # sent for the team: it gets the answers
    ("sent", "ana", {"who": "ana", "to": "Ben", "for": "support@example.com", "for_address": ""}, (True, "elsewhere")),
    ("for it", "support", {"who": "ana", "to": "Ben", **SUPPORT}, (True, "")), ("for it", "support", {"who": "ana", "to": "Ben"}, (True, "elsewhere")),
    ("for it", "support", {"who": "old-alias", "to": "Ben"}, (True, "elsewhere")),
    ("for it", "support", {"who": "ana", "to": "Ben", "for": "Support", "for_address": ""}, (True, "")),
    ("for it", "support", {"who": "ana", "to": "Ana Ruiz", **SUPPORT}, (True, "")),
    ("", "support", {"who": "ana", "to": "Support"}, (False, "")), ("", "support", {"who": "ana", "to": "Ben", **SUPPORT}, (True, "")),
    ("sent", "ana", {"who": "ana", "to": "Ben", "for": "aliased@example.com", "for_address": "aliased@example.com"}, (True, "")),
    ("", "ana", {"who": "ana", "to": "Ana Ruiz", **SUPPORT}, (False, "")),
    ("deleted", "ana", {}, (False, "deleted")), ("junk", "ana", {}, (False, "junk")), ("deleted", "ana", {"who": "ana", "to": "Ben"}, (True, "deleted")),
    ("elsewhere", "ana", {}, (False, "elsewhere")), ("elsewhere", "ana", {"who": "ana", "to": "Ben"}, (True, "elsewhere"))])
def test_windows_whose_message_it_is(monkeypatch, place, its, more, told):
    its, called = (("ana@example.com", "aliased@example.com", ANA_EX.casefold()), ("ana ruiz",)) if its == "ana" else (("/o=org/cn=support", "support", "support@example.com"), ())
    m = seen(monkeypatch, place, its, called, **more)
    assert (m.mine, m.place) == told and m.kind == "mail"


def test_windows_finds_answers_in_data_files_and_tells_which_it_could_not_read(monkeypatch):
    q, answer = row("q", 3, "ana", "Ben"), row("a", 2)
    bad = folder("Bad/x")
    bad.GetTable = lambda flt: 1 / 0
    shared = folder("Team/Inbox", answer)
    b = outlook(monkeypatch, [folder("Ana/Sent Items", q)], [("Team", 1, [shared]), ("Bad", 3, [bad])])
    r = ask(b)
    assert [m["id"] for m in r["messages"]] == ["q"] and r["not_read"] == ["Bad/x"] and shared.log == []  # the shared one is slow
    b = outlook(monkeypatch, [folder("Ana/Sent Items", q)], [("File", 3, [folder("File/2026", answer)])])
    assert ask(b)["messages"] == [] and "not_read" not in ask(b)


def test_windows_a_data_file_is_seen_with_the_users_own_mailbox(monkeypatch):
    own = [folder("Own/Inbox", row("a", 2)), folder("Own/Sent Items", row("r", 1, "ana", "Dana", b"u"))]
    b = outlook(monkeypatch, [folder("Ana/2026", row("q", 3, "ana", "Ben"), row("open", 3, "ana", "Ben", b"v"))], [("Own", 0, own)], kind=3)
    assert [m["id"] for m in ask(b)["messages"]] == ["open"]


def test_windows_a_shared_mailbox_is_seen_with_the_users_sent_items(monkeypatch):
    inbox = folder("Ana/Inbox", row("q", 3, "ana", "Support", b"u"), row("p", 3, to="Support"))
    own = [folder("Own/Inbox", row("other", 3, thread=b"x")), folder("Own/Sent Items", row("r", 2, "ana", "Ben", **SUPPORT), row("mine", 2, "ana", "Dana", b"w"),
                                                                       row("to ana", 1, "ana", "Ana Ruiz", b"y", **SUPPORT))]
    b = outlook(monkeypatch, [inbox], [("Own", 0, own)], owner=["/o=org/cn=support", "support"], kind=1)
    assert [m["id"] for m in ask(b, "user")["messages"]] == ["q"]
    assert [m["id"] for m in ask(b)["messages"]] == ["to ana", "r"] and own[0].log == []


def test_windows_the_users_own_mailbox_goes_by_all_their_accounts(monkeypatch):
    q = row("q", 3, "ana", "Ben", address="ana@example.com", for_address="ana@example.com")
    b = outlook(monkeypatch, [folder("Ana/Projects", q)], owner=[ANA_EX.casefold(), "ana ruiz"])
    assert [m["id"] for m in ask(b)["messages"]] == ["q"]


def test_windows_leaves_sync_issues_alone(monkeypatch):
    aside = folder("Ana/Sync Issues/Conflicts", row("a", 2))
    similar = folder("Ana/Sync Issues 2", row("z", 9, "ana", "Ben", b"z"))
    b = outlook(monkeypatch, [folder("Ana/Sent Items", row("q", 3, "ana", "Ben")), folder("Ana/Sync Issues"), aside, similar])
    assert [m["id"] for m in ask(b)["messages"]] == ["q", "z"] and aside.log == []


def test_windows_looks_at_the_headers_of_a_quick_answer(monkeypatch):
    fs = [folder("Ana/Sent Items", row("q", 3, "ana", "Ben")), folder("Ana/Inbox", row("away", 2.999))]
    b = outlook(monkeypatch, fs, headers={"away": "Auto-Submitted: auto-replied\r\n"})
    assert ask(b)["messages"][0]["automatic_reply"] == "away" and b.opened == ["away"]
    b = outlook(monkeypatch, fs, headers={"away": "Subject: yes\r\n"})
    assert ask(b)["messages"] == [] and b.opened == ["away"]
    b = outlook(monkeypatch, fs)  # no headers: from a colleague
    assert ask(b)["messages"] == [] and b.opened == ["away"]


def test_windows_looks_at_headers_for_ten_seconds_at_most(monkeypatch):
    clock = iter([0, *range(1, 100)])
    monkeypatch.setattr(win.time, "monotonic", lambda: next(clock) * 4)
    b = outlook(monkeypatch, [folder("Ana/Inbox", *(row(f"b{i}", i, thread=bytes([i])) for i in range(1, 7)))],
                headers={f"b{i}": "Auto-Submitted: auto-generated\r\n" for i in range(1, 7)})
    r = ask(b, "user")
    assert len(b.opened) == 2 and r["total"] == 4 and r["left_out"] == {"automatic": 2} and r["not_checked"] == 4


def test_windows_an_address_goes_by_its_names(monkeypatch):
    b = outlook(monkeypatch, [folder("Ana/Sent Items", row("q", 3, "ana", "Benjamin C.; Chen"))])
    b._names_of = lambda address, given: [*given, "Benjamin C."]
    r = ask(b, person="ben@example.com", names=("Ben",))
    assert [m["id"] for m in r["messages"]] == ["q"] and "'Ben', 'Benjamin C.'" in r["note"]
    r = ask(b, person="chen")
    assert [m["id"] for m in r["messages"]] == ["q"] and "note" not in r
    assert "note" not in ask(b, "user", person="ben@example.com")  # a sender's address is known
    assert "give a whole address" in ask(b, person="@example.com")["note"] and "note" not in ask(b, "user", person="@example.com")


def test_windows_a_message_that_moves_meanwhile(monkeypatch):
    sent = folder("Ana/Sent Items", row("q", 3, "ana", "Ben"), row("p", 2, "ana", "Ben", b"u"))
    b, tables = outlook(monkeypatch, [sent]), []

    def table(flt):
        tables.append(flt)
        return Table(sent.rows if len(tables) != 2 else sent.rows[:1], flt, [])
    sent.GetTable = table
    assert [m["id"] for m in ask(b)["messages"]] == ["p", "q"] and len(tables) == 4  # all is read again
    sent.GetTable = lambda flt: Table(sent.rows if (tables.append(flt) or len(tables)) % 2 else sent.rows[:1], flt, [])
    tables.clear()
    r = ask(b)
    assert [m["id"] for m in r["messages"]] == ["q"] and len(tables) == 4  # once more, and no further
    assert (r["total"], r["count"], r["more"]) == (2, 1, False) and "not_checked" not in r


def test_windows_who_the_user_and_the_owner_of_a_mailbox_are():
    b = object.__new__(WinBackend)

    class Out:
        SmtpAddress = "Old@example.com"
        CurrentUser = property(lambda self: 1 / 0)
    ana_, team = entry("/O=ANA", "Ana@example.com", "Alias@example.com"), entry("/O=ORG/CN=Support", "Support@example.com", "Help@example.com", Name="Support")
    ids = []
    b.session = lambda: NS(Accounts=[NS(SmtpAddress="Ana@pop.example.com", CurrentUser=NS(AddressEntry=ana_, Name="Ana Ruiz")), Out(), NS(SmtpAddress="", CurrentUser=None)],
                           GetAddressEntryFromID=lambda id: ids.append(id) or team)
    assert b._user() == ({"ana@pop.example.com", "/o=ana", "ana@example.com", "alias@example.com", "old@example.com"}, {"ana ruiz"})
    store = NS(PropertyAccessor=NS(GetProperty=lambda tag: b"\x01\xab"))
    assert b._owner(store) == {"/o=org/cn=support", "support", "support@example.com", "help@example.com"} and ids == ["01AB"]
    team.GetExchangeUser = lambda: NS(PrimarySmtpAddress="Support@example.com")  # and the other ones can't be had
    assert b._owner(store) == {"/o=org/cn=support", "support", "support@example.com"}
    team.GetExchangeUser = lambda: None
    assert b._owner(store) == {"/o=org/cn=support", "support"}
    assert b._owner(NS()) == set()


# -- the Mac --------------------------------------------------------------------
def letter(id, days, who="ben", to=("ana",), thread="<t>", **more):
    """A message as the Mac's Outlook has it."""
    from appscript import k
    from test_mac_mail import plain

    def person(name):
        return {k.name: name.title(), k.address: f"{name}@example.com"}
    more = {"headers": f"Message-ID: <{id}>\rIn-Reply-To: {thread}\r", "cc": (), **more}
    return {**plain(), "id": id, "time_received": NOW - dt.timedelta(days=days), "time_sent": NOW - dt.timedelta(days=days), "class_": k.incoming_message,
            "was_sent": True if who == "ana" else k.missing_value, "subject": "Plan", "sender": person(who), "is_read": True, "category": [], "attachments": [],
            "to_recipients": [person(n) for n in to], "cc_recipients": [person(n) for n in more.pop("cc")], **more}


def mac(folders, here=(), asked=None, between=None, account=True):
    """A Mac Outlook with these folders, (name, messages, folders in it), in the
    account and On My Computer. Its default folders go by their names."""
    pytest.importorskip("appscript")
    from test_mac_mail import Messages, Prop, program

    from ms_outlook_mcp.backend.mac import MacBackend, ThisMac
    asked, n = [] if asked is None else asked, iter(range(1, 99))

    def make(name, rows, inside=()):
        fs = [make(*f) for f in inside]
        f = NS(rows=rows, name=Prop(lambda: name), id=Prop(lambda i=next(n): i), messages=Messages(lambda: rows, asked, between), mail_folders=Prop(lambda: fs), title=name)
        f.all = [f, *(g for h in fs for g in h.all)]
        return f

    def place(folders, cls=NS):
        tops = [make(*f) for f in folders]
        a = cls.__new__(cls)
        a.mail_folders, a.email_address, a.all = Prop(lambda: tops), Prop(lambda: "Ana@Example.com"), [g for f in tops for g in f.all]
        return a
    acct, own = place(folders), place(here, ThisMac)
    b = object.__new__(MacBackend)
    app = program(lambda: [{**r, "folder": f.id.get()} for f in acct.all + own.all for r in f.rows], [], asked)
    b.app = lambda: app
    b._accounts = lambda: [("exchange", acct)] if account else []
    b._account = lambda name: acct
    b._this_mac = lambda name=None: own if name == "On My Computer" else None
    b._used_here = lambda: [own] if here else []
    b._default_folder = lambda a, name: next((f for f in a.all if f.title == name), None)
    b._folder_path = lambda f: "Ana/" + f.title
    b._category_names = lambda: str
    return b


@mac_only
def test_the_mac_tells_who_has_not_answered():
    b = mac([("Inbox", [letter(9, 2, thread="<u>")]), ("Sent Items", [letter(1, 3, "ana", ("ben", "chen")), letter(2, 3, "ana", ("ben",), "<u>")])])
    r = ask(b)
    assert {k: v for k, v in r.items() if k != "messages"} == {
        "waiting_on": "others", "since": "2026-11-26", "total": 1, "offset": 0, "count": 1, "more": False}
    assert r["messages"] == [{"id": "1", "folder": "Ana/Sent Items", "subject": "Plan", "from": "Ana", "email": "ana@example.com", "received": at(3), "unread": False,
                              "categories": [], "to": "Ben; Chen", "waiting_days": 3}]
    r = ask(b, "user", limit=1)
    assert [m["id"] for m in r["messages"]] == ["9"] and not r["more"]


@mac_only
@pytest.mark.parametrize("folders, here, listed", [
    ([("Deleted Items", [], [("Old", [letter(9, 2)])])], (), False), ([("Work", [], [("2026", [letter(9, 2)])])], (), False),
    ([("Junk Email", [letter(9, 2)])], (), True), ([], [("Archive", [], [("2026", [letter(9, 2)])])], False)] if sys.platform == "darwin" else [])
def test_the_mac_finds_answers_wherever_they_are(folders, here, listed):
    r = ask(mac([("Sent Items", [letter(1, 3, "ana", ("ben",))]), *folders], here))
    assert [m["id"] for m in r["messages"]] == (["1"] if listed else [])
    if listed:
        assert r["messages"][0]["answer_in_junk"] == "9"


@mac_only
def test_the_mac_reads_on_my_computer_alone_with_the_accounts():
    b = mac([("Inbox", [letter(9, 2)])], [("Archive", [letter(1, 3, "ana", ("ben",)), letter(2, 3, "ana", ("ben",), "<u>")])])
    assert [m["id"] for m in ask(b, store="On My Computer")["messages"]] == ["2"]
    assert ask(b)["messages"] == []


def mac_seen(place="", **more):
    more = {"id": 1, "days": 3, **more}
    b = mac([("Inbox", [letter(**more)])])
    got = b._seen_in(b._account(None).all[0], place, NOW - dt.timedelta(days=30), NOW, {"ana@example.com"}, {})
    return got[0] if got else None


@mac_only
def test_the_mac_what_kind_of_message_it_is():
    from appscript import k
    none = k.missing_value
    for more, kind, mine in [
            ({}, "mail", False), ({"who": "ana", "to": ("ben",)}, "mail", True), ({"who": "ana", "to": ("ana",)}, "other", True),
            ({"who": "ana", "to": ("ana",), "cc": ("ben",)}, "mail", True), ({"who": "ana", "to": ()}, "mail", True),
            ({"who": "ana", "to": ("ben",), "was_sent": none}, "mail", True), ({"who": "alias", "to": ("ben",), "was_sent": True}, "mail", True),
            ({"who": "ana", "was_sent": False}, "draft", True), ({"class_": k.meeting_message}, "meeting", False), ({"who": "postmaster"}, "undelivered", False),
            ({"headers": "Auto-Submitted: auto-replied\r"}, "automatic", False), ({"headers": none}, "mail", False),
            ({"headers": "Content-Type: multipart/report; report-type=delivery-status\r", "class_": k.meeting_message}, "undelivered", False)]:
        m = mac_seen(**more)
        assert (m.kind, m.mine) == (kind, mine), more


@mac_only
def test_the_mac_tells_when_a_message_was_sent_from_there():
    from appscript import k
    b = mac([("Sent Items", [letter(1, 3, "ana", ("ben",), time_received=k.missing_value)])])
    assert [(m["id"], m["received"], m["waiting_days"]) for m in ask(b)["messages"]] == [("1", at(3), 3)]


@mac_only
def test_the_mac_finds_what_did_not_arrive_by_the_topic_in_the_headers():
    report = letter(9, 2.9, "postmaster", subject="Undeliverable: Plan", headers="Thread-Topic: Plan\rContent-Type: multipart/report; report-type=delivery-status\r")
    b = mac([("Sent Items", [letter(1, 3, "ana", ("ben",))]), ("Inbox", [report])])
    assert [(m["id"], m["undelivered"]) for m in ask(b)["messages"]] == [("1", "9")]


@mac_only
def test_the_mac_what_is_in_sent_items_is_the_users():
    b = mac([("Sent Items", [letter(1, 3, "alias", ("ben",), was_sent=None)])])
    assert [m["id"] for m in ask(b)["messages"]] == ["1"] and ask(b, "user")["messages"] == []


@mac_only
def test_the_mac_mail_of_a_program_is_counted_and_shown_when_asked_for():
    b = mac([("Inbox", [letter(1, 3, headers="Auto-Submitted: auto-generated\r")])])
    r = ask(b, "user")
    assert r["messages"] == [] and r["left_out"] == {"automatic": 1}
    r = ask(b, "user", everything=True)
    assert [m["id"] for m in r["messages"]] == ["1"] and "left_out" not in r


@mac_only
def test_the_mac_what_it_reads_of_a_message():
    m = mac_seen("deleted", to=("ana", "chen"), cc=("dana",), headers="Message-ID: <x>\rReferences: <a> <b>\rList-Unsubscribe: <y>\r", subject="RE: Plan")
    assert m.links == {("id", "<x>"), ("id", "<a>"), ("id", "<b>")} and m.by == [{"ben", "ben@example.com"}] and m.bulk and m.to_me is True
    assert m.to == [{n, f"{n}@example.com"} for n in ("ana", "chen", "dana")]
    assert (m.id, m.when, m.message_id, m.topic, m.place, m.replied) == ("1", at(3), "<x>", "plan", "deleted", "")
    assert mac_seen(to=("chen",), cc=("ana",)).to_me is False and mac_seen(to=("team",)).to_me is None
    assert mac_seen(replied_to=True).replied == at(3) == mac_seen(replied_to_all=True).replied and mac_seen(who="noreply").bulk


@mac_only
def test_the_mac_times():
    from appscript import k
    none = k.missing_value
    assert mac_seen(time_received=none).when == at(3)  # sent from here
    assert mac_seen(time_received=none, time_sent=none) is None and mac_seen(days=31) is None
    assert mac_seen(time_received=none, time_sent=none, who="ana", was_sent=False).when == NOW.isoformat()


@mac_only
def test_the_mac_reads_a_big_folder_in_few_questions_and_its_headers_in_parts():
    asked = []
    rows = [letter(i, i / 100, thread=f"<{i}>") for i in range(1, 451)]
    b = mac([("Inbox", rows)], asked=asked)
    assert ask(b, "user", limit=1)["total"] == 450
    first = asked[:asked.index("part is_read") if "part is_read" in asked else None]
    assert first.count("part headers") == 3 and first.count("all sender") == 1 and "part sender" not in first and "all headers" not in first
    asked.clear()
    old = [letter(i, 40 + i, thread=f"<{i}>") for i in range(1, 451)]
    assert ask(mac([("Inbox", [letter(999, 1), *old])], asked=asked), "user")["total"] == 1
    assert "part headers" in asked and "all sender" not in asked and "all headers" not in asked


@mac_only
@pytest.mark.parametrize("most", [1, 3, 100])
def test_the_mac_asks_for_fewer_headers_when_they_are_too_much(most):
    from test_mac_mail import Gone, Messages
    rows = [letter(i, i, thread=f"<{i}>") for i in range(1, 8)]
    b = mac([("Inbox", rows)])
    real = Messages.__getattr__

    def limited(self, prop):
        got = real(self, prop)
        if prop != "headers":
            return got

        def get():
            if len(self.rows()) > most:
                raise Gone(-1741)
            return got.get()
        return NS(get=get)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(Messages, "__getattr__", limited)
        assert [m["id"] for m in ask(b, "user")["messages"]] == [str(i) for i in range(1, 8)]
        most = 0
        with pytest.raises(Gone):
            ask(b, "user")


@mac_only
@pytest.mark.parametrize("prop", ["time_received", "headers", "subject", "id", "is_read"])
@pytest.mark.parametrize("many", [False, True])
@pytest.mark.parametrize("change", ["came", "went"])
def test_the_mac_reads_again_when_mail_comes_or_goes(prop, many, change):
    rows = [*(letter(i, i, thread=f"<{i}>") for i in range(1, 6)), *(letter(i, 40, thread=f"<{i}>") for i in range(6, 8 if many else 60))]
    done = []

    def between(p):
        if p == prop and not done:
            done.append(p)
            rows.insert(0, letter(99, 0.5, thread="<99>")) if change == "came" else rows.pop(0)
    r = ask(mac([("Inbox", rows)], between=between), "user")
    assert done and [m["id"] for m in r["messages"]] == (["99", "1", "2", "3", "4", "5"] if change == "came" else ["2", "3", "4", "5"])


@mac_only
def test_the_mac_never_gives_a_message_the_headers_of_another():
    """The answer is in a folder that nothing of the page is read from again."""
    inbox, done = [letter(9, 2), letter(8, 5, thread="<8>")], []

    def between(p):
        if p == "replied_to_all" and len(inbox) == 2 and not done:
            done.append(p)
            inbox.insert(0, letter(99, 1, thread="<99>"))
    b = mac([("Inbox", inbox), ("Sent Items", [letter(1, 3, "ana", ("ben",))])], between=between)
    assert ask(b)["messages"] == [] and done


@mac_only
@pytest.mark.parametrize("n, most", [(250, 999), (150, 100), (7, 999)])
def test_the_mac_reads_again_when_mail_goes_between_two_parts(n, most, monkeypatch):
    from test_mac_mail import Gone, Messages
    rows, done, real = [letter(i, i / 100, thread=f"<{i}>") for i in range(1, n + 1)], [], Messages.__getattr__

    def limited(self, prop):
        def get():
            if len(self.rows()) > most:
                raise Gone(-1741)
            got = real(self, prop).get()
            if not done:
                done.append(prop)
                if n < 100:  # it gives one less, and says nothing
                    return got[:-1]
                rows.pop(0)
            return got
        return NS(get=get) if prop == "headers" else real(self, prop)
    monkeypatch.setattr(Messages, "__getattr__", limited)
    assert ask(mac([("Inbox", rows)]), "user", limit=5)["total"] == len(rows) and done


@mac_only
def test_the_mac_reads_only_the_folder_again_that_has_changed():
    inbox, sent, asked = [letter(9, 2, thread="<9>"), letter(8, 5, thread="<1>")], [letter(1, 3, "ana", ("ben",), "<1>")], []

    def between(p):  # mail comes into the inbox, read already, while Sent Items are
        if p == "headers" and asked.count("part headers") == 2 and len(inbox) == 2:
            inbox.insert(0, letter(99, 1, thread="<99>"))
    b = mac([("Inbox", inbox), ("Sent Items", sent)], asked=asked, between=between)
    assert [m["id"] for m in ask(b, "user")["messages"]] == ["99", "9"] and asked.count("part headers") == 3
    # In a mailbox where something always comes, one that is not on the page may change as often as it likes.
    other, asked = [letter(50, 9, thread="<50>")], []
    b = mac([("Lists", other), ("Inbox", inbox), ("Sent Items", sent)], asked=asked,
            between=lambda p: other.insert(0, letter(100 + len(other), 9, thread="<x>")) if p == "headers" and asked.count("part headers") % 4 == 3 else None)
    assert [m["id"] for m in ask(b, "user", limit=2)["messages"]] == ["99", "9"]


@mac_only
def test_the_mac_gives_up_on_a_folder_that_never_stands_still():
    rows = [letter(1, 1)]
    b = mac([("Inbox", rows)], between=lambda p: rows.insert(0, letter(len(rows) + 1, 1)) if p == "headers" else None)
    with pytest.raises(OutlookError, match="kept changing"):
        ask(b, "user")


@mac_only
def test_the_mac_passes_on_other_errors():
    from test_mac_mail import Gone

    def slow(prop):
        if prop == "headers":
            raise Gone(-1712)
    with pytest.raises(Gone):
        ask(mac([("Inbox", [letter(1, 1)])], between=slow))
