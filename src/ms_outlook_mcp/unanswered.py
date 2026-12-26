"""Which threads wait for an answer: from others, to what the user wrote, or
from the user. A backend tells what it read of each message (Seen); the rest is
worked out here, the same on both platforms."""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
from typing import Any

from .backend import whole_address

QUICK = dt.timedelta(minutes=15)  # an answer sooner than this may be a machine's: its headers are looked at
_MACHINE = re.compile(r"(?:.*[-_.+])?(?:no|do[-_.]?not)[-_.]?reply(?:[-_.+].*)?|(?:notifications?|newsletters?|alerts?|bounces?)(?:[-_.+].*)?", re.I)


@dataclass
class Seen:
    """A message, as far as it matters here."""
    id: str
    when: str                                   # it came in, or was sent: local time, ISO 8601
    links: set = field(default_factory=set)     # each is shared by messages of one thread
    kind: str = "mail"                          # or "meeting", "draft", "automatic", "undelivered", "other"
    mine: bool = False                          # the user wrote it
    place: str = ""                             # or "deleted", "junk", "elsewhere" (sent for another mailbox)
    by: list[set] = field(default_factory=list)  # who wrote it: of each, their name and addresses in small letters
    to: list[set] = field(default_factory=list)  # the same of those it went to
    to_me: bool | None = None                   # the user is in To; False: in Cc; None when that can't be told
    bulk: bool = False                          # a newsletter, a list or a program sent it
    replied: str = ""                           # when the user answered it, where Outlook keeps that
    person: bool = True                         # (worked out here) from the person asked about; if it is the user's, to them
    message_id: str = ""                        # copies have the same
    topic: str = ""                             # the subject without "RE:", in small letters
    loose: bool = False                         # an answer whose links may not reach what it answers
    at: Any = None                              # where the backend finds it again: its folder; on the Mac with its place there, and the times of all in it


@dataclass
class Waiting:
    """A thread that waits: the first and the last message without an answer."""
    first: Seen
    last: Seen
    count: int
    more: dict[str, Any]

    def days(self, now: dt.datetime) -> int:
        return _days(self.first.when, now)


def _days(when: str, now: dt.datetime) -> int:
    return max((now - dt.datetime.fromisoformat(when)).days, 0)


def by_machine(address: str | None) -> bool:
    """Whether an address is one that nobody reads the answers to."""
    return bool(_MACHINE.fullmatch((address or "").partition("@")[0]))


def from_mail_system(address: str | None) -> bool:
    return (address or "").partition("@")[0].casefold() in ("mailer-daemon", "postmaster")


def threads(seen: Iterable[Seen]) -> list[list[Seen]]:
    """Messages that share a link, themselves or through others, each thread
    oldest first. A draft may have no links yet, Outlook's report that a message
    didn't arrive has only its own, and those of a loose answer may lead nowhere:
    these go by their topic, to the thread that was the last to change before; an
    answer only to one its writer is in, or for the user's, who it went to."""
    seen = sorted(seen, key=lambda m: m.when)
    up, first = list(range(len(seen))), {}

    def top(i: int) -> int:
        while up[i] != i:
            up[i] = i = up[up[i]]
        return i
    for i, m in enumerate(seen):
        for link in m.links:
            up[top(i)] = top(first.setdefault(link, i))
    linked: dict[int, list[Seen]] = {}
    for i, m in enumerate(seen):
        linked.setdefault(top(i), []).append(m)
    out, about = [], {}
    for t in linked.values():
        nothing = all(m.kind in ("draft", "undelivered") for m in t)  # by themselves
        home = t
        if nothing or all(m.loose for m in t):
            who = _names(t[0].to if t[0].mine else t[0].by)
            before = [(m, there) for m, there in about.get(t[0].topic, ()) if t[0].topic and m.when <= t[0].when
                      and (nothing or any(who & _names(x.by + x.to) for x in there))]
            if before:
                home = max(before, key=lambda hit: hit[0].when)[1]
                home += t
            elif nothing:
                continue
        if home is t:
            out.append(t)
        for m in t:
            about.setdefault(m.topic, []).append((m, home))
    return [sorted(t, key=lambda m: m.when) for t in out]


def _count(messages: list[Seen]) -> int:
    return len({m.message_id or m.id for m in messages})


def _names(people: list[set[str]]) -> set[str]:
    return set().union(*people)


def _is(person: str, names: set[str], people: list[set[str]]) -> bool:
    if whole_address(person):  # someone with another address is a namesake
        return any(person in p or (names & p and not any(whole_address(x) for x in p)) for p in people)
    return any(person in x for x in _names(people) if not x.startswith("/o="))  # half of all words are in Exchange's own addresses


def waiting(seen: Iterable[Seen], on: str, now: dt.datetime, min_days: int = 0, everything: bool = False, person: str | None = None,
            names: Iterable[str] = (), look: Callable[[Seen], str | None] = lambda m: None) -> tuple[list[Waiting], dict[str, int]]:
    """The threads that wait for `on` ("others" or "user"), the newest first, and
    how many were left out as "automatic" or "only_copied". With `person`, a part
    of a name or address or a whole address (which may show as one of `names`),
    only what that person was asked or asks. `look` tells from the headers of a
    message, when they weren't read, what sort of program sent it, if one did."""
    seen, found, left = list(seen), [], {"automatic": 0, "only_copied": 0}
    if person:
        who, known = person.casefold(), {n.casefold() for n in names}
        for m in seen:
            m.person = _is(who, known, m.to if m.mine else m.by)
        if on == "others" and whole_address(who):  # who was asked may answer from another address: there the name will do
            known = known.union(*(p for m in seen for p in m.to if who in p))
            for m in seen:
                m.person = m.person or (not m.mine and bool(known & _names(m.by)))
    for thread in sorted(threads(seen), key=lambda t: t[-1].when, reverse=True):  # `look` may stop after a while
        if _days(thread[0].when, now) < min_days:
            continue
        own = {m.message_id for m in thread if m.mine and m.place != "elsewhere"} - {""}
        thread = [m for m in thread if m.mine or m.message_id not in own]  # a mailing list sends the user their own mail
        got, why = (_others(thread, look), "") if on == "others" else _user(thread, look, everything)
        if got and (w := Waiting(got[0], got[-1], _count(got), {})).days(now) >= min_days:
            if why:
                left[why] += 1
            else:
                w.more = _more(thread, w, on)
                found.append(w)
    found.sort(key=lambda w: w.last.when, reverse=True)
    return found, {k: n for k, n in left.items() if n}


def _others(thread: list[Seen], look) -> list[Seen]:
    """What the user wrote since the last answer. One that came soon after a
    message of the user's may be a machine's: its headers are looked at."""
    asked = [m for m in thread if m.mine and m.kind == "mail" and not m.place and m.person]
    last = ""
    for m in reversed([m for m in thread if not m.mine and m.kind in ("mail", "meeting") and m.place != "junk" and m.person]):
        before = max((a.when for a in asked if a.when <= m.when), default="")
        soon = before and dt.datetime.fromisoformat(m.when) - dt.datetime.fromisoformat(before) <= QUICK
        kind = look(m) if soon and m.kind == "mail" else None
        if not kind:
            last = m.when
            break
        m.kind = kind
    return [m for m in asked if m.when > last]


def _user(thread: list[Seen], look, everything: bool) -> tuple[list[Seen], str]:
    """What others wrote to the user since they last answered, and why it is left
    out, if it is."""
    theirs = [m for m in thread if not m.mine and m.kind in ("mail", "automatic") and m.person]
    # An answer to someone who wrote of their own accord is one to all that was
    # written before. To someone the user brought in, by passing it on to them
    # or asking them, it is one only to what they wrote.
    sent = [m for m in thread if m.mine and m.kind in ("mail", "meeting")]
    brought = _names([p for m in sent for p in m.to if not any(p & _names(t.by) for t in theirs if t.when < m.when)])
    own_accord = _names([p for m in theirs for p in m.by if not p & brought])
    wrote = [(m.when, _names(m.to)) for m in sent] + [(m.replied, _names(m.by)) for m in theirs if m.replied]
    asked, dealt = [], set()
    for m in reversed(theirs):
        if any(when >= m.when and (not to or to & (own_accord | _names(m.by))) for when, to in wrote):
            continue
        if m.place == "deleted" and m.kind == "mail":  # dealt with, and what the same person wrote before it
            dealt |= _names(m.by)
        elif not m.place and not dealt & _names(m.by):
            asked.insert(0, m)
    if everything:
        return asked, ""
    people = [m for m in asked if m.kind == "mail" and not m.bulk]
    while people and look(people[-1]):
        people.pop()
    if not people:
        return asked, "automatic"
    to_them = [m for m in people if m.to_me is not False]
    return (to_them, "") if to_them else (people, "only_copied")


def _more(thread: list[Seen], w: Waiting, on: str) -> dict[str, Any]:
    """What else is worth knowing of a thread that waits."""
    more: dict[str, Any] = {}
    if w.count > 1:
        more = {"waiting_since": w.first.when, "unanswered_messages": w.count}
    for m in thread:
        if m.kind == "draft" and not m.place:
            more["draft"] = m.id
        if on == "user" or m.mine or m.when < w.first.when:
            continue
        if m.kind == "automatic" and m.person:
            more["automatic_reply"] = m.id
        elif m.kind == "undelivered":
            more["undelivered"] = m.id
        elif m.kind == "mail" and m.place == "junk" and m.person:
            more["answer_in_junk"] = m.id
    return more


def told(found: list[Waiting], rows: dict[str, dict[str, Any]], now: dt.datetime) -> list[dict[str, Any]]:
    """The threads as the tool tells them: the last message of each, from `rows`
    by its id, and since when it waits. On the Mac a row has only the time a
    message came in, and what was sent from there has none."""
    return [{**rows[w.last.id], "received": rows[w.last.id]["received"] or w.last.when, "waiting_days": w.days(now), **w.more} for w in found]
