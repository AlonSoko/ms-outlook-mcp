"""Search criteria, shared by both platforms, and the Windows DASL filter.

DASL is the SQL-like filter Outlook's tables and Restrict take on Windows.
Dates in DASL are UTC; the criteria carry local times, converted here.
"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass

SUBJECT = "urn:schemas:httpmail:subject"
BODY = "urn:schemas:httpmail:textdescription"
FROM_NAME = "urn:schemas:httpmail:fromname"
FROM_EMAIL = "urn:schemas:httpmail:fromemail"
SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
RECEIVED = "urn:schemas:httpmail:datereceived"
READ = "urn:schemas:httpmail:read"
HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
IMPORTANCE = "urn:schemas:httpmail:importance"
FLAG = "http://schemas.microsoft.com/mapi/proptag/0x10900003"
TO, CC, BCC = (f"http://schemas.microsoft.com/mapi/proptag/0x0E0{n}001F" for n in (4, 3, 2))
CATEGORIES = "urn:schemas-microsoft-com:office:office#Keywords"


@dataclass(frozen=True)
class Criteria:
    text: str | None = None          # its words, each in the subject or the body
    subject: str | None = None
    sender: str | None = None        # name or address, part of it
    since: dt.datetime | None = None  # received at or after (local time)
    until: dt.datetime | None = None  # received before (local time)
    unread_only: bool = False
    has_attachments: bool = False
    category: str | None = None
    recipient: str | None = None     # in To, Cc or Bcc: a whole address, or part of a name or address
    names: tuple[str, ...] = ()      # what Outlook may show the recipient's address as, whole
    flag: str | None = None          # "follow_up" or "complete"
    importance: str | None = None    # "low", "normal" or "high"

    def is_empty(self) -> bool:
        return not any((_words(self.text), self.subject, self.sender, self.since, self.until,
                        self.unread_only, self.has_attachments, self.category, self.recipient, self.flag, self.importance))


# Double quotes, as people and Outlook write them: straight, curly, low, angle and Hebrew.
_MARKS = '"\u201c\u201d\u201e\u00ab\u00bb\u05f4'
_IN_PHRASE = rf"(?:[^{_MARKS}]|(?<=\w)[{_MARKS}](?=\w))+"  # a quote inside a word is a part of it
_IN_WORD = _IN_PHRASE.replace("[^", r"[^\s", 1)
MOST_WORDS = 12


def _words(text: str | None) -> list[str]:
    found = [" ".join(phrase.split()) or word.strip(",;:.!?()") for phrase, word in re.findall(
        rf"(?<!\w)[{_MARKS}]({_IN_PHRASE})[{_MARKS}](?!\w)|({_IN_WORD})", text or "")]
    found = [w for w in found if any(c.isalnum() for c in w)] or [w.strip(_MARKS) for w in (text or "").split()]
    return list({w.casefold(): w for w in reversed(found) if w}.values())[::-1]


def words(text: str | None) -> list[str]:
    """The words of `text`, to be found in any order; what is in double quotes is
    one phrase, as it is. A quote inside a word is a part of it, as in Hebrew
    abbreviations, and signs around it are not: a word often ends a sentence.
    Signs are looked for only where there is no word."""
    from .errors import OutlookError
    out = _words(text)
    if len(out) > MOST_WORDS:  # Outlook reads every message again for each
        raise OutlookError(f"`text` has {len(out)} words to look for: give the few that tell the message apart ({MOST_WORDS} "
                           "at most), or put a sentence in double quotes to find it as it is.")
    return out


def quote(value: str) -> str:
    """A DASL string literal: single quotes doubled."""
    return "'" + value.replace("'", "''") + "'"


def like(prop: str, value: str) -> str:
    return f'"{prop}" LIKE {quote("%" + value + "%")}'


EPOCH = dt.datetime(1970, 1, 1, tzinfo=dt.timezone.utc)


def local(value: dt.datetime) -> dt.datetime:
    """A time as this computer's local time, without an offset."""
    if value.tzinfo is None:
        return value
    try:
        return value.astimezone().replace(tzinfo=None)
    except OSError:  # Windows converts none before 1970: as far from 1970 here
        return dt.datetime.fromtimestamp(0) + (value - EPOCH)


def utc(value: dt.datetime) -> str:
    if value.tzinfo is None:
        try:
            value = value.astimezone()  # naive = local time
        except OSError:
            value = EPOCH + (value - dt.datetime.fromtimestamp(0))
    return value.astimezone(dt.timezone.utc).strftime("%Y-%m-%d %H:%M")


def dasl(c: Criteria) -> str:
    """The DASL filter for `c`, without the "@SQL=" prefix ("" when empty)."""
    parts: list[str] = []
    for w in words(c.text):
        parts.append(f"({like(SUBJECT, w)} OR {like(BODY, w)})")
    if c.subject:
        parts.append(like(SUBJECT, c.subject))
    if c.sender:
        # A colleague's FROM_EMAIL is Exchange's own, "/o=ExchangeLabs/ou=Exchange
        # Administrative Group...", in which half of all words are.
        address = like(FROM_EMAIL, c.sender)
        if not re.search(r"^/|^(o|ou|cn)=", c.sender, re.I):  # it wasn't asked for
            address = f"""({address} AND NOT("{FROM_EMAIL}" LIKE '/o=%'))"""
        parts.append(f"({like(FROM_NAME, c.sender)} OR {address} OR {like(SENDER_SMTP, c.sender)})")
    if c.since:
        parts.append(f'"{RECEIVED}" >= {quote(utc(c.since))}')
    if c.until:
        parts.append(f'"{RECEIVED}" < {quote(utc(c.until))}')
    if c.unread_only:
        parts.append(f'"{READ}" = 0')
    if c.has_attachments:
        parts.append(f'"{HAS_ATTACHMENT}" = 1')
    if c.category:
        parts.append(f'"{CATEGORIES}" = {quote(c.category)}')
    if c.recipient:
        from .backend import whole_address
        # Each is one text, "Ben Cohen; Chen Wei": a name that is whole is one of
        # its parts. So is a whole address, or it is in signs: "Ben (ben@x.com)".
        one = whole_address(c.recipient)
        forms = [a + c.recipient + z for a, z in ("()", "<>", "''")] if one else [c.recipient]
        names = (c.recipient, *c.names) if one else c.names
        anywhere = [like(f, form) for f in (TO, CC, BCC) for form in forms]
        whole = [f'"{f}" {test}' for f in (TO, CC, BCC) for n in names for test in (
            f"= {quote(n)}", f"LIKE {quote(n + '; %')}", f"LIKE {quote('%; ' + n)}", f"LIKE {quote('%; ' + n + '; %')}")]
        parts.append("(" + " OR ".join(anywhere + whole) + ")")
    if c.flag:  # Outlook finds nothing for "= 2", what it says itself of a flagged message
        parts.append(f'"{FLAG}" = 1' if c.flag == "complete" else f'"{FLAG}" <> 0 AND "{FLAG}" <> 1')
    if c.importance:
        parts.append(f'"{IMPORTANCE}" = {["low", "normal", "high"].index(c.importance)}')
    return " AND ".join(parts)
