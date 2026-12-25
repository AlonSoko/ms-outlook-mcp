"""Search criteria, shared by both platforms, and the Windows DASL filter.

DASL is the SQL-like filter Outlook's tables and Restrict take on Windows.
Dates in DASL are UTC; the criteria carry local times, converted here.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

SUBJECT = "urn:schemas:httpmail:subject"
BODY = "urn:schemas:httpmail:textdescription"
FROM_NAME = "urn:schemas:httpmail:fromname"
FROM_EMAIL = "urn:schemas:httpmail:fromemail"
SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
RECEIVED = "urn:schemas:httpmail:datereceived"
READ = "urn:schemas:httpmail:read"
HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
CATEGORIES = "urn:schemas-microsoft-com:office:office#Keywords"


@dataclass(frozen=True)
class Criteria:
    text: str | None = None          # in the subject or the body
    subject: str | None = None
    sender: str | None = None        # name or address, part of it
    since: dt.datetime | None = None  # received at or after (local time)
    until: dt.datetime | None = None  # received before (local time)
    unread_only: bool = False
    has_attachments: bool = False
    category: str | None = None

    def is_empty(self) -> bool:
        return not any((self.text, self.subject, self.sender, self.since, self.until,
                        self.unread_only, self.has_attachments, self.category))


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
    if c.text:
        parts.append(f"({like(SUBJECT, c.text)} OR {like(BODY, c.text)})")
    if c.subject:
        parts.append(like(SUBJECT, c.subject))
    if c.sender:
        parts.append(f"({like(FROM_NAME, c.sender)} OR {like(FROM_EMAIL, c.sender)} "
                     f"OR {like(SENDER_SMTP, c.sender)})")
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
    return " AND ".join(parts)
