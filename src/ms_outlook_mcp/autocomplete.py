"""Outlook's list of recent recipients (the suggestions under the To box).

Classic Outlook keeps it in the Inbox as the hidden message
IPM.Configuration.Autocomplete, in the property PR_ROAMING_BINARYSTREAM: a
header, then one row per recipient, each a list of MAPI properties.
"""

from __future__ import annotations

import struct
from typing import Any

SIGNATURE = 0xBAADF00D
PT_LONG, PT_BOOLEAN, PT_STRING8, PT_UNICODE, PT_BINARY = 0x0003, 0x000B, 0x001E, 0x001F, 0x0102
PR_DISPLAY_NAME = 0x3001001F
PR_EMAIL_ADDRESS = 0x3003001F
PR_SMTP_ADDRESS = 0x39FE001F
PR_DISPLAY_TYPE = 0x39000003
PR_NICK_EMAIL = 0x6001001F  # the address the row was typed or picked as
PR_NICK_DISPLAY = 0x6003001F  # "Name <address>", as the suggestion shows it
DT_DISTLIST, DT_PRIVATE_DISTLIST = 1, 5


def parse(blob: bytes) -> list[dict[str, Any]]:
    """The rows of the list, in Outlook's own order, each as {tag: value}."""
    if len(blob) < 16:
        raise ValueError("the recent-recipients list is too short to read")
    sig, _major, _minor, count = struct.unpack_from("<IIII", blob, 0)
    if sig != SIGNATURE:
        raise ValueError("the recent-recipients list is not in a format this server knows")
    pos, rows = 16, []
    for _ in range(count):
        (n,) = struct.unpack_from("<I", blob, pos)
        pos += 4
        row: dict[int, Any] = {}
        for _ in range(n):
            tag, _reserved = struct.unpack_from("<II", blob, pos)
            value = blob[pos + 8:pos + 16]  # the fixed-size value, or nothing much for the sized ones
            pos += 16
            kind = tag & 0xFFFF
            if kind in (PT_UNICODE, PT_STRING8, PT_BINARY):
                (size,) = struct.unpack_from("<I", blob, pos)
                raw = blob[pos + 4:pos + 4 + size]
                pos += 4 + size
                if kind == PT_UNICODE:
                    row[tag] = raw.decode("utf-16-le", "replace").rstrip("\0")
                elif kind == PT_STRING8:
                    row[tag] = raw.decode("latin-1").rstrip("\0")
                else:
                    row[tag] = raw
            elif kind == PT_LONG:
                row[tag] = struct.unpack_from("<i", value)[0]
            elif kind == PT_BOOLEAN:
                row[tag] = bool(value[0])
            else:  # 8-byte values (times, 64-bit numbers) and the rest: kept raw
                row[tag] = value
        rows.append(row)
    # Rows end with a short trailer; anything else means a value was misread.
    if not 0 <= len(blob) - pos <= 16:
        raise ValueError("the recent-recipients list is not in a format this server knows")
    return rows


def recipients(blob: bytes) -> list[dict[str, Any]]:
    """Each recent recipient as name, email and whether it is a group."""
    out = []
    for row in parse(blob):
        # Only SMTP addresses: the other fields can hold an Exchange name (/o=...).
        email = next((v for v in (row.get(PR_SMTP_ADDRESS), row.get(PR_NICK_EMAIL), row.get(PR_EMAIL_ADDRESS))
                      if isinstance(v, str) and "@" in v and not v.startswith("/")), None)
        name = row.get(PR_DISPLAY_NAME) or email
        if not name:
            continue
        out.append({"name": name, "email": email or None,
                    "group": row.get(PR_DISPLAY_TYPE) in (DT_DISTLIST, DT_PRIVATE_DISTLIST)})
    return out


def build(rows: list[dict[int, Any]]) -> bytes:
    """A list in Outlook's format, for tests."""
    out = bytearray(struct.pack("<IIII", SIGNATURE, 12, 0, len(rows)))
    for row in rows:
        out += struct.pack("<I", len(row))
        for tag, v in row.items():
            kind = tag & 0xFFFF
            if kind == PT_UNICODE:
                raw = (v + "\0").encode("utf-16-le")
                out += struct.pack("<II", tag, 0) + bytes(8) + struct.pack("<I", len(raw)) + raw
            elif kind == PT_LONG:
                out += struct.pack("<II", tag, 0) + struct.pack("<iI", v, 0)
            else:
                raise ValueError(hex(tag))
    return bytes(out + bytes(12))
