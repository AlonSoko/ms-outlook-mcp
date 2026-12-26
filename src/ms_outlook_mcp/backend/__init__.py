"""The platform half that talks to Outlook, chosen once per process.

Both halves answer the same calls with the same plain shapes (dicts, lists,
strings, ISO dates), so the tools never see COM or Apple Events.

Folders are addressed by path: "<store>/<folder>/<subfolder>", where <store>
is a store or account name as `status` lists it. A path without a known
store is looked up in the default store, so "Inbox" works. A store's default
mail folders go by their English names in a mailbox of any language.
"""

from __future__ import annotations

import contextlib
import sys
from typing import Any, Protocol

from .worker import Worker


class Backend(Protocol):
    platform: str

    def setup_thread(self) -> None: ...
    def teardown_thread(self) -> None: ...
    def status(self) -> dict[str, Any]: ...
    def time_zone(self) -> str | None: ...
    def working_week(self) -> dict[str, Any] | None: ...
    def selection(self, limit: int) -> dict[str, Any]: ...
    def open_item(self, id: str, kind: str) -> dict[str, Any]: ...
    def list_folders(self, store: str | None, with_counts: bool, depth: int, refresh: bool = False) -> dict[str, Any]: ...
    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool, preview: int = 0) -> dict[str, Any]: ...
    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]: ...
    def search_messages(self, criteria: Any, folder: str, scope: str, limit: int, offset: int = 0, preview: int = 0) -> dict[str, Any]: ...
    def unanswered(self, on: str, since: dt.datetime, now: dt.datetime, min_days: int, person: str | None, names: tuple[str, ...],
                   store: str | None, everything: bool, limit: int, offset: int, preview: int) -> dict[str, Any]: ...
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool,
                        event: bool = False) -> dict[str, Any]: ...
    def save_message(self, id: str, directory: str, fmt: str, overwrite: bool) -> dict[str, Any]: ...
    def message_file_text(self, path: str) -> str: ...
    def create_draft(self, p: Any) -> dict[str, Any]: ...
    def writes_for(self, who: str | None, account: str | None) -> dict[str, Any]: ...
    def respond(self, p: Any, how: str, to: list[str]) -> dict[str, Any]: ...
    def update_draft(self, p: Any) -> dict[str, Any]: ...
    def conversation(self, id: str, limit: int, with_deleted: bool = False) -> dict[str, Any]: ...
    def send_draft(self, id: str) -> dict[str, Any]: ...
    def discard_draft(self, id: str) -> dict[str, Any]: ...
    def list_events(self, start, end, calendar, owner, limit) -> dict[str, Any]: ...
    def list_calendars(self) -> dict[str, Any]: ...
    def search_events(self, p: Any, since: dt.datetime, until: dt.datetime) -> dict[str, Any]: ...
    def get_event(self, id: str, body: str, max_chars: int) -> dict[str, Any]: ...
    def create_event(self, p: Any) -> dict[str, Any]: ...
    def update_event(self, p: Any) -> dict[str, Any]: ...
    def send_meeting(self, id: str) -> dict[str, Any]: ...
    def cancel_meeting(self, id: str, message: str) -> dict[str, Any]: ...
    def delete_event(self, id: str, send_response: bool | None = None,
                     permanent: bool = False) -> dict[str, Any]: ...
    def list_deleted_events(self, subject: str | None, since, until, limit: int) -> dict[str, Any]: ...
    def restore_event(self, id: str, calendar: str | None) -> dict[str, Any]: ...
    def respond_to_meeting(self, id: str, response: str, comment: str, send: bool) -> dict[str, Any]: ...
    def get_free_busy(self, people, start, end, interval) -> dict[str, Any]: ...
    def list_rooms(self, seats: int | None = None) -> dict[str, Any]: ...
    def find_people(self, query: str, limit: int, account: str | None, match: str) -> dict[str, Any]: ...
    def get_person(self, who: str, account: str | None) -> dict[str, Any]: ...
    def list_contacts(self, folder, query, limit, offset) -> dict[str, Any]: ...
    def get_contact(self, id: str) -> dict[str, Any]: ...
    def create_contact(self, p: Any) -> dict[str, Any]: ...
    def update_contact(self, p: Any) -> dict[str, Any]: ...
    def delete_contact(self, id: str) -> dict[str, Any]: ...
    def list_tasks(self, folder, include_completed: bool, limit: int) -> dict[str, Any]: ...
    def get_task(self, id: str) -> dict[str, Any]: ...
    def create_task(self, p: Any) -> dict[str, Any]: ...
    def update_task(self, p: Any) -> dict[str, Any]: ...
    def delete_task(self, id: str) -> dict[str, Any]: ...
    def mark_read(self, ids: list[str], read: bool) -> dict[str, Any]: ...
    def flag_messages(self, ids: list[str], flag: str, due) -> dict[str, Any]: ...
    def set_categories(self, ids: list[str], add, remove, replace) -> dict[str, Any]: ...
    def move_messages(self, ids: list[str], folder: str) -> dict[str, Any]: ...
    def delete_messages(self, ids: list[str]) -> dict[str, Any]: ...
    def list_categories(self) -> dict[str, Any]: ...
    def create_category(self, name: str, color: str) -> dict[str, Any]: ...
    def update_category(self, name: str, new_name: str | None, color: str | None) -> dict[str, Any]: ...
    def delete_category(self, name: str) -> dict[str, Any]: ...
    def create_folder(self, parent: str, name: str) -> dict[str, Any]: ...
    def rename_folder(self, folder: str, name: str) -> dict[str, Any]: ...
    def folder_contents(self, folder: str) -> dict[str, Any]: ...
    def delete_folder(self, folder: str) -> dict[str, Any]: ...
    def get_auto_reply(self, account: str | None) -> dict[str, Any]: ...
    def set_auto_reply(self, p: Any) -> dict[str, Any]: ...
    def list_rules(self, store: str | None) -> dict[str, Any]: ...
    def create_rule(self, p: Any) -> dict[str, Any]: ...
    def enable_rule(self, store: str | None, name: str, enabled: bool) -> dict[str, Any]: ...
    def update_rule(self, p: Any) -> dict[str, Any]: ...
    def delete_rule(self, store: str | None, name: str) -> dict[str, Any]: ...
    def list_signatures(self) -> dict[str, Any]: ...
    def get_signature(self, name: str) -> dict[str, Any]: ...
    def create_signature(self, name: str, text: str) -> dict[str, Any]: ...


_backend: Backend | None = None
_worker: Worker | None = None


def backend() -> Backend:
    global _backend
    if _backend is None:
        if sys.platform == "win32":
            from .win import WinBackend
            _backend = WinBackend()
        elif sys.platform == "darwin":
            from .mac import MacBackend
            _backend = MacBackend()
        else:
            from ..errors import OutlookError
            raise OutlookError("Outlook can be driven only on Windows and macOS.")
    return _backend


def worker() -> Worker:
    global _worker
    if _worker is None:
        b = backend()
        _worker = Worker(setup=b.setup_thread, teardown=b.teardown_thread)
    return _worker


def use(b: Backend, w: Worker | None = None) -> None:
    """Install a backend (and worker) in place of the platform's: for tests."""
    global _backend, _worker
    _backend, _worker = b, w or Worker(setup=b.setup_thread, teardown=b.teardown_thread)


# The default mail folders by their English names, with what Outlook calls each
# for scripts: OlDefaultFolders on Windows, a property of the account on the Mac.
DEFAULT_FOLDERS = {"Inbox": (6, "inbox"), "Sent Items": (5, "sent_items"), "Drafts": (16, "drafts"),
                   "Deleted Items": (3, "deleted_items"), "Junk Email": (23, "junk_mail"), "Outbox": (4, "outbox")}


def default_name(name: str) -> str | None:
    """The one of DEFAULT_FOLDERS that this name is, if any."""
    said = name.strip().casefold()
    if said == "junk e-mail":  # as older versions of Outlook have it
        return "Junk Email"
    return next((n for n in DEFAULT_FOLDERS if n.casefold() == said), None)


def split_path(path: str) -> list[str]:
    parts = [p.strip() for p in path.replace("\\", "/").split("/")]
    parts = [p for p in parts if p]
    if not parts:
        from ..errors import OutlookError
        raise OutlookError("A folder path is needed, such as \"Inbox\" or "
                           "\"<store>/Inbox/Projects\" (store names are in outlook_get_status).")
    return parts


def name_in_path(name: str) -> str:
    """A folder's or store's name as our paths write it: a slash in it becomes
    %2F (a backslash %5C), or it would read as two names."""
    import re
    name = re.sub(r"%(?=2F|5C|25)|^%(?=49nbox$)", "%25", name.strip(), flags=re.IGNORECASE)
    return name.replace("/", "%2F").replace("\\", "%5C")


def other_inbox(name: str) -> str:
    """The path name of a folder "Inbox" at the top of a mailbox whose own Inbox
    has another name. "Inbox" there means the mailbox's own, so this one's
    first letter is written %49."""
    return "%49" + name_in_path(name)[1:]


def name_from_path(part: str) -> str:
    """The name that a part of a path stands for."""
    import re
    return re.sub(r"%(2F|5C|25|(?<=^%)49(?=nbox$))", lambda m: {"2F": "/", "5C": "\\", "25": "%", "49": "I"}[m[1].upper()], part, flags=re.IGNORECASE)


def same_name(name, part: str) -> bool:
    """Whether a part of a path stands for this folder's or store's name."""
    return str(name).strip().casefold() == name_from_path(part).strip().casefold()


def written(names, part: str) -> str:
    """The names there are, as a path takes them, for an error about `part`."""
    names = list(names)
    said = ", ".join(repr(name_in_path(str(n))) for n in names) or "none"
    meant = next((n for n in names if str(n).casefold().replace("\\", "/").split("/")[0].strip() == part.casefold()), None)
    return said + "." + (f" A slash in a name is written %2F: {name_in_path(meant)!r}." if meant else "")


def descend(top, parts: list[str], inside, path):
    """The folder that `parts` lead to below `top`, each part one name.
    `inside(folder)` gives the (name, folder) pairs in it, `path(folder)` its path."""
    from ..errors import OutlookError
    at = top
    for part in parts:
        names = []
        for name, kid in inside(at):
            if same_name(name, part):
                at = kid
                break
            names.append(name)
        else:
            raise OutlookError(f"No folder {name_from_path(part)!r} in {path(at)!r}. Its folders: {written(names, part)}")
    return at


def safe_file_name(name: str) -> str:
    """An attachment's name made safe as a file name on either platform."""
    import re
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip(" .")
    return name or "attachment"


def target_path(directory: str, name: str, overwrite: bool) -> str:
    import os
    from ..errors import OutlookError
    path = os.path.join(directory, safe_file_name(name))
    if os.path.exists(path) and not overwrite:
        raise OutlookError(f"{path} already exists. Pass overwrite true to replace it, or choose another folder.")
    return path


def _pictures(path: str) -> list[str]:
    """The folder with an HTML file's pictures that Outlook made beside it. Its
    name is the file's with one word more, in Outlook's language ("_files",
    "-Dateien"), and it always holds a filelist.xml."""
    import os
    import re
    folder, name = os.path.split(path)
    stem, ext = os.path.splitext(name)
    if ext.lower() not in (".html", ".htm"):
        return []
    try:
        names = os.listdir(folder or ".")
    except OSError:  # a folder one may write in, but not look into
        return []
    beside = [n for n in names if n[:len(stem)].casefold() == stem.casefold() and re.fullmatch(r"[_.-][^_.-]+", n[len(stem):])]
    return [os.path.join(folder, n) for n in beside if os.path.isfile(os.path.join(folder, n, "filelist.xml"))]


def _put_back(kept: str, path: str) -> None:
    """Copy a file back where it was changed. One that wasn't may be the very
    one another program holds, which is why the new file was not written."""
    import filecmp
    import os
    import shutil
    if not (os.path.isfile(path) and filecmp.cmp(kept, path, shallow=False)):
        shutil.copy2(kept, path)


def _removed(path: str) -> bool:
    """Remove a file or folder of ours, with a few tries: a virus scanner may be
    reading it."""
    import os
    import shutil
    import time
    for wait in (0, 0.2, 0.5, 1):
        time.sleep(wait)
        with contextlib.suppress(OSError):
            if not os.path.exists(path):
                return True
            if os.path.isdir(path):
                for name in os.listdir(path):  # Windows keeps a read-only file
                    if os.path.isfile(os.path.join(path, name)):
                        os.chmod(os.path.join(path, name), 0o600)
                shutil.rmtree(path)
            else:
                os.remove(path)
            return True
    return False


@contextlib.contextmanager
def replacing(path: str):
    """While a file is written to `path`, keep the one that is there: it moves
    aside, and comes back when the writing fails. The new one gets its own name
    from the start, since Outlook names an HTML file's pictures folder after it;
    the old one's stays, as Outlook writes into it, and a copy is kept.
    Gives a dict that gets a `note` when the old file could not be removed."""
    import os
    import shutil
    import uuid
    from ..errors import OutlookError
    left: dict[str, str] = {}
    if not os.path.exists(path):
        yield left
        return
    if os.path.isdir(path) or not os.access(path, os.W_OK):
        raise OutlookError(f"{path} is " + ("a folder" if os.path.isdir(path) else "read-only") + ", so it was not replaced.")
    folder, name = os.path.split(path)
    stem, ext = os.path.splitext(name)
    # A long name is cut, so that the path stays within the limit of Windows.
    old = f"{stem[:max(len(stem) - 13, 4)]} (old {uuid.uuid4().hex[:6]})"
    kept, pictures = os.path.join(folder, old + ext), _pictures(path)
    copies = {at: os.path.join(folder, old + os.path.basename(at)[len(stem):]) for at in pictures}
    try:
        for at, copy in copies.items():
            shutil.copytree(at, copy)
        os.rename(path, kept)
    except OSError as exc:
        for copy in copies.values():
            _removed(copy)
        if isinstance(exc, shutil.Error):  # copytree's: a list of all that went wrong
            raise OutlookError(f"{path} was not replaced, since its pictures could not be kept ({exc.args[0][0][2]}).") from None
        raise OutlookError(f"{path} could not be replaced ({exc.strerror or exc}) and is as it was. "
                           "Is it open in another program?") from None
    try:
        yield left
        if not os.path.exists(path):
            raise OutlookError(f"The new file was not written; {path} is as it was.")
    except BaseException as exc:
        try:
            os.replace(kept, path)
        except OSError:
            raise OutlookError(f"{path} was not written ({exc}). The file that was there is now {kept}"
                               + "".join(f", and its pictures are in {c}" for c in copies.values()) + ".") from None
        stay = []
        for at, copy in copies.items():
            try:
                shutil.copytree(copy, at, copy_function=_put_back, dirs_exist_ok=True)
                _removed(copy)
            except OSError:
                stay.append(copy)
        if stay:
            raise OutlookError(f"{path} was not written ({exc}) and is as it was, but for its pictures, which are now in {' and '.join(stay)}.") from None
        raise
    stay = [old for old in (kept, *copies.values()) if not _removed(old)]
    if stay:
        left["note"] = f"What was there before could not be deleted, and is now {' and '.join(stay)}."


DAYS_ONLY = ("This is an all-day event: give `start` and `end` as dates, or all_day false with them to give it times; "
             "nothing was changed.")
CHANGED_ONES = ("{} occurrence(s) of this series were moved, changed or deleted. With a new time for the series Outlook puts "
                "them all back as planned, the deleted ones too, so nothing was changed. If the user agrees, make the call "
                "again with reset_changed_occurrences true.")
UNCHECKED_ONES = ("Outlook doesn't tell whether occurrences of this series were moved, changed or deleted. With a new time for the "
                  "series it puts any there are back as planned, the deleted ones too, so nothing was changed. Ask the user: if there "
                  "are none, or they may go back, make the call again with reset_changed_occurrences true.")
NO_HTML = "Outlook gives programs no HTML of a meeting message or an event, so this is its plain text."


def cut(text: str | None, max_chars: int) -> dict:
    text = text or ""
    return {"body": text[:max_chars], "body_length": len(text), "truncated": len(text) > max_chars}


def right_to_left(text: str) -> bool:
    """Whether text starts, in its first letter that has a direction, with a
    right-to-left script (Hebrew, Arabic...)."""
    import unicodedata
    for c in text:
        d = unicodedata.bidirectional(c)
        if d in ("R", "AL"):
            return True
        if d == "L":
            return False
    return False


# An empty line as Outlook writes one: its paragraphs have no space between
# them, so a blank line is a paragraph of its own.
EMPTY_LINE = "<p class=MsoNormal>&nbsp;</p>"


def text_to_html(text: str, inline: bool = False) -> str:
    """Plain text as HTML paragraphs: blank lines split paragraphs (with an
    empty line between them, as Outlook writes it), newlines are <br>. A
    paragraph that starts in a right-to-left script is set right to left, so
    Outlook aligns it to the right.

    class=MsoNormal is Outlook's own paragraph style on Windows (no margins,
    the user's fonts). Legacy Outlook on the Mac has no such style: `inline`
    says the same in each paragraph (no margins; Arial for right-to-left
    text, which Aptos has no letters for and the Mac would show in Times)."""
    import html
    plain, rtl = "", "direction:rtl;text-align:right"
    if inline:
        plain, rtl = "margin:0", "margin:0;direction:rtl;text-align:right;font-family:Arial,sans-serif"
    out = []
    for p in text.replace("\r\n", "\n").split("\n\n"):
        if not p.strip():
            continue
        if right_to_left(p):
            tag = f'<p class=MsoNormal dir="rtl" style="{rtl}">'
        else:
            tag = f'<p class=MsoNormal style="{plain}">' if plain else "<p class=MsoNormal>"
        out.append(tag + html.escape(p).replace("\n", "<br>") + "</p>")
    gap = f'<p class=MsoNormal style="{plain}">&nbsp;</p>' if plain else EMPTY_LINE
    return gap.join(out)


def html_of_plain(text: str) -> str:
    """A plain-text draft of Outlook for Mac as HTML, with the quoted message in
    the element Outlook has around it in other drafts. In plain text that is a
    line like "On ... wrote:", in the user's language, an empty one, and the
    message moved in by four spaces. All from there on counts as quoted: nothing
    is sure to tell answers typed between its lines from the message, and a line
    too many can be seen."""
    import re

    def paragraphs(part: list[str]) -> str:
        part = re.sub(r"\n{3,}", "\n\n", "\n".join(part).strip("\n"))
        return text_to_html(re.sub("(?m)^ +", lambda m: "\xa0" * len(m[0]), part), inline=True)
    lines = text.replace("\r\n", "\n").replace("\r", "\n").rstrip().split("\n")
    plain = [x.translate(_PLAIN).rstrip() for x in lines]
    last = max((i for i, x in enumerate(plain) if x.startswith("    ")), default=0)  # that is moved in

    def opens(i: int) -> bool:
        if plain[i][:1] == " " or plain[i][-1:] != ":":
            return False
        said = re.sub(r"<[^<>]+@[^<>]+>", "", plain[i])
        if len(re.findall(r"\d+", said)) < 4:  # a date and a time: not "Agenda for 10:"
            return False
        return (said != plain[i]  # with an address: the user may have typed right below it
                or not plain[i + 1] and next(plain[n] for n in range(i + 1, last + 1) if plain[n]).startswith("    "))
    at = next(filter(opens, range(last)), None)
    head = at is not None
    if at is None:
        at = _quote_line(lines)
    if at is None:
        return paragraphs(lines)
    empty, quote = '<p class=MsoNormal style="margin:0">&nbsp;</p>', paragraphs(lines[at:at + 1] if head else lines[at:])
    part, moved = [], True
    for i in range(at + 1, len(lines) + 1) if head else ():
        ends = i == len(lines)
        if ends or (plain[i] and plain[i].startswith("    ") != moved):
            if any(x.strip() for x in part):
                quote += f'<div style="margin-left:30px">{paragraphs(part)}</div>' if moved else paragraphs(part)
                quote += "" if ends or plain[i - 1] else empty
            part, moved = [], not moved
        if not ends:
            part.append(re.sub(r"^(\W*?)[ \xa0]{4}", r"\1", lines[i]) if moved else lines[i])
    return paragraphs(lines[:at]) + empty + f'<span id="OLK_SRC_BODY_SECTION">{quote}</span>'


def body_of(document: str) -> str:
    """What is between an HTML document's <body> and </body> (all of it if it has none)."""
    import re
    m = re.search(r"<body[^>]*>(.*)</body>", document, flags=re.IGNORECASE | re.DOTALL)
    return m.group(1) if m else document


def with_body(document: str, fragment: str) -> str:
    """`document` (Outlook's HTML, with its styles and so the user's fonts)
    with its body replaced by `fragment`. A document without a <body> gives
    `fragment` alone."""
    import re
    m = re.search(r"<body[^>]*>", document, flags=re.IGNORECASE)
    if m is None:
        return fragment
    end = None
    for end in re.finditer(r"</body>", document, flags=re.IGNORECASE):
        pass
    tail = document[end.start():] if end else "</body></html>"
    return document[:m.end()] + fragment + tail


def add_below(document: str, fragment: str) -> str:
    """`fragment` placed at the end of an HTML document's body."""
    import re
    m = None
    for m in re.finditer(r"</body>", document, flags=re.IGNORECASE):
        pass
    if m is None:
        return document + fragment
    return document[:m.start()] + fragment + document[m.start():]


def insert_html_on_top(document: str, fragment: str) -> str:
    """`fragment` placed at the start of an HTML document's body."""
    import re
    m = re.search(r"<body[^>]*>", document, flags=re.IGNORECASE)
    if m is None:
        return fragment + document
    return document[:m.end()] + fragment + document[m.end():]


def _char_pattern(c: str) -> str:
    """A regex for one character as HTML may spell it: itself, its named
    entity, or a decimal or hex character reference."""
    import html.entities
    import re
    forms = [re.escape(html.escape(c, quote=False))]
    if c in "\"'":
        forms.append(re.escape(c))
    name = html.entities.codepoint2name.get(ord(c))
    if name:
        forms.append(f"&{name};")
    if c == "'":
        forms.append("&apos;")
    forms.append(f"&#0*{ord(c)};")
    forms.append(f"&#[xX]0*{ord(c):x};".replace(f"{ord(c):x}", "".join(
        f"[{h.lower()}{h.upper()}]" if h.isalpha() else h for h in f"{ord(c):x}")))
    return "(?:" + "|".join(dict.fromkeys(forms)) + ")"


def edit_html_text(document: str, edits, notes: list[str] | None = None) -> tuple[str, list[int]]:
    """Make text changes in an HTML document's body, all or none.

    Each edit has `find`, `replace` and `every`. `find` matches text between
    tags only (never inside a tag, the <head> or a <style>), with any run of
    spacing in it matching any spacing in the document, which Outlook wraps
    and fills with &nbsp;. The quoted earlier message is someone else's words:
    only an edit with `quoted` reaches it. Returns the new document and how
    many places each edit changed, and adds to `notes` what was left as it was in
    the quoted message; raises OutlookError, changing nothing, when an edit finds
    nothing or, without `every`, more than one place."""
    import html
    import re
    from ..errors import OutlookError
    m = re.search(r"<body[^>]*>", document, flags=re.IGNORECASE)
    start = m.end() if m else 0
    counts: list[int] = []
    for e in edits:
        words = ["".join(_char_pattern(c) for c in w) for w in e.find.split()]
        space = r"(?:\s|&nbsp;|&#0*160;|&#[xX]0*[aA]0;)+"
        pattern = re.compile(space.join(words))
        tags = [(t.start(), t.end()) for t in re.finditer(r"<[^>]*>", document)]

        def in_text(a: int, b: int) -> bool:
            # no tag overlaps [a, b): the match lies in one run of text
            return all(b <= ts or a >= te for ts, te in tags)

        hits = quoted = [h for h in pattern.finditer(document, start) if in_text(h.start(), h.end())]
        if not e.quoted:
            quotes = quotes_in_html(document)
            own = [h for h in hits if all(h.end() <= a or h.start() >= b for a, b in quotes)]
            if hits and not own:
                at = max(a for a, _ in quotes if a <= hits[0].start())
                first = " ".join(html.unescape(re.sub(r"<[^<>]*>", " ", document[at:at + 3000])).split())[:60]
                raise OutlookError(f"{e.find!r} is only in the quoted earlier message, which edits leave as it "
                                   f"was (it starts at {first!r}); nothing was changed. If the user wants the quoted text itself "
                                   "changed, set `quoted` on the edit.")
            hits = own
        if not hits:
            raise OutlookError(f"{e.find!r} is not in the draft's text as one piece; nothing was "
                               "changed. It may run across a formatting change: use a shorter "
                               "piece, or give the user's whole new text as `body`, without the signature and "
                               "the quoted original: those stay.")
        if len(hits) > 1 and not e.every:
            raise OutlookError(f"{e.find!r} appears {len(hits)} times in the draft; nothing was "
                               "changed. Give a longer piece, or set `every`.")
        if notes is not None and len(quoted) > len(hits):
            notes.append(f"{e.find!r} is in the quoted earlier message too, which edits leave as it was.")
        find, new = (re.sub(r"\r\n?", "\n", t) for t in (e.find, e.replace))
        # The breaks at the ends of `find` match nothing, so as many in `replace` are no new lines.
        blank = " \t\n"
        before, after = find[:len(find) - len(find.lstrip(blank))].count("\n"), find[len(find.rstrip(blank)):].count("\n")
        new = re.sub(rf"\A(?:[ \t]*\n){{0,{before}}}", "", new)
        new = re.sub(rf"(?:\n[ \t]*){{0,{after}}}\Z", "", new)
        if "\n" in find.strip(blank):  # a line the document's source wraps, as text between tags has no other breaks
            new = re.sub(r"(?<!\n)\n(?!\n)", " ", new)
        new = html.escape(new, quote=False).replace("\n", "<br>")
        for h in reversed(hits):
            document = document[:h.start()] + new + document[h.end():]
        counts.append(len(hits))
    return document, counts


# -- conversations -------------------------------------------------------------

_PREFIX = r"(?:re|fw|fwd|aw|wg|sv|vs|tr|rv|r|enc|res|antw|odp|vb|ynt|תשובה|השב|העבר|הועבר)"


def topic(subject: str | None) -> str:
    """A subject without its reply and forward prefixes ("RE: FW: Re[2]: x" -> "x")."""
    import re
    s = (subject or "").strip()
    while True:
        t = re.sub(r"^\s*" + _PREFIX + r"\s*(?:\[\d+\]|\(\d+\))?\s*[:：]\s*",
                   "", s, flags=re.IGNORECASE)
        if t == s:
            return s
        s = t


# With the vowel and other marks of Hebrew, Arabic, Indian scripts and Thai,
# which are not \w.
_HEADER_LINE = r"^\s*[*]{0,2}([^\W\d][\w .'\u0591-\u05c7\u064b-\u065f\u0900-\u0dff\u0e31-\u0e4e-]{0,25}?)[*]{0,2}\s*:"
# "From" as Outlook and other mail programs write it above a quoted message.
_FROM = {"from", "von", "de", "da", "van", "från", "fra", "od", "от", "от кого", "від", "kimden", "lähettäjä",
         "feladó", "expéditeur", "remitente", "mittente", "afzender", "από", "מאת", "من", "发件人", "寄件者",
         "寄件人", "差出人", "送信者", "보낸 사람", "보낸사람", "ผู้ส่ง", "จาก", "người gửi", "từ", "dari", "daripada", "de la", "از", "frá", "saatja", "nuo", "šalje",
         "pošiljatelj", "nga", "प्रेषक", "से", "pengirim", "avsändare", "afsender", "avsender", "expeditor", "gönderen",
         "од", "кімнен", "sendandi", "nork", "oddi wrth", "فرستنده", "від кого"}


_SUBJECT = {"subject", "betreff", "objet", "asunto", "assunto", "oggetto", "onderwerp", "ämne", "emne", "aihe", "temat",
            "předmět", "predmet", "zadeva", "tárgy", "subiect", "тема", "предмет", "относно", "konu", "θέμα", "נושא",
            "الموضوع", "موضوع", "主题", "主旨", "件名", "제목", "เรื่อง", "chủ đề", "subjek", "perihal", "assumpte", "gaia",
            "efni", "teema", "temats", "tema", "विषय"}
# The words between the dashes above it.
_ORIGINAL = {"original message", "original appointment", "forwarded message", "ursprüngliche nachricht", "originalnachricht",
             "weitergeleitete nachricht", "message d'origine", "message original", "message transféré", "mensaje original",
             "mensaje reenviado", "messaggio originale", "messaggio inoltrato", "mensagem original", "mensagem encaminhada",
             "oorspronkelijk bericht", "doorgestuurd bericht", "ursprungligt meddelande", "opprinnelig melding",
             "oprindelig meddelelse", "alkuperäinen viesti", "wiadomość oryginalna", "původní zpráva", "pôvodná správa",
             "eredeti üzenet", "mesaj original", "исходное сообщение", "пересылаемое сообщение", "оригінальне повідомлення",
             "orijinal ileti", "orijinal mesaj", "özgün ileti", "αρχικό μήνυμα", "הודעה מקורית", "הודעה שהועברה",
             "الرسالة الأصلية", "رسالة أصلية", "پیام اصلی", "原始邮件", "原始郵件", "邮件原件", "元のメッセージ", "원본 메시지",
             "ข้อความต้นฉบับ", "thư gốc", "pesan asli", "оригинално съобщение", "missatge original", "izvorna poruka",
             "originalna poruka", "izvirno sporočilo", "algne kiri", "sākotnējais ziņojums"}
# The line Apple Mail puts above the headers instead.
_LEAD_IN = {"begin forwarded message:", "anfang der weitergeleiteten nachricht:", "début du message réexpédié :",
            "inicio del mensaje reenviado:", "inizio messaggio inoltrato:", "início da mensagem reencaminhada:",
            "begin doorgestuurd bericht:", "начало переадресованного сообщения:", "תחילת ההודעה שהועברה:"}
_DIRECTION_MARKS = dict.fromkeys([0x200E, 0x200F, 0x061C, *range(0x202A, 0x202F), *range(0x2066, 0x206A)])
_PLAIN = {**_DIRECTION_MARKS, 0x2019: "'", 0xA0: " ", 0xFF1A: ":"}  # as the lists above are written


def _sender_line(line: str, words: set[str] = _FROM) -> bool:
    """Whether a line says who a quoted message is from: "From: ..." """
    import re
    m = re.match(_HEADER_LINE, line)
    return bool(m) and m.group(1).strip().casefold() in words


def _quote_headers(lines: list[str], divided: bool = False) -> bool:
    """Whether the lines start with the headers of a quoted message: three or
    more "Name: value" lines, among them the sender, the date and time it
    was sent, and the subject or, where that is not in a known language, an
    address of the sender. The sender comes first; below a line of dashes it
    may come later (Thunderbird starts with the subject). A memo, a letter to
    check, a website's form and "From: Tel Aviv, To: Paris, Date: ..." are a
    message's own text. When in doubt it is not a quote: one left in does less
    harm than lines lost."""
    import re
    if not divided and not _sender_line(lines[0]):
        return False
    heads: list[str] = []
    before = ""
    for x in filter(str.strip, lines):
        if re.match(_HEADER_LINE, x):
            heads.append(x)
        elif not heads or not (re.search("[;@]", x) or before.rstrip().endswith((";", ","))):
            break  # else a long To or Cc that goes on below
        before = x
    if len(heads) < 3:
        return False
    date = r"(?<!\d)\d{4}(?!\d)|\d[/.-]\d{1,2}[/.-]\d{2}(?!\d)|(?<![\d:.])\d{1,2}\.?\s[^\W\d]{3}|[^\W\d]{3}\.?\s\d{1,2}(?![\d:.])"
    if not any(re.search(date, x.split(":", 1)[1]) and re.search(r"\d\s?[:.h]\s?\d{2}(?!\d)", x) for x in heads[:5]):
        return False
    known = any(_sender_line(x, _SUBJECT) for x in heads)
    return any((known or "@" in x) and _sender_line(x) for x in heads[:4])


_WROTE = r"^On (?=.*\d).{4,200} wrote:$"


def _quote_line(whole: list[str]) -> int | None:
    """The line of a plain-text body where the quoted earlier message starts,
    None when there is none. The quote starts at an "On ... wrote:"
    line with a date, at "-----Original Message-----" in the languages of _ORIGINAL, at
    another line of that shape or Outlook's underline with the sender right
    below it, or at the headers of the earlier message (_quote_headers), below
    other dashes or by themselves."""
    import re
    lines = [x.translate(_PLAIN) for x in whole]  # Hebrew and Arabic mail has the marks
    for i, line in enumerate(lines):
        st = line.strip()
        dashes = re.fullmatch(r"-{2,}\s*([^-]{3,40}?)\s*-{2,}", st)
        if dashes:
            quote = dashes.group(1).casefold() in _ORIGINAL or _quote_headers(lines[i + 1:i + 80], divided=True)
        else:
            quote = re.match(_WROTE, st) or _quote_headers(lines[i:i + 80])
        if not quote and re.fullmatch(r"_{10,}|-----[^\s-][^-]*[^\s-]-----", st):  # as Outlook draws them
            quote = _sender_line(next((x for x in lines[i + 1:i + 14] if x.strip()), ""))
        if quote:
            above = [k for k in range(i) if lines[k].strip()][-1:]
            if above and lines[above[0]].strip().casefold() in _LEAD_IN:
                i = above[0]
            return i
    return None


def new_text(body: str | None) -> tuple[str, bool]:
    """The part of a plain-text body above the quoted earlier message, and
    whether a quoted part was cut off."""
    text = (body or "").replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    i = _quote_line(lines)
    return (text.rstrip(), False) if i is None else ("\n".join(lines[:i]).rstrip(), True)


def preview_of(text: str | None, length: int, cut_off: bool = False) -> str:
    """The start of what a message itself says, on one line: without the message
    it answers, the addresses of its links and pictures and the invisible signs
    that newsletters fill Outlook's own preview with. `cut_off`: the text ends in
    the middle, perhaps of the headers of the message it answers."""
    import re
    start = (text or "")[:2000].replace("\r\n", "\n").replace("\r", "\n")
    # Gmail wraps its line above a quote: "On ... Ana <ana@x.com>" and "wrote:" below it.
    start = re.sub(r"(?m)^(On (?=.*\d).{4,200}(?:@\S+>|<))\n((?:\S+@\S+> )?wrote:)$", r"\1 \2", start)
    own, quote = new_text(start)
    if cut_off and not quote:
        rest = new_text(start + "\nSubject: .")
        own = rest[0] if rest[1] else own

    def line(part: str) -> str:
        link = r"(?:https?:|mailto:|tel:|cid:)"
        shown = re.sub(rf"<{link}[^<>]*(?:>|\Z)|\[{link}[^\[\]]*(?:\]|\Z)", " ", part)
        words = (w.strip("\u00ad\u034f\u200b\u200c\u200d\u2060\ufeff") for w in shown.split())
        return " ".join(w for w in words if w.strip("\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2068\u2069"))
    return (line(own) or line(start))[:length].rstrip()


def whole_text(text: str) -> str:
    """Without the half of a sign (an emoji, say) that is left where Outlook
    cut a text: no answer can be written with one in it."""
    return text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "ignore")


def names_in_row(names: list[str], cut_off: bool = False) -> str:
    """The recipients of a message in one row of a list, the first five."""
    names = [n for n in names if n]
    return "; ".join(names[:5]) + ("; ..." if cut_off or len(names) > 5 else "")


def told(sender: str | None, email: str | None, to: str, preview: str, replied: bool, forwarded: bool,
         flag: str | None, due: str | None) -> dict[str, Any]:
    """What a list tells of a message only where there is something to tell."""
    return clean({"email": email if email and "@" in email and email != sender else None, "to": to, "preview": preview,
                  "replied": replied or None, "forwarded": forwarded or None,
                  "flag": flag, "due": due if flag == "follow_up" else None})


# The element a quoted message starts with: the headers under Outlook's line
# (Windows and Mac) and on the web, and what Gmail and Apple Mail hold it in.
_QUOTE_ELEMENT = (r"(?P<headers><div\b[^<>]*(?:\bstyle=(?:\"[^\"<>]*|'[^'<>]*)border-top:\s*solid #(?:E1E1E1|B5C4DF) 1\.0pt"
                  r"|\bid=[\"']?(?:divRplyFwdMsg|mail-editor-reference-message-container)\b)"
                  r"|<span\b[^<>]*\bid=[\"']?OLK_SRC_BODY_SECTION\b)"
                  r"|(?P<holder><(?:div\b[^<>]*\bclass=[\"']?[^\"'<>]*\b(?:gmail_quote|yahoo_quoted)|(?P<cite>blockquote\b[^<>]*\btype=[\"']?cite\b)))")
_BLOCKS = {"p", "div", "br", "tr", "li", "hr", "table", "blockquote", "pre", "h1", "h2", "h3", "h4", "h5", "h6"}


def _text_lines(document: str) -> tuple[list[str], list[int]]:
    """The lines of text in an HTML document, and where each starts."""
    import html
    import re
    lines, starts, fresh = [], [], True
    for t in re.finditer(r"<!--.*?(?:-->|\Z)|<(style|script|title)\b.*?(?:</\1\s*>|\Z)|<(/?)(\w+)\b[^<>]*>|<[!?][^<>]*>|[^<]+|<",
                         document, re.IGNORECASE | re.DOTALL):
        if t.group().startswith("<") and len(t.group()) > 1:
            fresh = fresh or (t.group(3) or "").lower() in _BLOCKS
            continue
        text = " ".join(html.unescape(t.group()).split())
        if not text:
            continue
        if fresh:
            lines.append("")
            starts.append(t.end() - len(t.group().lstrip()))
            fresh = False
        lines[-1] += (" " if t.group()[0].isspace() and lines[-1] else "") + text + (" " if t.group()[-1].isspace() else "")
    return lines, starts


def _element_end(document: str, start: int) -> int:
    """Where the element that starts at `start` ends."""
    import re
    name, depth = re.compile(r"<(\w+)").match(document, start).group(1), 0
    for t in re.compile(rf"<(/?){name}\b[^<>]*>", re.IGNORECASE).finditer(document, start):
        depth += -1 if t.group(1) else 1
        if depth == 0:
            return t.end()
    return len(document)


def quotes_in_html(document: str, marked: bool = False) -> list[tuple[int, int]]:
    """Where quoted earlier messages are in an HTML body. One that an element
    holds ends with it, and what is written below is the user's own; any other
    goes on to the end. It starts at the element, or at the line of text above it.
    `marked`: only those with an element, not what is known by its text alone."""
    import re
    from bisect import bisect_left
    lines, starts = _text_lines(document)
    end = len(document)

    def headed(m) -> bool:
        """With the headers deleted, what follows may be the user's own."""
        a, b = bisect_left(starts, m.start()), bisect_left(starts, _element_end(document, m.start()))
        return a < b and (_sender_line(lines[a].translate(_PLAIN)) or sum(":" in x.translate(_PLAIN) for x in lines[a:b]) > 1
                          or re.search(r"\d.*:$", lines[a].translate(_PLAIN).strip()) is not None)

    marks = [m for m in re.finditer(_QUOTE_ELEMENT, document, re.IGNORECASE) if m["holder"] or headed(m)]
    found, at = [], 0
    while True:
        m = next((m for m in marks if m.start() >= at), None)
        k = bisect_left(starts, at)
        if marked:
            k = max(k, bisect_left(starts, m.start()) - 1) if m else len(lines)
            above, first = ("".join(lines[n:n + 1]).translate(_PLAIN).strip() for n in (k, k + 1))
            dated = r"\d[:.]\d\d\b.*:$"  # "Am 21.12.2026 um 09:00 schrieb Ben:", which Apple Mail has above it or in it
            i = 0 if above.casefold() in _LEAD_IN or above.strip("- ").casefold() in _ORIGINAL or (m and m["holder"] and (
                re.match(_WROTE, above) or (m["cite"] and re.search(dated, above) and not re.search(dated, first)))) else None
        else:
            i = _quote_line(lines[k:])
        first = starts[k + i] if i is not None else end
        start = min(first, m.start() if m else end)
        if start == end:
            return found
        # An element holds it when at most the "On ... wrote:" is above it.
        held = m and m["holder"] and bisect_left(starts, m.start()) - bisect_left(starts, start) <= 1
        at = _element_end(document, m.start()) if held else end
        found.append((start, at))


# -- the working week ---------------------------------------------------------------

DAYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"]


def week(days, start: int, end: int) -> dict[str, Any] | None:
    """A working week, its hours given in minutes after midnight; None when it
    has no days or no such hours. A night shift ends before it starts."""
    days = [d for d in DAYS if d in days]
    if not days or not 0 <= start < 24 * 60 or not 0 <= end <= 24 * 60:
        return None
    end = min(end or 24 * 60, 24 * 60 - 1)  # midnight is told as 23:59
    return {"days": days, "start": f"{start // 60:02}:{start % 60:02}", "end": f"{end // 60:02}:{end % 60:02}"}


def week_in_xml(document: str, bias: int | None = None) -> dict[str, Any] | None:
    """The working week in the settings a mailbox keeps (WorkHoursVersion1):
    its days, and from the first of its hours to the last. Those are in a time
    zone of their own, named when it isn't `bias` minutes behind UTC."""
    from xml.etree import ElementTree
    found: dict[str, list[str]] = {}
    for e in ElementTree.fromstring(document).iter():
        found.setdefault(e.tag.rpartition("}")[2], []).append((e.text or "").strip())

    def minutes(name: str) -> list[int]:
        return [int(t[:2]) * 60 + int(t[3:5]) for t in found.get(name, [])]
    days = {d[:3].lower() for d in " ".join(found.get("WorkDays", [])).split()}
    starts, ends = minutes("Start"), [m or 24 * 60 for m in minutes("End")]
    out = week(days, min(starts), max(ends)) if starts and ends else None
    its = int(found["Bias"][0]) if found.get("Bias") else bias  # the first is the zone's, the rest are of its summer time
    if out and None not in (bias, its) and its != bias:
        out["time_zone"] = found.get("Name", [""])[0] or f"UTC{'-' if its > 0 else '+'}{abs(its) // 60:02}:{abs(its) % 60:02}"
    return out


def readable(read) -> dict[str, Any]:
    """What `read` gives of an item, or why it can't be read: the other items
    of the answer are worth having without it."""
    from ..errors import OutlookError, no_answer, unexpected
    try:
        return read()
    except Exception as exc:  # noqa: BLE001 - deleted or moved meanwhile, or out of reach
        if no_answer(exc):
            raise
        return {"error": f"This item could not be read. {exc if isinstance(exc, OutlookError) else unexpected(exc)}"}


# -- a new text in a draft ---------------------------------------------------------

_TOKEN = (r"<!--.*?(?:-->|\Z)|<(?P<skip>style|script|title)\b.*?(?:</(?P=skip)\s*>|\Z)"
          r"|<(?P<close>/?)(?P<name>\w+(?::\w+)?)\b[^<>]*>|<[!?][^<>]*>|[^<]+|<")
_VOID = {"br", "hr", "img", "meta", "link", "input", "col", "area", "base", "wbr", "embed", "source"}
# What a signature is in: the element Outlook on the web and this server use,
# or the bookmark classic Outlook puts on one it adds. The bookmark is a name on
# the first words, and a style on the rest.
_HOLDER = r"<div\b[^<>]*(?<![\w-])id=[\"']?Signature(?![\w-])"
_BOOKMARK = r"<a\b[^<>]*(?<![\w-])name=[\"']?_MailAutoSig\b"
_BOOKMARKED = r"<\w+\b[^<>]*\bmso-bookmark:\s*[\"']?_MailAutoSig\b"
# Below a text, up to the next paragraph: the tags that end it, and nothing to see.
_REST = (r"(?:\s|&nbsp;|</[^<>]+>|<(?:o:p|span|b|i|u|em|strong|font|a)\b[^<>]*>|<br\b[^<>]*>(?=\s*</p)"
         r"|<!--.*?-->|<!\[[^<>]*>)*")


def as_signature(html: str) -> str:
    """A signature's HTML, marked as one for `rewrite`."""
    return f'<div id="Signature">{html}</div>'


def _tokens(document: str, start: int, end: int):
    import re
    return re.compile(_TOKEN, re.IGNORECASE | re.DOTALL).finditer(document, start, end)


def _content(document: str, start: int, end: int) -> list[tuple[int, int]]:
    """Where each text and picture between two places of a document is."""
    import html
    return [t.span() for t in _tokens(document, start, end)
            if (t["name"].lower() == "img" if t["name"] else t.group()[:2] not in ("<!", "<?") and not t["skip"]
                and html.unescape(t.group()).split())]


def _unpaired(document: str, start: int, end: int) -> tuple[list[tuple[str, int, str]], list[str]]:
    """The tags between two places that end below them (name, place, tag), and
    those that end something from above them."""
    opened: list[tuple[str, int, str]] = []
    closed: list[str] = []
    for t in _tokens(document, start, end):
        name = (t["name"] or "").lower()
        if not name or name in _VOID:
            continue
        if not t["close"]:
            if name in _BLOCKS and opened and opened[-1][0] == "p":  # a <p> needs no </p>
                opened.pop()
            opened.append((name, t.start(), t.group()))
            continue
        at = next((i for i in reversed(range(len(opened))) if opened[i][0] == name), None)
        if at is not None:
            del opened[at:]
        elif name != "p":
            closed.append(t.group())
    return opened, closed


def _finished(document: str, start: int, at: int, end: int) -> int:
    """`at`, moved to the end of the paragraph, list or table it is in: below
    it are only empty lines, or other text."""
    import re
    while at < end:
        at = re.compile(_REST, re.IGNORECASE | re.DOTALL).match(document, at, end).end()
        held = next((i for name, i, _ in _unpaired(document, start, at)[0] if name in ("table", "ul", "ol")), None)
        below = at if held is None else _element_end(document, held)
        if not at < below <= end:
            break
        at = below
    return at


def _own_end(document: str, start: int, end: int) -> int:
    """Where the text and pictures between two places end."""
    found = _content(document, start, end)
    return _finished(document, start, found[-1][1], end) if found else start


def _with_tags(document: str, start: int, at: int) -> int:
    """`at`, moved above the tags that open right before it."""
    import re
    while True:
        tag = document.rfind("<", start, at)
        if tag < 0 or not re.fullmatch(r"<(?!/|!|br\b|img\b)[^<>]*>\s*", document[tag:at], re.IGNORECASE):
            return at
        at = tag


def _signature_in(document: str, start: int, end: int, signatures=()) -> tuple[int, int] | None:
    """Where the signature is between two places: what is marked as one, else
    the last lines when they are those of one of `signatures` (their HTML).
    Nothing tells a one-line signature from the same line typed by hand (Outlook
    for Mac marks none), so that line stays too, and the answer names it: a line
    too many can be seen and taken out, a signature that is gone can not."""
    import re
    from bisect import bisect_left
    first = last = None  # of the bookmark
    for t in _tokens(document, start, end):
        if not t["name"] or t["close"]:
            continue
        if re.match(_HOLDER, t.group(), re.IGNORECASE):
            below = min(_element_end(document, t.start()), end)
            if _content(document, t.start(), below):
                return _with_tags(document, start, t.start()), below
        elif re.match(_BOOKMARK, t.group(), re.IGNORECASE):
            first = t.start() if first is None else first
            last = t.start()
        elif first is not None and re.match(_BOOKMARKED, t.group(), re.IGNORECASE):
            last = t.start()
    if first is not None:
        below = min(_element_end(document, last), end)
        if _content(document, first, below):
            return _with_tags(document, start, first), _finished(document, first, below, end)
    found = _content(document, start, end)
    if not found:
        return None
    lines, starts = _text_lines(document)
    lines = [*map(_squeezed, lines[bisect_left(starts, start):bisect_left(starts, end)])]
    best = (0, 0)  # its lines, and the pictures above them
    for s in signatures() if callable(signatures) else signatures:
        its, places = _text_lines(s)
        pictures = len(_content(s, 0, places[0] if its else len(s)))
        if lines[-len(its):] == [*map(_squeezed, its)] if its else pictures and all(document[a] == "<" for a, _ in found[-pictures:]):
            best = max(best, (len(its), pictures))
    if best == (0, 0):
        return None
    at = starts[bisect_left(starts, end) - best[0]] if best[0] else end
    return _with_tags(document, start, _above_pictures(document, start, at, best[1])), end


def _above_pictures(document: str, start: int, at: int, most: int) -> int:
    """`at`, moved above the pictures right before it."""
    above = _content(document, start, at)
    while most and above and document[above[-1][0]] == "<":
        at = above.pop()[0]
        most -= 1
    return at


def _signature_again(new: str, words: str, html: str) -> tuple[int, int, bool] | None:
    """Where a new text has the draft's signature (its squeezed words, and its
    HTML) once more, and whether with other words: marked as one, or as its last
    lines."""
    quote = next((a for a, _ in quotes_in_html(new, marked=True)), len(new))
    lines, places = _text_lines(new)
    said = [_squeezed(x) for x in lines]
    marked = _signature_in(new, 0, quote)
    if marked:
        return *marked, ("".join(x for x, at in zip(said, places) if marked[0] <= at < marked[1]) != words
                         or not _linked(new[slice(*marked)]) <= _linked(html))
    for i in reversed(range(len(said))):
        tail = "".join(said[i:])
        if tail == words != "":
            at = places[i]
            for a, b in reversed(_content(new, 0, at)):
                if not _image_sources(new[a:b]) & _image_sources(html):
                    break  # not the signature's own
                at = a
            return at, len(new), not _linked(new[at:]) <= _linked(html)
        if len(tail) > len(words):
            break
    return None


def _look(document: str) -> dict[str, str]:
    """The direction, language and style a document sets for all of it."""
    import re
    return {name.lower(): value.strip("\"'") for tag in re.findall(r"<(?:html|body)\b[^<>]*>", document, re.IGNORECASE)
            for name, value in re.findall(r"\s(dir|lang|style)=(\"[^\"]*\"|'[^']*'|[^\s\"'>]+)", tag, re.IGNORECASE)}


def _inside(document: str) -> tuple[int, int]:
    """Where an HTML document's body starts and ends."""
    import re
    m = re.search(r"<body[^>]*>", document, re.IGNORECASE)
    ends = [e.start() for e in re.finditer(r"</body\b", document, re.IGNORECASE)]
    return m.end() if m else 0, ends[-1] if ends else len(document)


def has_signature(document: str) -> bool:
    """Whether a new message or reply has a marked signature with something in
    it. The quoted message can have its sender's."""
    start, end = _inside(document)
    quotes = quotes_in_html(document)
    return _signature_in(document, start, quotes[0][0] if quotes else end) is not None


def signature_added(before: str, after: str) -> bool:
    """Whether Outlook put a signature in a message: there is one, and there is
    more in the message than before. The quoted message can have its sender's,
    so one in or below it counts only when nothing had Outlook's mark before."""
    def much(document: str) -> tuple[list[str], int]:
        return _text_lines(document)[0], len(_content(document, *_inside(document)))
    mark = "_MailAutoSig"
    below = mark in after and mark not in before and _signature_in(after, *_inside(after)) is not None
    return (has_signature(after) or below) and much(after) != much(before)


def _without(document: str, start: int, end: int, instead: str = "") -> str:
    """A document with `instead` in place of what is between two places. What
    starts above and ends there still ends, and what ends below still starts."""
    import re
    opened, closed = _unpaired(document, start, end)
    below = re.compile(r"\s*(?:<(\w+)|</(?!p\b)|\Z)", re.IGNORECASE).match(document, end)
    if opened and opened[-1][0] == "p" and below and (below[1] or "p").lower() in _BLOCKS - {"br"}:
        opened.pop()  # a <p> with no </p> ends with what it is in, or where the next paragraph starts
    return document[:start] + "".join(closed) + instead + "".join(tag for _, _, tag in opened) + document[end:]


def _squeezed(line: str) -> str:
    """A line of text for comparing: without spaces and direction marks, and
    without what plain text has for a link or a picture ("<https://...>",
    "[cid:...]")."""
    import re
    return "".join(re.sub(r"<(?:https?|mailto|tel|file):[^<>]*>|\[cid:[^\]]*\]", "", line.translate(_PLAIN)).split())


def _is_rule(line: str) -> bool:
    """Whether a squeezed line only divides: a line drawn above a quoted
    message, "-----Original Message-----", "Begin forwarded message:"."""
    import re
    return (bool(re.fullmatch(r"[-_]{5,}", line)) or line.casefold() in map(_squeezed, _LEAD_IN)
            or (line.startswith("--") and line.strip("-").casefold() in map(_squeezed, _ORIGINAL)))


def _repeated(said: list[str], quote: list[str], marked=()) -> tuple[int, int, bool] | None:
    """The first and the last of the lines `said` that repeat a quoted message,
    and whether they differ from it. A repeat starts with its headers (the time
    has to be the same; a name may be shorter, a line may be missing) or with
    its "On ... wrote:" and the line below, and goes on as it does. The same
    words without these are the caller's own: an answer below each question, a
    greeting. `marked`: the lines where an element for a quoted message starts,
    in which the dated line above it is enough. All squeezed."""
    import re
    from itertools import accumulate
    rules = []  # in any language where it is the draft's; else "-- Ana --" is the caller's own
    while quote and (_is_rule(quote[0]) or re.fullmatch(r"-{2,}[^-]{3,40}-{2,}", quote[0])):
        rules.append(quote[0])
        quote = quote[1:]

    def divides(line: str) -> bool:
        return line in rules or _is_rule(line)
    heads = next((i for i, x in enumerate(quote) if not re.match(r"[^\W\d][^:]{0,25}:", x)), len(quote))
    if heads < 3 and not (quote and quote[0].endswith(":")):
        return None
    names = [x.split(":")[0] for x in quote[:heads]]
    time = next((x for x in quote[:heads] if re.search(r"\d[:.h]\d\d", x)), None)
    all_of_it, ends = "".join(quote), [0, *accumulate(map(len, quote))]

    def go_on(line: str, at: int) -> int | None:
        """Where the quote is after this line. Plain text has a table's row in
        one line, marks before a list's items, and long lines may be wrapped."""
        if not line:  # a link or a picture as plain text has it
            return at
        for x in (line, re.sub(r"^(?:[-*+\u2022\u00b7\u25aa\u25e6\u00a7o]|\(?\w{1,3}[.)])", "", line)):
            if x and all_of_it.startswith(x, at) and (at + len(x) in ends or len(x) >= 20):
                return at + len(x)
        return next((e + len(q) for e, q in zip(ends, quote) if e >= at and q == line), None)  # some left out

    begins = {next((i for i in range(k, len(said)) if said[i] and not divides(said[i])), None) for k in marked}
    for i, line in enumerate(said):
        last, differs = i, False
        if heads >= 3:
            while last < len(said) and last - i < heads and said[last].split(":")[0] in names:
                last += 1
            if last - i < 3 or (time or line) not in said[i:last]:
                continue
            differs, at, last = said[i:last] != quote[:heads], ends[heads], last - 1
        elif line == quote[0] and ((i in begins and re.search(r"\d", line)) or go_on("".join(said[i + 1:i + 2]) or "\0", ends[1])):
            at = ends[1]
        else:
            continue
        while last + 1 < len(said) and (then := go_on(said[last + 1], at)) is not None:
            differs = differs or then - at > len(said[last + 1])
            last, at = last + 1, then
        while i and divides(said[i - 1]):
            i -= 1
        return i, last, differs
    return None


def _image_sources(html: str) -> set[str]:
    import re
    return set(re.findall(r"<img\b[^<>]*\bsrc=[\"']?([^\"'<>\s]+)", html, re.IGNORECASE))


def _linked(html: str) -> set[str]:
    """The pictures and web addresses in a piece of HTML, also those written out
    as "<https://...>"."""
    import re
    from html import unescape
    link = r"((?:https?|mailto|tel|file):[^\"'<>\s]+?)"
    found = re.findall(rf"\bhref=[\"']?{link}(?=[\"'<>\s])|&lt;(?:<a\b[^<>]*>)?{link}(?:</a>)?&gt;", html, re.IGNORECASE)
    return _image_sources(html) | {unescape("".join(x)).rstrip("/") for x in found}


def rewrite(document: str, new: str, signatures=(), reply: bool = False) -> tuple[str, list[str], str | None]:
    """A draft's HTML with `new` in place of the user's own text; what of the
    draft stays with it, the signature and the quoted earlier message; and what
    there is to say of it. Those two are never changed: where `new` repeats
    them, the draft's are the ones with the pictures and links. `signatures`:
    the HTML of those Outlook has, or a function that gives it, for a signature
    with no mark. `reply`: whether the draft is a reply or a forward: only there
    is a line "On ... wrote:" by itself the start of the quoted message. In a new
    message, or above a quoted message, it is one the user cites."""
    import re
    from bisect import bisect_left
    from functools import cache
    if callable(signatures):
        signatures = cache(signatures)  # they are files
    styles, page = "", re.search(r"<body([^>]*)>", new, re.IGNORECASE)
    if page:  # a document of the caller's own: its look comes along, and the draft keeps its own
        styles = "".join(x for x in re.findall(r"<style\b.*?</style\s*>", new[:page.start()], re.IGNORECASE | re.DOTALL)
                         if x not in document)
        ours, its = _look(document), _look(new)
        look = "".join(f' {name}="{value}"' for name, value in its.items() if ours.get(name) != value)
        new = new[slice(*_inside(new))]
        new = f"<div{look}>{new}</div>" if look else new
    start, end = _inside(document)
    lines, starts = _text_lines(document)

    def text(a: int, b: int) -> list[str]:
        return [x for x in map(_squeezed, lines[bisect_left(starts, a):bisect_left(starts, b)]) if x]
    marked = [q for q in quotes_in_html(document, marked=True) if start <= q[0] < end]
    by_text = [] if marked else [q for q in quotes_in_html(document) if start <= q[0] < end]
    if by_text and (not reply or _signature_in(document, by_text[0][0], end)):  # a signature is below the user's own text
        quotes = []
    else:
        quotes = marked or by_text
    k = 0
    while (i := _quote_line(lines[k:])) is not None and re.match(_WROTE, lines[k + i].translate(_PLAIN).strip()):
        k += i + 1
    if i is not None:
        sender = next((j for j in range(k + i, len(lines)) if _sender_line(lines[j].translate(_PLAIN))), k + i)
        if not marked or starts[sender] < marked[0][0]:
            # Headers with no element for them, in a new message too: a pasted block too many can be seen, `kept`
            # names it and `whole` replaces it, but the message a reply is about would be gone.
            marked, by_text, quotes = [], [], [(starts[k + i], len(document))]
    differs = False  # what `new` had of them, and was left out
    for a, b in quotes:
        its, theirs, regions = text(a, b), _linked(document[a:b]), quotes_in_html(new, marked=True)
        said, places = _text_lines(new)
        said = [_squeezed(x) for x in said]
        same = next(((x, y) for x, y in regions if _linked(new[x:y]) == theirs
                     and [z for z in said[bisect_left(places, x):bisect_left(places, y)] if z] == its), None)
        found = None if same else _repeated(said, its, [bisect_left(places, x) for x, _ in regions])
        if same:
            cut, after = same
        elif found:
            first, last, other = found
            cut, goes_on = places[first], last
            if marked and b == len(document):
                last = len(said) - 1  # nothing of the user's own is below it
            last = max([last, *(bisect_left(places, y) - 1 for x, y in regions if x <= cut < y)])
            after = places[last + 1] if last + 1 < len(said) else len(new)
            if not marked or b < len(document):  # a picture below it is the caller's
                after = next((x for x, y in _content(new, places[last], after) if _image_sources(new[x:y]) - theirs), after)
            differs = differs or other or any(said[goes_on + 1:last + 1]) or not _linked(new[cut:after]) <= theirs
            after = _with_tags(new, places[last], after)
        else:
            continue
        cut = _with_tags(new, 0, cut)
        if _content(new, after, len(new)):  # the empty line above it is one between two texts now
            new = _without(new, cut, after)
        else:
            new = _without(new, _own_end(new, 0, cut), len(new))
    own: list[tuple[int, int]] = []  # the user's part above, between and below those that stay
    signed, at = False, start
    for a, b in [*((a, min(b, end)) for a, b in quotes), (end, end)]:
        a = _with_tags(document, at, a) if a < end else end
        sig = None if signed else _signature_in(document, at, a, signatures)
        if sig:
            signed = True
            again = _signature_again(new, "".join(text(*sig)), document[slice(*sig)])
            if again:
                differs = differs or again[2]
                new = _without(new, _own_end(new, 0, _with_tags(new, 0, again[0])), again[1])
        own += [(at, sig[0]), (sig[1], a)] if sig else [(at, a)]
        at = b
    filled = [bool(_content(document, a, b)) for a, b in own]
    there = filled.index(True) if any(filled) else 0
    for i in reversed(range(len(own))):
        a, b = own[i][0], _own_end(document, *own[i])
        if a < b or i == there:
            document = _without(document, a, b, new if i == there else "")
    if styles:
        head = re.search(r"</head\s*>", document[:start], re.IGNORECASE)
        document = document[:head.start()] + styles + document[head.start():] if head else styles + document
    notes = []
    if sum(filled) > 1:
        notes.append("The user had text in more than one place, above and below the signature or the quoted message: the "
                     "new one took the place of all of it.")
    if quotes and not any(filled):
        notes.append("There was no text of the user's own above or below the quoted message, so the new one was put on "
                     "top. Anything written inside the quoted message is still there.")
    if differs:
        notes.append("What `body` had of the signature or the quoted message was not the same as in the draft and was left "
                     "out: the draft's own stays. `edits` changes words in it, and `whole` replaces everything.")
    if quotes and any(re.match(_WROTE, x.translate(_PLAIN).strip()) for x in lines if by_text):
        notes.append("The quoted message was told only by its line \"On ... wrote:\". If that was the user's own text, `whole` "
                     "replaces it.")
    rest = [x for x in map(_squeezed, _text_lines(new)[0]) if x]
    for its in (text(a, b) for a, b in quotes):
        if {*zip(rest, rest[1:], rest[2:])} & {*zip(its, its[1:], its[2:])} or any(x in rest and x.endswith(":") for x in its[:1]):
            notes.append("`body` has lines that are in the quoted message too. That one stays by itself, so check that it is "
                         "not in the draft twice.")
            break
    if reply and not quotes and not by_text:
        notes.append("This draft is a reply or a forward, and no quoted message was found in it. If it had one, in a form "
                     "this server does not know, the new text took its place too: check the draft, and make it again if the "
                     "original is missing.")
    if by_text and not quotes and not _repeated([_squeezed(x) for x in _text_lines(new)[0]], text(*by_text[0])):
        notes.append("The text that was replaced had an earlier message in it, which counted as one the user cites: if it "
                     "was the original, make the draft again.")
    return document, ["signature"] * signed + ["quoted message"] * bool(quotes), " ".join(notes) or None


# Letters with a stroke or joined, which are no letter with an accent, and the
# Russian one that is mostly written without its dots.
_LETTERS = str.maketrans({"ø": "o", "ł": "l", "đ": "d", "ı": "i", "æ": "ae", "œ": "oe", "ё": "е"})


def _accent(c: str, base: str) -> bool:
    """Whether a mark may be left out of the letter it is on: accents in Latin
    and Greek, and the vowel points of Hebrew and Arabic. Elsewhere it makes
    another letter: ガ is not カ, nor й и."""
    import unicodedata
    if not unicodedata.combining(c):
        return False
    return "\u0591" <= c <= "\u05c7" or "\u064b" <= c <= "\u065f" or c == "\u0670" or unicodedata.name(base, "").startswith(("LATIN", "GREEK"))


def fold(text: str | None, accents: bool = False) -> str:
    """A name or address as a search compares it: "José  Müller" is "jose
    muller", or "josé müller" with `accents`."""
    import unicodedata
    text = unicodedata.normalize("NFKC" if accents else "NFKD", (text or "").translate(_PLAIN)).casefold()
    if not accents:
        kept, base = [], ""
        for c in text:
            if not _accent(c, base):
                kept.append(c)
            base = base if unicodedata.combining(c) else c
        text = unicodedata.normalize("NFC", "".join(kept)).translate(_LETTERS)
    return " ".join(text.split())


def finder(query: str) -> Any:
    """A test of whether a person's name, company or address, as many as there
    are, fit a query: it is in one of them, or its words are words of them in
    any order ("Dana Cohen" and "Cohen, Dana"), the last one maybe only begun."""
    import re
    q = fold(query)
    words = [w for w in re.split(r"[\s,;]+", q) if w]
    looks = [re.compile(rf"(?<![^\W_]){re.escape(w)}" + (r"(?![^\W_])" if i < len(words) else "")) for i, w in enumerate(words, 1)]

    def hit(*texts) -> bool:
        have = [fold(t) for t in texts if isinstance(t, str)]
        if any(q in t for t in have):
            return bool(q)
        have = have if "@" in q else [re.sub(r"@\S+", " ", t) for t in have]  # "co" is no word of "dana@example.com"
        return bool(looks) and all(any(w.search(t) for t in have) for w in looks)
    return hit


def how_well(query: str, person: dict) -> int:
    """How well a person or group found for `query` matches it: 0 the whole
    name or address, 1 whole words of the name (or the address up to the "@"),
    2 the start of words, a part of a hyphenated one, or a name that has other
    accents, 3 only inside a word ("טל" in "מיטל"), in the address after the
    "@", or in what the name has in brackets (a company, a department), 4
    something else. `matched` marks what Outlook's own lookup found (by an
    alias, say)."""
    best = _how_well(*(fold(x, accents=True) for x in (query, person.get("name"), person.get("email"))), person.get("matched"))
    if best > 2:
        best = min(best, max(2, _how_well(*map(fold, (query, person.get("name"), person.get("email"))), person.get("matched"))))
    return best


def _how_well(q: str, name: str, email: str, matched: str | None) -> int:
    import re
    if q and q in (name, email):
        return 0
    words = [re.escape(w) for w in re.split(r"[\s,;]+", q) if w]
    # Someone known only by an address has it for a name too.
    own = name if re.search(r"[()\[\]]", q) else re.sub(r"\([^()]*\)|\[[^\[\]]*\]", " ", name)
    own = own if "@" in q else re.sub(r"@\S+", " ", own)
    local = email if "@" in q else email.split("@")[0]
    if words and (q == local or all(re.search(rf"(?<![\w\-\u05be]){w}(?![\w\-\u05be])", own) for w in words)):
        return 1
    if words and (all(re.search(rf"(?<![^\W_]){w}", own) for w in words) or re.search(rf"(?<![^\W_]){re.escape(q)}", local) or matched):
        return 2
    return 3 if q in name or q in email else 4


# On the Mac nothing tells by what Exchange found a lone person.
BY_LOOKUP = "by Exchange's lookup: the alias, or a detail such as the office"


class Matches:
    """The people a search has found, `limit` at most, and whether there are
    `more`: the search ends with the first one too many. Those that fit the query
    poorly take no one's place, so they don't end it either, unless any match was
    asked for."""

    def __init__(self, query: str, limit: int, any_match: bool = False) -> None:
        self.query, self.limit, self.any_match = query, limit, any_match
        self._kept: list[tuple[bool, dict]] = []

    def _count(self, poor: bool) -> int:
        return sum(p is poor for p, _ in self._kept)

    @property
    def full(self) -> bool:
        return (len(self._kept) if self.any_match else self._count(False)) > self.limit

    @property
    def more(self) -> bool:
        return len(self._kept) > self.limit

    @property
    def good(self) -> int:
        return self._count(False)

    def add(self, person: dict) -> bool:
        poor = how_well(self.query, person) > 2
        if self._count(poor) > self.limit:
            return False
        self._kept.append((poor, person))
        return True

    def people(self) -> list[dict]:
        room = {False: self.limit, True: max(self.limit - self.good, 0)}
        out = []
        for poor, person in self._kept:
            room[poor] -= 1
            if room[poor] >= 0:
                out.append(person)
        return out



def links_of(m: dict) -> set[tuple[str, str]]:
    """What the messages of a thread share, from their headers (parse_headers)."""
    out = {("id", x) for x in [m.get("mid"), m.get("irt"), *m.get("refs", [])] if x}
    if m.get("index"):
        out.add(("index", m["index"]))
    return out


def thread_of(start: str, messages: dict[str, dict]) -> list[str]:
    """The keys of the messages in `start`'s thread.

    `messages` maps a key to {"mid", "irt", "refs", "index"}: its Message-ID,
    In-Reply-To, References and the first 22 bytes of its Thread-Index (any
    may be empty). All have the same topic already. Messages linked to the
    start through these, directly or through others, are in its thread; so
    are messages with none of them (unsent drafts), since Outlook groups
    those by topic. A message whose links reach no one in the thread is in
    another thread of the same subject."""
    keyed = {k: links_of(m) for k, m in messages.items()}
    if not keyed.get(start):
        return list(messages)
    seen, have = {start}, set(keyed[start])
    grew = True
    while grew:
        grew = False
        for k, ls in keyed.items():
            if k not in seen and ls and ls & have:
                seen.add(k)
                have |= ls
                grew = True
    return [k for k in messages if k in seen or not keyed[k]]


def parse_headers(text: str | None) -> dict[str, Any]:
    """Message-ID, In-Reply-To, References, Thread-Topic, the Thread-Index
    root, the date (in seconds), and whether a program sent it, from a raw header
    block (the Mac separates lines with bare CR)."""
    import base64
    import datetime as dt
    import email
    import re
    from email.utils import parsedate_to_datetime
    msg = email.message_from_string(re.sub(r"\r\n?|\n", "\n", text or "") + "\n\n")
    def one(name):
        v = msg.get(name)
        return re.sub(r"\s+", " ", str(v)).strip() if v else None
    index = None
    if one("Thread-Index"):
        try:
            index = base64.b64decode(one("Thread-Index") + "==")[:22].hex()
        except Exception:  # noqa: BLE001 - a malformed header
            index = None
    try:
        date = parsedate_to_datetime(one("Date")) if one("Date") else None
        if date is not None:  # without a zone, or with -0000, it is UTC
            date = (date if date.tzinfo else date.replace(tzinfo=dt.timezone.utc)).timestamp()
    except (TypeError, ValueError, OverflowError, OSError):  # a malformed header
        date = None
    kind, auto = (one("Content-Type") or "").lower(), (one("Auto-Submitted") or "no").lower()
    if kind.startswith("multipart/report"):  # on a message that didn't arrive, or (no concern of anyone's) one that was read
        by = "undelivered" if "delivery-status" in kind else "other"
    else:
        by = "automatic" if not auto.startswith("no") or one("X-Autoreply") or one("X-Autorespond") else None
    return {"date": date, "mid": one("Message-ID"), "irt": (one("In-Reply-To") or "").split(" ")[0] or None,
            "refs": re.findall(r"<[^<>]+>", one("References") or ""),
            "topic": one("Thread-Topic"), "index": index, "by": by,
            "bulk": bool(one("List-Unsubscribe")) or (one("Precedence") or "").lower() in ("bulk", "list", "junk")}


def parse_recipient(text: str) -> tuple[str | None, str]:
    """"Name <a@b>" -> ("Name", "a@b"); "a@b" -> (None, "a@b"); "Name" -> (None, "Name").
    Text with more than one address in it comes back whole."""
    import re
    text = text.strip()
    m = re.fullmatch(r"([^<>]*)<([^<>]+)>", text)
    if m:
        name = m.group(1).strip()
        marks = name.count('"')
        if len(name) > 1 and name[0] == name[-1] == '"' and (marks == 2 or marks % 2):  # not the one in ד"ר
            name = name[1:-1].strip()
        elif marks == 1:  # one side of a pair, at an end
            name = name.strip('"').strip()
        address = m.group(2).strip()
        if "@" not in address or is_address(address):  # without one it is Exchange's own, "/o=Org/cn=ana"
            return name or None, address
    return None, text


def is_address(text: str | None) -> bool:
    """Whether this is one e-mail address, and nothing else."""
    import re
    return re.fullmatch(r'(?:"[^"<>]+"|[^\s<>,;"@]+)@[^\s<>,;"@]+', text or "") is not None


def whole_address(text: str | None) -> bool:
    """Whether this can be a person's whole address: "dana@exam" is a part of one,
    which a search finds in other ways too."""
    return is_address(text) and "." in (text or "").rpartition("@")[2]


def reach(attendees: list[dict]) -> dict:
    """Who an invitation goes to, from attendees as the backends give them:
    how many people and rooms, each group with its member count, and the
    addresses that are not in the address book."""
    out: dict = {"people": 0, "rooms": 0, "groups": [], "outside_addresses": []}
    for a in attendees:
        kind = a.get("kind")
        if kind == "group":
            out["groups"].append({k: a[k] for k in ("name", "email", "members") if a.get(k) is not None})
        elif kind in ("room", "equipment") or a.get("type") == "room":
            out["rooms"] += 1
        else:
            out["people"] += 1
            if kind == "outside address":
                out["outside_addresses"].append(a.get("email") or a.get("name"))
    return {k: v for k, v in out.items() if v not in ([],)}


OUTSIDE_NOTE = ("Not in your address book: {who}. Outlook sends to these as plain addresses, so "
                "there is no mailbox behind them to show free/busy or track an answer. Check the "
                "spelling if they are meant to be colleagues; outlook_find_people looks them up.")


INVITED_DELETE = ("You were invited to this meeting. To take it off your calendar, say "
                  "whether the organizer is told: send_response false removes it quietly "
                  "(nothing is sent), true declines it and tells them.")
REMOVED_QUIETLY = ("Declined on your side: nothing was sent, so the organizer gets no message, "
                   "but Exchange may show you as declined in the organizer's tracking a few "
                   "minutes later. If the organizer changes the meeting, Outlook may put it back "
                   "on your calendar.")


def invited_removal(be, id: str, send_response: bool | None, gone) -> dict:
    """Take a meeting you were invited to off the calendar by declining it,
    as `send_response` says; `gone()` tells whether it left the calendar."""
    from ..errors import OutlookError
    if send_response is None:
        raise OutlookError(INVITED_DELETE)
    if send_response:
        from ..tools import _need_send
        _need_send("the answer")
    r = be.respond_to_meeting(id, "decline", "", send_response)
    out = {"deleted": gone(), "subject": r["subject"], "start": r["start"],
           "organizer_told": r["organizer_told"]}
    if not out["deleted"]:
        out["note"] = ("Declined, but Outlook kept it on the calendar"
                       + ("" if r["organizer_told"] else "; nothing was sent") + ".")
    elif not r["organizer_told"]:
        out["note"] = REMOVED_QUIETLY
    if r.get("note"):
        out["note"] = r["note"] + " " + out.get("note", "")
    return out


# Outlook for Windows says 5 for "working elsewhere", also where a meeting is in that time.
FREE_BUSY_CODES = {"0": "free", "1": "tentative", "2": "busy", "3": "out_of_office", "4": "working_elsewhere", "5": "working_elsewhere"}


def busy_blocks(codes: str, start, interval_minutes: int) -> list[dict]:
    """A string of free/busy digits, one per interval from `start`, as blocks of
    the same non-free status: [{"start", "end", "status"}], with
    `may_hide_meetings` where Outlook would not show one."""
    import datetime as dt
    step = dt.timedelta(minutes=interval_minutes)
    blocks: list[dict] = []
    for i, c in enumerate(codes):
        status = FREE_BUSY_CODES.get(c, "unknown")
        if status == "free":
            continue
        s, e = start + i * step, start + (i + 1) * step
        if blocks and i and codes[i - 1] == c:
            blocks[-1]["_end"] = e
        else:
            blocks.append({"status": status, "_start": s, "_end": e, **({"may_hide_meetings": True} if c == "5" else {})})
    return [{"start": b.pop("_start").isoformat(timespec="minutes"), "end": b.pop("_end").isoformat(timespec="minutes"), **b}
            for b in blocks]


def clock_after(day, minutes: int):
    """This computer's clock `minutes` of real time after midnight of `day`:
    an hour more or less than counted once the clocks have changed."""
    import datetime as dt
    t = day.astimezone(dt.timezone.utc) + dt.timedelta(minutes=minutes)
    return t.astimezone().replace(tzinfo=None)


def busy_spans(codes: str, day, minutes: int) -> list[tuple]:
    """Outlook's free/busy string from midnight of `day`, one digit for every
    `minutes`, as (start, end, digit) in local time, free time left out.
    Outlook counts real time: a day the clocks change has 23 or 25 hours."""
    from itertools import groupby
    import datetime as dt
    out, i = [], 0
    for digit, run in groupby(codes):
        n = len(list(run))
        if digit != "0":
            s, e = clock_after(day, i * minutes), clock_after(day, (i + n) * minutes)
            out.append((s, e if e > s else s + dt.timedelta(minutes=n * minutes), digit))
        i += n
    return out


# What a time slot is when several things are in it: the last of these wins.
STRONGEST = "0415?23"


def slot_codes(spans: list[tuple], start, end, interval_minutes: int) -> str:
    """One digit for each interval from `start` to `end`, from busy_spans."""
    import datetime as dt
    step = dt.timedelta(minutes=interval_minutes)
    out = ["0"] * -((start - end) // step)
    for s, e, digit in spans:
        if e <= start or s >= end:
            continue
        for i in range(max(0, (s - start) // step), min(len(out), -((start - e) // step))):
            out[i] = max(out[i], digit if digit in STRONGEST else "?", key=STRONGEST.index)
    return "".join(out)


def common_free(all_codes: list[str], start, interval_minutes: int, min_slots: int = 1) -> list[dict]:
    """The times every code string is "0" (free), as blocks."""
    import datetime as dt
    if not all_codes:
        return []
    n = min(len(c) for c in all_codes)
    step = dt.timedelta(minutes=interval_minutes)
    out, run = [], None
    for i in range(n + 1):
        free = i < n and all(c[i] == "0" for c in all_codes)
        if free and run is None:
            run = i
        elif not free and run is not None:
            if i - run >= min_slots:
                out.append({"start": (start + run * step).isoformat(timespec="minutes"),
                            "end": (start + i * step).isoformat(timespec="minutes")})
            run = None
    return out


def clean(d: dict) -> dict:
    """Drop empty values, to keep answers short."""
    return {k: v for k, v in d.items() if v not in (None, "", [], {})}


# Where the online meeting services put a meeting: Teams, Zoom, Google Meet,
# Webex and GoTo. Not their other pages (Zoom's local numbers, Teams' options).
_MEETING_PAGES = (
    r"(?:(?:gov\.|dod\.)?teams\.microsoft\.(?:com|us)|teams\.live\.com|teams\.cloud\.microsoft|teams\.microsoftonline\.cn)"
    r"/(?:l/meetup-join|meet)/.",
    r"(?:[\w-]+\.)*(?:zoom\.us|zoom\.com(?:\.cn)?|zoomgov\.com)/(?:(?:j|w|my)/.|wc/(?:join/)?\d)",
    r"meet\.google\.com/(?:[a-z]{3}-[a-z]{4}-[a-z]{3}|lookup/.)",
    r"[\w-]+(?:\.[\w-]+)*\.webex\.com/(?:(?:meet|join)/.|[^?#]*/j\.php\?.*\bMTID=)",
    r"(?:meet\.goto\.com/\w|app\.goto\.com/meeting/.|(?:www\.)?gotomeet\.me/\w|(?:\w+\.)?gotomeeting\.com/join/\d)",
)
# Proofpoint's wrapper that has the address in it with some letters taken out:
# it is given whole, as it leads to the meeting too.
_WRAPPED_WHOLE = r"https://urldefense(?:\.proofpoint)?\.com/v3/__"


def _unwrapped(url: str) -> str:
    """The address inside one that a mail filter or Google put around it."""
    from urllib.parse import parse_qs, unquote, urlsplit
    for _ in range(3):  # one may be around another
        try:
            parts = urlsplit(url)
        except ValueError:  # not an address after all
            break
        host, given = (parts.hostname or "").lower(), parse_qs(parts.query)
        if host.endswith((".safelinks.protection.outlook.com", ".safelinks.protection.office365.us")):
            url = given.get("url", [""])[0]
        elif host in ("www.google.com", "google.com") and parts.path == "/url":
            url = (given.get("q") or given.get("url") or [""])[0]
        elif host == "urldefense.proofpoint.com" and parts.path == "/v2/url":
            url = unquote(given.get("u", [""])[0].translate({ord("-"): "%", ord("_"): "/"}))
        else:
            break
    return url


def join_link(*texts: str | None, markup: str | None = None) -> str | None:
    """The address to join an online meeting at: the first one in these texts,
    then in this HTML. The addresses that a mail filter wraps in its own are
    taken out of it. For a text that isn't there the Mac may give something
    that is no text."""
    import html
    import re
    pages = re.compile("https?://(?:" + "|".join(_MEETING_PAGES) + ")", re.IGNORECASE)
    whole = re.compile(_WRAPPED_WHOLE + pages.pattern, re.IGNORECASE)
    for text in (*texts, html.unescape(markup) if isinstance(markup, str) else None):
        if not isinstance(text, str):
            continue
        # Only what an address is made of: in Chinese no space comes after one,
        # and in Hebrew an invisible mark may.
        for found in re.findall(r"https?://[\w!#$%&()*+,./:;=?@~-]+", text, re.IGNORECASE | re.ASCII):
            url = found.rstrip(".,;:!?)")
            if whole.match(url):
                return url
            url = _unwrapped(url).partition(";")[0]
            if pages.match(url):
                return url
    return None


# What most rows of a list would say, besides "no" and nothing at all.
ORDINARY = {"importance": "normal", "priority": "normal", "kind": "IPM.Note", "type": "mail"}


def lean(row: dict[str, Any]) -> dict[str, Any]:
    """A row of a list with only what there is to tell: a list of a hundred
    would say a hundred times that nothing is attached. An occurrence's id has
    its series' long id in it."""
    row = {k: v for k, v in clean(row).items() if v is not False and ORDINARY.get(k) != v}
    if "series_id" in row and str(row.get("id")).startswith(f"{row['series_id']}@"):
        del row["series_id"]
    return row


def as_recipient(name: str | None, address: str | None) -> str:
    """A person as an answer shows them, which is how `to` takes them too:
    "Dana Levi <dana@example.com>". Only the name where there is no address, or
    one of Exchange's own ("/o=Org/cn=dana"), which tells a reader nothing."""
    import re
    name = (name or "").strip()
    if not address or "@" not in address:
        return name or address or "?"
    # Outlook itself writes "'dana@example.com'" and "Dana Levi (dana@example.com)".
    bare = re.sub(r"\s*\(" + re.escape(address) + r"\)$", "", name, flags=re.IGNORECASE).strip()
    if not bare or bare.strip("'\"").casefold() == address.casefold():
        return address
    bare = bare.replace("<", "(").replace(">", ")")
    if "@" in bare or ";" in bare:  # or it reads as two people
        bare = '"' + bare.strip('"').replace('"', "'") + '"'
    return f"{bare} <{address}>"


FIELDS = ("to", "cc", "bcc")


def person_key(person: dict[str, Any]) -> str:
    return (person["email"] or person["name"] or "").casefold()


def fitting(text: str, people: list[dict[str, Any]], part: bool = True) -> list[int]:
    """The places among `people` of those whom `text` stands for: an address or a
    whole name, or else (`part`) some words of a name."""
    import re
    asked = parse_recipient(text)[1].casefold()
    words = set(re.findall(r"\w+", fold(asked))) if part else set()
    return ([i for i, p in enumerate(people) if asked in ((p["email"] or "").casefold(), (p["name"] or "").casefold())]
            or [i for i, p in enumerate(people) if words and words <= set(re.findall(r"\w+", fold(p["name"])))])


def on_draft(text: str, people: list[dict[str, Any]]) -> list[int]:
    """The places on a draft of the one person `text` stands for. One who is both
    in To and in Cc has two."""
    from ..errors import OutlookError
    hits = fitting(text, people)
    if not hits:
        there = ", ".join(dict.fromkeys(as_recipient(p["name"], p["email"]) for p in people)) or "no one"
        raise OutlookError(f"{text!r} is not on this draft; nothing was changed. On it: {there}.")
    several = {person_key(people[i]): people[i] for i in hits}.values()
    if len(several) > 1:  # with Exchange's own address too, where that is all that tells them apart
        shown = [as_recipient(p["name"], p["email"]) for p in several]
        shown = [f"{x} ({p['email']})" if p["email"] and p["email"] not in x else x for x, p in zip(shown, several)]
        raise OutlookError(f"{text!r} fits more than one on this draft: {', '.join(shown)}. "
                           "Give the address; nothing was changed.")
    return hits


def moves(p, gone: list[dict[str, Any]]) -> tuple[dict[int, str], dict[str, list[str]]]:
    """Whom a change to a draft both takes off (`gone`) and adds: they are moved as
    they are, since their name, looked up again, may not be found or be another
    person's. The field each goes to, by their place in `gone`; and for every
    field, who else is to be added. A part of a name may be someone else's, unless
    it is what they were taken off by."""
    to: dict[int, str] = {}
    by = {text.casefold() for text in p.remove_recipients}
    others: dict[str, list[str]] = {}
    for field in FIELDS:
        others[field] = []
        for text in getattr(p, f"add_{field}"):
            hits = fitting(text, gone, part=text.casefold() in by)
            if len({person_key(gone[i]) for i in hits}) != 1:
                others[field].append(text)
            elif person_key(gone[hits[0]]) in {person_key(gone[i]) for i in to}:  # moved by now, and told as there already
                others[field].append(as_recipient(gone[hits[0]]["name"], gone[hits[0]]["email"]))
            else:
                to[hits[0]] = field
    return to, others


def already_on(person: dict[str, Any], field: str) -> str:
    return (f"{as_recipient(person['name'], person['email'])} is in {field.capitalize()} already and was not added again. "
            "To move someone, give them in `remove_recipients` too.")


NOT_FOUND_AGAIN = ("Where there is no new id, the message is deleted but was not told apart in Deleted Items (it may not show there yet, "
                   "or be one of two copies): list that folder to find it.")


def told_once(out: dict[str, Any], *keys: str, rows: str = "results") -> dict[str, Any]:
    """What every result of a change to many, or every row of a list, says alike
    is said once, above them."""
    for key in keys:
        values = {r.get(key) for r in out[rows]}
        if len(values) == 1 and None not in values:
            out[key] = values.pop()
            for r in out[rows]:
                r.pop(key, None)
    return out


def each(ids: list[str], work) -> dict:
    """Run work(id) for every id; collect results and errors per id."""
    from ..errors import NOT_TRIED, item_error, no_answer
    done, failed = [], []
    for n, i in enumerate(ids, 1):
        try:
            r = work(i)
            done.append({"id": i, **(r or {})})
        except Exception as exc:  # noqa: BLE001 - one item's error, Outlook's own too; go on
            failed.append({"id": i, "error": item_error(exc)})
            if no_answer(exc):  # each of the rest would wait as long
                failed += [{"id": x, "error": NOT_TRIED} for x in ids[n:]]
                break
    out: dict = {"done": len(done), "results": done}
    if failed:
        out["failed"] = failed
    return out


def merge_categories(current: list[str], add, remove, replace) -> list[str]:
    if replace is not None:
        return list(dict.fromkeys(replace))
    gone = {r.casefold() for r in remove}
    out = [c for c in current if c.casefold() not in gone]
    have = {c.casefold() for c in out}
    for a in add:
        if a.casefold() not in have:
            out.append(a)
            have.add(a.casefold())
    return out


def _who(p) -> str:
    if not p:
        return ""
    name, email = p.get("name"), p.get("email")
    return f"{name} <{email}>" if name and email and name != email else (email or name or "")


def message_header(m: dict) -> list[tuple[str, str]]:
    """From, Sent, To, Cc, Subject and attachments of a get_message answer, as
    Outlook prints them above a message."""
    rows = [("From", _who(m.get("from"))), ("Sent", (m.get("sent") or m.get("received") or "").replace("T", " ")),
            ("To", "; ".join(_who(x) for x in m.get("to") or [])),
            ("Cc", "; ".join(_who(x) for x in m.get("cc") or [])), ("Subject", m.get("subject") or ""),
            ("Attachments", "; ".join(a["name"] for a in m.get("attachments") or [] if not a.get("inline")))]
    return [(k, v) for k, v in rows if v]


def printable_html(m: dict, body_html: str) -> str:
    """A whole HTML page: the header block, a line, then the message's body."""
    import html as h
    import re
    head = "".join(f"<div><b>{k}:</b> {h.escape(v)}</div>" for k, v in message_header(m))
    inner = re.search(r"<body[^>]*>(.*)</body>", body_html or "", re.S | re.I)
    style = "".join(re.findall(r"<style[^>]*>.*?</style>", body_html or "", re.S | re.I))
    return ("<!DOCTYPE html><html><head><meta charset='utf-8'>" + style + "</head>"
            "<body style='font-family:Calibri,Arial,sans-serif;font-size:11pt'>"
            f"<div style='margin-bottom:8pt'>{head}</div><hr>"
            + (inner.group(1) if inner else (body_html or "")) + "</body></html>")


def printable_text(m: dict, body_text: str) -> str:
    return "\n".join(f"{k}: {v}" for k, v in message_header(m)) + "\n\n" + (body_text or "")
