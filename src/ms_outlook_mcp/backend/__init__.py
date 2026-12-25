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
    def list_folders(self, store: str | None, with_counts: bool, depth: int, refresh: bool = False) -> dict[str, Any]: ...
    def list_messages(self, folder: str, limit: int, offset: int, unread_only: bool) -> dict[str, Any]: ...
    def get_message(self, id: str, body: str, max_chars: int) -> dict[str, Any]: ...
    def search_messages(self, criteria: Any, folder: str, scope: str, limit: int) -> dict[str, Any]: ...
    def save_attachment(self, id: str, index: int, directory: str, overwrite: bool,
                        event: bool = False) -> dict[str, Any]: ...
    def save_message(self, id: str, directory: str, fmt: str, overwrite: bool) -> dict[str, Any]: ...
    def message_file_text(self, path: str) -> str: ...
    def create_draft(self, p: Any) -> dict[str, Any]: ...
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
    def list_rooms(self) -> dict[str, Any]: ...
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
    name = re.sub(r"%(?=2F|5C|25)", "%25", name.strip(), flags=re.IGNORECASE)
    return name.replace("/", "%2F").replace("\\", "%5C")


def name_from_path(part: str) -> str:
    """The name that a part of a path stands for."""
    import re
    return re.sub(r"%(2F|5C|25)", lambda m: {"2F": "/", "5C": "\\", "25": "%"}[m[1].upper()], part, flags=re.IGNORECASE)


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


def edit_html_text(document: str, edits) -> tuple[str, list[int]]:
    """Make text changes in an HTML document's body, all or none.

    Each edit has `find`, `replace` and `every`. `find` matches text between
    tags only (never inside a tag, the <head> or a <style>), with any run of
    spacing in it matching any spacing in the document, which Outlook wraps
    and fills with &nbsp;. The quoted earlier message is someone else's words:
    only an edit with `quoted` reaches it. Returns the new document and how
    many places each edit changed; raises OutlookError, changing nothing, when
    an edit finds nothing or, without `every`, more than one place."""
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

        hits = [h for h in pattern.finditer(document, start) if in_text(h.start(), h.end())]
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
                               "piece, or give the whole new body as `body`.")
        if len(hits) > 1 and not e.every:
            raise OutlookError(f"{e.find!r} appears {len(hits)} times in the draft; nothing was "
                               "changed. Give a longer piece, or set `every`.")
        new = html.escape(e.replace, quote=False)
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
            quote = re.match(r"^On (?=.*\d).{4,200} wrote:$", st) or _quote_headers(lines[i:i + 80])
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


# The element a quoted message starts with: the headers under Outlook's line
# (Windows and Mac) and on the web, and what Gmail and Apple Mail hold it in.
_QUOTE_ELEMENT = (r"(?P<headers><div\b[^<>]*(?:\bstyle=(?:\"[^\"<>]*|'[^'<>]*)border-top:\s*solid #(?:E1E1E1|B5C4DF) 1\.0pt"
                  r"|\bid=[\"']?(?:divRplyFwdMsg|mail-editor-reference-message-container)\b))"
                  r"|(?P<holder><(?:div\b[^<>]*\bclass=[\"']?[^\"'<>]*\bgmail_quote|blockquote\b[^<>]*\btype=[\"']?cite\b))")
_BLOCKS = {"p", "div", "br", "tr", "li", "hr", "table", "blockquote", "pre", "h1", "h2", "h3", "h4", "h5", "h6"}


def _text_lines(document: str) -> tuple[list[str], list[int]]:
    """The lines of text in an HTML document, and where each starts."""
    import html
    import re
    lines, starts, fresh = [], [], True
    for t in re.finditer(r"<!--.*?(?:-->|\Z)|<(style|script|title)\b.*?(?:</\1\s*>|\Z)|<(/?)(\w+)[^<>]*>|<[!?][^<>]*>|[^<]+|<",
                         document, re.IGNORECASE | re.DOTALL):
        if t.group().startswith("<") and len(t.group()) > 1:
            fresh = fresh or (t.group(3) or "").lower() in _BLOCKS
            continue
        text = " ".join(html.unescape(t.group()).split())
        if not text:
            continue
        if fresh:
            lines.append("")
            starts.append(t.start())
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


def quotes_in_html(document: str) -> list[tuple[int, int]]:
    """Where quoted earlier messages are in an HTML body. One that an element
    holds ends with it, and what is written below is the user's own; any other
    goes on to the end. It starts at the element, or at the line of text above it."""
    import re
    from bisect import bisect_left
    lines, starts = _text_lines(document)
    end = len(document)

    def headed(m) -> bool:
        """With the headers deleted, what follows may be the user's own."""
        a, b = bisect_left(starts, m.start()), bisect_left(starts, _element_end(document, m.start()))
        return a < b and (_sender_line(lines[a].translate(_PLAIN)) or sum(":" in x.translate(_PLAIN) for x in lines[a:b]) > 1)

    marks = [m for m in re.finditer(_QUOTE_ELEMENT, document, re.IGNORECASE) if m["holder"] or headed(m)]
    found, at = [], 0
    while True:
        m = next((m for m in marks if m.start() >= at), None)
        k = bisect_left(starts, at)
        i = _quote_line(lines[k:])
        first = starts[k + i] if i is not None else end
        start = min(first, m.start() if m else end)
        if start == end:
            return found
        # An element holds it when at most the "On ... wrote:" is above it.
        held = m and m["holder"] and bisect_left(starts, m.start()) - bisect_left(starts, start) <= 1
        at = _element_end(document, m.start()) if held else end
        found.append((start, at))


def how_well(query: str, person: dict) -> int:
    """How well a person or group found for `query` matches it: 0 the whole
    name or address, 1 whole words of the name (or the address up to the "@"),
    2 the start of words or a part of a hyphenated one, 3 only inside a word
    ("טל" in "מיטל"), in the address after the "@", or in what the name has in
    brackets (a company, a department), 4 something else. `matched` marks
    what Outlook's own lookup found (by an alias, say)."""
    import re
    q, name, email = (" ".join((x or "").translate(_PLAIN).casefold().split()) for x in (query, person.get("name"), person.get("email")))
    if q and q in (name, email):
        return 0
    words = [re.escape(w) for w in re.split(r"[\s,;]+", q) if w]
    # Someone known only by an address has it for a name too.
    own = name if re.search(r"[()\[\]]", q) else re.sub(r"\([^()]*\)|\[[^\[\]]*\]", " ", name)
    own = own if "@" in q else re.sub(r"@\S+", " ", own)
    local = email if "@" in q else email.split("@")[0]
    if words and (q == local or all(re.search(rf"(?<![\w\-\u05be]){w}(?![\w\-\u05be])", own) for w in words)):
        return 1
    if words and (all(re.search(rf"(?<![^\W_]){w}", own) for w in words) or re.search(rf"(?<![^\W_]){re.escape(q)}", local)
                  or person.get("matched")):
        return 2
    return 3 if q in name or q in email else 4


# On the Mac nothing tells by what Exchange found a lone person.
BY_LOOKUP = "by Exchange's lookup: the alias, or a detail such as the office"


class Matches:
    """The people a search has found, `limit` at most. Those that fit the query
    poorly take no one's place, so they don't end the search either, unless any
    match was asked for."""

    def __init__(self, query: str, limit: int, any_match: bool = False) -> None:
        self.query, self.limit, self.any_match = query, limit, any_match
        self._kept: list[tuple[bool, dict]] = []

    def _count(self, poor: bool) -> int:
        return sum(p is poor for p, _ in self._kept)

    @property
    def full(self) -> bool:
        return (len(self._kept) if self.any_match else self._count(False)) >= self.limit

    @property
    def good(self) -> int:
        return self._count(False)

    def add(self, person: dict) -> bool:
        poor = how_well(self.query, person) > 2
        if self._count(poor) >= self.limit:
            return False
        self._kept.append((poor, person))
        return True

    def people(self) -> list[dict]:
        room = max(self.limit - self._count(False), 0)
        out = []
        for poor, person in self._kept:
            room -= poor
            if not poor or room >= 0:
                out.append(person)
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
    def links(m):
        out = {("id", x) for x in [m.get("mid"), m.get("irt"), *m.get("refs", [])] if x}
        if m.get("index"):
            out.add(("index", m["index"]))
        return out
    keyed = {k: links(m) for k, m in messages.items()}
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
    root and the date (in seconds) from a raw header block (the Mac separates
    lines with bare CR)."""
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
    return {"date": date, "mid": one("Message-ID"), "irt": (one("In-Reply-To") or "").split(" ")[0] or None,
            "refs": re.findall(r"<[^<>]+>", one("References") or ""),
            "topic": one("Thread-Topic"), "index": index}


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


FREE_BUSY_CODES = {"0": "free", "1": "tentative", "2": "busy", "3": "out_of_office", "4": "working_elsewhere"}


def busy_blocks(codes: str, start, interval_minutes: int) -> list[dict]:
    """A string of free/busy digits, one per interval from `start`, as blocks of
    the same non-free status: [{"start", "end", "status"}]."""
    import datetime as dt
    step = dt.timedelta(minutes=interval_minutes)
    blocks: list[dict] = []
    for i, c in enumerate(codes):
        status = FREE_BUSY_CODES.get(c, "unknown")
        if status == "free":
            continue
        s, e = start + i * step, start + (i + 1) * step
        if blocks and blocks[-1]["status"] == status and blocks[-1]["_end"] == s:
            blocks[-1]["_end"] = e
        else:
            blocks.append({"status": status, "_start": s, "_end": e})
    return [{"start": b["_start"].isoformat(timespec="minutes"), "end": b["_end"].isoformat(timespec="minutes"),
             "status": b["status"]} for b in blocks]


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
# Outlook for Windows says 5 for "working elsewhere", also when a meeting is
# in that time, so 5 is unknown ("?") and not free.
STRONGEST = "041?23"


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
