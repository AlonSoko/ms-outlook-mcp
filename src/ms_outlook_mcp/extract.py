"""The text of a file, for outlook_read_attachment.

Reads what mail usually carries: PDF (pypdf), Word, Excel and PowerPoint
(.docx, .xlsx, .pptx: their XML, no Office needed), mail (.eml), HTML, RTF
and plain text in its common encodings. Pictures are returned as pictures.
Everything else is refused with a reason, never guessed at.
"""

from __future__ import annotations

import codecs
import io
import os
import re
import zipfile
import zlib
from collections import Counter
from collections.abc import Iterable, Iterator
from html.parser import HTMLParser
from typing import Any
from xml.etree import ElementTree as ET

from .errors import OutlookError

TEXT = {".txt", ".csv", ".tsv", ".md", ".log", ".json", ".xml", ".yaml", ".yml", ".ini",
        ".cfg", ".conf", ".ics", ".vcf", ".py", ".js", ".ts", ".sql", ".ps1", ".sh", ".bat",
        ".cmd", ".c", ".h", ".cpp", ".cs", ".java", ".go", ".rs", ".toml", ".srt", ".diff",
        ".patch"}
PICTURES = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
PICTURE_LIMIT = 3_750_000      # bytes: about 5 MB once base64-encoded, what models accept
PART_LIMIT = 50_000_000        # bytes: the most one XML part of an Office file may unpack to
FILE_LIMIT = 4 * PART_LIMIT    # bytes: the most all the parts read may unpack to, each time they are
TEXT_LIMIT = 20_000_000        # characters: the most text of an Office file, a hundred of the longest answers
HELD_LIMIT = 2_000_000         # elements and attributes: the most of a part to be in memory at a time
LIST_LIMIT = 2_000_000         # cells: the most of an Excel list, rows times columns

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"
FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


class Picture:
    """A picture to show the model, with what is known about it."""

    def __init__(self, data: bytes, format: str, info: dict[str, Any]):
        self.data, self.format, self.info = data, format, info


def read(path: str) -> dict[str, Any] | Picture:
    """{"kind", "text", ...} for a file, or a Picture."""
    ext = os.path.splitext(path)[1].lower()
    size = os.path.getsize(path)
    if ext in PICTURES:
        if size > PICTURE_LIMIT:
            raise OutlookError(f"The picture is {size // 1_000_000} MB, too large to show "
                               f"(the limit is {PICTURE_LIMIT // 1_000_000} MB). Save it with "
                               "outlook_save_attachment instead.")
        with open(path, "rb") as f:
            data = f.read()
        return Picture(data, _picture_type(data), {"kind": "picture"})
    if ext == ".pdf":
        return _pdf(path)
    if ext in (".docx", ".docm", ".dotx"):
        return _docx(path)
    if ext in (".xlsx", ".xlsm", ".xltx"):
        return _xlsx(path)
    if ext in (".pptx", ".pptm", ".potx"):
        return _pptx(path)
    if ext == ".eml":
        return {"kind": "mail", "text": _eml(path)}
    if ext in (".html", ".htm"):
        return {"kind": "html", "text": html_text(decode(_bytes(path), html=True))}
    if ext == ".rtf":
        return {"kind": "rtf", "text": rtf_text(decode(_bytes(path)))}
    if ext in TEXT:
        return {"kind": "text", "text": decode(_bytes(path))}
    if ext in (".doc", ".xls", ".ppt"):
        raise OutlookError(f"{ext} is the old Office format, which this tool cannot read. "
                           "Save it with outlook_save_attachment and open it in Office.")
    raise OutlookError(f"This tool cannot read {ext or 'files without an extension'}. It reads "
                       "PDF, Word, Excel, PowerPoint, mail (.eml, .msg), HTML, RTF, text and "
                       "pictures. Save it with outlook_save_attachment instead.")


def _picture_type(data: bytes) -> str:
    """The type of a picture by its first bytes: a JPEG is often named .png, and
    a model refuses a picture that is not what it is said to be."""
    for start, kind in ((b"\x89PNG", "png"), (b"\xff\xd8\xff", "jpeg"), (b"GIF8", "gif"), (b"RIFF", "webp")):
        if data.startswith(start) and (kind != "webp" or data[8:12] == b"WEBP"):
            return kind
    raise OutlookError("The file is not a PNG, JPEG, GIF or WebP picture, whatever its name says. "
                       "Save it with outlook_save_attachment instead.")


def _bytes(path: str) -> bytes:
    if os.path.getsize(path) > PART_LIMIT:
        raise OutlookError("The file is larger than 50 MB; save it with outlook_save_attachment instead.")
    with open(path, "rb") as f:
        return f.read()


def _own_page() -> int:
    """This computer's Windows code page, 0 on other systems."""
    if os.name != "nt":
        return 0
    import ctypes
    return ctypes.windll.kernel32.GetACP()


def _code_page(data: bytes) -> str:
    """The Windows code page of a text file that is not Unicode: this
    computer's own, where that says something, or Hebrew if the text looks it."""
    own = _own_page()
    if own in (1250, 1254, 1257, 1258):  # Latin letters too, so nothing in the text tells
        return f"cp{own}"
    if own not in (0, 1252, 1255, 65001):
        try:
            data.decode(f"cp{own}")
        except (UnicodeDecodeError, LookupError):  # from another computer
            return "cp1252"
        # A Western accent is one byte from C0 up, next to a-z. In this page's
        # own text those bytes come together, or (the first of two in Chinese,
        # Japanese and Korean) lie below C0, where Western text has only signs:
        # "5 \u20ac", "21 \u00b0C", "20 m\u00b2".
        accents = others = 0
        for m in re.finditer(rb"[\x80-\xff]+", data):
            run, before, after = m[0], data[max(m.start() - 1, 0):m.start()], data[m.end():m.end() + 1]
            if len(run) == 2 and min(run) >= 0xC0 and before.isalpha() and after.isalpha():  # "ação", "créée"
                accents += 1
            elif len(run) > 1:
                others += len(run) // 2
            elif run.decode(f"cp{own}", "replace") == run.decode("cp1252", "replace"):
                continue
            elif run >= b"\xc0":
                accents += before.isalpha() or after.isalpha()
            elif (re.search(rb"\d ?$", data[max(m.start() - 2, 0):m.start()]) and re.match(rb"[\x80\xa3](?![A-Za-z])|\xb0(?:[CF]\b|[^\w]|$)", data[m.start():m.end() + 2])
                  or run in b"\x80\xa3" and after.isdigit() or run in b"\xb2\xb3" and before.isalpha() and not after.isalnum()):
                accents += 1
            elif not b"\x91" <= run <= b"\x97" and after.isalpha():  # quotes and dashes are in both
                others += 1
        return "cp1252" if accents > others else f"cp{own}"
    # Hebrew words are whole runs of E0-FA; in Western text those bytes are
    # accented letters, one here and there among plain ones.
    words = re.findall(rb"[A-Za-z\xc0-\xff]{2,}", data)
    hebrew = sum(1 for w in words if re.fullmatch(rb"[\xe0-\xfa]+", w))
    other = sum(1 for w in words if re.search(rb"[\xc0-\xff]", w)) - hebrew
    return "cp1255" if hebrew > other else "cp1252"


# A name in an HTML file stands for the wider page that holds it.
AS_BROWSERS_READ = {
    **dict.fromkeys(("iso-8859-1", "latin1", "latin-1", "us-ascii"), "cp1252"), **dict.fromkeys(("gb2312", "gbk"), "gb18030"),
    **dict.fromkeys(("shift-jis", "sjis", "windows-31j"), "cp932"), **dict.fromkeys(("euc-kr", "ks-c-5601-1987"), "cp949"),
    "big5": "cp950", "iso-8859-8": "cp1255", "windows-874": "cp874", "iso-8859-9": "cp1254", **dict.fromkeys(("tis-620", "iso-8859-11"), "cp874")}


def _page(name: str) -> str:
    """The code page that a charset's name stands for."""
    name = re.sub(r"^x-|(?<=^iso-8859-8)-[ie]$", "", name.lower().replace("_", "-"))
    return AS_BROWSERS_READ.get(name, name)


def decode(data: bytes, html: bool = False) -> str:
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", "replace")
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16", "replace")
    zeros = data.count(0)
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        text = None
    if zeros * (40 if text is None else 4) > len(data):
        wide = _unmarked_utf16(data)
        if wide is not None:
            return wide
    if text is not None:
        return text
    # What an HTML file says it is, unless that is Unicode, which it is not.
    said = re.search(rb"charset\s*=\s*[\"']?\s*(?:x-)?((?:windows|cp|ms\d|iso|koi8|euc|gb|big5|ks_c|shift|sjis|latin|us-ascii|mac|tis)[\w-]*)",
                     data[:4096], re.I) if html else None
    page = _page(said.group(1).decode("ascii", "replace")) if said else ""
    return data.decode(page if page and _knows(page) else _code_page(data), "replace")


def _knows(page: str) -> bool:
    """Whether this is the name of a charset that Python can read."""
    try:
        b"x".decode(page, "replace")
        return codecs.lookup(page).name not in ("punycode", "unicode-escape", "raw-unicode-escape")
    except (LookupError, ValueError):  # no such name, or not a text's ("hex")
        return False


def _unmarked_utf16(data: bytes) -> str | None:
    """The text of UTF-16 without its mark, whose spaces and line ends have a
    zero byte, on one side; None if that gives what no text has, as another
    charset with stray zeros in it does: unassigned signs, or mostly signs that
    are two Latin letters read as one (kana, U+30xx, look so too)."""
    import unicodedata
    try:
        whole = data[:len(data) // 2 * 2]  # the last sign may be cut in half
        text = whole.decode("utf-16-le" if data[1::2].count(0) * 2 >= data.count(0) else "utf-16-be")
    except UnicodeDecodeError:
        return None
    odd = {c for c in set(text.rstrip("\0")) - set("\t\n\v\f\r") if unicodedata.category(c) in ("Cc", "Cn", "Co")}
    pairs = sum(0x20 <= ord(c) >> 8 < 0x7F and ord(c) >> 8 != 0x30 and 0x20 <= ord(c) & 0xFF < 0x7F for c in text)
    return None if odd or pairs * 2 > len(text) else text


# -- PDF ----------------------------------------------------------------------
def _pdf(path: str) -> dict[str, Any]:
    import logging
    logging.getLogger("pypdf").setLevel(logging.ERROR)  # its repair notes are not for the user
    from pypdf import PdfReader
    from pypdf.errors import PdfReadError
    try:
        reader = PdfReader(path)
        if reader.is_encrypted and not reader.decrypt(""):
            raise OutlookError("The PDF is protected by a password; this tool cannot open it.")
        pages = ["\n".join(line.strip() for line in (p.extract_text() or "").splitlines()).strip()
                 for p in reader.pages]
    except PdfReadError as exc:
        raise OutlookError(f"The PDF could not be read: {exc}") from None
    text = "\n\n".join(f"--- page {i} ---\n{t}" for i, t in enumerate(pages, 1))
    out: dict[str, Any] = {"kind": "pdf", "pages": len(pages), "text": text}
    if pages and not any(pages):
        out["note"] = ("The PDF has no text layer (probably scanned pages), so there is no "
                       "text to read.")
    return out


# -- Office files -------------------------------------------------------------
class _Office(zipfile.ZipFile):
    """An Office file, read within limits: 50 KB can unpack to gigabytes, and a
    few cells can stand for as much."""
    left = FILE_LIMIT
    cut = False  # whether something was left out
    more_sheets = False  # whether a workbook has more sheets than are read

    def __exit__(self, kind, exc, trace) -> None:
        super().__exit__(kind, exc, trace)
        if isinstance(exc, (ET.ParseError, zlib.error, zipfile.BadZipFile, EOFError, ValueError, LookupError, RuntimeError)) \
                and not isinstance(exc, (KeyError, IndexError, RecursionError)):  # these would be mistakes here
            raise OutlookError("The file is damaged, or not written as Office writes it, so its text can't be read. "
                               "Save it with outlook_save_attachment and open it in Office.") from None


def _open_zip(path: str) -> _Office:
    try:
        return _Office(path)
    except zipfile.BadZipFile:
        raise OutlookError("The file is not a valid Office file (it may be protected by a "
                           "password, which encrypts it).") from None


def _odd(name: str) -> OutlookError:
    return OutlookError(f"{name} in the file is built as no Office program does; not read.")


def _part(z: _Office, name: str) -> bytes | None:
    """One XML part unpacked; None if there is none, or no room for it."""
    try:
        info = z.getinfo(name)
    except KeyError:
        return None
    if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):  # the others unpack without a limit
        raise _odd(name)
    with z.open(info) as f:
        data = f.read(PART_LIMIT + 1)  # not info.file_size, which may be false
    if len(data) > PART_LIMIT:
        raise OutlookError(f"{name} in the file unpacks to more than 50 MB; not read.")
    z.left -= max(len(data), 10_000)  # opening a part takes its time too
    if z.left < 0:
        z.cut = True
        return None
    # What takes far more memory than bytes, and is in no Office program's file: a
    # document type (its entities stand for longer text) and a tag of megabytes.
    if any(d in data for d in (b"<!DOCTYPE", "<!DOCTYPE".encode("utf-16-le")[:-1])) or re.search(rb"<[^<]{10000000}", data):
        raise _odd(name)
    if b"http://purl.oclc.org/ooxml/" in data[:10_000]:  # saved as "Strict Open XML": the same under other names
        data = re.sub(rb"http://purl\.oclc\.org/ooxml/(\w+)/(main|relationships)\b",
                      rb"http://schemas.openxmlformats.org/\1/2006/\2", data)
    return data


def _each(z: _Office, name: str, *tags: str) -> Iterator[ET.Element]:
    """The elements of these kinds in a part, one by one, those inside another
    of them left in it. The rest is dropped as it is read: whole, a part of
    50 MB would take gigabytes of memory."""
    data = _part(z, name)
    wanted = {*tags, FALLBACK}
    path: list[ET.Element] = []  # the elements that are open
    names: set[str] = set()      # the parser keeps each name it meets
    inside = held = 0
    for event, el in ET.iterparse(io.BytesIO(data), ("start", "end")) if data else ():
        if event == "start":
            path.append(el)
            keys = el.keys()
            names.add(el.tag)
            names.update(keys)
            held += 1 + len(keys)
            if held > HELD_LIMIT or len(names) > 10_000 or len(path) > 400:
                raise _odd(name)
            if inside or el.tag in wanted:
                inside += 1
            continue
        path.pop()
        if inside:
            inside -= 1
            if inside:
                continue
            if el.tag != FALLBACK:  # what it holds came before it, for newer programs
                yield el
        if path:
            path[-1].clear()
        held = 0


def _rels(z: _Office, part: str) -> dict[str, tuple[str, str]]:
    """Relationship id -> target path inside the zip and type, for one part
    ("" for the file itself)."""
    folder, _, name = part.rpartition("/")
    out = {}
    for r in _each(z, f"{folder}/_rels/{name}.rels".lstrip("/"), PR + "Relationship"):
        target = r.get("Target", "")
        if r.get("TargetMode") == "External":
            continue
        path = target.lstrip("/") if target.startswith("/") else os.path.normpath(
            f"{folder}/{target}".lstrip("/")).replace("\\", "/")
        out[r.get("Id")] = path, r.get("Type", "")
    return out


def _of_type(rels: dict[str, tuple[str, str]], kind: str, usual: str) -> str:
    """The part related as `kind`. Other programs than Office name it as they
    like; `usual` is Office's name."""
    return next((path for path, of in rels.values() if of.endswith("/" + kind)), usual)


def _main(z: _Office, usual: str, what: str) -> str:
    """The part with the document itself: Word for the web has "document2.xml"."""
    names = z.namelist()
    main = usual if usual in names else _of_type(_rels(z, ""), "officeDocument", usual)
    if main not in names or main.split("/")[0] != usual.split("/")[0]:
        raise OutlookError(f"The file has no {what} inside.")
    return main


def _answer(z: _Office, kind: str, lines: Iterable[str], **more: Any) -> dict[str, Any]:
    """The answer with these lines, as far as they fit."""
    kept, left = [], TEXT_LIMIT
    for line in lines:
        if z.left < 0:  # no more parts are read
            break
        if len(line) > left:
            kept.append(line[:max(left, 0)])
            z.cut = True
            break
        kept.append(line)
        left -= len(line) + 1
    out = {"kind": kind, **more, "text": "\n".join(kept)}
    if z.cut or z.more_sheets:
        out["note"] = ("The file holds more than this tool reads, so its text here is not complete. "
                       "Save it with outlook_save_attachment to see the rest.")
    return out


def _blocks(el: ET.Element) -> Iterator[ET.Element]:
    """The paragraphs and tables (or the rows, or the cells) in an element of a
    Word file. Forms and Google Docs wrap any of them, in w:sdt or w:customXml."""
    for child in el:
        if child.tag in (W + "p", W + "tbl", W + "tr", W + "tc"):
            yield child
        elif child.tag != FALLBACK:
            yield from _blocks(child)


def _word_lines(blocks: Iterable[ET.Element]) -> Iterator[str]:
    for el in blocks:
        if el.tag == W + "p":
            yield from _word_paragraph(el)
        elif el.tag == W + "tr":
            yield from _word_row(el)
        else:
            yield from _word_lines(_blocks(el))
            yield ""


def _word_row(row: ET.Element) -> Iterator[str]:
    """A table's row, then the rows of the tables in its cells."""
    if row.find(f"{W}trPr/{W}del") is not None:
        return
    cells, tables = [], []
    for tc in _blocks(row):
        blocks = list(_blocks(tc))
        cells.append(" ".join(t for p in blocks if p.tag == W + "p" for t in _word_paragraph(p) if t))
        tables += [t for t in blocks if t.tag == W + "tbl"]
    if any(cells) or not tables:
        yield " | ".join(cells)
    for t in tables:  # no empty line after one: this table goes on
        yield from _word_lines(_blocks(t))


SIGNS = {W + "tab": "\t", W + "ptab": "\t", W + "br": "\n", W + "cr": "\n", W + "noBreakHyphen": "-"}
# Not a paragraph's text: its formatting (tab stops are w:tab too), what was
# deleted or moved away, how a word is read (over it), and what Fallback repeats.
NOT_TEXT = {W + "pPr", W + "rPr", W + "del", W + "moveFrom", W + "rt", FALLBACK}


def _word_paragraph(p: ET.Element) -> list[str]:
    """A paragraph's text, then the lines of its text boxes."""
    parts, boxes = [], []

    def walk(el: ET.Element) -> None:
        for child in el:
            if child.tag == W + "t":
                parts.append(child.text or "")
            elif child.tag in SIGNS:
                parts.append(SIGNS[child.tag])
            elif child.tag == W + "txbxContent":
                boxes.extend(_word_lines(_blocks(child)))
            elif child.tag in (W + "ddList", W + "checkBox"):
                parts.append(_form_field(child))
            elif child.tag not in NOT_TEXT:
                walk(child)
    walk(p)
    return ["".join(parts), *boxes]


def _form_field(field: ET.Element) -> str:
    """What an old form's list or check box shows, which is nowhere as text."""
    def value(*names: str) -> str | None:
        found = next((x for x in (field.find(W + n) for n in names) if x is not None), None)
        return None if found is None else found.get(W + "val", "1")
    if field.tag == W + "checkBox":
        return "\u2610" if value("checked", "default") in (None, "0", "false", "off") else "\u2612"
    entries = [e.get(W + "val", "") for e in field.findall(W + "listEntry")]
    chosen = value("result", "default") or "0"
    return entries[int(chosen)] if re.fullmatch(r"[0-9]{1,4}", chosen) and int(chosen) < len(entries) else ""


def _docx(path: str) -> dict[str, Any]:
    def lines() -> Iterator[str]:
        table = False
        for el in _each(z, main, W + "p", W + "tr", W + "tblPr"):
            if table and el.tag != W + "tr":
                yield ""
            table = el.tag == W + "tr"
            if el.tag != W + "tblPr":
                yield from _word_lines([el])
        for part, title in (("footnotes", "Footnotes"), ("endnotes", "Endnotes")):
            found = [" ".join(filter(None, _word_lines(_blocks(n)))) for n in _each(
                         z, _of_type(rels, part, f"word/{part}.xml"), W + part[:-1])
                     # the lines above the notes are notes too; Google Docs counts its own from 0
                     if int(n.get(W + "id", "0")) >= 0 and n.get(W + "type", "normal") == "normal"]
            if any(found):
                yield from ("", f"--- {title} ---", *filter(None, found))
    with _open_zip(path) as z:
        main = _main(z, "word/document.xml", "Word document")
        rels = _rels(z, main)
        out = _answer(z, "word", lines())
    out["text"] = re.sub(r"\n{3,}", "\n\n", out["text"]).strip()
    return out


def _sheets(z: _Office) -> list[tuple[str, Iterator[list[str]]]]:
    """Each sheet's name and its rows of cells (columns kept in place), which
    are read as they are asked for."""
    main = _main(z, "xl/workbook.xml", "Excel workbook")
    rels = _rels(z, main)
    shared = [_string(si) for si in _each(z, _of_type(rels, "sharedStrings", "xl/sharedStrings.xml"), S + "si")]
    formats = _number_formats(z, _of_type(rels, "styles", "xl/styles.xml"))
    from1904, sheets = False, []
    for el in _each(z, main, S + "workbookPr", S + "sheet"):
        if el.tag == S + "workbookPr":
            from1904 = el.get("date1904") in ("1", "true")
        elif len(sheets) == 1000:
            z.more_sheets = True
            break
        else:
            sheets.append(((el.get("name") or "")[:255], rels.get(el.get(R + "id"), ("",))[0]))
    return [(name, _rows(z, part, shared, formats, from1904)) for name, part in sheets]


def _rows(z: _Office, part: str, shared: list[str], formats: list[str], from1904: bool) -> Iterator[list[str]]:
    for row in _each(z, part, S + "row"):
        cells: dict[int, str] = {}
        size, col = 0, -1
        for c in row.iterfind(S + "c"):
            at = _column(c.get("r", ""))
            col = col + 1 if at is None else at
            value = _cell(c, shared, formats, from1904)
            if col >= 16384:  # there is no such column: Excel ends at XFD
                z.cut = True
            elif value:
                cells[col] = value
                size += len(value)
                if size > TEXT_LIMIT:  # the answer ends in this row
                    break
        if cells:
            yield [cells.get(i, "") for i in range(max(cells) + 1)]


def _xlsx(path: str) -> dict[str, Any]:
    def lines() -> Iterator[str]:
        for i, (name, rows) in enumerate(sheets):
            yield "\n" * (i > 0) + f"--- sheet {name} ---"
            yield "\t".join(next(rows, [])).rstrip("\t")
            yield from ("\t".join(r).rstrip("\t") for r in rows)
    with _open_zip(path) as z:
        sheets = _sheets(z)
        return _answer(z, "excel", lines(), sheets=[n for n, _ in sheets])


def _csv_rows(text: str, delimiter: str):
    """The rows of a CSV text. Only " quotes a value: an apostrophe is a letter
    of a name (O'Brien, ג'ורג') and must not join the rows between two of them."""
    import csv
    import io
    return csv.reader(io.StringIO(text), delimiter=delimiter, quotechar='"', skipinitialspace=True)


def _delimiter(text: str) -> str:
    """What separates the columns: of tab, ";" and ",", the one that leaves
    addresses whole ("Hans;hans@example.com" is two values), then the one that
    gives the rows as many values as there are column names; then one with no
    space after it in the names ("Note; Remark"); then tab before ";" before ",":
    a ";" file with a "1,50" in each row is common, the other way round is not. For one column, a character no list has:
    "Cohen, Ben" is one value there."""
    import csv
    from itertools import islice
    best: tuple = ()
    for order, d in enumerate((",", ";", "\t")):
        try:
            rows = [r for r in islice(_csv_rows(text, d), 50) if any(c.strip() for c in r)]
        except csv.Error:  # another one's quoted text, cut in the middle
            continue
        if not rows or len(rows[0]) < 2:
            continue
        mails = [c for r in rows[1:] for c in r if "@" in c]
        whole = sum("<" in c or all("@" in x for x in re.split("[;,\t]", c) if x.strip()) for c in mails) / len(mails) if mails else 1
        tight = d + " " not in text.lstrip().split("\n", 1)[0]
        best = max(best, (whole, sum(len(r) == len(rows[0]) for r in rows) / len(rows), tight, order, d))
    return best[-1] if best else "\x1f"


def table(path: str) -> list[dict[str, str]]:
    """Rows of a CSV file or of an Excel workbook's first sheet, as
    {column: value}, the first row giving the column names."""
    import csv
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        rows, cells = [], 0
        with _open_zip(path) as z:
            for r in next((rows for _, rows in _sheets(z)), ()):
                rows.append(r)
                cells += max(len(r), len(rows[0]))
                if cells > LIST_LIMIT:
                    raise OutlookError(f"The list is too large: {len(rows[0])} columns and more than {len(rows) - 1} rows. Split it.")
            if z.cut:  # some values were left out, and drafts would be made without them
                raise OutlookError("The workbook holds more than this tool reads. Save the list alone as a workbook of its own, or as a CSV file.")
    elif ext in (".csv", ".tsv", ".txt"):
        text = decode(_bytes(path))
        try:
            rows = [r for r in _csv_rows(text, _delimiter(text)) if any(c.strip() for c in r)]
        except csv.Error as exc:
            raise OutlookError(f"The list could not be read as a CSV file: {exc}.") from None
        for r in rows:
            if any(c.strip() for c in r[len(rows[0]):]):
                raise OutlookError(f"A row of the list has more values than the first row has column names: {r[:6]}. A value with "
                                   "the separator in it needs double quotes (\"Cohen, Ben\"), and the column names must be the first row.")
    else:
        raise OutlookError("The list must be a CSV file or an Excel workbook (.xlsx), with the "
                           "column names in the first row.")
    if not rows:
        raise OutlookError("The list is empty.")
    head = [h.strip() for h in rows[0]]
    if not any(head):
        raise OutlookError("The first row of the list must name the columns.")
    return [{h: (r[i].strip() if i < len(r) else "") for i, h in enumerate(head) if h}
            for r in rows[1:]]


def _column(ref: str) -> int | None:
    m = re.match(r"([A-Z]{1,4})", ref)  # Excel's last column is XFD
    if not m:
        return None
    n = 0
    for ch in m.group(1):
        n = n * 26 + ord(ch) - 64
    return n - 1


# Excel's built-in formats that show a date, a time or a percentage, by their
# number; 27-36 and 50-58 are the East Asian dates.
BUILT_IN = {9: "0%", 10: "0.00%", **dict.fromkeys((14, 15, 16, 17, *range(27, 32), 36, *range(50, 59)), "yyyy-mm-dd"),
            **dict.fromkeys((18, 19, 20, 21, 32, 33, 34, 35), "h:mm"), 22: "yyyy-mm-dd h:mm", 45: "mm:ss",
            46: "[h]:mm:ss", 47: "mm:ss"}


def _number_formats(z: _Office, part: str) -> list[str]:
    """What each cell style shows its number as: "" (a number), "percent",
    "elapsed", "elapsed minutes", "elapsed seconds", "minutes" (and seconds),
    or "date", "time" or "date time"."""
    codes = {i: _shown_as(code) for i, code in BUILT_IN.items()}
    styles: list[int] = []
    for el in _each(z, part, S + "numFmts", S + "cellXfs"):  # a numFmt in dxfs, of tables, has a number of its own
        if el.tag == S + "numFmts":
            codes.update((int(f.get("numFmtId", "0")), _shown_as(f.get("formatCode", ""))) for f in el)
        else:
            styles = [int(x.get("numFmtId", "0")) for x in el]
    return [codes.get(i, "") for i in styles]


def _shown_as(code: str) -> str:
    code = re.sub(r'"[^"]*"|\\.|[_*].', "", code.lower())  # text shown as it is
    parts = map(_part_shown_as, code.split(";")[:2])  # positive and negative, or by a condition
    return next(filter(None, parts), "")


def _part_shown_as(code: str) -> str:
    if re.search(r"\[(h+|m+|s+)\]", code):
        return "elapsed" + (" minutes" if re.search(r"\[m+\]", code) else " seconds" if re.search(r"\[s+\]", code) else "")
    code = re.sub(r"\[[^\]]*\]", "", code)  # a color, a language, a condition
    if "general" in code:
        return ""
    if "%" in code:
        return "percent"
    if re.search(r"[0#?]", re.sub(r"s\.0+", "s", code)):  # digits: a number, whatever letters follow
        return ""
    time = bool(re.search(r"[hs]", code))
    date = bool(re.search(r"[yd]", code)) or ("m" in code and not time)
    if time and not date and "h" not in code:
        return "minutes"
    return " ".join(["date"] * date + ["time"] * time)


def _number(text: str, shown: str, from1904: bool) -> str:
    """A stored number as its cell shows it: dates as 2026-12-25, times as
    14:30, minutes and seconds as 03:20, percentages as 12.5%; other numbers
    as stored."""
    import datetime as dt
    try:
        n = float(text)
    except ValueError:
        return text
    if not abs(n) < 1e10:  # no date or time, and not a number at all if "nan"
        return text
    if shown == "percent":
        return f"{round(n * 100, 10):.10g}%"
    if not shown or n < 0:
        return text
    seconds = int(n) * 86400 if shown == "date" and n >= 1 else round(n * 86400)
    if shown == "elapsed seconds":
        return str(seconds)
    if shown == "elapsed minutes" or (shown == "minutes" and seconds < 3600):
        return f"{seconds // 60:02d}:{seconds % 60:02d}"
    shown = "time" if shown == "minutes" else shown
    if shown == "elapsed" or (shown == "time" and seconds < 86400):
        clock = f"{seconds // 3600:02d}:{seconds // 60 % 60:02d}"
        return clock + (f":{seconds % 60:02d}" if seconds % 60 else "")
    if n < 1 and shown != "time" and not from1904:  # no day: Excel shows "00/01/1900"
        if shown == "date" or not seconds:
            return text
        shown = "time"
    # Excel counts a 29 February 1900 that never was, so its first days are one off.
    first = dt.datetime(1904, 1, 1) if from1904 else dt.datetime(1899, 12, 30 if n >= 60 else 31)
    try:
        t = first + dt.timedelta(seconds=seconds)
    except OverflowError:
        return text
    clock = t.strftime("%H:%M:%S" if t.second else "%H:%M")
    return {"date": f"{t:%Y-%m-%d}", "time": clock}.get(shown, f"{t:%Y-%m-%d} {clock}")


def _string(el: ET.Element) -> str:
    """The text of a string, whole or in runs, without how it is read (rPh),
    which Excel keeps with each Japanese name typed. A control character is
    written as _x000D_, and such a name itself with _x005F_ for its first _."""
    for reading in el.findall(S + "rPh"):
        el.remove(reading)
    text = "".join([t.text or "" for t in el.iter(S + "t")])
    return re.sub(r"_x(00[01][0-9A-Fa-f]|005[Ff])_", lambda m: chr(int(m[1], 16)), text) if "_x00" in text else text


def _cell(c: ET.Element, shared: list[str], formats: list[str], from1904: bool) -> str:
    kind = c.get("t")
    if kind == "inlineStr":
        return "".join(map(_string, c.iterfind(S + "is")))
    v = c.find(S + "v")
    if v is None or v.text is None:
        f = c.find(S + "f")  # a formula never calculated (made by a program, not Excel)
        return "=" + f.text if f is not None and f.text else ""
    if kind == "s":
        i = int(v.text)
        return shared[i] if i < len(shared) else ""
    if kind == "b":
        return "TRUE" if v.text == "1" else "FALSE"
    if kind in (None, "n"):
        style = int(c.get("s") or 0)
        return _number(v.text, formats[style] if style < len(formats) else "", from1904)
    return v.text


def _pptx(path: str) -> dict[str, Any]:
    P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

    def texts() -> Iterator[str]:
        for i, part in enumerate(slides, 1):
            text = "\n" * (i > 1) + f"--- slide {i} ---\n" + "\n".join(
                x for x in map(_drawing_text, _each(z, part, A + "p")) if x.strip())
            notes = _of_type(_rels(z, part), "notesSlide", "") if part else ""
            body = []
            for sp in _each(z, notes, P + "sp"):
                ph = sp.find(f".//{P}ph")
                if ph is not None and ph.get("type") == "body":
                    body += [_drawing_text(p) for p in sp.iter(A + "p")]
            body = [x for x in body if x.strip()]
            if body:
                text += "\nNotes: " + "\n".join(body)
            yield text
    with _open_zip(path) as z:
        main = _main(z, "ppt/presentation.xml", "PowerPoint presentation")
        rels = _rels(z, main)
        slides = [rels.get(s.get(R + "id"), ("",))[0] for s in _each(z, main, P + "sldId")]
        return _answer(z, "powerpoint", texts(), slides=len(slides))


def _drawing_text(p: ET.Element) -> str:
    parts = []
    for el in p.iter():
        if el.tag == A + "t":
            parts.append(el.text or "")
        elif el.tag == A + "br":
            parts.append("\n")
    return "".join(parts)


# -- mail, HTML, RTF ----------------------------------------------------------
def _part_text(part) -> str:
    """The text of a mail's part, in the charset it names; in the one its bytes
    look like where it names none, an unknown one or one that fits badly."""
    data, html = part.get_payload(decode=True) or b"", part.get_content_type() == "text/html"
    name, text = part.get_content_charset() or "us-ascii", None
    if name not in ("us-ascii", "ascii"):
        page = _page(name)
        if _knows(page):
            text = data.decode(page, "replace")
        # A sign or two may be damaged, or missing from the charset; where most
        # are, the name is wrong. Text in the charsets below looks like no other.
        if text and not page.startswith(("utf-16", "utf-32", "utf-7", "iso-2022", "hz")):
            if text.count("\ufffd") * 2 > sum(c > "\x7f" for c in text):
                text = None
    return (decode(data, html) if text is None else text).replace("\r\n", "\n")


def _known_charsets(header: str) -> str:
    """A mail's header with its charsets named as Python knows them: in
    =?name?B?words?= and in a file name, filename*=name''words."""
    import binascii

    def word(m):
        name, how, words = m.groups()
        page = _page(name)
        if not _knows(page):
            raw = words.encode("ascii", "surrogateescape")
            try:
                raw = binascii.a2b_base64(raw) if how in "Bb" else binascii.a2b_qp(raw, header=True)
            except binascii.Error:
                pass
            page = _code_page(raw)
        return f"=?{page}?{how}?{words}?="
    header = re.sub(r"=\?([\w-]+)\?([BbQq])\?([^?\s]*)\?=", word, header, flags=re.A)
    return re.sub(r"(;\s*[\w-]+\*(?:0\*)?=\"?)([\w-]+)(?='[\w-]*')", lambda m: m[1] + _page(m[2]), header, flags=re.A)


def _eml(path: str) -> str:
    from email.parser import BytesParser
    from email.policy import EmailPolicy

    class Policy(EmailPolicy):
        def header_source_parse(self, sourcelines):  # every header, a part's too, and nothing else
            name, value = super().header_source_parse(sourcelines)
            return name, _known_charsets(value)
    msg = BytesParser(policy=Policy()).parsebytes(_bytes(path))
    head = [f"{h}: {msg[h]}" for h in ("From", "To", "Cc", "Date", "Subject") if msg[h]]
    body = msg.get_body(preferencelist=("plain", "html"))
    text = ""
    if body is not None:
        text = _part_text(body)
        if body.get_content_type() == "text/html":
            text = html_text(text)
    names = [p.get_filename() for p in msg.iter_attachments() if p.get_filename()]
    if names:
        head.append("Attachments: " + ", ".join(names))
    return "\n".join(head) + "\n\n" + text.strip()


class _Hidden(HTMLParser):
    """How many starts and ends of each hidden element there are."""

    def __init__(self, html: str) -> None:
        super().__init__(convert_charrefs=True)
        self.starts, self.ends = Counter(), Counter()
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        self.starts[tag] += 1

    def handle_endtag(self, tag):
        self.ends[tag] += 1


class _HTML(HTMLParser):
    BLOCK = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "table",
             "ul", "ol", "blockquote", "pre", "hr"}
    HIDDEN = {"script", "style", "title", "noscript", "template", "xml"}  # not head: its end may be left out

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.out: list[str] = []
        self.skip: list[str] = []  # the hidden elements that are open
        self.starts, self.ends = Counter(), Counter()  # how many of each are still to come

    def feed(self, data):
        if re.search(r"</(noscript|template|xml)\b", data, re.I):
            to_come = _Hidden(data)
            self.starts, self.ends = to_come.starts, to_come.ends
        super().feed(data)

    def handle_starttag(self, tag, attrs):
        if tag in self.HIDDEN:
            self.starts[tag] -= 1
        if tag == "body":  # ends what was left open before it, but not a template with a page in it
            self.skip = [t for t in self.skip if self.ends[t] > max(self.starts[t], 0)]
        elif tag in self.HIDDEN:
            self.skip.append(tag)
        elif tag in self.BLOCK:
            self._newline()
        elif tag in ("td", "th") and self.out and not self.out[-1].endswith("\n"):
            self.out.append("\t")

    def handle_endtag(self, tag):
        if tag in self.HIDDEN:
            self.ends[tag] -= 1
            if tag in self.skip:  # else it ends nothing
                del self.skip[len(self.skip) - 1 - self.skip[::-1].index(tag)]
        elif tag in self.BLOCK:
            self._newline()

    def _newline(self):
        if self.out and not self.out[-1].endswith("\n"):
            self.out.append("\n")

    def handle_data(self, data):
        if not self.skip:
            self.out.append(re.sub(r"\s+", " ", data))


def html_text(html: str) -> str:
    p = _HTML()
    p.feed(html)
    p.close()
    text = "".join(p.out).replace("\xa0", " ")
    text = re.sub(r"[ \t]*\n[ \t]*", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


# The code page of a font's \'xx signs, by its \fcharset; 1 is the document's.
RTF_CHARSETS = {0: "cp1252", 2: "cp1252", 77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "cp936", 136: "cp950",
                161: "cp1253", 162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257",
                204: "cp1251", 222: "cp874", 238: "cp1250", 255: "cp437"}
RTF_SIGNS = {"tab": "\t", "cell": "\t", "nestcell": "\t", "endash": "\u2013", "emdash": "\u2014", "bullet": "\u2022",
             "lquote": "\u2018", "rquote": "\u2019", "ldblquote": "\u201c", "rdblquote": "\u201d",
             "enspace": " ", "emspace": " ", "qmspace": " ", "zwj": "\u200d", "zwnj": "\u200c",
             "ltrmark": "\u200e", "rtlmark": "\u200f", "~": " ", "_": "-", "\\": "\\", "{": "{", "}": "}"}
RTF_DROP = {"fonttbl", "colortbl", "stylesheet", "info", "pict", "object", "header", "footer",
            "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
            "themedata", "colorschememapping", "datastore", "latentstyles", "listtable",
            "listoverridetable", "rsidtbl", "generator", "xmlnstbl", "mmathPr", "nonesttables"}
# Code pages of a Mac by their numbers in Windows, which Python knows by name only.
RTF_PAGES = {"10000": "mac_roman", "10001": "shift_jis", "10004": "mac_arabic", "10005": "iso8859_8", "10006": "mac_greek", "10007": "mac_cyrillic",
             "10029": "mac_latin2", "10079": "mac_iceland", "10081": "mac_turkish"}
RTF_TOKEN = re.compile(r"[{}]|\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\(.)|[\r\n]+|([^\\{}\r\n]+)", re.S)


def rtf_text(rtf: str) -> str:
    """Plain text from RTF: groups that hold no body text (font and colour
    tables, pictures, hidden destinations) dropped, escapes decoded."""
    out: list[str] = []
    stack: list[tuple] = []
    skip, uc, font = "", 1, None  # what a group's end takes back; skip: why its text is none of the body's
    deleted = False               # text marked as deleted, on and off within a group
    usual = None                  # the font of text that names none
    pages: dict[str | None, str] = {None: "cp1252"}  # each font's code page; None: the document's
    pending = 0                   # signs that repeat the \\u before them, for old programs
    half = None                   # what has read the first byte of a sign of two, as in Japanese

    def put(text: str) -> None:
        nonlocal pending
        repeated = min(pending, len(text))
        pending -= repeated
        if not (skip or deleted):
            out.append(text[repeated:])

    def put_byte(byte: bytes) -> None:
        nonlocal half
        reader = half or codecs.getincrementaldecoder(pages.get(font, pages[None]))("replace")
        put(reader.decode(byte))
        half = reader if reader.getstate()[0] else None

    for m in RTF_TOKEN.finditer(rtf):
        word, arg, hexa, sym, plain = m.groups()
        if word or m[0] in ("{", "}"):
            half = None
        if hexa and pending:
            pending -= 1
        elif hexa:
            put_byte(bytes.fromhex(hexa))
        elif half and (plain or sym):  # the second byte may be written as the letter it is
            put_byte((plain or sym)[0].encode("latin-1", "replace"))
            put((plain or "")[1:])
        elif plain:
            put(plain)
        elif m[0] == "{":
            stack.append((skip, uc, font, deleted))
            pending = 0
        elif m[0] == "}":
            skip, uc, font, deleted = stack.pop() if stack else ("", 1, None, False)
            pending = 0
        elif sym == "*":
            skip = skip or sym
        elif word in RTF_DROP:
            skip = word
        elif word == "deleted":
            deleted = arg != "0"
        elif word == "shptxt" and skip == "*":  # a text box, in a group that old programs skip
            skip = ""
        elif word == "f":
            font = arg
        elif word == "fcharset":  # in the font table
            if int(arg or 1) in RTF_CHARSETS:
                pages[font] = RTF_CHARSETS[int(arg or 1)]
        elif word in ("ansicpg", "cpg") and _knows(RTF_PAGES.get(arg, f"cp{arg}")):
            pages[font if word == "cpg" else None] = RTF_PAGES.get(arg, f"cp{arg}")
        elif word in ("mac", "pc", "pca"):
            pages[None] = {"mac": "mac_roman", "pc": "cp437", "pca": "cp850"}[word]
        elif word == "nestrow" and skip in ("", "*") and not deleted:  # a row of a table in a table, in a group that old programs skip
            out.append("\n")
        elif word == "deff":
            font = usual = arg
        elif word == "plain":
            font, deleted = usual, False
        elif word == "uc":
            uc = int(arg or 1)
        elif word == "u" and arg:
            if not skip:
                out += [chr(int(arg) % 65536)] * (not deleted)
                pending = uc
        elif (word or sym) in RTF_SIGNS:
            put(RTF_SIGNS[word or sym])
        elif not (skip or deleted) and (word in ("par", "line", "row", "page", "sect") or sym and sym in "\r\n"):  # "\" ending a line: \par
            out.append("\n")
    # An emoji is written as two \u, halves of one sign; one without the other is none.
    text = "".join(out).encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    text = re.sub(r"[ \t]+\n", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()
