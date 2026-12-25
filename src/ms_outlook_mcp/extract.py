"""The text of a file, for outlook_read_attachment.

Reads what mail usually carries: PDF (pypdf), Word, Excel and PowerPoint
(.docx, .xlsx, .pptx: their XML, no Office needed), mail (.eml), HTML, RTF
and plain text in its common encodings. Pictures are returned as pictures.
Everything else is refused with a reason, never guessed at.
"""

from __future__ import annotations

import codecs
import os
import re
import zipfile
from html.parser import HTMLParser
from typing import Any
from xml.etree import ElementTree as ET

from .errors import OutlookError

TEXT = {".txt", ".csv", ".tsv", ".md", ".log", ".json", ".xml", ".yaml", ".yml", ".ini",
        ".cfg", ".conf", ".ics", ".vcf", ".py", ".js", ".ts", ".sql", ".ps1", ".sh", ".bat",
        ".cmd", ".c", ".h", ".cpp", ".cs", ".java", ".go", ".rs", ".toml", ".srt", ".diff",
        ".patch"}
PICTURES = {".png": "png", ".jpg": "jpeg", ".jpeg": "jpeg", ".gif": "gif", ".webp": "webp"}
PICTURE_LIMIT = 3_750_000      # bytes: about 5 MB once base64-encoded, what models accept
PART_LIMIT = 50_000_000        # bytes: the most one XML part of an Office file may unpack to

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"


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
            return Picture(f.read(), PICTURES[ext], {"kind": "picture"})
    if ext == ".pdf":
        return _pdf(path)
    if ext in (".docx", ".docm", ".dotx"):
        return {"kind": "word", "text": _docx(path)}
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
def _xml(z: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        info = z.getinfo(name)
    except KeyError:
        return None
    if info.file_size > PART_LIMIT:
        raise OutlookError(f"{name} in the file unpacks to more than 50 MB; not read.")
    return ET.fromstring(z.read(info))


def _open_zip(path: str) -> zipfile.ZipFile:
    try:
        return zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise OutlookError("The file is not a valid Office file (it may be protected by a "
                           "password, which encrypts it).") from None


def _rels(z: zipfile.ZipFile, part: str) -> dict[str, str]:
    """Relationship id -> target path inside the zip, for one part."""
    folder, name = part.rsplit("/", 1)
    root = _xml(z, f"{folder}/_rels/{name}.rels")
    out = {}
    for r in (root if root is not None else []):
        target = r.get("Target", "")
        if r.get("TargetMode") == "External":
            continue
        path = target.lstrip("/") if target.startswith("/") else os.path.normpath(
            f"{folder}/{target}").replace("\\", "/")
        out[r.get("Id")] = path
    return out


def _word_paragraphs(body: ET.Element) -> list[str]:
    lines = []
    for el in body:
        if el.tag == W + "p":
            lines.append(_word_runs(el))
        elif el.tag == W + "tbl":
            for row in el.iter(W + "tr"):
                cells = [" ".join(filter(None, (_word_runs(p) for p in tc.iter(W + "p"))))
                         for tc in row.findall(W + "tc")]
                lines.append(" | ".join(cells))
            lines.append("")
        elif el.tag == W + "sdt":
            content = el.find(W + "sdtContent")
            if content is not None:
                lines.extend(_word_paragraphs(content))
    return lines


def _word_runs(p: ET.Element) -> str:
    parts = []
    for el in p.iter():
        if el.tag == W + "t":
            parts.append(el.text or "")
        elif el.tag == W + "tab":
            parts.append("\t")
        elif el.tag in (W + "br", W + "cr"):
            parts.append("\n")
        elif el.tag == W + "delText":
            continue
    return "".join(parts)


def _docx(path: str) -> str:
    with _open_zip(path) as z:
        doc = _xml(z, "word/document.xml")
        if doc is None:
            raise OutlookError("The file has no Word document inside.")
        body = doc.find(W + "body")
        text = "\n".join(_word_paragraphs(body if body is not None else doc))
        for part, title in (("word/footnotes.xml", "Footnotes"), ("word/endnotes.xml", "Endnotes")):
            notes = _xml(z, part)
            if notes is None:
                continue
            found = [t for n in notes if int(n.get(W + "id", "0")) > 0
                     for t in [" ".join(filter(None, _word_paragraphs(n)))] if t]
            if found:
                text += f"\n\n--- {title} ---\n" + "\n".join(found)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def _sheets(path: str) -> list[tuple[str, list[list[str]]]]:
    """Each sheet's name and its rows of cells (columns kept in place)."""
    with _open_zip(path) as z:
        wb = _xml(z, "xl/workbook.xml")
        if wb is None:
            raise OutlookError("The file has no Excel workbook inside.")
        shared = []
        ss = _xml(z, "xl/sharedStrings.xml")
        for si in (ss if ss is not None else []):
            shared.append("".join(t.text or "" for t in si.iter(S + "t")))
        rels = _rels(z, "xl/workbook.xml")
        formats = _number_formats(_xml(z, "xl/styles.xml"))
        pr = wb.find(S + "workbookPr")
        from1904 = pr is not None and pr.get("date1904") in ("1", "true")
        out = []
        for sheet in wb.iter(S + "sheet"):
            target = rels.get(sheet.get(R + "id"))
            root = _xml(z, target) if target else None
            rows = []
            for row in (root.iter(S + "row") if root is not None else []):
                cells: dict[int, str] = {}
                for c in row.findall(S + "c"):
                    col = _column(c.get("r", ""))
                    cells[col if col is not None else len(cells)] = _cell(c, shared, formats, from1904)
                if any(cells.values()):
                    rows.append([cells.get(i, "") for i in range(max(cells) + 1)])
            out.append((sheet.get("name"), rows))
    return out


def _xlsx(path: str) -> dict[str, Any]:
    sheets = _sheets(path)
    parts = [f"--- sheet {name} ---\n" + "\n".join("\t".join(r).rstrip("\t") for r in rows)
             for name, rows in sheets]
    return {"kind": "excel", "sheets": [n for n, _ in sheets], "text": "\n\n".join(parts)}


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
        sheets = _sheets(path)
        rows = sheets[0][1] if sheets else []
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
    m = re.match(r"([A-Z]+)", ref)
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


def _number_formats(styles: ET.Element | None) -> list[str]:
    """What each cell style shows its number as: "" (a number), "percent",
    "elapsed", "elapsed minutes", "elapsed seconds", "minutes" (and seconds),
    or "date", "time" or "date time"."""
    if styles is None:
        return []
    codes = dict(BUILT_IN)
    for f in styles.iterfind(f"{S}numFmts/{S}numFmt"):  # those in dxfs, of tables, have numbers of their own
        codes[int(f.get("numFmtId", "0"))] = f.get("formatCode", "")
    xfs = styles.find(S + "cellXfs")
    return [_shown_as(codes.get(int(x.get("numFmtId", "0")), "")) for x in (xfs if xfs is not None else [])]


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


def _cell(c: ET.Element, shared: list[str], formats: list[str], from1904: bool) -> str:
    kind = c.get("t")
    if kind == "inlineStr":
        return "".join(t.text or "" for t in c.iter(S + "t"))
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
    with _open_zip(path) as z:
        pres = _xml(z, "ppt/presentation.xml")
        if pres is None:
            raise OutlookError("The file has no PowerPoint presentation inside.")
        rels = _rels(z, "ppt/presentation.xml")
        slides = [rels.get(s.get(R + "id")) for s in pres.iter(P + "sldId")]
        parts = []
        for i, part in enumerate(slides, 1):
            root = _xml(z, part) if part else None
            lines = [_drawing_text(p) for p in root.iter(A + "p")] if root is not None else []
            text = f"--- slide {i} ---\n" + "\n".join(x for x in lines if x.strip())
            notes = [t for t, kind in _rels_typed(z, part) if kind.endswith("/notesSlide")]
            if notes:
                nroot = _xml(z, notes[0])
                body = []
                for sp in (nroot.iter(P + "sp") if nroot is not None else []):
                    ph = sp.find(f".//{P}ph")
                    if ph is not None and ph.get("type") == "body":
                        body += [_drawing_text(p) for p in sp.iter(A + "p")]
                body = [x for x in body if x.strip()]
                if body:
                    text += "\nNotes: " + "\n".join(body)
            parts.append(text)
    return {"kind": "powerpoint", "slides": len(slides), "text": "\n\n".join(parts)}


def _rels_typed(z: zipfile.ZipFile, part: str | None) -> list[tuple[str, str]]:
    if not part:
        return []
    folder, name = part.rsplit("/", 1)
    root = _xml(z, f"{folder}/_rels/{name}.rels")
    out = []
    for r in (root if root is not None else []):
        if r.get("TargetMode") == "External":
            continue
        target = os.path.normpath(f"{folder}/{r.get('Target', '')}").replace("\\", "/")
        out.append((target, r.get("Type", "")))
    return out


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


class _HTML(HTMLParser):
    BLOCK = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "table",
             "ul", "ol", "blockquote", "pre", "hr"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.out: list[str] = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head", "title"):
            self.skip += 1
        elif tag in self.BLOCK:
            self._newline()
        elif tag in ("td", "th") and self.out and not self.out[-1].endswith("\n"):
            self.out.append("\t")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head", "title"):
            self.skip = max(0, self.skip - 1)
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


def rtf_text(rtf: str) -> str:
    """Plain text from RTF: groups that hold no body text (font and colour
    tables, pictures, hidden destinations) dropped, escapes decoded."""
    out, stack, skip, i = [], [], False, 0
    uc = 1
    drop = {"fonttbl", "colortbl", "stylesheet", "info", "pict", "object", "header", "footer",
            "themedata", "colorschememapping", "datastore", "latentstyles", "listtable",
            "listoverridetable", "rsidtbl", "generator", "xmlnstbl", "mmathPr"}
    pending = 0
    while i < len(rtf):
        ch = rtf[i]
        if ch == "{":
            stack.append((skip, uc))
            i += 1
        elif ch == "}":
            skip, uc = stack.pop() if stack else (False, 1)
            i += 1
        elif ch == "\\":
            m = re.match(r"\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\(.)", rtf[i:], re.S)
            if not m:
                i += 1
                continue
            i += m.end()
            word, arg, hexa, sym = m.groups()
            if hexa:
                if pending:
                    pending -= 1
                elif not skip:
                    out.append(bytes([int(hexa, 16)]).decode("cp1252", "replace"))
            elif sym:
                if sym == "*":
                    skip = True
                elif not skip and sym in "\\{}":
                    out.append(sym)
                elif not skip and sym == "~":
                    out.append(" ")
                elif not skip and sym in "\r\n":  # a backslash ending a line: \par
                    out.append("\n")
            elif word in drop:
                skip = True
            elif word == "uc":
                uc = int(arg or 1)
            elif word == "u" and not skip:
                out.append(chr(int(arg) % 65536))
                pending = uc
            elif not skip and word in ("par", "line", "row"):
                out.append("\n")
            elif not skip and word in ("tab", "cell"):
                out.append("\t")
        else:
            if ch not in "\r\n":
                if pending:
                    pending -= 1
                elif not skip:
                    out.append(ch)
            i += 1
    text = re.sub(r"[ \t]+\n", "\n", "".join(out))
    return re.sub(r"\n{3,}", "\n\n", text).strip()
