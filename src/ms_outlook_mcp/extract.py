"""The text of a file, for outlook_read_attachment.

Reads what mail usually carries: PDF (pypdf), Word, Excel and PowerPoint
(.docx, .xlsx, .pptx: their XML, no Office needed), mail (.eml), HTML, RTF
and plain text in its common encodings. Pictures are returned as pictures.
Everything else is refused with a reason, never guessed at.
"""

from __future__ import annotations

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
        return {"kind": "html", "text": html_text(_decode(_bytes(path)))}
    if ext == ".rtf":
        return {"kind": "rtf", "text": rtf_text(_decode(_bytes(path)))}
    if ext in TEXT:
        return {"kind": "text", "text": _decode(_bytes(path))}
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


def _decode(data: bytes) -> str:
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", "replace")
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16", "replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("cp1252", "replace")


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
        out = []
        for sheet in wb.iter(S + "sheet"):
            target = rels.get(sheet.get(R + "id"))
            root = _xml(z, target) if target else None
            rows = []
            for row in (root.iter(S + "row") if root is not None else []):
                cells: dict[int, str] = {}
                for c in row.findall(S + "c"):
                    col = _column(c.get("r", ""))
                    cells[col if col is not None else len(cells)] = _cell(c, shared)
                if any(cells.values()):
                    rows.append([cells.get(i, "") for i in range(max(cells) + 1)])
            out.append((sheet.get("name"), rows))
    return out


def _xlsx(path: str) -> dict[str, Any]:
    sheets = _sheets(path)
    parts = [f"--- sheet {name} ---\n" + "\n".join("\t".join(r).rstrip("\t") for r in rows)
             for name, rows in sheets]
    return {"kind": "excel", "sheets": [n for n, _ in sheets], "text": "\n\n".join(parts)}


def table(path: str) -> list[dict[str, str]]:
    """Rows of a CSV file or of an Excel workbook's first sheet, as
    {column: value}, the first row giving the column names."""
    import csv
    import io
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        sheets = _sheets(path)
        rows = sheets[0][1] if sheets else []
    elif ext in (".csv", ".tsv", ".txt"):
        text = _decode(_bytes(path))
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel_tab if ext == ".tsv" else csv.excel
        rows = [r for r in csv.reader(io.StringIO(text), dialect) if any(c.strip() for c in r)]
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


def _cell(c: ET.Element, shared: list[str]) -> str:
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
    return v.text  # numbers as stored; dates are day numbers, as Excel keeps them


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
def _eml(path: str) -> str:
    from email import policy
    from email.parser import BytesParser
    msg = BytesParser(policy=policy.default).parsebytes(_bytes(path))
    head = [f"{h}: {msg[h]}" for h in ("From", "To", "Cc", "Date", "Subject") if msg[h]]
    body = msg.get_body(preferencelist=("plain", "html"))
    text = ""
    if body is not None:
        text = body.get_content()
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
