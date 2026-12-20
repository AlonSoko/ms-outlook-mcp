"""outlook_read_attachment without Outlook: each file kind, parts, pictures."""

from __future__ import annotations

import os
import shutil
import zipfile

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp import extract
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
RELS = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'


def rel(id, target, type="x"):
    return f'<Relationship Id="{id}" Type="http://schemas/{type}" Target="{target}"/>'


def make_zip(path, parts):
    with zipfile.ZipFile(path, "w") as z:
        for name, text in parts.items():
            z.writestr(name, text)
    return str(path)


def docx(path):
    body = (f'<w:document {W}><w:body>'
            '<w:p><w:r><w:t>Quarterly report</w:t></w:r></w:p>'
            '<w:p><w:r><w:t xml:space="preserve">Sales </w:t></w:r><w:r><w:t>rose</w:t></w:r>'
            '<w:del><w:r><w:delText>fell</w:delText></w:r></w:del><w:r><w:tab/><w:t>12%</w:t></w:r></w:p>'
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>Total</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>צפון</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>40</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            '</w:body></w:document>')
    notes = (f'<w:footnotes {W}><w:footnote w:id="-1"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:footnote>'
             '<w:footnote w:id="1"><w:p><w:r><w:t>Unaudited.</w:t></w:r></w:p></w:footnote></w:footnotes>')
    return make_zip(path, {"word/document.xml": body, "word/footnotes.xml": notes})


def xlsx(path):
    wb = (f'<workbook {S} {R}><sheets><sheet name="Budget" sheetId="1" r:id="rId1"/>'
          '<sheet name="Empty" sheetId="2" r:id="rId2"/></sheets></workbook>')
    shared = f'<sst {S}><si><t>Item</t></si><si><t>Cost</t></si><si><r><t>Rent</t></r></si></sst>'
    sheet = (f'<worksheet {S}><sheetData>'
             '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>'
             '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="C2"><v>1200.5</v></c>'
             '<c r="D2" t="b"><v>1</v></c></row>'
             '<row r="3"><c r="A3" t="inlineStr"><is><t>Food</t></is></c></row>'
             '</sheetData></worksheet>')
    return make_zip(path, {
        "xl/workbook.xml": wb, "xl/sharedStrings.xml": shared,
        "xl/_rels/workbook.xml.rels": RELS.format(rel("rId1", "worksheets/sheet1.xml")
                                                  + rel("rId2", "/xl/worksheets/sheet2.xml")),
        "xl/worksheets/sheet1.xml": sheet,
        "xl/worksheets/sheet2.xml": f'<worksheet {S}><sheetData/></worksheet>',
    })


def pptx(path):
    pres = f'<p:presentation {P} {R}><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>'
    slide = (f'<p:sld {P} {A}><p:cSld><p:spTree><p:sp><p:txBody>'
             '<a:p><a:r><a:t>Plan for 2027</a:t></a:r></a:p>'
             '<a:p><a:r><a:t>Hire</a:t></a:r><a:br/><a:r><a:t>two people</a:t></a:r></a:p>'
             '</p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
    notes = (f'<p:notes {P} {A}><p:cSld><p:spTree>'
             '<p:sp><p:nvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr></p:sp>'
             '<p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>'
             '<p:txBody><a:p><a:r><a:t>Say the budget first.</a:t></a:r></a:p></p:txBody></p:sp>'
             '</p:spTree></p:cSld></p:notes>')
    return make_zip(path, {
        "ppt/presentation.xml": pres,
        "ppt/_rels/presentation.xml.rels": RELS.format(rel("rId2", "slides/slide1.xml")),
        "ppt/slides/slide1.xml": slide,
        "ppt/slides/_rels/slide1.xml.rels": RELS.format(
            rel("rId1", "../notesSlides/notesSlide1.xml", "relationships/notesSlide")),
        "ppt/notesSlides/notesSlide1.xml": notes,
    })


def pdf(path, text):
    """A one-page PDF with `text` in Helvetica, offsets computed."""
    stream = f"BT /F1 12 Tf 72 720 Td ({text}) Tj ET".encode()
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>",
            b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
            b"/Resources << /Font << /F1 5 0 R >> >> >>",
            b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream",
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out, offsets = bytearray(b"%PDF-1.4\n"), []
    for i, o in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    out += b"".join(b"%010d 00000 n \n" % o for o in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    path.write_bytes(bytes(out))
    return str(path)


def test_word_paragraphs_tables_and_footnotes(tmp_path):
    got = extract.read(docx(tmp_path / "r.docx"))
    assert got["kind"] == "word"
    assert got["text"] == ("Quarterly report\nSales rose\t12%\nRegion | Total\nצפון | 40\n\n"
                           "--- Footnotes ---\nUnaudited.")


def test_excel_sheets_keep_columns(tmp_path):
    got = extract.read(xlsx(tmp_path / "b.xlsx"))
    assert got["sheets"] == ["Budget", "Empty"]
    assert got["text"] == ("--- sheet Budget ---\nItem\t\tCost\nRent\t\t1200.5\tTRUE\nFood"
                           "\n\n--- sheet Empty ---\n")


def test_powerpoint_slides_and_notes(tmp_path):
    got = extract.read(pptx(tmp_path / "p.pptx"))
    assert got["slides"] == 1
    assert got["text"] == "--- slide 1 ---\nPlan for 2027\nHire\ntwo people\nNotes: Say the budget first."


def test_pdf_pages(tmp_path):
    got = extract.read(pdf(tmp_path / "a.pdf", "Invoice 4471 due 2027-01-15"))
    assert got["kind"] == "pdf" and got["pages"] == 1
    assert got["text"] == "--- page 1 ---\nInvoice 4471 due 2027-01-15"


def test_pdf_without_text_says_so(tmp_path):
    got = extract.read(pdf(tmp_path / "scan.pdf", ""))
    assert "no text layer" in got["note"]


def test_text_encodings(tmp_path):
    (tmp_path / "a.txt").write_bytes("שלום\n".encode("utf-16"))
    (tmp_path / "b.csv").write_bytes("caf\xe9,1\n".encode("cp1252"))
    (tmp_path / "c.md").write_bytes(b"\xef\xbb\xbf# hi")
    assert extract.read(str(tmp_path / "a.txt"))["text"] == "שלום\n"
    assert extract.read(str(tmp_path / "b.csv"))["text"] == "café,1\n"
    assert extract.read(str(tmp_path / "c.md"))["text"] == "# hi"


def test_html_and_rtf(tmp_path):
    (tmp_path / "a.html").write_text(
        "<html><head><style>p{}</style><title>t</title></head><body><p>One&nbsp;two</p>"
        "<table><tr><td>a</td><td>b</td></tr></table><script>x()</script></body></html>")
    assert extract.read(str(tmp_path / "a.html"))["text"] == "One two\na\tb"
    (tmp_path / "a.rtf").write_text(
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red0\green0\blue0;}"
        r"\f0 Hello \b world\b0\par caf\'e9 \uc1\u1513?\u1500?\par{\*\generator x}end\{\}}")
    assert extract.read(str(tmp_path / "a.rtf"))["text"] == "Hello world\ncafé של\nend{}"


def test_eml(tmp_path):
    (tmp_path / "m.eml").write_bytes(
        b"From: Ana <ana@example.com>\r\nTo: ben@example.com\r\nSubject: =?utf-8?b?16nXnNeV150=?=\r\n"
        b"MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n"
        b"--b\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>See <b>attached</b></p>\r\n"
        b"--b\r\nContent-Type: text/plain\r\nContent-Disposition: attachment; filename=n.txt\r\n\r\nx\r\n--b--\r\n")
    text = extract.read(str(tmp_path / "m.eml"))["text"]
    assert text == ("From: Ana <ana@example.com>\nTo: ben@example.com\nSubject: שלום\n"
                    "Attachments: n.txt\n\nSee attached")


def test_pictures_and_refusals(tmp_path):
    (tmp_path / "a.png").write_bytes(b"\x89PNG\r\n\x1a\nxx")
    got = extract.read(str(tmp_path / "a.png"))
    assert isinstance(got, extract.Picture) and got.format == "png" and got.data.endswith(b"xx")
    (tmp_path / "big.jpg").write_bytes(b"\0" * (extract.PICTURE_LIMIT + 1))
    with pytest.raises(OutlookError, match="too large"):
        extract.read(str(tmp_path / "big.jpg"))
    for name, words in (("a.zip", "cannot read .zip"), ("a.doc", "old Office format"),
                        ("noext", "without an extension")):
        (tmp_path / name).write_bytes(b"x")
        with pytest.raises(OutlookError, match=words):
            extract.read(str(tmp_path / name))
    (tmp_path / "bad.docx").write_bytes(b"not a zip")
    with pytest.raises(OutlookError, match="not a valid Office file"):
        extract.read(str(tmp_path / "bad.docx"))


class Files:
    """A backend whose attachments are files in a folder."""

    def __init__(self, files):
        self.files = files

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def save_attachment(self, id, index, directory, overwrite, event=False):
        src = self.files[index - 1]
        path = os.path.join(directory, os.path.basename(src))
        shutil.copy(src, path)
        self.saved_in = directory
        return {"path": path, "size": os.path.getsize(path)}

    def message_file_text(self, path):
        return "From: x\n\nbody of " + os.path.basename(path)


@pytest.fixture
def files(tmp_path):
    long = tmp_path / "long.txt"
    long.write_text("abcdefghij" * 30)
    (tmp_path / "fw.msg").write_bytes(b"x")
    (tmp_path / "p.png").write_bytes(b"\x89PNG")
    f = Files([str(long), str(tmp_path / "fw.msg"), str(tmp_path / "p.png")])
    be.use(f, Worker(budget=5, queue_wait=5))
    yield f



def test_tool_reads_in_parts_and_cleans_up(files):
    first = call("outlook_read_attachment", {"id": "m", "index": 1, "max_chars": 120})
    assert first["text"] == ("abcdefghij" * 12) and first["text_length"] == 300
    assert first["truncated"] and first["next_offset"] == 120 and first["name"] == "long.txt"
    last = call("outlook_read_attachment", {"id": "m", "index": 1, "max_chars": 200, "offset": 240})
    assert last["text"] == "abcdefghij" * 6 and "truncated" not in last and last["offset"] == 240
    assert not os.path.exists(files.saved_in)  # the copy is gone


def test_tool_msg_and_picture(files):
    assert call("outlook_read_attachment", {"id": "m", "index": 2})["text"] == "From: x\n\nbody of fw.msg"
    pic = call("outlook_read_attachment", {"id": "m", "index": 3})
    assert isinstance(pic, extract.Picture) and pic.info == {"name": "p.png", "size": 4, "kind": "picture"}


def test_server_returns_a_picture_as_an_image(files):
    import anyio
    from ms_outlook_mcp.server import run_tool
    alone = anyio.run(run_tool, "outlook_read_attachment", {"id": "m", "index": 3})
    assert alone[0]["kind"] == "picture" and type(alone[1]).__name__ == "Image"
    in_steps = anyio.run(lambda: run_tool("outlook_read_attachment", {"id": "m", "index": 3}, pictures=False))
    assert "outlook_run" in in_steps["note"]
