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


def para(text):
    return f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"


def row(*cells):
    return "<w:tr>" + "".join(c if c.startswith("<w:sdt>") and "<w:tc>" in c else f"<w:tc>{c}</w:tc>" for c in cells) + "</w:tr>"


def control(content):
    """A content control, as forms have; Google Docs puts them around anything."""
    return f'<w:sdt><w:sdtPr><w:tag w:val="goog_rdk_0"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>'


def boxed(text):
    """A paragraph with a text box, which Word writes twice: for itself and for old programs."""
    box = f"<w:txbxContent>{para(text)}{para('second line')}</w:txbxContent>"
    return ('<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' + box + "</w:drawing></mc:Choice>"
            f"<mc:Fallback><w:pict>{box}</w:pict></mc:Fallback></mc:AlternateContent></w:r><w:r><w:t>beside</w:t></w:r></w:p>")


def word(path, body, main="word/document.xml", ns=W, **parts):
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    path = make_zip(path, {main: f"<w:document {ns} {mc}><w:body>{body}</w:body></w:document>", **parts})
    return extract.read(path)["text"]


EITHER = f'<mc:AlternateContent><mc:Choice Requires="x">{para("a")}</mc:Choice><mc:Fallback>{para("a")}</mc:Fallback></mc:AlternateContent>'


@pytest.mark.parametrize("body, text", [
    ("<w:tbl>" + row(para("a"), control(f"<w:tc>{para('b')}</w:tc>")) + "</w:tbl>", "a | b"),
    ("<w:tbl>" + row(para("a")) + control(row(control(f"<w:tc>{para('b')}</w:tc>"), para("c"))) + row(para("d")) + "</w:tbl>", "a\nb | c\nd"),
    (control("<w:tbl>" + row(control(para("a")), para("b")) + "</w:tbl>") + para("after"), "a | b\n\nafter"),
    (f"<w:customXml>{para('a')}</w:customXml>", "a"),
    ("<w:tbl><w:tblPr/>" + row(para("a")) + "</w:tbl><w:tbl><w:tblPr/>" + row(para("b")) + "</w:tbl>", "a\n\nb"),
    # each text once: a text box's, a nested table's
    (boxed("in the box") + para("after"), "beside\nin the box\nsecond line\nafter"),
    ("<w:tbl>" + row(boxed("in the box"), para("b")) + "</w:tbl>", "beside in the box second line | b"),
    ("<w:tbl>" + row(para("Prices") + "<w:tbl>" + row(para("Pen"), para("5")) + row(para("Ink"), para("7")) + "</w:tbl><w:p/>", para("b")) + "</w:tbl>",
     "Prices | b\nPen | 5\nInk | 7"),
    ("<w:tbl>" + row("<w:tbl>" + row(para("Pen"), para("5")) + "</w:tbl><w:p/>", "<w:p/>") + "</w:tbl>", "Pen | 5"),
    ("<w:tbl>" + row(para("a") + "<w:tbl>" + row(para("b")) + "</w:tbl><w:p/>") + row(para("c")) + "</w:tbl>" + para("after"), "a\nb\nc\n\nafter"),
    (EITHER, "a"), ("<w:tbl>" + row(EITHER, para("b")) + "</w:tbl>", "a | b"),
])
def test_word_text_in_forms_boxes_and_nested_tables_comes_once(tmp_path, body, text):
    assert word(tmp_path / "f.docx", body) == text


@pytest.mark.parametrize("run, text", [
    ('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="x"/><w:ddList><w:result w:val="1"/><w:default w:val="0"/><w:listEntry w:val="S"/>'
     '<w:listEntry w:val="M"/></w:ddList></w:ffData></w:fldChar></w:r><w:r><w:instrText>FORMDROPDOWN</w:instrText></w:r>', "M"),
    ('<w:r><w:fldChar><w:ffData><w:ddList><w:listEntry w:val="S"/></w:ddList></w:ffData></w:fldChar></w:r>', "S"),
    *[(f'<w:r><w:t>x</w:t><w:fldChar><w:ffData><w:ddList><w:result w:val="{n}"/><w:listEntry w:val="S"/></w:ddList></w:ffData></w:fldChar></w:r>', got)
      for n, got in (("", "xS"), ("-1", "x"), ("1", "x"), ("one", "x"), ("\u0661", "x"))],
    ("<w:r><w:fldChar><w:ffData><w:checkBox><w:default w:val=\"0\"/><w:checked/></w:checkBox></w:ffData></w:fldChar></w:r>", "☒"),
    ("<w:r><w:fldChar><w:ffData><w:checkBox><w:default w:val=\"0\"/></w:checkBox></w:ffData></w:fldChar></w:r>", "☐"),
    ("<w:r><w:t>5</w:t><w:noBreakHyphen/><w:t>10</w:t></w:r>", "5-10"),
    ("<w:moveFrom><w:r><w:t>moved</w:t></w:r></w:moveFrom><w:del><w:r><w:tab/><w:delText>x</w:delText></w:r></w:del><w:ins><w:r><w:t>new</w:t></w:r></w:ins>", "new"),
    ('<w:hyperlink><w:r><w:t>link</w:t></w:r></w:hyperlink><w:smartTag><w:r><w:t> Ana</w:t></w:r></w:smartTag>' + control("<w:r><w:t> שלום</w:t></w:r>"), "link Ana שלום"),
    ("<w:r><w:ruby><w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>東京</w:t></w:r></w:rubyBase></w:ruby></w:r>", "東京"),
])
def test_word_paragraph_as_it_is_shown(tmp_path, run, text):
    stops = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>'
    assert word(tmp_path / "p.docx", f"{para('-')}<w:p>{stops}{run}</w:p>") == "-\n" + text


def test_word_a_deleted_row_is_not_read(tmp_path):
    gone = "<w:tr><w:trPr><w:del/></w:trPr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>"
    assert word(tmp_path / "d.docx", "<w:tbl>" + row(para("a")) + gone + row(para("b")) + "</w:tbl>") == "a\nb"


def test_word_files_of_other_programs(tmp_path):
    # Google Docs counts its footnotes from 0; Word has its separators there, and says so.
    notes = (f'<w:footnotes {W}><w:footnote w:type="separator" w:id="0">{para("line")}</w:footnote>'
             f'<w:footnote w:id="0">{para("First.")}</w:footnote><w:footnote w:id="1">{para("Second.")}</w:footnote></w:footnotes>')
    assert word(tmp_path / "g.docx", para("a"), **{"word/footnotes.xml": notes}) == "a\n\n--- Footnotes ---\nFirst.\nSecond."
    # Word for the web names the document as it likes, and the notes too.
    named = {"_rels/.rels": RELS.format(rel("rId1", "/word/document2.xml", "relationships/officeDocument")),
             "word/_rels/document2.xml.rels": RELS.format(rel("rId1", "footnotes2.xml", "relationships/footnotes")), "word/footnotes2.xml": notes}
    assert word(tmp_path / "w.docx", para("a"), "word/document2.xml", **named).endswith("Second.")
    # "Strict Open XML Document" in Word's Save As
    assert word(tmp_path / "s.docx", para("a"), ns='xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"') == "a"
    make_zip(tmp_path / "x.docx", {"_rels/.rels": RELS.format(rel("rId1", "xl/workbook.xml", "officeDocument")), "xl/workbook.xml": "<x/>"})
    with pytest.raises(OutlookError, match="no Word document inside"):
        extract.read(str(tmp_path / "x.docx"))


def workbook(path, rows, shared="", **parts):
    """A workbook with one sheet, or what is given in its place."""
    return make_zip(path, {
        "xl/workbook.xml": f'<workbook {S} {R}><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": RELS.format(rel("rId1", "worksheets/sheet1.xml")),
        "xl/sharedStrings.xml": f"<sst {S}>{shared}</sst>",
        "xl/worksheets/sheet1.xml": f"<worksheet {S}><sheetData>{rows}</sheetData></worksheet>", **parts})


def test_excel_without_how_japanese_is_read(tmp_path):
    reading = '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/>'
    path = workbook(tmp_path / "j.xlsx", '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="inlineStr"><is><t>東京</t>' + reading + "</is></c></row>",
                    f"<si><t>東京</t>{reading}</si><si><r><t>東</t></r><r><rPr><b/></rPr><t>京都</t></r>{reading}</si>")
    assert extract.read(path)["text"] == "--- sheet A ---\n東京\t東京都\t東京"


def test_excel_files_of_other_programs(tmp_path):
    # The strings are where the workbook says; a cell without a place comes after the one before it.
    path = workbook(tmp_path / "o.xlsx", '<row><c r="C1" t="s"><v>0</v></c><c t="s"><v>1</v></c></row>', **{
        "xl/_rels/workbook.xml.rels": RELS.format(rel("rId1", "worksheets/sheet1.xml") + rel("rId2", "strings.xml", "relationships/sharedStrings")),
        "xl/strings.xml": f"<sst {S}><si><t>a_x000D_\nb</t></si><si><t>_x005F_x000D_ x_x0041_</t></si></sst>"})
    assert extract.read(path)["text"] == "--- sheet A ---\n\t\ta\r\nb\t_x000D_ x_x0041_"


FAR = '<row><c r="XFD1"><v>1</v></c></row>'


@pytest.mark.parametrize("rows, shared, length", [
    (FAR * 1000, "", 100_000), ('<row><c t="s"><v>0</v></c></row>' * 1000, f"<si><t>{'x' * 5000}</t></si>", 100_000),
    ("<row>" + '<c t="s"><v>0</v></c>' * 1000 + "</row>", f"<si><t>{'x' * 5000}</t></si>", 100_000),
    ('<row><c r="A1"><v>1</v></c><c r="ZZZZZZ1"><v>2</v></c><c r="XFE1"><v>2</v></c></row>', "", 17)])
def test_excel_a_few_cells_that_stand_for_gigabytes(tmp_path, monkeypatch, rows, shared, length):
    monkeypatch.setattr(extract, "TEXT_LIMIT", 100_000)
    got, peak = memory(workbook(tmp_path / "b.xlsx", rows, shared))
    assert len(got["text"]) == length and "not complete" in got["note"] and peak < 3_000_000


def memory(path):
    """What a file reads as, and the most memory that took."""
    import tracemalloc
    tracemalloc.start()
    try:
        return extract.read(path), tracemalloc.get_traced_memory()[1]
    finally:
        tracemalloc.stop()


def test_a_small_office_file_does_not_unpack_to_gigabytes_of_memory(tmp_path):
    junk = "<x/>" * 100_000
    book = workbook(tmp_path / "b.xlsx", f"</sheetData>{junk}<sheetData><row><c><v>1</v></c></row>" + "<row/>" * 50_000)
    word(tmp_path / "b.docx", para("a") + "<w:sectPr/>" * 100_000)
    for path, text in ((book, "--- sheet A ---\n1"), (str(tmp_path / "b.docx"), "a")):
        got, peak = memory(path)
        assert got["text"] == text and "note" not in got and peak < 5_000_000  # as a whole tree 10 MB and more


@pytest.mark.parametrize("sheet", [
    "<row>" + "<c/>" * 2000 + "</row>", "<row>" + '<c a="" b="" d=""/>' * 300 + "</row>", "<a>" * 500 + "</a>" * 500, "".join(f"<a{i}/>" for i in range(10_001)),
    '<row x="' + "x" * 10_000_000 + '"/>', None])
def test_a_part_that_no_office_program_writes_is_refused(tmp_path, monkeypatch, sheet):
    monkeypatch.setattr(extract, "HELD_LIMIT", 1000)
    # A default value for an attribute, or an entity, stands for text of any length.
    parts = {"xl/worksheets/sheet1.xml": f'<!DOCTYPE worksheet [<!ATTLIST c x CDATA "long">]><worksheet {S}/>'} if sheet is None else {}
    with pytest.raises(OutlookError, match="no Office program"):
        extract.read(workbook(tmp_path / "b.xlsx", sheet or "", **parts))


def test_office_files_are_unpacked_so_far(tmp_path, monkeypatch):
    # The same sheet, or slide, a thousand times; each unpacks to 20 KB.
    sheets = "".join(f'<sheet name="S{i}" sheetId="{i}" r:id="rId1"/>' for i in range(1001))
    path = workbook(tmp_path / "b.xlsx", "<row><c><v>1</v></c></row>" + " " * 20_000, **{
        "xl/workbook.xml": f"<workbook {S} {R}><sheets>{sheets}</sheets></workbook>"})
    monkeypatch.setattr(extract._Office, "left", 200_000)
    got = extract.read(path)
    assert 3 < got["text"].count("\n1") < 10 and "not complete" in got["note"] and len(got["sheets"]) == 1000
    with zipfile.ZipFile(pptx(tmp_path / "p.pptx")) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    parts["ppt/presentation.xml"] = f"<p:presentation {P} {R}>" + '<p:sldId r:id="rId2"/>' * 1000 + "</p:presentation>"
    got = extract.read(make_zip(tmp_path / "p.pptx", parts))
    assert 3 < got["text"].count("Plan for 2027") <= got["text"].count("--- slide") < 10 and "not complete" in got["note"]
    with zipfile.ZipFile(tmp_path / "z.docx", "w", zipfile.ZIP_BZIP2) as z:  # unpacks 1:20,000, and not bit by bit
        z.writestr("word/document.xml", f"<w:document {W}/>")
    with pytest.raises(OutlookError, match="no Office program"):
        extract.read(str(tmp_path / "z.docx"))


def test_an_excel_list_of_too_many_cells(tmp_path, monkeypatch):
    path = workbook(tmp_path / "l.xlsx", "<row>" + '<c t="str"><v>to</v></c>' * 100 + "</row>" + "<row><c><v>1</v></c></row>" * 50)
    assert len(extract.table(path)) == 50
    monkeypatch.setattr(extract, "LIST_LIMIT", 1000)
    with pytest.raises(OutlookError, match="too large: 100 columns"):
        extract.table(path)


def test_an_excel_list_with_values_left_out_is_refused(tmp_path):
    """Drafts would be made without them."""
    path = workbook(tmp_path / "l.xlsx", '<row><c t="str"><v>to</v></c></row><row><c r="A2"><v>1</v></c><c r="XFE2"><v>2</v></c></row>')
    with pytest.raises(OutlookError, match="holds more than this tool reads"):
        extract.table(path)


def test_an_excel_list_beside_more_sheets_than_are_read(tmp_path):
    """Only the first sheet is the list, and all of that was read."""
    sheets = "".join(f'<sheet name="S{i}" sheetId="{i}" r:id="rId1"/>' for i in range(1, 1003))
    path = workbook(tmp_path / "m.xlsx", '<row><c t="str"><v>to</v></c></row><row><c t="str"><v>a@x.com</v></c></row>',
                    **{"xl/workbook.xml": f"<workbook {S} {R}><sheets>{sheets}</sheets></workbook>"})
    assert extract.table(path) == [{"to": "a@x.com"}]
    got = extract.read(path)
    assert len(got["sheets"]) == 1000 and "not complete" in got["note"]


def test_powerpoint_a_slide_that_is_not_there(tmp_path, monkeypatch):
    path = pptx(tmp_path / "a.pptx")
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"].replace("<p:sldIdLst>", '<p:sldIdLst><p:sldId id="255" r:id="rId9"/>')
    make_zip(path, parts)
    read, asked = extract._rels, []
    monkeypatch.setattr(extract, "_rels", lambda z, part: asked.append(part) or read(z, part))
    got = extract.read(path)
    assert got["slides"] == 2 and "--- slide 2 ---\nPlan for 2027" in got["text"] and "note" not in got and asked.count("") == 0


def test_powerpoint_text_once_and_notes_by_full_path(tmp_path):
    with zipfile.ZipFile(pptx(tmp_path / "p.pptx")) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    sp = "<p:sp><p:txBody><a:p><a:r><a:t>x = 5</a:t></a:r></a:p></p:txBody></p:sp>"
    parts["ppt/slides/slide1.xml"] = (f'<p:sld {P} {A} {mc}><mc:AlternateContent><mc:Choice Requires="a14">{sp}</mc:Choice>'
                                      f"<mc:Fallback>{sp}</mc:Fallback></mc:AlternateContent></p:sld>")
    parts["ppt/slides/_rels/slide1.xml.rels"] = RELS.format(rel("rId1", "/ppt/notesSlides/notesSlide1.xml", "relationships/notesSlide"))
    got = extract.read(make_zip(tmp_path / "p.pptx", parts))
    assert got["text"] == "--- slide 1 ---\nx = 5\nNotes: Say the budget first."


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


def test_text_in_a_windows_code_page(tmp_path, monkeypatch):
    from ms_outlook_mcp import extract as x
    monkeypatch.setattr(x, "_own_page", lambda: 0)
    for text, page in (("שם;סכום\nדנה כהן;1,200\n", "cp1255"), ("Total: 5 שקלים לפני 25/12 עם מע\"מ", "cp1255"),
                       ("Müller,Straße,naïve,à côté", "cp1252"), ("Señor Peña, año", "cp1252"), ("“quote” – 5 €", "cp1252")):
        (tmp_path / "a.csv").write_bytes(text.encode(page))
        assert x.read(str(tmp_path / "a.csv"))["text"] == text
    (tmp_path / "a.html").write_bytes('<meta charset="windows-1251"><p>Привет</p>'.encode("cp1251"))
    assert x.read(str(tmp_path / "a.html"))["text"] == "Привет"
    (tmp_path / "b.html").write_bytes('<meta charset="iso-8859-8-i"><p>שלום לכם</p>'.encode("iso8859_8"))
    assert x.read(str(tmp_path / "b.html"))["text"] == "שלום לכם"
    (tmp_path / "d.html").write_bytes('<meta charset="koi8-r"><p>Привет</p>'.encode("koi8_r"))
    assert x.read(str(tmp_path / "d.html"))["text"] == "Привет"
    for name, page, text in (("gb2312", "gb18030", "朱镕基 €5"), ("shift_jis", "cp932", "髙島屋 ①"), ("euc-kr", "cp949", "똠방각하"),
                             ("latin-1", "cp1252", "“5 €”"), ("big5", "cp950", "€5 台北"), ("iso-8859-9", "cp1254", "“İş”")):
        (tmp_path / "w.html").write_bytes(f'<meta charset="{name}"><p>{text}</p>'.encode(page))
        assert x.read(str(tmp_path / "w.html"))["text"] == text
    (tmp_path / "k.html").write_bytes('<meta charset="ks_c_5601-1987"><p>한국어</p>'.encode("cp949"))
    assert x.read(str(tmp_path / "k.html"))["text"] == "한국어"
    (tmp_path / "s.html").write_bytes('<meta charset="x-sjis"><p>日本</p>'.encode("cp932"))
    assert x.read(str(tmp_path / "s.html"))["text"] == "日本"
    (tmp_path / "e.html").write_bytes('<meta charset="iso-8859-1"><p>“5 €”</p>'.encode("cp1252"))
    assert x.read(str(tmp_path / "e.html"))["text"] == "“5 €”"
    (tmp_path / "f.html").write_bytes('<script>charset=unicode_escape</script><p>“5 €”</p>'.encode("cp1252"))
    assert x.read(str(tmp_path / "f.html"))["text"].strip() == "“5 €”"
    monkeypatch.setattr(x, "_own_page", lambda: 1251)
    for text, page in (("Имя;Город\nАнна;Москва, Excel", "cp1251"), ("Müller,Straße", "cp1252"), ("Name,Año\nPeña,3", "cp1252")):
        (tmp_path / "r.csv").write_bytes(text.encode(page))
        assert x.read(str(tmp_path / "r.csv"))["text"] == text
    for own, texts in {932: ["名前,東京 テスト", "Excelの名前,A社", "A社,B社,C社", "Name,テスト\nA,データ", "ﾃｽﾄ,A"],
                       936: ["姓名,城市\n王伟,北京 Excel", "A组,B组,C组"], 950: ["姓名,城市\n王偉,台北", "A組,B組", "a台,b名,c一"],
                       949: ["이름,도시\n김민수,서울", "A팀,B팀"], 1253: ["Όνομα,Αθήνα"], 1256: ["الاسم,القاهرة"], 874: ["ชื่อ,กรุงเทพ"]}.items():
        monkeypatch.setattr(x, "_own_page", lambda own=own: own)
        for text, page in [(t, f"cp{own}") for t in texts] + [("Año,España", "cp1252"), ("Müller,Straße\nJosé,à côté", "cp1252"), ("São Paulo,João,ação", "cp1252"), ("coração,créée", "cp1252"),
                    ("Pen;5 €\nInk;£7", "cp1252"), ("Müller;5 €\nSchmidt;10 €\nMeier;7 €", "cp1252"), ("08:00;21.5 °C\n09:00;22 °C", "cp1252"),
                    ("Room;20 m²\nHall;35 m²", "cp1252")]:
            (tmp_path / "j.csv").write_bytes(text.encode(page))
            assert x.read(str(tmp_path / "j.csv"))["text"] == text, own
    monkeypatch.setattr(x, "_own_page", lambda: 1250)
    (tmp_path / "p.csv").write_bytes("Imię;Łódź".encode("cp1250"))
    assert x.read(str(tmp_path / "p.csv"))["text"] == "Imię;Łódź"
    monkeypatch.setattr(x, "_own_page", lambda: 0)
    (tmp_path / "c.html").write_bytes('<meta charset="utf-8"><p>שלום לכם</p>'.encode("cp1255"))  # not what it says
    assert x.read(str(tmp_path / "c.html"))["text"] == "שלום לכם"


def test_excel_dates_times_and_percentages(tmp_path):
    from ms_outlook_mcp.extract import _number, _shown_as
    for code, shown in (("General", ""), ("#,##0.00", ""), ("0.0%", "percent"), ("dd/mm/yyyy", "date"), ("mmmm", "date"),
                        ("[$-40D]d mmmm yyyy;@", "date"), ("h:mm AM/PM", "time"), ("dd/mm/yy hh:mm", "date time"),
                        ("mm:ss", "minutes"), ("h:mm:ss", "time"), ("[h]:mm", "elapsed"), ("[mm]:ss", "elapsed minutes"), ("[ss]", "elapsed seconds"), ("#,##0 usd", ""), ("0.0 km", ""), ("mm:ss.0", "minutes"), ('0 "days"', ""), ("[Red]-0", ""), ('"a;b" dd/mm/yyyy', "date"), ('[<=0]"n/a";dd/mm/yyyy', "date"), ("#,##0\\ \\d", ""),
                        ('_("$"* #,##0_)', "")):
        assert _shown_as(code) == shown, code
    for text, shown, out in (("46381", "date", "2026-12-25"), ("46381.604166666664", "date time", "2026-12-25 14:30"),
                             ("0.60416666666666663", "time", "14:30"), ("46381.604166666664", "time", "14:30"),
                             ("1.5", "elapsed", "36:00"), ("0.125", "percent", "12.5%"), ("0.07", "percent", "7%"),
                             ("1", "date", "1900-01-01"), ("46381", "", "46381"), ("-3", "date", "-3"), ("9e9", "date", "9e9")):
        assert _number(text, shown, False) == out
    assert _number(str(200 / 86400), "minutes", False) == "03:20" and _number(str(3800 / 86400), "minutes", False) == "01:03:20"
    assert _number("0.5", "date time", False) == "12:00" and _number("0.5", "date", False) == "0.5" and _number("0.5", "elapsed seconds", False) == "43200" and _number("0", "time", False) == "00:00"
    assert _number("0.0625", "elapsed minutes", False) == "90:00" and _number("46381.999999", "date", False) == "2026-12-25"
    assert _number("nan", "date", False) == "nan" and _number("inf", "percent", False) == "inf"
    assert all(_number("1e308", k, False) == "1e308" for k in ("date", "time", "elapsed", "minutes", "percent", ""))
    assert _number("250000000000", "", False) == "250000000000"
    assert _number("44919", "date", True) == "2026-12-25"
    path = xlsx(tmp_path / "d.xlsx")
    styles = (f'<styleSheet {S}><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy hh:mm"/></numFmts>'
              '<cellStyleXfs count="1"><xf numFmtId="9"/></cellStyleXfs>'
              '<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="10"/></cellXfs>'
              '<dxfs count="1"><dxf><numFmt numFmtId="14" formatCode="0.00%"/></dxf></dxfs></styleSheet>')
    sheet = (f'<worksheet {S}><sheetData><row r="1"><c r="A1" s="1"><v>46381</v></c><c r="B1" s="2"><v>46381.75</v></c>'
             '<c r="C1" s="3"><v>0.5</v></c><c r="D1"><v>46381</v></c><c r="E1" s="0" t="str"><v>x</v></c></row></sheetData></worksheet>')
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode() for n in z.namelist()}
    make_zip(path, {**parts, "xl/styles.xml": styles, "xl/worksheets/sheet1.xml": sheet})
    assert "2026-12-25\t2026-12-25 18:00\t50%\t46381\tx" in extract.read(path)["text"]


def test_html_and_rtf(tmp_path):
    (tmp_path / "a.html").write_text(
        "<html><head><style>p{}</style><title>t</title></head><body><p>One&nbsp;two</p>"
        "<table><tr><td>a</td><td>b</td></tr></table><script>x()</script></body></html>")
    assert extract.read(str(tmp_path / "a.html"))["text"] == "One two\na\tb"
    (tmp_path / "a.rtf").write_text(
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red0\green0\blue0;}"
        r"\f0 Hello \b world\b0\par caf\'e9 \uc1\u1513?\u1500?\par{\*\generator x}end\{\}}")
    assert extract.read(str(tmp_path / "a.rtf"))["text"] == "Hello world\ncafé של\nend{}"


@pytest.mark.parametrize("hidden", ["<noscript>Enable it</noscript>", "<xml><w:View>Normal</w:View></xml>", "<template>x</template>", "<noscript>never ended",
                                    "<template><html><BODY><p>page</p></body></html></template>", "<noscript><body>x</body></noscript>",
                                    "<noscript>a</noscript><noscript>never ended", "<TEMPLATE><body>x</TEMPLATE>",
                                    "<xml><template>x<body>y</template></xml>"])
def test_html_what_a_reader_never_sees(hidden):
    assert extract.html_text(f"<html><head>{hidden}</head><body><p>Hi</p></body></html>") == "Hi"


@pytest.mark.parametrize("head", ["<head><title>t</title>", "<head><meta charset=utf-8><style>p{}</style>", "<title>t</title>", "<head/>"])
def test_html_whose_head_has_no_end(tmp_path, head):
    (tmp_path / "a.html").write_text(f"<html>{head}<body><p>Hello</p>there</body></html>")
    assert extract.read(str(tmp_path / "a.html"))["text"] == "Hello\nthere"


def test_html_what_is_left_open_in_the_head_hides_nothing_when_the_body_has_one_too():
    assert extract.html_text("<head><xml><body>a<xml>hidden</xml> b<template><p>c</p></template></body>") == "a b"
    # what is no such element: a longer name, a comment, a script's text
    for other in ("<template-card>b</template-card>", "<xml:x>b</xml:x>", "<!-- </xml> -->b", "<script>'</xml>'</script>b", "<p title='</xml>'>b</p>"):
        assert extract.html_text(f"<head><xml><body>a {other}</body>").split() == ["a", "b"]


def test_html_an_end_that_ends_nothing():
    assert extract.html_text("<p>a</template></xml> b</p>") == "a b"
    assert extract.html_text("<head><xml><template>x</xml>x</template></head><body>a</body>") == "a"
    assert extract.html_text("<body><template>x</noscript>x</template>a</body>") == "a"
    assert extract.html_text("<body><xml><template>x</xml>x</template>a</body>") == "a"


FONTS = r"{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset177 Arial (Hebrew);}{\f2\fcharset128 MS Gothic;}{\f3\fnil Arial;}}"


@pytest.mark.parametrize("body, text", [
    (r"5\endash 10%\emdash \bullet  \lquote a\rquote  \ldblquote b\rdblquote  c\~d\_e f\-g", "5–10%—• ‘a’ “b” c d-e fg"),
    (r"5\'9610% \'93b\'94 5 \'80", "5–10% “b” 5 €"),
    (r"\uc1 5\u8211\endash 10 5\u8211\'9610 5\u8211-10", "5–10 5–10 5–10"),  # an old program's sign after each \u
    # an emoji is two \u, with the signs for old programs or without
    (r"\uc1 hi \u-10179?\u-8704? end", "hi 😀 end"), (r"\uc0 hi \u55357 \u56832  end", "hi 😀 end"), (r"half \u-10179?.", "half \ufffd."),
    (r"{\uc1\u1513}abc", "שabc"),  # the group's end ends what stands for \u
    # signs in the font's code page, or the document's
    (r"\f1 \'f9\'ec\'e5\'ed\f0  caf\'e9", "שלום café"), (r"{\f1 \'f9\'ec}caf\'e9", "שלcafé"), (r"\f3 \'f9\'ec\'e5\'ed", "שלום"),
    (r"\f1\u-2503?\uc2\u1500\'ec\'ec", "\uf639ל"),
    # two bytes, the second one written as the letter it is, or "\"
    (r"\f2 \'93\'fa\'96\'7b \'83e\'83X\'83g \'83\\", "日本 テスト ソ"), ("\\f2 \\'93\r\n\\'fa", "日"), (r"\f2\uc2\u26085\'93\'faabc", "日abc"),
    # tracked changes, headers, text boxes, nested tables
    (r"a{\deleted gone}{\deleted0 b}{\headerl top}{\headerr top}", "ab"),
    (r"a{\deleted x\u233?\par\deleted0  b} c\deleted x\deleted0  d\deleted x{\b x}\plain  e", "a b c d e"),
    (r"a{\shp{\*\shpinst\shpleft0{\sp{\sn x}{\sv 1}}{\shptxt \par box}}{\shprslt{\*\do box}}}{\header{\*\shpinst{\shptxt top}}}", "a\nbox"),
    (r"a\nestcell b\cell c\page d", "a\tb\tc\nd"),
    (r"a\nestcell b\nestcell{\*\nesttableprops\trowd\nestrow}{\nonesttables\par }c\nestcell\nestrow d", "a\tb\nc\nd"),
    (r"a{\deleted b\nestrow c}{\pict\nestrow}d", "ad"),
])
def test_rtf_signs(tmp_path, body, text):
    (tmp_path / "a.rtf").write_text(r"{\rtf1\ansi\ansicpg1255\deff0" + FONTS + body + "}", newline="")
    got = extract.read(str(tmp_path / "a.rtf"))["text"]
    assert got == text and got.encode()


@pytest.mark.parametrize("head, sign, text", [
    (r"\ansi\ansicpg10000", "8e", "é"), (r"\mac", "8e", "é"), (r"\ansi\ansicpg10007", "80", "А"), (r"\pc", "9b", "¢"), (r"\pca", "9b", "ø"),
    (r"\ansi\ansicpg99999", "e9", "é"), (r"\ansi\ansicpg10005", "f9", "ש"),
])
def test_rtf_from_a_mac_or_dos(tmp_path, head, sign, text):
    (tmp_path / "a.rtf").write_text(rf"{{\rtf1{head} x\'{sign}}}")
    assert extract.read(str(tmp_path / "a.rtf"))["text"] == "x" + text


@pytest.mark.parametrize("charset, page", [("iso-8859-8-i", "cp1255"), ("ISO-8859-8-E", "cp1255"), ("windows-1255", "cp1255"),
                                           ("utf-8", "utf-8"), ("x-made-up", "cp1255"), ("utf-8", "cp1255"), ("us-ascii", "cp1255")])
@pytest.mark.parametrize("kind", ["plain", "html"])
def test_eml_in_the_charsets_hebrew_mail_uses(tmp_path, charset, page, kind):
    from base64 import b64encode
    word = lambda t: b"=?iso-8859-8-i?B?" + b64encode(t.encode("cp1255")) + b"?="  # noqa: E731
    text = "שלום דנה, הדוח מצורף – מחר ב-10:00"
    (tmp_path / "m.eml").write_bytes(
        b"From: " + word("דנה לוי") + b" <dana@x.com>\r\nSubject: " + word("דוח שבועי") + b"\r\nMIME-Version: 1.0\r\n"
        b"Content-Type: text/" + kind.encode() + b"; charset=\"" + charset.encode() + b"\"\r\nContent-Transfer-Encoding: base64\r\n\r\n"
        + b64encode((text if kind == "plain" else f"<p>{text}</p>").encode(page)))
    read = extract.read(str(tmp_path / "m.eml"))["text"]
    assert read == f"From: דנה לוי <dana@x.com>\nSubject: דוח שבועי\n\n{text}"


def mail(charset, body, head=b""):
    from base64 import encodebytes
    return (head + b"MIME-Version: 1.0\nContent-Type: text/plain" + (b"; charset=" + charset.encode() if charset else b"")
            + b"\nContent-Transfer-Encoding: base64\n\n" + encodebytes(body))


@pytest.mark.parametrize("charset, body, text", [
    ("utf-8", "שלום דנה, הדוח".encode() + b"\x92 ok", "שלום דנה, הדוח\ufffd ok"),                 # one damaged byte
    ("utf-8", "東京の会議".encode()[:-1], "東京の会\ufffd"),
    ("utf-8", "a real \ufffd here".encode(), "a real \ufffd here"),
    ("utf-16le", "a real \ufffd here".encode("utf-16-le"), "a real \ufffd here"),
    ("utf-8", "André Müller".encode("cp1252"), "André Müller"),                                  # all damaged: another charset
    ("gb2312", "朱镕基先生".encode("gbk"), "朱镕基先生"), ("shift_jis", "会議①".encode("cp932"), "会議①"),  # the wider page
    ("x-sjis", "会議①".encode("cp932"), "会議①"), ("ks_c_5601-1987", "회의 뷁".encode("cp949"), "회의 뷁"),
    ("windows-874", "ประชุม".encode("cp874"), "ประชุม"), ("big5", "會議".encode("big5") + b"\xff", "會議\ufffd"),
    ("iso-2022-jp", "会議です".encode("iso-2022-jp"), "会議です"), ("iso-8859-1", "5 € – “x”".encode("cp1252"), "5 € – “x”"),
    ("iso-8859-8", "מחר \u2013 כן".encode("cp1255"), "מחר \u2013 כן"),
    ("", "שלום לכולם".encode("cp1255"), "שלום לכולם"), ("", b"plain", "plain"), ("utf-8", b"", ""), ("x-made-up", b"", ""),
])
def test_eml_text_is_damaged_no_further(tmp_path, charset, body, text):
    (tmp_path / "m.eml").write_bytes(mail(charset, body))
    assert extract.read(str(tmp_path / "m.eml"))["text"] == "\n\n" + text


@pytest.mark.parametrize("subject, text", [
    ("=?iso-8859-8-i?Q?=E3=E5=E7_=96_1?=", "דוח \u2013 1"), ("=?ISO-8859-8?q?=E3=E5=E7?=", "דוח"), ("=?x-made-up?B?4+Xn?=", "דוח"),
    ("=?gb2312?B?" + "1uzpRrv5" + "?=", "朱镕基"), ("=?utf-8?B?15PXldeX?= x", "דוח x"), ("Re: x*=ISO-8859-1''y", "Re: x*=ISO-8859-1''y"), ("=?x-made-up?B?!?=", None), ("=?hex?B?4+Xn?=", "דוח"), ("plain =?", "plain =?"),
])
def test_eml_headers_in_charsets_python_may_not_know(tmp_path, subject, text):
    (tmp_path / "m.eml").write_bytes(mail("utf-8", b"x", b"Subject: " + subject.encode() + b"\n"))
    read = extract.read(str(tmp_path / "m.eml"))["text"]
    assert text is None or read == f"Subject: {text}\n\nx"


def test_eml_only_headers_are_read_for_charsets(tmp_path):
    text = "A subject looks so: =?iso-8859-8-i?B?4+Xn?=, a name so: filename*=iso-8859-8-i''%E3.pdf"
    (tmp_path / "m.eml").write_bytes(b"Subject: =?iso-8859-8-i?B?4+Xn?=\nMIME-Version: 1.0\nContent-Type: text/plain; charset=utf-8\n\n" + text.encode())
    assert extract.read(str(tmp_path / "m.eml"))["text"] == "Subject: דוח\n\n" + text


@pytest.mark.parametrize("name", ["hex", "rot13", "undefined", "idna", "no-such", "unicode-escape", "raw_unicode_escape", "punycode"])
def test_eml_in_a_charset_that_is_none(tmp_path, name):
    (tmp_path / "m.eml").write_bytes(mail(name, "שלום לכולם".encode("cp1255")))
    assert extract.read(str(tmp_path / "m.eml"))["text"] == "\n\nשלום לכולם"


def test_eml_attachment_names_in_hebrew(tmp_path):
    part = "--b\nContent-Type: application/pdf\nContent-Disposition: attachment; {}\n\nx\n"
    (tmp_path / "m.eml").write_bytes(("Subject: x\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=b\n\n"
                                      "--b\nContent-Type: text/plain\n\nhi\n" + part.format("filename*=iso-8859-8-i''%E3%E5%E7.pdf")
                                      + part.format("\n filename*0*=iso-8859-8-i''%E3%E5;\n filename*1*=%E7.pdf") + part.format("filename=\"=?iso-8859-8-i?B?4+Xn?=.pdf\"") + "--b--\n").encode())
    assert "Attachments: דוח.pdf, דוח.pdf, דוח.pdf" in extract.read(str(tmp_path / "m.eml"))["text"]


@pytest.mark.parametrize("text", ["Regards, Dana", "בברכה, דנה", "よろしく お願いします。\r\n", "山田太郎 東京都千代田区丸の内 一丁目", "Grüße, Jörg"])
@pytest.mark.parametrize("way", ["utf-16-le", "utf-16-be"])
def test_utf16_without_its_mark(text, way):
    assert extract.decode(text.encode(way)) == text


@pytest.mark.parametrize("data, text", [(b"", ""), (b"a\0b, then much more plain text", "a\0b, then much more plain text"), (b"\xff\xfe", ""),
                                        # a stray zero does not make a file UTF-16
                                        (b"Caf\xe9\0 menu list\0", "Café\0 menu list\0"), (b"a\0\0\0b\0\0\0", "a\0\0\0b\0\0\0"),
                                        # nor do fields filled up with zeros
                                        ("André".encode("cp1252").ljust(20, b"\0") + "Zoë".encode("cp1252").ljust(21, b"\0"), "André".ljust(20, "\0") + "Zoë".ljust(21, "\0")),
                                        (b"Soup of the day\0\0 and Cr\xe8me br\xfbl\xe9e", "Soup of the day\0\0 and Crème brûlée"),
                                        ("שלום\0 לכולם".encode("cp1255"), "שלום\0 לכולם"), ("Hi, Dana\0".encode("utf-16-le"), "Hi, Dana\0"), ("Hi, Dana!".encode("utf-16-le")[:-1], "Hi, Dana")])
def test_decode_odd_files(data, text):
    assert extract.decode(data) == text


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
    # By what is in it, not by its name; a model refuses a picture of another type than it is told.
    for data, format in ((b"\xff\xd8\xff\xe0xx", "jpeg"), (b"GIF89a", "gif"), (b"RIFF\1\0\0\0WEBPVP8 ", "webp"), (b"\x89PNG\r\n\x1a\n", "png")):
        for name in ("a.png", "a.jpg", "a.gif", "a.webp"):
            (tmp_path / name).write_bytes(data)
            assert extract.read(str(tmp_path / name)).format == format
    for data in (b"", b"<html>", b"BM6\0", b"RIFF\1\0\0\0WAVE"):
        (tmp_path / "a.png").write_bytes(data)
        with pytest.raises(OutlookError, match="not a PNG, JPEG, GIF or WebP"):
            extract.read(str(tmp_path / "a.png"))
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


def test_a_damaged_office_file_is_said_to_be_damaged(tmp_path):
    """It said "Outlook reported: ParseError"; Outlook had no part in it."""
    path = tmp_path / "a.docx"
    docx(path)
    good = path.read_bytes()

    def broken(old, new):
        path.write_bytes(good)
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        parts["word/document.xml"] = parts["word/document.xml"].replace(old, new)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)
    broken(b"</w:document>", b"")
    cases = [path.read_bytes()]
    broken(b"", b"")
    with zipfile.ZipFile(path) as z:
        at = z.getinfo("word/document.xml").header_offset + 30 + len("word/document.xml")
    whole = path.read_bytes()
    cases.append(whole[:at + 5] + b"\xff" * 20 + whole[at + 25:])
    for data in cases:
        path.write_bytes(data)
        with pytest.raises(OutlookError, match="file is damaged.*outlook_save_attachment"):
            extract.read(str(path))
    path.write_bytes(whole)
    assert extract.read(str(path))["kind"] == "word"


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
