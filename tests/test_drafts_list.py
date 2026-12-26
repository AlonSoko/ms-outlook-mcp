"""outlook_create_drafts without Outlook: placeholders, lists, checks."""

from __future__ import annotations

import zipfile

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call


class Drafts:
    def __init__(self):
        self.made = []

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def create_draft(self, p):
        if "fail" in p.to[0]:
            raise RuntimeError("boom")
        self.made.append(p)
        return {"id": str(len(self.made)), "to": [f"Found <{x}>" for x in p.to], "cc": [f"Found <{x}>" for x in p.cc], "unresolved": []}

    def writes_for(self, who, account):
        if account == "typo":
            raise OutlookError("No account named 'typo'. Accounts: 'ana@x.com'")
        return {"from": "Ana <ana@x.com>"}


@pytest.fixture
def box():
    b = Drafts()
    be.use(b, Worker(budget=2, queue_wait=2))
    yield b
    be.worker().stop()


ROWS = [{"to": "ana@x.com", "Name": "Ana", "Amount": "120"},
        {"to": "ben@x.com; dan@x.com", "Name": "Ben & Co", "Amount": "90"}]


def test_fills_each_draft(box):
    out = call("outlook_create_drafts", {"subject": "Invoice for {{name}}", "rows": ROWS,
                                          "body": "Hi {{ Name }},\n\nYou owe {{AMOUNT}}.", "cc": ["boss@x.com"]})
    assert out["made"] == 2 and [d["id"] for d in out["drafts"]] == ["1", "2"]
    # whom Outlook found for each, and whom they are from
    assert out["drafts"][1]["to"] == ["Found <ben@x.com>", "Found <dan@x.com>"] and out["from"] == "Ana <ana@x.com>"
    assert out["cc"] == ["Found <boss@x.com>"] and "cc" not in out["drafts"][0]  # the same for all, so said once
    a, b = box.made
    assert a.subject == "Invoice for Ana" and a.body == "Hi Ana,\n\nYou owe 120." and a.cc == ["boss@x.com"]
    assert b.to == ["ben@x.com", "dan@x.com"] and b.body.startswith("Hi Ben & Co,")


def test_html_values_are_escaped(box):
    call("outlook_create_drafts", {"subject": "{{Name}}", "body": "<p>{{Name}}</p>", "body_format": "html", "rows": ROWS})
    assert box.made[1].body == "<p>Ben &amp; Co</p>" and box.made[1].subject == "Ben & Co"


def test_preview_makes_nothing(box):
    out = call("outlook_create_drafts", {"subject": "x", "body": "{{Name}}", "rows": ROWS * 2, "preview": True})
    assert box.made == [] and len(out["preview"]) == 3 and out["rows"] == 4
    assert out["preview"][0] == {"row": 1, "to": ["ana@x.com"], "subject": "x", "body": "Ana"}


@pytest.mark.parametrize("preview", [True, False])
def test_the_shared_cc_is_checked_and_split_before_the_first_draft(box, preview):
    with pytest.raises(ValueError, match="an entry is empty"):
        call("outlook_create_drafts", {"subject": "s", "body": "b", "rows": ROWS, "cc": ["boss@x.com", " "], "preview": preview})
    assert box.made == []
    call("outlook_create_drafts", {"subject": "s", "body": "b", "rows": ROWS, "cc": ["boss@x.com; dan@x.com"]})
    assert [d.cc for d in box.made] == [["boss@x.com", "dan@x.com"]] * 2


def test_everything_is_checked_first(box, tmp_path):
    for args, words in (
        ({"body": "{{Nmae}}"}, r"No column for \{\{nmae\}\}.*Amount, Name, to"),
        ({"body": "x", "to_column": "email"}, "No column 'email'"),
        ({"body": "x", "rows": ROWS + [{"to": "", "Name": "C"}]}, "row 3: no recipient"),
        ({"body": "x", "rows": [{"to": "a@x", "attachments": "/no/such.pdf"}]}, "row 1: '/no/such.pdf'"),
        ({"body": "x", "rows": []}, "one of them"),
    ):
        with pytest.raises(OutlookError, match=words):
            call("outlook_create_drafts", {"subject": "s", "rows": ROWS, **args})
    assert box.made == []


def test_empty_values_and_failed_rows(box):
    rows = [{"to": "a@x", "Name": ""}, {"to": "fail@x", "Name": "F"}, {"to": "c@x", "Name": "C"}]
    out = call("outlook_create_drafts", {"subject": "s", "body": "Hi {{Name}}", "rows": rows})
    assert out["empty_values"] == [{"row": 1, "empty": ["name"]}]
    assert out["made"] == 2 and out["failed"] == [{"row": 2, "error": "Outlook reported: RuntimeError: boom"}]


def test_a_comma_in_a_name_does_not_make_two_recipients():
    from ms_outlook_mcp.tools import _addresses
    assert _addresses("Cohen, Ben <ben@x.com>") == ["Cohen, Ben <ben@x.com>"]
    assert _addresses('"Cohen, Ben" <ben@x.com>, dan@x.com ,Ruiz, Ana <ana@x.com>;') == \
        ['"Cohen, Ben" <ben@x.com>', "dan@x.com", "Ruiz, Ana <ana@x.com>"]
    assert _addresses("a@x.com,b@x.com; c@x.com") == ["a@x.com", "b@x.com", "c@x.com"]
    assert _addresses("Ana Ruiz; Ben Cohen") == ["Ana Ruiz", "Ben Cohen"]
    assert _addresses("Garcia Lopez, Ana Maria <ana@x.com>, Dan Levi") == ["Garcia Lopez, Ana Maria <ana@x.com>", "Dan Levi"]
    assert _addresses("Garcia Lopez, Ana Maria") == ["Garcia Lopez, Ana Maria"]
    assert _addresses("Ana Ruiz, ben@x.com") == ["Ana Ruiz", "ben@x.com"]
    assert _addresses('"Garcia Lopez, Ana Maria" <ana@x.com>') == ['"Garcia Lopez, Ana Maria" <ana@x.com>']
    assert _addresses("Cohen, Ben") == ["Cohen, Ben"] and _addresses(" ; ") == []
    assert _addresses("Cohen@Work, Ben <ben@x.com>, dan@x.com") == ["Cohen@Work, Ben <ben@x.com>", "dan@x.com"]
    assert _addresses("Ana <ana@server>, Dan Levi, ben@server") == ["Ana <ana@server>", "Dan Levi", "ben@server"]


@pytest.mark.parametrize("preview", [True, False])
def test_names_with_a_comma_are_pointed_out(box, preview):
    out = call("outlook_create_drafts", {"subject": "s", "body": "b", "preview": preview,
                                          "rows": [{"to": "dan@x.com"}, {"to": "Ana, Ben; Cohen, Ben <ben@x.com>"}]})
    assert out["taken_as_one_person"] == [{"row": 2, "to": "Ana, Ben"}] and "';'" in out["taken_as_one_person_note"]
    out = call("outlook_create_drafts", {"subject": "s", "body": "b", "preview": preview, "rows": [{"to": "dan@x.com"}]})
    assert "taken_as_one_person" not in out


def test_csv_and_excel_lists(box, tmp_path):
    (tmp_path / "l.csv").write_text("Email;First name\nana@x.com;Ana\n;\nben@x.com;Ben\n", encoding="utf-8")
    out = call("outlook_create_drafts", {"subject": "s", "body": "Hi {{first name}}", "to_column": "Email",
                                          "list_file": str(tmp_path / "l.csv")})
    assert out["made"] == 2 and [d.body for d in box.made] == ["Hi Ana", "Hi Ben"]
    S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    with zipfile.ZipFile(tmp_path / "l.xlsx", "w") as z:
        z.writestr("xl/workbook.xml", f'<workbook {S} {R}><sheets><sheet name="A" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="x" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet {S}><sheetData>'
                   '<row r="1"><c r="A1" t="inlineStr"><is><t>to</t></is></c><c r="B1" t="inlineStr"><is><t>n</t></is></c></row>'
                   '<row r="2"><c r="A2" t="inlineStr"><is><t>d@x</t></is></c><c r="B2"><v>7</v></c></row>'
                   '</sheetData></worksheet>')
    out = call("outlook_create_drafts", {"subject": "{{n}}", "body": "x", "list_file": str(tmp_path / "l.xlsx")})
    assert out["made"] == 1 and box.made[-1].subject == "7" and box.made[-1].to == ["d@x"]
    (tmp_path / "l.pdf").write_text("x")
    with pytest.raises(OutlookError, match="CSV file or an Excel"):
        call("outlook_create_drafts", {"subject": "s", "body": "x", "list_file": str(tmp_path / "l.pdf")})


def test_whole_names_before_an_address_are_pointed_out():
    from ms_outlook_mcp.tools import _maybe_several
    assert _maybe_several("Dana Levi, Ben Cohen <ben@example.com>") and _maybe_several("Ana, Dana, Ben <ben@example.com>")
    assert not any(map(_maybe_several, ["Cohen, Ben <ben@example.com>", "Ben Cohen <ben@example.com>", "ben@example.com", "Ben",
                                        '"Dana Levi, Ben Cohen" <ben@example.com>']))


@pytest.mark.parametrize("text, expected", [
    # An apostrophe is a letter: rows between two of them stay apart.
    ("name,to\n'Ana,ana@x.com\nBen,ben@x.com\nO'Brien,ob@x.com\n", [("'Ana", "ana@x.com"), ("Ben", "ben@x.com"), ("O'Brien", "ob@x.com")]),
    ("name;to\n'שרה;s@x.com\nג'ורג';g@x.com\nצ'רלי;c@x.com\n", [("'שרה", "s@x.com"), ("ג'ורג'", "g@x.com"), ("צ'רלי", "c@x.com")]),
    ('name,to\n"Cohen, Ben",ben@x.com\n"Ana ""Annie"" Ruiz",ana@x.com\n', [("Cohen, Ben", "ben@x.com"), ('Ana "Annie" Ruiz', "ana@x.com")]),
    ('name, to\n"Cohen, Ben", ben@x.com\n', [("Cohen, Ben", "ben@x.com")]),
    ('name,to\nד"ר כהן,k@x.com\n', [('ד"ר כהן', "k@x.com")]),
    ("name\tto\nCohen, Ben\tben@x.com\nRuiz, Ana\tana@x.com\n", [("Cohen, Ben", "ben@x.com"), ("Ruiz, Ana", "ana@x.com")]),
    ("name;to\nCohen, Ben;ben@x.com\nRuiz, Ana;ana@x.com;\n", [("Cohen, Ben", "ben@x.com"), ("Ruiz, Ana", "ana@x.com")]),
    # Column names with another separator in them.
    ('name;to\nx;y\n', [("x", "y")]),
    ('name;to;Betrag (EUR, netto)\nHans;h@x.de;1,50\nEva;e@x.de;2,75\n', [("Hans", "h@x.de"), ("Eva", "e@x.de")]),
    ('name,to,Cc; Bcc\nDana,d@x.com,a@x.com; b@x.com\nBen,b@x.com,c@x.com; e@x.com\n', [("Dana", "d@x.com"), ("Ben", "b@x.com")]),
    ("name;to\n1,5;ben@x.com\n2,5;ana@x.com\n", [("1,5", "ben@x.com"), ("2,5", "ana@x.com")]),
])
def test_rows_of_a_csv(tmp_path, text, expected):
    from ms_outlook_mcp.extract import table
    (tmp_path / "l.csv").write_text(text, encoding="utf-8")
    assert [(r["name"], r["to"]) for r in table(str(tmp_path / "l.csv"))] == expected


def test_a_csv_with_one_column(tmp_path):
    from ms_outlook_mcp.extract import table
    (tmp_path / "l.csv").write_text('to\nana@x.com\nCohen; Ben\nLevi, Dana\n"Ruiz, Ana"\n', encoding="utf-8")
    assert [r["to"] for r in table(str(tmp_path / "l.csv"))] == ["ana@x.com", "Cohen; Ben", "Levi, Dana", "Ruiz, Ana"]


def test_a_semicolon_in_a_column_name_and_in_the_values(tmp_path):
    from ms_outlook_mcp.extract import table
    (tmp_path / "l.csv").write_text("Name,Note; Remark\nDana,ok; fine\nBen,no; thanks\n", encoding="utf-8")
    assert table(str(tmp_path / "l.csv"))[0] == {"Name": "Dana", "Note; Remark": "ok; fine"}


@pytest.mark.parametrize("sep", [";", "\t"])
def test_a_comma_in_a_column_name_does_not_split_the_list(tmp_path, sep):
    from ms_outlook_mcp.extract import table
    p = tmp_path / "l.csv"
    for cell in ("hans@x.de", '"hans@x.de; h@x.de"'):
        p.write_text(f"Name (Nachname, Vorname){sep}to\nM\u00fcller, Hans{sep}{cell}\nSchmidt, Eva{sep}eva@x.de\n", encoding="utf-8")
        assert table(str(p)) == [{"Name (Nachname, Vorname)": "M\u00fcller, Hans", "to": cell.strip('"')}, {"Name (Nachname, Vorname)": "Schmidt, Eva", "to": "eva@x.de"}]


def test_trying_another_separator_does_not_fail_a_good_list(tmp_path):
    from ms_outlook_mcp.extract import table
    p = tmp_path / "l.csv"
    p.write_bytes(('to;address;text\ndana@x.com;"Weg 5,\nBerlin,";x\n' + "".join(f"p{i}@x.com;Weg {i};{'word ' * 300}\n" for i in range(95))).encode())
    rows = table(str(p))
    assert len(rows) == 96 and rows[0] == {"to": "dana@x.com", "address": "Weg 5,\nBerlin,", "text": "x"}


@pytest.mark.parametrize("text", [
    "name;to\nRuiz, Ana;ana@x.com; dan@x.com\n",        # Dan would get nothing
    "name,to\n'Cohen, Ben',ben@x.com\n",               # only " quotes a value
    "Guests,\nname,to,cc\nDana,d@x.com,\n",             # a title above the column names
])
def test_a_row_with_more_values_than_columns_is_refused(tmp_path, text):
    from ms_outlook_mcp.extract import table
    (tmp_path / "l.csv").write_text(text, encoding="utf-8")
    with pytest.raises(OutlookError, match="more values than the first row has column names.*double quotes"):
        table(str(tmp_path / "l.csv"))


@pytest.mark.parametrize("preview", [True, False])
def test_an_account_that_is_not_there_is_told_once_before_any_draft(box, preview):
    with pytest.raises(OutlookError, match="No account named 'typo'"):
        call("outlook_create_drafts", {"subject": "s", "body": "b", "rows": ROWS, "account": "typo", "preview": preview})
    assert not box.made
