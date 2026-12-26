"""The README and its translations say the same things.

They are kept by hand, and a change made in one language is easily left out
of the others. What can be compared without reading the prose is pinned
here: the language bar, the headings, the settings and tools they name, the
links, the tool count, and that the Hebrew and Arabic ones read right to
left.
"""

import re
import unicodedata
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
# Links into the repository are whole URLs to main, so they also work on PyPI,
# which shows only the English README. A copy read on a branch or at an older
# tag therefore links to main's files.
BLOB = "https://github.com/AlonSoko/ms-outlook-mcp/blob/main/"
RAW = "https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/"  # a file to save, not to read

# Every README, English first. The others are translations of it. The
# English one links with whole URLs, since PyPI shows it too.
READMES = {
    "en": "README.md",
    "ja": "i18n/README.ja.md",
    "zh-CN": "i18n/README.zh-CN.md",
    "yue": "i18n/README.yue.md",
    "es": "i18n/README.es.md",
    "pt-BR": "i18n/README.pt-BR.md",
    "fr": "i18n/README.fr.md",
    "it": "i18n/README.it.md",
    "de": "i18n/README.de.md",
    "ru": "i18n/README.ru.md",
    "he": "i18n/README.he.md",
    "ar": "i18n/README.ar.md",
}
# The ones that read right to left.
RTL = ["he", "ar"]
TRANSLATIONS = [lang for lang in READMES if lang != "en"]


def text(lang):
    return (ROOT / READMES[lang]).read_text(encoding="utf-8")


def outside_code(body):
    return re.sub(r"^```.*?^```", "", body, flags=re.MULTILINE | re.DOTALL)


def test_every_readme_in_the_folder_is_listed():
    found = {f"i18n/{p.name}" for p in (ROOT / "i18n").glob("README.*.md")}
    assert found == set(READMES.values()) - {"README.md"}


@pytest.mark.parametrize("lang", sorted(READMES))
def test_each_has_the_same_language_bar(lang):
    """Each opens with every language, written in its own script with its
    code, linking the others and naming itself in bold."""
    body = text(lang)
    for other, path in READMES.items():
        if other == lang:
            assert f"({other})</strong>" in body, f"{READMES[lang]} does not name itself"
        else:
            assert f'href="{BLOB}{path}"' in body, f"{READMES[lang]} does not link {path}"
            assert f"({other})</a>" in body, f"{READMES[lang]} does not give {other}'s code"
    bar = body.split("\n\n", 3)[:3]
    bar = next((p for p in bar if "(en)" in p), "")
    assert re.findall(r"\(([\w-]+)\)</(?:a|strong)>", bar) == list(READMES), (
        f"{READMES[lang]} does not open with the languages in order")


def _levels(body):
    """Each heading's level and its leading emoji, which every language keeps."""
    return [(len(hashes), rest.split(" ")[0] if not rest[:1].isalnum() else "")
            for hashes, rest in re.findall(r"^(#+) (.*)$", outside_code(body), re.MULTILINE)]


@pytest.mark.parametrize("lang", TRANSLATIONS)
def test_each_has_the_same_headings_in_the_same_order(lang):
    """The same sections at the same levels, one after another as in English:
    the emoji that starts a heading tells them apart across languages."""
    assert _levels(text(lang)) == _levels(text("en"))


@pytest.mark.parametrize("lang", TRANSLATIONS)
def test_every_setting_and_tool_in_the_english_readme_is_in_the_others(lang):
    english, other = text("en"), text(lang)
    for pattern in (r"\bOUTLOOK_[A-Z_]+\b", r"\boutlook_[a-z_]+\b"):
        missing = set(re.findall(pattern, english)) - set(re.findall(pattern, other))
        assert not missing, f"{READMES[lang]} does not name {sorted(missing)}"


def _slug(heading):
    """The id GitHub gives a heading: lower case, spaces as hyphens, and
    punctuation and symbols (emoji among them) dropped. Marks stay, so the
    invisible U+FE0F after an emoji such as 🛡️ is part of the id, and a link
    without it reaches nothing, on GitHub or on PyPI."""
    kept = (c for c in heading.strip().lower()
            if c in "-_ " or unicodedata.category(c)[0] not in "PSZC" or c == "\ufe0f")
    return "".join(kept).replace(" ", "-")


def _anchors(body):
    """The ids a link inside the page can reach: explicit ones, and the ones
    GitHub gives headings."""
    ids = set(re.findall(r'id="([^"]+)"', body))
    for heading in re.findall(r"^#{1,6} (.+)$", outside_code(body), re.MULTILINE):
        ids.add(_slug(heading))
    return ids


def test_the_slug_keeps_the_emojis_variation_selector():
    assert _slug("🛡️ Outlook's security prompts") == "\ufe0f-outlooks-security-prompts"
    assert _slug("📋 Every Tool") == "-every-tool"
    assert _slug("The tool list: catalog mode") == "the-tool-list-catalog-mode"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_links_inside_the_page_reach_a_place_in_it(lang):
    body = text(lang)
    ids = _anchors(body)
    for anchor in re.findall(r"\]\(#([^)]+)\)", body):
        assert anchor in ids, f"{READMES[lang]} links to #{anchor}, which it does not have"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_links_into_the_repository_reach_a_file(lang):
    for path in re.findall(f"(?:{re.escape(BLOB)}|{re.escape(RAW)})" + r"([^\s\"')#]+)", text(lang)):
        assert (ROOT / path).exists(), f"{READMES[lang]} links to {path}"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_relative_links_reach_a_file(lang):
    folder = (ROOT / READMES[lang]).parent
    for target in re.findall(r"\]\(([^)#\s]+)(?:#[^)]*)?\)", outside_code(text(lang))):
        if "://" in target or target.startswith("mailto:"):
            continue
        assert (folder / target).resolve().exists(), f"{READMES[lang]} links to {target}"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_code_blocks_are_closed(lang):
    assert len(re.findall(r"^```", text(lang), re.MULTILINE)) % 2 == 0


@pytest.mark.parametrize("lang", RTL)
def test_right_to_left_readmes_read_right_to_left(lang):
    body = text(lang)
    assert body.count('<div dir="rtl">') == 1
    assert body.rstrip().endswith("</div>")
    # Markdown inside an HTML block needs a blank line on each side.
    assert '<div dir="rtl">\n\n' in body and "\n\n</div>" in body


@pytest.mark.parametrize("lang", RTL)
def test_inline_code_that_starts_or_ends_with_punctuation_reads_left_to_right(lang):
    """In a right-to-left paragraph, punctuation at the edge of a code span
    takes the paragraph's direction: `{"tool": ...}` shows as `{ "tool"...`,
    and `"$prev.key"` as `prev.key$`. A left-to-right mark (U+200E) on each
    side keeps it in order: GitHub's file view drops markup such as
    <span dir="ltr"> and <bdi>. Code blocks need nothing: GitHub gives them
    dir="auto"."""
    body = outside_code(text(lang))
    for span in re.finditer(r"(?<![`\w])`([^`\n]+)`(?!`)", body):
        code = span.group(1)
        if code[0].isalnum() and code[-1].isalnum():
            continue
        assert body[span.start() - 1:span.start()] == "\u200e" == body[span.end():span.end() + 1], code


def test_each_shows_the_same_demo_video():
    """The demo plays from a GitHub upload link on a line of its own."""
    pattern = r"^https://github\.com/user-attachments/assets/[0-9a-f-]+$"
    links = {lang: re.findall(pattern, text(lang), re.MULTILINE) for lang in READMES}
    assert len(links["en"]) == 1
    assert all(found == links["en"] for found in links.values()), links


@pytest.mark.parametrize("lang", sorted(READMES))
def test_each_gives_the_real_number_of_tools(lang):
    """Every tool count is written between markers, and each is the real one:
    the tagline's and the one over the tool table."""
    from ms_outlook_mcp.tools import TOOLS

    counts = re.findall(r"<!--tools-->(\d+)<!--/tools-->", text(lang))
    assert len(counts) == 2, f"{READMES[lang]} has {len(counts)} marked tool counts, not 2"
    assert counts == [str(len(TOOLS))] * 2
    unmarked = re.findall(rf"(?<!-->)\b{len(TOOLS)}\b(?!<!--)", outside_code(text(lang)))
    assert not unmarked, f"{READMES[lang]} gives the tool count without markers"


@pytest.mark.parametrize("lang", sorted(READMES))
def test_the_status_names_no_version(lang):
    """It said 0.4.x up to 0.9.7. The badge above it shows the version."""
    # The quoted lines with a bold start: the first is the warning, in English "Not a Microsoft product".
    quoted = re.findall(r"^> \*\*.*$", text(lang), re.MULTILINE)
    assert len(quoted) == 2, quoted
    assert not re.search(r"\d", quoted[1]), f"{READMES[lang]}: {quoted[1]}"


def _windows_only(lang):
    """The features the section on the platforms lists as Windows only."""
    section = re.search(r"^## 🍎.*?(?=^## )", text(lang), re.MULTILINE | re.DOTALL)[0]
    return re.findall(r"^- (.*)$", section, re.MULTILINE)


@pytest.mark.parametrize("lang", TRANSLATIONS)
def test_each_lists_the_same_windows_only_features(lang):
    """One line for each, naming the same arguments and file types."""
    def names(line):
        return sorted(re.findall(r"`\w+`|\.msg|\.eml|(?<!\w)default(?!\w)", line))
    assert [names(line) for line in _windows_only(lang)] == [names(line) for line in _windows_only("en")]


# A word of the English line that covers each tool and argument the Mac refuses.
COVERED_BY = {
    "meetings with attendees": ["outlook_send_meeting", "outlook_cancel_meeting", "attendees", "optional_attendees", "rooms",
                                "address_book_only", "add_attendees", "remove_attendees"],
    "recurring event": ["recurrence"],
    "Deleted events": ["outlook_list_deleted_events", "outlook_restore_event", "permanent"],
    "`owner`": ["owner"],
    "`working_elsewhere`": ["show_as"],
    "Rules": ["outlook_list_rules", "outlook_create_rule", "outlook_update_rule", "outlook_enable_rule", "outlook_delete_rule"],
    "room list": ["outlook_list_rooms"],
    "Delayed delivery": ["send_at", "cancel_delay"],
    "receipts": ["read_receipt", "delivery_receipt"],
    "sensitivity": ["sensitivity"],
    "`signature` \"default\"": ["signature"],
    "`from_mailbox`": ["from_mailbox"],
    ".msg": ["format"],
    "`percent_complete`": ["percent_complete"],
}


def test_the_windows_only_list_has_every_tool_and_argument_that_says_so():
    """test_platforms.py checks that the descriptions say it where the Mac refuses."""
    from ms_outlook_mcp.tools import TOOLS

    said = {t.name for t in TOOLS.values() if "Windows only" in " ".join(t.description.split())}
    said |= {name for t in TOOLS.values() for name, field in t.params.model_fields.items()
             if "Windows only" in (field.description or "")}
    assert said == {name for names in COVERED_BY.values() for name in names}
    listed = "\n".join(_windows_only("en"))
    assert not [words for words in COVERED_BY if words not in listed]
