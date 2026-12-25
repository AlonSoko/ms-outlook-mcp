"""Windows mail rules without Outlook: what is already in Deleted Items, the
account a draft goes out from, and whether a search found all there is."""

from __future__ import annotations

from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.errors import OutlookError


class Item:
    Sent, Subject, FullName = False, "x", "Ben"

    def __init__(self, message_class, folder):
        self.MessageClass, self.Parent, self.deleted = message_class, folder, False

    def Delete(self):
        self.deleted = True


@pytest.mark.parametrize("tool, message_class", [
    ("discard_draft", "IPM.Note"), ("delete_contact", "IPM.Contact"), ("delete_task", "IPM.Task")])
def test_nothing_in_deleted_items_is_deleted_again(tool, message_class):
    b = object.__new__(WinBackend)
    b._in_deleted = lambda folder: folder == "Deleted Items"
    for folder in ("Drafts", "Deleted Items"):
        item = Item(message_class, folder)
        b._item = lambda id: item
        if folder == "Deleted Items":
            with pytest.raises(OutlookError, match="permanent"):
                getattr(b, tool)("1")
        else:
            assert getattr(b, tool)("1")["where"] == "Deleted Items"
        assert item.deleted == (folder == "Drafts")


def test_nothing_is_deleted_when_outlook_cant_say_where_it_is():
    b = object.__new__(WinBackend)
    b._in_deleted = lambda folder: (_ for _ in ()).throw(RuntimeError("no access"))
    with pytest.raises(OutlookError, match="not deleted: no access"):
        b._not_deleted(NS(Parent=None))


def test_a_mailbox_with_no_deleted_items_does_not_stop_a_delete():
    b = object.__new__(WinBackend)
    b._not_deleted(NS(Parent=NS(EntryID="1", Store=NS())))  # someone else's: no GetDefaultFolder


def test_mac_does_not_delete_a_draft_in_deleted_items_again():
    pytest.importorskip("appscript")
    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    b._in_deleted = lambda folder: True
    b._draft = lambda id: NS(folder=NS(get=lambda: "Deleted Items"))
    with pytest.raises(OutlookError, match="permanent"):
        b.discard_draft("1")


@pytest.mark.parametrize("takes", [True, False])
def test_the_account_of_a_draft_is_checked(monkeypatch, takes):
    """A plain property put is ignored without an error, so it needs set_ref."""
    m, acct = NS(SendUsingAccount=None), NS(SmtpAddress="Ben@x.com", DisplayName="Ben")
    monkeypatch.setattr(win, "set_ref", lambda o, name, value: setattr(o, name, value) if takes else None)
    if takes:
        WinBackend._send_from(m, acct)
        assert m.SendUsingAccount is acct
    else:
        with pytest.raises(OutlookError, match="Ben@x.com"):
            WinBackend._send_from(m, acct)


def test_another_account_with_the_same_address_is_not_the_one_asked_for(monkeypatch):
    other = NS(SmtpAddress="Ben@x.com", DisplayName="Ben, old")
    monkeypatch.setattr(win, "set_ref", lambda o, name, value: setattr(o, name, other))
    with pytest.raises(OutlookError, match="no draft was made"):
        WinBackend._send_from(NS(SendUsingAccount=None), NS(SmtpAddress="Ben@x.com", DisplayName="Ben"))


def test_an_account_outlook_refuses_is_said_so(monkeypatch):
    def refuse(*a):
        raise RuntimeError("Access denied")
    monkeypatch.setattr(win, "set_ref", refuse)
    with pytest.raises(OutlookError, match="Ben@x.com.*Access denied.*no draft was made"):
        WinBackend._send_from(NS(SendUsingAccount=None), NS(SmtpAddress="Ben@x.com", DisplayName="Ben"))


class Table:
    def __init__(self, n):
        self.left, self.read, self.Columns = n, 0, NS(Add=lambda name: None)

    def Sort(self, *a):
        pass

    @property
    def EndOfTable(self):
        return not self.left

    def GetNextRow(self):
        self.left, self.read = self.left - 1, self.read + 1
        return {"EntryID": str(self.read), "UnRead": False}.get


@pytest.mark.parametrize("there, more", [(3, False), (4, True), (500, True)])
def test_a_search_cut_at_the_limit_says_there_is_more(there, more):
    from ms_outlook_mcp.search import Criteria
    table, b = Table(there), object.__new__(WinBackend)
    b._folder = lambda path: NS(GetTable=lambda flt: table, FolderPath="\\\\Ana\\Inbox")
    out = b.search_messages(Criteria(text="x"), "Inbox", "folder", 3)
    assert out["count"] == 3 and out["more"] is more and len(out["messages"]) == 3
    assert table.read <= 4  # no more than needed to know
