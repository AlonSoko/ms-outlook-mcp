"""Writing for a shared mailbox, without Outlook: who `from_mailbox` stands for,
what an answer says of whom a draft is from, and what is refused."""

from __future__ import annotations

from types import SimpleNamespace as NS

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend import win
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call


class People(list):
    def Add(self, address):
        self.append(NS(Name=address, Address=address, AddressEntry=None, Type=1, Resolved=True))
        return self[-1]

    def Remove(self, n):
        del self[n - 1]

    @property
    def Count(self):
        return len(self)

    def Item(self, n):
        return self[n - 1]


class Mail:
    """A message as far as writing one goes. `takes` is what Outlook makes of a new sender."""
    MessageClass, Sent, EntryID, Importance, ConversationIndex, Body = "IPM.Note", False, "d1", 1, "", ""
    Saved = True  # what is told of a change that is not: test_draft_people.py
    DeferredDeliveryTime = SendUsingAccount = None
    ReadReceiptRequested = OriginatorDeliveryReportRequested = Sensitivity = 0
    Categories = ""
    SenderName = SenderEmailAddress = ""

    def __init__(self, sender="", takes=lambda name: name):
        self.__dict__.update(_from=sender, takes=takes, saved=[], handed=[], Subject="Hours", HTMLBody="<html><body><p>Old</p></body></html>",
                             Recipients=People(), Attachments=People(), Parent=NS(FolderPath="\\\\Ana\\Drafts"))

    @property
    def SentOnBehalfOfName(self):
        return self._from

    @SentOnBehalfOfName.setter
    def SentOnBehalfOfName(self, name):
        self.__dict__["_from"] = self.takes(name)

    GetInspector = NS(Close=lambda how: None)

    def Reply(self):
        return self.answer

    ReplyAll = Forward = Reply

    def Save(self):
        self.saved.append((self._from, self.HTMLBody))

    def Send(self):
        self.handed.append(self._from)


def entry(name, smtp, kind="EX"):
    user = NS(PrimarySmtpAddress=smtp)
    return NS(Name=name, Type=kind, Address="/o=x/cn=" + name if kind == "EX" else smtp, GetExchangeUser=lambda: user)


SUPPORT, HIDDEN, BERLIN = (entry("Team Support", "support@example.com"), entry("Night Desk", "night@example.com"),
                           entry("Night Desk Berlin", "berlin@example.com"))
OLD, ANA = entry("Ana Admin", "Old@example.com"), entry("Ana Ruiz", "ana@example.com")
BOOK = {"team support": SUPPORT, "team sup": SUPPORT, "support@example.com": SUPPORT, "support@exam": SUPPORT, "dana (home)": entry("Dana (home)", "dana@home.example", "SMTP"),
        "our desk": entry("Our Desk (support@example.com)", "support@example.com", "SMTP"), "ana admin": OLD, "alias@example.com": OLD, "ana ruiz": ANA,
        "ana@example.com": ANA, "night desk": BERLIN}  # the one entry that begins like it


class Closed:
    """A store that can't be opened now."""
    @property
    def DisplayName(self):
        raise RuntimeError("The file is in use")


class Session:
    Accounts = [NS(DisplayName="Ana", SmtpAddress="ana@example.com", DeliveryStore=NS(StoreID="ana")),
                NS(DisplayName="Old", SmtpAddress="old@example.com", DeliveryStore=NS(StoreID="old"))]
    DefaultStore = NS(StoreID="ana")

    def __init__(self):
        def owner(tag):
            assert tag.endswith("661B0102")
            return b"\x01"

        def none(tag):
            raise RuntimeError("no such property")
        self.Stores = [Closed(), NS(DisplayName="archive", PropertyAccessor=NS(GetProperty=none)),
                       NS(DisplayName="Night Desk", PropertyAccessor=NS(GetProperty=owner))]

    def GetAddressEntryFromID(self, id):
        assert id == "01"
        return HIDDEN

    def CreateRecipient(self, who):
        found = BOOK.get(who.casefold()) or (entry(who, who, "SMTP") if "@" in who else None)
        return NS(Name=found.Name if found else who, AddressEntry=found, Resolve=lambda: found is not None)


@pytest.fixture
def outlook(monkeypatch):
    """The backend, with a new message, and a message in a shared mailbox and its reply."""
    b = object.__new__(WinBackend)
    b.new, b.mail, session = Mail(), Mail(), Session()
    b.mail.__dict__.update(answer=Mail("Team Support"), Sent=True)
    b.session, b.app = lambda: session, lambda: NS(CreateItem=lambda kind: b.new)
    b._item = lambda id: {"m": b.mail, "d": b.new}[id]
    b._attachments = lambda m: []
    monkeypatch.setattr(win, "set_ref", setattr)
    monkeypatch.setattr(be, "_backend", b)
    monkeypatch.setattr(be, "_worker", Worker(budget=2, queue_wait=2))
    monkeypatch.setenv("OUTLOOK_MCP_ALLOW_SEND", "1")
    return b


TEAM, ANA_S, OTHER = "Team Support <support@example.com>", "Ana <ana@example.com>", "Old <old@example.com>"
READ = {"name": "Team Support", "email": "support@example.com"}  # as outlook_get_message gives it


def draft(**given):
    return call("outlook_create_draft", {"to": ["ben@example.com"], "subject": "Hours", "body": "At nine.", **given})


@pytest.mark.parametrize("who", ["Team Support", "team support", "Team Sup", "support@example.com", "Support <SUPPORT@example.com>", "support@exam", "Our Desk"])
def test_a_draft_is_from_the_mailbox_by_its_address(outlook, who):
    """The address, which stands for one mailbox only, whatever it was asked by:
    a part of the name, or the user's own contact with that address."""
    out = draft(from_mailbox=who)
    assert out["from"] == TEAM
    if who in ("Team Sup", "support@exam", "Our Desk"):  # not its name or address, so it may be another they mean
        assert out["notes"] == [f"Outlook took {who!r} as Team Support <support@example.com>: make sure that is the mailbox the user means."]
    else:
        assert "notes" not in out
    assert [sender for sender, _ in outlook.new.saved] == ["support@example.com"] and outlook.new.SendUsingAccount is None


def test_a_draft_of_the_users_own_is_from_their_account(outlook):
    assert draft()["from"] == draft(from_mailbox="me")["from"] == ANA_S and "account" not in draft()
    assert outlook.new.saved[-1][0] == ""


def test_an_open_mailbox_that_the_address_book_hides_goes_by_its_name(outlook):
    """And not one in the book whose name begins the same, which Outlook takes."""
    draft(from_mailbox="night desk")
    assert outlook.new.saved[-1][0] == "night@example.com"
    outlook.mail.answer = Mail("Night Desk")
    assert call("outlook_reply", {"id": "m"})["from"] == "Night Desk <night@example.com>"


def test_a_name_that_only_begins_like_another_s_is_told_as_outlook_has_it(outlook):
    outlook.mail.answer = Mail("Team Sup")
    assert call("outlook_reply", {"id": "m"})["from"] == "Team Sup"


@pytest.mark.parametrize("who", ["Nobody", "archive", "Dana (home)", "someone@host"])
def test_who_has_no_mailbox_is_refused_before_anything_is_made(outlook, who):
    """Outlook takes any words, and the message then comes back once it is sent."""
    with pytest.raises(OutlookError, match="knows no Exchange mailbox.*Nothing was made"):
        draft(from_mailbox=who)
    with pytest.raises(OutlookError, match="knows no Exchange mailbox"):
        call("outlook_reply", {"id": "m", "body": "x", "from_mailbox": who})
    with pytest.raises(OutlookError, match="knows no Exchange mailbox"):
        call("outlook_update_draft", {"id": "d", "subject": "New", "from_mailbox": who})
    assert not outlook.new.saved and not outlook.mail.answer.saved and outlook.new.Subject == "Hours"


def test_an_address_the_book_does_not_have_is_taken_and_pointed_out(outlook):
    for out in (draft(from_mailbox="hidden@example.com"), call("outlook_reply", {"id": "m", "from_mailbox": "hidden@example.com"}),
                call("outlook_update_draft", {"id": "d", "from_mailbox": "hidden@example.com"})):
        assert out["from"] == "hidden@example.com" and "does not know hidden@example.com" in " ".join(out["notes"])


@pytest.mark.parametrize("who", ["old@example.com", "Old", "Ana Admin", "alias@example.com"])
def test_another_account_of_the_users_sends_it_itself(outlook, who):
    """Not "on behalf of" it, which the user may have no right to."""
    out = call("outlook_reply", {"id": "m", "from_mailbox": who})
    reply = outlook.mail.answer
    assert reply.SendUsingAccount is Session.Accounts[1] and reply.saved[-1][0] == "" and out["from"] == OTHER


@pytest.mark.parametrize("who", ["ana@example.com", "Ana Ruiz"])
def test_the_user_by_name_is_the_user(outlook, who):
    out = call("outlook_reply", {"id": "m", "from_mailbox": who})
    assert out["from"] == ANA_S and outlook.mail.answer.saved[-1][0] == "" and outlook.mail.answer.SendUsingAccount is Session.Accounts[0]


def test_an_account_chosen_before_is_told_as_long_as_it_stays(outlook):
    call("outlook_update_draft", {"id": "d", "from_mailbox": "old@example.com"})
    assert call("outlook_update_draft", {"id": "d", "from_mailbox": "me"})["from"] == OTHER
    out = call("outlook_update_draft", {"id": "d", "from_mailbox": "Team Support"})
    assert (out["from"], out["account"]) == (TEAM, "old@example.com")
    out = call("outlook_update_draft", {"id": "d", "from_mailbox": "ana@example.com"})
    assert out["from"] == ANA_S and "account" not in out and outlook.new.SendUsingAccount is Session.Accounts[0]
    assert draft(account="old@example.com")["from"] == OTHER


def test_the_default_signature_is_that_accounts(outlook, monkeypatch):
    asked = []
    monkeypatch.setattr(outlook, "_default_signature", lambda m, acct, reply: asked.append((acct.DisplayName, reply)) or ("", []), raising=False)
    for who in ("old@example.com", "Team Support"):
        draft(from_mailbox=who, signature="default")
    outlook._account_of = lambda m: Session.Accounts[0]
    call("outlook_reply", {"id": "m", "from_mailbox": "old@example.com", "signature": "default"})
    call("outlook_reply", {"id": "m", "signature": "default"})
    assert asked == [("Old", False), ("Ana", False), ("Old", True), ("Ana", True)]


class Invitation(Mail):
    """One that is forwarded: from the user, with no property for another sender."""
    MessageClass = "IPM.Schedule.Meeting.Request"

    @property
    def SentOnBehalfOfName(self):
        raise AttributeError("SentOnBehalfOfName")


def test_a_forwarded_invitation_is_the_users_own(outlook):
    given = {"id": "m", "to": ["ben@example.com"]}
    for who in (None, "me", "ana@example.com", "old@example.com"):
        outlook.mail.answer = Invitation()
        out = call("outlook_forward", {**given, **({"from_mailbox": who} if who else {})})
        assert out["from"] == (OTHER if who == "old@example.com" else ANA_S)
    outlook.mail.answer = Invitation()
    with pytest.raises(OutlookError, match="choose no sender.*no draft was made"):
        call("outlook_forward", {**given, "from_mailbox": "Team Support"})
    assert not outlook.mail.answer.saved


def test_a_reply_in_a_shared_mailbox_says_whom_it_is_from(outlook):
    """Outlook makes it that mailbox's by itself."""
    assert call("outlook_reply", {"id": "m", "body": "At nine."})["from"] == TEAM
    assert call("outlook_reply", {"id": "m", "body": "At nine.", "from_mailbox": "me"})["from"] == ANA_S
    assert outlook.mail.answer.saved[-1][0] == ""


def test_a_reply_to_all_says_that_the_mailbox_gets_it_too(outlook):
    """Outlook leaves it among the recipients, as the message was to it."""
    outlook.mail.answer.Recipients.Add("Ana Ruiz")
    assert "notes" not in call("outlook_reply", {"id": "m", "reply_all": True})
    outlook.mail.answer.Recipients.Add("support@example.com").__dict__.update(Type=2, Name="Team Support")
    out = call("outlook_reply", {"id": "m", "reply_all": True})
    assert out["cc"] == [TEAM] and "copy of its own reply" in out["notes"][0]
    assert "notes" not in call("outlook_reply", {"id": "m", "reply_all": True, "from_mailbox": "me"})


def test_a_forward_for_a_shared_mailbox(outlook):
    outlook.mail.answer = Mail()
    assert call("outlook_forward", {"id": "m", "to": ["ben@example.com"], "from_mailbox": "Team Support"})["from"] == TEAM
    assert "notes" not in call("outlook_forward", {"id": "m", "to": ["Team Support"], "from_mailbox": "Team Support"})  # as asked


def test_a_draft_changes_hands_and_keeps_the_rest(outlook):
    out = call("outlook_update_draft", {"id": "d", "from_mailbox": "Team Support"})
    assert out["changed"] == ["from"] and out["from"] == TEAM and "notes" not in out
    assert outlook.new.HTMLBody == "<html><body><p>Old</p></body></html>"
    out = call("outlook_update_draft", {"id": "d", "from_mailbox": "me"})
    assert out["changed"] == ["from"] and out["from"] == ANA_S and outlook.new.saved[-1][0] == ""


@pytest.mark.parametrize("takes", ["refuses", "ignores"])
def test_a_sender_outlook_does_not_take_is_said(outlook, takes):
    def refuse(name):
        raise AttributeError("can not be set")
    outlook.new = Mail(takes=refuse if takes == "refuses" else lambda name: "")
    outlook.mail.answer = Mail(takes=outlook.new.takes)
    words = "choose no sender" if takes == "refuses" else "did not take 'support@example.com'"
    with pytest.raises(OutlookError, match=words + ".*no draft was made"):
        draft(from_mailbox="Team Support")
    with pytest.raises(OutlookError, match=words + ".*no draft was made"):
        call("outlook_forward", {"id": "m", "to": ["ben@example.com"], "from_mailbox": "Team Support"})
    with pytest.raises(OutlookError, match=words + ".*Nothing was changed"):
        call("outlook_update_draft", {"id": "d", "subject": "New", "from_mailbox": "Team Support"})
    assert not outlook.new.saved and not outlook.mail.answer.saved and outlook.new.Subject == "Hours"


def test_capitals_in_an_address_are_no_other_sender(outlook):
    outlook.new = Mail(takes=str.upper)
    assert draft(from_mailbox="Team Support")["from"] == TEAM


def test_an_account_that_does_not_take_leaves_the_draft_as_it_was(outlook, monkeypatch):
    monkeypatch.setattr(win, "set_ref", lambda *a: None)
    with pytest.raises(OutlookError, match="'old@example.com'.*Nothing was changed"):
        call("outlook_update_draft", {"id": "d", "from_mailbox": "old@example.com"})


def test_what_is_sent_for_another_says_that_it_may_come_back(outlook):
    """Outlook says nothing: only a report in the Inbox tells."""
    outlook.new = Mail("support@example.com")
    outlook.new.Recipients.Add("ben@example.com")
    out = call("outlook_send_draft", {"id": "d"})
    assert outlook.new.handed == ["support@example.com"] and out["from"] == TEAM
    assert "may not send for Team Support" in out["note"] and "Undeliverable" in out["note"]
    for sender, account, told in (("", None, ANA_S), ("Ana Ruiz", None, ANA_S), ("", Session.Accounts[1], OTHER)):
        outlook.new = Mail(sender)
        outlook.new.SendUsingAccount = account
        outlook.new.Recipients.Add("ben@example.com")
        out = call("outlook_send_draft", {"id": "d"})
        assert out["from"] == told and "Undeliverable" not in out["note"]


def test_a_draft_that_is_read_says_whom_it_is_from(outlook):
    outlook.new = Mail("Team Support")
    assert call("outlook_get_message", {"id": "d"})["from"] == READ
    outlook.new = Mail("Somebody gone")
    assert call("outlook_get_message", {"id": "d"})["from"] == {"name": "Somebody gone", "email": None}
    outlook.new = Mail()
    assert call("outlook_get_message", {"id": "d"})["from"] is None
    outlook.new = Mail("Team Support")
    outlook.new.SenderName = "Ana Ruiz"  # as another program may save it
    assert call("outlook_get_message", {"id": "d"})["from"] == READ


def test_a_list_of_drafts_for_a_shared_mailbox(outlook):
    """Whom they are from is looked up before the preview, and before any is made."""
    given = {"subject": "Hours", "body": "Hi {{name}}", "rows": [{"to": "ben@example.com", "name": "Ben"}]}
    out = call("outlook_create_drafts", {**given, "from_mailbox": "Team Support", "preview": True})
    assert out["from"] == TEAM and not outlook.new.saved and "notes" not in out
    out = call("outlook_create_drafts", {**given, "from_mailbox": "Team Support"})
    assert out["made"] == 1 and out["from"] == TEAM and outlook.new.saved[-1][0] == "support@example.com"
    out = call("outlook_create_drafts", {**given, "from_mailbox": "hidden@example.com"})
    assert len(out["notes"]) == 1 and out["from"] == "hidden@example.com"
    for who, told in (("me", ANA_S), ("old@example.com", OTHER)):
        assert call("outlook_create_drafts", {**given, "from_mailbox": who, "preview": True})["from"] == told
    out = call("outlook_create_drafts", {**given, "from_mailbox": "me", "account": "old@example.com"})
    assert out["from"] == OTHER and outlook.new.SendUsingAccount is Session.Accounts[1]
    for preview in (True, False):
        with pytest.raises(OutlookError, match="knows no Exchange mailbox 'Tema Support'"):
            call("outlook_create_drafts", {**given, "from_mailbox": "Tema Support", "preview": preview})
    assert call("outlook_create_drafts", given)["from"] == ANA_S


def test_a_mailbox_whose_owner_cant_be_read_has_none(outlook):
    class Gone:
        Address = "/o=x/cn=gone"

        @property
        def Name(self):
            raise RuntimeError("not in the address book now")
    outlook._mailbox_of = lambda store: Gone()
    assert outlook._owner(NS()) == set()
    outlook._mailbox_of = lambda store: None
    assert outlook._owner(NS()) == set()


# -- the Mac ------------------------------------------------------------------
class Value:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


class MacDraft:
    """A draft in Outlook for Mac: another account brings its own sender with it."""

    def __init__(self, acct, takes=lambda record: record):
        self.acct, self.takes, self.made, self.deleted, self.touched = acct, takes, {}, False, []
        self.id, self.subject, self.folder, self.content = Value(7), Value("Hours"), Value("Drafts"), Value("")
        self.attachments, self.sender, self.account = Value([]), Value(self.own()), Value(acct)
        self.account.set = self.move
        self.sender.set = lambda record: (self.touched.append("sender"), setattr(self.sender, "value", self.takes(record)))
        self.to_recipients, self.cc_recipients, self.bcc_recipients = ("to", []), ("cc", []), ("bcc", [])

    def own(self):
        from appscript import k
        return {k.name: self.acct.name.get(), k.address: self.acct.email_address.get()}

    def move(self, acct):
        self.touched.append("account")
        self.acct = self.account.value = acct
        self.sender.value = self.own()

    def delete(self):
        self.deleted = True


@pytest.fixture
def mac(monkeypatch):
    """The Mac backend, with the user's own account (the default one) and the one at work."""
    pytest.importorskip("appscript")
    from appscript import k

    from ms_outlook_mcp.backend.mac import MacBackend
    b = object.__new__(MacBackend)
    account = lambda name, email: NS(name=Value(name), email_address=Value(email), drafts=Value("Drafts"))  # noqa: E731
    b.home, b.work, b.other = account("Home", "ana@home.example"), account("Work", "ana@example.com"), account("Old", "old@example.com")
    b._accounts = lambda: [("exchange", b.home), ("exchange", b.work), ("imap", b.other)]
    book = {"team support": [("Team Support", "support@example.com")], "support": [("Team Support", "support@example.com")],
            "support@example.com": [("Team Support", "support@example.com")], "desk": [("Desk", "desk@example.com"), ("Desk North", "north@example.com")],
            "team": [("Team A", "a@example.com"), ("Team B", "b@example.com")], "ana ruiz": [("Ana Ruiz", "ana@example.com")]}
    b.asked = []

    def entries(acct, who, needed=False):
        b.asked.append((acct.name.get(), who))
        return [{k.name: name, k.address: address} for name, address in book.get(who.casefold(), [])] if acct is b.work else []
    b._entries = entries
    b._folder_path = lambda f: f
    b._account = lambda name: next((a for _, a in b._accounts() if name in (a.name.get(), a.email_address.get())), b.home)
    b.made, b.takes = [], lambda record: record

    def make(new, at, with_properties):
        b.made.append(MacDraft(with_properties[k.account], b.takes))
        return b.made[-1]
    b.app = lambda: NS(make=make, default_account=Value(b.home))
    b._add_recipients = lambda m, acct, people, kind, *more: ([m.made.setdefault(kind, []).append(p) for p in people], [])[1]
    b._people_in = lambda ref: ref[1]
    b._attach = lambda m, paths: None
    b._draft = lambda id: b.made[-1]
    monkeypatch.setattr(be, "_backend", b)
    monkeypatch.setattr(be, "_worker", Worker(budget=2, queue_wait=2))
    return b


@pytest.mark.parametrize("who, account, note", [
    ("Team Support", None, None), ("team support", "Work", None), ("support@example.com", None, None), ("Team <support@example.com>", None, None),
    ("Support", None, "Outlook took 'Support' as Team Support <support@example.com>: make sure that is the mailbox the user means.")])
def test_mac_a_draft_from_a_shared_mailbox_goes_through_the_account_that_knows_it(mac, who, account, note):
    """The default account can be the user's own mailbox at home."""
    out = draft(from_mailbox=who, **({"account": account} if account else {}))
    assert out["from"] == TEAM and out.get("notes", [None]) == [note] and mac.made[-1].acct is mac.work
    preview = call("outlook_create_drafts", {"subject": "x", "body": "x", "rows": [{"to": "ben@example.com"}], "preview": True, "from_mailbox": who})
    assert preview["from"] == TEAM


@pytest.mark.parametrize("who, sent_from, through", [("me", "Home <ana@home.example>", "home"), ("ana@example.com", "Work <ana@example.com>", "work"), ("Ana Ruiz", "Work <ana@example.com>", "work"),
                                                     ("Old", OTHER, "other")])
def test_mac_another_account_of_the_users_writes_it_itself(mac, who, sent_from, through):
    assert draft(from_mailbox=who)["from"] == sent_from and mac.made[-1].acct is getattr(mac, through) and mac.made[-1].touched == []


@pytest.mark.parametrize("who", ["Nobody", "Team", "someone@host"])
def test_mac_who_is_no_one_mailbox_is_refused_before_anything_is_made(mac, who):
    mac.made.append(MacDraft(mac.work))
    for do in (lambda: draft(from_mailbox=who), lambda: call("outlook_update_draft", {"id": "7", "subject": "New", "from_mailbox": who}),
               lambda: call("outlook_create_drafts", {"subject": "x", "body": "x", "rows": [{"to": "ben@example.com"}], "from_mailbox": who})):
        with pytest.raises(OutlookError, match="knows (no Exchange|more than one) mailbox.*Nothing was made"):
            do()
    assert len(mac.made) == 1 and mac.made[0].subject.get() == "Hours" and mac.made[0].touched == []


def test_mac_one_name_among_several_that_begin_so(mac):
    assert draft(from_mailbox="Desk")["from"] == "Desk <desk@example.com>"


def test_mac_an_address_the_directory_does_not_have_is_taken_and_pointed_out(mac):
    out = draft(from_mailbox="hidden@example.com")
    assert out["from"] == "hidden@example.com" and "does not know hidden@example.com" in out["notes"][0] and mac.made[-1].acct is mac.work
    out = draft(from_mailbox="hidden@elsewhere.example")
    assert out["from"] == "hidden@elsewhere.example" and mac.made[-1].acct is mac.home


def test_mac_a_draft_changes_hands(mac):
    draft(account="Work")
    m = mac.made[-1]
    for who, sent_from, touched in (("Team Support", TEAM, ["sender"]), ("me", "Work <ana@example.com>", ["sender"]), ("old@example.com", OTHER, ["account", "sender"]),
                                    ("Team Support", TEAM, ["account", "sender"])):
        m.touched.clear()
        out = call("outlook_update_draft", {"id": "7", "from_mailbox": who})
        assert (out["from"], out["changed"], m.touched) == (sent_from, ["from"], touched)


def test_mac_a_sender_outlook_does_not_take_leaves_no_draft(mac):
    mac.takes = lambda record: {}
    with pytest.raises(OutlookError, match="did not take 'support@example.com'"):
        draft(from_mailbox="Team Support")
    assert mac.made[-1].deleted


def test_mac_a_reply_for_a_shared_mailbox(mac):
    reply = MacDraft(mac.work)
    mac._message = lambda id: NS(account=Value(mac.work), forward=lambda **k: reply, reply_to=lambda **k: reply)
    mac._into_drafts = lambda r, acct: r
    reply.to_recipients = ("to", [{"name": "Ben", "email": "ben@example.com"}])
    out = call("outlook_reply", {"id": "m", "reply_all": True, "from_mailbox": "Team Support"})
    assert out["from"] == TEAM and "notes" not in out
    reply.cc_recipients = ("cc", [{"name": "Support", "email": "SUPPORT@example.com"}])
    out = call("outlook_reply", {"id": "m", "reply_all": True, "from_mailbox": "Team Support"})
    assert "Team Support is among the recipients too" in out["notes"][0]
    assert "notes" not in call("outlook_reply", {"id": "m", "from_mailbox": "Team Support"})
    assert call("outlook_reply", {"id": "m", "from_mailbox": "me"})["from"] == "Work <ana@example.com>"
    reply.touched.clear()
    with pytest.raises(OutlookError, match="knows no Exchange mailbox"):
        call("outlook_forward", {"id": "m", "to": ["ben@example.com"], "from_mailbox": "Nobody"})
    assert reply.touched == [] and not reply.deleted


def test_mac_several_in_the_drafts_own_account_are_not_passed_over_for_another_account(mac):
    """One of these is meant, not the one that the other organization has."""
    known = mac._entries
    from appscript import k
    mac._entries = lambda acct, who, needed=False: [{k.name: "Desk", k.address: "desk@home.example"}] if acct is mac.home else known(acct, who)
    mac.made.append(MacDraft(mac.work))
    for do in (lambda: draft(from_mailbox="Team", account="Work"), lambda: call("outlook_update_draft", {"id": "7", "from_mailbox": "Team"})):
        with pytest.raises(OutlookError, match="more than one mailbox 'Team': Team A <a@example.com>, Team B <b@example.com>. Give the address"):
            do()
    assert len(mac.made) == 1 and mac.made[0].touched == []


def test_mac_people_are_looked_up_in_the_account_that_the_draft_goes_through(mac):
    asked = []
    mac._add_recipients = lambda m, acct, people, kind, *more: (asked.append((acct.name.get(), *people)), [])[1]
    reply = MacDraft(mac.home)
    mac._message = lambda id: NS(account=Value(mac.home), forward=lambda **k: reply)
    mac._into_drafts = lambda r, acct: r
    call("outlook_forward", {"id": "m", "to": ["Dana Levi"], "from_mailbox": "Team Support"})
    mac.made.append(MacDraft(mac.home))
    call("outlook_update_draft", {"id": "7", "add_to": ["Dana Levi"], "from_mailbox": "Team Support"})
    call("outlook_forward", {"id": "m", "to": ["Dana Levi"], "from_mailbox": "me"})
    assert asked == [("Work", "Dana Levi")] * 2 + [("Home", "Dana Levi")] and reply.acct is mac.work


def test_mac_a_list_of_drafts_looks_its_sender_up_once(mac):
    rows = [{"to": f"p{i}@example.com"} for i in range(20)]
    call("outlook_create_drafts", {"subject": "x", "body": "x", "rows": rows, "from_mailbox": "Team Support"})
    assert len(mac.made) == 20 and all(m.sender.get() == mac.made[0].sender.get() for m in mac.made) and len(mac.asked) <= 4


def test_mac_a_directory_that_does_not_answer_is_not_said_to_know_no_one(mac):
    """Only "no answer" (-1712): another error is an account without a directory."""
    CommandError = type("CommandError", (Exception,), {})
    app = mac.app()

    def fail(number):
        def ask(acct, for_name):
            exc = CommandError(f"Outlook got an error ({number})")
            exc.errornumber = number
            raise exc
        app.resolve_names = ask
    mac.app, mac._entries = lambda: app, type(mac)._entries.__get__(mac)
    fail(-1712)
    with pytest.raises(Exception) as said:
        draft(from_mailbox="Team Support")
    assert "knows no Exchange mailbox" not in str(said.value) and mac.made == []
    assert mac._entries(mac.work, "Ben") == []
    fail(-1728)
    with pytest.raises(OutlookError, match="knows no Exchange mailbox"):
        draft(from_mailbox="Support")
