"""What the rules look for and do, on stand-ins for Outlook's own objects."""
import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import CreateRule


class Part:
    def __init__(self, type, **values):
        self.ConditionType = self.ActionType = type
        self.Enabled = bool(values)
        self.__dict__.update(values)


class Name:
    def __init__(self, name):
        self.Name = name


class Parts(list):
    """Every condition (or action) there is, turned on where it is given."""

    def __init__(self, names, **on):
        for number, (name, kind) in names.items():
            part = Part(kind, **on.get(name, {}))
            setattr(self, name, part)
            self.append(part)


CONDITIONS = {i: x for i, x in enumerate([("From", 1), ("Subject", 2), ("Body", 13), ("SentTo", 12), ("HasAttachment", 20), ("Importance", 6), ("ToMe", 5), ("New", 99)])}
ACTIONS = {i: x for i, x in enumerate([("MoveToFolder", 1), ("CopyToFolder", 5), ("AssignToCategory", 2), ("Delete", 3), ("Stop", 21), ("Forward", 6), ("Redirect", 8),
                                       ("PlaySound", 17), ("MarkRead", 19)])}


class Folder:
    def __init__(self, id):
        self.EntryID, self.Store = id, "store"


class Rule:
    Enabled, ExecutionOrder, RuleType, IsLocalRule = True, 1, 0, False

    def __init__(self, name="r", conditions=None, exceptions=None, actions=None):
        self.Name = name
        self.Conditions, self.Exceptions = Parts(CONDITIONS, **conditions or {}), Parts(CONDITIONS, **exceptions or {})
        self.Actions = Parts(ACTIONS, **actions or {})


@pytest.fixture
def b(monkeypatch):
    monkeypatch.setattr(win, "path_of", lambda f: "ana/" + f.EntryID)
    b = object.__new__(win.WinBackend)
    b._deleted_items = lambda store: Folder("bin")
    return b


def test_a_rule_says_its_exceptions_and_what_has_no_value_here(b):
    on = {"Enabled": True}
    out = b._rule_summary(Rule(conditions={"From": {"Recipients": [Name("Ben")]}, "Importance": on, "ToMe": on, "New": on},
                               exceptions={"Subject": {"Text": ("urgent",)}, "HasAttachment": on, "Importance": on},
                               actions={"MoveToFolder": {"Folder": Folder("Work")}, "Stop": on, "PlaySound": on, "MarkRead": on}))
    assert out["conditions"] == {"senders": ["Ben"], "other": ["importance", "my name in To", "unknown"]}
    assert out["exceptions"] == {"subject_contains": ["urgent"], "has_attachment": True, "other": ["importance"]}
    assert out["actions"] == {"move_to": "ana/Work", "stop": True, "other": ["play a sound", "mark as read"]}


def test_a_rule_with_every_value_shown(b):
    out = b._rule_summary(Rule(conditions={"Subject": {"Text": ("a", "b")}, "Body": {"Text": ("c",)}, "SentTo": {"Recipients": [Name("Team")]}},
                               actions={"CopyToFolder": {"Folder": Folder("Old")}, "AssignToCategory": {"Categories": ("Red",)}, "Forward": {"Recipients": [Name("Dan")]},
                                        "Redirect": {"Recipients": [Name("Eve")]}, "Delete": {"Enabled": True}}))
    assert out == {"name": "r", "enabled": True, "order": 1, "kind": "receive", "runs_on_server": True,
                   "conditions": {"subject_contains": ["a", "b"], "body_contains": ["c"], "sent_to": ["Team"]},
                   "actions": {"copy_to": "ana/Old", "categories": ["Red"], "forward_to": ["Dan"], "redirect_to": ["Eve"], "delete": True}}


def test_a_move_to_deleted_items_is_a_delete_and_a_folder_that_is_gone_is_said(b):
    assert b._rule_summary(Rule(actions={"MoveToFolder": {"Folder": Folder("bin")}}))["actions"] == {"delete": True}
    out = b._rule_summary(Rule(actions={"MoveToFolder": {"Folder": None}, "MarkRead": {"Enabled": True}}))["actions"]
    assert out == {"other": ["move_to (can't be read)", "mark as read"]}


def test_a_part_that_can_t_be_read_leaves_the_rest_of_the_rule(b):
    class Odd(Part):
        Enabled = property(lambda s: (_ for _ in ()).throw(RuntimeError("no")), lambda s, v: None)
    rule = Rule(actions={"Delete": {"Enabled": True}})
    rule.Conditions.insert(0, Odd(1))
    out = b._rule_summary(rule)
    assert out["conditions"] == {"other": ["unknown (can't be read)"]} and out["actions"] == {"delete": True}


def test_outlooks_numbers_for_what_a_rule_does():
    assert len(win.RULE_CONDITIONS) == 32 and len(win.RULE_ACTIONS) == 31
    assert [win.RULE_CONDITIONS[i] for i in (1, 2, 6, 12, 13, 20, 26, 31)] == [
        "senders", "subject_contains", "importance", "sent_to", "body_contains", "has_attachment", "meeting invitation or update", "from any RSS feed"]
    assert [win.RULE_ACTIONS[i] for i in (1, 2, 3, 5, 6, 8, 14, 21, 24, 30)] == [
        "move_to", "categories", "delete", "copy_to", "forward_to", "redirect_to", "importance", "stop", "desktop alert", "clear categories"]


class Rules(list):
    def __init__(self, fails):
        self.fails, self.saved = fails, []

    def Create(self, name, kind):
        rule = Rule(name)
        rule.Execute = self.run
        self.append(rule)
        return rule

    def run(self, show, folder):
        if self.fails:
            raise RuntimeError("The operation failed.")

    def Save(self, show):
        self.saved = [r.Name for r in self]


@pytest.mark.parametrize("fails", [True, False])
def test_a_rule_that_could_not_be_run_is_there_all_the_same(b, fails):
    rules = Rules(fails)
    b._store = lambda name: type("S", (), {"GetRules": lambda s: rules, "GetDefaultFolder": lambda s, n: Folder("Inbox")})()
    b._set_rule = lambda r, **kw: None
    out = b.create_rule(CreateRule(name="r", subject_contains=["x"], categories=[], stop=True, run_now=True))
    assert rules.saved == ["r"] and out["name"] == "r"
    if fails:
        assert "ran_on" not in out
        assert "The rule is saved, but running it on the Inbox failed: The operation failed." in out["not_run"] and "Don't create it again" in out["not_run"]
    else:
        assert out["ran_on"] == "ana/Inbox" and "not_run" not in out
    with pytest.raises(OutlookError, match="already a rule"):
        b.create_rule(CreateRule(name="R", subject_contains=["x"], stop=True))
