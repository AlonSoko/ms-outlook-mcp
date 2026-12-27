"""What the rules look for and do, on stand-ins for Outlook's own objects."""
import pytest

from ms_outlook_mcp.backend import win
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import CreateRule, UpdateRule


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


# -- changing one that is there --------------------------------------------


class Who(list):
    """A condition's recipients, counted from 1."""

    Count, resolved = property(len), False

    def Remove(self, number):
        del self[number - 1]

    def Add(self, who):
        self.append(Name(who))

    def ResolveAll(self):
        self.resolved = True


class Store:
    DisplayName = "ana"

    def __init__(self, *rules, refuses=None):
        self.rules, self.saved, self.refuses = list(rules), 0, refuses

    def GetRules(self):
        store = self

        class Now(list):
            Count = property(len)

            def Save(self, show):
                assert show is False  # else a window with its progress
                if store.refuses:
                    raise RuntimeError(store.refuses)
                store.rules, store.saved = list(self), store.saved + 1

            def Remove(self, name):
                self[:] = [r for r in self if r.Name != name]
        return Now(self.rules)


def a_rule(name="Reports", conditions=None, actions=None):
    r = Rule(name, conditions={"From": {"Recipients": Who([Name("Ben")])}} if conditions is None else conditions,
             actions={"MoveToFolder": {"Folder": Folder("Work")}} if actions is None else actions)
    for x in (r.Conditions.From, r.Conditions.SentTo):
        x.__dict__.setdefault("Recipients", Who())
    return r


def change(b, monkeypatch, *rules, refuses=None, **fields):
    monkeypatch.setattr(win, "set_ref", setattr)
    store = Store(*rules, refuses=refuses)
    b._store, b._mail_folder, b._rule_people = lambda name: store, Folder, lambda people: people
    b._check_categories = lambda names: [n.title() for n in names]
    return store, lambda: b.update_rule(UpdateRule(**{"name": "Reports", **fields}))


@pytest.mark.parametrize("fields, conditions, actions", [
    ({"senders": ["dan@example.com", "eve@example.com"]}, {"senders": ["dan@example.com", "eve@example.com"]}, {"move_to": "ana/Work"}),
    ({"senders": [], "subject_contains": ["report"]}, {"subject_contains": ["report"]}, {"move_to": "ana/Work"}),
    ({"sent_to": ["team@example.com"], "body_contains": ["a", "b"]}, {"senders": ["Ben"], "sent_to": ["team@example.com"], "body_contains": ["a", "b"]}, {"move_to": "ana/Work"}),
    ({"has_attachment": True}, {"senders": ["Ben"], "has_attachment": True}, {"move_to": "ana/Work"}),
    ({"move_to": "Old"}, {"senders": ["Ben"]}, {"move_to": "ana/Old"}),
    ({"move_to": "", "copy_to": "Old"}, {"senders": ["Ben"]}, {"copy_to": "ana/Old"}),
    ({"categories": ["red"], "stop": True}, {"senders": ["Ben"]}, {"move_to": "ana/Work", "categories": ["Red"], "stop": True}),
    ({"move_to": "", "delete": True}, {"senders": ["Ben"]}, {"delete": True}),
])
def test_only_the_parts_given_change(b, monkeypatch, fields, conditions, actions):
    store, run = change(b, monkeypatch, a_rule(), **fields)
    out = run()
    assert out["conditions"] == conditions and out["actions"] == actions and store.saved == 1


def test_a_part_that_is_turned_off_again(b, monkeypatch):
    on = {"Enabled": True}
    rule = a_rule(conditions={"Subject": {"Text": ("x",)}, "HasAttachment": on}, actions={"AssignToCategory": {"Categories": ("Red",)}, "CopyToFolder": {"Folder": Folder("Old")}, "Stop": on, "PlaySound": on})
    _, run = change(b, monkeypatch, rule, has_attachment=False, categories=[], copy_to="", stop=False)
    out = run()
    assert out["conditions"] == {"subject_contains": ["x"]} and out["actions"] == {"other": ["play a sound"]}


def test_a_rules_name_place_and_state(b, monkeypatch):
    store, run = change(b, monkeypatch, a_rule(), a_rule("Other"), new_name="Weekly", enabled=False, order=9)
    out = run()
    assert (out["name"], out["enabled"], out["order"]) == ("Weekly", False, 2)  # there are only two
    _, run = change(b, monkeypatch, a_rule(), new_name="REPORTS")
    assert run()["name"] == "REPORTS"
    store, run = change(b, monkeypatch, a_rule(), a_rule("Other"), new_name="other")
    with pytest.raises(OutlookError, match="already a rule 'other'"):
        run()
    assert not store.saved


@pytest.mark.parametrize("fields", [{"new_name": "All"}, {"order": 1}, {"enabled": False}, {"stop": True}])
def test_a_rule_for_every_message_can_be_changed_in_other_ways(b, monkeypatch, fields):
    store, run = change(b, monkeypatch, a_rule(conditions={}), **fields)
    assert "conditions" not in run() and store.saved == 1


def test_a_rule_that_only_stops_can_be_changed_in_other_ways(b, monkeypatch):
    stops = {"actions": {"Stop": {"Enabled": True}}}
    _, run = change(b, monkeypatch, a_rule(**stops), new_name="Boss")
    assert run()["actions"] == {"stop": True}
    store, run = change(b, monkeypatch, a_rule(**stops), stop=False)
    with pytest.raises(OutlookError, match="no action left"):
        run()
    assert not store.saved


def test_a_rule_whose_actions_outlook_does_not_tell_can_be_changed_in_other_ways(b, monkeypatch):
    store, run = change(b, monkeypatch, a_rule(actions={}), new_name="Print")
    assert run()["name"] == "Print" and store.saved == 1


@pytest.mark.parametrize("rule, fields, words", [
    ({}, {"senders": []}, "no condition left"),
    ({}, {"move_to": ""}, "no action left"),
    ({}, {"move_to": "", "stop": True}, "no action left"),
    ({}, {"delete": True}, "The rule moves messages to a folder"),
    ({"actions": {"Delete": {"Enabled": True}}}, {"move_to": "Old"}, "both move the message"),
])
def test_a_rule_that_would_do_too_much_or_nothing_is_refused(b, monkeypatch, rule, fields, words):
    store, run = change(b, monkeypatch, a_rule(**rule), **fields)
    with pytest.raises(OutlookError, match=words) as e:
        run()
    assert not store.saved and "othing was changed" in " ".join(str(e.value).split())


def test_a_rule_that_moves_to_deleted_items(b, monkeypatch):
    moves = {"actions": {"MoveToFolder": {"Folder": Folder("bin")}, "PlaySound": {"Enabled": True}}}
    _, run = change(b, monkeypatch, a_rule(**moves), delete=True)
    assert run()["actions"]["delete"] is True
    _, run = change(b, monkeypatch, a_rule(**moves), delete=False)
    assert run()["actions"] == {"other": ["play a sound"]}


def test_a_change_that_outlook_refuses(b, monkeypatch):
    _, run = change(b, monkeypatch, a_rule(), refuses="too long", stop=True)
    with pytest.raises(OutlookError, match="Outlook refused the change, so nothing was changed: too long"):
        run()


def test_a_rule_is_turned_off_and_deleted_by_its_name(b, monkeypatch):
    store, _ = change(b, monkeypatch, a_rule(), a_rule("Other"))
    assert b.enable_rule(None, "reports", False) == {"name": "Reports", "enabled": False} and not store.rules[0].Enabled and store.saved == 1
    assert b.delete_rule(None, "REPORTS")["deleted"]["actions"] == {"move_to": "ana/Work"} and [r.Name for r in store.rules] == ["Other"]
    with pytest.raises(OutlookError, match="No rule 'Reports'. Rules: 'Other'"):
        b.delete_rule(None, "Reports")
    store, _ = change(b, monkeypatch, a_rule(), a_rule("reports"))
    for go in (lambda: b.delete_rule(None, "Reports"), lambda: b.enable_rule(None, "Reports", True)):
        with pytest.raises(OutlookError, match="2 rules are named"):
            go()
    assert not store.saved
