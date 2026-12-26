"""What must not be deleted for good, lost or read by accident, without Outlook."""

import json
import sys

import pytest

from ms_outlook_mcp.backend import replacing
from ms_outlook_mcp.backend.win import WinBackend
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.server import build
from ms_outlook_mcp.tools import call
from test_skeleton import fake, run, text  # noqa: F401 - `fake` is a fixture


# -- a signature's name is not a path -----------------------------------------
@pytest.fixture
def signatures(tmp_path):
    folder = tmp_path / "Signatures"
    (folder / "Work_files").mkdir(parents=True)
    (tmp_path / "secret.txt").write_text("secret")
    (tmp_path / "Signatures.txt").write_text("secret")
    (folder / "Work_files" / "notes.txt").write_text("secret")
    (folder / "Work.txt").write_text("Ana")
    (folder / "Dana Levi (dana@example.com).htm").write_text("<p>Dana</p>")
    (folder / "Old.rtf").write_text("{}")
    b = object.__new__(WinBackend)
    b._signature_dir = lambda: str(folder)
    return b, tmp_path


@pytest.mark.parametrize("name", ["../secret", "..\\secret", "Work_files/notes", "Work_files\\notes", "../Signatures", ".", "..", "./Work", "Nope"])
def test_only_a_listed_signature_is_read(signatures, name):
    b, _ = signatures
    for read in (b.get_signature, b._named_signature):  # a draft's `signature` too
        with pytest.raises(OutlookError, match="No signature .*Signatures: 'Dana Levi .dana@example.com.', 'Old', 'Work'"):
            read(name)


def test_a_whole_path_is_no_signature(signatures):
    b, top = signatures
    with pytest.raises(OutlookError, match="No signature"):
        b.get_signature(str(top / "secret"))


def test_the_signatures_there_are_read_as_before(signatures):
    b, _ = signatures
    assert b.get_signature("Work") == {"name": "Work", "text": "Ana"} == b.get_signature(" work ")
    assert b.get_signature("Dana Levi (dana@example.com)")["html"] == "<p>Dana</p>"
    with pytest.raises(OutlookError, match="'Old' has no .txt or .htm file to read"):
        b.get_signature("Old")


# -- Deleted Items on the Mac -------------------------------------------------
mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Mac backend needs appscript")


class Prop:
    def __init__(self, value):
        self.value = value

    def get(self):
        if isinstance(self.value, Exception):
            raise self.value
        return self.value


class CommandError(Exception):
    def __init__(self, number):
        super().__init__(f"Command failed:\n\t\tOSERROR: {number}\n\t\tMESSAGE: Can't get reference.")
        self.errornumber = number


class Folder:
    def __init__(self, id, inside, account):
        self.id, self.container, self.account = Prop(id), Prop(inside), Prop(account)
        self.mail_folders, self.name = Prop([]), Prop(f"f{id}")


@pytest.fixture
def mac():
    pytest.importorskip("appscript")
    from appscript import k

    from ms_outlook_mcp.backend.mac import MacBackend
    none = k.missing_value
    ben = type("Account", (), {})()
    root, local = Folder(121, none, ben), Folder(7, none, none)
    f = {"root": root, "local": local, "inbox": Folder(129, root, ben), "deleted": Folder(127, root, ben),
         **{n: Folder(i, local, none) for i, n in enumerate(("local inbox", "local outbox", "local sent", "local drafts", "local deleted", "local junk"), 1)}}
    f |= {"mine": Folder(142, root, ben), "inside deleted": Folder(140, f["deleted"], ben), "local folder": Folder(137, local, none), "inside local deleted": Folder(141, f["local deleted"], none)}
    ben.deleted_items = Prop(f["deleted"])
    b, gone = object.__new__(MacBackend), []
    b.app = lambda: type("App", (), {"on_my_computer": Prop(local), "mail_folders": type("Fs", (), {"ID": staticmethod(
        lambda i: next(x for x in f.values() if x.id.value == i))})})
    b._message = b._draft = lambda i: type("M", (), {"folder": Prop(f[i]), "subject": Prop("s"), "delete": lambda self: gone.append(i)})()
    b._mail_folder = lambda path: (ben, f[path])
    b._folder_path = lambda x: str(x.id.value)
    return b, f, ben, gone


@mac_only
def test_mac_deletes_nothing_for_good(mac):
    b, _, _, gone = mac
    out = b.delete_messages(["inbox", "deleted", "inside deleted", "local folder", "local deleted", "inside local deleted", "local drafts"])
    assert gone == ["inbox", "local folder", "local drafts"] and out["done"] == 3
    assert all("Already in Deleted Items: deleting it again is permanent" in x["error"] for x in out["failed"])
    for draft in ("deleted", "local deleted"):
        with pytest.raises(OutlookError, match="deleting it again is permanent"):
            b.discard_draft(draft)
    with pytest.raises(OutlookError, match="That folder is already in Deleted Items"):
        b._deletable("inside deleted")
    assert b._deletable("mine")[1].id.get() == 142


@mac_only
def test_mac_deletes_nothing_when_outlook_does_not_say_where_it_is(mac):
    b, f, ben, gone = mac
    said = "can't say whether that is in Deleted Items, where deleting is permanent, so it was not deleted"

    def refused(*ids):
        out = b.delete_messages(list(ids))
        return out["done"] == 0 and all(said in x["error"] for x in out["failed"])
    ben.deleted_items = Prop(CommandError(-1728))
    assert refused("inbox")
    from appscript import k
    ben.deleted_items = Prop(k.missing_value)  # an account that has none it can name
    assert refused("inbox") and "the account names no Deleted Items folder" in b.delete_messages(["inbox"])["failed"][0]["error"]
    ben.deleted_items = Prop(f["deleted"])
    f["inside deleted"].container = Prop(CommandError(-10000))  # halfway up
    assert refused("inside deleted")
    f["inside deleted"].container = Prop(f["deleted"])
    f["local deleted"].container = Prop(f["root"])  # a profile numbered another way
    assert refused("local folder")
    f["local deleted"].container = Prop(f["local"])
    f["root"].container = Prop(CommandError(-1728))  # nothing above it: another way to say that it is the top
    assert b.delete_messages(["mine"])["done"] == 1 and gone.pop() == "mine" and refused("inbox", "deleted") is False
    gone.clear()
    f["inbox"].account = Prop(CommandError(-1712))  # no answer: the rest would wait as long
    out = b.delete_messages(["inbox", "local folder"])
    assert [x["error"][:9] for x in out["failed"]] == ["Outlook d", "Not tried"] and gone == []


# -- a rule run on the Inbox, among other steps --------------------------------
RULE = {"name": "r", "subject_contains": ["x"], "run_now": True}


@pytest.mark.parametrize("inbox, rule, others, asks", [
    (8, {"delete": True}, 5, True),
    (8, {"move_to": "Mine/Old"}, 5, True),
    (8, {"delete": True}, 2, False),                             # 10 in all
    (8, {"delete": True}, 0, False),
    (0, {"delete": True}, 9, False),
    (8, {"categories": ["Red"]}, 5, False),                      # moves nothing
    (8, {"delete": True, "run_now": False}, 5, False),           # only new mail
    (8, {"delete": True, "confirmed_count": 8}, 5, False),       # the user agreed
    (8, {"delete": True, "confirmed_count": 3}, 5, True),        # to something else
])
@pytest.mark.parametrize("first", [True, False])
def test_a_rule_run_on_the_inbox_counts_with_the_other_steps(fake, inbox, rule, others, asks, first):  # noqa: F811
    made, asked = [], []
    fake.list_messages = lambda folder, limit, offset, unread, *_: asked.append(folder) or {"folder": folder, "total": inbox, "messages": []}
    fake.create_rule = lambda p: made.append("rule") or {"name": p.name}
    fake.delete_messages = lambda ids: made.append(len(ids)) or {"done": len(ids)}
    steps = [{"tool": "outlook_create_rule", "params": {**RULE, "store": "Team/Mail", **rule}}]
    if others:
        steps.insert(1 if first else 0, {"tool": "outlook_delete_messages", "params": {"ids": [f"m{i}" for i in range(others)]}})
    out = json.loads(text(run(build("catalog"), "outlook_run_steps", {"steps": steps, "stop_on_error": False})))["steps"]
    at = 0 if first or not others else 1
    assert ("rule" in made) != asks and set(asked) <= {"Team%2FMail/Inbox"}
    if asks:
        assert out[at]["error"] == ("With run_now this rule may take any of the 8 messages in the Inbox, and this run of steps moves or deletes 5 more: more "
                                    "than 10 in all, so it needs the user's agreement. If they agree, give this step confirmed_count 8. The rule was not made.")
    else:
        assert "error" not in out[at]


def in_steps(*steps):
    return json.loads(text(run(build("catalog"), "outlook_run_steps", {"steps": [{"tool": t, "params": p} for t, p in steps], "stop_on_error": False})))["steps"]


def test_a_rule_that_failed_may_have_taken_its_messages(fake):  # noqa: F811
    def slow(p):
        raise OutlookError("Outlook did not answer within 60 s")
    fake.list_messages = lambda folder, limit, offset, unread, *_: {"folder": folder, "total": 8, "messages": []}
    fake.create_rule = slow
    fake.folder_contents = lambda folder: {"folder": folder, "items": 8, "subfolders": 0}
    fake.delete_folder = lambda folder: pytest.fail("deleted")
    out = in_steps(("outlook_create_rule", {**RULE, "delete": True}), ("outlook_delete_folder", {"folder": "Old"}))
    assert "did not answer" in out[0]["error"] and "'Old' holds 8 messages, and this run of steps moves or deletes 8 more" in out[1]["error"]


def test_a_refused_rule_makes_no_room_for_the_next_one(fake):  # noqa: F811
    fake.list_messages = lambda folder, limit, offset, unread, *_: {"folder": folder, "total": 8, "messages": []}
    fake.create_rule = lambda p: pytest.fail("made")
    fake.delete_messages = lambda ids: {"done": len(ids)}
    rules = [("outlook_create_rule", {**RULE, "name": n, "delete": True}) for n in "ab"]
    out = in_steps(("outlook_delete_messages", {"ids": [f"m{i}" for i in range(5)]}), *rules)
    assert ["The rule was not made" in x.get("error", "") for x in out] == [False, True, True]


def test_an_inbox_is_counted_once_and_not_when_the_user_agreed(fake):  # noqa: F811
    gone = []
    fake.list_messages = lambda folder, limit, offset, unread, *_: {"folder": folder, "total": 6, "messages": []}
    fake.create_rule = lambda p: {"name": p.name}
    fake.folder_contents = lambda folder: {"folder": folder, "items": 6, "subfolders": 0}
    fake.delete_folder = lambda folder: gone.append(folder) or {"deleted": folder}
    rule = lambda **more: ("outlook_create_rule", {**RULE, "delete": True, **more})  # noqa: E731
    assert not [x for x in in_steps(rule(), rule(name="s")) if "error" in x]
    assert ["error" in x for x in in_steps(rule(), rule(store="Team"))] == [False, True]
    assert not [x for x in in_steps(rule(confirmed_count=6), ("outlook_delete_folder", {"folder": "Old"})) if "error" in x] and gone == ["Old"]


@pytest.mark.parametrize("rule, platform", [({"delete": True}, "macos"), ({"delete": True, "subject_contains": []}, "windows"),
                                            ({"delete": True, "move_to": "x"}, "windows")])
def test_nobody_is_asked_to_agree_to_a_rule_that_can_t_be_made(fake, rule, platform):  # noqa: F811
    fake.platform, fake.list_messages = platform, lambda *a: pytest.fail("looked")

    def none(p):
        raise OutlookError("no rules here")
    fake.create_rule, fake.delete_messages = none, lambda ids: {"done": len(ids)}
    out = in_steps(("outlook_delete_messages", {"ids": [f"m{i}" for i in range(9)]}), ("outlook_create_rule", {**RULE, **rule}))
    assert out[1]["error"].startswith(("no rules here", "Give at least one condition", "`delete` and `move_to`"))


def test_a_rule_and_a_folder_in_one_run(fake):  # noqa: F811
    fake.list_messages = lambda folder, limit, offset, unread, *_: {"folder": folder, "total": 6, "messages": []}
    fake.create_rule = lambda p: {"name": p.name}
    fake.folder_contents = lambda folder: {"folder": folder, "items": 6, "subfolders": 0}
    fake.delete_folder = lambda folder: pytest.fail("deleted")
    out = json.loads(text(run(build("catalog"), "outlook_run_steps", {"steps": [
        {"tool": "outlook_create_rule", "params": {**RULE, "delete": True}}, {"tool": "outlook_delete_folder", "params": {"folder": "Old"}}]})))["steps"]
    assert "error" not in out[0] and "'Old' holds 6 messages, and this run of steps moves or deletes 6 more" in out[1]["error"]


# -- the pictures of an HTML file ----------------------------------------------
def tree(folder):
    return {str(p.relative_to(folder)).replace("\\", "/"): p.read_text() for p in sorted(folder.rglob("*")) if p.is_file()}


@pytest.fixture(params=["_files", "-Dateien", ".files", "_קבצים"])
def saved(tmp_path, request):
    pics = tmp_path / ("Plan" + request.param)
    pics.mkdir()
    for name, said in (("filelist.xml", "list"), ("image001.png", "old picture"), ("mine.txt", "mine"), ("more/a.txt", "a")):
        (pics / name).parent.mkdir(exist_ok=True)
        (pics / name).write_text(said)
    (tmp_path / "Plan.html").write_text("old")
    for other in ("Plan 2_files", "Plan_old", "Planet_files"):  # another file's, and one that is no pictures folder
        (tmp_path / other).mkdir()
        (tmp_path / other / "a.txt").write_text("other")
    return tmp_path, pics


def test_the_pictures_come_back_when_the_new_file_is_not_written(saved):
    top, pics = saved
    before = tree(top)
    with pytest.raises(RuntimeError, match="boom"), replacing(str(top / "Plan.html")):
        assert len([p for p in top.iterdir() if "(old " in p.name]) == 2
        (top / "Plan.html").write_text("half")
        (pics / "image001.png").write_text("new picture")
        (pics / "filelist.xml").unlink()
        raise RuntimeError("boom")
    assert tree(top) == before


def test_no_copy_of_the_pictures_stays_when_it_is_written(saved):
    top, pics = saved
    with replacing(str(top / "Plan.html")) as left:
        (top / "Plan.html").write_text("new")
        (pics / "image001.png").write_text("new picture")
    out = tree(top)
    assert not left and not [n for n in out if "(old " in n] and out["Plan.html"] == "new"
    assert out[f"{pics.name}/image001.png"] == "new picture" and out[f"{pics.name}/mine.txt"] == "mine"


def test_nothing_is_replaced_when_the_pictures_cannot_be_kept(saved, monkeypatch):
    import shutil
    top, _ = saved
    before = tree(top)

    def full(a, b, **_):  # as copytree gives it
        raise shutil.Error([("a/image001.png", "b/image001.png", "No space left on device"), ("a/filelist.xml", "b/filelist.xml", "No space left on device")])
    monkeypatch.setattr(shutil, "copytree", full)
    with pytest.raises(OutlookError, match=r"was not replaced, since its pictures could not be kept .No space left on device.\.$"), replacing(str(top / "Plan.html")):
        raise AssertionError("not reached")
    assert tree(top) == before


def test_no_copy_stays_when_the_old_file_is_held_by_something(saved, monkeypatch):
    import os
    top, _ = saved
    before = tree(top)

    def locked(a, b):
        assert len([p for p in top.iterdir() if "(old " in p.name]) == 1  # the pictures' copy is made by now
        raise PermissionError(13, "in use")
    monkeypatch.setattr(os, "rename", locked)
    with pytest.raises(OutlookError, match="in use. and is as it was"), replacing(str(top / "Plan.html")):
        raise AssertionError("not reached")
    assert tree(top) == before


def test_the_error_says_where_pictures_are_that_could_not_be_put_back(saved, monkeypatch):
    import shutil
    top, pics = saved
    whole = shutil.copytree

    def one_way(a, b, *more, **named):
        if str(b) == str(pics):
            raise PermissionError(13, "in use")
        return whole(a, b, *more, **named)
    monkeypatch.setattr(shutil, "copytree", one_way)
    with pytest.raises(OutlookError, match=r"boom.*is as it was, but for its pictures, which are now in .*Plan \(old \w{6}\)"), replacing(str(top / "Plan.html")):
        raise RuntimeError("boom")
    kept = next(p for p in top.iterdir() if "(old " in p.name)
    assert tree(kept)["image001.png"] == "old picture" and (top / "Plan.html").read_text() == "old"


def test_a_picture_that_can_t_be_written_and_was_not_changed_is_no_trouble(saved):
    top, pics = saved
    (pics / "image001.png").chmod(0o444)  # as one that another program holds
    before = tree(top)
    with pytest.raises(RuntimeError, match="boom"), replacing(str(top / "Plan.html")):
        (pics / "filelist.xml").write_text("new")
        raise RuntimeError("boom")
    assert tree(top) == before
    with replacing(str(top / "Plan.html")) as left:
        (top / "Plan.html").write_text("new")
    assert not left and tree(top) == {**before, "Plan.html": "new"}


def test_a_picture_is_put_back_though_it_looks_the_same(saved):
    import os
    top, pics = saved
    before, at = tree(top), pics / "image001.png"
    with pytest.raises(RuntimeError, match="boom"), replacing(str(top / "Plan.html")):
        was = at.stat()
        at.write_text("new picture")  # as long as the old one, and with its time
        os.utime(at, ns=(was.st_atime_ns, was.st_mtime_ns))
        raise RuntimeError("boom")
    assert tree(top) == before


def test_what_could_not_be_removed_is_told(saved, monkeypatch):
    import shutil
    import time
    top, _ = saved
    monkeypatch.setattr(time, "sleep", lambda s: None)
    monkeypatch.setattr(shutil, "rmtree", lambda *a, **k: (_ for _ in ()).throw(PermissionError(13, "in use")))
    with replacing(str(top / "Plan.html")) as left:
        (top / "Plan.html").write_text("new")
    copy = next(p for p in top.iterdir() if "(old " in p.name)
    assert copy.is_dir() and left == {"note": f"What was there before could not be deleted, and is now {copy}."}


def test_the_error_says_where_everything_is_when_nothing_can_be_put_back(saved, monkeypatch):
    import os
    top, _ = saved

    def locked(a, b):
        raise PermissionError(13, "in use")
    monkeypatch.setattr(os, "replace", locked)
    with pytest.raises(OutlookError, match=r"boom.*The file that was there is now .*Plan \(old \w{6}\)\.html, and its pictures are in .*Plan \(old \w{6}\)[_.-]\w+\.$"), \
            replacing(str(top / "Plan.html")):
        raise RuntimeError("boom")
    assert len([p for p in top.iterdir() if "(old " in p.name]) == 2


def test_another_file_s_pictures_are_left_out(tmp_path):
    from ms_outlook_mcp.backend import _pictures
    for name in ("Plan_files", "Plan-B_files", "Plan.v2_files", "Plan_2_files", "Plan2_files", "plan-Dateien"):
        (tmp_path / name).mkdir()
        (tmp_path / name / "filelist.xml").write_text("x")
    assert sorted(p.rsplit("/", 1)[-1].rsplit("\\", 1)[-1] for p in _pictures(str(tmp_path / "Plan.html"))) == ["Plan_files", "plan-Dateien"]


def test_a_folder_that_can_t_be_looked_into(saved, monkeypatch):
    import os
    top, _ = saved

    def denied(at):
        raise PermissionError(13, "denied")
    with monkeypatch.context() as m:
        m.setattr(os, "listdir", denied)
        with replacing(str(top / "Plan.html")):
            (top / "Plan.html").write_text("new")
    assert (top / "Plan.html").read_text() == "new"


def test_only_an_html_file_has_a_pictures_folder(saved):
    top, _ = saved
    (top / "Plan.msg").write_text("old")
    with replacing(str(top / "Plan.msg")):
        assert len([p for p in top.iterdir() if "(old " in p.name]) == 1
        (top / "Plan.msg").write_text("new")
