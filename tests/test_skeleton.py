"""The parts that need no Outlook: the worker, the tools layer, the server."""

from __future__ import annotations

import asyncio
import threading
import time

import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.server import build, describe
from ms_outlook_mcp.tools import TOOLS, call, offered


class FakeBackend:
    platform = "fake"

    def __init__(self):
        self.calls = []
        self.threads = set()

    def setup_thread(self):
        pass

    def teardown_thread(self):
        pass

    def status(self):
        self.threads.add(threading.get_ident())
        return {"platform": "fake", "stores": [{"name": "Mine", "kind": "mailbox"}]}

    def list_folders(self, store, with_counts, depth, refresh=False):
        self.calls.append(("folders", store, with_counts, depth))
        return {"folders": [{"path": "Mine/Inbox", "type": "mail"}]}

    def list_messages(self, folder, limit, offset, unread_only, preview):
        self.calls.append(("messages", folder, limit, offset, unread_only, preview))
        if folder == "Mine/Nope":
            raise OutlookError("No folder 'Nope' there. Folders: 'Inbox'.")
        return {"folder": folder, "total": 0, "offset": offset, "messages": []}


@pytest.fixture
def fake():
    f = FakeBackend()
    be.use(f, Worker(budget=2, queue_wait=2))
    yield f
    be.worker().stop()


# -- worker -------------------------------------------------------------------
def test_calls_run_on_one_thread_in_order():
    w = Worker()
    seen = []
    for i in range(5):
        w.call(lambda i=i: seen.append((i, threading.get_ident())))
    assert [i for i, _ in seen] == list(range(5))
    assert len({t for _, t in seen}) == 1
    assert seen[0][1] != threading.get_ident()
    w.stop()


def test_errors_reach_the_caller():
    w = Worker()
    with pytest.raises(ZeroDivisionError):
        w.call(lambda: 1 / 0)
    assert w.call(lambda: 7) == 7  # the thread survived
    w.stop()


def test_a_stuck_call_is_abandoned_and_the_queue_moves_on():
    w = Worker(budget=0.3)
    release = threading.Event()
    with pytest.raises(OutlookError, match="did not answer within"):
        w.call(release.wait)
    first = w.generation
    assert w.call(lambda: "after") == "after"
    assert w.generation == first  # replaced once, at the timeout
    release.set()
    w.stop()


def test_a_call_that_never_started_is_not_run_later():
    w = Worker(budget=5, queue_wait=0.2)
    release = threading.Event()
    ran = []
    t = threading.Thread(target=lambda: w.call(release.wait), daemon=True)
    t.start()
    time.sleep(0.05)
    with pytest.raises(OutlookError, match="did not get to this call"):
        w.call(lambda: ran.append(1))
    release.set()
    t.join(2)
    w.call(lambda: None)  # drain
    assert ran == []
    w.stop()


def test_a_second_stuck_call_is_abandoned_too():
    """The one waiting behind a stuck call moves to the new thread, and can get stuck there."""
    w = Worker(budget=0.2, queue_wait=2)
    release = threading.Event()
    said = []

    def stuck():
        try:
            w.call(release.wait)
        except OutlookError as e:
            said.append(str(e))
    ts = [threading.Thread(target=stuck, daemon=True) for _ in range(2)]
    for t in ts:
        t.start()
    for t in ts:
        t.join(5)
    assert len(said) == 2 and all("did not answer within" in x for x in said)
    assert w.call(lambda: "after") == "after"
    release.set()
    w.stop()


# -- tools --------------------------------------------------------------------
def test_tools_validate_and_pass_their_arguments(fake):
    assert call("outlook_list_messages", {"folder": "Mine/Inbox", "limit": 5})["folder"] == "Mine/Inbox"
    assert fake.calls[-1] == ("messages", "Mine/Inbox", 5, 0, False, 100)
    call("outlook_list_folders", {})
    assert fake.calls[-1] == ("folders", None, False, 10)


def test_unknown_arguments_and_tools_are_refused(fake):
    from pydantic import ValidationError
    with pytest.raises(ValidationError):
        call("outlook_list_messages", {"folder": "Inbox", "colour": "red"})
    with pytest.raises(OutlookError, match="No tool named 'outlook_nope'"):
        call("outlook_nope", {})


def test_split_path():
    assert be.split_path("Mine\\Inbox//Projects/") == ["Mine", "Inbox", "Projects"]
    with pytest.raises(OutlookError, match="folder path is needed"):
        be.split_path(" / ")


# -- server -------------------------------------------------------------------
def run(server, name, args):
    return asyncio.run(server.call_tool(name, args))


def text(result):
    blocks = result[0] if isinstance(result, tuple) else getattr(result, "content", result)
    return "".join(getattr(b, "text", "") for b in blocks)


def test_catalog_mode_offers_three_tools_and_reaches_all():
    names = {t.name for t in asyncio.run(build("catalog").list_tools())}
    assert names == {"outlook_describe", "outlook_run", "outlook_run_steps"}
    assert {d["name"] for d in describe()} == set(offered()) and all(describe([name]) for name in TOOLS)
    detail = describe(["outlook_list_messages"])[0]
    assert set(detail["arguments"]) == {"folder", "limit", "offset", "unread_only", "preview_chars"}


def test_full_mode_registers_every_tool():
    names = {t.name for t in asyncio.run(build("full").list_tools())}
    assert names == set(offered()) and len(names) > 50


def test_the_tool_mode_comes_from_outlook_tool_mode(monkeypatch):
    from ms_outlook_mcp.server import tool_mode

    monkeypatch.delenv("OUTLOOK_MCP_TOOLS", raising=False)
    monkeypatch.delenv("OUTLOOK_TOOL_MODE", raising=False)
    assert tool_mode() == "catalog"
    monkeypatch.setenv("OUTLOOK_TOOL_MODE", " Full ")
    assert tool_mode() == "full"
    monkeypatch.setenv("OUTLOOK_TOOL_MODE", "everything")
    with pytest.raises(SystemExit, match="OUTLOOK_TOOL_MODE must be 'catalog' or 'full'"):
        tool_mode()


def test_the_old_setting_still_works_with_a_warning(monkeypatch, caplog):
    """OUTLOOK_MCP_TOOLS=all was the spelling up to 0.4.x."""
    from ms_outlook_mcp.server import tool_mode

    monkeypatch.delenv("OUTLOOK_TOOL_MODE", raising=False)
    monkeypatch.setenv("OUTLOOK_MCP_TOOLS", "all")
    with caplog.at_level("WARNING", logger="ms-outlook-mcp"):
        assert tool_mode() == "full"
    assert "OUTLOOK_MCP_TOOLS=all is now OUTLOOK_TOOL_MODE=full" in caplog.text
    monkeypatch.setenv("OUTLOOK_MCP_TOOLS", "catalog")
    caplog.clear()
    with caplog.at_level("WARNING", logger="ms-outlook-mcp"):
        assert tool_mode() == "catalog"
    assert "OUTLOOK_MCP_TOOLS=catalog is now OUTLOOK_TOOL_MODE=catalog" in caplog.text
    monkeypatch.setenv("OUTLOOK_MCP_TOOLS", "nope")
    with pytest.raises(SystemExit, match="OUTLOOK_MCP_TOOLS must be"):
        tool_mode()
    monkeypatch.setenv("OUTLOOK_MCP_TOOLS", "all")
    # The new name wins when both are set.
    monkeypatch.setenv("OUTLOOK_TOOL_MODE", "catalog")
    assert tool_mode() == "catalog"


def test_run_returns_results_and_readable_errors(fake):
    server = build("catalog")
    ok = text(run(server, "outlook_run", {"tool": "outlook_get_status"}))
    assert '"platform"' in ok and "fake" in ok
    with pytest.raises(Exception, match="No folder 'Nope'"):
        run(server, "outlook_run", {"tool": "outlook_list_messages", "params": {"folder": "Mine/Nope"}})
    with pytest.raises(Exception, match="Invalid arguments: limit"):
        run(server, "outlook_run", {"tool": "outlook_list_messages", "params": {"limit": 0}})


def test_run_steps_stops_at_the_first_error(fake):
    server = build("catalog")
    out = text(run(server, "outlook_run_steps", {"steps": [
        {"tool": "outlook_list_folders"},
        {"tool": "outlook_list_messages", "params": {"folder": "Mine/Nope"}},
        {"tool": "outlook_get_status"},
    ]}))
    assert "No folder 'Nope'" in out
    assert "outlook_get_status" not in out


@pytest.mark.parametrize("mode, tool, arguments, says", [
    ("catalog", "outlook_run", {"tool": "outlook_list_messages", "arguments": {"folder": "Mine/Inbox"}},
     "outlook_run has no 'arguments'. It takes 'tool', 'params'. The Outlook tool's own arguments go inside"),
    ("catalog", "outlook_run", {"tool": "outlook_list_messages", "folder": "Mine/Inbox"}, "outlook_run has no 'folder'"),
    ("catalog", "outlook_run_steps", {"steps": [], "stop": True}, "outlook_run_steps has no 'stop'. It takes 'steps', 'stop_on_error'."),
    ("catalog", "outlook_describe", {"name": "outlook_reply"}, "outlook_describe has no 'name'. It takes 'names'."),
    ("full", "outlook_list_messages", {"folder": "Mine/Inbox"}, "outlook_list_messages has no 'folder'. It takes 'params'."),
])
def test_an_argument_the_tool_does_not_have_is_refused(fake, mode, tool, arguments, says):
    """The MCP library drops it, and the call would run without it."""
    with pytest.raises(Exception, match="^Nothing was run: ") as e:
        run(build(mode), tool, arguments)
    assert says in str(e.value)
    assert not fake.calls


def test_a_step_with_an_argument_in_the_wrong_place_is_not_run(fake):
    out = text(run(build("catalog"), "outlook_run_steps", {"steps": [
        {"tool": "outlook_list_messages", "folder": "Mine/Inbox"}, {"tool": "outlook_get_status"}]}))
    assert "a step has no 'folder'" in out and "platform" not in out
    assert not fake.calls


@pytest.mark.parametrize("stop", [True, False])
def test_a_step_that_failed_for_some_items_stops_the_run(fake, stop):
    """Else a folder is deleted with the messages that could not be moved out of it."""
    import json
    deleted = []

    def move(ids, folder):
        def one(i):
            if i == "2":
                raise OutlookError("Access denied.")
        return be.each(ids, one)
    fake.move_messages = move
    fake.delete_folder = lambda folder: deleted.append(folder) or {"deleted": folder}
    fake.folder_contents = lambda folder: {"folder": folder, "items": 1, "subfolders": 0}
    out = json.loads(text(run(build("catalog"), "outlook_run_steps", {"stop_on_error": stop, "steps": [
        {"tool": "outlook_move_messages", "params": {"ids": ["1", "2"], "folder": "Mine/Archive"}},
        {"tool": "outlook_delete_folder", "params": {"folder": "Mine/Old"}}]})))["steps"]
    assert out[0]["result"]["done"] == 1
    if stop:
        assert out[0]["stopped"] == "1 of its items failed, so the 1 step(s) after it were not run."
    assert len(out) == (1 if stop else 2) and deleted == ([] if stop else ["Mine/Old"])


def test_unexpected_errors_keep_outlooks_words():
    from ms_outlook_mcp.server import unexpected

    class ComError(Exception):
        excepinfo = (4096, "Microsoft Outlook", "Network problems are preventing connection to Microsoft Exchange.", None, 0, -1)
    assert unexpected(ComError()) == ("Outlook reported: Network problems are preventing "
                                      "connection to Microsoft Exchange.")
    assert unexpected(KeyError("x")) == "Outlook reported: KeyError: 'x'"


@pytest.mark.parametrize("mode", ["catalog", "full"])
def test_the_handshake_names_the_package_version(mode):
    from ms_outlook_mcp import __version__

    server = build(mode)
    lowlevel = getattr(server, "_lowlevel_server", None) or server._mcp_server
    options = lowlevel.create_initialization_options()
    assert options.server_name == "outlook"
    assert __version__
    assert options.server_version == __version__


def test_describe_gives_the_fields_of_nested_arguments():
    import json
    event, draft, all_ = describe(["outlook_create_event"])[0], describe(["outlook_update_draft"])[0], describe(sorted(TOOLS))
    assert "$ref" not in json.dumps(all_)
    repeat = next(x for x in event["arguments"]["recurrence"]["anyOf"] if x.get("type") == "object")
    assert {"every", "interval", "days", "which", "count", "until"} == set(repeat["properties"]) and repeat["required"] == ["every"]
    assert {"find", "replace", "every"} <= set(draft["arguments"]["edits"]["items"]["properties"])


def test_a_run_of_steps_with_too_many_deletes_runs_nothing(fake):
    with pytest.raises(Exception, match="12 messages in all"):
        run(build("catalog"), "outlook_run_steps", {"steps": [{"tool": "outlook_get_status"}, *(
            {"tool": "outlook_delete_messages", "params": {"ids": [f"{a}{i}" for i in range(6)]}} for a in "ab")]})
    assert not fake.calls


@pytest.mark.parametrize("steps, deleted, words", [
    ([("F", 6), ("G", 6)], ["F"], "'G' holds 6 messages, and this run of steps moves or deletes 6 more"),
    ([("F", 6), 5], [], "'F' holds 6 messages, and this run of steps moves or deletes 5 more"),
    ([("F", 6), ("G", 6, 6)], ["F", "G"], ""),       # the user agreed to the second
    ([("F", 6, 6), ("G", 6)], ["F", "G"], ""),       # or to the first: the order makes no difference
    ([("F", 6), ("G", 0), ("H", 4)], ["F", "G", "H"], ""),
])
def test_folder_deletes_are_counted_over_a_run(fake, steps, deleted, words):
    import json
    holds, run_, gone = {}, [], []
    for s in steps:
        if isinstance(s, int):
            run_.append({"tool": "outlook_delete_messages", "params": {"ids": [f"m{i}" for i in range(s)]}})
        else:
            holds[s[0]] = s[1]
            run_.append({"tool": "outlook_delete_folder", "params": {"folder": s[0], **({"confirmed_count": s[2]} if len(s) > 2 else {})}})
    fake.folder_contents = lambda folder: {"folder": folder, "items": holds[folder], "subfolders": 0}
    fake.delete_folder = lambda folder: gone.append(folder) or {"deleted": folder}
    fake.delete_messages = lambda ids: gone.append(len(ids)) or {"done": len(ids)}
    out = json.loads(text(run(build("catalog"), "outlook_run_steps", {"steps": run_})))["steps"]
    assert gone == deleted and words in out[-1].get("error", "")
    assert bool(words) == ("error" in out[-1])
