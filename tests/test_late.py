"""A change whose answer reached no one is not made twice by repeating it."""

import threading
import time

import anyio
import pytest

from ms_outlook_mcp import backend as be
from ms_outlook_mcp import late, server
from ms_outlook_mcp.backend.worker import Worker
from ms_outlook_mcp.errors import OutlookError
from ms_outlook_mcp.tools import call

EVENT = {"subject": "Plan", "start": "2027-03-01T09:00", "end": "2027-03-01T10:00"}


class Backend:
    """create_event waits for `dialog`, as behind Outlook's security prompt."""
    platform = "windows"

    def __init__(self):
        self.dialog, self.inside = threading.Event(), threading.Event()
        self.made, self.fail = [], None

    def setup_thread(self): ...
    def teardown_thread(self): ...

    def create_event(self, *args, **kwargs):
        self.inside.set()
        self.dialog.wait(5)
        if self.fail:
            raise self.fail
        self.made.append(1)
        return {"id": f"E{len(self.made)}"}

    def create_category(self, *args, **kwargs):
        self.made.append("category")
        return {"name": "Red"}

    def list_messages(self, *args):
        self.dialog.wait(5)
        return {"messages": []}


@pytest.fixture
def outlook():
    late._calls.clear()
    b = Backend()
    be.use(b, Worker(budget=0.1, queue_wait=2))
    yield b
    b.dialog.set()
    be.worker().stop()
    late._calls.clear()


def until(true):
    end = time.monotonic() + 5
    while not true():
        assert time.monotonic() < end, "waited too long"
        time.sleep(0.005)


def times_out(outlook):
    outlook.dialog.clear()
    with pytest.raises(OutlookError, match="was not cancelled: it may still go through") as e:
        call("outlook_create_event", EVENT)
    assert "a message box). outlook_create_event was not cancelled" in str(e.value)


def answer(outlook):
    """The user answers the dialog, and the waiting call ends."""
    outlook.dialog.set()
    until(lambda: all(c.ended for c in late._calls))


def refused(says, arguments=EVENT):
    with pytest.raises(OutlookError, match="^Nothing was run now: the same outlook_create_event call") as e:
        call("outlook_create_event", arguments)
    assert says in str(e.value)


def test_repeating_it_tells_how_the_first_ended_and_then_runs(outlook):
    times_out(outlook)
    refused("still waiting in Outlook")
    refused("still waiting in Outlook")
    answer(outlook)
    refused('went through after all. If it should be done once more, make the call again. Its result: {"id": "E1"}')
    assert outlook.made == [1]
    assert call("outlook_create_event", EVENT) == {"id": "E2"}
    assert not late._calls


def test_one_that_failed_in_the_end(outlook):
    outlook.fail = OutlookError("Access denied.")
    times_out(outlook)
    answer(outlook)
    refused("failed in the end: Access denied. Make the call again to retry.")
    outlook.fail = None
    assert call("outlook_create_event", EVENT) == {"id": "E1"}


def test_another_change_and_a_later_one_run(outlook, monkeypatch):
    times_out(outlook)
    answer(outlook)
    assert call("outlook_create_event", {**EVENT, "subject": "Other"}) == {"id": "E2"}
    monkeypatch.setattr(late, "KEEP", 0.0)
    assert call("outlook_create_event", EVENT) == {"id": "E3"}


def test_reading_can_simply_be_tried_again(outlook):
    for _ in range(2):
        with pytest.raises(OutlookError, match="Look at Outlook, close it, then try again"):
            call("outlook_list_messages", {"folder": "Inbox"})
    assert not late._calls


def test_answers_that_arrived_are_not_remembered(outlook):
    outlook.dialog.set()
    assert call("outlook_create_event", EVENT) == {"id": "E1"}
    assert call("outlook_create_event", EVENT) == {"id": "E2"}
    outlook.fail = OutlookError("No")
    for _ in range(2):
        with pytest.raises(OutlookError, match="^No$"):
            call("outlook_create_event", EVENT)
    assert not late._calls


def test_of_identical_calls_at_once_one_runs(outlook):
    be.worker().budget = 5
    said = []

    def run():
        try:
            said.append(call("outlook_create_event", EVENT))
        except OutlookError as e:
            said.append(str(e))
    ts = [threading.Thread(target=run) for _ in range(20)]
    for t in ts:
        t.start()
    until(lambda: len(said) == 19)
    outlook.dialog.set()
    for t in ts:
        t.join(5)
    assert outlook.made == [1] and said.count({"id": "E1"}) == 1
    assert sum("is still running" in str(x) for x in said) == 19


def cancelled(outlook, ask):
    """The client gives up on `ask` while create_event is inside Outlook."""
    be.worker().budget = 5

    async def main():
        async with anyio.create_task_group() as group:
            group.start_soon(ask)
            while not outlook.inside.is_set():
                await anyio.sleep(0.005)
            group.cancel_scope.cancel()
    anyio.run(main)


def test_a_client_that_gave_up_before_the_time_limit(outlook):
    async def ask():
        await server.run_tool("outlook_create_event", EVENT)
    cancelled(outlook, ask)
    refused("is still running")
    outlook.dialog.set()
    until(lambda: late._calls[0].ended)
    refused("went through after all")
    assert outlook.made == [1]
    assert call("outlook_create_event", EVENT) == {"id": "E2"}


def test_the_steps_before_the_one_given_up_on_are_remembered_too(outlook):
    async def ask():
        await server.build("catalog").call_tool("outlook_run_steps", {"steps": [
            {"tool": "outlook_create_category", "params": {"name": "Red"}},
            {"tool": "outlook_create_event", "params": EVENT}]})
    cancelled(outlook, ask)
    outlook.dialog.set()
    until(lambda: len(late._calls) == 2 and all(c.ended for c in late._calls))
    with pytest.raises(OutlookError, match="same outlook_create_category call.*went through after all"):
        call("outlook_create_category", {"name": "Red"})
    refused("went through after all")
    assert outlook.made == ["category", 1]


def test_a_long_result_is_cut(outlook):
    c = late._Call("t", "k")
    c.outcome.set_result({"text": "x" * 9000})
    assert late._state(c).endswith("x…") and len(late._state(c)) < late.SHOWN + 300


def test_a_change_cancelled_while_it_waits_for_its_turn_never_runs(outlook):
    """Behind another call: it has not reached Outlook, so nothing is left to finish."""
    be.worker().budget = be.worker().queue_wait = 5
    blocker = threading.Thread(target=lambda: call("outlook_list_messages", {}), daemon=True)
    blocker.start()
    until(lambda: be.worker()._queue is not None and be.worker()._queue.empty())

    async def main():
        async with anyio.create_task_group() as group:
            async def ask():
                await server.run_tool("outlook_create_event", EVENT)
            group.start_soon(ask)
            while be.worker()._queue.empty():
                await anyio.sleep(0.005)
            group.cancel_scope.cancel()
    anyio.run(main)
    until(lambda: not late._calls)  # forgotten at once, not after the queue's wait
    outlook.dialog.set()
    blocker.join(5)
    be.worker().call(lambda: None)  # whatever was queued had its turn
    assert outlook.made == []
    assert call("outlook_create_event", EVENT) == {"id": "E1"}


class CommandError(Exception):
    """appscript's, as it is when Apple Events gave up waiting."""
    errornumber = -1712

    def __str__(self):
        return "Command failed:\n\t\tOSERROR: -1712\n\t\tMESSAGE: Apple event timed out."


def test_no_answer_to_an_apple_event_is_not_called_a_failure(outlook):
    """Outlook still has the request: made again, a meeting could be answered twice."""
    outlook.dialog.set()
    outlook.fail = CommandError()
    with pytest.raises(OutlookError, match="may still go through, or have gone through already"):
        call("outlook_create_event", EVENT)
    outlook.fail = None
    refused("got no answer from Outlook in time, so it may have gone through")
    assert call("outlook_create_event", EVENT) == {"id": "E1"}


def test_one_of_many_without_an_answer_is_not_called_a_failure():
    from ms_outlook_mcp.backend import each

    def work(id):
        if id == "2":
            raise CommandError()
    out = each(["1", "2", "3"], work)
    assert out["done"] == 1 and [x["id"] for x in out["failed"]] == ["2", "3"]
    assert "this one may have gone through" in out["failed"][0]["error"]
    assert out["failed"][1]["error"].startswith("Not tried")  # it would only wait as long again


def test_an_apple_event_that_gave_up_after_the_time_limit(outlook):
    outlook.fail = CommandError()
    times_out(outlook)
    answer(outlook)
    refused("make the call again only if it did not")
