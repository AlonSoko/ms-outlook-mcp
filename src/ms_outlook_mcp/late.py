"""Changes whose answer reached no one.

A dialog in Outlook (its security prompt, a sign-in) holds the call that ran
into it. The caller is told after the worker's time limit, or gives up sooner,
but the call is still inside Outlook and goes on once someone answers the
dialog. Making it again then would make a second event or send a second mail.

So such a call is remembered, and the same call (same tool, same arguments)
made again runs nothing the first time: it is refused, saying that the first
one still waits, or how it ended. The one after that runs. It is always an
error that says nothing was run, never the first one's result as if it were
new: things may have changed since.

On the Mac, Apple Events can give up waiting too. Then no one learns how the
call ended, so the same call is refused once with the advice to look.
"""

from __future__ import annotations

import json
import threading
import time
from concurrent.futures import Future
from dataclasses import dataclass, field
from typing import Any, Callable

from .errors import OutlookError, OutlookTimeout, no_answer, unexpected

KEEP = 600.0  # seconds after its end; the same call is taken as a new one then
SHOWN = 4000  # characters of its result


@dataclass(eq=False)
class _Call:
    tool: str
    key: str
    at: float = field(default_factory=time.monotonic)
    timed_out: bool = False
    outcome: Future = field(default_factory=Future)
    ended: float | None = None

    def ends_with(self, outcome: Future) -> None:
        self.outcome = outcome
        outcome.add_done_callback(lambda _: setattr(self, "ended", time.monotonic()))


_lock = threading.Lock()
_calls: list[_Call] = []  # those that run or wait, and those whose end no one was told


class Caller:
    """Who waits for the answer to one request, of one call or of several steps."""

    def __init__(self) -> None:
        self._gone = False
        self._answers: list[_Call] = []
        self._queued: Future | None = None

    def queued(self, future: Future) -> None:
        """A call is about to wait for its turn at Outlook."""
        with _lock:
            self._queued = future
            gone = self._gone
        if gone:
            future.cancel()

    def answered(self, call: _Call) -> None:
        """Under the lock: `call` ended in time."""
        (_calls if self._gone else self._answers).append(call)

    def leave(self) -> None:
        """The client cancelled the request: none of its answers arrive. A call
        that still waits for its turn is not run; one inside Outlook goes on."""
        with _lock:
            self._gone = True
            _calls.extend(self._answers)
            self._answers = []
            waiting = self._queued
        if waiting is not None:
            waiting.cancel()


def run(tool: str, params: Any, change: Callable[[], Any], caller: Caller) -> Any:
    """`change`'s result, unless the same call made before is not settled."""
    call = _Call(tool, params.model_dump_json())
    with _lock:
        now = time.monotonic()
        _calls[:] = [c for c in _calls if c.ended is None or now - c.ended < KEEP]
        same = next((c for c in _calls if (c.tool, c.key) == (tool, call.key)), None)
        if same is None:
            _calls.append(call)
        elif same.outcome.done():
            _calls.remove(same)  # told now
    if same is not None:
        raise OutlookError(_state(same))
    try:
        result = change()
    except OutlookTimeout as exc:
        with _lock:
            call.timed_out = True
            call.ends_with(exc.future)
        raise OutlookError(
            f"{exc.what} {tool} was not cancelled: it may still go through once the dialog is answered. "
            "Ask the user to answer it, then make the same call again: the first time, that runs nothing "
            "and tells how this one ended.") from None
    except BaseException as exc:
        if no_answer(exc):
            unknown: Future = Future()
            unknown.set_exception(exc)
            with _lock:
                call.ends_with(unknown)
            raise OutlookError(
                f"Outlook did not answer in time (Apple event timed out). {tool} may still go through, or have "
                "gone through already: ask the user to look in Outlook. Make the call again only if it did not. "
                "The first time, that runs nothing and says so.") from None
        with _lock:
            _calls.remove(call)
        raise
    done: Future = Future()
    done.set_result(result)
    with _lock:
        _calls.remove(call)
        call.ends_with(done)
        caller.answered(call)
    return result


def _state(c: _Call) -> str:
    said = f"Nothing was run now: the same {c.tool} call, made {time.monotonic() - c.at:.0f} s ago, "
    if not c.outcome.done():
        if not c.timed_out:
            return said + ("is still running. Wait for its answer; if that is lost, check in Outlook whether "
                           "it went through before making the call again.")
        return said + ("is still waiting in Outlook. A dialog there needs the user's answer. If there is none, "
                       "the call is stuck: restarting Outlook ends it, and if it is still refused then, "
                       "restart this MCP server.")
    exc = c.outcome.exception()
    if exc is not None and no_answer(exc):
        return said + ("got no answer from Outlook in time, so it may have gone through or still do so. Look in "
                       "Outlook, and make the call again only if it did not.")
    if exc is not None:
        why = str(exc) if isinstance(exc, OutlookError) else unexpected(exc)
        return said + f"failed in the end: {why.rstrip('.')}. Make the call again to retry."
    result = json.dumps(c.outcome.result(), ensure_ascii=False, default=str)
    if len(result) > SHOWN:
        result = result[:SHOWN] + "…"
    return said + ("went through after all. If it should be done once more, make the call again. "
                   f"Its result: {result}")
