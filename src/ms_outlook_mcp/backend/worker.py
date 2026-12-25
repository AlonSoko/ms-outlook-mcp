"""One thread that talks to Outlook, and the queue that feeds it.

Outlook answers one caller at a time, and on Windows its objects belong to
the COM apartment of the thread that got them. So every call goes through one
worker thread, in order.

- A call waits up to QUEUE_WAIT to start, then up to its own budget to finish.
- A call the caller gave up on, or cancelled, before it started is never run later.
- A call stuck inside Outlook past its budget is abandoned with its thread,
  and a fresh thread takes over the queue behind it. It can still finish, when
  the dialog that held it is answered: OutlookTimeout carries its future.
"""

from __future__ import annotations

import logging
import queue
import threading
from concurrent.futures import Future
from concurrent.futures import TimeoutError as FutureTimeout
from dataclasses import dataclass, field
from typing import Any, Callable

from ..errors import OutlookError, OutlookTimeout

logger = logging.getLogger(__name__)

QUEUE_WAIT = 60.0
CALL_BUDGET = 60.0


@dataclass
class _Job:
    func: Callable[..., Any]
    args: tuple
    future: Future = field(default_factory=Future)
    started: threading.Event = field(default_factory=threading.Event)
    queue: queue.Queue | None = None  # the one it started from


class Worker:
    """A queue and a thread. `setup` and `teardown` run on the thread itself."""

    def __init__(self, setup: Callable[[], None] | None = None,
                 teardown: Callable[[], None] | None = None,
                 budget: float = CALL_BUDGET, queue_wait: float = QUEUE_WAIT):
        self._setup, self._teardown = setup, teardown
        self.budget, self.queue_wait = budget, queue_wait
        self._lock = threading.Lock()
        self._queue: queue.Queue[_Job | None] | None = None
        self._thread: threading.Thread | None = None
        self.generation = 0

    def _start(self) -> None:
        q: queue.Queue[_Job | None] = queue.Queue()
        self.generation += 1
        t = threading.Thread(target=self._loop, args=(q,), daemon=True,
                             name=f"outlook-worker-{self.generation}")
        self._queue, self._thread = q, t
        t.start()

    def _loop(self, q: queue.Queue) -> None:
        if self._setup:
            self._setup()
        try:
            while True:
                job = q.get()
                if job is None:
                    return
                if not job.future.set_running_or_notify_cancel():
                    continue  # the caller gave up before it started
                job.queue = q
                job.started.set()
                try:
                    job.future.set_result(job.func(*job.args))
                except BaseException as exc:  # noqa: BLE001 - handed to the caller
                    job.future.set_exception(exc)
                if q is not self._queue:
                    return  # replaced while this job ran: leave quietly
        finally:
            if self._teardown:
                try:
                    self._teardown()
                except Exception:  # noqa: BLE001
                    logger.exception("worker teardown failed")

    def call(self, func: Callable[..., Any], *args: Any, budget: float | None = None,
             queued: Callable[[Future], None] | None = None) -> Any:
        """Run `func(*args)` on the worker thread and return what it returns.
        `queued` gets the call's future before it is queued: cancelling that
        keeps the call from running, unless it has started."""
        job = _Job(func, args)
        job.future.add_done_callback(lambda _: job.started.set())  # a cancelled one stops waiting
        if queued:
            queued(job.future)
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                self._start()
            assert self._queue is not None
            self._queue.put(job)
        if not job.started.wait(self.queue_wait):
            if job.future.cancel():
                raise OutlookError(
                    f"Outlook did not get to this call within {self.queue_wait:.0f} s: "
                    "an earlier call is still running. Try again shortly.")
            job.started.wait()
        if job.future.cancelled():
            raise OutlookError("Cancelled before Outlook got to it: nothing was run.")
        limit = self.budget if budget is None else budget
        try:
            return job.future.result(timeout=limit)
        except FutureTimeout:
            with self._lock:
                if self._queue is job.queue:  # its thread was not replaced already
                    # Move what is still queued to a fresh thread; the stuck one
                    # is abandoned and exits when (if) Outlook lets it go.
                    rest = []
                    while True:
                        try:
                            rest.append(self._queue.get_nowait())
                        except queue.Empty:
                            break
                    self._start()
                    for j in rest:
                        if j is not None:
                            self._queue.put(j)
            raise OutlookTimeout(
                f"Outlook did not answer within {limit:.0f} s. A dialog may be open in "
                "Outlook (a sign-in, a security prompt or a message box).", job.future) from None

    def stop(self) -> None:
        with self._lock:
            if self._queue is not None:
                self._queue.put(None)
            self._queue = self._thread = None
