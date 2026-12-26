"""The one error the tools raise: its text is what the user or model reads."""


class OutlookError(Exception):
    """A failure with a message that says what happened and what to do."""


class OutlookTimeout(OutlookError):
    """Outlook did not answer in time. The call was not taken back: it may
    still finish, and `future` then holds its result. `what` is the message
    without its advice to try again, for a caller with other advice."""

    def __init__(self, what: str, future):
        super().__init__(what, future)
        self.what = what
        self.future = future

    def __str__(self) -> str:
        return f"{self.what} Look at Outlook, close it, then try again."


def no_answer(exc: BaseException) -> bool:
    """Whether Apple Events gave up waiting for Outlook (-1712). Outlook still
    has the request, and may carry it out."""
    return type(exc).__name__ == "CommandError" and getattr(exc, "errornumber", None) == -1712


NOT_TRIED = "Not tried: Outlook had stopped answering."


def item_error(exc: Exception) -> str:
    """Why one item of a change to many was not done, in words; or that no one
    knows, when Outlook gave no answer for it."""
    if no_answer(exc):
        return ("Outlook did not answer in time (Apple event timed out): this one may have gone through, or still "
                "do so. Look in Outlook before trying it again.")
    return str(exc) if isinstance(exc, OutlookError) else unexpected(exc)


def _own_words(exc: Exception) -> str | None:
    """What Outlook itself said: a COM error's excepinfo, or an Apple event's message."""
    info = getattr(exc, "excepinfo", None)
    if isinstance(info, tuple) and len(info) > 2 and str(info[2] or "").strip():
        return str(info[2]).strip()
    code = getattr(exc, "hresult", None)
    if isinstance(code, int):  # a COM error in which Outlook says nothing
        code = info[5] if isinstance(info, tuple) and len(info) > 5 and info[5] else code
        return f"{str(getattr(exc, 'strerror', None) or 'an error').strip().rstrip('.')} (0x{code & 0xFFFFFFFF:08X})"
    if type(exc).__name__ == "CommandError":  # appscript: an Apple event failed
        lines = [x.strip() for x in str(exc).splitlines()]
        msg = next((x[len("MESSAGE:"):].strip() for x in lines if x.startswith("MESSAGE:")), None)
        code = next((x[len("OSERROR:"):].strip() for x in lines if x.startswith("OSERROR:")), None)
        if msg or code:
            return (msg or "an error") + (f" ({code})" if code else "")
    return None


def reason(exc: Exception) -> str:
    """Why something failed, for a sentence of ours."""
    return _own_words(exc) or str(exc) or type(exc).__name__


def unexpected(exc: Exception) -> str:
    """An error the tool did not foresee, in words."""
    return f"Outlook reported: {_own_words(exc) or f'{type(exc).__name__}: {exc}'}"
