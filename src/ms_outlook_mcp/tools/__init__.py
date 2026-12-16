"""Every tool: a name, a description, a pydantic model of its arguments and a
function that runs on the Outlook worker thread.

The server registers them as MCP tools (direct mode) or runs them through
outlook_describe and outlook_run (catalog mode).
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable

from pydantic import BaseModel, ConfigDict, Field

from .. import backend as be


class Params(BaseModel):
    model_config = ConfigDict(extra="forbid")


@dataclass(frozen=True)
class Tool:
    name: str
    description: str
    params: type[Params]
    run: Callable[[Any], Any]
    read_only: bool = True


TOOLS: dict[str, Tool] = {}


def tool(name: str, params: type[Params], read_only: bool = True):
    def register(func: Callable[[Any], Any]) -> Callable[[Any], Any]:
        TOOLS[name] = Tool(name, (func.__doc__ or "").strip(), params, func, read_only)
        return func
    return register


# -- status -------------------------------------------------------------------
class NoParams(Params):
    pass


@tool("outlook_get_status", NoParams)
def get_status(p: NoParams) -> dict[str, Any]:
    """Which Outlook is running, its accounts and its stores (mailboxes, shared
    mailboxes, local files). Store names are the first part of a folder path."""
    return be.backend().status()


# -- folders ------------------------------------------------------------------
class ListFolders(Params):
    store: str | None = Field(None, description="A store or account name from outlook_get_status; all stores if left out.")
    with_counts: bool = Field(False, description="Also count items and unread items. Slow on shared mailboxes, which are read live from the server.")
    depth: int = Field(10, ge=1, le=50, description="How many folder levels to go down.")


@tool("outlook_list_folders", ListFolders)
def list_folders(p: ListFolders) -> dict[str, Any]:
    """The folders of one store or all of them, as paths ("<store>/Inbox/Projects")
    with their type (mail, calendar, contacts, tasks, notes)."""
    return {"folders": be.backend().list_folders(p.store, p.with_counts, p.depth)}


# -- messages -----------------------------------------------------------------
class ListMessages(Params):
    folder: str = Field("Inbox", description="A folder path: \"Inbox\", or \"<store>/Inbox/Projects\".")
    limit: int = Field(25, ge=1, le=500, description="How many messages to return, newest first.")
    offset: int = Field(0, ge=0, description="How many of the newest to skip, to page through a folder.")
    unread_only: bool = Field(False, description="Only unread messages.")


@tool("outlook_list_messages", ListMessages)
def list_messages(p: ListMessages) -> dict[str, Any]:
    """Messages in a folder, newest first: subject, sender, time received, read
    state, categories. `total` is how many match, for paging with `offset`."""
    return be.backend().list_messages(p.folder, p.limit, p.offset, p.unread_only)


def call(name: str, arguments: dict[str, Any] | None) -> Any:
    """Validate `arguments` for tool `name` and run it on the Outlook worker."""
    from ..errors import OutlookError
    t = TOOLS.get(name)
    if t is None:
        raise OutlookError(f"No tool named {name!r}. Tools: {', '.join(sorted(TOOLS))}.")
    params = t.params.model_validate(arguments or {})
    return be.worker().call(t.run, params)
