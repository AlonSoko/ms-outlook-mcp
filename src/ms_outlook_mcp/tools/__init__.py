"""Every tool: a name, a description, a pydantic model of its arguments and a
function that runs on the Outlook worker thread.

The server registers them as MCP tools (direct mode) or runs them through
outlook_describe and outlook_run (catalog mode).
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from typing import Any, Callable, Literal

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


# -- one message ----------------------------------------------------------------
class GetMessage(Params):
    id: str = Field(description="A message id from outlook_list_messages or outlook_search_messages.")
    body: Literal["text", "html", "none"] = Field("text", description="The body as plain text, as HTML, or not at all.")
    max_body_chars: int = Field(20000, ge=0, le=500000, description="Cut the body after this many characters; `body_length` gives the full length.")


@tool("outlook_get_message", GetMessage)
def get_message(p: GetMessage) -> dict[str, Any]:
    """One message in full: sender and recipients with their addresses, times,
    body, attachments (with the index outlook_save_attachment takes), categories,
    and for meeting messages the meeting's time and place."""
    return be.backend().get_message(p.id, p.body, p.max_body_chars)


# -- search -----------------------------------------------------------------------
class SearchMessages(Params):
    text: str | None = Field(None, description="Words in the subject or the body.")
    subject: str | None = Field(None, description="Part of the subject.")
    sender: str | None = Field(None, description="Part of the sender's name or address.")
    since: dt.datetime | None = Field(None, description="Received at or after this local time (ISO 8601, e.g. 2026-12-01 or 2026-12-01T09:00).")
    until: dt.datetime | None = Field(None, description="Received before this local time.")
    unread_only: bool = False
    has_attachments: bool = False
    category: str | None = Field(None, description="A category name, exactly.")
    folder: str = Field("Inbox", description="Where to search: a folder path, or a store name with scope \"store\".")
    scope: Literal["folder", "subfolders", "store"] = Field("folder", description="Only the folder, the folder and its subfolders, or every mail folder of the folder's store. Shared mailboxes are read live from the server: \"store\" there is slow.")
    limit: int = Field(25, ge=1, le=500, description="How many to return, newest first.")


@tool("outlook_search_messages", SearchMessages)
def search_messages(p: SearchMessages) -> dict[str, Any]:
    """Messages matching every criterion given, newest first, with the folder each
    is in. At least one criterion is needed."""
    from ..search import Criteria
    from ..errors import OutlookError
    c = Criteria(text=p.text, subject=p.subject, sender=p.sender, since=p.since, until=p.until,
                 unread_only=p.unread_only, has_attachments=p.has_attachments, category=p.category)
    if c.is_empty():
        raise OutlookError("Give at least one criterion (text, subject, sender, since, until, "
                           "unread_only, has_attachments or category); to list a folder use "
                           "outlook_list_messages.")
    if p.since and p.until and p.since >= p.until:
        raise OutlookError("`since` must be before `until`.")
    return be.backend().search_messages(c, p.folder, p.scope, p.limit)


# -- attachments ------------------------------------------------------------------
class SaveAttachment(Params):
    id: str = Field(description="The message id.")
    index: int = Field(ge=1, description="The attachment's index from outlook_get_message (1 = first).")
    directory: str = Field(description="An existing folder on this computer to save it in (absolute path).")
    overwrite: bool = Field(False, description="Replace a file of the same name.")


@tool("outlook_save_attachment", SaveAttachment, read_only=False)
def save_attachment(p: SaveAttachment) -> dict[str, Any]:
    """Save one attachment of a message to a folder on this computer and return
    the file's path. The message is not changed."""
    import os
    from ..errors import OutlookError
    d = os.path.expanduser(p.directory)
    if not os.path.isabs(d) or not os.path.isdir(d):
        raise OutlookError(f"{p.directory!r} is not an existing folder (give an absolute path).")
    return be.backend().save_attachment(p.id, p.index, d, p.overwrite)


def call(name: str, arguments: dict[str, Any] | None) -> Any:
    """Validate `arguments` for tool `name` and run it on the Outlook worker."""
    from ..errors import OutlookError
    t = TOOLS.get(name)
    if t is None:
        raise OutlookError(f"No tool named {name!r}. Tools: {', '.join(sorted(TOOLS))}.")
    params = t.params.model_validate(arguments or {})
    return be.worker().call(t.run, params)
