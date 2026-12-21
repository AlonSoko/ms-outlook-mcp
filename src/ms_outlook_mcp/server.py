"""ms-outlook-mcp: an MCP server that drives the Outlook program on this computer.

Classic Outlook on Windows through COM, legacy Outlook on macOS through Apple
Events. It never talks to a mail server itself: it reaches what the signed-in
Outlook reaches.

Two ways to offer the tools (OUTLOOK_TOOL_MODE, as ppt-mcp's PPT_TOOL_MODE and
ms-word-mcp's WORD_TOOL_MODE):
- "catalog" (default): three tools, outlook_describe, outlook_run and
  outlook_run_steps, which reach every tool. Keeps the client's tool list short.
- "full": every tool registered as itself.
"""

from __future__ import annotations

import inspect
import json
import logging
import os
import sys
from typing import Any

import anyio

try:
    from mcp.server.mcpserver import MCPServer as Server  # mcp >= 2.0
    from mcp.server.mcpserver.exceptions import ToolError
    from mcp.server.mcpserver.utilities.types import Image
except ModuleNotFoundError:
    from mcp.server.fastmcp import FastMCP as Server  # mcp 1.x
    from mcp.server.fastmcp.exceptions import ToolError
    from mcp.server.fastmcp.utilities.types import Image
from mcp.types import ToolAnnotations
from pydantic import ValidationError

from . import __version__
from .errors import OutlookError
from .extract import Picture
from .tools import TOOLS, Params, call

logging.basicConfig(level=logging.INFO, stream=sys.stderr,
                    format="%(asctime)s [%(name)s] %(levelname)s: %(message)s")
logger = logging.getLogger("ms-outlook-mcp")

INSTRUCTIONS = """\
Drives the Outlook program open on this computer (classic Outlook on Windows,
legacy Outlook on macOS). It never sends mail unless the server was started
with OUTLOOK_MCP_ALLOW_SEND=1: otherwise it writes drafts and the user sends
them from Outlook.

## A good order of work

1. outlook_get_status first: it names the accounts and stores (mailboxes,
   shared mailboxes, local files). A store is the first part of every folder
   path, such as "<store>/Inbox/Projects"; a path without a store means the
   default store, so "Inbox" works. On the Mac, name the account: the default
   one may be the user's personal mailbox.
2. Find mail with outlook_list_messages (a folder, newest first, paged with
   `limit` and `offset`) or outlook_search_messages. Reading never marks a
   message read.
3. Read with outlook_get_message, or outlook_get_conversation for a whole
   thread from every folder, oldest first, each message with only the text
   it added. Use the conversation to summarise or answer a thread.
4. Write with outlook_create_draft, outlook_reply or outlook_forward. Give
   plain text (blank lines between paragraphs; right-to-left paragraphs are
   set right to left by themselves) or HTML. Ask for the user's signature
   with `signature` ("default", or a name from outlook_list_signatures)
   rather than typing one.
   The same message to many people, each with their own details: put them
   in a list and use outlook_create_drafts (preview first).
5. When the user asks for changes, change the same draft with
   outlook_update_draft: `edits` for a few words (the quoted original, the
   signature and the formatting stay), `body` to rewrite it all. Do not make a
   new draft for each round.
6. outlook_send_draft sends only when sending is allowed; otherwise tell the
   user the draft is in Drafts for them to check and send.
7. Moving or deleting many messages: run outlook_move_messages or
   outlook_delete_messages with dry_run first, show the user what would go,
   and only with their yes call again with confirmed_count. More than 10 at
   once is refused without it.

## Calendar, people, settings

Events: outlook_list_events for a range; outlook_search_events finds them
by words, subject, location or category in every calendar
(outlook_list_calendars names them). outlook_create_event, then
outlook_send_meeting to invite (sending, so it needs the setting above).
A deleted event goes to Deleted Items; on Windows
outlook_list_deleted_events finds it there and outlook_restore_event puts it
back.
outlook_find_time suggests times when everyone (and a room) is free;
outlook_get_free_busy shows each calendar, outlook_list_rooms the rooms.
outlook_resolve_recipient turns a name or part of one into one address, as
the To box does (recent recipients first); outlook_find_people lists every
match. Rules, out-of-office and
signatures are under outlook_list_rules, outlook_get_auto_reply and
outlook_list_signatures. Some things only one platform can do: the tool's
description says so, and the tool says why when it refuses.

## When something fails

"Outlook did not answer within 60 s" means a dialog is open in Outlook (a
sign-in, a security prompt, a message box): ask the user to answer it, then
try again. Other errors are Outlook's own words: pass them on.
"""


def readable(exc: ValidationError) -> str:
    parts = []
    for e in exc.errors():
        where = ".".join(str(x) for x in e.get("loc", ())) or "arguments"
        parts.append(f"{where}: {e.get('msg')}")
    return "Invalid arguments: " + "; ".join(parts)


def unexpected(exc: Exception) -> str:
    """An error the tool did not foresee, in words: Outlook's own message for a
    COM error (its excepinfo), else the exception's text."""
    info = getattr(exc, "excepinfo", None)
    if isinstance(info, tuple) and len(info) > 2 and info[2]:
        return f"Outlook reported: {str(info[2]).strip()}"
    if type(exc).__name__ == "CommandError":  # appscript: an Apple event failed
        lines = [x.strip() for x in str(exc).splitlines()]
        msg = next((x[len("MESSAGE:"):].strip() for x in lines if x.startswith("MESSAGE:")), None)
        code = next((x[len("OSERROR:"):].strip() for x in lines if x.startswith("OSERROR:")), None)
        if msg or code:
            return f"Outlook reported: {msg or 'an error'}" + (f" ({code})" if code else "")
    return f"Outlook reported: {type(exc).__name__}: {exc}"


async def run_tool(name: str, arguments: dict[str, Any] | None, pictures: bool = True) -> Any:
    try:
        result = await anyio.to_thread.run_sync(call, name, arguments, abandon_on_cancel=True)
    except OutlookError as exc:
        raise ToolError(str(exc)) from None
    except ValidationError as exc:
        raise ToolError(readable(exc)) from None
    except Exception as exc:  # noqa: BLE001 - never a bare "Error executing tool"
        raise ToolError(unexpected(exc)) from None
    if isinstance(result, Picture):
        if not pictures:  # inside outlook_run_steps, whose answer is one JSON document
            return {**result.info, "note": "Pictures are shown only when the tool runs on "
                    "its own: call it with outlook_run."}
        return [result.info, Image(data=result.data, format=result.format)]
    return result


def describe(names: list[str] | None = None) -> list[dict[str, Any]]:
    chosen = sorted(TOOLS) if not names else names
    out = []
    for n in chosen:
        t = TOOLS.get(n)
        if t is None:
            raise OutlookError(f"No tool named {n!r}. Tools: {', '.join(sorted(TOOLS))}.")
        entry: dict[str, Any] = {"name": n, "read_only": t.read_only,
                                 "description": " ".join(t.description.split())}
        if names:
            schema = t.params.model_json_schema()
            entry["arguments"] = schema.get("properties", {})
            if schema.get("required"):
                entry["required"] = schema["required"]
        out.append(entry)
    return out


MODE_ENV = "OUTLOOK_TOOL_MODE"
# The setting's name and its "all" value before 0.5.0. A configuration written
# for them keeps working, with a warning that names the new spelling.
OLD_MODE_ENV = "OUTLOOK_MCP_TOOLS"


def tool_mode(mode: str | None = None) -> str:
    """'catalog' or 'full', from the argument or the environment."""
    name = MODE_ENV
    if mode is None:
        mode = os.environ.get(MODE_ENV)
        if mode is None and os.environ.get(OLD_MODE_ENV) is not None:
            name, mode = OLD_MODE_ENV, os.environ[OLD_MODE_ENV]
    given = mode = (mode or "catalog").strip().lower()
    if mode == "all":
        mode = "full"
    if mode not in ("catalog", "full"):
        raise SystemExit(f"{name} must be 'catalog' or 'full', not {given!r}.")
    if (name, given) != (MODE_ENV, mode):
        logger.warning("%s=%s is now %s=%s; the old spelling still works for now.",
                       name, given, MODE_ENV, mode)
    return mode


def build(mode: str | None = None) -> Server:
    mode = tool_mode(mode)
    server = Server("outlook", instructions=INSTRUCTIONS)
    # The handshake's serverInfo.version. mcp 1.x's FastMCP takes no `version`
    # argument, so it is set where both lines keep it: on the low-level server.
    (getattr(server, "_lowlevel_server", None) or server._mcp_server).version = __version__

    if mode == "full":
        for t in TOOLS.values():
            server.add_tool(_direct(t.name, t.params), name=t.name, description=t.description,
                            annotations=ToolAnnotations(readOnlyHint=t.read_only))
        return server

    @server.tool(annotations=ToolAnnotations(readOnlyHint=True))
    async def outlook_describe(names: list[str] | None = None) -> Any:
        """Without names: every Outlook tool with what it does. With names: those
        tools' arguments too. Run them with outlook_run or outlook_run_steps."""
        try:
            return describe(names)
        except OutlookError as exc:
            raise ToolError(str(exc)) from None

    @server.tool()
    async def outlook_run(tool: str, params: dict[str, Any] | None = None) -> Any:
        """Run one Outlook tool by name with its arguments (from outlook_describe)."""
        return await run_tool(tool, params)

    @server.tool()
    async def outlook_run_steps(steps: list[dict[str, Any]], stop_on_error: bool = True) -> Any:
        """Run several Outlook tools in order: steps = [{"tool": name, "params": {...}}].
        Each step's result or error is returned; with stop_on_error the first
        error ends the run."""
        results = []
        for i, step in enumerate(steps):
            name = step.get("tool") if isinstance(step, dict) else None
            if not isinstance(name, str):
                results.append({"step": i, "error": "each step needs a \"tool\" name"})
                if stop_on_error:
                    break
                continue
            try:
                results.append({"step": i, "tool": name,
                                "result": await run_tool(name, step.get("params"), pictures=False)})
            except ToolError as exc:
                results.append({"step": i, "tool": name, "error": str(exc)})
                if stop_on_error:
                    break
        return {"steps": results}

    return server


def _direct(name: str, model: type[Params]):
    async def handler(**kwargs: Any) -> Any:
        params = kwargs.get("params")
        if isinstance(params, Params):
            params = params.model_dump()
        return await run_tool(name, params)
    try:
        default = model()
    except ValidationError:
        default = inspect.Parameter.empty
    handler.__signature__ = inspect.Signature([inspect.Parameter(
        "params", inspect.Parameter.KEYWORD_ONLY, annotation=model, default=default)])
    handler.__name__ = name
    return handler


def main() -> None:
    if len(sys.argv) > 1 and sys.argv[1] in ("--version", "-V"):
        print(f"ms-outlook-mcp {__version__}")
        return
    if len(sys.argv) > 1 and sys.argv[1] == "--check":
        # A quick look without an MCP client: status as JSON, or the error.
        try:
            print(json.dumps(call("outlook_get_status", {}), indent=2, ensure_ascii=False))
        except OutlookError as exc:
            print(f"error: {exc}", file=sys.stderr)
            raise SystemExit(1) from None
        return
    build().run()


if __name__ == "__main__":
    main()
