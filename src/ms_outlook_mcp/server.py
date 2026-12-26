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
import re
import sys
from typing import Any

import anyio
import pydantic_core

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
from .errors import OutlookError, unexpected
from .extract import Picture
from .late import Caller
from .tools import MAC, TOOLS, WINDOWS, Params, call, check_step, check_steps, look_first, offered, works_here

logging.basicConfig(level=logging.INFO, stream=sys.stderr,
                    format="%(asctime)s [%(name)s] %(levelname)s: %(message)s")
logger = logging.getLogger("ms-outlook-mcp")

# Said first in catalog mode: the client sees only these three tools, and the
# rest of the instructions name the others.
CATALOG_INSTRUCTIONS = """\
Three tools reach all the others. Call outlook_describe() for the list of
Outlook tools, outlook_describe(names) for the arguments of the ones you need,
and run them with outlook_run, or several in order with outlook_run_steps.
Wherever these instructions name another tool, run it that way. Messages moved
or deleted are counted over all the steps of one run.

"""

INSTRUCTIONS = """\
Drives the Outlook program open on this computer (classic Outlook on Windows,
legacy Outlook on macOS). It never sends mail unless the server was started
with OUTLOOK_MCP_ALLOW_SEND=1: otherwise it writes drafts and the user sends
them from Outlook.

## A good order of work

1. outlook_get_status first: it names the accounts and stores (mailboxes,
   shared mailboxes, local files). A store is the first part of every folder
   path, such as "<store>/Inbox/Projects"; a path without a store means the
   default store, so "Inbox" works. "Sent Items", "Drafts", "Deleted Items"
   and "Junk Email" find those folders in a mailbox of any language.
   On the Mac, name the account: the default one may be the user's personal
   mailbox. It also gives today's date and the user's working week.
   "This email" or "the meeting I have open": outlook_get_selection.
2. Find mail with outlook_list_messages (a folder, newest first) or
   outlook_search_messages, both paged with `limit` and `offset`. Each message
   comes with the start of its text, its flag and whether the user replied, so
   sorting through an inbox takes no reading of every message (on Windows one
   that was replied to and then forwarded says only `forwarded`). What the user
   sent to someone: search "Sent Items" by `recipient`; what they flagged: by
   `flag`. Reading never marks a message read.
3. Read with outlook_get_message, or outlook_get_conversation for a whole
   thread from every folder, oldest first, each message with only the text
   it added. Use the conversation to summarise or answer a thread.
   "Who hasn't answered me?" and "what do I still have to answer?":
   outlook_list_unanswered.
4. Write with outlook_create_draft, outlook_reply or outlook_forward. Give
   plain text (blank lines between paragraphs; right-to-left paragraphs are
   set right to left by themselves) or HTML. Ask for the user's signature
   with `signature` ("default", or a name from outlook_list_signatures)
   rather than typing one. "From Team Support" is `from_mailbox`.
   The same message to many people, each with their own details: put them
   in a list and use outlook_create_drafts (preview first).
5. When the user asks for changes, change the same draft with
   outlook_update_draft: `edits` for a few words (the quoted original, the
   signature and the formatting stay), `body` for a new text (the quoted
   original and the signature stay), `add_cc` and `remove_recipients` for one
   person more or less. Do not make a new draft for each round.
6. outlook_send_draft sends only when sending is allowed; otherwise tell the
   user the draft is in Drafts for them to check and send.
7. Moving or deleting many messages: run outlook_move_messages or
   outlook_delete_messages with dry_run first, show the user what would go,
   and only with their yes call again with confirmed_count. More than 10 at
   once is refused without it, also in a folder you delete, or by a rule with
   run_now. To undo, move them back: the answer has their new ids and the
   folder they came from.

## Calendar, people, settings

Events: outlook_list_events for a range; outlook_search_events finds them
by words, subject, location or category in every calendar
(outlook_list_calendars names them). outlook_create_event, then
outlook_send_meeting to invite (Windows; sending, so it needs the setting above).
A deleted event goes to Deleted Items; on Windows
outlook_list_deleted_events finds it there and outlook_restore_event puts it
back.
outlook_find_time suggests times when everyone (and a room) is free;
outlook_get_free_busy shows each calendar, and on Windows outlook_list_rooms
the rooms with their number of seats. outlook_get_event gives the join link of
an online meeting.
outlook_resolve_recipient turns a name or part of one into one address, as
the To box does (recent recipients first); outlook_find_people lists every
match. Signatures are under outlook_list_signatures, rules (Windows) under
outlook_list_rules, out-of-office (Mac) under outlook_get_auto_reply.
Some things only one platform's Outlook can do. A tool, or an argument, says so
in its description, and a tool that can do nothing here is not listed.

In the rows of a list, what is left out is empty, "no", or the ordinary: no
`unread` means read, no `has_attachments` that there are none, no `importance`
that it is normal.

## When something fails

"Outlook did not answer within 60 s" means a dialog is open in Outlook (a
sign-in, a security prompt, a message box): only a person can answer it, so
ask the user to, then make the same call again. A change that was waiting may
go through once the dialog is answered, so the first time the same call runs
nothing and tells how that one ended; make it once more only if it is still
needed.
Outlook shows its security prompt to any program that drives it, a script of
your own too, so a script is no way around it. When a tool can't do something,
say so rather than scripting Outlook. If the prompts keep coming, point the
user to "Outlook's security prompts" in this server's README.
Other errors are Outlook's own words: pass them on.
"""


# Said last: what this platform's Outlook gives scripts no way to, so its tools
# are not listed, and nobody looks for them or for a way around.
NOT_HERE = {
    MAC: """\

## Not possible on this Mac

Legacy Outlook for Mac gives scripts no way to: mail rules, the list of meeting
rooms, sending or cancelling a meeting's invitations, and the events in Deleted
Items. Tell the user so; in Outlook's own windows they can do these themselves.
""",
    WINDOWS: """\

## Not possible on this PC

Classic Outlook on Windows gives scripts no way to the out-of-office replies.
Tell the user so; in Outlook they are under File > Automatic Replies.
""",
}


def instructions(mode: str) -> str:
    return ("" if mode == "full" else CATALOG_INSTRUCTIONS) + INSTRUCTIONS + NOT_HERE.get(sys.platform, "")


def compact(result: Any) -> str:
    """An answer as JSON without line breaks and indents, which MCP's own
    adds: a quarter of a list's length."""
    return result if isinstance(result, str) else pydantic_core.to_json(result, fallback=str).decode()


def readable(exc: ValidationError) -> str:
    parts = []
    for e in exc.errors():
        where = ".".join(str(x) for x in e.get("loc", ())) or "arguments"
        parts.append(f"{where}: {e.get('msg')}")
    return "Invalid arguments: " + "; ".join(parts)


async def run_tool(name: str, arguments: dict[str, Any] | None, pictures: bool = True,
                   caller: Caller | None = None) -> Any:
    caller = caller or Caller()
    try:
        result = await anyio.to_thread.run_sync(call, name, arguments, caller, abandon_on_cancel=True)
    except anyio.get_cancelled_exc_class():
        caller.leave()
        raise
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


def shown(result: Any) -> Any:
    """What the client gets: a text, or for a picture a text and the picture."""
    return [compact(x) if not isinstance(x, Image) else x for x in result] if _has_picture(result) else compact(result)


def _has_picture(result: Any) -> bool:
    return isinstance(result, list) and any(isinstance(x, Image) for x in result)


class OutlookServer(Server):
    """MCP's server drops an argument its tool does not have, and the call then
    runs without it: an empty draft, the Inbox instead of the folder named. So
    such a call is refused."""

    _takes: dict[str, list[str]] | None = None

    async def call_tool(self, name: str, arguments: dict[str, Any], *args: Any, **kwargs: Any) -> Any:
        if self._takes is None:
            self._takes = {t.name: list(t.model_dump(by_alias=True)["inputSchema"].get("properties", {}))
                           for t in await self.list_tools()}
        if name in self._takes:
            refuse_unknown(name, arguments or {}, self._takes[name])
        elif name in TOOLS and not works_here(TOOLS[name]):
            given = arguments or {}
            return shown(await run_tool(name, given.get("params", given)))  # which says why
        return await super().call_tool(name, arguments, *args, **kwargs)


def refuse_unknown(what: str, given: dict[str, Any], known: Any) -> None:
    unknown = [k for k in given if k not in known]
    if not unknown:
        return
    said = (f"Nothing was run: {what} has no {', '.join(repr(k) for k in unknown)}. "
            + (f"It takes {', '.join(repr(k) for k in known)}." if known else "It takes no arguments."))
    if "params" in known:
        said += (" The Outlook tool's own arguments go inside \"params\", such as "
                 + ('{"tool": "outlook_list_messages", "params": {"folder": "Archive"}}.' if "tool" in known
                    else '{"params": {"folder": "Archive"}}.'))
    raise ToolError(said)


def inlined(node: Any, defs: dict[str, Any]) -> Any:
    """A schema with what its "$ref"s name put in their place: `arguments` leaves
    the definitions out, and a caller would have to guess them."""
    if isinstance(node, list):
        return [inlined(x, defs) for x in node]
    if not isinstance(node, dict):
        return node
    ref = node.get("$ref")
    if isinstance(ref, str) and ref.startswith("#/$defs/"):
        node = {**defs[ref.rsplit("/", 1)[1]], **{k: v for k, v in node.items() if k != "$ref"}}
    return {k: inlined(v, defs) for k, v in node.items()}


def in_a_line(description: str) -> str:
    """The first sentence, which says what the tool does."""
    return re.split(r"(?<=[.?!])\s+(?=[A-Z`\"]|outlook_)", " ".join(description.split()), maxsplit=1)[0]


def describe(names: list[str] | None = None) -> list[dict[str, Any]]:
    """With names, those tools in full; without, a line for each tool that
    works on this platform."""
    if not names:
        return [{"name": n, "read_only": t.read_only, "description": in_a_line(t.description)}
                for n, t in sorted(offered().items())]
    out = []
    for n in names:
        t = TOOLS.get(n)
        if t is None:
            raise OutlookError(f"No tool named {n!r}. Tools: {', '.join(sorted(offered()))}.")
        schema = t.params.model_json_schema()
        entry: dict[str, Any] = {"name": n, "read_only": t.read_only, "description": " ".join(t.description.split()),
                                 "arguments": inlined(schema.get("properties", {}), schema.get("$defs", {}))}
        if schema.get("required"):
            entry["required"] = schema["required"]
        if not works_here(t):
            entry["note"] = "Outlook on this computer's system can't do this: the tool only says why."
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
    server = OutlookServer("outlook", instructions=instructions(mode))
    # The handshake's serverInfo.version. mcp 1.x's FastMCP takes no `version`
    # argument, so it is set where both lines keep it: on the low-level server.
    (getattr(server, "_lowlevel_server", None) or server._mcp_server).version = __version__

    if mode == "full":
        for t in offered().values():
            server.add_tool(_direct(t.name, t.params), name=t.name, description=t.description,
                            annotations=ToolAnnotations(readOnlyHint=t.read_only), structured_output=False)
        return server

    # Without structured_output=False, Python 3.10 would send each answer twice.
    @server.tool(annotations=ToolAnnotations(readOnlyHint=True), structured_output=False)
    async def outlook_describe(names: list[str] | None = None) -> Any:
        """Without names: every Outlook tool, with a line on what it does. With
        names: those tools in full, with their arguments; read that before the first
        use of one. Run them with outlook_run or outlook_run_steps."""
        try:
            return compact(describe(names))
        except OutlookError as exc:
            raise ToolError(str(exc)) from None

    @server.tool(structured_output=False)
    async def outlook_run(tool: str, params: dict[str, Any] | None = None) -> Any:
        """Run one Outlook tool by name with its arguments (from outlook_describe)."""
        return shown(await run_tool(tool, params))

    @server.tool(structured_output=False)
    async def outlook_run_steps(steps: list[dict[str, Any]], stop_on_error: bool = True) -> Any:
        """Run several Outlook tools in order: steps = [{"tool": name, "params": {...}}].
        Each step's result or error is returned; with stop_on_error the first
        error ends the run, and so does a step that could not do all its items
        (`failed` in its result). Moves and deletes are counted together: more
        than 10 messages in all need the user's agreement, as in one step."""
        try:
            counted = check_steps(steps)
        except OutlookError as exc:
            raise ToolError(str(exc)) from None
        results, caller, inboxes = [], Caller(), set()
        for i, step in enumerate(steps):
            name = step.get("tool") if isinstance(step, dict) else None
            if not isinstance(name, str):
                results.append({"step": i, "error": "each step needs a \"tool\" name"})
                if stop_on_error:
                    break
                continue
            try:
                refuse_unknown("a step", step, ("tool", "params"))
                look, items = look_first(step), 0
                if look:
                    holds = await run_tool(*look, caller=caller)
                    try:
                        items = check_step(step, holds, counted, inboxes)
                    except OutlookError as exc:
                        raise ToolError(str(exc)) from None
                counted += items  # before it runs: one that fails, or gives no answer in time, may have taken them
                result = await run_tool(name, step.get("params"), pictures=False, caller=caller)
                results.append({"step": i, "tool": name, "result": result})
                if stop_on_error and isinstance(result, dict) and result.get("failed"):
                    left = len(steps) - i - 1
                    if left:
                        results[-1]["stopped"] = (f"{len(result['failed'])} of its items failed, so the "
                                                  f"{left} step(s) after it were not run.")
                    break
            except ToolError as exc:
                results.append({"step": i, "tool": name, "error": str(exc)})
                if stop_on_error:
                    break
        return compact({"steps": results})

    return server


def _direct(name: str, model: type[Params]):
    async def handler(**kwargs: Any) -> Any:
        params = kwargs.get("params")
        if isinstance(params, Params):
            params = params.model_dump()
        return shown(await run_tool(name, params))
    try:
        default = model()
    except ValidationError:
        default = inspect.Parameter.empty
    handler.__signature__ = inspect.Signature([inspect.Parameter(
        "params", inspect.Parameter.KEYWORD_ONLY, annotation=model, default=default)])
    handler.__name__ = name
    return handler


def print_json(result: Any) -> None:
    """Redirected to a file or a pipe on Windows, the output is in the system's
    code page, which has no letters for many a mailbox's name. Then they are
    written as \\u escapes, which is the same JSON."""
    text = json.dumps(result, indent=2, ensure_ascii=False)
    try:
        text.encode(sys.stdout.encoding or "utf-8")
    except UnicodeEncodeError:
        text = json.dumps(result, indent=2)
    print(text)


def main() -> None:
    if len(sys.argv) > 1 and sys.argv[1] in ("--version", "-V"):
        print(f"ms-outlook-mcp {__version__}")
        return
    if len(sys.argv) > 1 and sys.argv[1] == "--check":
        # A quick look without an MCP client: status as JSON, or the error.
        try:
            print_json(call("outlook_get_status", {}))
        except OutlookError as exc:
            print(f"error: {exc}", file=sys.stderr)
            raise SystemExit(1) from None
        return
    build().run()


if __name__ == "__main__":
    main()
