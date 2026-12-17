"""ms-outlook-mcp: an MCP server that drives the Outlook program on this computer.

Classic Outlook on Windows through COM, legacy Outlook on macOS through Apple
Events. It never talks to a mail server itself: it reaches what the signed-in
Outlook reaches.

Two ways to offer the tools (OUTLOOK_MCP_TOOLS):
- "catalog" (default): three tools, outlook_describe, outlook_run and
  outlook_run_steps, which reach every tool. Keeps the client's tool list short.
- "all": every tool registered as itself.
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
except ModuleNotFoundError:
    from mcp.server.fastmcp import FastMCP as Server  # mcp 1.x
    from mcp.server.fastmcp.exceptions import ToolError
from mcp.types import ToolAnnotations
from pydantic import ValidationError

from . import __version__
from .errors import OutlookError
from .tools import TOOLS, Params, call

logging.basicConfig(level=logging.INFO, stream=sys.stderr,
                    format="%(asctime)s [%(name)s] %(levelname)s: %(message)s")
logger = logging.getLogger("ms-outlook-mcp")

INSTRUCTIONS = """\
Drives the Outlook program open on this computer (classic Outlook on Windows,
legacy Outlook on macOS). Start with outlook_get_status: it names the stores
(mailboxes, shared mailboxes, local files), which are the first part of every
folder path, such as "<store>/Inbox/Projects". A path without a store means
the default store, so "Inbox" works. Lists are newest first and paged with
`limit` and `offset`.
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


async def run_tool(name: str, arguments: dict[str, Any] | None) -> Any:
    try:
        return await anyio.to_thread.run_sync(call, name, arguments, abandon_on_cancel=True)
    except OutlookError as exc:
        raise ToolError(str(exc)) from None
    except ValidationError as exc:
        raise ToolError(readable(exc)) from None
    except Exception as exc:  # noqa: BLE001 - never a bare "Error executing tool"
        raise ToolError(unexpected(exc)) from None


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


def build(mode: str | None = None) -> Server:
    mode = (mode or os.environ.get("OUTLOOK_MCP_TOOLS") or "catalog").strip().lower()
    if mode not in ("catalog", "all"):
        raise SystemExit(f"OUTLOOK_MCP_TOOLS must be 'catalog' or 'all', not {mode!r}.")
    server = Server("outlook", instructions=INSTRUCTIONS)

    if mode == "all":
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
                results.append({"step": i, "tool": name, "result": await run_tool(name, step.get("params"))})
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
