"""Start an unpacked offline bundle the way an MCP client does, through its
launcher, and check what it answers: the handshake, the catalog's three tools
and the catalog itself. On Windows, also that outlook-prompts.cmd runs. Needs
neither Outlook nor a network.

    <bundle>/python/python.exe -I offline/smoke.py <bundle>      (Windows)
    <bundle>/python/bin/python3 -I offline/smoke.py <bundle>     (macOS)

It runs with the bundle's own Python, so the MCP client it uses is the one
the bundle ships.
"""
import asyncio
import re
import subprocess
import sys
from importlib import metadata
from pathlib import Path

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


async def main(bundle: Path):
    name = next(bundle.glob("run-*")).stem.removeprefix("run-")
    if sys.platform == "win32":  # with "call", as README.txt says
        server = StdioServerParameters(command="cmd", args=["/c", "call", str(bundle / f"run-{name}.cmd")])
    else:
        server = StdioServerParameters(command=str(bundle / f"run-{name}.sh"))
    async with stdio_client(server) as (read, write):
        async with ClientSession(read, write) as session:
            started = await session.initialize()
            listed = sorted(t.name for t in (await session.list_tools()).tools)
            catalog = await session.call_tool("outlook_describe", {})
    # mcp 2.x names the fields in snake_case, 1.x in camelCase.
    info = getattr(started, "server_info", None) or started.serverInfo
    failed = getattr(catalog, "is_error", None)
    failed = catalog.isError if failed is None else failed
    text = "".join(getattr(c, "text", "") for c in catalog.content)
    print(f"server: {info.name} {info.version}")
    print(f"listed: {', '.join(listed)}")
    print(f"catalog: {text.count('outlook_')} tool names")
    problems = []
    if listed != ["outlook_describe", "outlook_run", "outlook_run_steps"]:
        problems.append(f"catalog mode lists {listed}")
    if failed or "outlook_create_draft" not in text:
        problems.append("outlook_describe did not list the tools")
    installed = metadata.version(name)
    # Before 0.4.3 the server sent no version of its own in the handshake (the
    # mcp package's version or nothing), so only the installed one is checked.
    early = tuple(int(n) for n in re.findall(r"\d+", installed)[:3]) < (0, 4, 3)
    if early:
        print(f"note: {installed} predates the version in the handshake")
    elif info.version != installed:
        problems.append(f"the server says version {info.version!r}; the bundle holds {installed}")
    if sys.platform == "win32":  # the script that stops Outlook's prompts; -Status changes nothing
        shown = subprocess.run(["cmd", "/c", "call", str(bundle / "outlook-prompts.cmd"), "-Status"],
                               stdin=subprocess.DEVNULL, capture_output=True, text=True)
        print(f"outlook-prompts: exit {shown.returncode}")
        if shown.returncode or "AdminSecurityMode" not in shown.stdout:
            problems.append(f"outlook-prompts.cmd -Status: {shown.stdout}{shown.stderr}")
    if problems:
        sys.exit("FAIL: " + "; ".join(problems))
    print("Smoke test passed.")


if __name__ == "__main__":
    asyncio.run(main(Path(sys.argv[1]).resolve()))
