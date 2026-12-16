# ms-outlook-mcp (working name)

An MCP server that drives the Outlook program on the user's computer:

- Windows: classic Outlook through its COM object model.
- macOS: legacy Outlook through AppleScript. New Outlook cannot be scripted.

It never talks to Exchange, Microsoft 365 or any mail server itself. What it
can reach is what the signed-in Outlook can reach.

Status: phase 1, the skeleton (read-only tools). Probe results are in docs/PROBES.md.

## Running it (development)

```
uv sync
uv run ms-outlook-mcp --check     # status as JSON, or why Outlook can't be reached
uv run ms-outlook-mcp             # the MCP server, over stdio
```

Open Outlook first: the server attaches to it and never starts it.

- Windows: "Outlook (classic)", not the new Outlook app.
- macOS: legacy Outlook (Outlook > Legacy Outlook). The first message a script
  sends makes Outlook ask whether to allow it; answer once.

Tools are offered through `outlook_describe`, `outlook_run` and
`outlook_run_steps` (catalog mode). `OUTLOOK_MCP_TOOLS=all` registers each tool
by itself instead.

Tools so far: `outlook_get_status`, `outlook_list_folders`,
`outlook_list_messages`.
