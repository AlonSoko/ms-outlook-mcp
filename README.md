# ms-outlook-mcp (working name)

An MCP server that drives the Outlook program on the user's computer:

- Windows: classic Outlook through its COM object model.
- macOS: legacy Outlook through AppleScript. New Outlook cannot be scripted.

It never talks to Exchange, Microsoft 365 or any mail server itself. What it
can reach is what the signed-in Outlook can reach.

Status: phase 3, reading, searching and writing mail. Probe results are in docs/PROBES.md.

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

Tools so far:

- `outlook_get_status`: which Outlook, its accounts and stores
- `outlook_list_folders`: folder paths and types, counts on request
- `outlook_list_messages`: a folder's messages, newest first, paged
- `outlook_get_message`: one message in full (addresses, body, attachments,
  meeting details); reading does not mark it read
- `outlook_search_messages`: by text, subject, sender, dates, unread,
  attachments, category; in a folder, its subfolders or a whole store
- `outlook_save_attachment`: one attachment to a folder on this computer
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: make drafts only
- `outlook_send_draft`: sends a draft, and only when the server runs with
  `OUTLOOK_MCP_ALLOW_SEND=1`; otherwise the user sends it from Outlook
- `outlook_discard_draft`: deletes an unsent draft (to Deleted Items)
