# ms-outlook-mcp (working name)

An MCP server that drives the Outlook program on the user's computer:

- Windows: classic Outlook through its COM object model.
- macOS: legacy Outlook through AppleScript. New Outlook cannot be scripted.

It never talks to Exchange, Microsoft 365 or any mail server itself. What it
can reach is what the signed-in Outlook can reach.

Status: phase 0, probing what each platform can do. See docs/PROBES.md.
