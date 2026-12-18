# ms-outlook-mcp

An MCP server that drives the Outlook program on the user's computer:

- Windows: classic Outlook through its COM object model.
- macOS: legacy Outlook through AppleScript. New Outlook cannot be scripted.

It never talks to Exchange, Microsoft 365 or any mail server itself. What it
can reach is what the signed-in Outlook can reach.

Status: 0.4.2: mail (reading, searching, writing, organizing), the calendar, people, tasks and mailbox settings; 61 tools. Probe results are in docs/PROBES.md.

## Installing

Python 3.10 or later and [uv](https://docs.astral.sh/uv/):

```
uv tool install ms-outlook-mcp                # or from GitHub: uv tool install git+https://github.com/AlonSoko/ms-outlook-mcp
claude mcp add outlook -- ms-outlook-mcp      # Claude Code; other clients: command "ms-outlook-mcp"
```

For machines without internet access, each
[release](https://github.com/AlonSoko/ms-outlook-mcp/releases) has offline
bundles (a portable Python with everything installed) for Windows x64,
Windows on ARM and macOS on Apple silicon:
`ms-outlook-mcp-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Extract it,
run `check.cmd` (Windows) or `check.command` (Mac), and point the client at
`run-ms-outlook-mcp.cmd` or `run-ms-outlook-mcp.sh`. Its README.txt has the
steps.

## Settings

Environment variables for the server:

- `OUTLOOK_MCP_ALLOW_SEND=1`: let the server send mail, meeting invitations,
  updates, cancellations and answers. Off by default: the server then only
  makes drafts and saves meetings, and the user sends them from Outlook.
- `OUTLOOK_MCP_TOOLS=all`: list every tool instead of the three catalog tools.
- `OUTLOOK_MCP_CONFIRM_OVER=10`: how many messages one move or delete may take
  before it needs `confirmed_count` (the number of ids, given after the user
  has seen the `dry_run` list and agreed). 0 asks every time.

## Outlook's security prompts

Outlook guards its scripting against programs it doesn't trust. A prompt it
shows blocks the call until someone answers it, so a call that runs into one
waits and, after 60 s, fails with "Outlook did not answer". Answer the prompt
in Outlook and try again.

**Windows (classic Outlook).** Outlook asks "A program is trying to access
e-mail address information stored in Outlook" (or "...to send e-mail on your
behalf") when a program reads addresses, the address book, or sends. It
does this only when it doesn't consider the computer protected: see
File > Options > Trust Center > Trust Center Settings > Programmatic Access.

- **Antivirus status "Valid"** (the usual case with current Microsoft Defender
  or a managed antivirus): no prompts. The test machine never showed one.
- **Otherwise** you can answer "Allow access for" up to 10 minutes each time.
- To stop the prompts for good, Programmatic Access can be set to "Never warn
  me about suspicious activity" (the option is editable only when Outlook runs
  as administrator), or IT can set it by Group Policy (Microsoft's article
  "Programmatic access security settings in Outlook"). On a work computer,
  that is IT's decision: ask them rather than editing the registry.

**macOS (legacy Outlook).**

- The first time the server runs, macOS asks whether the app it runs under
  (the terminal or the MCP client) may control "Microsoft Outlook". Allow it;
  it can be changed later in System Settings > Privacy & Security > Automation.
- The first scripted send makes Outlook ask "A script is attempting to send a
  message...". Answer it once with "Don't show this again" ticked.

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
- `outlook_list_folders`: folder paths and types, counts on request; on
  Windows the list is kept two minutes (`refresh` walks again), since a shared
  mailbox takes seconds to walk
- `outlook_list_messages`: a folder's messages, newest first, paged
- `outlook_get_message`: one message in full (addresses, body, attachments,
  meeting details); reading does not mark it read
- `outlook_get_conversation`: a message's whole thread from every folder,
  oldest first, each message with only the text it added (quotes cut off)
- `outlook_search_messages`: by text, subject, sender, dates, unread,
  attachments, category; in a folder, its subfolders or a whole store
- `outlook_save_attachment`: one attachment to a folder on this computer
- `outlook_save_message`: a whole message to a file: .msg (Windows), .eml
  (Mac), or HTML, text or PDF with its From/To/Subject lines (PDF through Word
  on Windows, through macOS's own text engine on the Mac)
- `outlook_read_attachment`: one attachment read in place, nothing saved: the
  text of a PDF, Word, Excel, PowerPoint, mail (.eml; .msg and attached
  Outlook items on Windows), HTML, RTF or text file, in parts when it is long;
  a picture (PNG, JPEG, GIF, WebP up to 3.7 MB) comes back as a picture.
  Scanned PDFs have no text to read, and old .doc/.xls/.ppt files are refused
- `outlook_create_drafts`: mail merge: one draft per row of a list (rows, a
  CSV file or an Excel workbook), `{{column}}` placeholders in the subject and
  text, per-row attachments; every row is checked before any draft is made,
  and `preview` shows the first three without making them
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: make drafts only
  (Windows also: delayed delivery `send_at`, read and delivery receipts,
  sensitivity, on new drafts and with `outlook_update_draft`). A read receipt
  is only asked for: whether one comes back is up to the reader's Outlook
  (legacy Outlook for Mac sends none, and Exchange does not send one for it)
  A `signature` (a name, or "default" on Windows) goes below your text;
  paragraphs that start in Hebrew or Arabic are set right to left; drafts
  use Outlook's own fonts
- `outlook_update_draft`: changes an unsent draft: subject, recipients,
  importance, attachments, and the body, a few words at a time (`edits`, which
  keep the quoted original, the signature and the formatting) or whole
- `outlook_send_draft`: sends a draft, and only when the server runs with
  `OUTLOOK_MCP_ALLOW_SEND=1`; otherwise the user sends it from Outlook
- `outlook_discard_draft`: deletes an unsent draft (to Deleted Items)
- `outlook_list_events`, `outlook_get_event`: a calendar's events in a time
  range (each occurrence on its own on Windows) and one event in full, with the
  attendees' answers; a shared mailbox's calendar, or (Windows) a colleague's
  if they shared it
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`:
  appointments, and on Windows meetings with attendees, rooms and recurrence;
  a meeting is saved, not sent. On Windows each occurrence listed has its own
  id (`<series_id>@<time>`): with it, a change or deletion touches that
  occurrence only; with `series_id`, the whole series. Outlook for Mac gives
  scripts the whole series only
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): send the
  invitations or an update, or cancel; need `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: accept, tentative or decline, by the event or
  the invitation; telling the organizer needs `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: when people and rooms are busy, and when all are free
- `outlook_find_time`: meeting times that suit everyone: required and
  optional people, a choice of rooms, working hours and days (set them for a
  Sunday-to-Thursday week), tentative time counted as busy or free; a few
  suggestions a day, spread over it
- `outlook_list_rooms` (Windows): the address book's room list
- `outlook_find_people`, `outlook_get_person`: the organization's address book
  and your contacts; a person's job title, department, phones, manager and
  reports (Windows), a group's members (both)
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`,
  `outlook_update_contact`, `outlook_delete_contact`: your own contacts
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`,
  `outlook_move_messages`, `outlook_delete_messages`: up to 100 messages a
  call, answered per message; delete only moves to Deleted Items and refuses
  what is already there (that would be permanent). Move and delete take
  `dry_run` to list what each id is without changing anything, and need
  `confirmed_count` for more than 10 messages at once (see Settings)
- `outlook_list_categories`, `outlook_create_category`,
  `outlook_update_category`, `outlook_delete_category`: on the Mac a rename
  or deletion reaches the messages too; on Windows messages keep the old name
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`:
  mail folders you made; Outlook's own folders are refused
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): out-of-office on
  or off, schedule, replies inside and outside; classic Outlook on Windows
  gives scripts no working way to them, so there they say so
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`,
  `outlook_enable_rule`, `outlook_delete_rule` (Windows): incoming-mail rules
  (from, subject, body, sent to, attachment -> move, copy, categories,
  delete, stop); an update changes only the parts given and keeps the rest
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`,
  `outlook_update_task` (also marks done), `outlook_delete_task`

On the Mac, legacy Outlook's scripting cannot send invitations, so making,
changing or cancelling meetings with attendees is Windows only; the Mac answers
invitations, keeps its own appointments and reads free/busy.

## Credits and licence

The structure and conventions (catalog mode, the offline bundle, the probe
notes) follow [ppt-mcp](https://github.com/ykuwai/ppt-mcp) and
[ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) by ykuwai. This project
is not affiliated with Microsoft. MIT licence: see [LICENSE](LICENSE).
