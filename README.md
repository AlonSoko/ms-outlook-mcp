<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <strong>English (en)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-outlook-mcp/"><img src="https://img.shields.io/pypi/v/ms-outlook-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-outlook-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-outlook-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/stargazers"><img src="https://img.shields.io/github/stars/AlonSoko/ms-outlook-mcp?style=flat" alt="GitHub stars"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/releases"><img src="https://img.shields.io/github/downloads/AlonSoko/ms-outlook-mcp/total?label=offline%20bundles" alt="Offline bundle downloads"></a>
</p>

<p align="center">
  <strong>Your own Outlook, driven by an AI agent on Windows and macOS —<br>an MCP server with <!--tools-->69<!--/tools--> tools for mail, calendar, people, tasks and settings.</strong>
</p>

<p align="center">
  🧩 One of three sister projects for the Office apps: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Not a Microsoft product.** ms-outlook-mcp is an independent, open-source project. It is not made, endorsed, sponsored or supported by Microsoft, and it is not affiliated with Microsoft in any way. Microsoft, Outlook, Microsoft 365 and Exchange are trademarks of the Microsoft group of companies; they appear here only to name the software this project works with.

An MCP (Model Context Protocol) server that gives AI agents the Outlook program open on your computer: classic Outlook on Windows through its COM object model, and legacy Outlook on macOS through AppleScript. It never talks to Exchange, Microsoft 365 or any mail server itself, needs no app registration, API key or admin consent, and reaches exactly what your signed-in Outlook reaches: your mailbox, shared mailboxes, PST files and the organization's address book.

> **Status:** Mail, calendar, people, tasks and mailbox settings work on both platforms; where one platform's Outlook cannot do something, the tool says so.

## 🎬 Demo

Claude Code on a Mac, driving the Outlook window on the left (2x speed). One prompt: summarize the unread mail and the attached report, draft the replies, put the meetings on the calendar, then make an invitation for each guest in a spreadsheet with Outlook's mail merge. Nothing is sent: it all ends up in Drafts and on the calendar.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Key Features

- **Drafts by default** — The server writes drafts and never sends a thing unless you start it with `OUTLOOK_MCP_ALLOW_SEND=1`. You read and send from Outlook
- **Reads like a person** — Reading never marks a message read. A whole thread comes back oldest first from every folder, each message with only the text it added
- **Attachments read in place** — PDF, Word, Excel, PowerPoint, mail, HTML and text attachments are read without saving them; pictures come back as pictures
- **Writes like you** — Your signature below the text, Outlook's own fonts, and Hebrew or Arabic paragraphs set right to left by themselves. A draft is changed a few words at a time, keeping the quoted original
- **Mail merge** — One personal draft per row of a list, a CSV file or an Excel workbook, with a preview before any draft is made
- **Calendar that schedules** — Free/busy for people and rooms, and meeting times that suit everyone, inside working hours you set (a Sunday-to-Thursday week too)
- **Safe bulk changes** — Moving or deleting many messages shows what would go first, and needs the count confirmed above 10. Messages, folders and whole events are never deleted for good. The one exception, on Windows: events already in Deleted Items, when you start the server with `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Works offline** — Every release has a bundle with its own Python for machines without internet access

## 📋 Requirements

- Windows 10 or 11 with **classic Outlook** ("Outlook (classic)"), or macOS with **legacy Outlook** (Outlook > Legacy Outlook). The new Outlook app on either platform cannot be scripted
- **On a Mac, a Microsoft 365 mailbox works only where EWS is on:** since October 2026 Microsoft is turning off the connection legacy Outlook for Mac uses (EWS). It works only where the organization's administrator still has it on, and ends for everyone in April 2027 ([Microsoft's timeline](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). It works with an organization's own Exchange server until October 9, 2029 ([Microsoft's page](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). A personal Outlook.com mailbox still connected in December 2026
- Outlook open and signed in: the server attaches to it and never starts it
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (or Python 3.10 or later)

On macOS the first call raises the system's automation prompt: allow the app the server runs under to control Microsoft Outlook. See [Outlook's security prompts](#️-outlooks-security-prompts).

## 🚀 Getting Started

Standard config — works in Claude Desktop, Cursor, `.mcp.json`, and most other MCP clients:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uvx",
      "args": ["ms-outlook-mcp"]
    }
  }
}
```

To let the server send mail, add `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` next to `args`.

### Claude Code

**User-scoped** (available in all projects)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Project-scoped** (stored in `.mcp.json`, shared with your team)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Or add manually to `~/.cursor/mcp.json` using the standard config above.

### Claude Desktop

Edit `claude_desktop_config.json` using the standard config above. It is at `%APPDATA%\Claude\` on Windows and `~/Library/Application Support/Claude/` on macOS.

### Codex

Edit `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Installed as a tool

```bash
uv tool install ms-outlook-mcp
```

Then point the client at the command `ms-outlook-mcp`. `ms-outlook-mcp --check` prints which Outlook it found, its accounts and stores, or why it cannot reach Outlook.

### Offline bundles

For machines without internet access, each [release](https://github.com/AlonSoko/ms-outlook-mcp/releases) has a bundle with a portable Python and everything installed, for Windows x64, Windows on ARM and macOS on Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Extract it, run `check.cmd` (Windows) or `check.command` (Mac), and point the client at `run-ms-outlook-mcp.cmd` or `run-ms-outlook-mcp.sh`. Its README.txt has the steps.

### From source

```bash
git clone https://github.com/AlonSoko/ms-outlook-mcp.git
cd ms-outlook-mcp
uv sync
```

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uv",
      "args": ["--directory", "/path/to/ms-outlook-mcp", "run", "ms-outlook-mcp"]
    }
  }
}
```

## 🛠️ Tools

| Area | Tools |
|---|---|
| Accounts and folders | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Reading mail | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Attachments and files | `read_attachment`, `save_attachment`, `save_message` |
| Writing mail | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (mail merge) |
| Organizing | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, categories |
| Calendar | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Scheduling | `get_free_busy`, `find_time`, `list_rooms` |
| People | `find_people`, `get_person`, contacts (list, get, create, update, delete) |
| Tasks | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Settings | out-of-office, rules, signatures |

Every tool's name starts with `outlook_`. The full list, with what each one does and its platform limits, is in [Every Tool](#-every-tool) below.

## 💡 Example Prompts

Just describe what you want in plain language.

**Triage**

> *"Go through my unread mail: summarize each message, read the attached report, and draft replies where one is needed."*

**A thread**

> *"Find the thread about the office move and tell me what was decided and what is still open."*

**Scheduling**

> *"Find an hour next week when Ana, Chen and I are all free, with a room for four, and put it on my calendar."*

**Mail merge**

> *"Make an invitation draft for each guest in guests.xlsx to our workshop at their session time. Show me the first three before you make them."*

**Tidy up**

> *"Move every newsletter older than a month from my Inbox to Archive. Show me the list first."*

**Away**

> *"Turn on my out-of-office from Sunday to Thursday next week, and say Chen covers for me."*

## 🔍 Features in Detail

### 📬 Accounts and stores

`outlook_get_status` names the accounts and stores: mailboxes, shared mailboxes and local files. A store is the first part of every folder path, such as `Team Support/Inbox`; a path without one means the default store, so `Inbox` works. `Sent Items`, `Drafts`, `Deleted Items` and `Junk Email` find those folders in a mailbox of any language. A slash inside a folder's name is written `%2F` in its path. Two stores with the same name, such as two `Outlook Data File`s, are told apart by their files (`Outlook Data File (archive.pst)`), and one that can't be opened now doesn't get in the way of the others. On the Mac, name the account: the default one may be another mailbox than you expect.

### ✍️ Drafts, changed in place

`outlook_create_draft`, `outlook_reply` and `outlook_forward` take plain text (blank lines between paragraphs) or HTML. `signature` puts yours below the text ("default", or a name from `outlook_list_signatures`). When you ask for changes, `outlook_update_draft` changes the same draft: `edits` for a few words (the formatting stays), `body` to rewrite your text. Either way the quoted original and the signature stay. On Windows, drafts can also carry delayed delivery, read and delivery receipts and sensitivity. `from_mailbox` writes for a shared mailbox, or for someone who has given you permission; on Windows the draft of a reply to a message in a shared mailbox is from that mailbox, unless you say otherwise.

### 🧵 Conversations

`outlook_get_conversation` brings a whole thread together from every folder, Inbox and Sent alike, oldest first, and cuts each message down to the text it added. It is what an agent needs to summarize or answer a thread without reading every quote again.

### 📎 Attachments

`outlook_read_attachment` reads an attachment where it is: the text of a PDF, Word, Excel, PowerPoint, mail (.eml; .msg and attached Outlook items on Windows), HTML, RTF or text file, in parts when it is long. A picture (PNG, JPEG, GIF, WebP up to 3.7 MB) comes back as a picture the model can see. Scanned PDFs have no text to read, and old .doc/.xls/.ppt files are refused.

### 📨 Mail merge

`outlook_create_drafts` makes one draft per row of a list (rows, a CSV file or an Excel workbook), with `{{column}}` placeholders in the subject and text and per-row attachments. Every row is checked before any draft is made, and `preview` shows the first three without making them.

### 🗓️ Calendar and scheduling

Events in a range (each occurrence on its own), a shared mailbox's calendar or a colleague's, attendees' answers. `outlook_find_time` suggests times when everyone is free, with required and optional people, a choice of rooms, working hours and days, and tentative time counted as busy or free. One occurrence of a series can be changed or deleted on its own. On Windows, meetings are created, sent, updated and cancelled.

### 🧹 Bulk changes, safely

Mark read, flag, categorize, move and delete take up to 100 messages a call and answer per message. Move and delete take `dry_run` to list what each id is without changing anything, and more than 10 at once need `confirmed_count`, the number the user agreed to after seeing the list. That also counts moves and deletes over all the steps of one run, the messages in a folder to delete, and the Inbox when a new rule that moves or deletes runs over it. Delete moves to Deleted Items and refuses what is already there, since that would be permanent.

## ⚙️ Settings

Environment variables for the server:

| Variable | What it does |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Lets the server send mail, meeting invitations, updates, cancellations and answers. Off by default: the server then makes drafts and saves meetings, and you send them from Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Lists every tool by itself instead of the three catalog tools. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | How many messages one move or delete, or one run of steps, may take before it needs `confirmed_count`. 0 asks every time. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: lets `outlook_delete_event` with `permanent` remove an event already in Deleted Items. Off by default: nothing is deleted for good. |

### The tool list: catalog mode

A client sends the description of every tool it lists with every request. By default the server lists three tools, and the model reaches the rest through them:

| Tool | What it does |
|---|---|
| `outlook_describe` | With no names, the list of the tools that work on your platform, one line each. With names, their full description and arguments. |
| `outlook_run` | Runs one tool: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Runs several in order, in one call. |

The tools themselves are the same. What catalog mode gives up is per-tool control in the client: approving or blocking a tool by name applies to the three tools above rather than to each one. A client that relies on that sets `OUTLOOK_TOOL_MODE=full`.

### 🔒 Security

The server runs on your computer with your permissions and talks to one local client over stdio; it opens no port and makes no network request of its own. Everything goes through the Outlook you have open.

An AI using these tools can read your mail, calendar and contacts, and write drafts in your name. Text inside a message, an attachment or a web page can try to steer the AI, so check what it does with mail from people you don't know, keep sending off unless you need it, and approve its tool calls where that matters.

## 🛡️ Outlook's security prompts

Outlook guards its scripting against programs it doesn't trust. A prompt it shows blocks the call until someone answers it, so a call that runs into one waits and, after 60 s, fails with "Outlook did not answer". Answer the prompt in Outlook and try again. A change that was waiting (a new event, a mail to send) can still go through once you answer, so the server doesn't just run it again: repeating the call soon after returns the first one's outcome.

**Windows (classic Outlook).** Outlook asks "A program is trying to access e-mail address information stored in Outlook" (or "...to send e-mail on your behalf") when a program reads addresses, the address book, or sends. It does this only when it doesn't consider the computer protected: see File > Options > Trust Center > Trust Center Settings > Programmatic Access.

- **Antivirus status "Valid"** (the usual case with current Microsoft Defender or a managed antivirus): no prompts.
- **Otherwise** you can answer "Allow access for" up to 10 minutes each time.
- **To stop the prompts, run the script:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), with [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) beside it (both are in the Windows offline bundle). It says what it will set, asks, and has Windows ask for an administrator. Then exit Outlook and open it again. Outlook still asks before a program sends; `-Send` approves that too. `-Status` shows what is set and `-Undo` takes it back.
- **Or by hand, in Group Policy** (`gpedit.msc`): under User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, set "Outlook Security Mode" to "Use Outlook Security Group Policy", and in its Programmatic Security folder set "Configure Outlook object model prompt when reading address information", "...when accessing an address book" and "...when executing Save As" to "Automatically Approve". They work only as user policies, and only with the security mode set. Programmatic Access can also be set to "Never warn me about suspicious activity" (editable only when Outlook runs as administrator), which stops the send prompt too.
- **Before you do:** any program you run can then read your mail and address book through Outlook without asking, and with the security mode set Outlook takes its other security settings, such as blocked attachments, from policy too. On a work computer this is IT's decision: ask them first.

**macOS (legacy Outlook).**

- The first time the server runs, macOS asks whether the app it runs under (the terminal or the MCP client) may control "Microsoft Outlook". Allow it; it can be changed later in System Settings > Privacy & Security > Automation.
- The first scripted send makes Outlook ask "A script is attempting to send a message...". Answer it once with "Don't show this again" ticked.

## 🍎 Windows and macOS

The tools, their arguments and their answers are the same on both platforms. Legacy Outlook for Mac gives scripts less than classic Outlook on Windows, so these are Windows only. On the Mac a tool that is only for Windows is not listed, and an argument that is gets a refusal that says why:

- Making, changing or cancelling meetings with attendees (the Mac answers invitations, keeps its own appointments and reads free/busy)
- Changing how an event repeats or when a series ends (the Mac makes a series, and changes or deletes all of it or one occurrence; on one occurrence it keeps no categories, attachments or private flag; of a meeting you were invited to it changes only the whole series)
- Deleted events: listing them, putting one back in a calendar, or removing one for good
- Someone else's calendar by their name or address (`owner`), and the status `working_elsewhere`
- Rules, the room list, Outlook's recent recipients, and a person's job title, phones, manager and reports
- Delayed delivery, receipts and sensitivity on drafts, and the `signature` "default" (the Mac takes a signature by its name)
- Saving a message as .msg (the Mac saves .eml), and reading an attached .msg file
- How far along a task is (`percent_complete`; the Mac knows only done or not done)
- Which event or task is open in a window of its own (the Mac gives the window's title), a reply being written in the reading pane, and opening one occurrence of a series (the Mac opens the series)

Out-of-office works on the Mac; classic Outlook on Windows gives scripts no working way to it, so its tools are not listed there. On the Mac, categories and signatures belong to the app, not to one account. The working week set in Outlook can be read there only if the app the server runs under has Full Disk Access; without it `outlook_find_time` takes Monday to Friday, 9:00 to 17:00, and says so.

## 📚 Every Tool

<details>
<summary>All <!--tools-->69<!--/tools--> tools, with their platform limits</summary>

- `outlook_get_status`: which Outlook, its accounts and stores, today's date and the working week set in Outlook
- `outlook_get_selection`: what the user has selected or open in Outlook ("this email")
- `outlook_open_item`: opens a message, draft, event, contact or task in its own window in Outlook
- `outlook_list_folders`: folder paths and types, counts on request; on Windows the list is kept two minutes (`refresh` walks again), since a shared mailbox takes seconds to walk
- `outlook_list_messages`: a folder's messages, newest first, paged, each with the sender's address, the first recipients, the start of the text, its flag, and whether you replied or forwarded it
- `outlook_get_message`: one message in full (addresses, body, attachments, meeting details); reading does not mark it read
- `outlook_get_conversation`: a message's whole thread from every folder, oldest first, each message with only the text it added
- `outlook_search_messages`: by text, subject, sender, recipient, dates, unread, attachments, category, flag, importance; paged; in a folder, its subfolders or a whole store
- `outlook_list_unanswered`: threads that wait for an answer, from others or from you, and for how many days; an answer counts from any folder, an out-of-office reply does not; newsletters and mail you are only copied on are left out
- `outlook_save_attachment`: one attachment to a folder on this computer
- `outlook_save_message`: a whole message to a file: .msg (Windows), .eml (Mac), or HTML, text or PDF with its From/To/Subject lines
- `outlook_read_attachment`: one attachment read in place, nothing saved
- `outlook_create_drafts`: mail merge, one draft per row of a list, CSV file or Excel workbook
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: drafts only (Windows also: delayed delivery `send_at`, read and delivery receipts, sensitivity). A read receipt is only asked for: whether one comes back is up to the reader's Outlook. The answer shows the address of everyone on the draft and whom it is from
- `outlook_update_draft`: changes an unsent draft: subject, recipients (the whole list, or one person added or taken off), importance, attachments, and the body, a few words at a time or whole
- `outlook_send_draft`: sends a draft, only with `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: deletes an unsent draft (to Deleted Items)
- `outlook_list_events`, `outlook_get_event`: a calendar's events in a time range and one event in full, with the attendees' answers and the join link of an online meeting (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events`: every calendar in the open mailboxes, and events found by words, subject, location or category across all of them, each with the calendar it is in
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: appointments, single or recurring, and on Windows meetings with attendees and rooms; a meeting is saved, not sent. Each occurrence has its own id (`<series_id>@<time>`). On Windows `recurrence` on update changes when a series ends or on which days it is ("extend it to June", "every two weeks", "the last Thursday of the month"), or makes a single event repeat; dates that were moved, changed or deleted stay that way, or it asks first. On a meeting you were invited to, only your own copy's categories, reminder, show-as and private flag change, and no one is told. On Windows each attendee says what stands behind it: a person, room or group from the address book (a group with its member count), or an outside address; `address_book_only` refuses attendees the address book doesn't have. Events carry files too: `attachments` on create, `add_attachments` and `remove_attachments` on update, and `event` on `outlook_read_attachment` and `outlook_save_attachment`. A meeting you were invited to leaves your calendar through `outlook_delete_event` with `send_response`: false removes it without sending the organizer anything (Exchange may still show them you declined), true declines it and tells them.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): the events in Deleted Items, each with the folder it is in, and one of them put back in a calendar. With `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, `outlook_delete_event` with `permanent` removes an event from Deleted Items, and only one already there
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): send the invitations or an update, or cancel; need `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: accept, tentative or decline; telling the organizer needs `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: when people and rooms are busy, and when all are free
- `outlook_find_time`: meeting times that suit everyone, in the working week set in Outlook unless you give another
- `outlook_list_rooms` (Windows): the address book's room list, with each room's seats and location; `seats` gives only the rooms for that many people, and separately those that don't tell their size
- `outlook_find_people`, `outlook_get_person`: Outlook's recent recipients (Windows), the organization's address book and your contacts, matching any part of a name or address (`match` for large address books); each result says where it was found; a person's details (Windows), a group's members (both)
- `outlook_resolve_recipient`: what the user typed, made into one address the way the To box does it: recent recipients first, then contacts, then the address book, saying which one answered
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: your own contacts
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: up to 100 messages a call, answered per message. Moving and deleting also tell the folder each came from, so it can be put back
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: on the Mac a rename or deletion reaches the messages too; on Windows messages keep the old name, and one occurrence of a series can't have its own
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: mail folders you made; Outlook's own folders are refused
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): out-of-office on or off, schedule, replies inside and outside
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): incoming-mail rules
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (also marks done), `outlook_delete_task`

</details>

## 🧩 Sister Projects

Outlook MCP is one of three sister projects that give AI agents the Office apps open on your own computer. They are built the same way: each drives the real app that is open on your desktop (over COM on Windows and Apple Events on macOS), works on both platforms, and lists its tools in catalog mode. Use them together for the whole Office suite:

| Project | App | Install | Maintainer |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (this project) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

For example, one agent can read the figures from a Word report, build slides from them in PowerPoint, and leave a draft in Outlook with the deck attached.

## 🤝 Contributing

Issues and pull requests are welcome. Tests run without Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` shows what the server sees in your Outlook. What was measured on real Outlook, platform by platform, is in [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Every pull request runs the tests on Windows (with mcp 2.x and 1.x) and macOS, and gets an AI code review. A pull request that changes the packaging also builds the offline bundles and starts each on its own platform.

To release, set the version in `pyproject.toml` and `src/ms_outlook_mcp/__init__.py`, merge, and push a tag: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. The tag's message becomes the release notes. The tests run again, then the package goes to PyPI and a GitHub release gets the three offline bundles. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` builds a bundle locally.

## 📄 License

MIT: see [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Credits

The structure and conventions (catalog mode, the offline bundle, the probe notes) follow [ppt-mcp](https://github.com/ykuwai/ppt-mcp) and [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) by [@ykuwai](https://github.com/ykuwai).
