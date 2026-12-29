# Phase 0 probes

Read-only checks of what each platform's Outlook lets a program do. Nothing
was created, changed or sent. The mailboxes are new and empty, so the timings
below measure overhead, not volume.

Test setup (2026-12-17): a Microsoft 365 test tenant with three users, two
rooms, a shared mailbox and a distribution group.

- Windows 11 VM: classic Outlook 16.0.20326 (Office 2021), signed in as one
  user. Cached mode. The shared mailbox is mapped automatically, and a local
  PST is added.
- macOS: legacy Outlook 16.118, signed in as a second user, next to a
  personal account the probes do not read.

## Windows (COM): `scripts/probes/win_readonly.ps1`

Attaches to the running Outlook with `GetActiveObject`; it never starts one.

| Check | Result |
|---|---|
| Stores | mailbox (cached .ost), shared mailbox (online, `ExchangeStoreType` 1), PST (type 3) |
| Folder walk with counts | mailbox 0.9 s, **shared mailbox 10.7 s**, PST 15 ms |
| Default folders (14 kinds) | all resolve, 2-25 ms |
| `GetTable` on the inbox | works, 27 ms |
| Categories | 6 defaults, 19 ms |
| Rules (`Store.GetRules`) | works, 0.8-0.9 s even with no rules |
| Address lists | GAL and 10 others with counts, 2.3-3.5 s |
| Resolve user, short name, room, group, shared mailbox | all resolve, 2-11 ms |
| Free/busy of a colleague (`Recipient.FreeBusy`) | works, 0.27-0.45 s |
| Colleague's calendar without permission (`GetSharedDefaultFolder`) | **no error**: returns a folder whose path and count are empty |
| Out-of-office state (`PR_OOF_STATE` on the store) | readable, 0.16 s |
| Signatures | files in `%APPDATA%\Microsoft\Signatures`, not objects |
| Explorer, selection, inspector | readable |

## macOS (AppleScript): `scripts/probes/mac_readonly.applescript`

| Check | Result |
|---|---|
| Account | found as an `exchange account`, server `outlook.office365.com`, Exchange 15.21 |
| Mail folders | 8, with counts |
| Bulk read of subjects | works (0 messages yet) |
| Calendars | 2 (one has no name) |
| `calendars whose account is …` | **error -1700**: compare each calendar's `account` instead |
| Address books, categories, signatures | readable, but shared by every account in the app |
| Free/busy of a colleague (`query freebusy`) | works, 146 entries for a day at 30 min |
| Out-of-office (`query autoreply data`) | error -998 right after the account was added; **works** once it had synced |
| Directory lookup (`resolve names`) | generic error right after the account was added; **works** once it had synced |
| Selection | readable |
| Whole probe | 10.6 s |

## What this means for the server

1. **Never count items across a whole online store.** A shared mailbox is
   not cached, and walking its folders with counts took 10.7 s on an empty
   mailbox. List folders without counts by default, and count on request.
2. **Check a shared calendar before trusting it.** Without permission,
   Windows returns an empty folder instead of an error. The server must see
   that and say "no access to <person>'s calendar".
3. **Rules and address lists are slow even when small** (about 1 s and 2-3 s).
   Read them only when asked.
4. **On the Mac, filter by account by hand.** Out-of-office and name lookup
   fail on a freshly added account until its first sync ends: say so in the
   error ("the account is still syncing, try again shortly").
5. **On-premises differences** to confirm in the read-only work check: the
   online archive (not in this tenant), Exchange version 15.1/15.2 instead of
   15.21, free/busy and out-of-office through EWS, and legacy Mac Outlook
   needing EWS at all.

## Probes that change data (2026-12-17)

The user allowed mail and invites between the test accounts only. Every item
has the subject prefix `[omcp-probe]`.

### Windows: `scripts/probes/win_write.ps1`

| Check | Result |
|---|---|
| Create a PST folder | 42 ms |
| `Folder.Items.Add(olMailItem)` + `Save` on a PST folder, x300 | 2.8 s, **but every item was saved in the mailbox's Drafts**, not the PST folder |
| Moving those 300 into the PST folder | 2.2 s |
| Read 300 items, `foreach` over `Items` (2 properties) | 0.69 s |
| Read 300 items, `GetTable` | 0.28 s (2.5x faster) |
| `Restrict` on a category / DASL `LIKE` on the subject | 5 ms / 3 ms |
| Contact, task, note, appointment added to a mail folder | saved to the **default** Contacts/Notes/Calendar; moving them into a mail folder of another store left copies in Drafts and Deleted Items; the task was never found again |
| Draft in the mailbox: create, read back, delete | 22 ms each |
| Send mail with an attachment to two users | 0.11 s |
| Send to a distribution group | 0.14 s, arrives to members (the sender too) |
| Meeting with a person and a room (`Recipient.Type = olResource`) | sent; the room auto-accepted within seconds |
| Weekly meeting, 3 occurrences | sent, `IsRecurring` true |
| Calendar range read with `IncludeRecurrences` + `Restrict` | 43 ms |
| Attendee responses on the organizer's copy (`MeetingResponseStatus`) | updated for both the person and the room |

### macOS: `scripts/probes/mac_write.applescript`

| Check | Result |
|---|---|
| Find probe messages (`whose subject contains`) | works, attachment counted |
| `reply to … without opening window`, set content, `send` | works, no window |
| `accept meeting … comment … with sending response` on the calendar event | works; the organizer got the acceptance |
| Draft (`make new outgoing message`), then `delete` | works |
| Whole probe | 1.3 s |

### What this adds for the server

6. **Create items through `Application.CreateItem` and then `Move`** to the
   target folder. `Folder.Items.Add` ignores the folder for mail items.
7. **Refuse items of the wrong kind for a folder** (check `DefaultItemType`)
   and never move items across kinds: Outlook silently scatters copies.
8. **Read lists with `GetTable`**, and fetch whole items only when asked.
9. **Booking a room:** add it as a resource recipient and don't also set the
   location; Outlook adds the room's name itself ("Room Aurora; Room Aurora"
   otherwise).
10. **PowerShell's `-like` treats `[...]` as a pattern:** match the probe
    prefix with `StartsWith`, and in the server never build filters by
    pasting user text into patterns. DASL `LIKE '[x]%'` is literal.

## Meeting changes and settings (2026-12-17, part 2)

`scripts/probes/win_write2.ps1` and `scripts/probes/mac_write2.applescript`.

### Windows

| Check | Result |
|---|---|
| Change one occurrence (`GetOccurrence`, move 1 h, `Send`) | works; `Exceptions.Count` reads 0 straight after, 1 a few minutes later; the range read shows the moved time |
| Cancel a meeting (`MeetingStatus = olMeetingCanceled`, `Send`, `Delete`) | works; the attendee got "Canceled: ..." |
| Answer someone else's invite (`Respond(olMeetingTentative, True)` + `Send`) | not tested: the Mac could not send an invite (below) |
| Propose a new time | no object-model API |
| Out-of-office via `PR_OOF_STATE` on the store | the write is accepted and reads back; **not verified** that Exchange honours it |
| Rule create, then remove (`Rules.Create`, `Rules.Save`) | works; **6-7 s per save** (all rules are uploaded) |
| Category add, then remove | 47 ms / 15 ms |
| Shared mailbox with Full Access: calendar, inbox (`GetSharedDefaultFolder`) | works, 1 s for the first open |
| Appointment created in the shared mailbox's calendar | works, 2.8 s |
| Responses seen by the organizer | accept, decline (`MeetingResponseStatus` 3, 4), room accept |

### macOS

| Check | Result |
|---|---|
| First scripted send | Outlook asks "A script is attempting to send a message... Do you want to send the message?" with "Don't show this again". The user must answer it once; the server cannot. |
| `decline meeting … with sending response` | works; the organizer got the decline and the event left the calendar |
| Cancellation from the organizer | arrives as "Canceled: ..." in the inbox and the calendar |
| Out-of-office write (`set autoreply data acct new data <record>`) | works with the **whole** record from `query autoreply data`, edited; a partial record fails ("AppleEvent handler failed") |
| Category make, then delete | works |
| `delegated accounts` | error: cannot be listed |
| `verify mailbox … calendar folder` for the shared mailbox | returns 0 (success) |
| **Organise a meeting** (`make new calendar event` + `make new required attendee` + `send meeting`) | **does not work**: with an attendee added before the first sync the event vanished at sync; added after, the event stays but no invitation is ever sent, and nothing is in Sent Items or the Outbox |

### What this adds for the server

11. **Mac: no organising meetings in v1.** Answer invites (accept, tentative,
    decline), reply and send mail, but creating meetings with attendees is
    Windows-only until another way is found. Plain appointments work.
12. **Mac: the first scripted send needs a one-time "allow"** from the user in
    Outlook; the README must say so, and a send that times out must say why.
13. **Mac out-of-office:** read the record, change fields, write it all back.
    In AppleScript `set b to a` shares a record; use `copy` to keep the old one.
14. **Windows out-of-office** has no supported API; `PR_OOF_STATE` needs
    checking against a real server before the server offers it.
15. **Rules are slow to save** (6-7 s): batch rule changes into one save.

## Still open

Proposing a new time; delegate access to another person's calendar (needs a
permission granted by an admin or the owner); the online archive (not in this
tenant; the work check covers it); whether `PR_OOF_STATE` writes reach the
server; another way to send meetings from the Mac.

Test leftovers: probe items in the test mailboxes (sent mail, meetings, Deleted
Items) and Ben's "[omcp-probe] plain" event with Ana as attendee, never sent.

## Found while building phase 3 (2026-12-17)

- **Mac drafts belong to the default account** unless made inside the other
  account's Drafts: `make new outgoing message` with `account` set to a second
  account still stores it in the default account's Drafts. Making it `at` that
  account's `drafts` keeps it there.
- **Mac replies and forwards are made in "On My Computer/Temporary Items".**
  `move` puts them in Drafts but returns nothing and changes the id: find the
  new item by comparing the folder's ids before and after.
- **Mac name lookup works for recipients**: `resolve names` turns "Ana Ruiz"
  into her address.
- **Windows replies** come back in Drafts with "RE:" and the quoted original;
  text put on top through `HTMLBody` keeps the quote.

## Found while building phase 4 (2026-12-17)

- **pywin32 shifts times that have no zone.** Outlook's local times come back
  labelled UTC; a naive `datetime` written to `Start` is taken as local and
  converted to UTC (07:00 became 05:00 at UTC+2). Writing the local wall-clock
  time labelled UTC goes through unchanged (`com_time`). This also applies to
  `PatternEndDate` and `Recipient.FreeBusy`'s start.
- **A meeting's invitations were sent** when `PidLidFInvited` (0x8229, the
  appointment property set) is true; `delete_event` uses it to send the user to
  `cancel_meeting` instead, so attendees are told.
- **Sending an update resets the attendees' answers** to "none" in the
  organizer's tracking until they answer again.
- **`GetSharedDefaultFolder` without permission** returns a folder with an
  empty `FolderPath`, not an error; the server reports "no access".
- **Answering in a shared mailbox's calendar** (Full Access, no Send As) sends
  the answer as yourself: Ana's tentative for Team Support came from "Ana Ruiz".
- **Rooms**: the "All Rooms" address list holds them; a room added as a
  resource recipient fills `Location` itself, and Room Borealis accepted.
- **Mac `query freebusy`** returns "no info" for every slot when given several
  addresses at once; one address per call works. The result is a flat list:
  address, start, then subject, location, status for each slot (the subject is
  filled only for the account's own calendar).
- **Mac attendee `status` can't be read** (-1728) for meetings others organize;
  the server reports "unknown".
- **Mac recurring events** are one event each, at the first time (no occurrence
  expansion in the dictionary); see "Series on the Mac" below.
- **Mac `accept meeting`** with `sending response` sent "Accepted:" from Ben
  (in his Sent Items) to Ana.
- **Mac empty events**: adding an attendee to an event the server doesn't have yet
  leaves one without a subject, of the half hour it is, busy, on the server too
  (seen again 2026-12-30). It is an event like any other one without a title, and
  lists show both; they used to leave them out.

## Found while building phase 5 (2026-12-17)

- **Windows address book search**: `AddressEntries.Item(text)` finds the first
  entry at or after the text, but `GetNext` then does not continue from it. The
  server reads an address book of up to 3000 entries whole (any part of the
  name matches) and searches a larger one by name start with a binary search
  over `Item(index)`; `Recipient.Resolve` first catches addresses, aliases and
  names only one entry matches.
- **Rooms** are told apart by `PR_DISPLAY_TYPE_EX` (0x39050003) low byte 7;
  shared mailboxes look like people.
- **Windows person details** (`GetExchangeUser`, manager, direct reports,
  member of) take 1-2 s against Exchange Online; the search itself 40-180 ms.
- **Mac directory**: `resolve names` gives name, address and type
  ("public group address" for groups); rooms look like people. `search` returns
  nothing. `expand` lists a group's members when given the resolved record (an
  address string is refused, -1700). No job title, manager or reports.
- **Mac contacts and tasks** live in each account's "Contacts" address book
  and "Tasks" task folder (`list_folders` now shows them).
- **Mac "completed"** is the name of three enumerators; appscript picks the
  wrong one for the to-do flag (-1700), so the server uses the code `FlCo`.
- **Mac tasks** keep no percent complete or status beyond done / not done.
- **Mac plain text** (notes, task bodies) comes back with a trailing CRLF.
- **A linked picture in a forwarded invitation (Windows)** shows in the editor
  (`Shapes`) until the item is saved, and is gone when it is opened again.
- **A reply to a plain-text message on the Mac** is plain text itself: `has html`
  is false and `content` has no tags, but lines, `<address>` and all. The quoted
  message is `On 26/12/2026, 0:24, "Ben" <ben@example.com> wrote:` with the text
  below it moved in by four spaces. With anything set as HTML in it, Outlook
  reads all of it as HTML: the lines run together and the address is gone. In
  other replies the quoted message is in `<span id="OLK_SRC_BODY_SECTION">`,
  also after `content` was set.

## Found while building phase 6 (2026-12-17)

- **Windows drafts can't be flagged**: `MarkAsTask` on an unsent item fails
  ("only valid on items that have been sent or received"); the server says so.
  `MarkAsTask(olMarkNoDate)` then `TaskDueDate` gives a follow-up with a date;
  `MarkAsTask(olMarkComplete)` completes it; `ClearTaskFlag` clears it.
- **Deleting is permanent inside Deleted Items** on both platforms, so the
  server refuses messages and folders already there. Events are the exception
  since 0.9.0 (below). A Windows folder's
  `Delete` moves it to Deleted Items; on the Mac the server moves the folder
  there instead of using `delete`.
- On the Mac a deleted contact or task can no longer be reached by its id;
  a deleted draft can (2026-12-25).
- **Mac moves between an Exchange account's folders keep the id**, as do
  moves between folders on this computer (2026-12-25); the server
  still finds the new id by comparing the folder before and after, since moves
  out of "Temporary Items" do change it.
- **Mac categories are shared by every account** in the app (the user's
  personal account included); colors come back as 16-bit RGB. Test categories
  made on the Mac must be removed afterwards.
- **Windows `list_folders` over all stores** took 10 s with the shared mailbox
  open (online); worth a look when packaging.

## Found while building phase 7 (2026-12-17)

- **Windows out-of-office does not work through scripting** (Exchange Online):
  `PR_OOF_STATE` on the store plus the hidden "IPM.Note.Rules.OofTemplate.
  Microsoft" item in the Inbox (`Inbox.GetStorage`) are accepted and read back,
  but no automatic reply was sent and Outlook showed no "Automatic Replies" bar.
  The server refuses both tools on Windows. Older on-prem Exchange honoured
  `PR_OOF_STATE`; worth one check at work (item for the work check).
- **Mac out-of-office works end to end**: `set autoreply data` with the edited
  whole record; a scheduled reply went out to Ana within seconds. Turning it off
  clears the schedule.
- **Rule recipients**: `Recipients.ResolveAll` inside a rule opens Outlook's
  "Check Names" dialog for an unknown name and blocks until someone answers
  (the 60 s budget caught it; the dialog had to be cancelled in the VM). The
  server resolves each name on its own first (`CreateRecipient().Resolve()`
  shows no UI) and adds the SMTP address.
- **pywin32 object properties**: `MoveToFolder.Folder = folder` is silently not
  set (late binding uses PROPERTYPUT); the rule then fails to save with
  "invalid actions or conditions" when `Enabled` is set. PROPERTYPUTREF works
  (`set_ref`).
- **Rule saves take 1-4 s**; rules with a category action run only in Outlook
  (`IsLocalRule`), move-only rules run on the server. A "delete" action reads
  back as move to Deleted Items + stop.
- **Rule end to end**: Ben's message with the subject word landed in
  Inbox/omcp-rule with the category.
- **Windows signatures** are files in `%APPDATA%\Microsoft\Signatures`
  (.htm/.txt/.rtf); the server writes .txt (UTF-16) and .htm. **Mac signatures**
  are shared by every account; test ones must be removed afterwards.
- **Mac has no rules** in its scripting dictionary.

## Found while packaging (2026-12-17)

- **Folder listing of a shared mailbox read live** costs about 0.3 s a folder
  (each `Folders` and `PropertyAccessor` is a trip to the server). Reading
  "hidden" and "has subfolders" (`PR_SUBFOLDERS`) in one `GetProperties` call
  and not opening leaf folders halved the own mailbox (0.47 -> 0.20 s); the
  shared one stays about 7 s.
- **Outlook losing its Exchange connection** made two calls run into the 60 s
  budget and one raise "Network problems are preventing connection to
  Microsoft Exchange." Errors no tool foresaw now reach the client as
  "Outlook reported: <Outlook's own words>" instead of a bare "Error executing
  tool" (COM excepinfo on Windows, the Apple event's message and code on the
  Mac).
- **Offline bundle** (Windows x64): the Word bundle's portable Python 3.12 +
  `uv pip install --target` for Windows; check and a 13-call MCP session
  through `run-ms-outlook-mcp.cmd` passed in the VM.

## Found while adding outlook_update_draft (0.2.0, 2026-12-18)

- **Editing text in a draft's HTML.** Windows keeps a draft as Word HTML: long
  lines wrapped with CRLF inside the text, `&nbsp;` for some spaces, a
  `<style>` block in `<head>`. `edits` therefore match text between tags only
  (never in a tag, the head or a style), with any spacing in `find` matching
  any spacing, and characters matching their entities (`&eacute;`, `&#8211;`,
  `&#x5D0;`). Text that runs across a formatting change (`<b>From:</b> Ana`)
  is not found: the tool says so and changes nothing.
- **Live, both platforms:** subject, Cc/Bcc/To replaced (To emptied),
  importance, an attachment swapped (names match without case), a text edit in
  a new draft and in a reply. Byte diff of `HTMLBody` before and after on
  Windows: only the edited characters changed; the reply's quoted original
  untouched (on the Mac, read back as text). A failed edit in a batch of two
  left the draft as it was; a received message was refused.

## Found while adding outlook_get_conversation (0.2.0, 2026-12-18)

- **Windows:** `MailItem.GetConversation().GetTable()` gives the thread across
  the store's folders in one call (0.2 s for 4 messages). It leaves Deleted
  Items out, even for the message it was asked from: the tool adds that one
  back. The table's ids are the short form (48 hex digits) and an item's own
  `EntryID` the long one (140): compare with `Session.CompareEntryIDs`, or the
  message asked about is listed twice. Where a store keeps no conversations, the tool falls back to the
  topic (`PR_CONVERSATION_TOPIC`) in the store's mail folders.
- **Mac:** legacy Outlook's scripting has no conversations. `headers` holds the
  raw headers, lines separated by a bare CR. Mail sent from the Mac has
  `Thread-Topic`, `Message-ID` and `In-Reply-To` but no `Thread-Index`; mail
  delivered by Exchange has all of them. The tool takes the account's
  messages whose subject holds the topic (one filtered request a folder,
  about 1 s for 8 folders) and keeps those linked to the message through
  those headers; unsent drafts (no headers yet) go by topic, as Outlook does.
- **Both:** a meeting's "Declined:" answer is in the invitation's thread.
  Quoted text is cut at Outlook's separators (underline line, "-----Original
  Message-----", "On ... wrote:") or a block of three "Name: value" header
  lines in any language holding an address or a date.

## Found while adding delayed delivery, receipts and sensitivity (0.2.0, 2026-12-18)

- **Mac:** none of them can be set. `is read receipt requested` is read-only
  (setting it fails), and the dictionary has no sensitivity and no delayed
  delivery. The tools refuse before changing anything.
- **Windows, live (Ana to Ben):** `DeferredDeliveryTime`,
  `ReadReceiptRequested`, `OriginatorDeliveryReportRequested`, `Sensitivity`
  set on a draft and read back; `4501-01-01` takes a delay off again.
  - Outlook rounds the delay up to the whole minute (00:19:41 -> 00:20:00).
  - Sent with a delay, the message waited in the Outbox (cached mode) and
    left at 00:20:59; Ben had it at 00:21:12. Its headers held
    `Sensitivity: company-confidential`, `Disposition-Notification-To` and
    `Return-Receipt-To`; the "Delivered:" receipt reached Ana a second later.
  - Not tried end to end: the read receipt coming back (Ben must open it in
    Outlook and allow the receipt).

## Found while adding signatures and right-to-left text (2026-12-18)

- **Fonts of new drafts.** Bare HTML set as `HTMLBody` showed in Times New
  Roman: Outlook's fonts live in its own HTML (`<style>` for `p.MsoNormal`),
  which a new item only gets when its inspector is made (`m.GetInspector`,
  never shown). New drafts and `body` rewrites now go into that HTML, and
  paragraphs carry `class=MsoNormal`. Outlook's paragraphs have no space
  between them: a blank line is an empty paragraph (`&nbsp;`).
- **Right to left.** `<p dir="rtl" style="direction:rtl;text-align:right">`
  is honoured on both platforms. Windows shows Hebrew in the complex-script
  font (Arial, "Body CS"). Legacy Outlook on the Mac has no `MsoNormal` style
  (paragraphs get a margin) and shows Hebrew in Times (Aptos has no Hebrew):
  on the Mac each paragraph says `margin:0`, and right-to-left ones Arial.
- **Default signature, Windows.** Making the inspector also adds the account's
  default signature where Outlook knows it (`_MailAutoSig` in the HTML).
  With Microsoft 365 roaming signatures the choice lives in the cloud:
  neither `Common\MailSettings` nor the profile's account key
  (`...\9375CFF0413111d3B88A00104B2A6676\0000000n`, `New Signature`,
  `Reply-Forward Signature`, UTF-16) is read by Outlook then. The tool reads
  the profile key itself as a fallback (where on-premises Outlook keeps it):
  live, with the key set, the named signature went below a new draft and a
  reply. Outlook's own insertion with a roaming default is not tried (the
  test tenant has none set).
- **Default signature, Mac.** The dictionary has signatures but nothing that
  says which is an account's default: "default" is refused; names work.
- **Signature files with pictures** (a `name_files` folder beside the .htm):
  the pictures are left out of a named signature, with a note.

## Found while adding outlook_read_attachment (2026-12-18)

- The tool saves the attachment with the same call as outlook_save_attachment
  into a temporary folder, reads it there and removes the folder. Outlook for
  Mac writes into the temporary folder without asking for access.
- Office files are read from their XML (no Office, no extra packages); PDF
  with pypdf. A PDF made in visual order (some printers' PDFs) gives Hebrew
  words in reverse order: the PDF holds them that way.
- Windows: an attached Outlook item (olEmbeddeditem) saves as .msg;
  `Session.OpenSharedItem` opens a .msg without showing it, `Close(olDiscard)`
  after. Its sender is an X500 path for Exchange users: the address comes
  from `Sender.GetExchangeUser()`.
- Outlook for Mac gives every attachment a Content-ID. Windows read that as
  "inline" and so the conversation tool left those files out. Inline now
  also needs the HTML body to point at it (`cid:<id>`).
- Pictures go back as MCP image content from outlook_run; outlook_run_steps
  answers in one JSON document, so there it gives a note instead.

## Found while adding single occurrences (2026-12-18)

- Windows: occurrences listed with `IncludeRecurrences` all carry the series'
  EntryID, so an id from the list used to reach the whole series. An
  occurrence's id is now `<EntryID>@<first planned start>`, and
  `GetRecurrencePattern().GetOccurrence(<that time>)` finds it again, also
  after it was moved. A moved occurrence (RecurrenceState 3) gets its first
  planned start from the series' `Exceptions` (`OriginalDate`).
- An occurrence's `Parent` is its series, not the calendar folder.
- Deleting an occurrence does not put anything in Deleted Items.
- Mac: the dictionary has `is occurrence`, `recurrence id` and `master`, but
  only for occurrences Outlook has an event of their own for; the plain ones
  are worked out from the series (see "Series on the Mac" below).

## Found while adding the small items (2026-12-18)

- Categories. Mac: renaming a category renames it on every message that has
  it, and deleting takes it off them (categories are app-wide). Windows:
  messages keep the old name either way, shown as a category not in the list.
  The Mac's `categories` is a property of the application: reach one through
  `categories.get()`, not by index.
- Rules (Windows, Exchange): a rule's "delete" is kept by the server as "move
  to Deleted Items" plus "stop processing more rules". The server shows it as
  delete again and treats `delete: false` as dropping that move. An update
  that leaves only "stop" is refused, like create.
- Saving a message. Windows: `MailItem.SaveAs` writes .msg (olMSGUnicode),
  HTML and text with Outlook's From/To/Subject block; PDF = that HTML opened
  in Word (hidden, read-only) and `ExportAsFixedFormat`. Mac: .eml is the
  message's `source`; `cupsfilter` cannot turn HTML into PDF, so the PDF comes
  from AppKit (NSAttributedString from HTML, NSPrintOperation to a file)
  through JavaScript for Automation. Its HTML import puts table cells on lines
  of their own, so the header block is plain lines.
- Folder walks. Listing the 24 folders of the shared mailbox takes 7-10 s
  (a server trip a folder); a whole-store search spent about half its 4 s on
  the walk. Kept two minutes per store: a repeated listing 0.03 s, a store
  search 2.3 s.
- Proposing a new time has no method in Outlook's scripting on either
  platform, so it was left out; forwarding an invitation as an attendee was
  left out too (it needs a second Windows account to test).
- Sending (Windows, found 2026-12-18): since 0.3.0 a draft gets Outlook's
  fonts by creating its inspector (never shown). `MailItem.Send` then fails
  with "The parameter is incorrect", even from a new process, until an
  inspector of the draft is closed with save. send_draft now does that first;
  a saved draft gets no second signature. Checked: new, signature, HTML,
  updated, reply, forward, list row, read receipt, meeting send and cancel.

## Events in Deleted Items (2026-12-21)

- **Windows**: an appointment in Deleted Items is found by its message class
  (`IPM.Appointment%` on `PR_MESSAGE_CLASS`). `Move` to a calendar restores
  it, a series with its recurrence. `Delete()` on it removes it from Deleted
  Items; an Exchange mailbox may keep it in Recoverable Items for a while.
  The server does that only with `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, and
  only for an event already in Deleted Items.
- **`Move` of an appointment into Deleted Items is not a delete**: Outlook
  left the appointment in the calendar and made a mail copy.
- **A plain appointment's `GlobalAppointmentID` is made up anew at each
  read**, so it can't match the deleted copy. A delete finds it as the one
  event in Deleted Items with the same subject and start that wasn't there
  before.
- **Mac**: a deleted event is out of scripts' reach: in no calendar, and
  Deleted Items lists only messages to scripts.

## Found while fixing the calendar (2026-12-25)

- `Recipient.FreeBusy` answers for 29 days from the midnight it is given,
  whatever the month and the minutes per character (1 to 1440 tried); 42 days
  of one person take 0.6 s in two questions.
- **Only days 2 to 28 of those 29 can be relied on** (2026-12-29, at UTC+3; other
  zones not tried). What is over by midnight **UTC** of the first day is missing, and
  so is all that begins on the last day, as if it were free. With meetings at every
  hour of one day, those of 0:00 to 2:00 were missing when it was the first day, and
  all 24 when it was the 29th; what began before the 29th is there on it. So the
  server asks from a day earlier and uses days 2 to 27, one less than was complete
  here. That leaves a whole day at each end, and no time zone is more than 14 hours
  from UTC.
- Its characters count real time: after the clocks change, a 09:00 meeting is
  at the place of 08:00. Python's and Outlook's local time agree on every day
  from 2026-12 to 2029-12 (Jerusalem).
- "Working elsewhere" comes back as 5, not the 4 of the documentation, and it
  wins over everything in the same time: an all-day one hides the meetings of
  that day. So the server marks it `may_hide_meetings`, and it is not free.
- A whole series refuses `Start`, `End` and `AllDayEvent` ("The object does not
  support this method"). Its pattern takes `StartTime` and `Duration`, also
  past midnight. Saving a new time puts every changed occurrence back as
  planned, and the deleted ones too.
- An attendee taken off with `Recipients.Remove` gets a cancellation only when
  `Send` comes before `Save`, on an item opened after the last save. That
  `Send` goes to no one else, so a change to the meeting needs its own first.
  Once the removal is saved, Outlook tells them nothing; putting them back,
  saving, opening the item afresh, and removing and sending does. When the
  only attendee is removed, no one is told.
- Outlook puts no mark on an attendee that tells one invited from one only
  added. `PidLidOwnerCriticalChange` of the meeting is the time it was last
  sent, from a program or from its window; saving does not change it.
- A named property set on a meeting stays on the organizer's copy: it is not
  on the requests in Sent Items.

## Categories and repeating tasks (2026-12-25)

- `Categories` is one text, joined with the region's list separator ("," here,
  ";" in many regions). The list itself is the property
  `urn:schemas-microsoft-com:office:office#Keywords`: `PropertyAccessor` gives
  a tuple and takes a Python list, and a `Table` column of that name gives a
  tuple too. `Categories.Add` refuses a name with "," or ";" in it, and a text
  set as `Categories` is split at both, whatever the region. One
  `GetProperty` takes about 2 ms.
- One occurrence of a series refuses its own categories either way ("The object
  does not support this method", "The operation failed").
- A repeating task marked done (`MarkComplete`, `Complete` or `PercentComplete`
  100, each on its own) moves on: the item and its id become the next turn, and
  the finished turn becomes a new, completed item. The last turn just completes.
  A `DueDate` or `StartDate` that moves its turn splits it off in the same way,
  still open, even to the day of the next turn; the dates it has already do
  not. With both in one `Save`, one turn is split off: completed, with the new
  dates. A subject, notes, categories or priority set before `MarkComplete` are
  in both turns, saved in between or not; Outlook puts "------------" above the
  next turn's notes. A reminder moves on with the series by one turn, and is
  off in the finished one.

## Found while making changes safer (2026-12-25)

- A yearly `RecurrencePattern.Interval` counts months: 12 is every year, 24
  every 2 years, and that is what it reads back as. It is set after
  `DayOfMonth` and `MonthOfYear`.
- `SaveAs` as HTML puts the pictures in a folder named after the file
  ("Plan_files"), so writing under another name and renaming the file breaks
  its links. Outlook lets go of a file once `SaveAs` or `SaveAsFile` returns.
- A file open in another program can't be renamed on Windows, so moving the
  old file aside also tells whether it can be replaced.
- `Items.Add(0)` on a mail folder makes the draft in Drafts, not there; make
  it with `CreateItem` and `Move` it.
- **Mac: a script's `delete` of a message in Deleted Items removes it for good**,
  without a question, in On My Computer's Deleted Items too. An account names
  its own (`deleted_items`); nothing names the one on this computer, which has
  the id 5 (Inbox 1, Outbox 2, Sent Items 3, Drafts 4, Junk E-mail 6), in the
  folder `on_my_computer`. A folder there has no `account`.
- **Saving a message as HTML writes into the pictures folder that is there**:
  its own files are replaced, any other stays. The folder always holds a
  `filelist.xml`.

## Big folders and recipients on the Mac (2026-12-25, Outlook 16.118)

- One property of a whole folder is one question and quick: 0.3 s for 6,600
  messages. A test (`messages whose ...`) runs over the folder again for each
  property read: 1 to 2 s each. One message's property is 8 ms, so 25 messages
  asked one by one with their categories take longer than the whole column.
- `messages a thru b` counts from 1 and has both ends in it; past the end it is
  error -1719. Outlook's own order is newest first, but for messages without a
  time (drafts in Deleted Items), which can be anywhere.
- Moving inside an account keeps a message's id; to another account or to On My
  Computer gives a new one.
- A recipient with a name and no address is accepted and shown in the draft. One
  whose address holds two ("a@x, b@x") is too, as one broken recipient.
- `make new incoming message` fails, and from then on Outlook ignores every
  change without an error, until it is started again.
- Every recipient has a type, in drafts, replies, forwards and received mail:
  `unresolved address`, also when it has an address. One that Outlook doesn't
  know has no address.

## Folder names, stores and conversations (2026-12-25)

- `FolderPath` writes "/", "\" and "%" inside a name as %2F, %5C and %25;
  `Name` has them as they are.
- Two data files made with `AddStoreEx` are both named "Outlook Data File",
  with the same `FolderPath`; `Store.FilePath` tells them apart. After the root
  folder of one is renamed, `DisplayName` came back as a mix of both names.
- `Conversation.GetTable` takes in messages of other open stores (a copy in a
  data file showed up), in no promised order. `Sort("[ReceivedTime]")` works
  once the column is added, and puts an unsent draft at its own time.
  `GetItemFromID` with the wrong store's id fails; the row's
  `PR_STORE_ENTRYID`, through `BinaryToString`, is the right one.
- **`GetDefaultFolder` makes a folder in a data file that has none**: Drafts,
  Junk Email, Calendar, Contacts, Journal, Notes, Tasks and RSS Feeds, which
  Outlook then doesn't let anyone delete or rename. It fails for Sent Items and
  Outbox, and for the Inbox gives a hidden folder without a name, also when
  there is a folder called "Inbox". Its `Name` reads as "", or, once the file
  has Drafts, fails so that pywin32 returns a method in its place. That hidden
  folder keeps the ids of those that exist (0x36D00102 Calendar to 0x36D40102
  Tasks, 0x36D70102 Drafts, the fifth in 0x36D81102 Junk Email); the property
  is missing for the others.
- In an Exchange mailbox `GetDefaultFolder` takes about 20 ms, a shared one
  too; going through the names of a shared mailbox's top folders takes 3 s.

## Whether an invitation was sent (2026-12-26)

- `PidLidFInvited` (0x8229) is false on a meeting only saved, and true once it
  was sent. An occurrence of a series, also a moved one whose change was not
  sent, has what its series has.

## Series on the Mac (2026-12-25, Outlook 16.118)

- A series is one event, at its first time. `get occurrence of <series> at
  <exact start>` gives an occurrence, but makes an event of it in the calendar,
  even when it is only looked at. So the server works the times out from the
  event's `icalendar data` (8 ms each) and leaves the calendar as it is.
- An occurrence that was moved, changed or only looked at has an event of its
  own (`is occurrence`, `master`, `recurrence id` = its planned start), and a
  VEVENT with a RECURRENCE-ID in the series' text. A deleted one is an EXDATE.
- What Outlook makes of rules: the 31st is the last day of a shorter month,
  29 February is the 28th in other years, "the last weekday" is written
  `BYDAY=-1MO,-1TU,-1WE,-1TH,-1FR`, UNTIL is the last day at 23:59:59, and a
  first day that the rule doesn't name is not one of COUNT.
- Times are in the series' own time zone. `X-ENTOURAGE-CFTIMEZONE` in its
  VTIMEZONE is the name the system knows ("US/Eastern").
- An occurrence only looked at has the lines of its series in that text, but for
  `X-MICROSOFT-CDO-BUSYSTATUS`, `INSTTYPE` and its own times.
- `all day flag` set alone changes neither the hours of an event nor the changed
  occurrences of a series (tried 2026-12-26).
- Setting `start time` leaves the end where it was, and an end before the start
  is accepted without an error.
- `default calendar`, `default address book` and `default task folder` of an
  account give its own folders, whatever the language of their names.

## A new text in a draft, and invitations (2026-12-25)

- **What Outlook gives of an invitation.** A `MeetingItem` has no `HTMLBody`:
  the property is missing, `PR_HTML` answers "does not support this
  operation", and `RTFBody` is RTF. Nor has an appointment. `Reply` of any
  meeting message, and `Forward` of an answer to one, give an ordinary message
  with HTML. `Forward` of an invitation or a cancellation gives a meeting
  message (`IPM.Schedule.Meeting.Request`, unsent, saved in Drafts).
- **Text above a forwarded invitation.** Setting `Body` flattens the
  invitation. The Word editor of its inspector, never shown, takes formatted
  text: `Range(0, 0).FormattedText = <another editor's Content>.FormattedText`
  keeps bold, links and right-to-left paragraphs, and the invitation's own
  text. `Range.InsertFile` of an .htm did nothing and gave no error.
- **An editor's text is not the item's yet.** Only the first inspector of a
  process passed it on by itself. For the next ones `Body` stayed as it was,
  also after `Save`, a changed subject, half a second's wait or typing; nothing
  said so. `Inspector.Close(0)` (olSave) passed it on every time (4 of 4).
- **Signatures in a draft.** `HTMLBody` keeps `id="Signature"` and
  `<a name="_MailAutoSig">` through `Save`, and the Mac's `content` keeps the
  id. A reply has the marks of the message it quotes as well, so only one
  above the quote says that Outlook added a signature.
- **Outlook marks all of a signature.** With the bookmark over plain, bold and
  coloured lines, a picture, a link and a table, every paragraph and cell of it
  came out in `<a name="_MailAutoSig">` or a span with
  `mso-bookmark:_MailAutoSig`, the picture too. A line typed below it had no
  mark, so the last mark is where the signature ends.
- **A reply or a new message.** `ConversationIndex` has 44 characters in a new
  draft, also with "RE:" typed in the subject, and 10 more for each reply or
  forward before it (64 and 74 seen), saved or not.
- **On the Mac** a forwarded invitation is an ordinary outgoing message whose
  `content` can be read and set.
- `FreeBusy` of an outside address fails with "Cannot load free/busy
  information."

## People, contacts and rules (2026-12-26)

- **Outlook's own filter for contacts tells accents apart**: `cn LIKE '%jose%'`
  doesn't find "José", nor "zurich" the company "Zürich". So the server reads
  the folder's table (200 rows at a time; two contacts in 16 ms) and compares
  the names itself.
- **A contact added from the address book** has the address type "EX" and
  "/o=ExchangeLabs/..." as `Email1Address`. `CreateRecipient` of that resolves
  to the colleague's entry, with the SMTP address, in 8 ms. `Email1DisplayName`
  is "Ben Cohen (ben@example.com)".
- **Ids in a table are short ones** in an Exchange mailbox ("EF000000...", 48
  characters). They open the item, also after Outlook was closed and opened,
  but aren't equal to the id the item gives; the column 0x66700102 has that one.
- **A rule's parts**: `Conditions`, `Exceptions` and `Actions` list every kind
  there is, those not used with `Enabled` false. Reading one rule whole takes
  0.2 s.
- **On the Mac** a contact's business address is five fields. Setting the street
  leaves the city, state, postal code and country as they were.

## On My Computer, and a second "Inbox" (2026-12-26)

- **Mac**: `on_my_computer` is a mail folder of its own (id 7) with the name
  "On My Computer". Its folders have it as `container` and no `account`. A folder
  made `at` it, and a message moved to one, stay on this computer; the message gets
  a new id. A reply to it is made like any other and moved to an account's Drafts.
- **Windows**: `GetDefaultFolder(6)` of a data file added a moment ago gives a
  folder whose `Name` is empty, even when "Inbox" is among its folders.
- A mailbox whose own Inbox is called something else ("Postvak IN") may have
  another folder "Inbox" at its top. A path couldn't tell them apart, so that one
  is written "%49nbox". Not tried in such a mailbox: we have none.

## What the user has in front of them (2026-12-25)

### Windows

- `ActiveWindow` is the window in front among Outlook's own, whether or not
  Outlook is: an Inspector (class 35, `CurrentItem`) or the Explorer (34).
  `ActiveExplorer().Selection` has the main window's items meanwhile.
- **An occurrence of a series in a window of its own** has the message class
  `IPM.OLE.CLASS.{00061055-0000-0000-C000-000000000046}`; its `Class` is 26
  as for any event. A new message not saved yet has the `EntryID` "".
- Changes made in an open window and not saved: `Saved` is False. An
  occurrence moved that way already has its new `Start`, though the series
  doesn't know that time yet.
- A received mail opened from a .msg file has the `EntryID` "" too, but is
  `Sent` and `Saved`. A post (class 45) has no `Sent`.
- With messages shown as conversations, selecting a collapsed one gives its
  newest message (`Selection.Count` 1). `SelectAllItems` is refused there.
- `Display` fails while a dialog is open: "Outlook can't do this because a
  dialog box is open."
- **The working week** (File > Options > Calendar) is in the default
  calendar's hidden item `IPM.Configuration.WorkHours`, property 0x7C080102:
  XML with `WorkDays`, and `TimeSlot`s with `Start` and `End`. Those times are
  in the zone its `TimeZone` describes (`Bias` in minutes behind UTC, as in
  `CurrentTimeZone.Bias`), not always the computer's. The computer has
  a copy: `HKCU\Software\Microsoft\Office\16.0\Outlook\Options\Calendar`,
  `WorkDay` (Sunday 128, Monday 64 ... Saturday 2) and `CalDefStart` and
  `CalDefEnd` in minutes. The two can differ.

### macOS (Outlook 16.118)

- `selection` is what is in the frontmost window: the item of a message's or
  contact's window, or the text marked in a draft (`current messages` has the
  draft itself). `selected objects` is the main window's selection whatever is
  in front. The window of an event or a task gives neither the item nor an
  `object`, only its title.
- **One occurrence selected in the calendar** gives the whole series, with the
  series' first time. `open` on a series opens the window of the series.
- `windows` is in order, front first; hidden ones (`visible` false) are listed
  too, such as "0 Reminders". When Outlook is hidden all of them are.
- `open` opens a message, event, contact or task in a window of its own;
  `activate` brings Outlook to the front.
- **The working week** is in Outlook's preferences: `OLWorkWeek` (Sunday 1,
  Monday 2 ... Saturday 64), `OLStartOfWorkDay` and `OLEndOfWorkDay` in
  seconds. They are in the app's container: a program without Full Disk Access
  is told that the domain is not there, with no question to the user.

## Lists of messages, and searching by recipient and flag (2026-12-26)

### Windows

- **A table can have, besides Outlook's own columns**: the sender's SMTP address
  (0x5D01001F; none on mail the mailbox sent itself), the preview (0x3FD9001F, 255
  characters at most) and what was done last with the message (0x10810003: 102
  reply, 103 reply to all, 104 forward; a forward after a reply takes its place).
  They work in a mailbox, a shared one and a data file. `IsMarkedAsTask` is
  refused. `To` has names only, 255 characters at most. An emoji counts for two of them
  and can be cut in half. A subject has 253 at most, in the message itself too.
  Categories (`#Keywords`) come whole, and `LIKE` takes `_` and `[` as they are.
- `GetArray(n)` gives many rows at once: 377 rows of 18 columns in 20 ms, against
  1.2 s row by row, with the same values. It goes on where it stopped, may give fewer
  rows than asked for, and gives `()` at the end.
- **Flags**: `FlagStatus` is 2 for a flagged message and 1 for a completed one, but
  the filter `[FlagStatus] = 2` (or 0x10900003 `= 2`) finds nothing. `<> 0 AND <> 1` does.
- **Recipients**: a filter on 0x0E04001F (To), 0x0E03001F (Cc) or 0x0E02001F (Bcc)
  looks at one text of names, "Ben Cohen; Chen Wei". An address is there only when
  the recipient had no name. `urn:schemas:httpmail:to` finds nothing.

### macOS (Outlook 16.118)

- A property of all 6,655 messages of a folder takes 0.3 to 0.4 s, 0.05 ms for each. Of
  messages asked for by their places (`messages[1:200]`), 8 ms and 0.4 ms for each:
  80 ms for 200, 400 ms for 1,000. `email_address` of their `to_recipients` is the same.
- `properties` of one message has 40 fields in one question, its text among them: 14 ms,
  and 73 ms with an attachment of 12 MB. The texts of 30 mails of 117 KB take 160 ms.
  Its `source` is the whole mail, attachments included, so `properties` of many
  messages at once can be hundreds of megabytes.
- `replied_to`, `replied_to_all` and `forwarded` are kept apart. `todo_flag` is
  `not flagged`, `not completed` or `completed`; `due_date` is there only with a flag.

## Threads that wait for an answer (2026-12-26)

**Windows** (Outlook 16.0, Exchange Online)

- All that outlook_list_unanswered needs of a message comes as columns of a
  table: 43 folders with 528 messages of a month take 1.0 s, the first time
  2.3 s. A shared mailbox, read from the server, takes 10 s the first time,
  for the walk through its folders, and 2.6 s after that.
- Exchange's own out-of-office replies have the class
  `IPM.Note.Rules.OofTemplate.Microsoft`. Those of others look like mail, and
  only the header `Auto-Submitted` tells. No property has it: the named one
  (`auto-submitted`) is empty, and PR_AUTO_RESPONSE_SUPPRESS is set on ordinary
  mail that went through a group too. So the headers are read, of answers that
  came within 15 minutes.
- Outlook's own report that a message did not arrive (`REPORT.IPM.Note.NDR`)
  has a conversation id of its own, and no Message-ID, In-Reply-To or
  References. Only its topic (PR_CONVERSATION_TOPIC) is that of the message.
- PR_MESSAGE_TO_ME is false both for someone in Cc and for a member of a group
  in To. PR_MESSAGE_CC_ME (0x0058000B) tells them apart, and comes as a column.
- PR_CONVERSATION_ID means a thread only where PR_CONVERSATION_INDEX_TRACKING
  (0x3016000B) is true. That is so for all mail on Exchange but reports and some
  invitations sent from here. Without it the id is made of the topic, so all
  mail with the same subject has the same.
- PR_EMS_AB_PROXY_ADDRESSES (0x800F101F) of the user's own entry gives all their
  addresses, in 16 ms.
- When the user answered (PR_LAST_VERB_EXECUTION_TIME) comes in UTC in a table,
  since the column is asked for by its number.
- A message sent for a shared mailbox lies in the user's own Sent Items.
  SenderName and SenderEmailAddress are the user's; PR_SENT_REPRESENTING_NAME is
  the mailbox's, but in the sent copy it may be only its address, with
  PR_SENT_REPRESENTING_EMAIL_ADDRESS empty.
- Every message that Outlook saves has a ReceivedTime, in a data file as well: a
  draft's is when it was last saved, a sent one's when it was sent. Outlook sets
  it by itself and refuses to delete it, so a filter by date finds them all.
- An item made with `Items.Add("IPM.Note")` in any folder is saved to Drafts; it
  has to be moved after that.

**Mac** (Outlook 16.118, an Exchange account)

- `was_sent` is false for a draft, true for what was sent from here, and missing
  for what came in. `class_` tells invitations (`meeting_message`).
- The headers of 6,655 messages at once are too much for one answer (error
  -1741). In parts of 200 they come; a part that is still too much is halved.
- Asking for a property of messages by their places takes about eight times as
  long for each as asking for all of the folder, so a folder most of which is
  wanted is read whole. A folder of 6,655 messages takes 10 s, a mailbox with a
  few hundred 1.9 s.
- An Outlook that has been in the background for some hours sleeps ("App Nap":
  `ps -o pri` shows 4) and takes five times as long for every question: 50 s
  for that folder. It stays so while it is being asked.

## Writing for a shared mailbox (2026-12-26)

Ana, who can open the shared mailbox Team Support but may not send for it, in
classic Outlook with Exchange Online.

- `SentOnBehalfOfName` takes any words, "Nobody Atall" too, and keeps them in the
  saved draft (as 0x0042001F alone; the address properties beside it stay
  empty). So the server looks the name up itself and puts the address in.
- **A reply, a reply to all or a forward of a message in the shared mailbox has
  `SentOnBehalfOfName` = "Team Support" from the start**, made by a program too.
  The draft lies in Ana's own Drafts. A reply to all has Team Support itself
  among the recipients, as the message was to it. With the property emptied,
  the reply goes out as Ana.
- `Send` succeeds without the permission. Six seconds later a report
  (`REPORT.IPM.Note.NDR`, "Undeliverable: ...") is in the Inbox: "You do not have
  the permission to send the message on behalf of the specified user." The
  message is in Ana's Sent Items all the same.
- With "Send as" given in the Exchange admin center it worked within a minute: a
  new draft, a reply and a mail merge arrived with "From: Team Support" and its
  address, and nothing of Ana's. The copies are in Ana's Sent Items, none in the
  shared mailbox's.
- A forwarded invitation (a `MeetingItem`) has no `SentOnBehalfOfName`, and is
  from Ana (0x0042001F) also when the invitation lies in the shared mailbox. The
  property itself can be set and saved; whether Exchange goes by it is not tried.
- `Resolve` prefers the address book to a contact of the same name. A contact by
  another name comes as `SMTP` with the mailbox's address, which resolves to the
  mailbox. A name that only begins like an entry's resolves to it ("team sup").
- **Legacy Outlook for Mac, with "Send as" given** (2026-12-29): a new draft, one
  changed to be for the shared mailbox, a reply, a forward and a list of drafts
  arrived with "From: Team Support" and its address, and nothing of the person who
  sent them; one set back to "me" came from that person. The copies are in that
  person's own Sent Items.

## Changing a draft, and undoing a delete (2026-12-26)

Windows, Exchange Online, in the mailboxes of the test tenant and a PST:

- **A change that fails halfway stays in Outlook's memory, and the next one saves
  it.** With `Recipients` and `Subject` changed and `Attachments.Add` failing on a
  200 MB file, `GetItemFromID` gives the same item with the changes in it, for as
  long as something refers to it: a window (`GetInspector` makes one that is never
  shown), or the traceback of the error. The next `Save` then wrote the other
  recipient too. `Close(1)` (olDiscard) takes it back once nothing else here has
  the item, and closes the window; `Display(False)` opens it again.
- An item that is never saved (a new message whose attachment failed) stays in its
  hidden window until `Close(1)`.
- `IsWindowVisible` of the inspector's `IOleWindow` tells a window the user has
  from a hidden one, minimized too.
- What the user typed in the window is in the same item, `Saved` False, before
  they save it. To discard would drop that too. A `Save` by a program saves it
  with the rest. A new subject shows in the window's `CurrentItem` alone until then,
  and not even there while the cursor is still in the box; `Saved` is False from the
  first letter all the same.
- `Saved` turns False with any one change: the subject, a recipient more or less,
  the importance, the sender.
- Setting a recipient's `Type` moves them to another field, with the address they
  have, and the others keep their place. Removed and added again by name they would
  be looked up afresh. A `Recipient` taken by its number stays that person when one
  before it is removed.
- `Recipients.Add` puts someone there as often as asked: three times the same
  person are three recipients. One that didn't resolve has `Address` "", and its
  `AddressEntry` is an error ("The operation failed."). A contact group of the
  user's own has `Address` "" too, and an entry of type `MAPIPDL`.
- After `Delete` or `Move` the old id opens nothing. `Move` returns the item, and
  `Delete` nothing. The search key (0x300B0102) stays the same; a filter on it in
  Deleted Items finds nothing, and a table sorted by `LastModificationTime` has it
  in the first rows at once (17 ms). A copy has the same key as its original.
- **A message deleted in the shared mailbox goes to the user's own Deleted Items**,
  one deleted in a PST to the PST's.

Legacy Outlook for Mac 16.118, drafts in On My Computer (no account was
connected, so not tried in one):

- One recipient can be deleted alone (`to_recipients[n].delete()`), and one more
  added. There is no unsaved state: each change is made at once, so a change that
  fails halfway can only be told, not taken back.
- A deleted message keeps its id, and `folder` says where it is.
- A recipient that Outlook did not resolve has no address in its record. The record
  of one can be given to `make` as it is, for another field: name and address stay.

## Room sizes, join links and the length of answers (2026-12-27)

- A room's address book entry has its number of seats as 0x08070003
  (PidTagAddressBookRoomCapacity) when the administrator set it, and its place
  as the office (0x3A19001F). `PropertyAccessor.GetProperties` reads both and the
  address in one call; a property that is missing comes back as an error's
  number (-2147221233), not as an exception. Two rooms took 0.2 s.
- An event's `Body` on Windows writes a link behind words as
  "Join the meeting now <https://...>", so the address is in the plain text. The
  Mac's `content` (HTML) and `plain_text_content` both have it too.
- No meeting made by Teams itself was at hand, so the link is looked for in the
  place and the description, where every service writes it, and in no property
  of Teams' own.
- Characters of an answer, before and after (indents gone, and rows without
  what is empty, "no" or ordinary):

  | Answer | Before | After |
  |---|---|---|
  | 25 messages | 8,978 | 4,555 |
  | An Inbox of 6 | 2,810 | 1,679 |
  | 62 folders | 7,912 | 4,890 |
  | outlook_describe without names | 24,509 | 11,139 (Mac: 9,871) |

## Changing a series (Windows, 2026-12-27)

- **Any property set on a `RecurrencePattern`, also to the value it has, makes
  the next `Save` drop all of the series' moved, changed and deleted
  occurrences.** A new `PatternEndDate` alone does too. The pattern itself
  (`PidLidAppointmentRecur`) can't be written: `PropertyAccessor` answers
  "Object does not support property", and only a `Table` reads it. So what each
  changed occurrence has of its own is read first and given again after: five of
  them took 0.08 s.
- Setting the days or the interval moves the end: 8 Mondays became 9 with the
  interval set to 1 again, and 7 with Tuesday. So the end is set last. A new
  `StartTime` or `Duration` leaves it.
- `Occurrences` set while the series has deleted occurrences adds one for each,
  so 5 gives 6 places. The end is then set by its date.
- `PatternStartDate` stays where it was when the days change, also where nothing
  takes place: a "last Thursday" made on 4 January starts on 4 January, with its
  first occurrence on the 28th. So the server sets it to the first of the days.
- In a yearly "last Thursday of November" an `Interval` set after `MonthOfYear`
  makes it January. In a yearly date it is the other way round (above).
- `Instance` 5 is the last; `DayOfWeekMask` 62 is any weekday, 65 a weekend day,
  127 any day. The 31st is the last day of a shorter month.
- A single event given a pattern keeps its `EntryID`, also when it was sent.
- **An occurrence moved past the day of another changed one is in `Exceptions`
  twice:** as itself (`OriginalDate` with its time) and as `Deleted`
  (`OriginalDate` at midnight), and so is that other one. To delete the first
  "again" and then move it made it disappear. Moved back past a deleted one, that
  one is no longer in `Exceptions`, though it is still off the calendar;
  `GetOccurrence` for its time says so.
- Outlook moves no occurrence on or past another ("Cannot save this item"). A
  deleted one, or one that was moved away, does not count, so those go first.
  Moving one past the end of the series is taken.
- `StartTime`, `PatternStartDate` and the midnight of a deleted occurrence are by
  the clock of the series' own time zone (`StartTimeZone`); `GetOccurrence`, a
  changed occurrence's `OriginalDate` and everything else are local. For a series
  made in New York, 17:00 as `StartTime` was midnight in Jerusalem.
  `TimeZones.ConvertTime` turns one into the other; `TimeZones.Item` takes the
  `ID` of a zone.
- A series keeps the first day of the week it was made with, also with other days
  or another interval; `RecurrenceType`, once set, takes the one of Outlook's
  options. For every 2 weeks on Sunday and Monday it decides which Monday follows.
  No property tells it. Tried with an imported `WKST=MO`.
- An event that is never saved works out a pattern as well: with `Occurrences`
  set, `PatternEndDate` is the last day, and the other way round.
- On one occurrence `Categories` and `Sensitivity` can't be set ("The object does
  not support this method").
- An event may be longer than the time to the next occurrence: 3 days, each day.
- One `Send` of the series brings an attendee's calendar in line, the moved and
  changed occurrences included, also those they were never told of. For each
  upcoming deleted occurrence Outlook sends a cancellation again; for past ones
  it sends nothing.
- **One occurrence set to cancelled and sent is off the calendar at once.**
  `Delete` on it then opens a message box in Outlook, "You changed one of the
  recurrences of this item, and this instance no longer exists", and the call
  waits until it is closed.
- **An attendee elsewhere gets an update of a series without its changed dates.**
  Inside the organization the calendars were the same. To an Outlook.com mailbox
  the update came as iCalendar with one `VEVENT`: the new end and `EXDATE` for the
  deleted date, but no word of the one moved to another day, which stayed at its
  usual time there. `Send` on that occurrence alone, after it, put it right.
- **Outlook sends changed dates along with a series, but not after a new pattern.**
  `Send` on the series also sends each date that is not as planned, as a mail of
  its own and again with every sending, and an outside calendar then has it right.
  But once the pattern of a series that was sent has changed, neither this `Send`
  nor the next ones take them along. The first invitations of a series do, with a
  new pattern too.
- **Once a series with a new pattern is sent, its changed dates count as ones as
  planned:** `RecurrenceState` of each is 2, not 3, also of those that are in
  `Exceptions`. `Start` set to the value it has, then `Save`, makes it 3 again,
  and the next `Send` of the series takes it along: someone added after the new
  pattern had been sent got the series and both changed dates, at their times.
- **`Save` and `Send` can fail and have done it.** When a moved date in that state
  is sent by itself, every later `Send` of the series says "Member not found"
  (-2147352573), and the mail goes out: the time the item was last sent changes
  on the same object. The next `Save` with another pattern says so too. The
  pattern is saved then, all changed dates are gone, and a second `Save` of the
  same object works, so they can be put back. With its `Start` set anew before,
  none of it happens. Setting it while the date is put back does not help.
- **Sending dates out of `Exceptions` crashed Outlook** (0xc0000005 in
  OUTLOOK.EXE 16.0.20326, both times it was tried): `Exceptions.Item(n).AppointmentItem`
  with the pattern let go of, then `Send`, one date after the other. By
  `GetOccurrence` with the time each has, on the series opened anew, it did not.
- **`GetOccurrence` for a time with no occurrence** (deleted, moved away, not a day
  of the pattern, past the end) is always the same error: -2147352567 as for most
  of Outlook's errors, and within it (`excepinfo`) the code -2147467259. Others
  have another one there: -2147221241 for an item that is not found.
- Counting the changed dates of a series, each once, takes about 3 ms for each:
  0.34 s for `outlook_get_event` on a series with 120 deleted dates.
- 60 deleted dates of a daily series were put back in 2.7 s.

## The Mac with an Exchange mailbox (2026-12-27)

Legacy Outlook for Mac 16.118 with a personal Outlook.com account, and a person
in an organization's Microsoft 365 on the other side. Until then the Mac had been
tried with On My Computer alone.

- **The account connects.** The announced end of support for Exchange Online did
  not reach Outlook.com's mailboxes: mail came and went within seconds.
- **`properties` of a message with large attachments fails** with OSERROR -1741
  (`errAECorruptData`): the record includes `source`, and for a message with
  8 MB of pictures that is 17 MB. Each property alone is answered,
  `source` too (17 MB in 0.1 s), and saving such a message as .eml works. One of
  them kept a whole page of a folder from being listed.
- `headers` of 4,607 messages at once is too much as well, also -1741. In parts
  they took 53 s, so only messages on the same topic are read. The text is not the
  same twice, not even for one message asked again; the `Message-ID` in it is.
- **`meeting` of an invitation is a copy** without an id: `id` is
  `k.missing_value`, no error, for each of 24 whose event was gone. `accept`,
  `accept_tentatively` and `decline` on it change nothing, send nothing and give
  no error. On the calendar's own event they work, and the organizer gets the
  answer with its comment.
- `UID` in `icalendar_data` is the same in the copy and in the calendar, and in a
  series and each of its changed dates. The text for one date has a
  `RECURRENCE-ID`, also in the copy. Events and messages have an `account`. Looking
  for the start within a minute, or for the subject, finds the event in 10 ms;
  `start_time == ...` finds nothing.
- Answers for the series and for one changed date right after each other all
  arrived, in any order, and in the organizer's calendar each was on its own date.
  A declined date leaves the calendar at once. Once, an answer given two minutes
  after an update of the series had come in was lost: the event was as before and
  nothing was in Sent Items. The same calls again, five times, did not show it.
- An update of a series is in Deleted Items or the Inbox, as the server decides. A
  cancelled date stays in the calendar as "Canceled: ...", shown as free.
- `recurrence` is a record of enumerators (`k.weekly`, `{k.monday: True, ...}`).
  The rule in `icalendar_data` says the same, so that is what is read. An
  occurrence that was changed has the series as its `master`.
- An empty `location` is `k.missing_value`.
- Free times of the user's own account are answered; those of someone in another
  organization are not, and neither is a name from that organization's address book.

## The Mac with an organization's Microsoft 365 mailbox (2026-12-28)

Legacy Outlook for Mac 16.118 with a mailbox of the test tenant beside a personal
Outlook.com account, which is the default one, and classic Outlook on Windows on
the other side.

- **The account connects where EWS is on.** Microsoft turns it off per
  organization since October 2026 and for all in April 2027; the tenant's
  administrator had turned it on again, for Microsoft's own Office programs only.
- **Check the connection before calling something a fault.** On an unsteady one,
  answers to meetings seemed lost and events of new invitations missing after
  100 s. On a steady one (a check every second on both computers, none failed)
  events were there after 6 s, before the invitation itself, and all answers
  arrived within seconds. The lost answer of the day before (above) may have been
  the same.
- **The organizer's Outlook counts answers only when it is left alone**: none of
  six in 72 s while a script asked it every 3 s, five of them right after it
  stopped. The sixth was given 5 s after an update: that Outlook saved the meeting
  again 4 s after the answer had come in, and the answer was gone. The next answer
  is counted.
- **An all-day event is kept in UTC** once it was on the server: `timezone` becomes
  `Etc/GMT` and `start_time` 02:00 here (east of Greenwich; west of it, the evening
  before). The server has it right. A new start and end set then, midnight here,
  go to the server as 02:00 to 02:00, and so does `all day flag` set to the true it
  has already. With `timezone` set to `{name: "Asia/Jerusalem"}` first, the times
  are right there too; the offset is not needed, and not enough. A name Outlook does
  not know is refused (-1700); all 506 of the system's names with a "/" are taken.
  Changes to other fields move nothing.
- A timed event that another program keeps in UTC and that is made all-day here
  goes the same way, and the same `timezone` first puts it right. Setting it moves
  the times of a timed event, so they are set after it.
- **An all-day series** keeps the zone it was made in, from Windows and from the Mac;
  its text has `DTSTART;TZID="Israel Standard Time":…T000000`. Put in `Etc/GMT` by
  hand it starts at 02:00 here, with `DTSTART;TZID=UTC:…T000000`.
- `query freebusy` says `oof` for out of office. Working elsewhere comes as `free`.
- An event without attendees has an `organizer` too in such an account: oneself.
- `resolve names` asks one account's directory: with the personal account a
  colleague is not found. The start of any word of a name works, in 0.3 s.
- `attendees` of a whole calendar costs what `subject` does (20 events: 8 ms).
- **Another sender** can be set on a draft (`sender`), which has the account's own
  `email address` there from the start and after a sync. Without the right to send for
  that mailbox `send` gives no error; the message is back in Drafts seconds later,
  and Outlook's Sync Errors window says why.
- **One date of a series** (`get occurrence of … at …`) can be moved, and the server
  has it (see 2026-12-29 for what is lost). `accept meeting` or `decline meeting` on it leaves the
  answer in the Outbox for good ("An unknown error has occurred in Outlook"), all
  four that were tried; those for the whole series and for changed dates go out.
- An answer given while the calendar still has the meeting's old time is sent and
  counted. Sometimes Outlook drops it instead and says so in Sync Errors only
  (-19123, "was updated, so your response to the invitation was not sent").

Windows: a room's name is added to `Location` when a recipient is resolved, any of
them, also when it is there already ("Room Aurora; Room Aurora"). `Save` alone does
not resolve anyone; `Send` does.

## Making series, and one date of them, on the Mac (2026-12-29, Outlook 16.118)

In an Exchange calendar. What the server had was read from another user's Outlook
(free/busy), since the Mac shows its own idea of it.

- **`set recurrence`** takes a whole record in 0.06 s: `start date` (midnight),
  `end date` {`end type`, `data`}, `recurrence type`, `occurrence interval`, and as
  needed `day of month`, `month number`, `ordinal` (1 to 4, 5 is the last) and `days of
  week` with all seven. The server has the series half a second later.
- A start that is on no day of the pattern stays the event's start, and nothing
  happens on it: the first date has to be worked out before.
- Every second year is refused (-2710); every 24 months is the same. **996 months
  reach the server and 1008 do not**, without an error, and as long as such a series
  is there, no new event of that calendar reaches the server.
- **`get occurrence of … at …`** makes an event of that date, also when it is only
  looked at. It has an `exchange id` within a second, and sometimes another `id` then.
  A time at which there is none gives -10008.
- A date's times set in one `set properties` after it has its `exchange id` were on
  the server 48 times of 48, with other events coming and going meanwhile. Set at
  once, one in ten was undone. All its fields in one `set properties` are ignored,
  without an error; one by one they stay, except `is private` and `category`, which
  don't. An attachment stayed on the Mac in one test and went in another.
- **Whole days of a series kept in another time zone**: asked for midnight here,
  Outlook gives an event with that day, but notes the day before as the changed or
  deleted one (`EXDATE`), and asked for the day's start there it gives -10008. Series
  with hours are right in other zones too.
- **The server takes a date only between its neighbours**, on another day than either
  and without overlap, each where it is now; deleted ones don't count. The days are
  those of the series' own time zone: with one kept in New York's, seen from UTC+3, it
  took a date on the day here of the one before, and not one on the day there of the
  next. The Mac shows it in its new place all the same.
- **A series whose dates overlap** (5 days, every day) is taken by the Mac and never
  gets to the server; other new events do. Dates that touch (whole days, every day)
  get there. Outlook for Windows makes both.
- `get occurrence of` finds a date that was moved by the time it was planned for, and
  not by the one it has now. A date of whole days keeps its series' time zone, also in
  a series with hours.
- **`delete` of a date that has an `exchange id` stays on this Mac**: of 10 dates moved
  before, the server kept all 10 where they were. A change to the series sends the
  deletion too, also its own subject set again ("" for none: `missing value` is refused,
  -1700): 20 of 20, and the series' other moved
  and deleted dates stayed as they were.
- **A sender** (`sender` {name, address}) is taken on drafts, replies and forwards, any
  words as well as an address. `account` can be set on a draft too; it stays in the
  Drafts it is in, and gets that account's own sender. `resolve names` finds a shared
  mailbox by its name, the start of a word of it, or its address.

## Events made or changed a moment ago, on the Mac (2026-12-30, 16.118, Microsoft 365)

Tried with many changes in a row, which keep Outlook busy with the server.

- A new event has an `exchange id` after 0.4 to 1.9 s. The server's answers go on for
  up to 1.2 s after that; the only trace of one is a new `modification date`, in whole
  seconds, and not always.
- **Each answer undoes what was changed meanwhile**, without an error. 10 of 26 events
  moved right after they were made were back at their old time, here and for others. With
  a wait for the `exchange id` alone 4 of 14 were still wrong, one from 9:00 to 16:00. With
  two seconds in which neither property changes none of 94 was.
- An event the server is done with keeps every change: 20 of 20 changed twice, 0 to 1.2 s
  apart and without a wait, were as they should be. So an event is waited for once a minute at most.
- **An event deleted before it has an `exchange id` comes back** under another id: 28 of
  79. With one, none of 158.
- One date of a series made a moment before needs no such wait, since that path looks at
  what it did and tries again: 12 of 12 were right (6 moved, 6 deleted), and what of it
  shows in another user's Outlook was right there.
- What `outlook_create_event` sets right after `make` is safe: 52 of 52 events kept their
  place, text, reminder, pattern and whole days.
- Drafts (24), contacts (24) and tasks (35, deleted only) lost nothing and none came back.
