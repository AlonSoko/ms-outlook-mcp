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
| Out-of-office (`query autoreply data`) | **error -998** on this account (it worked on an Outlook.com account) |
| Directory lookup (`resolve names`) | **generic error** on this account |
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
4. **On the Mac, filter by account by hand,** and expect some Exchange calls
   to fail per account: out-of-office and name lookup failed on the test
   account. These need clear errors and another probe once the account has
   finished its first sync.
5. **On-premises differences** to confirm in the read-only work check: the
   online archive (not in this tenant), Exchange version 15.1/15.2 instead of
   15.21, free/busy and out-of-office through EWS, and legacy Mac Outlook
   needing EWS at all.

## Not probed yet

Probes that change data: creating, moving and deleting items in the PST;
drafts; sending between the test users; meeting requests and their replies;
room booking; recurring events; tasks and contacts. They need seeded data and
come next.
