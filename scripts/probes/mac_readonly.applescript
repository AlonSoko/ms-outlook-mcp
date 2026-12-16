-- Phase 0, macOS: read-only probe of legacy Outlook through AppleScript.
-- Usage: osascript mac_readonly.applescript <account email> <peer email>
-- Reads only the named account. Nothing is created, changed or sent.
on ms(t0)
	return ((current date) - t0) as text
end ms

on run argv
	set acctMail to item 1 of argv
	set peer to item 2 of argv
	set out to {}
	tell application "Microsoft Outlook"
		with timeout of 120 seconds
			set end of out to "outlook.version = " & (version as text)
			set acct to missing value
			repeat with a in exchange accounts
				if (email address of a) is acctMail then set acct to contents of a
			end repeat
			if acct is missing value then return "account not found: " & acctMail
			set end of out to "account = " & (name of acct) & " | server " & (server of acct) & " | server version " & (server version of acct)
			-- folders of this account, with counts
			set fl to mail folders of acct
			set end of out to "folders.count = " & (count of fl)
			repeat with f in fl
				try
					set end of out to "folder = " & (name of f) & " | messages " & (count of messages of f) & " | unread " & (unread count of f)
				on error e
					set end of out to "folder.error = " & e
				end try
			end repeat
			set ib to inbox of acct
			set t0 to current date
			set subs to subject of every message of ib
			set end of out to "inbox.bulk_subjects = " & (count of subs) & " in " & my ms(t0) & " s"
			-- calendars and contacts of this account
			-- "whose account is" errors -1700: compare each calendar's account instead
			set n to 0
			repeat with c in calendars
				try
					if (account of c) is acct then
						set n to n + 1
						set end of out to "calendar = " & (name of c) & " | events " & (count of calendar events of c)
					end if
				end try
			end repeat
			set end of out to "calendars = " & n
			try
				set end of out to "address_books = " & (count of address books)
			on error e
				set end of out to "address_books.error = " & e
			end try
			set end of out to "categories = " & (count of categories)
			try
				set end of out to "signatures = " & (count of signatures)
			end try
			try
				set ar to query autoreply data acct
				set end of out to "autoreply = readable"
			on error e
				set end of out to "autoreply.error = " & e
			end try
			-- directory and free/busy, as Outlook resolves them
			try
				set r to resolve names acct for name peer
				set end of out to "resolve.peer = " & (count of r) & " result(s)"
			on error e
				set end of out to "resolve.error = " & e
			end try
			try
				set fb to query freebusy acct for attendees peer range start time (current date) range end time ((current date) + 1 * days) interval 30
				set end of out to "freebusy.peer = " & (count of fb) & " entries"
			on error e
				set end of out to "freebusy.error = " & e
			end try
			try
				set end of out to "selection = " & (count of (get selection as list))
			on error e
				set end of out to "selection.error = " & e
			end try
		end timeout
	end tell
	set AppleScript's text item delimiters to linefeed
	return out as text
end run
