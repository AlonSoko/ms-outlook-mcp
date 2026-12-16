-- Phase 0, macOS, part 2: meeting answers and settings writes.
-- Usage: osascript mac_write2.applescript <stage a|b> <account email> <peer email> <shared mailbox email>
-- Stage a: decline the probe invite, see the cancellation and the changed
--          occurrence, invite the peer, out-of-office on and back off,
--          a category made and removed, the shared mailbox.
-- Stage b: read the peer's answer to our invite.
-- Only "[omcp-probe]" items; mail only to <peer>, a test account.
on run argv
	set stage to item 1 of argv
	set acctMail to item 2 of argv
	set peer to item 3 of argv
	set shared to item 4 of argv
	set P to "[omcp-probe]"
	set out to {}
	tell application "Microsoft Outlook"
		with timeout of 120 seconds
			set acct to missing value
			repeat with a in exchange accounts
				if (email address of a) is acctMail then set acct to contents of a
			end repeat
			if acct is missing value then return "account not found: " & acctMail
			set ib to inbox of acct
			sync acct
			delay 10
			repeat with m in (every message of ib whose subject contains P)
				set end of out to "inbox = " & (subject of m) & " | meeting " & (is meeting of m)
			end repeat
			set myCal to missing value
			repeat with c in calendars
				try
					if (account of c) is acct and (name of c) is "Calendar" then set myCal to contents of c
				end try
			end repeat
			repeat with ev in (every calendar event of myCal whose subject contains P)
				set end of out to "event = " & (subject of ev) & " | " & (start time of ev as text) & " | recurring " & (is recurring of ev)
			end repeat
			if stage is "a" then
				try
					set ev to item 1 of (every calendar event of myCal whose subject contains (P & " decline me"))
					decline meeting ev comment "Declined by the probe" with sending response
					set end of out to "decline = sent"
				on error e
					set end of out to "decline.error = " & e
				end try
				try
					set ev to make new calendar event at myCal with properties {subject:P & " from Ben", start time:(current date) + 5 * days, end time:(current date) + 5 * days + 30 * minutes}
					make new required attendee at ev with properties {email address:{address:peer}}
					send meeting ev
					set end of out to "invite = sent"
				on error e
					set end of out to "invite.error = " & e
				end try
				try
					set oofWas to query autoreply data acct
					set end of out to "autoreply.before = enabled " & (enabled of oofWas)
					set autoreply data acct new data {enabled:true, autoreply message:"Away (probe)", external message:"Away (probe)"}
					delay 3
					set mid to query autoreply data acct
					set end of out to "autoreply.after_set = enabled " & (enabled of mid)
					set oofBack to oofWas
					set autoreply data acct new data oofBack
					delay 3
					set end of out to "autoreply.restored = enabled " & (enabled of (query autoreply data acct))
				on error e
					set end of out to "autoreply.error = " & e
				end try
				try
					set cat to make new category with properties {name:P & " mac category"}
					set end of out to "category = made"
					delete cat
					set end of out to "category = deleted"
				on error e
					set end of out to "category.error = " & e
				end try
				try
					set end of out to "delegated accounts = " & (count of delegated accounts) & " | other users folder accounts = " & (count of other users folder accounts)
				on error e
					set end of out to "delegated.error = " & e
				end try
				try
					set v to verify mailbox acct mailbox calendar folder user address shared
					set end of out to "verify shared calendar = " & v
				on error e
					set end of out to "verify.error = " & e
				end try
			end if
		end timeout
	end tell
	set AppleScript's text item delimiters to linefeed
	return out as text
end run
