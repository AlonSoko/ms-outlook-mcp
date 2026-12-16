-- Phase 0, macOS: probes that change data, in legacy Outlook through AppleScript.
-- Usage: osascript mac_write.applescript <account email>
-- Works only on the named account and only on items whose subject contains
-- "[omcp-probe]": replies to the probe mail and accepts the probe meeting.
on run argv
	set acctMail to item 1 of argv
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
			set t0 to current date
			set subs to subject of every message of ib
			set end of out to "inbox = " & (count of subs) & " messages, bulk subjects in " & ((current date) - t0) & " s"
			set probes to (every message of ib whose subject contains P)
			repeat with m in probes
				set end of out to "probe message = " & (subject of m) & " | meeting " & (is meeting of m) & " | attachments " & (count of attachments of m)
			end repeat
			-- reply to the plain probe mail, without opening a window
			set hello to (every message of ib whose subject contains (P & " hello"))
			if (count of hello) > 0 then
				try
					set r to reply to (item 1 of hello) without opening window
					set content of r to "Reply from the probe on the Mac."
					send r
					set end of out to "reply = sent"
				on error e
					set end of out to "reply.error = " & e
				end try
			end if
			-- accept the probe meeting from its calendar event
			set n to 0
			repeat with c in calendars
				try
					if (account of c) is acct then
						set evs to (every calendar event of c whose subject contains (P & " meeting with room"))
						repeat with ev in evs
							set n to n + 1
							try
								accept meeting ev comment "Accepted by the probe" with sending response
								set end of out to "accept = sent (" & (start time of ev as text) & ")"
							on error e
								set end of out to "accept.error = " & e
							end try
						end repeat
					end if
				end try
			end repeat
			set end of out to "probe meetings found = " & n
			-- a draft in this account, then removed
			try
				set d to make new outgoing message with properties {subject:P & " mac draft", content:"draft", account:acct}
				set end of out to "draft = made in " & (name of folder of d)
				delete d
				set end of out to "draft = deleted"
			on error e
				set end of out to "draft.error = " & e
			end try
		end timeout
	end tell
	set AppleScript's text item delimiters to linefeed
	return out as text
end run
