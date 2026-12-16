# Phase 0, Windows: probes that change data, in classic Outlook through COM.
# Attaches to the running Outlook. Every item it makes has the subject prefix
# "[omcp-probe]" so it can be found and removed.
# -Peers: test addresses to send to (comma separated: person, person, room, group).
# Mail and invites go ONLY to these addresses.
param([string]$Out = "$env:TEMP\win_write.txt", [string]$Pst = "Outlook MCP Test (PST)",
      [string]$Peers = "", [int]$Seed = 300, [switch]$Send)
$ErrorActionPreference = "Stop"
$P = "[omcp-probe]"
$lines = New-Object System.Collections.Generic.List[string]
function Note($k, $v) { $lines.Add("$k = $v"); "$k = $v" }
function Step($k, [scriptblock]$b) {
  $t = [Diagnostics.Stopwatch]::StartNew()
  try { $r = & $b; Note $k ("{0}  [{1} ms]" -f $r, $t.ElapsedMilliseconds) | Out-Null }
  catch { Note $k ("ERROR {0} (0x{1:X8})  [{2} ms]" -f $_.Exception.Message.Trim(), $_.Exception.HResult, $t.ElapsedMilliseconds) | Out-Null }
}
$o = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
$ns = $o.Session
$store = $ns.Stores | Where-Object { $_.GetRootFolder().Name -eq $Pst }
if (-not $store) { "PST '$Pst' not in the profile" | Out-File $Out; exit 1 }
$root = $store.GetRootFolder()

# --- PST: folders and every item type --------------------------------------
$pf = $null
Step "pst.folder.create" { $script:pf = $root.Folders | Where-Object Name -eq "Probe"; if (-not $script:pf) { $script:pf = $root.Folders.Add("Probe") }; $script:pf.FolderPath }
Step "pst.seed.mail" {
  # Mail items saved in a PST stay unsent drafts: good enough to measure reading.
  for ($i = 1; $i -le $Seed; $i++) {
    $m = $pf.Items.Add(0)
    $m.Subject = "$P seed $i"; $m.Body = "Body of seed message $i. " * 20
    if ($i % 3 -eq 0) { $m.Categories = "Blue Category" }
    if ($i % 5 -eq 0) { $m.FlagRequest = "Follow up" }
    $m.Save()
  }
  "$Seed saved"
}
Step "pst.read.items_loop" { $n = 0; foreach ($it in $pf.Items) { $null = $it.Subject; $null = $it.Categories; $n++ }; "$n items" }
Step "pst.read.gettable" {
  $tb = $pf.GetTable(); $null = $tb.Columns.Add("Categories")
  $n = 0; while (-not $tb.EndOfTable) { $null = $tb.GetNextRow(); $n++ }; "$n rows"
}
Step "pst.restrict.category" { $r = $pf.Items.Restrict("[Categories] = 'Blue Category'"); "{0} match" -f $r.Count }
Step "pst.find.dasl_subject" { $r = $pf.Items.Restrict("@SQL=""urn:schemas:httpmail:subject"" LIKE '%seed 42%'"); "{0} match" -f $r.Count }
Step "pst.move" { $sub = $pf.Folders | Where-Object Name -eq "Moved"; if (-not $sub) { $sub = $pf.Folders.Add("Moved") }; $it = $pf.Items.Find("[Subject] = '$P seed 1'"); $m = $it.Move($sub); $m.Parent.Name }
Step "pst.contact" { $c = $pf.Items.Add(2); $c.FullName = "$P Probe Contact"; $c.Email1Address = "probe@example.invalid"; $c.Save(); $c.MessageClass }
Step "pst.task" { $t = $pf.Items.Add(3); $t.Subject = "$P task"; $t.DueDate = (Get-Date).AddDays(2); $t.Save(); $t.MessageClass }
Step "pst.note" { $n = $pf.Items.Add(5); $n.Body = "$P note"; $n.Save(); $n.MessageClass }
Step "pst.appointment" { $a = $pf.Items.Add(1); $a.Subject = "$P appt"; $a.Start = (Get-Date).Date.AddDays(1).AddHours(9); $a.Duration = 30; $a.Save(); $a.MessageClass }
Step "pst.delete_soft" { $it = $pf.Items.Find("[Subject] = '$P seed 2'"); $it.Delete(); "deleted (to the PST's Deleted Items)" }

# --- Mailbox: drafts --------------------------------------------------------
Step "draft.create" {
  $d = $o.CreateItem(0); $d.Subject = "$P draft"; $d.HTMLBody = "<p>Draft <b>body</b></p>"; $d.To = "nobody@example.invalid"; $d.Save()
  "{0} in {1}" -f $d.EntryID.Substring(0, 12), $d.Parent.FolderPath
}
Step "draft.delete" { $f = $ns.GetDefaultFolder(16); $d = $f.Items.Find("[Subject] = '$P draft'"); $d.Delete(); "deleted" }

if ($Send -and $Peers) {
  $to = $Peers.Split(",")
  # --- Mail between the test users ------------------------------------------
  Step "send.mail" {
    $m = $o.CreateItem(0); $m.Subject = "$P hello from the probe"; $m.Body = "Please reply to this probe message."
    $null = $m.Recipients.Add($to[0]); $null = $m.Recipients.Add($to[1])
    $f = "$env:TEMP\omcp-probe.txt"; "probe attachment" | Out-File $f; $null = $m.Attachments.Add($f)
    $ok = $m.Recipients.ResolveAll(); $m.Send(); "sent, resolved $ok"
  }
  Step "send.group" { $m = $o.CreateItem(0); $m.Subject = "$P to the group"; $m.Body = "Group probe."; $null = $m.Recipients.Add($to[3]); $null = $m.Recipients.ResolveAll(); $m.Send(); "sent" }
  # --- Meetings ---------------------------------------------------------------
  Step "meeting.room" {
    $a = $o.CreateItem(1); $a.MeetingStatus = 1; $a.Subject = "$P meeting with room"
    $a.Start = (Get-Date).Date.AddDays(1).AddHours(10); $a.Duration = 30; $a.Location = "Room Aurora"
    $null = $a.Recipients.Add($to[0])
    $r = $a.Recipients.Add($to[2]); $r.Type = 3   # olResource
    $null = $a.Recipients.ResolveAll(); $a.Send(); "sent"
  }
  Step "meeting.recurring" {
    $a = $o.CreateItem(1); $a.MeetingStatus = 1; $a.Subject = "$P weekly"
    $a.Start = (Get-Date).Date.AddDays(2).AddHours(14); $a.Duration = 45
    $null = $a.Recipients.Add($to[1])
    $rp = $a.GetRecurrencePattern(); $rp.RecurrenceType = 1; $rp.Occurrences = 3
    $null = $a.Recipients.ResolveAll(); $a.Send(); "sent, 3 weekly"
  }
  Step "sent.count" { Start-Sleep 5; $f = $ns.GetDefaultFolder(5); ($f.Items.Restrict("@SQL=""urn:schemas:httpmail:subject"" LIKE '[omcp-probe]%'")).Count }
}

# --- Calendar reading, the way the server will ------------------------------
Step "calendar.range" {
  $items = $ns.GetDefaultFolder(9).Items; $items.IncludeRecurrences = $true; $items.Sort("[Start]")
  $from = (Get-Date).Date.ToString("g"); $until = (Get-Date).Date.AddDays(30).ToString("g")
  $r = $items.Restrict("[Start] >= '$from' AND [Start] < '$until'")
  $n = 0; foreach ($i in $r) { $n++; if ($n -gt 100) { break } }; "$n in 30 days"
}
$lines | Out-File -Encoding utf8 $Out
