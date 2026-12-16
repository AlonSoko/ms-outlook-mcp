# Phase 0, Windows, part 2: meeting changes and settings writes.
# -Stage a: invite to decline, change one occurrence, cancel a meeting,
#           out-of-office, rules, categories, a shared mailbox's calendar.
# -Stage b: answer the invite from the Mac and read all responses.
# Only "[omcp-probe]" items, and mail only to -Peer (a test account).
param([string]$Out = "$env:TEMP\win_write2.txt", [string]$Stage = "a", [string]$Peer = "", [string]$Shared = "")
$ErrorActionPreference = "Stop"
$P = "[omcp-probe]"
$lines = New-Object System.Collections.Generic.List[string]
function Note($k, $v) { $lines.Add("$k = $v") }
function Step($k, [scriptblock]$b) {
  $t = [Diagnostics.Stopwatch]::StartNew()
  try { $r = & $b; Note $k ("{0}  [{1} ms]" -f ($r -join " "), $t.ElapsedMilliseconds) }
  catch { Note $k ("ERROR {0} (0x{1:X8})  [{2} ms]" -f $_.Exception.Message.Trim(), $_.Exception.HResult, $t.ElapsedMilliseconds) }
}
$o = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
$ns = $o.Session
$cal = $ns.GetDefaultFolder(9)
function Probe($subject) { foreach ($a in $cal.Items) { if ($a.Subject -eq "$P $subject") { return $a } } }

if ($Stage -eq "a") {
  Step "invite.to_decline" {
    $a = $o.CreateItem(1); $a.MeetingStatus = 1; $a.Subject = "$P decline me"
    $a.Start = (Get-Date).Date.AddDays(3).AddHours(11); $a.Duration = 30
    $null = $a.Recipients.Add($Peer); $null = $a.Recipients.ResolveAll(); $a.Send(); "sent"
  }
  Step "recurring.exception" {
    $a = Probe "weekly"; $rp = $a.GetRecurrencePattern()
    $second = $rp.PatternStartDate.AddDays(7).Add($a.Start.TimeOfDay)
    $occ = $rp.GetOccurrence($second); $occ.Start = $occ.Start.AddHours(1); $occ.Send()
    $a2 = Probe "weekly"; "exceptions now {0}" -f $a2.GetRecurrencePattern().Exceptions.Count
  }
  Step "meeting.cancel" { $a = Probe "meeting with room"; $a.MeetingStatus = 5; $a.Send(); $a.Delete(); "cancellation sent, organizer copy deleted" }
  # Out-of-office: the object model has no API; try the store property.
  $oof = "http://schemas.microsoft.com/mapi/proptag/0x661D000B"
  Step "oof.set_true" { $pa = $ns.DefaultStore.PropertyAccessor; $pa.SetProperty($oof, $true); "now " + $pa.GetProperty($oof) }
  Step "oof.set_false" { $pa = $ns.DefaultStore.PropertyAccessor; $pa.SetProperty($oof, $false); "now " + $pa.GetProperty($oof) }
  Step "rule.create" {
    $rules = $ns.DefaultStore.GetRules()
    $r = $rules.Create("$P rule", 0)
    $r.Conditions.Subject.Text = @("omcp-probe-never"); $r.Conditions.Subject.Enabled = $true
    $r.Actions.MarkAsTask.Enabled = $false
    $r.Actions.AssignToCategory.Categories = @("Blue Category"); $r.Actions.AssignToCategory.Enabled = $true
    $rules.Save($false); "saved, {0} rules" -f $ns.DefaultStore.GetRules().Count
  }
  Step "rule.delete" { $rules = $ns.DefaultStore.GetRules(); $rules.Remove("$P rule"); $rules.Save($false); "{0} rules" -f $ns.DefaultStore.GetRules().Count }
  Step "category.add" { $c = $ns.Categories.Add("$P category", 9); "{0} | color {1}" -f $c.Name, $c.Color }
  Step "category.remove" { $ns.Categories.Remove("$P category"); "{0} categories" -f $ns.Categories.Count }
  if ($Shared) {
    Step "shared.calendar_with_access" { $r = $ns.CreateRecipient($Shared); $null = $r.Resolve(); $f = $ns.GetSharedDefaultFolder($r, 9); "{0} | {1} items" -f $f.FolderPath, $f.Items.Count }
    Step "shared.inbox_with_access" { $r = $ns.CreateRecipient($Shared); $null = $r.Resolve(); $f = $ns.GetSharedDefaultFolder($r, 6); "{0} | {1} items" -f $f.FolderPath, $f.Items.Count }
    Step "shared.calendar_create" {
      $r = $ns.CreateRecipient($Shared); $null = $r.Resolve(); $f = $ns.GetSharedDefaultFolder($r, 9)
      $a = $f.Items.Add(1); $a.Subject = "$P shared appt"; $a.Start = (Get-Date).Date.AddDays(4).AddHours(9); $a.Duration = 15; $a.Save()
      "saved in " + $a.Parent.FolderPath
    }
  }
}

if ($Stage -eq "b") {
  $ns.SendAndReceive($false); Start-Sleep 15
  foreach ($i in $ns.GetDefaultFolder(6).Items) { if ($i.Subject -like "*omcp-probe*") { Note "inbox" ("{0} | {1} | from {2}" -f $i.MessageClass, $i.Subject, $i.SenderName) } }
  Step "respond.tentative" {
    $a = Probe "from Ben"; if (-not $a) { throw "no '$P from Ben' in the calendar" }
    $resp = $a.Respond(2, $true)   # olMeetingTentative, no UI
    $resp.Body = "Tentative from the probe"; $resp.Send(); "sent tentative"
  }
  foreach ($a in $cal.Items) { if ($a.Subject.StartsWith($P)) {
    Note "calendar" ("{0} | status {1} | recurring {2} | response {3}" -f $a.Subject, $a.MeetingStatus, $a.IsRecurring, $a.ResponseStatus)
    foreach ($r in $a.Recipients) { Note "  attendee" ("{0} | {1}" -f $r.Name, $r.MeetingResponseStatus) }
  } }
}
$lines | Out-File -Encoding utf8 $Out
