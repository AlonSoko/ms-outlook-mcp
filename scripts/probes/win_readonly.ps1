# Phase 0, Windows: read-only probe of classic Outlook through COM.
# Attaches to the Outlook the user has open (never starts or quits it) and
# writes one line per finding. Nothing is created, changed or sent.
param([string]$Out = "$env:TEMP\win_readonly.txt", [string]$Peer = "")
$ErrorActionPreference = "Stop"
$lines = New-Object System.Collections.Generic.List[string]
function Note($k, $v) { $lines.Add("$k = $v") }
function Try-Note($k, [scriptblock]$b) {
  $t = [Diagnostics.Stopwatch]::StartNew()
  try { $r = & $b; Note $k ("{0}  [{1} ms]" -f $r, $t.ElapsedMilliseconds) }
  catch { Note $k ("ERROR {0} (0x{1:X8})  [{2} ms]" -f $_.Exception.Message.Trim(), $_.Exception.HResult, $t.ElapsedMilliseconds) }
}

try { $o = [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application") }
catch { "Outlook is not running: open it first." | Out-File $Out; exit 1 }
$ns = $o.Session
Note "outlook.version" $o.Version
Note "exchange.server_version" $ns.ExchangeMailboxServerVersion
Note "exchange.connection_mode" $ns.ExchangeConnectionMode   # 700 = cached, 800 = online
Note "profile" $ns.CurrentProfileName

foreach ($a in $ns.Accounts) {
  Note "account" ("{0} | type {1} | smtp {2}" -f $a.DisplayName, $a.AccountType, $a.SmtpAddress)
}
foreach ($s in $ns.Stores) {
  Note "store" ("{0} | exchange type {1} | cached {2} | pst/ost {3} | instant search {4}" -f `
    $s.DisplayName, $s.ExchangeStoreType, $s.IsCachedExchange, [bool]$s.FilePath, $s.IsInstantSearchEnabled)
}

# Every folder in every store, with its default item type and count.
function Walk($f, $depth) {
  Note ("folder" + "  " * $depth) ("{0} | items {1} | type {2} | unread {3}" -f $f.FolderPath, $f.Items.Count, $f.DefaultItemType, $f.UnReadItemCount)
  foreach ($c in $f.Folders) { Walk $c ($depth + 1) }
}
foreach ($s in $ns.Stores) {
  $t = [Diagnostics.Stopwatch]::StartNew()
  try { Walk $s.GetRootFolder() 0 } catch { Note "folder.error" ("{0}: {1}" -f $s.DisplayName, $_.Exception.Message) }
  Note "folders.walk_ms" ("{0}: {1}" -f $s.DisplayName, $t.ElapsedMilliseconds)
}

# Default folders (olFolder enum values).
$defaults = @{ Inbox=6; Sent=5; Drafts=16; Outbox=4; Deleted=3; Junk=23; Calendar=9; Contacts=10; Tasks=13; Notes=12; Journal=11; ToDo=28; Conflicts=19; SyncIssues=20 }
foreach ($name in $defaults.Keys | Sort-Object) {
  $id = $defaults[$name]
  Try-Note "default.$name" { $f = $ns.GetDefaultFolder($id); "{0} ({1} items)" -f $f.FolderPath, $f.Items.Count }
}

# Fast reading: GetTable on the inbox, the shape the server will use.
Try-Note "table.inbox" {
  $tb = $ns.GetDefaultFolder(6).GetTable()
  $null = $tb.Columns.Add("SenderName"); $null = $tb.Columns.Add("ReceivedTime")
  $n = 0; while (-not $tb.EndOfTable) { $null = $tb.GetNextRow(); $n++ }; "$n rows"
}

Try-Note "categories" { ($ns.Categories | ForEach-Object { $_.Name }) -join ", " }
Try-Note "rules" { $r = $ns.DefaultStore.GetRules(); "{0} rules: {1}" -f $r.Count, (($r | ForEach-Object { $_.Name }) -join ", ") }
Try-Note "address_lists" { ($ns.AddressLists | ForEach-Object { "{0} ({1})" -f $_.Name, $_.AddressEntries.Count }) -join "; " }
Try-Note "current_user.smtp" { $ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress }

# Out-of-office state from the store (PR_OOF_STATE); the object model has no OOF API.
Try-Note "oof.state" { $ns.DefaultStore.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x661D000B") }

# Signatures are files, not objects.
Try-Note "signatures" { (Get-ChildItem "$env:APPDATA\Microsoft\Signatures" -Filter *.htm -ErrorAction SilentlyContinue | ForEach-Object BaseName) -join ", " }

# Resolving people, rooms, groups; free/busy; another person's calendar.
if ($Peer) {
  foreach ($who in $Peer.Split(",")) {
    Try-Note "resolve.$who" {
      $r = $ns.CreateRecipient($who); $ok = $r.Resolve()
      $ae = $r.AddressEntry
      "{0} | {1} | type {2}" -f $ok, $r.Name, $ae.AddressEntryUserType
    }
  }
  $first = $Peer.Split(",")[0]
  Try-Note "freebusy.$first" { $r = $ns.CreateRecipient($first); $null = $r.Resolve(); $fb = $r.FreeBusy((Get-Date).Date, 60, $true); "{0} slots, first day {1}" -f $fb.Length, $fb.Substring(0, 24) }
  Try-Note "shared_calendar.$first" { $r = $ns.CreateRecipient($first); $null = $r.Resolve(); $f = $ns.GetSharedDefaultFolder($r, 9); if ($null -eq $f) { "null folder" } else { "{0} | {1} items" -f $f.FolderPath, $f.Items.Count } }
}

Try-Note "explorer" { $e = $o.ActiveExplorer(); if ($e) { "{0} | selection {1}" -f $e.CurrentFolder.FolderPath, $e.Selection.Count } else { "none" } }
Try-Note "inspector" { $i = $o.ActiveInspector(); if ($i) { $i.Caption } else { "none" } }

$lines | Out-File -Encoding utf8 $Out
