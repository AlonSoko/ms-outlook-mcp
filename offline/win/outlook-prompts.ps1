<#
Stops the security prompts classic Outlook (2016 or later, and Microsoft 365)
shows when a program reads mail or addresses: "A program is trying to access
e-mail address information stored in Outlook".

  outlook-prompts.cmd            say what will be set, ask, and set it
  outlook-prompts.cmd -Send      also approve sending mail and answering
                                 meetings without a prompt
  outlook-prompts.cmd -Status    show what is set now; changes nothing
  outlook-prompts.cmd -Undo      remove what this script set
  -Yes                           do not ask (Windows still asks for an
                                 administrator)

It sets user policies, the ones Group Policy has under User Configuration >
Administrative Templates > Microsoft Outlook 2016 > Security > Security Form
Settings, for the user who runs it. They apply to every program that user
runs, not only to this server. Without "Outlook Security Mode" Outlook ignores
the others. A policy that is already set to something else is left alone.
#>
param(
    [switch]$Send, [switch]$Status, [switch]$Undo, [switch]$Yes,
    [string]$Sid, [switch]$Again  # used when it starts itself again as administrator
)
$ErrorActionPreference = 'Stop'
$refused = $false
function Stop-Here($code) {
    # The administrator's window closes when the script ends, and what it says with it.
    if ($Again -and $code) { Read-Host 'Press Enter to close this window' | Out-Null }
    exit $code
}

$me = [Security.Principal.WindowsIdentity]::GetCurrent()
$admin = ([Security.Principal.WindowsPrincipal]$me).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
# The administrator who answers the UAC prompt can be another account, so the
# user is named by SID and their part of the registry is used, not HKCU.
if (-not $Sid) { $Sid = $me.User.Value }
if ($Sid -notmatch '\AS-1-5-21(-\d+){4}\z' -and $Sid -notmatch '\AS-1-12-1(-\d+){4}\z') {
    Write-Host "Not a user's SID: $Sid"  # local and domain users, then Microsoft Entra ones
    Stop-Here 2
}
$user = "Registry::HKEY_USERS\$Sid"
if (-not (Test-Path $user)) { Write-Host "No signed-in user has the SID $Sid"; Stop-Here 2 }
$key = "$user\Software\Policies\Microsoft\Office\16.0\Outlook\Security"
$ours = "$user\Software\ms-outlook-mcp\OutlookPrompts"  # the values this script added

$wanted = [ordered]@{
    AdminSecurityMode                 = 3  # Outlook Security Mode: Use Outlook Security Group Policy
    PromptOOMAddressInformationAccess = 2  # reading address information: Automatically Approve
    PromptOOMAddressBookAccess        = 2  # accessing an address book: Automatically Approve
    PromptOOMSaveAs                   = 2  # executing Save As: Automatically Approve
}
$sending = [ordered]@{
    PromptOOMSend                       = 2  # sending mail: Automatically Approve
    PromptOOMMeetingTaskRequestResponse = 2  # responding to meeting and task requests: Automatically Approve
}
$all = @($wanted.Keys) + @($sending.Keys)
if ($Send) { foreach ($n in $sending.Keys) { $wanted[$n] = $sending[$n] } }

function Get-Value($path, $name) {
    if (Test-Path $path) { (Get-Item $path).GetValue($name, $null) }
}
function Test-Applied {
    foreach ($n in $wanted.Keys) { if ((Get-Value $key $n) -ne $wanted[$n]) { return $false } }
    $true
}
function Test-Undone {
    foreach ($n in $all) { if ($null -ne (Get-Value $ours $n)) { return $false } }
    $true
}
function Remove-IfEmpty($path) {
    if ((Test-Path $path) -and -not (Get-Item $path).Property -and -not (Get-ChildItem $path)) {
        Remove-Item $path -ErrorAction SilentlyContinue  # an empty key left behind does no harm
    }
}

if ($Status) {
    foreach ($n in $all) {
        $v = Get-Value $key $n
        $by = if ($null -ne (Get-Value $ours $n)) { '  (set by this script)' } else { '' }
        Write-Host ('{0,-36} {1}{2}' -f $n, $(if ($null -eq $v) { 'not set' } else { $v }), $by)
    }
    exit 0
}

if ($Undo) {
    if (Test-Undone) { Write-Host 'This script has set nothing here. Nothing was changed.'; exit 0 }
} else {
    $other = @($wanted.Keys | Where-Object { $v = Get-Value $key $_; $null -ne $v -and $v -ne $wanted[$_] })
    if ($other) {
        Write-Host 'A policy already sets these to something else, probably your organization''s:'
        foreach ($n in $other) { Write-Host "  $n = $(Get-Value $key $n)" }
        Write-Host 'Nothing was changed. Ask your IT department.'
        Stop-Here 2
    }
    if (Test-Applied) { Write-Host 'Already set. If Outlook still asks, exit Outlook and open it again.'; exit 0 }
}

if (-not $Yes) {
    if ($Undo) {
        Write-Host 'This removes the policies this script set. Outlook goes back to asking when it does not trust a program.'
    } else {
        Write-Host 'This stops Outlook''s security prompts for your Windows user:'
        Write-Host '  - ANY program you run can then read your mail, contacts and address book'
        Write-Host '    through Outlook, and save messages to files, without Outlook asking.'
        if ($Send) {
            Write-Host '  - ANY program you run can also SEND mail and answer meetings in your name'
            Write-Host '    without Outlook asking.'
        } else {
            Write-Host '  - Outlook still asks before a program sends mail or answers a meeting.'
        }
        Write-Host '  - Outlook takes its other security settings, such as which attachments it'
        Write-Host '    blocks, from policy too.'
        Write-Host 'On a work computer this is your IT department''s decision: ask them first.'
        Write-Host 'A working antivirus that Windows recognizes also stops the prompts, without this.'
    }
    if ((Read-Host 'Go on? (y/n)') -notmatch '^\s*(y|yes)\s*$') { Write-Host 'Nothing was changed.'; exit 1 }
}

if (-not $admin) {
    Write-Host 'Windows now asks for an administrator, since policies are protected.'
    $line = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Yes -Again -Sid $Sid"
    if ($Send) { $line += ' -Send' }
    if ($Undo) { $line += ' -Undo' }
    try {
        # Windows PowerShell by its full path: $PSHOME is another one in PowerShell 7.
        Start-Process "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Verb RunAs -Wait -ArgumentList $line
    } catch {
        Write-Host "Nothing was changed: $($_.Exception.Message)"
        exit 1
    }
} else {
    try {
        if ($Undo) {
            foreach ($n in $all) {
                $set = Get-Value $ours $n
                if ($null -eq $set) { continue }
                # Changed by someone else since: theirs now, so it stays.
                if ((Get-Value $key $n) -eq $set) { Remove-ItemProperty $key -Name $n }
                Remove-ItemProperty $ours -Name $n
            }
            Remove-IfEmpty $key
            Remove-IfEmpty $ours
            Remove-IfEmpty (Split-Path $ours)
        } else {
            foreach ($k in $key, $ours) { if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null } }
            foreach ($n in $wanted.Keys) {
                if ($null -ne (Get-Value $key $n)) { continue }  # already so, and not ours to undo
                New-ItemProperty $ours -Name $n -Value $wanted[$n] -PropertyType DWord -Force | Out-Null
                New-ItemProperty $key -Name $n -Value $wanted[$n] -PropertyType DWord -Force | Out-Null
            }
        }
    } catch {
        Write-Host "Windows refused: $($_.Exception.Message)"
        $refused = $true
    }
}

# Read back, also what the administrator's window did.
$done = if ($refused) { $false } elseif ($Undo) { Test-Undone } else { Test-Applied }
if (-not $done) {
    Write-Host 'It did not work: the settings are not as they should be. See -Status.'
    Stop-Here 1
}
Write-Host $(if ($Undo) { 'Removed.' } else { 'Done.' }) 'Exit Outlook and open it again for this to take effect.'
if (-not $Undo) { Write-Host 'To take it back: outlook-prompts.cmd -Undo' }
exit 0
