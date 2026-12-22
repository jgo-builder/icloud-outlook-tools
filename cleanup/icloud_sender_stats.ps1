<#
icloud_sender_stats.ps1  (, READ-ONLY sender audit)
Attaches to running classic Outlook (never starts it). Reads ONLY the iCloud store.
Aggregates per sender in the iCloud Inbox (last 12 months) and Junk folder.
Uses Tables with only header columns (no bodies, no subjects). Never modifies anything.
#>
[CmdletBinding()]
param([int]$Months = 12)
$ErrorActionPreference = 'Stop'
$ICloudPattern = '@(icloud|me|mac)\.com$'
function Out-Json($o) { $j = $o | ConvertTo-Json -Depth 6 -Compress; [Console]::OutputEncoding = [System.Text.Encoding]::UTF8; Write-Output $j }
function Fail([string]$m) { Out-Json ([ordered]@{ ok = $false; error = $m }); exit 1 }

if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { Fail 'OUTLOOK_NOT_RUNNING' }
try { $ol = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { Fail ('ATTACH_FAILED: ' + $_.Exception.Message) }
$ns = $ol.GetNamespace('MAPI')
$ic = @($ns.Accounts | Where-Object { ([string]$_.SmtpAddress) -match $ICloudPattern })
if ($ic.Count -ne 1) { Fail ('iCloud accounts found: ' + $ic.Count) }
$store = $ic[0].DeliveryStore
$storeId = [string]$store.StoreID
$HDR = 'http://schemas.microsoft.com/mapi/proptag/0x007D001F'
$now = Get-Date
$since = $now.AddMonths(-$Months)

function SenderAddr($row) {
  $a = ''
  try { $a = [string]$row.Item('SenderEmailAddress') } catch {}
  return $a
}

function Scan($folder, [bool]$limitDate) {
  $stats = @{}
  $t = $folder.GetTable()
  $cols = $t.Columns
  foreach ($c in @('SenderName','SenderEmailAddress','UnRead','ReceivedTime')) { try { [void]$cols.Add($c) } catch {} }
  try { [void]$cols.Add($HDR) } catch {}
  $total = 0; $unread = 0; $inWindow = 0; $oldest = $null; $hdrErrors = 0
  while (-not $t.EndOfTable) {
    $r = $t.GetNextRow()
    $total++
    try { $d = [datetime]$r.Item('ReceivedTime') } catch { $d = $null }
    if ($d -and (-not $oldest -or $d -lt $oldest)) { $oldest = $d }
    if ($limitDate -and $d -and $d -lt $since) { continue }
    $inWindow++
    $addr = (SenderAddr $r).Trim().ToLower()
    $name = ''; try { $name = [string]$r.Item('SenderName') } catch {}
    if (-not $addr) { $addr = '(unknown) ' + $name }
    $u = $false; try { $u = [bool]$r.Item('UnRead') } catch {}
    if ($u) { $unread++ }
    $lu = $false; $bulk = $false
    try {
      $h = [string]$r.Item($HDR)
      if ($h) {
        $lu = [bool]($h -match '(?im)^List-Unsubscribe:')
        $bulk = [bool]($h -match '(?im)^(Precedence:\s*(bulk|list|junk)|List-Id:|X-Mailer:.*(mailchimp|sendgrid))')
      }
    } catch { $hdrErrors++ }
    if (-not $stats.ContainsKey($addr)) { $stats[$addr] = [ordered]@{ addr = $addr; name = $name; count = 0; unread = 0; last = $null; unsub = 0; bulk = 0 } }
    $s = $stats[$addr]
    $s.count++
    if ($u) { $s.unread++ }
    if ($lu) { $s.unsub++ }
    if ($bulk) { $s.bulk++ }
    if ($name -and -not $s.name) { $s.name = $name }
    if ($d -and (-not $s.last -or $d -gt $s.last)) { $s.last = $d }
  }
  $rows = @($stats.Values | ForEach-Object {
    [ordered]@{ addr = $_.addr; name = $_.name; count = $_.count; unread = $_.unread
      pctUnread = [math]::Round(100.0 * $_.unread / [math]::Max(1,$_.count), 1)
      last = $(if ($_.last) { $_.last.ToString('yyyy-MM-dd') } else { '' })
      unsub = $_.unsub; bulk = $_.bulk }
  } | Sort-Object { -$_.count })
  return [ordered]@{ folderItems = $total; inWindow = $inWindow; unreadInWindow = $unread
    oldest = $(if ($oldest) { $oldest.ToString('yyyy-MM-dd') } else { '' }); headerErrors = $hdrErrors; senders = $rows }
}

$inbox = $store.GetDefaultFolder(6)
if ([string]$inbox.StoreID -ne $storeId) { Fail 'Inbox not in iCloud store' }

# folder tree (names + counts only), within iCloud store
$folders = @()
function Walk($f, [int]$depth) {
  if ([string]$f.StoreID -ne $storeId) { return }
  $script:folders += [ordered]@{ path = [string]$f.FolderPath; items = [int]$f.Items.Count; unread = [int]$f.UnReadItemCount }
  if ($depth -lt 3) { foreach ($c in $f.Folders) { Walk $c ($depth + 1) } }
}
foreach ($f in $store.GetRootFolder().Folders) { Walk $f 1 }

$junk = $null
try { $junk = $store.GetDefaultFolder(23) } catch {}
if (-not $junk -or [string]$junk.StoreID -ne $storeId) {
  $junk = $null
  foreach ($f in $store.GetRootFolder().Folders) { if ([string]$f.Name -match '^(Junk|Junk E-?mail|Spam)$') { $junk = $f } }
}

$inb = Scan $inbox $true
$jk = $null
if ($junk) { $jk = Scan $junk $false }

Out-Json ([ordered]@{ ok = $true; now = $now.ToString('yyyy-MM-ddTHH:mm:sszzz'); since = $since.ToString('yyyy-MM-dd')
  icloudStore = [string]$store.DisplayName; folders = $folders
  inbox = $inb; junkFolder = $(if ($junk) { [string]$junk.FolderPath } else { '(none)' }); junk = $jk })
