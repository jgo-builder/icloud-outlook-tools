<#
icloud_sender_stats2.ps1 (, READ-ONLY) - second pass.
Checks whether internet headers (List-Unsubscribe) are available at all, and aggregates
per-sender counts for the iCloud "Deleted Messages" folder (last 12 months) as a signal of
what the mailbox owner deletes. iCloud store only. No bodies, no subjects. Never modifies anything.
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
$since = (Get-Date).AddMonths(-$Months)

# header availability probe on Inbox (table) and on up to 5 items via PropertyAccessor (lengths/booleans only)
$inbox = $store.GetDefaultFolder(6)
if ([string]$inbox.StoreID -ne $storeId) { Fail 'Inbox not in iCloud store' }
$probe = [ordered]@{ tableRows = 0; tableNonEmpty = 0; tableWithLU = 0; paChecked = 0; paNonEmpty = 0; paWithLU = 0; paErrors = 0 }
$t = $inbox.GetTable()
try { [void]$t.Columns.Add($HDR) } catch {}
while (-not $t.EndOfTable) {
  $r = $t.GetNextRow(); $probe.tableRows++
  try { $h = [string]$r.Item($HDR); if ($h) { $probe.tableNonEmpty++; if ($h -match '(?im)^List-Unsubscribe:') { $probe.tableWithLU++ } } } catch {}
}
$n = 0
foreach ($m in $inbox.Items) {
  if ($n -ge 5) { break }
  try { if ($m.Class -ne 43) { continue } } catch { continue }
  $n++; $probe.paChecked++
  try { $h = [string]$m.PropertyAccessor.GetProperty($HDR); if ($h) { $probe.paNonEmpty++; if ($h -match '(?im)^List-Unsubscribe:') { $probe.paWithLU++ } } } catch { $probe.paErrors++ }
}

function Scan($folder) {
  $stats = @{}
  $t = $folder.GetTable()
  foreach ($c in @('SenderName','SenderEmailAddress','UnRead','ReceivedTime')) { try { [void]$t.Columns.Add($c) } catch {} }
  try { [void]$t.Columns.Add($HDR) } catch {}
  $total = 0; $inWindow = 0; $unread = 0; $oldest = $null
  while (-not $t.EndOfTable) {
    $r = $t.GetNextRow(); $total++
    try { $d = [datetime]$r.Item('ReceivedTime') } catch { $d = $null }
    if ($d -and (-not $oldest -or $d -lt $oldest)) { $oldest = $d }
    if ($d -and $d -lt $since) { continue }
    $inWindow++
    $addr = ''; try { $addr = ([string]$r.Item('SenderEmailAddress')).Trim().ToLower() } catch {}
    $name = ''; try { $name = [string]$r.Item('SenderName') } catch {}
    if (-not $addr) { $addr = '(unknown) ' + $name }
    $u = $false; try { $u = [bool]$r.Item('UnRead') } catch {}
    if ($u) { $unread++ }
    $lu = $false; try { $h = [string]$r.Item($HDR); if ($h -and $h -match '(?im)^List-Unsubscribe:') { $lu = $true } } catch {}
    if (-not $stats.ContainsKey($addr)) { $stats[$addr] = [ordered]@{ addr = $addr; name = $name; count = 0; unread = 0; last = $null; unsub = 0 } }
    $s = $stats[$addr]; $s.count++; if ($u) { $s.unread++ }; if ($lu) { $s.unsub++ }
    if ($name -and -not $s.name) { $s.name = $name }
    if ($d -and (-not $s.last -or $d -gt $s.last)) { $s.last = $d }
  }
  $rows = @($stats.Values | ForEach-Object { [ordered]@{ addr = $_.addr; name = $_.name; count = $_.count; unread = $_.unread; last = $(if ($_.last) { $_.last.ToString('yyyy-MM-dd') } else { '' }); unsub = $_.unsub } } | Sort-Object { -$_.count })
  return [ordered]@{ folderItems = $total; inWindow = $inWindow; unreadInWindow = $unread; oldest = $(if ($oldest) { $oldest.ToString('yyyy-MM-dd') } else { '' }); senders = $rows }
}
$del = $null
foreach ($f in $store.GetRootFolder().Folders) { if ([string]$f.Name -eq 'Deleted Messages') { $del = $f } }
$dres = $null
if ($del -and [string]$del.StoreID -eq $storeId) { $dres = Scan $del }
Out-Json ([ordered]@{ ok = $true; headerProbe = $probe; deletedFolder = $(if ($del) { [string]$del.FolderPath } else { '(none)' }); deleted = $dres })
