<#
icloud_outlook_detail.ps1 read-only longer previews for a few iCloud messages since a time.
Attaches to running Outlook only. Reads only the iCloud store.
#>
[CmdletBinding()]
param([string]$Since = '', [int]$GistChars = 1100, [string]$Match = '')
$ErrorActionPreference = 'Stop'
function Out-Json($o) { $j = $o | ConvertTo-Json -Depth 6; [Console]::OutputEncoding = [System.Text.Encoding]::UTF8; Write-Output $j }
if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { Out-Json @{ ok = $false; error = 'OUTLOOK_NOT_RUNNING' }; exit 3 }
try { $ol = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { Out-Json @{ ok = $false; error = 'ATTACH_FAILED' }; exit 1 }
$ns = $ol.GetNamespace('MAPI')
$ic = @($ns.Accounts | Where-Object { ([string]$_.SmtpAddress) -match '@(icloud|me|mac)\.com$' })
if ($ic.Count -ne 1) { Out-Json @{ ok = $false; error = 'icloud account count' }; exit 1 }
$store = $ic[0].DeliveryStore
$storeId = [string]$store.StoreID
if (-not $Since) { $Since = (Get-Date).AddDays(-7).ToString('yyyy-MM-ddTHH:mm:ss') }
$sinceDt = [datetime]::Parse($Since)
function Clean([string]$s, [int]$n) {
  if (-not $s) { return '' }
  $t = ($s -replace '<https?://[^>]*>', '' -replace 'https?://\S+', '' -replace '[\u034F\u200C\u00A0]', ' ' -replace '\s+', ' ').Trim()
  if ($t.Length -gt $n) { $t = $t.Substring(0, $n) + '...' }
  return $t
}
# -Match is an optional regex on subject + sender/recipient; empty means every message.
$want = if ($Match) { $Match } else { '.' }
function Grab($folder, [string]$prop, [bool]$isSent) {
  if ([string]$folder.StoreID -ne $storeId) { throw 'not icloud' }
  $items = $folder.Items
  $items.Sort('[' + $prop + ']', $true)
  $list = @()
  foreach ($m in $items) {
    try {
      if ($m.Class -ne 43) { continue }
      $d = $m.$prop
      if ($d -lt $sinceDt) { break }
      $subj = [string]$m.Subject
      $who = if ($isSent) { [string]$m.To } else { [string]$m.SenderName }
      if (($subj + ' ' + $who) -notmatch $want) { continue }
      $b = [string]$m.Body
      $cut = [regex]::Match($b, '(?im)^\s*(On .{5,120} wrote:|-{2,}\s*Original Message|From:\s.+\r?\nSent:)')
      if ($cut.Success -and $cut.Index -gt 40) { $b = $b.Substring(0, $cut.Index) }
      $list += [pscustomobject][ordered]@{ folder = [string]$folder.Name; date = $d.ToString('yyyy-MM-ddTHH:mm:ss'); who = $who; subject = $subj; gist = (Clean $b $GistChars) }
    } catch {}
  }
  return ,$list
}
$inbox = $store.GetDefaultFolder(6)
$sent = $store.GetDefaultFolder(5)
$a = Grab $inbox 'ReceivedTime' $false
$b = Grab $sent 'SentOn' $true
Out-Json ([ordered]@{ ok = $true; inbox = $a; sent = $b })
