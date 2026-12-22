<#
icloud_promo_move.ps1
Modes: DryRun (default, read-only), Move, Verify.
Attaches to running classic Outlook (never starts it). iCloud store only, iCloud Inbox only.
Moves promo mail from 6 approved sender groups to the iCloud "Deleted Messages" folder via item.Move
(never permanent delete). Skips subjects that look transactional. Prints subjects for review
(these senders are marketing lists; no bodies). Never touches Junk or other stores.
#>
[CmdletBinding()]
param([ValidateSet('DryRun','Move','Verify')][string]$Mode = 'DryRun')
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
$inbox = $store.GetDefaultFolder(6)
if ([string]$inbox.StoreID -ne $storeId) { Fail 'Inbox not in iCloud store' }
$deleted = $null
foreach ($f in $store.GetRootFolder().Folders) { if ([string]$f.Name -eq 'Deleted Messages') { $deleted = $f } }
if (-not $deleted -or [string]$deleted.StoreID -ne $storeId) { Fail 'Deleted Messages not found in iCloud store' }

# Sender groups live in senders.json (not saved in the repo). Look next to this script, then in the folder above.
$sendersFile = $null
foreach ($c in @((Join-Path $PSScriptRoot 'senders.json'), (Join-Path (Split-Path -Parent $PSScriptRoot) 'senders.json'))) { if (-not $sendersFile -and (Test-Path -LiteralPath $c)) { $sendersFile = $c } }
if (-not $sendersFile) { Fail 'senders.json missing (copy senders.example.json to senders.json and fill in your sender groups)' }
try { $sendersCfg = Get-Content -LiteralPath $sendersFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { Fail ('senders.json unreadable: ' + $_.Exception.Message) }
$batchCfg = $sendersCfg.batch1
if (-not $batchCfg) { Fail 'senders.json has no batch1 section' }
$groups = [ordered]@{}
foreach ($g in @($batchCfg.groups)) { $groups[[string]$g.name] = $g }

$trx = '(?i)\b(order|orders|ordered|receipt|receipts|invoice|shipped|shipping|shipment|tracking|delivered|delivery|confirm|confirmation|confirmed|password|security|sign[- ]?in|log[- ]?in|verify|verification|account|purchase|payment|refund|return|your filing|e-?file|accepted|subscription renew|renewal|billing|statement|2fa|code)\b'

function GroupOf([string]$addr, [string]$name) {
  $a = $addr.ToLower()
  foreach ($g in $groups.Keys) { foreach ($rule in @($groups[$g].rules)) {
    if ($a.Contains(([string]$rule.addressContains).ToLower())) {
      if ($rule.nameMatchesUnless -and $name -notmatch [string]$rule.nameMatchesUnless) { continue }
      return $g } } }
  return $null
}

$res = [ordered]@{}
foreach ($g in $groups.Keys) { $res[$g] = [ordered]@{ matched = 0; promo = 0; skippedTransactional = 0; moved = 0; moveErrors = 0; addresses = @{}; promoSubjects = @(); skippedSubjects = @() } }
$toMove = @()
$items = $inbox.Items
$n = $items.Count
for ($i = 1; $i -le $n; $i++) {
  $m = $null; try { $m = $items.Item($i) } catch { continue }
  try { if ($m.Class -ne 43) { continue } } catch { continue }
  $addr = ''; try { $addr = [string]$m.SenderEmailAddress } catch {}
  $name = ''; try { $name = [string]$m.SenderName } catch {}
  $g = GroupOf $addr $name
  if (-not $g) { continue }
  $subj = ''; try { $subj = [string]$m.Subject } catch {}
  $r = $res[$g]
  $r.matched++
  $ak = $addr.ToLower(); if (-not $r.addresses.ContainsKey($ak)) { $r.addresses[$ak] = 0 }; $r.addresses[$ak]++
  $s = ($subj -replace '\s+', ' ').Trim(); if ($s.Length -gt 110) { $s = $s.Substring(0,110) + '...' }
  $gd = $groups[$g]
  $corr = ($gd.skipIfSubjectMatches -and $subj -match [string]$gd.skipIfSubjectMatches) -or ($gd.skipUnlessSubjectMatches -and $subj -notmatch [string]$gd.skipUnlessSubjectMatches)
  if ($corr -or $subj -match $trx) { $r.skippedTransactional++; $r.skippedSubjects += $s; continue }
  $r.promo++
  $r.promoSubjects += $s
  if ($Mode -eq 'Move') { $toMove += [pscustomobject]@{ item = $m; group = $g } }
}
if ($Mode -eq 'Move') {
  foreach ($t in $toMove) {
    try {
      $mv = $t.item.Move($deleted)
      if ($mv -and [string]$mv.Parent.StoreID -eq $storeId -and [string]$mv.Parent.Name -eq 'Deleted Messages') { $res[$t.group].moved++ } else { $res[$t.group].moveErrors++ }
    } catch { $res[$t.group].moveErrors++ }
  }
}
Out-Json ([ordered]@{ ok = $true; mode = $Mode; inbox = [string]$inbox.FolderPath; inboxItems = [int]$inbox.Items.Count; deletedFolder = [string]$deleted.FolderPath; deletedItems = [int]$deleted.Items.Count; groups = $res })
