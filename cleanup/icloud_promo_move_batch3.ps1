<#
icloud_promo_move_batch3.ps1 - batch 3 sender groups (28 remaining audit promo groups).
Modes: DryRun (default, read-only; lists every Inbox match with date, sender, subject, and
whether the mailbox owner sent anything in the same conversation), Move (moves only items whose EntryID
is listed in -IdsFile, and only if they still match a batch 3 group), Verify (read-only recount).
Attaches to running classic Outlook (never starts it). iCloud store only. Never permanent delete.
Inbox only. Never touches Junk.
#>
[CmdletBinding()]
param([ValidateSet('DryRun','Move','Verify')][string]$Mode = 'DryRun', [string]$IdsFile = '')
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
if ([string]$store.DisplayName -notmatch '(?i)icloud') { Fail 'Store is not iCloud' }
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
$batchCfg = $sendersCfg.batch3
if (-not $batchCfg) { Fail 'senders.json has no batch3 section' }
$groups = [ordered]@{}
foreach ($g in @($batchCfg.groups)) { $groups[[string]$g.name] = $g }

function Test-Cond($c, [string]$a, [string]$n) {
  foreach ($p in @($c.addressContainsAll)) { if ($p -and -not $a.Contains(([string]$p).ToLower())) { return $false } }
  foreach ($p in @($c.nameContainsAll)) { if ($p -and -not $n.Contains(([string]$p).ToLower())) { return $false } }
  if ($c.nameMatches -and $n -notmatch [string]$c.nameMatches) { return $false }
  return $true
}
function GroupOf([string]$addr, [string]$name) {
  $a = $addr.ToLower(); $n = $name.ToLower()
  foreach ($r in @($batchCfg.rules)) {
    foreach ($c in @($r.anyOf)) { if (Test-Cond $c $a $n) { return [string]$r.group } }
  }
  return $null
}
function NormTopic([string]$t) { return (($t -replace '(?i)^\s*((re|fw|fwd|aw)\s*:\s*)+', '') -replace '\s+', ' ').Trim().ToLower() }

# Conversations the mailbox owner took part in: normalized topics of items in iCloud Sent Messages
$sentTopics = @{}
$sent = $null
foreach ($f in $store.GetRootFolder().Folders) { if ([string]$f.Name -eq 'Sent Messages') { $sent = $f } }
if ($sent -and [string]$sent.StoreID -eq $storeId) {
  $si = $sent.Items
  for ($k = 1; $k -le $si.Count; $k++) { try { $x = $si.Item($k); if ($x.Class -eq 43) { $sentTopics[(NormTopic ([string]$x.ConversationTopic))] = 1 } } catch {} }
}

$ids = @{}
if ($Mode -eq 'Move') {
  if (-not $IdsFile -or -not (Test-Path -LiteralPath $IdsFile)) { Fail 'IdsFile missing' }
  foreach ($l in (Get-Content -LiteralPath $IdsFile)) { $t = $l.Trim(); if ($t) { $ids[$t] = 0 } }
  if ($ids.Count -eq 0) { Fail 'IdsFile empty' }
}

$rows = @()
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
  $dt = ''; try { $dt = ([datetime]$m.ReceivedTime).ToString('yyyy-MM-dd HH:mm') } catch {}
  $ct = ''; try { $ct = [string]$m.ConversationTopic } catch {}
  $eid = ''; try { $eid = [string]$m.EntryID } catch {}
  $ownerReplied = $sentTopics.ContainsKey((NormTopic $ct))
  $isReply = ($subj -match '(?i)^\s*(re|fw|fwd)\s*:')
  $rows += [pscustomobject]@{ group = $g; date = $dt; from = $addr; fromName = $name; subject = (($subj -replace '\s+', ' ').Trim()); ownerInThread = $ownerReplied; replySubject = $isReply; entryId = $eid; item = $m }
}

$moved = @(); $moveErrors = @(); $notFound = @()
if ($Mode -eq 'Move') {
  $before = @{}
  foreach ($r in $rows) {
    if ($ids.ContainsKey($r.entryId)) {
      $ids[$r.entryId] = 1
      try {
        $mv = $r.item.Move($deleted)
        if ($mv -and [string]$mv.Parent.StoreID -eq $storeId -and [string]$mv.Parent.Name -eq 'Deleted Messages') { $moved += ($r.group + ' | ' + $r.subject) } else { $moveErrors += ($r.group + ' | ' + $r.subject) }
      } catch { $moveErrors += ($r.group + ' | ' + $r.subject + ' | ' + $_.Exception.Message) }
    }
  }
  foreach ($k in $ids.Keys) { if ($ids[$k] -eq 0) { $notFound += $k } }
}

# recount after any move
$list = @()
if ($Mode -ne 'Move') { $list = @($rows | ForEach-Object { [ordered]@{ group = $_.group; date = $_.date; from = $_.from; fromName = $_.fromName; subject = $_.subject; ownerInThread = $_.ownerInThread; replySubject = $_.replySubject; entryId = $_.entryId } }) }
else {
  $items2 = $inbox.Items
  for ($i = 1; $i -le $items2.Count; $i++) {
    $m = $null; try { $m = $items2.Item($i) } catch { continue }
    try { if ($m.Class -ne 43) { continue } } catch { continue }
    $addr = ''; try { $addr = [string]$m.SenderEmailAddress } catch {}
    $name = ''; try { $name = [string]$m.SenderName } catch {}
    $g = GroupOf $addr $name
    if ($g) { $list += [ordered]@{ group = $g; subject = [string]$m.Subject } }
  }
}
$counts = [ordered]@{}
foreach ($g in $groups.Keys) { $counts[$g] = @($list | Where-Object { $_.group -eq $g }).Count }
Out-Json ([ordered]@{ ok = $true; mode = $Mode; inbox = [string]$inbox.FolderPath; inboxItems = [int]$inbox.Items.Count; deletedFolder = [string]$deleted.FolderPath; deletedItems = [int]$deleted.Items.Count; sentScanned = [bool]$sent; groupCounts = $counts; moved = $moved; moveErrors = $moveErrors; idsNotFound = $notFound; items = $list })
