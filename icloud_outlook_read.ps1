<#
icloud_outlook_read.ps1  (read-only reader)
Attaches to the running classic Outlook on the Windows PC (never starts it), finds the iCloud
account by its SMTP domain, and reads ONLY that account's store: Inbox (last N days),
Sent Messages (last M days), Drafts (subjects/dates only).
Never sends, replies, moves, deletes, flags or marks anything; never opens an inspector.
Never opens any other account's store (other store display names are listed only).
Output: one JSON object on stdout (UTF-8).
#>
[CmdletBinding()]
param([int]$InboxDays = 7, [int]$SentDays = 14, [int]$GistChars = 220)
$ErrorActionPreference = 'Stop'
$ICloudPattern = '@(icloud|me|mac)\.com$'
function Out-Json($o) { $j = $o | ConvertTo-Json -Depth 6; [Console]::OutputEncoding = [System.Text.Encoding]::UTF8; Write-Output $j }
function Fail([string]$m) { Out-Json ([ordered]@{ ok = $false; error = $m }); exit 1 }

if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { Fail 'OUTLOOK_NOT_RUNNING' }
try { $ol = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { Fail ('ATTACH_FAILED: ' + $_.Exception.Message) }
$ns = $ol.GetNamespace('MAPI')

$storeNames = @(); foreach ($s in $ns.Stores) { $storeNames += [string]$s.DisplayName }
$ic = @($ns.Accounts | Where-Object { ([string]$_.SmtpAddress) -match $ICloudPattern })
if ($ic.Count -ne 1) { Out-Json ([ordered]@{ ok = $false; error = ('iCloud accounts found: ' + $ic.Count); stores = $storeNames }); exit 1 }
$store = $ic[0].DeliveryStore
$storeId = [string]$store.StoreID

function Clean([string]$s, [int]$n) {
  if (-not $s) { return '' }
  $t = ($s -replace '<https?://[^>]*>', '' -replace 'https?://\S+', '' -replace '\s+', ' ').Trim()
  if ($t.Length -gt $n) { $t = $t.Substring(0, $n) + '...' }
  return $t
}
function Hdr($m, [string]$name) {
  try { $h = [string]$m.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x007D001F'); if ($h -match ('(?im)^' + [regex]::Escape($name) + ':\s*(.+)$')) { return $Matches[1].Trim() } } catch {}
  return ''
}
function SmtpOf($m) {
  $a = ''; try { $a = [string]$m.SenderEmailAddress } catch {}
  if ($a -like '/O=*') { try { $a = [string]$m.Sender.GetExchangeUser().PrimarySmtpAddress } catch {} }
  return $a
}
function ReadFolder($folder, [string]$dateProp, [datetime]$since, [bool]$withGist) {
  $list = @()
  $items = $folder.Items
  $items.Sort('[' + $dateProp + ']', $true)
  foreach ($m in $items) {
    try {
      if ($m.Class -ne 43) { continue }   # olMail
      $d = $m.$dateProp
      if ($d -lt $since) { break }
      $o = [ordered]@{
        date = $d.ToString('yyyy-MM-ddTHH:mm:ss')
        subject = [string]$m.Subject
      }
      if ($dateProp -eq 'ReceivedTime') {
        $o.from = [string]$m.SenderName
        $o.fromAddr = SmtpOf $m
        $o.unread = [bool]$m.UnRead
      } else {
        $o.to = [string]$m.To
      }
      try { $o.conversation = [string]$m.ConversationTopic } catch {}
      $lu = Hdr $m 'List-Unsubscribe'; $o.listUnsubscribe = [bool]$lu
      $prec = Hdr $m 'Precedence'; if ($prec) { $o.precedence = $prec }
      if ($withGist) {
        $b = [string]$m.Body
        # drop quoted reply chains
        $cut = [regex]::Match($b, '(?im)^\s*(On .{5,120} wrote:|-{2,}\s*Original Message|From:\s.+\r?\nSent:)')
        if ($cut.Success -and $cut.Index -gt 0) { $b = $b.Substring(0, $cut.Index) }
        $o.gist = Clean $b $GistChars
        $o.attachments = [int]$m.Attachments.Count
      }
      $list += [pscustomobject]$o
    } catch {}
  }
  return ,$list
}

$now = Get-Date
$inbox = $store.GetDefaultFolder(6)
$sent = $store.GetDefaultFolder(5)
$drafts = $store.GetDefaultFolder(16)
foreach ($f in @($inbox, $sent, $drafts)) { if ([string]$f.StoreID -ne $storeId) { Fail 'Folder is not in the iCloud store; stopping.' } }

$topFolders = @(); foreach ($f in $store.GetRootFolder().Folders) { $topFolders += [string]$f.Name }

$inList = ReadFolder $inbox 'ReceivedTime' $now.AddDays(-$InboxDays) $true
# inbox window extended to SentDays for reply matching only (subjects/senders/dates)
$inMatch = ReadFolder $inbox 'ReceivedTime' $now.AddDays(-$SentDays) $false
$sentList = ReadFolder $sent 'SentOn' $now.AddDays(-$SentDays) $false
$draftList = @()
foreach ($m in $drafts.Items) { try { $draftList += [pscustomobject][ordered]@{ subject = [string]$m.Subject; to = [string]$m.To; modified = ([datetime]$m.LastModificationTime).ToString('yyyy-MM-ddTHH:mm:ss') } } catch {} }

Out-Json ([ordered]@{
  ok = $true
  now = $now.ToString('yyyy-MM-ddTHH:mm:sszzz')
  stores = $storeNames
  icloudStore = [string]$store.DisplayName
  folders = [ordered]@{ inbox = [string]$inbox.FolderPath; sent = [string]$sent.FolderPath; drafts = [string]$drafts.FolderPath; top = $topFolders }
  counts = [ordered]@{ inbox = [int]$inbox.Items.Count; inboxUnread = [int]$inbox.UnReadItemCount; sent = [int]$sent.Items.Count; drafts = [int]$drafts.Items.Count }
  inbox = $inList
  inboxForReplyMatch = $inMatch
  sent = $sentList
  drafts = $draftList
})
