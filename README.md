# iCloud Outlook Tools

PowerShell scripts for the iCloud mailbox in **classic Outlook for Windows**. Some only read and count mail. Others move promotional mail to "Deleted Messages", where you can still get it back.

The scripts attach to the Outlook that is already open. They never start Outlook, never delete anything permanently, and only touch the iCloud account.

## What's here

| Script | What it does |
|---|---|
| `icloud_outlook_read.ps1` | Read-only. Lists recent iCloud Inbox and Sent messages with short previews. |
| `icloud_outlook_detail.ps1` | Read-only. Longer previews for messages since a given time (default: the last 7 days). Add `-Match <regex>` to keep only messages whose subject or sender matches. |
| `cleanup/icloud_sender_stats.ps1`, `cleanup/icloud_sender_stats2.ps1` | Read-only. Count messages per sender. |
| `cleanup/icloud_promo_move.ps1` | Moves promotional mail from the sender groups in `senders.json` (section `batch1`) to "Deleted Messages". |
| `cleanup/icloud_promo_move_batch2.ps1`, `cleanup/icloud_promo_move_batch3.ps1` | The same for later batches (sections `batch2` and `batch3`). They only move messages whose ids are listed in a file you pass in. |
| `senders.example.json` | A sample sender settings file with fake senders only. |

## Setup

The three promo-move scripts read their sender groups from `senders.json`. They look for it next to the script, then in the folder above.

1. Copy `senders.example.json` to `senders.json`.
2. Replace the fake senders with your own sender groups. The file has three sections, `batch1`, `batch2` and `batch3`, one for each promo-move script.

If `senders.json` is missing, the script stops and says so. `senders.json` is ignored by git so your own sender list stays private.

## How to run

On the Windows PC, with classic Outlook already open:

    powershell -ExecutionPolicy Bypass -File .\icloud_outlook_read.ps1 -InboxDays 7
    powershell -ExecutionPolicy Bypass -File .\cleanup\icloud_promo_move.ps1 -Mode DryRun

For the move scripts, the modes are `DryRun` (the default, changes nothing), `Move` and `Verify`. Batches 2 and 3 need `-Mode Move -IdsFile <file of message ids>`.

The scripts print JSON results. Those results list senders and subjects, so save them outside the repo.

## Settings

No secrets are needed. See `.env.example`.

## Before you move mail

Always run `DryRun` first and read the list it prints. Moved mail goes to "Deleted Messages" and can be moved back.

## License

Copyright (C) 2026 the iCloud Outlook Tools authors.

This project is free software, released under the GNU General Public License v3.0 or later. You may use, copy, change and share it. If you share a changed version, it must also be released under the GPL with its source. See [LICENSE](LICENSE) for the full terms.

Maintained by the iCloud Outlook Tools authors.
