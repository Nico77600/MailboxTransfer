---
title: Mailbox Transfer
subtitle: Reference guide
version: 1.7.0
author: Nicolas Fabert
updated: 2026-12-30
requires: PowerShell 7.6+
scope: Export only reads · Import only adds
---

# Mailbox Transfer — Reference guide

> For experts and for scripting: the command line, every parameter, the exact permission behind each Graph call, the file formats, the limits, the exit codes and the configuration keys. The app registration and the certificate are in the [Setup guide](MailboxTransfer-Setup.md). The console, page by page, is in the [User guide](MailboxTransfer-UserGuide.md).

> [!IMPORTANT]
> Export only reads. Import only adds. Nothing is deleted, nothing is overwritten. The only item the tool ever deletes is its own draft, during an `.eml` import with `-MimeConversion Exchange`.

# Part A · Understand

<!-- icon: layers -->
## 1. Overview

**At a glance**
- **What:** the pieces of the package, what they need, and how the console maps to the command line.
- **For:** anyone who scripts, supports or audits the tool.

### What is in the package

<!-- cards: terminal file gear database -->
- **Entry script**: `Invoke-MailboxTransfer.ps1`: every mode on the command line. The console runs it as a child process for every long job.
- **Console**: `Start-MailboxTransferConsole.ps1` and `MailboxTransfer.Gui*.ps1/.xaml`: the WPF window. `-Demo` runs it on made-up data.
- **Engine**: `MailboxTransfer.psm1` and `src\Engine.*.cs`, compiled in memory at first use (a few seconds). Nothing is installed.
- **Store**: `lib\sqlite`: SQLite for the export store (see THIRD-PARTY-NOTICES.md).

The engine has its own Graph client, store, PST writer, reader, checker and repair, and EML writer and parser. No Outlook, Exchange Online PowerShell or third-party PST component.

### Requirements

| Item | Minimum |
|---|---|
| Windows | Windows 10 or 11, or Windows Server 2019, 2022 or 2025 (with the desktop for the console), x64 or arm64 |
| PowerShell | 7.6 or later (the console's Fluent look needs .NET 9) |
| Module | `Microsoft.Graph.Authentication` (only its MSAL.NET sign-in is used) |
| Rights on the PC | None. Write access to the work folder. |
| Disk | About twice the data (store + PST). A repair needs room for one more PST. |
| Network | HTTPS to `graph.microsoft.com` and `outlook.office365.com`. Global cloud only. Not needed for file tasks. An Exchange Server (source or target): HTTPS to its EWS address. |
| Not needed | Outlook, Exchange Online PowerShell, SCANPST, any third-party PST tool |
| In Entra ID, once | An app registration, and a certificate for app-only. See the [Setup guide](MailboxTransfer-Setup.md). |
| Exchange Server source or target, once | A Windows account with impersonation or Full Access, to read or to write. No app registration for that side. See the [Setup guide, chapter 12](MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing). |

### The console and the command line

The console never does anything the entry script cannot do. Every long job is one or more commands of `Invoke-MailboxTransfer.ps1`, run as a child process. The pages are shown in the [User guide](MailboxTransfer-UserGuide.md).

| Page | What it does in the engine |
|---|---|
| **Setup** | Reads the configuration file. Writes nothing. |
| **Task** (What, From, To) | Signs in, browses (`-Mode Browse`), checks a PST, reads trees. Reads only. |
| **Verify** | Runs the same request with `-WhatIf`. Shows the command **Start** runs. |
| **Run** | Reads `events.jsonl` and `status.json`. Stops with the stop file. |
| **Next steps** | Reads the job folder. |

| In the console | On the command line |
|---|---|
| **Sign in as: Me** | `Tenant.TenantId`, `Tenant.ClientId` (or `-TenantId`, `-ClientId`) |
| **Sign in as: The application (certificate)** | `Auth.AppTenantId`, `Auth.AppClientId`, `Auth.CertificateThumbprint` |
| Setup › Expert: **Primary / Archive mailbox id** (Me only) | `-PrimaryMailboxId`, `-ArchiveMailboxId` |
| **Where to look**: Primary, Archive, deleted items, a shared mailbox | `-Mailbox Primary\|Archive\|All`, `-IncludeRecoverableItems`, `-MailboxId <address>` |
| **From › Where is the mailbox? › On an Exchange Server**: Exchange Server, Mailbox to read, Sign in as, How the tool may open it | `-SourceServer`, `-MailboxId <SMTP address>`, `-SourceCredential` (Another account), `-SourceAccess Impersonation\|FullAccess` |
| **Everything (recommended)** | No selection file (ticks are kept but ignored) |
| **Only what I tick** | `-SelectionFile <work folder>\selections\…` |
| **Period** | `-ReceivedFrom`, `-ReceivedTo` |
| **Many mailboxes**: the list, the name of the job, mailboxes at the same time | `-MailboxCsv`, `-BatchName`, `-ParallelMailboxes`; **Continue**: `-ResumeBatch` |
| **Check and repair a PST** › **A folder of PST files** | `-Mode CheckPst` or `RepairPst` with a folder in `-Path` |
| Expert mode: requests in parallel (1, 2, 4) | `-Concurrency` (default 4) |
| Expert mode: wait before a failed request is retried | `-RetryWaitSeconds` |
| Expert mode: tries per item (1 to 20) | `-MaxAttempts` (default 3) |
| Expert mode: wait before an uncertain item is looked for (minutes) | `-ReconcileDelaySeconds` |
| **Keep this PC awake while it runs** (off) | `-KeepAwake` |

- **This run only.** What you change in the window (work folder, sign-in values, Expert mode) goes to the command as parameters. No configuration file is written.
- **Change for this run** on Setup replaces a value for the current window only.
- Mailbox ids typed on Setup win over the file. An archive id typed in **Where to look** wins over them. They are checked with `ConvertTo-MbtMailboxId` (bare guid or `MBX:<guid>@<tenant>`, any case).
- **The same from the command line** on Verify leaves out values equal to the script default (`-Concurrency 4`, `-MaxAttempts 3`, `-PstMaxSizeGB 50`).
- **An Exchange Server as the source.** On the **From** page of an export and of a copy, the first card *Where is the mailbox?* chooses *In Microsoft 365 (Exchange Online)* (the usual **Sign in** card) or *On an Exchange Server of your organisation (on-premises)*. The card **Exchange Server** has *Exchange Server* (`mail.contoso.com`), *Mailbox to read* (its SMTP address), *Sign in as* (*The Windows account running this console*, or *Another account*: `DOMAIN\account` and a password kept in memory only) and *How the tool may open it* (Impersonation, or Full Access on this mailbox), then **Connect to the Exchange Server**. When no side is Exchange Online (export from an Exchange Server, copy from an Exchange Server into an Exchange Server), Setup and Verify ask for no Microsoft 365 sign-in. A copy from an Exchange Server into an Exchange Server never asks for it; a copy from an Exchange Server into Microsoft 365 asks for the sign-in on the **To** page (as **Me** it writes into your own mailbox, with the application into the mailbox you type); a copy that reads Microsoft 365 needs the application sign-in chosen in Setup, as before. Verify shows `Exchange Server mail.contoso.com: CONTOSO\svc-mailboxtransfer opens alex@contoso.com (impersonation)` in place of the sign-in line, and the command with `-SourceServer`. A job names its source *Exchange Server mail.contoso.com*; the console asks for the password again when you continue a job started with *Another account*.
- As **Me**, the console offers import into the signed-in mailbox only. **Copy to another mailbox** stays on the card, with a note: the **From** page says *Needs the application sign-in* for a mailbox of Microsoft 365 and goes no further, while a mailbox read on an Exchange Server needs none. A copy job of the application in the Continue list says *This job needs the application sign-in*.
- The import **Start** button stays grey until a confirmation box is ticked. The tick clears when the mailbox, source, target folder or any plan setting changes (not on a change of case only).

<!-- icon: lightbulb -->
## 2. Concepts

**At a glance**
- **What:** the words the rest of this guide uses: locations, Recoverable Items, job, plan, selection, period, Unknown, throttling.
- **Read it:** once, before the command line.

### Locations of a mailbox

A mailbox of Exchange Online is one or more physical mailboxes. Each has its own id, `MBX:<mailbox guid>@<tenant id>`.

| `-Mailbox` | What it is |
|---|---|
| `Primary` (default) | The main mailbox. |
| `Archive` | The whole archive. `Export` follows the folders Microsoft moved to other parts of it. |
| `AuxArchive` | One auxiliary archive, named by its id. |
| `All` | Export: the primary and the whole archive. Copy: both, in two parts. |

### Auto-expanding archives

For the operator and the commands, the archive is one place. Internally, a very big archive is a main archive plus **auxiliary archives**. A folder of the main archive can be a placeholder whose items live in an auxiliary one.

- The service redirects with `308`, `ErrorArchiveFolderMovedPermanently` or `409`. The engine follows all three.
- No Graph API lists auxiliary archives. They are **learned** from redirects and recorded in the store, or given with `-LocationsFile` (the output of `Get-MailboxLocation -User <upn>`; that module is not needed by the tool).
- While Microsoft moves a folder, its listing fails. The folder is **deferred**, never exported as empty, and the run exits 2. Run it again later.

![An archive that grew: the main archive, an auxiliary archive, and a folder being moved](images/guide-aux-archive-light.png)

### Recoverable Items

The hidden part of a mailbox where Exchange keeps deleted, purged and changed items, and what a hold keeps (retention 14 days by default, 30 at most). The tool reads it with full fidelity. It never writes to it.

| Topic | Rule |
|---|---|
| Switch | `-IncludeRecoverableItems` (Export, Copy). Console: *Include deleted items (Recoverable Items)*. |
| Locations | `Primary`, `Archive`, `AuxArchive`. |
| Default folders | `Deletions`, `Purges`, `Versions`, `DiscoveryHolds`. |
| On request | `Calendar Logging`, `SubstrateHolds` (Microsoft's copies), via `-RecoverableItemsFolders`. |
| Explicit list | `-RecoverableItemsFolders` replaces the default set. |
| Where it lands | One top folder `Recoverable Items`, never mixed with normal folders. |
| Deleted items alone | `-Folder 'Recoverable Items'`, or `-Folder 'Recoverable Items/Calendar Logging'`. |
| With a selection | Tick folders in `-Mode Browse -RecoverableItems`. A ticked root takes the set. |
| Missing folder | Default set: noted. Explicit list: a problem. |
| Restore | To `Restored deleted items/<name>` (chapter 7). |

<details><summary>How the API exposes Recoverable Items</summary>

- The top-level folder listing does **not** list it. `GET .../folders/{id}`, `/items` and `/childFolders` work on its root and below.
- Well-known names work as folder ids: `recoverableitemsroot`, `recoverableitemsdeletions`, `recoverableitemspurges`, `recoverableitemsversions`, `recoverableitemsdiscoveryholds`. The ids equal the Mail API's.
- An **archive** refuses these names. Its Recoverable Items folder sits beside the top of its folder tree: the tool finds it from the parent of `msgfolderroot`. Browse and Export do the same for both.
- The root has six folders: `Calendar Logging`, `Deletions`, `DiscoveryHolds`, `Purges`, `SubstrateHolds`, `Versions`. `exportItems` works on their items.
- There is no `PidTagDeletedOn`: the deletion time is the last modification time.
- The listing also returns non-messages (appointments), unlike the Mail API.

</details>

### Job, plan, selection

| Word | Meaning |
|---|---|
| **Job** | One run of the entry script: an id, a folder, a state. Run again, it does only what is left. |
| **Plan** | The read-only run (`-WhatIf`): locations, folders, counts, sizes, PST files, estimated time. |
| **Selection** | What was ticked in the browser: a JSON file (`-SaveSelection`, `-SelectionFile`). |

- A command-line job has its folder in the work folder, like a console job. `-ResumeJob <name>` runs it again (chapter 10).
- A selection is checked against the service when the plan is built: a folder by id, else by path; an item by id, else by size and date.
- One mailbox is one JSON object (`Location`, `Entries`). Several locations make one file (`Save-MbtBrowseSelectionSet`):

```json
{ "Version": 1, "Selections": [ { "Location": { }, "Entries": [ ] }, { "Location": { }, "Entries": [ ] } ] }
```

`-Mode Export -SelectionFile` reads both forms: one command exports every mailbox of the file into one store, and `-OutputPst` writes what was selected in all of them. `-Mode ExportPst -SelectionFile` converts only what the file selects.

`-Mode Import -SelectionFile` imports only what the file selects in the store, from the mailbox the file names (`-SourceMailbox` when it names the Primary and the Archive). An entry the store does not hold: nothing is imported.

### Period of an export

`-ReceivedFrom` and `-ReceivedTo` (aliases `-ArrivedFrom`, `-ArrivedTo`) keep only the messages **received** in a period. One period applies to the whole run: every folder, location and batch mailbox.

| Topic | Rule |
|---|---|
| Date used | `receivedDateTime` of the Mail API: the date a mail client shows. With `-SourceServer`: the received date (`DateTimeReceived`) the Exchange Server gives in the listing of each folder; a message without one, and an item that is not a message, use the arrival date in the mailbox. |
| Permission | `Mail.Read` or `Mail.ReadBasic`. Without it, the arrival date is used, and the run says so. |
| Format | ISO: `2026-03-31` (a whole local day) or `2026-03-31T18:30` (as is; seconds, `Z`, `+hh:mm` allowed). |
| Bounds | Both included; either may be left out. |
| Refused | A local format (`03/04/2026`), or a first bound after the last. |
| Left out | **Skipped**: not an error; no change to the exit code. |
| Always taken | Items named one by one in a selection, and items with no date (counted). |
| Modes | `Export` (with or without `-OutputPst`), `-MailboxCsv`, `ExportEml` live. |
| Refused modes | Imports; `ExportPst` and `ExportEml` from a store or PST (no arrival date there). |
| Batch | The batch keeps it. Another period with `-ResumeBatch` is refused. |
| Store | One period per mailbox per store. Another period, or none, is refused: use another `-StorePath`. |
| Plan | `-WhatIf` shows folder totals as *at most*. Exact numbers come at the end. |

<details><summary>How the received date is found, and when the arrival date is used</summary>

- Per folder, the engine asks the Mail API for the ids received in the period (`$filter=receivedDateTime ge … and receivedDateTime le …`, `$select=id,receivedDateTime`, paged, with retry and throttling). It keeps the import-export items whose id is in the answer.
- The ids of both APIs are the same string in the primary and the main archive. They are compared exactly (base64url: case matters).
- A message with no received date is not in that answer, so it is left out.
- The **arrival date** is `createdDateTime` of the import-export listing: arrival in this mailbox (in an archive, the move; for imported mail, the import). It decides for:
  1. calendar items, contacts, tasks and notes (by message class). Those folders are not asked;
  2. a folder the Mail API refuses or cannot read (4xx, 5xx), such as a Recoverable Items folder or one moving to an auxiliary archive;
  3. every folder when the token lacks `Mail.Read` and `Mail.ReadBasic`, and every auxiliary archive.
- After three 401 or 403 in a row, the next folders are not asked.
- The plan, run, report and events name the date used; for case 2 the folders (*N folder(s) filtered on the arrival date: 'Inbox/Projects' (the Mail API answered HTTP 403 ErrorAccessDenied)*); for case 3 the reason (*Mail.Read is needed for the received date*).
- A store records each mailbox's period at the first run. The same period written another way is accepted (`2026-03-01` = `2026-03-01T00:00:00`). No recorded period means all dates. The console gives a period its own store: `<mailbox>-received-<first>_<last>`.
- Exact numbers: the summary card, `result.counts` (`kept`, `outsidePeriod`, `withoutDate`, `periodDate` = `received`, `arrival` or `mixed`, `periodNote`), `status.json`, the report (line *Date used*), the page of all jobs.
- In the console, a message outside the period is greyed (*outside the period*) and left out unless ticked one by one.

</details>

### Names are not case sensitive

Everything an operator types or picks is compared **without regard to case**: addresses, display names, folder paths, file names, job names, target folders. `-JobName Restore` and `-JobName restore` are the same job, as in Windows and Exchange.

**Machine ids stay exact**: folder, item and mailbox ids (`AAMk...`, `MBX:...`), fingerprints, JSON names of a selection file. The console never asks you to type an id.

### Uncertain items (Unknown)

When `importItem` gets no answer (timeout, 5xx, dropped connection after the body, crash), the item **may exist**. Its row is **Unknown**.

1. After `-ReconcileDelaySeconds` (300), the engine lists the target folder.
2. It takes items created after the attempt began that no Done row accounts for.
3. It compares class, subject, send and delivery times, message id.
4. One match: **Done**. None: sent again (`-MaxAttempts`, `-ReconcileRounds`). Several: left Unknown and reported.

Unknown rows are never replayed by themselves. `-NoAutoReconcile` turns the lookup off.

![A message that is sent and not answered: the wait, the lookup, three outcomes](images/guide-uncertain-light.png)

### Throttling

The import-export API is an **Outlook service** resource. Limits per application and mailbox: 10,000 requests per 10 minutes, 4 concurrent requests, 150 MB upload per 5 minutes.

- `Retry-After` is obeyed exactly; otherwise 2 s, 4 s, 8 s… up to 60 s.
- Concurrency halves on 429 or 503, grows back slowly, never exceeds 4 for Exchange Online. An Exchange Server takes up to 16 (`-Concurrency`).
- Every 429 or 503 is listed with the time waited. Throttling is never worked around.

# Part B · Run

<!-- icon: terminal -->
## 3. The command line

**At a glance**
- **What:** the eleven modes, examples by task, and every parameter, grouped by theme.
- **Rule:** run from the `package` folder. `-WhatIf` prints the plan in every mode and changes nothing (the run's own files, such as a store, are still written).

### Modes

| `-Mode` | What it does | Needs sign-in | Writes to a mailbox |
|---|---|:-:|:-:|
| `Status` (default) | Lists the jobs, then the state of a store. | — (✓ with `-Check`) | — |
| `Browse` | Live view: tree, rows, preview; saves a selection. | ✓ | — |
| `Export` | Mailbox to an export store, each item checked. PST with `-OutputPst`. | ✓ | — |
| `ExportPst` | Store to PST, or chosen parts of a PST to new PST files. | — | — |
| `ExportEml` | Messages to `.eml`: live, from a store or a PST. | ✓ live only | — |
| `Import` | Store to a mailbox. | ✓ | Adds only |
| `ImportPst` | PST file(s) to a mailbox, without Outlook. | ✓ | Adds only |
| `ImportEml` | `.eml` files to a mailbox. | ✓ | Adds only |
| `Copy` | One location into another: export, then import, one command. | ✓ | Adds only |
| `CheckPst` | Integrity check of a PST, or of a folder of PST files. | — | — |
| `RepairPst` | A repaired copy of a PST, or of each damaged PST of a folder. | — | — |

- `-MailboxCsv` turns `Export`, `Import`, `ImportPst`, `ImportEml` and `Copy` into a **batch** (chapter 7).
- `-SourceServer` makes `Export` (also with `-OutputPst`), `ExportEml` (`-EmlSource Live`), `Browse` and `Copy` read an **Exchange Server** (on-premises) instead of Exchange Online, and signs in to nothing in Microsoft 365 unless a copy writes into Exchange Online. `-Mode ExportPst` and `-Mode Status` refuse it (see *Parameters: Exchange Server source*).
- `Status` without a store: the jobs (chapter 10), then version, configuration and whether the engine compiles.
- `Status -StorePath`: trees, counts, packs, import jobs. `-Locations` lists the locations. `-Unknown` lists Unknown rows; `-Check` looks for each in the target. `-ResolveUnknown <key> -As Imported|NotImported` settles one. `-ResolveAbsent` settles every row with no match (back to Pending; rows with candidates stay Unknown).
- `ImportEml -ResolveEml` needs no sign-in and sends nothing.

### Examples by task

```powershell
# look
.\Invoke-MailboxTransfer.ps1 -Mode Browse -Mailbox Archive                     # folder tree: items, size, unread
.\Invoke-MailboxTransfer.ps1 -Mode Browse -Folder Inbox -Top 10                # rows: subject, sender, dates, size
.\Invoke-MailboxTransfer.ps1 -Mode Browse -Folder Inbox -ItemId 2              # preview of one item
.\Invoke-MailboxTransfer.ps1 -Mode Browse -Folder Inbox/Reports -IncludeSubfolders -SaveSelection D:\sel.json

# export one mailbox
.\Invoke-MailboxTransfer.ps1 -Mode Export -SelectionFile D:\sel.json -StorePath D:\store
.\Invoke-MailboxTransfer.ps1 -Mode Export -Mailbox Archive -StorePath D:\store -OutputPst D:\pst\adele.pst -PstMaxSizeGB 10
.\Invoke-MailboxTransfer.ps1 -Mode Export -StorePath D:\store -ReceivedFrom 2026-01-01 -ReceivedTo 2026-03-31
.\Invoke-MailboxTransfer.ps1 -Mode Export -IncludeRecoverableItems -StorePath D:\store -OutputPst D:\pst\adele.pst
.\Invoke-MailboxTransfer.ps1 -Mode Export -Folder 'Recoverable Items' -StorePath D:\store    # deleted items alone
.\Invoke-MailboxTransfer.ps1 -Mode ExportPst -StorePath D:\store -OutputPst D:\pst\adele.pst -WhatIf

# export many mailboxes
.\Invoke-MailboxTransfer.ps1 -Mode Export -MailboxCsv D:\batch\mailboxes.csv -BatchName Wave1 -OutputPst D:\pst -StorePath D:\stores -WhatIf
.\Invoke-MailboxTransfer.ps1 -Mode Export -MailboxCsv D:\batch\mailboxes.csv -BatchName Wave1 -OutputPst D:\pst -ParallelMailboxes 2 -AppOnly
.\Invoke-MailboxTransfer.ps1 -Mode Export -ResumeBatch Wave1                   # only what is left

# import
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -PstPath D:\old\archive.pst -TargetRoot Imported/archive -WhatIf
.\Invoke-MailboxTransfer.ps1 -Mode Import -SourceMailbox Primary -Mailbox Archive -TargetRoot Restore -StorePath D:\store
.\Invoke-MailboxTransfer.ps1 -Mode ImportEml -Mailbox Primary -EmlPath D:\eml -TargetRoot Imported-eml -WhatIf
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -MailboxCsv D:\batch\imports.csv -BatchName Restore1 -TargetRoot Imported -ParallelMailboxes 2 -AppOnly

# copy
.\Invoke-MailboxTransfer.ps1 -Mode Copy -MailboxId projects@contoso.com -TargetRoot 'Copy of projects' -WhatIf
.\Invoke-MailboxTransfer.ps1 -Mode Copy -AppOnly -UserPrincipalName alex@contoso.com -Mailbox All -TargetMailboxId adele@contoso.com -TargetRoot 'Mail of Alex' -TargetArchiveRoot 'Archive of Alex'

# from an Exchange Server (on-premises): no Microsoft 365 sign-in
.\Invoke-MailboxTransfer.ps1 -Mode Browse -SourceServer mail.contoso.com -MailboxId alex@contoso.com -Folder Inbox -Top 10
.\Invoke-MailboxTransfer.ps1 -Mode Export -SourceServer mail.contoso.com -MailboxId alex@contoso.com -Mailbox All -StorePath D:\stores\alex -OutputPst D:\pst\alex.pst -ReceivedFrom 2025-01-01
.\Invoke-MailboxTransfer.ps1 -Mode Export -SourceServer mail.contoso.com -SourceCredential (Get-Credential) -SourceAccess FullAccess -MailboxId alex@contoso.com -StorePath D:\stores\alex
.\Invoke-MailboxTransfer.ps1 -Mode Copy -SourceServer mail.contoso.com -MailboxId alex@contoso.com -Mailbox All -UserPrincipalName alex@contoso.com -TargetLayout Mirror -WhatIf
.\Invoke-MailboxTransfer.ps1 -Mode Copy -SourceServer mail.contoso.com -MailboxId alex@contoso.com -TargetServer mail2.contoso.com -TargetMailboxId alex@contoso.com -TargetRoot 'From the old server'

# files, no sign-in
.\Invoke-MailboxTransfer.ps1 -Mode CheckPst -Path D:\pst\mail.pst
.\Invoke-MailboxTransfer.ps1 -Mode RepairPst -Path D:\pst\mail.pst -Destination D:\pst\mail.repaired.pst -Level Automatic
.\Invoke-MailboxTransfer.ps1 -Mode ExportEml -StorePath D:\store -EmlPath D:\eml

# jobs
.\Invoke-MailboxTransfer.ps1 -ResumeJob 20261124-2241-export-3fa2
.\Invoke-MailboxTransfer.ps1 -Mode Status -StorePath D:\store -Unknown -Check -ResolveAbsent -WhatIf

# app-only: -UserPrincipalName is the TARGET mailbox
.\Invoke-MailboxTransfer.ps1 -Mode Export -CertificateThumbprint <40 hex> -TenantId <tenant> -ClientId <app id> -UserPrincipalName projects@contoso.com -StorePath D:\store
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -CertificatePath D:\keys\mbt.pfx -CertificatePassword (Read-Host -AsSecureString) -TenantId <tenant> -ClientId <app id> -UserPrincipalName projects@contoso.com -PstPath D:\old\a.pst -TargetRoot Imported/a
```

### Parameters: sign-in

| Parameter | Meaning |
|---|---|
| `-TenantId`, `-ClientId` | Tenant and app registration. Default: `Tenant` (Me) or `Auth` (certificate) section. |
| `-UserPrincipalName` | Me: the account (default `Tenant.UserPrincipalName`). Certificate: the **target mailbox**, required. |
| `-DeviceCode` | Sign in with a code instead of the Windows sign-in window. |
| `-NoPrompt` | Silent sign-in only. No valid token: exit 2, `signin-required`. |
| `-AppOnly` | Certificate sign-in with the `Auth` keys. Implied by the next two. |
| `-CertificateThumbprint` | From `CurrentUser\My`, then `LocalMachine\My`. |
| `-CertificatePath`, `-CertificatePassword` | A `.pfx` read in memory, and its password. |

- `-DeviceCode` writes `DEVICE CODE: <code> URL: <url>` to the console and to `device-code.txt`. A cached token makes it silent.
- Without it, the first sign-in opens the Windows sign-in window. If that window cannot be used, the code flow runs and a line says why. There is no browser sign-in.
- `-DeviceCode` and `-NoPrompt` have no meaning with a certificate. Both modes: chapter 4.

### Parameters: source and target

| Parameter | Modes | Meaning |
|---|---|---|
| `-Mailbox` | most | `Primary` (default), `Archive`, `AuxArchive`, `All`. With `-SourceServer`: `Primary`, `Archive` or `All`. |
| `-MailboxId` | most | `MBX:<guid>@<tenant>`, a bare guid, or the address of a shared or other mailbox. With `-SourceServer`: the SMTP address of the mailbox on the Exchange Server. |
| `-PrimaryMailboxId`, `-ArchiveMailboxId`, `-LocationsFile` | ids | Where the ids come from (chapter 4). |
| `-StorePath` | store modes, Copy | The store folder. One writer at a time. |
| `-SourceMailbox` | Import | `Primary` or `Archive` of the store. Refused for a copy. |
| `-PstPath` | ImportPst, ExportPst, ExportEml | PST file(s), or the folder of parts. |
| `-EmlPath`, `-EmlSource` | ExportEml, ImportEml | The `.eml` folder; `Live`, `Store` or `Pst`. |
| `-Path` | CheckPst, RepairPst | The PST, or a folder of PST files (its subfolders too). |
| `-TargetRoot` | imports, Copy | Folder below which everything is created. |
| `-MappingFile` | imports, Copy | `.psd1` or `.json` map of path prefixes (longest wins). |
| `-MergeWellKnown`, `-PerFileSubfolder` | ImportPst | Merge into real Inbox, Sent Items…; one subfolder per file. |
| `-TargetMailbox`, `-TargetMailboxId` | Copy | `Primary` (default) or `Archive`; address or id (required with a certificate). |
| `-TargetLayout`, `-TargetArchiveRoot`, `-TargetArchiveMailboxId` | Copy `-Mailbox All` | `Mirror`, `Primary`, `Archive`; Archive part folder; target archive id. |
| `-JobName` | Import, Copy | The job; the same name resumes it (default `import`; copy `copy-<12 digits>`). |

### Parameters: Exchange Server target

| Parameter | Modes | Meaning |
|---|---|---|
| `-TargetServer` | Import, ImportPst, ImportEml, Copy, Status | The Exchange Server to write into: `mail.contoso.com` or the full EWS URL. https only. |
| `-TargetCredential` | same | The Windows account (`Get-Credential`). Default: the account running the tool. Not in a batch. Never written to disk. |
| `-TargetAccess` | same | `Impersonation` (default) or `FullAccess`. |

- The target mailbox is named by its **SMTP address**: `-MailboxId` (imports) or `-TargetMailboxId` (Copy). `-Mailbox Archive` / `-TargetMailbox Archive` for its In-Place archive.
- Refused with it: `-Mailbox AuxArchive`, `-PrimaryMailboxId`, `-ArchiveMailboxId`, `-LocationsFile`, `-TargetArchiveMailboxId`, `-MimeConversion Exchange` (Exchange Online only).
- A copy reads its source in Exchange Online (Microsoft Graph, sign-in as usual), or in an Exchange Server with `-SourceServer`, and writes with EWS. Details: chapter 4, *Exchange Server target*.

### Parameters: Exchange Server source

| Parameter | Modes | Meaning |
|---|---|---|
| `-SourceServer` | Export, ExportEml (live), Browse, Copy | The Exchange Server (2016, 2019 or Subscription Edition) to read: `mail.contoso.com` or the full EWS URL. https only. |
| `-SourceCredential` | same | The Windows account (`Get-Credential`). Default: the account running the tool (Kerberos, else NTLM). Never written to disk. Not in a batch. |
| `-SourceAccess` | same | `Impersonation` (default: the `ApplicationImpersonation` role, limited by a management scope) or `FullAccess` (the account has FullAccess on the mailbox). |

- The mailbox is named by its **SMTP address**: `-MailboxId alex@contoso.com` (`-UserPrincipalName` is accepted for an export, a browse and an EML export). `-Mailbox Primary` (default), `Archive` or `All` (the Primary and the Archive).
- Works with: `-Mode Export` (also with `-OutputPst`), `-Mode ExportEml` with `-EmlSource Live`, `-Mode Browse`, `-Mode Copy` (into Exchange Online, or into an Exchange Server with `-TargetServer`), alone or in a batch (`-MailboxCsv`). Every combination of source and target works: Exchange Server to Microsoft 365 (the migration case), Exchange Server to Exchange Server, Microsoft 365 to Exchange Server, Microsoft 365 to Microsoft 365.
- **No Microsoft 365 sign-in** and no app registration for that side. The only sign-in is the one of a copy that writes into Exchange Online. Microsoft 365 sign-in options (`-AppOnly`, `-DeviceCode`, `-CertificateThumbprint`, `-CertificatePath`, `-CertificatePassword`, `-TenantId`, `-ClientId`) are refused when nothing is written into Exchange Online.
- **Refused with it:** `-Mailbox AuxArchive`; `-PrimaryMailboxId`, `-ArchiveMailboxId` and `-LocationsFile` (Exchange Online only: an Exchange Server mailbox has no such id); `-Mode ExportPst` and `-Mode Status` (the store records the server it was filled from); `-SourceCredential` in a batch; `-SourceCredential` or `-SourceAccess` without `-SourceServer`.
- A selection file made by `-Mode Browse -SourceServer ...` is read with `-SourceServer`, and only then.
- Chapter 4, *Exchange Server source*, has the table of what works and the limits.

`-StorePath` defaults: `<Output.Root>\transfer\store`; for a copy `<work folder>\stores\copy-<source>-<location>-<8 digits>`; for a batch `<work folder>\stores\<batch>` (one store per mailbox).

### Parameters: selection

| Parameter | Modes | Meaning |
|---|---|---|
| `-Folder` | Export, Import, Copy, Browse | This folder and below. |
| `-SelectionFile` | Export, ExportPst, Import, Copy | A selection. Refused with `-Folder`, and for a PST file or `.eml` files (use `-IncludeFolder`). |
| `-SaveSelection`, `-IncludeSubfolders`, `-ItemId` | Browse | Write a selection; include subfolders; preview one row. |
| `-ReceivedFrom`, `-ReceivedTo` | Export, Copy, ExportEml live | The period. |
| `-IncludeRecoverableItems`, `-RecoverableItemsFolders` | Export, Copy | Recoverable Items, and which folders. |
| `-IncludeFolder`, `-ExcludeFolder`, `-FolderFile` | ImportPst, ImportEml, ExportPst from PST | Folder paths, wildcards, exclusion wins (chapter 7). |
| `-IncludeItemFile` | ExportPst from PST | One node id per line: single messages. |

`-IncludeRecoverableItems` refuses `-SelectionFile` (tick in Browse instead) and a `-Folder` outside Recoverable Items. `-RecoverableItemsFolders` needs it.

### Parameters: behaviour

| Parameter | Default | Meaning |
|---|---|---|
| `-Concurrency` | 4 | Workers, 1 to 4; 1 to 16 when every mailbox the run reads or writes is on an Exchange Server (`-SourceServer` for an export, `-TargetServer` for an import, both for a copy). Lowered while throttled. |
| `-MaxAttempts` | 3 | Tries per item. Not `Graph.MaxAttempts`. |
| `-RetryWaitSeconds` | 2 | First retry wait (`Graph.BaseBackoffSeconds`); doubles up to `Graph.MaxBackoffSeconds`. |
| `-BatchItems`, `-BatchMiB` | 20, 200 | Export: items per request (1 to 20), MB per batch. |
| `-NotReadyTrip` | 3 | Export: after this many unready folders in a row, the next are asked once and deferred. 0 = always three asks. |
| `-SkipInventory` | off | Export, Copy: resume without listing the items again. |
| `-IntervalSeconds` | 5 | Seconds between progress lines. |
| `-NoAutoReconcile` | off | No automatic lookup of Unknown rows. |
| `-ReconcileDelaySeconds`, `-ReconcileRounds` | 300, 3 | Wait before a lookup; rounds (1 to 20). |
| `-ArchiveStopGB` | 95 | Import, ImportPst, Copy into an archive of Exchange Online: stops once the archive holds this many GB. 0 = no limit (chapter 7). |
| `-Force` | off | PST: restart from zero. Copy: read the source again. Repair: allow an existing destination. |
| `-KeepAwake` | off | Windows does not sleep by idle during the run. |

`Retry-After` is always obeyed first. A progress line shows items, bytes, MiB/s (overall and last 30 s), GiB/h, 429 count and concurrency; a line per 5 minutes gives the sustained rate.

### Parameters: output and files

| Parameter | Modes | Meaning |
|---|---|---|
| `-OutputPst` | Export, ExportPst | The first PST file, or a folder. |
| `-PstMaxSizeGB`, `-PstMaxSizeMiB` | Export, ExportPst | Part size (50 GB, at least 1); MiB wins and allows less. |
| `-SeparateAuxArchives`, `-SkipCheck` | Export, ExportPst | One top folder per auxiliary archive; no check per part. |
| `-TempPath` | ImportPst; CheckPst, RepairPst on a folder | Journal and repair copies; the report of a folder. |
| `-RegisterPath` | ImportPst | The folder that remembers what each PST gave to each mailbox (default `<work folder>\register`). A share serves several computers. |
| `-ImportAgain`, `-SkipDuplicates` | ImportPst | Send again what was already imported; leave out the messages another PST already gave. |
| `-NoRepair`, `-RepairLevel`, `-NoCheck` | ImportPst | Leave a damaged PST out instead of repairing it; the level the repair begins with (default `Rebuild`); skip the check. `-Repair` is the default. |
| `-KeepDamagedAttachments` | ImportPst, RepairPst | Keep unreadable attachments, zero-filled. |
| `-Destination`, `-Level` | RepairPst | The new file, or the folder of the repaired copies; `Automatic`, `Recompute`, `Rebuild`, `Salvage`. |
| `-MimeConversion`, `-Unread` | ImportEml | `Own` (default) or `Exchange`; import as unread. |
| `-NoResume` | ExportEml, ImportEml; CheckPst, RepairPst on a folder | Ignore the manifest, the state file or the earlier report. |
| `-NoTransportHeaders` | ExportEml | Do not reuse stored transport headers. |
| `-ResolveEml`, `-EmlFile` | ImportEml | Settle Unknown files (`Imported`, `NotImported`); only these files. |
| `-LogFolder` | all | Folder of the log file. |

With `-MailboxCsv`, `-OutputPst` is a folder (one `<address>.pst` each) or a `.pst` name that gets the address added.

### Parameters: batches, jobs, console

| Parameter | Meaning |
|---|---|
| `-MailboxCsv` | The CSV file of a batch. |
| `-BatchName` | Its name (default: date and time). The same name continues it. |
| `-ResumeBatch` | Continue a batch without the CSV, with the same `-Mode`. |
| `-ParallelMailboxes` | Mailboxes at a time, 1 to 4 (default 1). Above 1, each uses `-Concurrency 2` unless given. |
| `-BatchId` | Set by a batch for its jobs. Leave it out. |
| `-WorkFolder` | Default `MAILBOXTRANSFER_WORK_FOLDER`, else `%LOCALAPPDATA%\MailboxTransfer`. |
| `-ResumeJob`, `-RemoveJob`, `-RemoveCopyStore` | Continue or delete a job (chapter 10). |
| `-EventsFile`, `-StopFile`, `-JobId` | The console contract (chapter 9). |
| `-Unknown`, `-Check`, `-ResolveAbsent`, `-ResolveUnknown`, `-As`, `-TargetItemId` | Status: settle Unknown rows. |
| `-Top`, `-Sort`, `-NoRecipients`, `-BodyChars` | Browse: rows (20; 0 = all), sort, skip To/Cc, body characters (600). |
| `-RecoverableItems`, `-ShowMoves` | Browse: show Recoverable Items; mark folders moved to an auxiliary archive. |
| `-ConfigPath` | The configuration file (chapter 13). |
| `-DevelopmentMode` | Run a source checkout without the integrity manifest. |
| `-Gui` | Open the console; other parameters are ignored. |

- A batch checks the whole file first and signs in once; a mailbox never prompts. `-ResumeBatch` keeps the first run's options unless given again.
- A batch name uses letters, digits, space, dot, dash, underscore. A batch keeps its mailboxes for ever: another list needs another name.
- **Export CSV:** `UserPrincipalName` (required), `Location` (`Primary`, `Archive`, `Both`), `OutputPst`, `SelectionFile`, `Notes`. Headers not case sensitive; comma or semicolon; UTF-8; paths relative to the CSV. Import and copy CSV: chapter 7. With `-SourceServer`, `UserPrincipalName` is the SMTP address of the mailbox on the Exchange Server and `Location` (`Primary`, `Archive`, `Both`) is not matched with any Microsoft 365 account.
- With `-MailboxCsv`, `-StopFile` stops the batch; `-EventsFile` and `-JobId` belong to one mailbox.
- `-Sort`: `ReceivedDescending` (default), `ReceivedAscending`, `SentDescending`, `SentAscending`, `SubjectAscending`, `SubjectDescending`.

<!-- icon: key -->
## 4. Sign-in, permissions and scope

**At a glance**
- **What:** who signs in, what each sign-in mode reaches, and the exact permission behind each Graph call.
- **For:** the admin who grants consent and the expert who scopes the app-only mode.
- **Not here:** the click-by-click registration and the certificate. See the [Setup guide](MailboxTransfer-Setup.md).

### The two sign-in modes

| | **Me** (delegated sign-in) | **The application (certificate)** (app-only sign-in) |
|---|---|---|
| Its permissions | **Delegated permissions** of the app registration | **Application permissions** of the app registration |
| Who signs in | The operator, with their own Microsoft 365 work account. | Nobody. A certificate proves the app registration's identity. |
| How | The Windows sign-in window, or a code on another device. MFA and Conditional Access apply. | Private key on the machine that runs the tool: `Cert:\CurrentUser\My` (workstation), then `LocalMachine\My` (server), or a `.pfx` in memory. |
| What it can do | The overlap of the delegated permissions and the account's own Exchange rights. | The application permissions, tenant-wide or limited by Exchange RBAC. |
| Mailboxes | Own mailbox (primary and archive); shared or other mailboxes with **FullAccess**, primary only, read only. | With admin consent: **every mailbox** of the tenant, primary and archive, read and add. With RBAC: the mailboxes of one management scope. |
| Copy to another mailbox | Not offered. | ✓ |
| Token | Per Windows user: DPAPI cache and Windows broker. Later runs are silent. | In memory only. Nothing written to disk. |
| Use it for | Your own mailbox; reading a shared mailbox. | Import into a shared or other mailbox, Copy, scheduled or bulk jobs, another mailbox's archive. |

The two lists are separate: a delegated permission does nothing for the application, and an application permission does nothing for Me.

With Me, the tool never gets more than the person has. With the certificate, whoever can use the private key holds its power: the operator's Windows profile on a workstation; the accounts granted *Read* on the key, and the server's administrators, on a server. The key is created non-exportable ([Setup guide, chapter 6](MailboxTransfer-Setup.md)).

| Me: mailbox | Browse / export | Import / copy into it |
|---|:-:|:-:|
| The operator's own (primary and archive) | ✓ | ✓ (import only adds) |
| Shared or other, with **FullAccess** | ✓ primary only | — (no delegated write permission exists) |
| Any other | — | — |

> [!WARNING]
> After admin consent, **any user of the tenant** can sign in to the app registration. To limit it to named operators: Entra ID › *Enterprise apps* › Mailbox Transfer › *Properties* › **Assignment required? Yes**, then *Users and groups* › add the operators or their group.

### Rules common to both modes

- The token asks for `https://graph.microsoft.com/.default`: **what the admin consented to is what the tool can do**.
- A missing permission shows as a precise 403 that names it, never as a prompt mid-run.
- No permission is ever used to delete or change an existing item. `importItem` uses a pre-authenticated URL and needs no scope.
- Personal Microsoft accounts and sovereign clouds are not supported.
- The console does not show the certificate end date; an expired one makes the sign-in fail. Check: `Get-ChildItem Cert:\CurrentUser\My, Cert:\LocalMachine\My | Format-Table Subject, NotAfter, Thumbprint`.

<details><summary>How the Windows sign-in window is loaded (WAM)</summary>

- The tool ships neither MSAL nor the broker. MSAL comes from the installed `Microsoft.Graph.Authentication` (the newest, or the one loaded in the session).
- The broker comes from that module's `Dependencies` folder: `Microsoft.Identity.Client.Broker.dll`, `Microsoft.Identity.Client.NativeInterop.dll`, and the native `msalruntime.dll` (`_x86`, `_arm64` variants). It must match the MSAL version (module 2.41.1: both 4.90).
- The window opens over the console window. The operator types the account; no browser profile is used. The broker keeps the tokens.
- If the component cannot load, the **Sign-in component (MSAL)** light of Setup says why, and the device code is used (never the system browser).
- The DPAPI cache (`Auth.CacheFile`) serves silent sign-ins and tokens obtained with a code.
- The registration needs the redirect URI `ms-appx-web://microsoft.aad.brokerplugin/<client id>` (else AADSTS50011, and the tool names the URI) and **Allow public client flows: Enabled** (else AADSTS7000218). See the [Setup guide](MailboxTransfer-Setup.md).

</details>

### Me: minimum delegated permissions per task

![The delegated permissions of Me, by task: browse, export, import into your own mailbox, a shared mailbox, and the optional ones](images/permissions-delegated-light.png)

| Task | **Delegated** permissions (Microsoft Graph) | The Graph call that needs it |
|---|---|---|
| Open, check, repair a PST or store; PST from a store; EML from a store or PST | none, no sign-in | local only |
| Browse, headers only | `MailboxFolder.Read`, `MailboxItem.Read` | import-export `folders`, `items` (the only view of an auxiliary archive) |
| Browse with subject, sender, preview | the two above + `Mail.Read` | Mail API `mailFolders`, `messages`; archive as `/users/MBX:<guid>@<tenant>` |
| Export (store or PST) | `MailboxFolder.Read`, `MailboxItem.Read`, `MailboxItem.Export` (or `.ImportExport`) | `folders`, `items`, `exportItems` |
| Export with a period | the above + `Mail.Read` (or `Mail.ReadBasic`) | `mailFolders/{id}/messages?$filter=receivedDateTime…` |
| Export EML from the live mailbox | `MailboxFolder.Read`, `MailboxItem.Read`, `Mail.Read` | `messages/{id}/$value` |
| Import (store, PST, EML) | `MailboxFolder.ReadWrite`, `MailboxItem.Read`, `MailboxItem.ImportExport` | create folders; list the target (Unknown lookup); `createImportSession` accepts **only** `ImportExport` |
| Import EML with `-MimeConversion Exchange` | the import set + `Mail.ReadWrite` | post a draft, export it, delete that draft |
| Find mailbox ids alone (optional) | `User.Read.All` | `GET /users/{id}/settings/exchange` (archive id: beta endpoint) |

- A `ReadWrite` variant is accepted for the matching `Read`. Without `User.Read.All`, give the ids or a locations file.
- **One consent for a first try:** `MailboxFolder.ReadWrite`, `MailboxItem.Read`, `MailboxItem.ImportExport`, `Mail.Read` (and `User.Read.All` if wanted).

### The application: minimum application permissions per task

![The application permissions, by task: browse, export, import and copy, which mailboxes they open, and the optional ones](images/permissions-application-light.png)

| Task | **Application** permissions (Microsoft Graph) | Why |
|---|---|---|
| Browse; `ExportEml` live (Primary, Archive) | `Mail.Read`, `MailboxFolder.Read.All`, `MailboxItem.Read.All` | Mail API for the live view; import-export for folders it skips (Calendar, Contacts…) |
| Browse an auxiliary archive | `MailboxFolder.Read.All`, `MailboxItem.Read.All` | The Mail API cannot open it. |
| Export | `MailboxFolder.Read.All`, `MailboxItem.Read.All`, `MailboxItem.Export.All` (or `.ImportExport.All`) | Tree, inventory, `exportItems`. |
| `Import`, `ImportPst`, `ImportEml` | `MailboxFolder.ReadWrite.All`, `MailboxItem.Read.All`, `MailboxItem.ImportExport.All` | Create folders; look up a lost answer; `importItem`. |
| `ImportEml -MimeConversion Exchange` | the three above + `Mail.ReadWrite` | A draft is created, then exported. |
| Any mode, optional | `User.Read.All` | Mailbox id from an address (`settings/exchange`). |
| `Status`, `ExportPst`, `CheckPst`, `RepairPst` | none | Local. |

- Without `User.Read.All`, the tool finds the mailbox by its address through the import-export API. Or give `-PrimaryMailboxId` / `-MailboxId MBX:...`.
- `Get-MbtAppPermission -Mode <mode>` prints this table for one mode.
- The `.All` in the names is Microsoft's. `Mail.Read` and `Mail.ReadWrite` have none, and open every mailbox all the same. Exchange RBAC for Applications is what restricts the mailboxes.

### Shared and other users' mailboxes

With **Me**, the tool works on another mailbox once the signed-in account has the Exchange right on it.

| Operation | Exchange right | Delegated permissions in the token |
|---|---|---|
| Browse, Mail API (subjects, senders) | FullAccess | `Mail.Read.Shared` (`Mail.Read` opens only your own mailbox) |
| Browse, import-export listing (counts, sizes, dates) | FullAccess | `MailboxFolder.Read`, `MailboxItem.Read` |
| Export | FullAccess | `MailboxFolder.Read`, `MailboxItem.Read`, `MailboxItem.Export` or `ImportExport` |
| Create a folder, **import** | FullAccess | **Not possible delegated.** Use the certificate. |
| Read its archive | — | **Not possible delegated.** Use the certificate. |

- **Import refused:** 403 `ErrorAccessDenied`, asking for `MailboxFolder.ReadWrite.All` or `.Shared` and `MailboxItem.ImportExport.All` or `.Shared`. Delegated `.Shared` variants **do not exist** on Graph; FullAccess does not help.
- **Archive refused:** with Me, `-Mailbox Archive -MailboxId <address>` stops before any request. The console lists the primary only and says so.
- With the certificate, that archive is looked up (application `User.Read.All`, `-ArchiveMailboxId` or `-LocationsFile`).
- Without `Mail.Read.Shared`, Browse falls back to the import-export listing and says so. Calendar, Contacts, Tasks, Notes and Journal always come from the import-export API.
- FullAccess takes up to 60 minutes to apply. No right at all: 404 `ErrorItemNotFound` on the folder listing.

### Where the mailbox ids come from

The engine tries, in this order:

1. `-MailboxId` (an id, or an address).
2. `-PrimaryMailboxId` / `-ArchiveMailboxId`, else the `Tenant` section of the configuration (for that user only).
3. `-LocationsFile`.
4. The locations recorded in the store.
5. Graph: `GET /users/{id}/settings/exchange` for the primary (`User.Read.All`), Graph beta for the archive.

- An address is resolved through Graph, else through the import-export API, which accepts it in place of the id (`parentMailboxUrl`).
- If all fail, the message names what was tried and asks for `-MailboxId MBX:...` (from `Get-MailboxLocation -User <address>`).

The archive has two different "not found" answers:

| Graph answer | Meaning | What the tool says |
|---|---|---|
| Beta answers without `inPlaceArchiveMailboxId` | The mailbox has no archive. | Use `-Mailbox Primary`. Console: *This mailbox has no archive*. |
| 403 without `User.Read.All`, no session, or call refused | The archive may exist. | Asks for `User.Read.All`, `-ArchiveMailboxId` or `-LocationsFile`. Console: **Archive mailbox id** and **Look again** on **Where to look**. |

An id typed in the console is kept for that mailbox until sign-out. `Get-MbtMailboxLocation -ArchiveStatus ([ref]$status)` returns `State` (`Known`, `None`, `Unknown`) and `Detail`.

### App-only details

**Certificate lookup:** `-CertificateThumbprint` in `CurrentUser\My`, then `LocalMachine\My` (private key required), or `-CertificatePath` to a `.pfx` loaded in memory only. The public part (`.cer`) is uploaded to the app registration (*Certificates & secrets*). Token scope: `https://graph.microsoft.com/.default`, kept in memory.

| Value | Taken from, in order |
|---|---|
| Tenant | `-TenantId`, else `Auth.AppTenantId`, else `Tenant.TenantId` |
| Application (client) id | `-ClientId`, else `Auth.AppClientId`. Never `Tenant.ClientId`. |
| Certificate | `-CertificateThumbprint` / `-CertificatePath`, else `Auth.CertificateThumbprint` / `Auth.CertificatePath` (with `-AppOnly`) |
| Mailbox | `-UserPrincipalName`: required, never defaulted. The user and mailbox ids of the configuration are not used. |

- A mailbox in the scope is found from its address alone. `-MailboxId` works as with Me.
- In the console, the mailbox address is typed on From.
- `setup\New-MbtAppRegistration.ps1` (in the release) creates the app registration, the certificate and the permissions (`-WhatIf` first): [Setup guide, chapter 4](MailboxTransfer-Setup.md#4-register-the-app-with-the-script).

### Exchange RBAC for Applications

A tenant-wide admin consent gives the application every mailbox. **Exchange RBAC for Applications** gives the same rights on the mailboxes of one management scope only. Run in Exchange Online PowerShell, as a member of Organization Management:

```powershell
# 1. a pointer to the service principal (ids from Entra "Enterprise applications", not "App registrations")
New-ServicePrincipal -AppId <application (client) id> -ObjectId <service principal object id> -DisplayName "Mailbox Transfer"
# 2. the mailboxes it may use: any recipient filter, for instance an attribute you set on them
New-ManagementScope -Name "MbtMailboxes" -RecipientRestrictionFilter "CustomAttribute1 -eq 'MailboxTransfer'"
# 3. one assignment per role (each Exchange role carries a Graph permission)
foreach ($role in 'Application MailboxFolder.ReadWrite', 'Application MailboxItem.Read', 'Application MailboxItem.ImportExport', 'Application Mail.Read') {
    New-ManagementRoleAssignment -App <service principal object id> -Role $role -CustomResourceScope "MbtMailboxes"
}
# 4. check, per mailbox (bypasses the cache): InScope must be True
Test-ServicePrincipalAuthorization -Identity <application id> -Resource projects@contoso.com | Format-Table
```

| Graph application permission | Exchange application role |
|---|---|
| `MailboxFolder.Read.All` / `MailboxFolder.ReadWrite.All` | `Application MailboxFolder.Read` / `Application MailboxFolder.ReadWrite` |
| `MailboxItem.Read.All` / `MailboxItem.ReadWrite.All` | `Application MailboxItem.Read` / `Application MailboxItem.ReadWrite` |
| `MailboxItem.Export.All` | `Application MailboxItem.Export` |
| `MailboxItem.ImportExport.All` | `Application MailboxItem.ImportExport` |
| `Mail.Read` / `Mail.ReadWrite` | `Application Mail.Read` / `Application Mail.ReadWrite` |

> [!CAUTION]
> Scoping holds only if the same permission is **not** also consented tenant-wide in Entra: the effective access is the union of both. For a scoped application, assign the permissions with RBAC and do not grant admin consent to them.

- `User.Read.All` is not an Exchange role. It is an Entra consent that reads every user: leave it out.
- A change takes **30 minutes to 2 hours** to apply. `Test-ServicePrincipalAuthorization` does not wait for it.
- With RBAC only, the token carries **no** `roles` claim for these permissions. The tool says so instead of reporting them missing; Exchange alone decides.
- A mailbox outside the scope answers 403 `ErrorAccessDenied`. The error names `Test-ServicePrincipalAuthorization` and the management scope.
- An address that does not exist answers 404 or 500.

### Exchange Server target

With `-TargetServer`, the target side does not use Microsoft Graph. The tool calls **Exchange Web Services** (`/EWS/Exchange.asmx`, `RequestServerVersion Exchange2013_SP1`) with Windows authentication (Kerberos, else NTLM). The source of a copy still uses Graph.

| What the tool does | EWS operation | Right needed |
|---|---|---|
| Opens the mailbox (checked before any plan) | `GetFolder` of `msgfolderroot` / `archivemsgfolderroot` | Impersonation or Full Access |
| Reads the folder tree | `FindFolder` (deep), `GetFolder` of the well-known folders | same |
| Creates the target folders | `CreateFolder` (`CalendarFolder`, `ContactsFolder`, `TasksFolder` for those classes) | same |
| Adds an item | `UploadItems` (`CreateNew`) with the same FastTransfer stream as Graph | same |
| Looks an uncertain item up | `FindItem` (size, created, modified) | same |

- **Impersonation:** the request carries `ExchangeImpersonation` with the address. Role `ApplicationImpersonation`, limited by a management scope.
- **Full Access:** the folders are opened with `<t:Mailbox>` of the address. `FullAccess` on the mailbox.
- **Errors:** `ErrorImpersonateUserDenied`, `ErrorAccessDenied`, `ErrorQuotaExceeded` stop the job (403). `ErrorServerBusy` waits its `BackOffMilliseconds` and is counted as throttling. `ErrorMessageSizeExceeded` refuses the item (413). An `Error*` code answered for one item means it was not created; an internal error or a timeout may have created it (Unknown, then the automatic check).
- **Never twice:** the journal, the resume and the automatic check work as with Exchange Online. On Exchange Server an item created by `UploadItems` has the import time as created and modified time, which the check uses.
- **Not available:** auxiliary archives (an Exchange Online feature), the Exchange conversion of `.eml` files.

### Exchange Server source

With `-SourceServer`, the source side does not use Microsoft Graph either. The tool calls the same **Exchange Web Services** (`/EWS/Exchange.asmx`) with Windows authentication (Kerberos, else NTLM): the Windows account that runs the tool, or `-SourceCredential`. There is **no app registration and no Microsoft 365 sign-in** for that side. The source and the target are two separate connections: `-SourceServer` and `-TargetServer` may be one server or two, with one account or two.

| What the tool does | EWS operation | Right needed |
|---|---|---|
| Opens the mailbox (checked once, before any plan or read) | `GetFolder` of `msgfolderroot` / `archivemsgfolderroot` | Impersonation or Full Access. No write right. |
| Reads the folder tree, with the count and the size of each folder | `FindFolder` (deep), `GetFolder` | same |
| Lists the items of a folder (inventory, period, rows of the browse) | `FindItem` | same |
| Previews an item (header, text of the body, attachments by name) | `GetItem` | same |
| Reads an item for the store | `ExportItems` (the same FastTransfer stream as Graph's `exportItems`) | same |
| Reads a message for an `.eml` file | `GetItem` with the MIME content | same |

- **Impersonation (default):** `-SourceAccess Impersonation`. The request carries `ExchangeImpersonation` with the address. Role `ApplicationImpersonation`, limited by a management scope that holds the mailboxes to read.
- **Full Access:** `-SourceAccess FullAccess`. `FullAccess` on the mailbox.
- **The same account can read and write.** Reading needs no write right; the role and the scope of chapter 12 of the [Setup guide](MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing) serve both directions.
- **Which account:** without `-SourceCredential`, the account running the tool. To run under another account: `-SourceCredential (Get-Credential)`, `runas /netonly /user:CONTOSO\svc-mailboxtransfer "pwsh ..."`, or a scheduled task under that account (the way for a batch). A password is never written to disk and never goes into a batch file or its CSV.
- **The mailbox** is named by its primary **SMTP address** (`-MailboxId alex@contoso.com`); the Archive is `-Mailbox Archive`, and `-Mailbox All` is the Primary and the Archive. An Exchange Online id (`MBX:...`) is refused.
- **Errors** are named in Exchange words and with the parameters of the source: an account that may not impersonate is told to give `-SourceAccess FullAccess` or the role; an account without FullAccess is told the right it needs; a mailbox without an archive is said to have none.

**What works with an Exchange Server source**

| What | Works | How | Note |
|---|:-:|---|---|
| Export to a store | ✓ | `-Mode Export -SourceServer ... -MailboxId <address>` | The store records the server it was filled from. |
| Export to PST | ✓ | `-Mode Export ... -OutputPst` | `-Mode ExportPst` alone refuses `-SourceServer`: it only converts a store or a PST. |
| Export to EML | ✓ | `-Mode ExportEml -SourceServer ... -EmlSource Live` | Live mailbox only. A store or a PST is read from its own file, without `-SourceServer`. |
| Browse | ✓ | `-Mode Browse -SourceServer ...` | Tree, rows, preview, saved selection. A selection made on the server is exported with `-SourceServer`, and only then. |
| Copy into Exchange Online | ✓ | `-Mode Copy -SourceServer ...`, the usual Microsoft 365 sign-in | Read with EWS, written with Graph. With Me, only into the signed-in account's own mailbox; with the certificate, any mailbox in its scope. This is the only case that signs in to Microsoft 365. |
| Copy into an Exchange Server | ✓ | `-Mode Copy -SourceServer ... -TargetServer ...` | No Microsoft 365 sign-in. The same mailbox on the same server is refused; the same address on another server is allowed. |
| Batch | ✓ | `-MailboxCsv` (export or copy) | No `-SourceCredential`: run the batch under the right account. |
| Period | ✓ | `-ReceivedFrom`, `-ReceivedTo` | Uses the real **received date** the server gives, applied while the items are listed. An item with no received date (a calendar item, a contact, a draft) uses its arrival date. |
| Recoverable Items | ✓ | `-IncludeRecoverableItems` | Read from the server too (`recoverableitemsroot`; `archiverecoverableitemsroot` for the Archive). |
| Archive | ✓ | `-Mailbox Archive` or `All` | The In-Place archive of the mailbox. |
| Auxiliary archive | — | | `-Mailbox AuxArchive` is refused. The operator sees one Archive. |
| `-Mode ExportPst`, `-Mode Status` | — | | Refused with `-SourceServer`. Continue a store with the same `-SourceServer`; `-Mode Status -StorePath` shows the server the store was filled from. |

**Limits**

- **No auxiliary archive.** An auto-expanding archive is an Exchange Online feature; a mailbox of an Exchange Server has a Primary and an Archive.
- **Exchange Online ids and files do not apply:** `-PrimaryMailboxId`, `-ArchiveMailboxId` and `-LocationsFile` are Exchange Online only.
- **`-Mode ExportPst` and `-Mode Status` refuse `-SourceServer`.** The store records the server it was filled from (the address of its EWS and how it was reached, never an account or a password). A run that names another server, or a store that holds Exchange Online mailboxes, is refused so that two sources never end up in one store. To continue, give the same `-SourceServer`; `-ResumeJob` and the same command again read the same server.
- **To and Cc come from display names.** The listing of an Exchange Server gives the names of the recipients, not their addresses: in the browse rows the recipients are counted from those names, and the addresses of recipients can be display names. The preview of one item reads the recipients of that item.
- **A job started with `-SourceCredential` cannot be continued by `-ResumeJob`:** the password is never saved. Run the command again with it.
- **A batch cannot take `-SourceCredential`:** each mailbox is a child process and none is handed a password.
- **The period is the received date the server gives** in the listing of each folder (chapter 2, *Period of an export*). No Microsoft Graph permission is involved.
- **An item the server cannot export** is a failed item of the run; the others are kept, as with Exchange Online.

### To confirm in your tenant

The code cannot tell you these. Test them once.

1. **Which account** may read another user's mailbox with Me: an admin with which role, a FullAccess delegate, or only the owner. The owner always can.
2. Whether `MailboxItem.ImportExport` alone also lets the tool list items and folders. The tool asks for the Read permissions too, so the real minimum may be smaller.
3. Whether your organisation requires an **Exchange role** (mailbox import-export) on top of the Graph permissions.
4. App-only access to mailboxes in a production tenant, archives included.
5. The **quota** of a mailbox or archive: no API used here gives it. The window shows a quota only when a size is known.

# Part C · Formats

<!-- icon: database -->
## 5. The export store

**At a glance**
- **What:** one export is one folder: a SQLite catalog plus append-only packs.
- **Safety:** an item counts as exported only once its bytes are on disk and its row is committed.

```text
D:\store\catalog.db             SQLite (WAL): folders, items, fingerprints, previews, import jobs
D:\store\packs\pack-000001.bin  append-only, about 1 GiB each; an item is never split
D:\store\export.lock            held while the store is open for writing (one process)
```

| Topic | Rule |
|---|---|
| Item layout | One contiguous block in a pack. The catalog keeps pack, offset, length and **SHA-256**. Never one file per item. |
| Durability | Bytes written and flushed, then the row committed. Only then is the item *Exported*. |
| Export states | `Pending → Exported`; `Failed` is retried while `-MaxAttempts` remain. |
| Import states | `Pending → InFlight → Done / Failed / Unknown`. |
| At opening | Packs are cut back to their last committed item. Items with missing bytes return to Pending. In-flight `importItem` rows become **Unknown**. |
| Writers | One. A second gets *The export is already open by another process*. |
| Readers | `-Mode Status` and the console's Open task read while another process writes. |

> [!WARNING]
> The store holds **complete mail**. Protect it like the mailbox.

<!-- icon: file -->
## 6. PST files

**At a glance**
- **What:** the tool's own Unicode PST writer, reader, checker and repair (MS-PST). No Outlook.
- **You get:** split parts that Outlook opens, a manifest to resume, a check with stable codes, a repair that never touches the source.

![A mailbox of 62 GB split into adele.pst and adele-002.pst](images/guide-pst-split-light.png)

### Layout of the files

```text
<store display name>             the IPM subtree: "MailboxTransfer <user>"
  Deleted Items                  the one every PST has, empty
  Primary                        one top folder per location
    Inbox, Drafts, Sent Items, Deleted Items, Outbox, Junk Email, Calendar, Contacts, Tasks, Notes, Journal   (first, in that order)
    other folders by name, with their hierarchy
    Recoverable Items            only with -IncludeRecoverableItems: Deletions, Purges, Versions, DiscoveryHolds below it
  Archive                        main archive and auxiliary archives merged (default)
  Auxiliary archive 1 (xxxxxxxx) only with -SeparateAuxArchives
```

- Names, hierarchy and class (`IPF.Note`, `IPF.Appointment`…) come from the recorded tree. Standard folders are ordinary folders with the right class, since each location has its own Deleted Items.
- Auxiliary archives merge into Archive by **folder entry key** (the same in every mailbox holding the folder). Another key stays separate.

### Split

- Default **51,200 MiB** (`-PstMaxSizeGB 50`, Outlook's default `MaxLargeFileSize`), at least 1 GB. The window offers 50, 20, 10, 5 GB. `-PstMaxSizeMiB` allows less.
- **Items are never cut.** A part closes before the item that would exceed it. A larger item goes **alone** in its own part, which then exceeds the limit (reported).
- Each part keeps its items' folder paths. The first part holds the whole tree, empty folders included.
- Files: `<name>.pst`, `<name>-002.pst`, `<name>-003.pst`…, and `<name>.manifest.json`.

### Reserved Windows device names

**Outlook crashes when it opens a PST named like a Windows device**, although the content is fine. Reserved: `CON`, `PRN`, `AUX`, `NUL`, `CONIN$`, `CONOUT$`, `COM0`–`COM9`, `LPT0`–`LPT9` (also with superscript digits), in any case, **with any extension** (`aux.pst`, `Con.v2.pst`).

| Case | What the tool does |
|---|---|
| A name **you give** that Windows cannot create (device name, forbidden character, trailing dot or space) | Refused **before any work**, with a safe name (`aux.pst` → `aux_.pst`). Applies to `-OutputPst`, `-Destination`, `-SaveSelection`, the store folder, and the To page. |
| A name the tool **derives** from the store's user | Made safe and reported: `aux` → `aux_`; other characters → `_`. Auxiliary archives alone: `<user>-AuxArchive<n>.pst`. |
| An existing file with such a name | `CheckPst` reports `FILE-RESERVED-NAME` (warning, exit 2) with the name to use. Rename it; the content is fine. |

### Manifest and resume

`<name>.manifest.json` is rewritten after each part. It holds `Complete`, the options, the locations, the folders, the items that failed, and the **parts**: file, bytes, item and folder counts, `Oversize`, `Checked`, `CheckErrors`, `Verified`, and per item its store key, folder, length and SHA-256.

Run the same command after an interruption:

- Finished parts are verified (file, manifest size, header, check result) and kept; their items are not written again.
- An unfinished part, a part that fails verification, and every part after it, are rewritten.
- Other options (part size, merge) are refused unless `-Force`, which restarts from zero. It deletes only the parts the manifest lists, never a look-alike (`Archive-2019.pst`).
- `<name>.pstexport.lock` stops two runs on one destination.
- Unless `-SkipCheck`, each part is checked before the next starts. A part with errors is flagged (`Verified = false`, exit 1) and rewritten next run.

### The check

`CheckPst` reports only. Exit codes: **0 clean, 2 warnings (or stopped), 1 errors**.

- **Verified:** header and CRCs; allocation maps against every block and page; block and node B-trees; every block; reference counts; orphan blocks; data and subnode trees; heaps; tables; the store; the name-to-id map; the folder tree and counts; the messages; the file name.
- **Codes** are stable, for example `MSG-NOT-LISTED`, `FOLDER-PARENT-MISMATCH`, `DANGLING-ROW`, `CONTENTS-CELL`, `MSG-SIZE-COMPUTED`, `FILE-RESERVED-NAME`.
- **Severity:** *error*, *warning*, or *information*. Information covers rules only an old scan tool wants; it never changes the exit code.

### The repair

`RepairPst` writes a **new** file from a tolerant read of the damaged one.

- The source is never changed. The destination must not exist (unless `-Force`).
- The new file appears only when complete.
- Every level rewrites the whole content and recomputes counts, sizes, the header and the allocation maps.

![Recompute, Rebuild, Salvage](images/guide-repair-levels-light.png)

| Level | Folders and messages come from | Also fixes | Does not fix |
|---|---|---|---|
| `Recompute` | the folder and message tables (trusted) | counters, sizes, header, maps; drops a row with no node | a message or folder no table lists; B-tree or header damage |
| `Rebuild` | the nodes and their parents | unlisted messages and folders, wrong parents, loops, name-map damage | B-tree or header damage |
| `Salvage` | a scan of the file for valid blocks and leaf pages | the header, B-trees, unreadable root pages, a cut-off file | a node whose leaf page is lost; damage beyond one wrong byte per block |
| `Automatic` (default) | the level the check recommends | escalates when a level cannot walk the file | — |

- `Recompute` keeps a damaged message as far as it decodes and reports a dropped row.
- An orphan folder or message goes under **Recovered items** (`Lost folder 0x…` or `Unassigned`).
- A value is all or nothing, unless `-KeepDamagedAttachments`: the attachment is zero-filled and renamed *name (damaged).ext*.
- Results count **kept**, **partly recovered**, **lost**.
- A repaired file keeps every readable property. It does not carry: folder properties other than name and class, rules, views (associated items are kept), search folders, a PST password.

### A folder of PST files

`CheckPst` and `RepairPst` take a folder, subfolders included: one command, one report. In the console: **Check and repair a PST**, then **A folder of PST files** ([User guide, 6.4](MailboxTransfer-UserGuide.md#64-a-whole-folder-of-pst-files)).

```powershell
.\Invoke-MailboxTransfer.ps1 -Mode CheckPst -Path \\files\pst -TempPath D:\Reports
.\Invoke-MailboxTransfer.ps1 -Mode RepairPst -Path \\files\pst -Destination \\files\pst-repaired -TempPath D:\Reports
```

| State in `pst-check.csv` | Meaning |
|---|---|
| `Clean` | Ready to import. |
| `Damaged` | To repair; `RepairLevel` is the level the check recommends. |
| `InUse` | Open in another program, Outlook for instance. Close it, then check again. |
| `OldFormat` | ANSI format (Outlook 97 to 2002): move its content into a new file in Outlook. |
| `Unreadable` | The file cannot be opened: look at the rights and the disk. |

- **One line per file**, written as soon as the file is done: path, size, date, errors, warnings, detail.
- **Run again:** a file already in the report with the same size and date is not read again, unless `-NoResume`.
- **Repair:** only the damaged files are written, with the same name and subfolder below `-Destination`, which must be outside `-Path`. `pst-repair.csv`, in `-Destination`, adds the state of the copy: `Repaired`, `ErrorsRemain`, `NotRepaired`. A copy that this report lists is not written again; any other file that is already there is never replaced (`NotRepaired`). Both reports are separated the way the Excel of the user expects it (the list separator of Windows): read them with `Import-Csv -UseCulture`.
- **Functions:** `Measure-MbtPstFolder` (counts the files, opens none), `Test-MbtPstFolder`, `Repair-MbtPstFolder`.

### What a PST keeps, drops and recomputes

| | What |
|---|---|
| Kept | Every message property, recipients, attachments, embedded messages at any depth, with their types; named properties by GUID and id or name. |
| Converted | String8 values return as Unicode (same text): a PST has no string8 type. |
| Not stored | Exchange identifiers (folder id, change number…). |
| Recomputed by the PST | Parent and entry ids, `PidTagMessageSize`, `PidTagAttachSize`, `PidTagHasAttachments`. |

### Preview and copy from a PST

- **Preview** (`Get-MbtPstPreview`, the console's reading pane): header (subject, sender, To/Cc/Bcc, dates, class, size), text body (`PR_BODY`, else from HTML, else RTF; `-BodyChars` 20,000), the HTML, attachment names, types, sizes. Read only; attachments are never loaded.
- **Copy** (`-Mode ExportPst -PstPath <pst> -OutputPst <file or folder>`, `Copy-MbtPst`, console **Export my ticks to a PST**): chosen folders and messages of a PST, or its parts, into new PST files. Same names, hierarchy, classes; split at `-PstMaxSizeGB`; each file checked unless `-SkipCheck`.
- Folders as for an import (`-IncludeFolder`, `-ExcludeFolder`, `-FolderFile`). Single messages by node id: `-IncludeItemFile` (module: `-ItemNid`); alone, only those are copied. Associated items and search folders are not copied.
- **No resume:** a stopped or failed copy leaves no file. The destination is never overwritten; `-Force` deletes an earlier copy's files. Exit codes: chapter 11.

### PST limits

- Unicode PST only: no ANSI, no password, no encryption when writing.
- A PST is rewritten, never patched in place: the disk must hold both files. A repair asks for the size of the file and 1 GB more before it starts.
- A single value: 4 GiB less one byte.
- Memory does not depend on item size (a value above 64 KiB stays a source).
- Real damage can differ from what the repair expects. `Salvage` also reads the free space of the file: it can bring back old versions of a message. Keep the original, and look at the result before you use it.

<!-- icon: upload -->
## 7. Import, batches and copies

**At a glance**
- **What:** how folders are recreated, how each item is tracked, what Exchange keeps, and how batches and copies run.
- **Rule:** create only. A second run creates nothing new.

![The import: check, folders, send, check the uncertain items, final check](images/console-run-import-light.png)

### Folders

- The source tree is recreated **below `-TargetRoot`**, with its container classes (`IPF.Note` if the service refuses one).
- A folder is found by name under its parent. It is **never renamed, deleted or merged by accident**.
- A PST's Inbox, Sent Items… are ordinary subfolders of the target root. `-MergeWellKnown` merges them into the real ones: by entry id, then by name (English, French, German, Spanish, Italian, Dutch, Portuguese), then by class.
- Search folders and folder-associated items (rules, views) are not imported. A `/` in a folder name becomes `_`.

**Deleted items.** A `Recoverable Items` folder of the source is not recreated under that name. Its folders go to `Restored deleted items/<name>` (below `-TargetRoot`), because Exchange refuses an import into Recoverable Items. A `-MappingFile` entry for `Recoverable Items` wins. The plan and the console say so first. Items come back as ordinary items.

<details><summary>Some folders only (-IncludeFolder, -ExcludeFolder, -FolderFile)</summary>

- Paths are below the top folder (`Inbox`, `Inbox/Projects`). A path takes the folder and its subfolders.
- `*` and `?` are wildcards; a backtick makes one literal. An exclusion wins: `Inbox` minus `Inbox/*` is the Inbox alone.
- `-FolderFile`: one `+path` or `-path` per line.
- A pattern that matches nothing is reported. A run that chooses no folder stops before creating anything. Parents of a chosen folder are created empty.
- The plan and the job use the same choice. The console writes it from the ticks of From.

</details>

### Journal and item states

- **Store imports** use the store's import jobs.
- **PST imports** use a journal, `<TempPath>\pstimport.db`: one row per message, unique on (job, file, node, fingerprint).
- The fingerprint is a SHA-256 of the file identity, node id, data block ids, identifying properties and size. An unchanged message is never added twice; a changed one is a new item.

| State | Meaning |
|---|---|
| `Pending` | To do. |
| `InFlight` | Sent, no answer yet. |
| `Done` | Created. Target item id and SHA-256 of what was sent are recorded. |
| `Failed` | Nothing created. Retried by the next run while `-MaxAttempts` remain. |
| `Refused` | Cannot be imported **for good**. Not retried; listed with the reason. |
| `Unknown` | The item may exist (chapter 2). |
| `Present` | PST only. In the mailbox already, from an earlier job: not sent. |

- **Refused** means a bad block, a message not expressible, HTTP 400, 413, 415 or 422, or nothing created on every attempt allowed.
- The job is **complete** when every row is Done, Present or Refused. With Refused rows: exit 1, `refused-items`, nothing to rerun; the list is `<TempPath>\<JobName>-not-imported.csv`.
- The end of an import reports **this run** and the **whole job**.

<details><summary>Journal rules</summary>

- **Same options.** The journal records `-TargetRoot`, `-MappingFile`, `-MergeWellKnown`, `-PerFileSubfolder`. Other options are refused: use the same, or another `-JobName`. Other folders of the same PST are allowed.
- A folder that cannot be created leaves its items Failed (exit 2); the next run retries.
- An unreadable 2xx answer of `importItem` means the item exists: Unknown, never resent.
- One process per journal (lock file beside `pstimport.db`). Rows use `synchronous=FULL`: a power cut loses no state.
- A PST is identified by path, size, date and a content tag. When a file changed between two runs of a job (Outlook opened it), only its messages that were not sent yet are sent.
- The items of a PST are listed once. A run that continues reads only what is left, and a file that is finished is not read again.

</details>

### Damaged PST files

- Each PST is checked first. A **damaged** file is repaired into a copy in `<TempPath>\pstimport-work`, and the copy is imported. The file itself is never changed. The copy is deleted once every item of the file is settled.
- **Level:** the repair begins at `-RepairLevel` and goes deeper by itself when that level cannot read the file. `-KeepDamagedAttachments` as for `RepairPst`.
- **Disk space:** the copy needs the size of the file and 1 GB more. Without it the file is left out for this run, and the next one tries again.
- **Messages lost:** a message that could not be read (`Lost`), or only in part (`Partial`: imported without that part), is counted and listed, and the job ends with `damaged-items` (exit 1).
- A file that cannot be repaired, open in another program, in the old format or not readable is **left out**, with its reason; the other files are imported. When no file can be read, the run stops with the reasons.
- With files left out, the job ends with `files-in-use` (exit 2: close them, run again) or `refused-files` (exit 1). `<TempPath>\<JobName>-not-imported.csv` lists them first.
- With `-NoRepair`, every damaged file is left out.
- `-NoCheck` skips the check. Unreadable messages are then refused one by one.
- **A file that cannot be reached any more** (a share that is away) stops the run and refuses nothing: the next run goes on.

### PST files imported before

The **register** remembers, for each mailbox, what each PST gave it. It works for every job that uses the same register folder.

| Case | What happens |
|---|---|
| The same PST again, renamed or moved, in another job | It is neither checked nor read. The report says when it was imported, by which job and computer. |
| The same PST with new messages, or with other folders chosen | Only the messages this PST has not given yet are sent; the others are `Present`. |
| A PST another job is importing into the same mailbox now | Left out (`files-in-use`): run again once that job has ended. |
| The same message in two different PST files | Sent twice and counted (`duplicates`). With `-SkipDuplicates`: sent once. |
| Messages deleted from the mailbox since | `-ImportAgain` sends them again. |

- **Several computers:** give all of them the same folder on a share, for instance `-RegisterPath \\files\mbt\register`. Every account that imports needs to write there.
- **A PST is recognised** by the identity Outlook wrote in it, not by its name. **A message** by its class, subject, dates, message id and attachment sizes.
- The register says what was sent, not what is in the mailbox today. An item without any identity (some contacts or notes) is not compared between two PST files.
- `<register>\<mailbox id>\` holds two small files per PST: its state (path, folder, job, computer, counts) and the fingerprints of the messages. No subject, address or content.
- If the register cannot be written, the import does not start. If it fails during a run, the import goes on, and the next run writes what is missing.

### A mailbox that is full

| Reason | When | Then |
|---|---|---|
| `mailbox-full` | Exchange answers that the mailbox or archive is full. | Nothing is refused: what is left stays Pending. Exit 2. Make room, then run the same command again. |
| `archive-limit` | An archive of Exchange Online holds 95 GB (`-ArchiveStopGB`), Recoverable Items included. | The same. An archive that expands by itself gets its room from Exchange, which can take 30 days. |

- Exchange starts to expand an archive at 90 GB. Until it has done so, an archive that reaches its quota refuses everything: the limit stops the import before.
- `-ArchiveStopGB 0` takes the limit away, for an archive that has its room already. In an import list, the column `ArchiveStopGB` gives a line its own value.
- An import of less than 1 GB is not measured.
- When Exchange has moved a folder to an auxiliary archive, the import follows it there.

### FastTransfer import rules

`importItem` takes a FastTransfer stream, the format Microsoft uses to move one item. It accepts a stream **this tool built**, if it has the shape of an export. One construction, `FxImportStream`, serves PST and EML imports. It **decodes its own stream again** and compares recipients, attachments and embedded messages with the message before sending.

| Rule | Without it |
|---|---|
| Graph envelope: record type 1 (8 bytes), then data records type 2 (31,680 bytes) | A bare stream: 400 `ErrorUploadItemsCorruptedData` |
| `FXDelProp(PidTagMessageRecipients)` before the recipients and `FXDelProp(PidTagMessageAttachments)` before the attachments of the top message | The item is created **without** them, silently |
| `PidTagRowid` first in every recipient | 500 `ErrorInternalServerError`, nothing created |
| An embedded message starts with `PidTagMid`; its attachment lacks the empty `PidTagAttachDataObject` | 500 `ErrorInternalServerError`, nothing created |

Unicode strings are accepted. Exchange adds recipient record keys, entry ids and object types.

### What Exchange keeps, changes and drops

| | Properties |
|---|---|
| **Kept exactly** | Subject, bodies, class, sender and sent-representing fields, `ClientSubmitTime`, **`MessageDeliveryTime`**, flags, importance, sensitivity, categories, follow-up flag, every recipient, every attachment (name, type, inline flags, bytes), embedded messages (two levels), extended properties, custom headers, appointment and contact fields |
| **Changed** | Creation and last-modification times (import time), folder name property, `PidTagAttachSize`, change tracking and search keys, indexing, classification and calendar-assistant properties |
| **Dropped** | What a PST computes and Exchange does not store: `DisplayTo`, `DisplayCc`, `DisplayBcc`, `MessageSize`, `MessageStatus`, the empty object marker of an embedded message |
| **Added** | Recipient record key, entry id and object type, `PidTagMid` of embedded messages |

Imported items show the import date as **created** date. The original **received** date is kept.

### A list of imports (batch)

`-Mode Import`, `ImportPst` or `ImportEml` with `-MailboxCsv <file>`: one ordinary import job per line, in a child process, up to `-ParallelMailboxes` (1 to 4) at a time. Step by step, in the console and on the command line: [User guide, 9.7](MailboxTransfer-UserGuide.md#97-many-mailboxes).

- Each line is an ordinary job (folder, events, `status.json`, `report.html`, `request.json`). The batch lives in `batches\<name>\` (chapter 9).
- The same command, or `-ResumeBatch <name>` with the same `-Mode`, skips complete lines and continues the others.

| Column | Required | Meaning |
|---|:-:|---|
| `Mailbox` | ✓ | Target address. |
| `Source` | ✓ | Relative to the CSV folder. `Import`: a folder with `catalog.db`. `ImportPst`: a `.pst` or a folder with one. `ImportEml`: a folder with an `.eml` below it, or one `.eml`. |
| `Location` | | `Primary` or `Archive`. Empty: `-Mailbox`. |
| `TargetRoot` | | Empty: `-TargetRoot`. Required for `ImportEml`, and for `ImportPst` unless `-MergeWellKnown`. |
| `SourceMailbox` | | `Import` only: `Primary` or `Archive` of the store. Empty: `-SourceMailbox`. |
| `ArchiveStopGB` | | `Import` and `ImportPst` into an archive of Exchange Online: the size limit of this line; 0 = none. Empty: `-ArchiveStopGB`. |
| `Notes` | | Free text. |

<details><summary>File checks, child command, keys, order, safety, end of a line</summary>

**File checks** (`Read-MbtImportBatchCsv`). Headers not case sensitive; comma or semicolon; UTF-8, UTF-16 or the code page of Windows; any other column is a problem. Every problem is printed with its line; nothing starts while one remains. Checked: address, `Location`, `Source`, `TargetRoot` (no empty folder name), `SourceMailbox` (Import only), duplicates (not case sensitive), and with Me a `Mailbox` that is not the signed-in account.

**Child command.** `-Mode <mode> -UserPrincipalName <target> -Mailbox <Location> <-StorePath | -PstPath | -EmlPath> <Source> [-TargetRoot <root>] [-SourceMailbox <kind>] -NoPrompt -EventsFile -StopFile -JobId -BatchId`, plus:

- `Import`: `-Folder`, `-MappingFile`, `-ReconcileDelaySeconds`, `-ReconcileRounds`, `-NoAutoReconcile`.
- `ImportPst`: the same without `-Folder`, plus `-MergeWellKnown`, `-PerFileSubfolder`, `-NoCheck`, `-Repair`, `-NoRepair`, `-RepairLevel`, `-KeepDamagedAttachments`, `-RegisterPath`, `-ImportAgain`, `-SkipDuplicates`.
- `Import`, `ImportPst`: `-ArchiveStopGB`.
- `ImportEml`: `-MimeConversion`, `-Unread`, `-NoResume`.
- All: `-Concurrency`, `-MaxAttempts`, `-RetryWaitSeconds`, `-IntervalSeconds`, `-ConfigPath`, the certificate sign-in.
- `-UserPrincipalName` is the signed-in account (Me) or the target (certificate).
- Refused on a batch (they belong to one import): `-StorePath`, `-PstPath`, `-EmlPath`, `-JobName`, `-IncludeFolder`, `-ExcludeFolder`, `-FolderFile`.

**Never twice.** A line's key: 12 hex digits of the SHA-256 of the lower-cased address, `Location`, source path, folder and source mailbox.

- Store: `-JobName import-<key>` (journal in the store). PST: `-TempPath <work folder>\imports\<key>` (`pstimport.db`, `pstimport-work`; outside `jobs`, so retention never removes them). EML: `import-state.jsonl` beside the files, keyed by mailbox and folder.
- The same line in another batch finds the same journal. A single command with another `-JobName` or `-TempPath` is another journal; for a PST, the register still knows what was imported.

**Order.** A running line holds its target (`address|Location`) and its source; a line that needs either waits, and the next free line starts. One target's lines run in turn; different mailboxes run side by side. Above one at a time, a child uses `-Concurrency 2` unless given (the service allows 4 per mailbox).

**Safety.** Create only. `-WhatIf` plans the whole batch (file, sources, each target with its source and folder; counts come from a single import with `-WhatIf`). No confirmation is asked on the command line; the list printed first names the mailboxes to be written, and `batch.json` keeps the lines.

**Sign-in.** Me writes into its own mailbox only; others need `-AppOnly`. The command signs in once. A line that needs a sign-in ends `signin-required` and the batch goes on; after three in a row with Me, no other line starts.

**End of a line** (its job's exit code): 0 complete; 2 not complete; 3 uncertain (looked up first next run, or `-Mode Status -Unknown -Check`); 1 failed (error, `refused-items`, `refused-files` or `damaged-items`). The next run tries a failed line again, except `refused-items` and `damaged-items`: that line is finished, and another run changes nothing (to import another copy of a damaged PST, make a new list). When nothing else is left the batch is finished, exit code 1. A line that waits for room or for a PST in use says so. Counts: **imported** (`done`), **refused for good** (`refused`, PST), **failed**, **uncertain** (`unknown`).

</details>

Batch exit codes: 0 every line complete; 1 the file has problems, or a line failed; 2 not complete.

### A copy: one mailbox location into another

`-Mode Copy` chains an export into a store and the import of that store into another mailbox: **one command, one process, one events file, one report, one exit code**.

- Nothing streams from one mailbox to the other. The store stays on disk: the resume point and the proof of what was read. It can be imported again or opened (*Open* task).
- Source and target must not be **the same mailbox location**. Checked before sign-in (addresses) and right after it (ids).

| Side | Given as | Parameters |
|---|---|---|
| Source | as for an export | `-UserPrincipalName`, `-Mailbox Primary|Archive|All`, `-MailboxId`, `-Folder` or `-SelectionFile`, `-ReceivedFrom`/`-ReceivedTo`, `-IncludeRecoverableItems`. From an Exchange Server: `-SourceServer`, `-MailboxId <SMTP address>`, `-SourceAccess`, `-SourceCredential` |
| Target | as for an import | `-TargetMailbox` (default `Primary`), `-TargetMailboxId`, `-TargetRoot`, `-MappingFile` |
| Both places | `-Mailbox All`, or a selection of Primary and Archive | `-TargetLayout`, `-TargetArchiveRoot`, `-TargetArchiveMailboxId` |

`-SourceMailbox` is refused (use `-Mailbox`). `-TargetRoot` empty: the source's folder names. `-TargetMailboxId` empty: your own mailbox.

**Sign-in rules** (checked before anything is read):

| Sign-in | Reads | Writes into |
|---|---|---|
| Me (default) | Its own mailbox, or another by `-MailboxId <address>` with FullAccess | Its own mailbox only |
| Certificate (`-AppOnly`, `-CertificateThumbprint`) | Every mailbox in the application's scope | Every mailbox in the scope |

- With Me, another `-TargetMailboxId` is refused up front; the service would refuse the write only after the whole source was read.
- With the certificate, `-TargetMailboxId` is **required**; `-UserPrincipalName` or `-MailboxId` is the mailbox read.
- The target is resolved and its tree read right after sign-in: an unreachable target is refused **before the source is read**.

**An Exchange Server as the source** (`-SourceServer`). The source is read with EWS by a Windows account (chapter 4, *Exchange Server source*); the target is any of the two kinds.

| Target | Sign-in | Note |
|---|---|---|
| Exchange Online (the migration case) | The usual one, for the target only: Me writes into its own mailbox, the certificate into any mailbox of its scope. `-UserPrincipalName` is the signed-in account (Me), or the target mailbox with `-AppOnly` (with `-TargetMailboxId`). | The same address in Exchange Server and in Exchange Online are two mailboxes: a copy between them is the point. |
| An Exchange Server (`-TargetServer`) | None for Microsoft 365. `-TargetMailboxId` names the target by its address. | The same server and the same mailbox location are refused; the same address on another server is allowed. |

- The mailbox to read is named by `-MailboxId <SMTP address>`, never assumed from the Microsoft 365 configuration. `-Mailbox All` reads the Primary and the Archive; the copy store records the server it was read from.
- The banner and the plan name the server and the account of each side: `Exchange Server mail.contoso.com (Impersonation, as CONTOSO\svc-mailboxtransfer)`.

<details><summary>Both places: parts, layout, folders</summary>

- The source is read **once, into one store**, then imported **once per part**: Primary, then Archive. A part is one source place into one target place, below one folder.
- `-TargetLayout`: `Mirror` (default; Primary → Primary, Archive → Archive), `Primary` or `Archive` (both into that place). `-TargetMailbox` is refused here.
- `-TargetRoot` is the Primary part's folder. `-TargetArchiveRoot` is the Archive part's: left out, `-TargetRoot` too; empty, the source names.
- `-TargetMailboxId` is the target Primary. `-TargetArchiveMailboxId` is its Archive (an id). With an address, Graph looks it up (`User.Read.All`); without that, the target is refused with a sentence that says so.
- A target without an archive takes `-TargetLayout Primary`. A part that would write into the place it reads is refused before anything is read.
- Each part has its **own import job** (with `-JobName`: `<name>-primary`, `<name>-archive`). The second starts only when the first is complete.
- Console: To asks *Where does each part go?* (**Mirror** when the target has an archive).

</details>

<details><summary>The copy store and the plan</summary>

**Store.** `-StorePath`, default `<work folder>\stores\copy-<source>-<location>-<8 digits>` (`-WorkFolder`, default `%LOCALAPPDATA%\MailboxTransfer`).

- The 8 digits come from what is read: the selection **by what it chooses** (not its counts), folder, period, Recoverable Items. Another choice never lands here.
- The store records that key (`copy.key`). It **refuses** another copy's store, or a `-Mode Export` store.
- One source copied into two targets shares one store: the second finds the first part complete.

**Plan (`-WhatIf`).** Only the sign-in and the trees are read; no store is created. One block: **read** (source, items, size), **keep** (store), **write** (target, folder; folders created, items only added), **time** (about 1.3 GiB/h per target, dominated by the import; *at least* when a size is missing or with a period), and the sign-in. With a period, numbers are maximums.

</details>

<details><summary>Steps, counts and continue</summary>

**Steps** (events, console, report), all in one `plan` event: `tree`, `list`, `download`, `verify` (export), then `check`, `folders`, `send`, `reconcile`, `final` (import).

- Both places: the import steps twice; the second set is `check-2` … `final-2`, titles ending `(Primary part)` / `(Archive part)`. The Archive folders are `object` events of `send-2`.
- `status.json`: `task: mailcopy`, `mode: Copy`; `index` and `of` count the 14 steps.

**Counts** cover both parts: `exported` (read), `done` (in the target), `failed` (export and import), `unknown`, `pending`, `total`, `foldersCreated`, `bytes`; and `kept` / `outsidePeriod` / `withoutDate` with a period.

**Continue.** The same command again continues where it stopped, in either part.

- A **complete** export part is recorded (`copy.export`) and not redone. `-Force` reads the source again; only what changed or arrived is imported.
- The import part is the job `copy-<12 digits>` (SHA-256 of the lower-cased target, its location, the store, the folder, the source location). The same copy from any command or batch **finds the same journal**.
- Items left by the export part (failed, deferred) **do not stop** the import of what was read: exit 2, and the next run does the rest.
- A stop (Ctrl+C, `-StopFile`, Pause) saves the running part and starts no other.

</details>

Copy exit codes (whole job): 0 complete; 1 an error, or a refused request (nothing read); 2 not complete, nothing lost; 3 uncertain items in the import (settle with `-Mode Status -Unknown -Check`, then run again).

### A list of copies (batch)

`-Mode Copy -MailboxCsv <file>`: one copy job per line, in a child process, up to `-ParallelMailboxes` (1 to 4) at a time. Batch folder as for imports (`batch.json` with `mode: Copy`). Continue with the same command or `-ResumeBatch <name> -Mode Copy`. Step by step: [User guide, 9.7](MailboxTransfer-UserGuide.md#97-many-mailboxes).

| Column | Required | Meaning (empty value) |
|---|:-:|---|
| `SourceAddress` | ✓ | Mailbox read. |
| `SourceLocation` | | `Primary`, `Archive` or `All` (`-Mailbox`). |
| `TargetAddress` | ✓ | Mailbox written. |
| `TargetLocation` | | `Primary` or `Archive` (`-TargetMailbox`). Empty on a line of `All`. |
| `TargetLayout` | | Line of `All`: `Mirror`, `Primary`, `Archive` (`-TargetLayout`, else `Mirror`). |
| `TargetRoot` | | Target folder (`-TargetRoot`). |
| `TargetArchiveRoot` | | Line of `All`: Archive part's folder (`-TargetArchiveRoot`, else `TargetRoot`). |
| `SelectionFile` | | One location, or Primary and Archive. Relative to the CSV folder. |
| `Notes` | | Free text. |

<details><summary>Copy batch: checks, order, store, child command</summary>

- Format as for imports. Checked first (`Read-MbtCopyBatchCsv`): addresses, locations, a selection missing, of several locations or contradicting `SourceLocation`, **a source that is the target**, duplicates; with Me, a target that is not the account, or another mailbox's archive.
- A running line holds its target **and** source location; a line that shares either waits.
- Store: `<-StorePath or <work folder>\stores\<batch>>\copy-<source>-<location>-<8 digits>`: a source copied into two targets is read once.
- Child, Me: `-Mode Copy -UserPrincipalName <signed-in account> [-MailboxId <source>] -Mailbox <SourceLocation> -TargetMailbox <TargetLocation> [-TargetRoot <root>] -StorePath <store>`. Certificate: `-UserPrincipalName <source> -TargetMailboxId <target> ...`. A selection replaces `-MailboxId` and `-Mailbox`.
- Passed on: `-Folder`, `-ReceivedFrom`, `-ReceivedTo`, `-IncludeRecoverableItems`, `-MappingFile`, `-Force`, `-NoAutoReconcile`, tuning.
- **Exchange Server source:** `-SourceServer` and `-SourceAccess` are given to every line (never a password: `-SourceCredential` is refused in a batch; run the batch under the account that may read, as a scheduled task or with `runas`). `SourceAddress` is the SMTP address of the mailbox on the Exchange Server; the child command is `-Mode Copy -SourceServer <server> -MailboxId <SourceAddress> -Mailbox <SourceLocation> ...`. With a target in Exchange Online, `TargetAddress` must be the signed-in account (Me), or any mailbox in the scope (`-AppOnly`). With `-TargetServer` too, nothing is signed in to in Microsoft 365. The account is checked on the first line that is not complete, before any child starts.
- Counts: **read** (`exported`), **copied** (`done`), **failed**, **uncertain**.

</details>

<!-- icon: mail -->
## 8. EML files

**At a glance**
- **What:** `.eml` files from and to any location, with the tool's own MIME code.
- **Export** from the live mailbox, a store or a PST. **Import** through the same pipeline as a PST.

### Export

- `-EmlSource`: `Live`, `Store` or `Pst`. Default: `Pst` with `-PstPath`, `Store` with `-StorePath`, else `Live`. `Pst` needs exactly one `-PstPath`.
- One directory per folder, one `.eml` per message: `yyyyMMdd-HHmmss Subject [id hash].eml` (received, UTC). Names are made safe (characters, device names, trailing dots; whole path under 240 characters).
- `manifest.jsonl`: one line per message (`State` Exported, Skipped or Failed; id, folder, file, subject, class, size, SHA-256, received, read state, reason, notes).
- Resumable: an exported message whose file is in place is not read again. `Failed` is retried. `-NoResume` turns this off.
- Non-messages (appointments, contacts, tasks, notes) are reported, not exported. No `.ics` or `.vcf` conversion.

| Source | How |
|---|---|
| Live (`Mail.Read`) | `GET /users/{mailbox}/messages/{id}/$value`, up to 4 workers. A period is possible. |
| Auxiliary archive | Not reachable by the Mail API. Export it to a store or PST first, then to EML from there. |
| Store or PST | The tool's MAPI-to-MIME conversion (below). |

<details><summary>MAPI-to-MIME conversion (store or PST)</summary>

- Headers from `PR_TRANSPORT_MESSAGE_HEADERS` when present, kept line for line (`-NoTransportHeaders` turns this off). Missing headers are built from the properties.
- Bodies in plain text, HTML, or the HTML of an RTF body.
- Structure: `mixed(alternative(plain, related(html, inline images)), attachments)`.
- Embedded messages as `message/rfc822`. Names with RFC 2047 and RFC 2231.
- Not exported, but noted: OLE attachments and attachments by reference.
- A meeting request's `text/calendar` alternative is not built.

</details>

### Import

`.eml` → parser → MAPI model → FastTransfer stream → `importItem`. The same pipeline as the PST import; it works for every location.

| Topic | Rule |
|---|---|
| Folders | Found by name, or created below `-TargetRoot`. `-IncludeFolder` / `-ExcludeFolder` as in chapter 7. |
| Items | `IPM.Note`, **not drafts**, **read** by default (`-Unread` to change). |
| Sent time | `PR_CLIENT_SUBMIT_TIME` = the `Date` header. |
| Received time | The manifest, else `X-MailboxTransfer-Received`, else the topmost `Received`, else `Date`. |
| Headers | The whole header block is kept in the message's Internet headers. |
| Parser | Tolerant: bare LF, missing boundaries, 8-bit headers, unknown charsets, damaged base64 or quoted-printable. Repairs are noted on the item. |
| Resume | `import-state.jsonl`. `InFlight` is written before the request leaves. |
| Failure before the request | Folder, session, conversion: `Failed`, retried. |
| Failure after it | Timeout, 5xx, unreadable answer, a run stopped or killed in the request: `Unknown`. |

Unknown `.eml` files are reported by every later run until settled: `Resolve-MbtEmlUnknown` (`-As Imported` when the item is in the mailbox, `-As NotImported` to send it again), or `-Mode ImportEml -ResolveEml Imported|NotImported` (`-EmlFile` for some files; no sign-in, nothing sent).

**`-MimeConversion Exchange`** (off by default) lets Exchange convert MIME to MAPI:

1. The `.eml` is posted as a draft.
2. `exportItems` returns Exchange's own stream.
3. The tool patches the draft and read flags and the delivery time.
4. It deletes **its own draft**.
5. It imports the stream.

It needs `Mail.ReadWrite` and works for the primary and the main archive only.

### Fidelity against Exchange's own MIME

The same message, read two ways: MIME built from an `exportItems` stream, against `GET …/$value`.

| Point | Exchange `$value` | This tool |
|---|---|---|
| From, To, Cc, Bcc, Subject, Date, Message-ID, In-Reply-To, References, Reply-To, Importance, Sensitivity | present | same values |
| Received, DKIM, X-MS-Exchange-* | partly regenerated | the original block when it exists (more complete) |
| `X-MailboxTransfer-Received` | — | added when there is no Received header |
| Thread-Topic, Thread-Index | built | built from the properties |
| Plain text body | exact text, long lines re-wrapped | stored text as is |
| HTML body | re-serialised | stored HTML as is |
| Text alternative of an HTML-only message | built | built (not the same text) |
| Attachments, inline images, embedded messages | same bytes | same bytes |
| `text/calendar` of a meeting request | built | **not built** |

- After an import (own conversion), against the source: text bodies, attachments, structure, From, To, Cc, Subject, Date, Message-ID and received time match. Non-MAPI headers are kept, but `$value` does not return them.
- The Exchange conversion is more faithful (every header, the exact tree), with the limits above.

# Part D · Operate

<!-- icon: clock -->
## 9. Events, status and the job folder

**At a glance**
- **What:** the files a job writes, where they live, and the pages that list them.
- **Contract:** the console reads `events.jsonl` and `status.json` and stops a job with a stop file. Field by field: the [events contract](MailboxTransfer-Events.md).

### The console contract

| Parameter | Effect |
|---|---|
| `-EventsFile <path>` | One JSON object per line (UTF-8, no BOM, flushed per line). Its folder is the job folder. |
| `-StopFile <path>` | When the file exists, the job stops like Ctrl+C: **exit 2**, next `continue`, reason `stopped`. |
| `-KeepAwake` | Windows does not sleep by idle while the script runs. |
| `-NoPrompt` | Silent sign-in only. No valid token: exit 2, error `signin-required`. |

- `status.json`, beside the events file, feeds the **Continue a job** list.
- The stop file is checked at start, then every second; requests in flight finish and the state is saved.
- `-KeepAwake` cannot stop a closed lid, a chosen Sleep or a restart.
- Event kinds: `plan`, `step`, `object`, `item`, `wait`, `rate`, `warn`, `decision`, `error`, `result`, `slept`, `info`.
- **Period:** written in `plan` and `status.json` (`period`: `from`, `to` in UTC, `text`). The report shows it in its header with three tiles (**Items kept**, **Outside the period**, **Kept without a date**); the page of all jobs adds *(N outside the period)*.

### Where the files are

| Path | Holds |
|---|---|
| `<work folder>\jobs\<date>-<task>-<id>\` | One job: `request.json`, `events.jsonl`, `status.json`, `stdout.txt`, `report.html`, `report.csv`, `report.json` |
| `<work folder>\jobs\overview.html` | The page of all jobs |
| `<work folder>\batches\<name>\` | One batch: `batch.json`, `batch.log`, `batch.lock`, `report.html` |
| `<work folder>\selections\` | The selections the console writes for the command line |
| `<work folder>\stores\` | Default copy stores and batch stores |
| `<work folder>\imports\<key>\` | Journals of PST import batches |
| `<work folder>\register\` | What each PST gave to each mailbox (chapter 7) |
| `<work folder>\logs\` | Logs of the console's jobs |

- **Work folder:** `-WorkFolder`, else `MAILBOXTRANSFER_WORK_FOLDER`, else `%LOCALAPPDATA%\MailboxTransfer`.
- **`report.html`** ends every job (command line with `-EventsFile`; the console writes it again beside the CSV): result, tiles, steps and chronology, one row per folder, warnings, errors, next step. No network needed. Its path is on the line `Report` of the summary card.

### The job folder of a command-line run

A single job started from the command line writes a job folder, as the console does: `Export`, `ExportPst`, `Import`, `ImportPst`, `ImportEml`, `ExportEml`, `Copy`. Not a `-WhatIf` plan, not a batch (it has its own folders).

- Path: `<work folder>\jobs\<yyyyMMdd-HHmm>-<task>-<4 hex digits>\` with `events.jsonl`, `status.json`, `report.html`, `request.json`.
- The same command in the same folder **continues that job folder** while it is neither complete nor running. `-NoPrompt`, `-DeviceCode`, `-KeepAwake` and `-ConfigPath` do not make it another command.
- If the folder cannot be written, the job runs without it and warns.

| `request.json` field | Holds |
|---|---|
| `Source` | `cli` |
| `CommandLine` | The command as one line an operator can type. |
| `WorkingDirectory` | The folder it ran in. |
| `Parameters` | Every parameter given: a switch as `true`, a list as a list, a date as ISO text. |
| `NeedsSecret` | A certificate password was given. **The password is never written.** |
| `Key` | A fingerprint of the command and its folder. |
| `StorePath`, `TempPath`, `JournalPath` | The absolute paths the script settled (`JournalPath` = `<TempPath>\pstimport.db`, ImportPst). |
| `Task`, `Mailbox`, `Dest`, `ImSrc`, `TgtLoc`… | What the console needs to list the job and continue it. |
| `Commands` | Console jobs only: the command lines, run one after the other. |

The default places of stores and journals are **not moved**: they stay relative to the folder the command ran in. That is why a job resumes in that folder.

### The page of all jobs

`<work folder>\jobs\overview.html`, built by `Write-MbtJobOverview -WorkFolder <dir>` (or `-JobFolder <job folder>`).

- One row per job from `status.json` (else `report.json` counts); plan checks left out. Failed, waiting and never-ended jobs first.
- Filters (result, task, period), search, sortable columns, a link to `report.html` (else `report.csv`, else `status.json`).
- Rewritten at the end of every job (line `All jobs`) and after a purge; the console's **All jobs** rebuilds and opens it.
- Lists the 20,000 newest jobs. A job with `batch` in `status.json` (`Open-MbtEventLog -Batch`) is listed with it.

| Option | Effect |
|---|---|
| `-Batch <name>` | One batch only. |
| `-FileName` | Another page in the same folder. |
| `-NoCache` | Read every job again. |
| `-TimeBudgetSeconds` | Stop in time, keep what was read, leave the existing page. The command line uses 20 s. |
| `-JobFolderName` | Only some job folders. |
| `-OutputPath`, `-LinkBase` | Write the page elsewhere (the report of a batch). |

`jobs\overview.cache.json` lets unchanged folders be skipped; delete it at will. The budget matters: a virus scanner can make a first read of thousands of files take minutes.

### Batches

`<work folder>\batches\<name>\` holds one batch (`-MailboxCsv` with `Export`, `Import`, `ImportPst`, `ImportEml` or `Copy`).

- **`batch.json`:** version, name, `mode`, CSV file, options (no secret), and per mailbox: address, `location`, `selection`, `output`, `store` (import: `source`, `targetRoot`, `sourceMailbox`, `key`, `journal`), `state` (pending, running, complete, partial, failed), `job` folder, tries, exit code, reason, counts.
- **`batch.log`**, **`batch.lock`** (held while a command runs it), **`report.html`** (`Write-MbtBatchReport`). `Get-MbtBatchList -WorkFolder <dir>` lists batches.
- Each mailbox is an ordinary job, continued with its batch: **Continue** on the line of the batch in the console, or `-ResumeBatch`.
- **Making and following a list:** `Save-MbtMailboxList` writes the CSV file, `New-MbtImportList` makes the one of an import from a folder of PST files, `Get-MbtBatchProgress` says how far each line is.
- A batch with an Exchange Server source keeps the server and the access in its options (never a password), so `-ResumeBatch` reads the same server.

### Job retention

`Jobs.RetentionDays` (90) applies when a command-line job starts and when the console starts (`Invoke-MbtJobRetention`). Only **finished** jobs (`complete` or `error`) are removed.

- **Never removed:** a job that can be continued; a job of an incomplete batch (`Get-MbtBatchProtection`); a folder without readable `status.json`; a link (never followed); a folder a kept job names.
- **Never touched:** stores, selections, PST and EML files (not in `jobs`).
- Plan checks (task `...-plan`) go after one day, whatever their state.

<!-- icon: refresh -->
## 10. Continue a job, mode by mode

**At a glance**
- **What:** what running a job again does, mode by mode, and the commands that list, continue and remove jobs.
- **Rule:** the same command again does only what is left. Every sentence of the console's **Resume** page is what the engine does.

![Continue: what is kept, what is checked again, where it restarts](images/guide-continue-light.png)

### List, continue, remove

| Command | What it does |
|---|---|
| `-Mode Status` | Lists the jobs of the work folder: unfinished first (newest first), then the 10 newest finished ones. |
| `-ResumeJob <name>` | Runs a job again, in its folder, into the same job folder. |
| `-RemoveJob <name>` | Deletes a job folder, after asking. |
| `-RemoveJob <name> -RemoveCopyStore` | Also deletes the store of a complete copy. |

- **Status** lists jobs when given none of `-StorePath`, `-Unknown`, `-Locations`, `-ResolveUnknown`, `-ResolveAbsent`. Per job: folder, title, why and when it stopped, step reached, `continue: -ResumeJob <name>`.
- **`<name>`** is the folder name or job id, not case sensitive.
- **ResumeJob** reruns the recorded parameters in `WorkingDirectory` (`Push-Location`), passing on this run's `-WorkFolder`, `-StopFile`, `-LogFolder`, `-NoPrompt`, `-KeepAwake`, `-WhatIf`. A console job runs its `Commands` in turn. Exit code: that of the command that ran.
- It refuses a job whose folder is gone, or one started with a password (`-CertificatePassword`, `-TargetCredential` or `-SourceCredential`: never saved). The message says to run the command again with it.
- An unfinished run's **Next steps** card prints `Continue this job: .\Invoke-MailboxTransfer.ps1 -ResumeJob <name>`.

<details><summary>-RemoveJob and -RemoveCopyStore in detail</summary>

- Asks first (`ConfirmImpact` High); `-Confirm:$false` does not ask; `-WhatIf` shows. A link inside is removed, never followed.
- **Never deleted:** a store you chose, a PST, a source file, a mailbox.
- **Refused** (exit 1): a running job; a job of an incomplete batch; a folder holding its request's export store, or named by another job; a folder that is a link.
- It warns that an unfinished job can no longer be continued, and that a PST import journal in the folder goes with it.
- **`-RemoveCopyStore`:** only for a **complete** copy, a store inside `<work folder>\stores` (not a link) that no unfinished job uses.

</details>

### What each mode does again

| Mode | Not done again | Checked again | Restarts at |
|---|---|---|---|
| `Export` | Items **Exported** in `catalog.db`. | Tree and item list re-read; an item whose change key moved is re-exported; **Failed** retried under `-MaxAttempts`. With `-OutputPst`, complete PST parts are kept. | Step 1 (tree), then only **Pending** items. |
| `ExportPst` | Complete parts of the manifest (file present, right size, valid header). | The part being written is deleted and rewritten. The source is only read. | *Write the PST files*, after the last complete part. |
| `Import` | Rows **Done** of the import job (`-JobName`). | Store and target folders (a missing one is created). **InFlight** rows became **Unknown** at opening and are looked up. **Failed** rows retried. | Step 1 (*Verify the export store*), then the rows left. |
| `ImportPst` | Messages **Done** in `pstimport.db`. Finished files are not read again, nor the list of the items of the others. | The PST files that are not finished. Unknown and Failed as for `Import`. **Refused** is final. | Step 1 (*Check the PST files*), then the messages left. |
| `ImportEml` | Files **Done** in `import-state.jsonl` (for this mailbox and target folder). | Folder listed again. **InFlight** or **Unknown** files are **not** resent: settle them (`-ResolveEml`). **Failed** retried. | Its only step, *Import the messages*. |
| `ExportEml` | Files **Exported** in the manifest and still in place. | Items listed again; a missing file is rewritten. `-NoResume` turns this off. | Its only step, *Write the .eml files*. |
| `Copy` | Export part: items **Exported**. Import part: when `copy.export` is recorded, the source is not read again; rows **Done** are not resent. | Export part as `Export`, import part as `Import`. `-Force` reads the source again. | The part where it stopped: step 5 of 9 (*Verify the export store*) if the export is complete, else step 1 of 9. |

- **An Exchange Server source:** the job records its server (`-SourceServer`) and how it reached it (`-SourceAccess`), and the store records the server it was filled from. `-ResumeJob` and the same command again read the same server; another server for the same store is refused. A job started with `-SourceCredential` is run again with it (the console asks for the password again).
- A resume never uses `-Force`. Unknown rows are looked up after `-ReconcileDelaySeconds` (found: Done; not found: resent; several: you decide).
- A rerun job first writes a step `resume` (*Resume: reading what is already done*) in its `plan`; it ends when the first real step begins.

<!-- icon: check -->
## 11. Exit codes

**At a glance**
- **Rule:** one rule for every mode. When several codes apply, the order is **3, 2, 1, 0**.
- **Where:** the process exit code, and `result.exit` / `result.next` in the events.

| Code | Meaning | `result.next` |
|---|---|---|
| 0 | Complete: nothing left to do, nothing lost. | `done` |
| 1 | An error stopped the run. Or (`ImportPst`, `ExportPst` from a PST) finished with items refused for good, files left out or messages lost to a repair. | `retry` (error), `done` (refused) |
| 2 | Not complete, resumable: run the same command again. | `continue`, `signin` |
| 3 | Rows are Unknown: the item may exist. Settle them, then run again. | `decide` |

- **1, refused items:** `refused-items`, `complete` true, nothing to continue. `<TempPath>\<JobName>-not-imported.csv` and one `item` event per item (first 200) say which.
- **1, files left out:** `refused-files`, the same way: PST files that could not be repaired, in the old format or not readable. Settle them, then run the same command: the files that are done are not read again.
- **1, messages lost:** `damaged-items`, the same way: a damaged PST was repaired, and some of its messages could not be read. Everything else is imported.
- **2:** Pending or Failed rows, a deferred folder, a stop, store items not exported, a target folder not created, a sign-in to renew, a mailbox without room (`mailbox-full`, `archive-limit`), PST files in use (`files-in-use`).
- **3:** settle with `-Mode Status -Unknown -Check`, or `Resolve-MbtEmlUnknown` for `.eml`.
- A row is **Refused** when retrying cannot change the answer. A console chain ends with its worst code.

| Mode | Specifics |
|---|---|
| `Export` | 2: a folder deferred, a folder or item failed, or stopped. Items left out by a period change nothing. |
| `ExportPst` | 1 also when a part failed its check. 2: cancelled, items not written, or a store with items not exported yet. |
| `ExportPst` from a PST | 0 finished; 2 stopped; 1 error, check errors, or messages not copied (`refused-items`). |
| `Import`, `ImportPst`, `ImportEml` | 0: every row Done. `ImportPst`: refused rows, files left out or messages lost to a repair give 1. `Import`: a store with items not exported yet gives 2. |
| `Copy` | 0 both parts complete; 1 error or refused request; 2 stopped or items left in either part; 3 uncertain items in the import. |
| Batch (`-MailboxCsv`) | 0 every mailbox complete. 1 CSV problems (nothing started) or a mailbox failed. 2 not complete, nothing lost. |
| `ExportEml` | 2: failed items or stopped. |
| `CheckPst` | 0 clean, 2 warnings or stopped, 1 errors. A folder: 1 when one file or more is not clean. |
| `RepairPst` | 0 repaired and clean, 2 stopped or errors remain, 1 error. A folder: 1 when one file or more has no usable copy (`refused-files`). |
| `Browse`, `Status` | 0 ok, 1 error. |

In a batch, 1 comes before 2 because a failure needs a look. An import line that ends with refused items (exit 1) counts as failed. An import line with uncertain items (exit 3) counts as not complete (2).

<!-- icon: gauge -->
## 12. Limits and throughput

**At a glance**
- **Import:** 1 to 3 GiB per hour per mailbox. **Export:** 30 to about 150 GiB per hour.
- **The limits** are Microsoft's; the tool obeys them.

| What | Value | Source |
|---|---|---|
| Items per `exportItems` request | 20 at most | the API |
| Import speed into one mailbox | **about 1.3 GiB/h** with ordinary mail, up to about 3 GiB/h with very large items; more workers do not help | the upload limit below: an item is sent as base64, so 150 MB carry about 110 MB of mail |
| Import speed into several mailboxes | the limit is per mailbox: ten mailboxes at the same time go ten times faster | |
| Export speed | **30 to about 150 GiB/h**, with Microsoft's load | typical value |
| PST write, check, repair | local disk speed | |
| Outlook service limits (per app and mailbox) | 10,000 requests / 10 min, 4 concurrent, 150 MB upload / 5 min | Microsoft documentation |
| Workers | 1 to 4, lowered by throttling; up to 16 with an Exchange Server (Setup guide, chapter 12) | |
| PST part size | 50 GB default, 1 GB or more | |
| A single value in a PST or stream | 4 GiB less one byte | |
| Message size accepted | the organisation's limit; a larger item is refused and listed | the service |
| Import session lifetime | short; one session per mailbox, reused until about to expire | |

**Not supported:** personal Microsoft accounts, sovereign clouds, ANSI PST, PST passwords, search folders, rules, scheduling, several jobs at once.

Memory does not depend on item size, in both directions. Peak working set: a few hundred MiB for an import of a 1.2 GiB PST with 100 MiB attachments.

<!-- icon: settings -->
## 13. The configuration file

**At a glance**
- **Defaults:** `config\MailboxTransfer.config.psd1`. Every key is optional.
- **Your values:** `config\MailboxTransfer.config.local.psd1`, same layout, only the keys you change.
- **Rule:** an unknown section or key is refused with its name.

- Never put your ids in the shipped file. The local file is read after it; git ignores it; no package holds it.
- `MAILBOXTRANSFER_LOCAL_CONFIG` names another local file. `-ConfigPath` names the file for one run. The console never writes either.

| Section | Key | Default | Meaning |
|---|---|---|---|
| `Tenant` | `TenantId` | empty | Tenant for **Me**. Default of `-TenantId`; shown on Setup. |
| `Tenant` | `ClientId` | empty | App registration for **Me**. Default of `-ClientId`. |
| `Tenant` | `UserPrincipalName` | empty | Default account for **Me**. |
| `Tenant` | `PrimaryMailboxId` | empty | `MBX:<guid>@<tenant>`. Empty: read through Graph when allowed. |
| `Tenant` | `ArchiveMailboxId` | empty | Same, for the archive. |
| `Auth` | `AppTenantId` | empty | Tenant of the certificate sign-in. Empty: `Tenant.TenantId`. |
| `Auth` | `AppClientId` | empty | App registration of the certificate sign-in. |
| `Auth` | `CertificateThumbprint` | empty | Certificate used by `-AppOnly`. |
| `Auth` | `CertificatePath` | empty | Or a `.pfx` file used by `-AppOnly`. |
| `Auth` | `Scopes` | `https://graph.microsoft.com/.default` | Token scope. |
| `Auth` | `RedirectUri` | `http://localhost` | Used by the token-cache application and the code flow only. |
| `Auth` | `CacheFile` | `%LOCALAPPDATA%\MailboxTransfer\token.cache` | Token cache, DPAPI-encrypted for the current user. |
| `Graph` | `BaseUrl` | `https://graph.microsoft.com/v1.0` | Graph endpoint. |
| `Graph` | `MaxAttempts` | 6 | HTTP retries of one request (429, 503; 502 and 504 only if it creates nothing). |
| `Graph` | `BaseBackoffSeconds` | 2 | First wait; `-RetryWaitSeconds` overrides it for one run. |
| `Graph` | `MaxBackoffSeconds` | 60 | Longest wait. |
| `Graph` | `RequestTimeoutMinutes` | 15 | Time allowed for the headers of one answer. |
| `Graph` | `ExportBatchSize` | 20 | Items per `exportItems`, 1 to 20. |
| `Graph` | `ItemPageSize` | 0 | `$top` of item listings. 0: the service chooses. |
| `Output` | `Root` | `.\out` | Root of default outputs and logs. |
| `Jobs` | `RetentionDays` | 90 | Days a finished job keeps its folder. 0 keeps all; else 1 to 3650 (chapter 9). |
| `Lab` | `UserObjectId`, `SourceFolder`, `TargetFolder` | empty | Developer scripts of `tools\` only. |

Parameters win over the file. `Graph.MaxAttempts` is not `-MaxAttempts` (tries per item).

<!-- icon: lifebuoy -->
## 14. Technical troubleshooting

**At a glance**
- **What:** the messages an expert meets, their cause and the fix.
- **Operators:** the User guide has the everyday problems.

### Sign-in

| Symptom | Cause | Fix |
|---|---|---|
| `SIGNIN-REQUIRED: no valid sign-in is cached and -NoPrompt forbids asking for one.` | Silent start; the token is gone or expired. | Sign in in the console, or run without `-NoPrompt`. |
| *Sign-in needs the tenant and the application (client) id…* | Neither the command nor the configuration names them. | Give `-TenantId` and `-ClientId`, or set them in the local configuration. |
| AADSTS7000218 | **Allow public client flows** is off. | Turn it on ([Setup guide](MailboxTransfer-Setup.md)). |
| AADSTS50011; *does not accept the Windows sign-in window yet* | The broker redirect URI is missing. | Add `ms-appx-web://microsoft.aad.brokerplugin/<client id>` under *Mobile and desktop applications*, or use `-DeviceCode` meanwhile. |
| *The Windows sign-in window cannot be used (…). A code is used instead.* | `Microsoft.Graph.Authentication` missing, older, or its broker cannot load. | `Update-Module Microsoft.Graph.Authentication`, then a new `pwsh`. |
| The sign-in window does not appear | Behind the console window, or no desktop session. | Look in the taskbar, or use `-DeviceCode`. |
| AADSTS50173, AADSTS700082 | The sign-in grant expired. | Sign in again. |
| *-AppOnly needs -CertificateThumbprint or -CertificatePath…*; *App-only sign-in has no signed-in user…* | Certificate, tenant, application or target mailbox missing. | Give them (chapter 4, *App-only details*). |

### Access

| Symptom | Cause | Fix |
|---|---|---|
| 403 `ErrorAccessDenied`, *Delegate access to this API requires…* | A permission is missing, or a delegated write to another mailbox. | The message names the permissions (chapter 4). |
| 404 `ErrorItemNotFound` listing a shared mailbox | No right on that mailbox. | Grant FullAccess; allow 60 minutes. |
| 403 `ErrorAccessDenied` with an application token, naming `Test-ServicePrincipalAuthorization` | Mailbox outside the management scope, or RBAC not applied yet. | Check the scope; allow up to two hours. |
| *The mailbox MBX:… cannot be reached by the mailbox import-export API* | Soft-deleted or inactive mailbox (bare 500, or 404 `ErrorInvalidUser`). | See below. |
| Exchange Server source or target: sign-in, impersonation, Full Access, mailbox, database, archive, certificate | The message names it in Exchange words, with `-SourceAccess` / `-SourceCredential` for a source and `-TargetAccess` / `-TargetCredential` for a target. | [Setup guide, 12.5](MailboxTransfer-Setup.md#126-if-it-fails). |

### Engine, files, options

| Symptom | Cause | Fix |
|---|---|---|
| `The export is already open by another process: <path>` | Another job writes to the store. | Wait, or stop it. Reading is always allowed. |
| *The MailboxTransfer engine loaded in this PowerShell session is an older build…* | Sources changed during the session; a compiled engine cannot be replaced. | Open a new `pwsh`. |
| 308, `ErrorArchiveFolderMovedPermanently`, 409 | A folder lives in an auxiliary archive. | Nothing: the engine follows it. |
| A folder *deferred*, exit 2 | Microsoft is moving it. | Run the same command later. |
| `unknown key 'Section.Key'` | A typo in a configuration file. | Fix the key. |
| `Graph.ExportBatchSize must be between 1 and 20` | Value out of range. | Fix the value. |
| *it is the reserved Windows device name AUX…* | A device name (chapter 6). | Use another name. |
| *-IncludeRecoverableItems adds Recoverable Items to the export of the whole mailbox…*; *-RecoverableItemsFolders needs -IncludeRecoverableItems* | Combined with a selection or another folder, or a list alone. | Use `-Folder 'Recoverable Items/Deletions'`, or tick in Browse. |
| *'X' is not a folder of Recoverable Items* | A name the service does not use. | Calendar Logging, Deletions, DiscoveryHolds, Purges, SubstrateHolds, Versions. |

### A soft-deleted or inactive mailbox cannot be reached

The import-export API reads only the physical mailboxes Exchange Online can route to. Two kinds have no route; nothing can be exported from them with this tool:

| Kind | What it is |
|---|---|
| **Soft-deleted** | Its user was deleted less than 30 days ago. The mailbox waits in the directory's recycle bin. |
| **Inactive** | The user was deleted while the mailbox was on hold (litigation, retention). Exchange keeps it without a user. |

The listing answers a bare `500` or `404 ErrorInvalidUser`. The engine turns both into `MailboxNotReachableException`, naming the mailbox and the routes, before writing anything. Every mode that lists folders does this check.

The routes are Exchange's:

1. **Soft-deleted:** restore the user within 30 days (Microsoft 365 admin center, *Deleted users*, or `Undo-SoftDeletedMailbox`). Wait until the mailbox is active, then export it.
2. **Inactive:** restore its content into an active mailbox (`New-MailboxRestoreRequest -SourceMailbox <inactive> -TargetMailbox <active>`), or recover it as a new mailbox. Then export the **active** mailbox.
3. **If the mailbox is active**, the id is wrong. Check it (`Get-Mailbox -Identity <user> | Format-List ExchangeGuid`, or `-Mode Status -Locations`) and run again.

<!-- icon: shield -->
## 15. Data handling and integrity

**At a glance**
- **Data:** stores and PST files hold complete mail. They stay where you put them.
- **Package:** signed and checked at every start. No telemetry.

### Data and secrets

- Stores and PST files contain **complete mail**: protect them like the mailbox, outside the package folder. The repository ignores `*.fxs`, `*.sqlite` and `out\`.
- The sign-in cache is per Windows user, DPAPI-encrypted, swapped in from a temporary file and guarded across processes.
- The certificate stays in the Windows store (or your `.pfx`; its password is never written). The application token stays in memory.
- The pre-authenticated import URL holds a short-lived token and is never logged.
- **No telemetry.** The tool contacts Microsoft only, for tasks that need a mailbox.
- Third-party run-time components: SQLite and Microsoft.Data.Sqlite, MSAL.NET (from `Microsoft.Graph.Authentication`). See `THIRD-PARTY-NOTICES.md`.

### Package integrity

- Every PowerShell file of the release ZIP carries an Authenticode signature: owner certificate `0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6`, timestamped.
- `PackageIntegrity.psd1` is a signed list of the SHA-256 of every other file: C# engine, SQLite libraries, window definitions, guides, README, notices, launcher.
- `src\Test-PackageIntegrity.ps1` verifies both. It runs in `Invoke-MailboxTransfer.ps1`, `Start-MailboxTransferConsole.ps1` and at module import, before the engine compiles or the window is built.
- A changed, missing, unlisted or duplicated file, or a refused link, stops the tool with a message that names it.
- There is no unsigned mode. A source checkout (no manifest) starts with `-DevelopmentMode`, and the tool says nothing is verified.
- **Not checked, by design:** `config\MailboxTransfer.config.psd1`, `config\MailboxTransfer.config.local.psd1`, and the generated `out\` and `logs\` folders. A signature detects a change; it does not stop a write.

<details><summary>Links, OneDrive and reparse points</summary>

- The check decides on the reparse point's **tag**, read from the directory entry (no download).
- **Refused** (file or package folder): symbolic link, junction, mount point, any redirecting or unknown type: `Package integrity: reparse point that is not accepted (tag 0x...)`.
- **Accepted, still hashed:** OneDrive (Files On-Demand) and other cloud files, deduplicated and CompactOS (WOF) files.
- A cloud file not downloaded while offline stops the tool (`Package integrity: this cloud file (OneDrive) is not downloaded ...`): reconnect, or install outside OneDrive.
- Job retention applies the same rule.

</details>

### Verify a download by hand

1. Right-click a `.ps1` of the package › *Properties* › *Digital Signatures*.
2. Check that the signer is `Nicolas Fabert`.
3. Compare the SHA-256 of the ZIP with the one in the release notes.

In PowerShell: `Get-AuthenticodeSignature .\Invoke-MailboxTransfer.ps1 | Format-List Status, SignerCertificate, TimeStamperCertificate`.

### Build a package (maintainer)

- `tools\New-MailboxTransferPackage.ps1 -Zip` copies the run-time files of `package\`, adds `CHANGELOG.md` and `SECURITY.md`, and verifies the result.
- `tools\Get-SigningInventory.ps1` lists the files to sign.
- `tools\New-PackageIntegrity.ps1` writes the manifest after the signatures.

### Logs

- Each run writes `MailboxTransfer_<date>.log`: `INFO`, `OK`, `WARN`, `FAIL` lines with a time, no colour, no secret. The runs of a day append to it.
- Command line: `out\logs` (or `-LogFolder`, or `MAILBOXTRANSFER_LOG_FOLDER`). Console jobs: `<work folder>\logs`.
- Files older than 14 days are deleted.
- `MBT_ICONS` (`Emoji`, `Symbols`, `Ascii`) forces the icon style of the command line. `NO_COLOR` turns colours off.

---

**Back to** the [User guide](MailboxTransfer-UserGuide.md) · the [Setup guide](MailboxTransfer-Setup.md) · the [events contract](MailboxTransfer-Events.md).
