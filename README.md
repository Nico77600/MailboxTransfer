<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-banner-dark.svg">
    <img alt="Mailbox Transfer: exports mailboxes of Exchange Online or of an Exchange Server (primary and archive) to a verified store or to PST files, imports PST files, stores and EML files into Exchange Online or an Exchange Server, copies between them, and checks and repairs PST files; verified, resumable, with a guided Windows console and a PowerShell 7 command line" src="package/docs/images/readme-banner-light.svg">
  </picture>
</p>

<p align="center">
  <a href="https://nico77600.github.io/MailboxTransfer/"><b>Website</b></a> &nbsp;&middot;&nbsp;
  <a href="#what-it-does"><b>What it does</b></a> &nbsp;&middot;&nbsp;
  <a href="#before-you-start"><b>Before you start</b></a> &nbsp;&middot;&nbsp;
  <a href="#get-started"><b>Get started</b></a> &nbsp;&middot;&nbsp;
  <a href="#console"><b>Console</b></a> &nbsp;&middot;&nbsp;
  <a href="package/docs/MailboxTransfer-UserGuide.md"><b>User guide</b></a> &nbsp;&middot;&nbsp;
  <a href="package/docs/MailboxTransfer-Setup.md"><b>Setup guide</b></a> &nbsp;&middot;&nbsp;
  <a href="package/docs/MailboxTransfer-Guide.md"><b>Reference guide</b></a>
</p>

<p align="center">
  <a href="https://github.com/Nico77600/MailboxTransfer/releases/latest"><img alt="Download the latest release" src="https://img.shields.io/github/v/release/Nico77600/MailboxTransfer?label=Download%20the%20latest%20release&amp;style=for-the-badge"></a>
</p>

<p align="center">
  <a href="https://nico77600.github.io/MailboxTransfer/#tutorials"><b>Watch the tutorials</b></a>: every function of the tool, about a minute each.
</p>

**Author:** Nicolas Fabert  
**Version:** 1.7.0 ([changelog](CHANGELOG.md))

> [!TIP]
> **Download** **`MailboxTransfer-1.7.0.zip`** under *Assets* of the [latest release](https://github.com/Nico77600/MailboxTransfer/releases/latest) (its SHA-256 is in the release notes). Not the *Source code* archives, not the green *Code* button: they are a copy of the repository, not the signed tool.

> [!IMPORTANT]
> **PowerShell 7.6 or later** (`pwsh.exe`) is required, for the console and the command line. Windows PowerShell 5.1 is refused. Install it once: `winget install Microsoft.PowerShell`.

## What it does

Mailbox Transfer **exports from and imports into Exchange Online and Exchange Server** (on-premises: 2016, 2019 or Subscription Edition), and **copies between them**: Exchange Server to Microsoft 365 (the migration case), Exchange Server to Exchange Server, Microsoft 365 to Exchange Server, Microsoft 365 to Microsoft 365. An Exchange Server is reached through Exchange Web Services with a Windows account: no app registration and no Microsoft 365 sign-in for that side.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-why-dark.png">
  <img alt="Three ideas: a mailbox (primary and archive); a PST file or an export store (checked, in parts, you can look inside); another mailbox (items are only added, nothing is deleted)" src="package/docs/images/readme-why-light.png">
</picture>

| I want to… | Task | The mailbox |
|---|---|---|
| Save a mailbox, or some folders, to disk or to PST | **Browse and export** | is only read |
| Put a PST, an export or `.eml` files into a mailbox | **Import** | only gets new items |
| Copy one mailbox into another | **Copy to another mailbox** | only gets new items |
| Bring mail into an **Exchange Server** (on-premises) | **Import** or **Copy**, target *On an Exchange Server* | only gets new items |
| Save, browse or move a mailbox of an **Exchange Server** (on-premises) | **Browse and export** or **Copy**, *From* › *On an Exchange Server* | is only read |
| Fix a PST that Outlook refuses to open | **Check and repair a PST** | is not used |

- **You see before you copy.** Browse the mailbox, tick folders or messages, read the plan, then start.
- **A long job survives.** Sleep, network loss, Microsoft throttling: press **Continue**, only what is left is done.
- **PST done properly.** The real folder tree, split at 50 GB, every file checked. No Outlook needed.
- **Honest about time.** 1 to 3 GiB per hour into one mailbox: the window says so before you start.

> [!CAUTION]
> An import writes to a real mailbox. It only **adds** items (nothing is deleted, overwritten or renamed), but the tool cannot undo it: try it on a test mailbox first.

## Before you start

| | What you need | How |
|:-:|---|---|
| **1** | Windows 10 or 11, or Windows Server 2019, 2022 or 2025 with the desktop, and **PowerShell 7.6 or later** | `winget install Microsoft.PowerShell`<br>No `winget` on the server? [The MSI](https://learn.microsoft.com/powershell/scripting/install/install-powershell-on-windows) |
| **2** | The module **Microsoft.Graph.Authentication** | `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser` |
| **3** | An **app registration** in Entra ID, made once by an admin | **[Setup guide](package/docs/MailboxTransfer-Setup.md)** (about 15 minutes) |
| **4** | Only to read from or write into an **Exchange Server**: a Windows account with Impersonation (or Full Access) | **[Setup guide, chapter 12](package/docs/MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing)** |

Free disk: about **twice** the size of the data. Not needed: Outlook, Exchange Online PowerShell, admin rights on the PC.

> [!TIP]
> Checking or repairing a PST needs only 1 and 2: no app registration, no network.

### Who signs in

| Sign-in | Who | Reaches |
|---|---|---|
| **Me** (default) | The operator, with their own work account | Their own mailbox; shared mailboxes with Full Access, for export |
| **The application** (certificate) | Nobody: a certificate on the operator's PC or server | Every mailbox, or only those an Exchange admin allows |
| **Exchange Server** (on-premises) | The Windows account that runs the tool | The mailboxes its Impersonation or Full Access right covers, to read or to write |

**Me** and **The application** each have their own list of permissions in the Entra portal: *delegated permissions* for Me, *application permissions* for the application. A permission of one list does nothing for the other.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/permissions-choose-dark.png">
  <img alt="Two ways to sign in. Me, with delegated permissions: you sign in with your work account, the tool opens what you can open in Outlook, a permission looks like MailboxItem.Read. The application, with application permissions: nobody signs in, a certificate does, it opens every mailbox or only those on a list you make, a permission looks like MailboxItem.Read.All" src="package/docs/images/permissions-choose-light.png">
</picture>

The tool never gets more than the person, the certificate or the account is allowed. Details: [Setup guide, chapter 2](package/docs/MailboxTransfer-Setup.md#2-who-signs-in-and-what-it-can-reach).

<details>
<summary><b>Minimum permissions</b> · one list per sign-in</summary>
<br>
**Me: delegated permissions**

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/permissions-delegated-dark.png">
  <img alt="The delegated permissions of Me. Browse: MailboxFolder.Read, MailboxItem.Read, optional Mail.Read. Export: the same, and MailboxItem.Export. Import into your own mailbox: MailboxFolder.ReadWrite, MailboxItem.Read, MailboxItem.ImportExport. A shared mailbox: Mail.Read.Shared for its subjects, and no import. Optional: User.Read.All, Mail.ReadWrite" src="package/docs/images/permissions-delegated-light.png">
</picture>

**The application: application permissions**

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/permissions-application-dark.png">
  <img alt="The application permissions. Browse: MailboxFolder.Read.All, MailboxItem.Read.All, Mail.Read. Export: MailboxFolder.Read.All, MailboxItem.Read.All, MailboxItem.Export.All, optional Mail.Read. Import and copy: MailboxFolder.ReadWrite.All, MailboxItem.Read.All, MailboxItem.ImportExport.All. Mail.Read has no .All and still opens every mailbox. Optional: User.Read.All, Mail.ReadWrite" src="package/docs/images/permissions-application-light.png">
</picture>

Opening, checking or repairing a PST needs no permission and no sign-in.

The exact rights, call by call: [reference guide, chapter 4](package/docs/MailboxTransfer-Guide.md#4-sign-in-permissions-and-scope).
</details>

## Get started

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-start-dark.png">
  <img alt="The guided path. Get ready once: 1 get your rights, 2 put the tool on the PC, 3 write your two numbers, 4 open the console. Then task A, browse and export: 5 sign in and pick the mailbox, 6 tick, choose where to save, read the checks and the plan, 7 read the result. Or task B, import: 5 pick the file and the mailbox, 6 read the checks and tick the box that names the target, 7 read the result. Or task C, check and repair a PST: 5 pick the file, 6 check then repair into a new file, 7 read before and after" src="package/docs/images/readme-start-light.png">
</picture>

**1. Extract** the release ZIP, for example to `C:\Tools\MailboxTransfer`.

**2. Check the publisher.** Right-click `Invoke-MailboxTransfer.ps1` › *Properties* › *Digital Signatures*: `Nicolas Fabert`.

**3. Unblock** the files, once:

```powershell
Get-ChildItem 'C:\Tools\MailboxTransfer' -Recurse -File -Force | Unblock-File
```

**4. Write the two ids** your admin gave you, in a new file `config\MailboxTransfer.config.local.psd1`:

```powershell
@{
    Tenant = @{
        TenantId = '<directory (tenant) id>'
        ClientId = '<application (client) id>'
    }
}
```

**5. Start** the console: double-click `Start-MailboxTransferConsole.cmd`.

> [!TIP]
> Just looking? `.\Start-MailboxTransferConsole.ps1 -Demo` shows made-up data and touches nothing.

The [user guide](package/docs/MailboxTransfer-UserGuide.md) takes each task screen by screen, with what you should see and what to do if not.

## How it works

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-path-dark.png">
  <img alt="The path of the console in five pages: 1 Setup, check the computer and the sign-in; 2 Task, say what, from where and to where; 3 Verify, read the checks and the plan; 4 Run, wait, stop, continue; 5 Next steps, read the result" src="package/docs/images/readme-path-light.png">
</picture>

Every task goes through the same five pages. One question per page, the safe choice is the default, and the checks and the plan are read before anything starts. The console shows the same job as one command line you can copy.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-principles-dark.png">
  <img alt="Import only creates, export only reads, everything is checked, a repair keeps the original, throttling is obeyed" src="package/docs/images/readme-principles-light.png">
</picture>

<details>
<summary><b>Two formats, and how fast</b></summary>
<br>
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-formats-dark.png">
  <img alt="An export store (a folder with catalog.db and packs, our own format, checked item by item, resumable) next to PST files (adele.pst, adele-002.pst and a manifest, the format Outlook opens, the real folder tree)" src="package/docs/images/readme-formats-light.png">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-speed-dark.png">
  <img alt="Import into one mailbox 1 to 3 GiB per hour, export from a mailbox 30 to 150 GiB per hour (observed up to about 150), writing, checking and repairing a PST as fast as your disk" src="package/docs/images/readme-speed-light.png">
</picture>
</details>

## Console

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-run-export-dark.png">
  <img alt="The Run page of an export: 1 the summary and the bar, 2 the six steps, 3 the folders being downloaded, 4 the details of the folder clicked (a folder not ready at Microsoft), 5 Stop and keep progress" src="package/docs/images/console-run-export-light.png">
</picture>

<details>
<summary><b>Setup and Task</b> · is this computer ready, what do you want to do</summary>
<br>
<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-setup-light.png"><img alt="The Setup page of the console: the box This computer with its lights, the box Sign-in with Me or The application, the box Files and folders, the button Choose a task" src="package/docs/images/console-setup-light.png"></a><br><sub><b>Setup</b> &middot; the lights of this computer, the sign-in</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-task-light.png"><img alt="The Task page of the console: the six task cards and the jobs you can continue" src="package/docs/images/console-task-light.png"></a><br><sub><b>Task</b> &middot; the six tasks and the jobs to continue</sub></td>
  </tr>
</table>
</details>

<details>
<summary><b>Browse and export</b> · From, Verify</summary>
<br>
<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-from-browse-light.png"><img alt="The From page browsing a mailbox: the places to look, the folders and the messages with their checkboxes" src="package/docs/images/console-from-browse-light.png"></a><br><sub><b>From</b> &middot; browse the mailbox, tick folders or messages</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-verify-export-light.png"><img alt="The Verify page of an export: the checks, what will be done, the time as a range, the command line" src="package/docs/images/console-verify-export-light.png"></a><br><sub><b>Verify</b> &middot; the checks, the plan, the time as a range</sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-from-exchange-server-light.png"><img alt="The From page of an export with a mailbox on an Exchange Server: the card Exchange Server (server, mailbox, account, how the tool may open it), Connected, the folders and the messages" src="package/docs/images/console-from-exchange-server-light.png"></a><br><sub><b>From</b> &middot; a mailbox of an Exchange Server, connected</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-copy-to-exchange-server-source-light.png"><img alt="The To page of a copy read from an Exchange Server into Microsoft 365: where the mailbox that receives is, the sign-in of the application for it, and where each part goes" src="package/docs/images/console-copy-to-exchange-server-source-light.png"></a><br><sub><b>To</b> &middot; a copy from an Exchange Server into Microsoft 365</sub></td>
  </tr>
</table>
</details>

<details>
<summary><b>Import</b> · Exchange Online or an Exchange Server, Verify</summary>
<br>
<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-import-to-light.png"><img alt="The To page of an import: the mailbox, the new folder name and the room in the archive" src="package/docs/images/console-import-to-light.png"></a><br><sub><b>To</b> &middot; a mailbox of Exchange Online</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-import-to-exchange-server-light.png"><img alt="The To page of an import into an Exchange Server: the server, the address of the mailbox, the access (Impersonation or Full Access) and the Windows account that signs in" src="package/docs/images/console-import-to-exchange-server-light.png"></a><br><sub><b>To</b> &middot; a mailbox of an Exchange Server</sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-verify-import-light.png"><img alt="The Verify page of an import: the target in big letters, the box that names what, where and how much, the Start button grey until the box is ticked" src="package/docs/images/console-verify-import-light.png"></a><br><sub><b>Verify</b> &middot; the box to tick to unlock Start</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-done-import-decision-light.png"><img alt="The Next steps page of an import that needs a decision: two items could be the one, with the buttons It arrived: mark done and It did not arrive: send again" src="package/docs/images/console-done-import-decision-light.png"></a><br><sub><b>Next steps</b> &middot; the tool never guesses</sub></td>
  </tr>
</table>
</details>

<details>
<summary><b>Many mailboxes</b> · one list, several mailboxes at the same time</summary>
<br>
<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-many-from-light.png"><img alt="The list of an import: import or export, the buttons that make the list, every line checked" src="package/docs/images/console-many-from-light.png"></a><br><sub><b>From</b> &middot; the list, made for you, every line checked</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-run-many-light.png"><img alt="The Run page of a list: each mailbox with its progress, and the filters Working, To look at, Complete and Waiting" src="package/docs/images/console-run-many-light.png"></a><br><sub><b>Run</b> &middot; each mailbox, and what to look at</sub></td>
  </tr>
</table>
</details>

<details>
<summary><b>Check and repair a PST</b> · the check, before and after, a whole folder</summary>
<br>
<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-repair-from-damaged-light.png"><img alt="The check of a damaged PST in words: what was found, the level that repairs it, the button Repair into a new file" src="package/docs/images/console-repair-from-damaged-light.png"></a><br><sub><b>Check</b> &middot; what was found, in words</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-repair-done-light.png"><img alt="The repair report: the result, the check before and after, the messages kept" src="package/docs/images/console-repair-done-light.png"></a><br><sub><b>Next steps</b> &middot; before and after</sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-run-repair-folder-light.png"><img alt="The Run page of a folder of PST files: the file being read and the files to look at" src="package/docs/images/console-run-repair-folder-light.png"></a><br><sub><b>Run</b> &middot; a whole folder of PST files</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-repair-folder-done-light.png"><img alt="The end of the repair of a folder: the numbers, the files to look at, the folder of the copies" src="package/docs/images/console-repair-folder-done-light.png"></a><br><sub><b>Next steps</b> &middot; what each file needs</sub></td>
  </tr>
</table>
</details>

## Command line

The same tasks, one mode at a time. Every mode is in the [reference guide](package/docs/MailboxTransfer-Guide.md#3-the-command-line).

```powershell
cd C:\Tools\MailboxTransfer
.\Invoke-MailboxTransfer.ps1 -Mode Browse -Mailbox Archive                                   # folder tree, read only
.\Invoke-MailboxTransfer.ps1 -Mode Export -Mailbox Archive -StorePath D:\store -OutputPst D:\pst\adele.pst
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -PstPath D:\old\archive.pst -TargetRoot Imported/archive -WhatIf   # the plan
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -PstPath D:\old\archive.pst -TargetServer mail.contoso.com -MailboxId alex@contoso.com -TargetRoot Imported/archive   # into an Exchange Server
.\Invoke-MailboxTransfer.ps1 -Mode Export -SourceServer mail.contoso.com -MailboxId alex@contoso.com -Mailbox All -StorePath D:\store -OutputPst D:\pst\alex.pst   # from an Exchange Server
.\Invoke-MailboxTransfer.ps1 -Mode Copy -SourceServer mail.contoso.com -MailboxId alex@contoso.com -Mailbox All -UserPrincipalName alex@contoso.com -WhatIf   # Exchange Server to Microsoft 365: the plan
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -MailboxCsv D:\lists\imports.csv -BatchName Wave1 -Mailbox Archive -TargetRoot Imported -ParallelMailboxes 4 -AppOnly   # many mailboxes, from one list
.\Invoke-MailboxTransfer.ps1 -Mode CheckPst  -Path D:\pst\mail.pst                           # read only; a folder: every PST file in it
.\Invoke-MailboxTransfer.ps1 -Mode RepairPst -Path D:\pst\mail.pst -Destination D:\pst\mail.repaired.pst
```

Exit codes: `0` complete, `1` error or items refused for good, `2` not complete (run it again to continue), `3` uncertain items.

## Documentation

| Guide | For | Inside |
|---|---|---|
| **[Setup guide](package/docs/MailboxTransfer-Setup.md)** ([HTML](package/docs/MailboxTransfer-Setup.html)) | The admins | App registration, certificate, scope, the Exchange Server account |
| **[User guide](package/docs/MailboxTransfer-UserGuide.md)** ([HTML](package/docs/MailboxTransfer-UserGuide.html)) | The operator | Each task, screen by screen, and what to do when something goes wrong |
| **[Reference guide](package/docs/MailboxTransfer-Guide.md)** ([HTML](package/docs/MailboxTransfer-Guide.html)) | Scripts and experts | Command line, permissions per call, formats, limits |
| [Events contract](package/docs/MailboxTransfer-Events.md) | Integrators | Events file, stop file, job folder |
| [CHANGELOG](CHANGELOG.md), [SECURITY](SECURITY.md) | Everyone | What changed; how to report a vulnerability and check a release |

The HTML guides are single files with a light and a dark theme, pictures included: open them from the release ZIP. The pictures are generated from made-up data (`contoso.com`).

## Package integrity

<details>
<summary>The tool checks its own files at every start</summary>
<br>

- Every PowerShell file is signed by the owner. Every other file is listed, with its hash, in the signed `PackageIntegrity.psd1`.
- A changed, missing or unknown file stops the tool **before anything runs**. The message names the file.
- **Fix:** download the release again. Never disable the execution policy or the check.
- You may edit only `config\*.psd1`. The `out\` and `logs\` folders are not checked.
- Symbolic links and junctions are refused. OneDrive files are accepted; offline and not downloaded: reconnect, or install outside OneDrive.
- Signing certificate thumbprint: `0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6`.

</details>

<details>
<summary>What is in this repository</summary>
<br>

| Path | Role |
|---|---|
| `package\` | What a release contains: the console (`Start-MailboxTransferConsole.cmd`), the command line (`Invoke-MailboxTransfer.ps1`), the module, the C# engine (`src\`), SQLite (`lib\sqlite\`), the app registration script (`setup\`), the configuration and the guides |
| `tests\` | Pester tests, no network: `Invoke-Pester -Path .\tests` |
| `tools\` | The package builder, the signing helpers, the pictures of the documentation |

</details>

## Data handling

An export store and PST files contain **complete mail**: protect them like the mailbox. The sign-in is cached per user under `%LOCALAPPDATA%\MailboxTransfer`, encrypted with DPAPI. An Exchange Server is reached with the Windows account; a password typed with `-SourceCredential` or `-TargetCredential`, or in the console, is never written to disk. No telemetry: the tool contacts only Microsoft, or your Exchange Server, and only for the tasks that need a mailbox.

## License

[MIT](LICENSE).

## Disclaimer

Personal project, provided **as is**. Not a Microsoft product: no support from Microsoft.
Test in a test environment first. An import writes to a real mailbox: start with a test mailbox.
