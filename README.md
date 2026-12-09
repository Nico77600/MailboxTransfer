# Mailbox Transfer

Export, import and copy Exchange Online mailboxes, and import into Exchange Server. Check and repair PST files.
A guided Windows console and a PowerShell 7 command line.

**Version 1.5.0** · Nicolas Fabert · [Latest release](https://github.com/Nico77600/MailboxTransfer/releases/latest)

<br>

## What it does

| I want to… | Task | The mailbox |
|---|---|---|
| Save a mailbox, or some folders, to disk or to PST | **Export** | is only read |
| Put a PST, an export or `.eml` files into a mailbox | **Import** | only gets new items |
| Copy one mailbox into another | **Copy** | only gets new items |
| Bring mail back into an **Exchange Server** (on-premises) | **Import** or **Copy**, target *Exchange Server* | only gets new items |
| Fix a PST that Outlook refuses to open | **Check and repair** | is not used |

Nothing in a mailbox is ever deleted or overwritten.

<br>

## Before you start

| | What you need | How |
|:-:|---|---|
| **1** | Windows 10 or 11, **PowerShell 7.6 or later** | `winget install Microsoft.PowerShell` |
| **2** | The module **Microsoft.Graph.Authentication** | `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser` |
| **3** | An **app registration** in Entra ID, made once by an admin | **[Setup guide](docs/MailboxTransfer-Setup.md)** (15 minutes) |

Free disk: about **twice** the size of the data. Not needed: Outlook, Exchange Online PowerShell, admin rights on the PC.

> [!TIP]
> Checking or repairing a PST needs only 1 and 2: no app registration, no network.

<br>

## Who signs in

| Sign-in | Who | Reaches |
|---|---|---|
| **Me** (default) | The operator, with their own work account | Their own mailbox; shared mailboxes with FullAccess, for export |
| **The application** (certificate) | Nobody: a certificate on the operator's PC | Every mailbox, or only those an Exchange admin allows |

The tool never gets more than the person, or the certificate, is allowed. Details: [Setup guide, chapter 2](docs/MailboxTransfer-Setup.md).

<br>

## Quick start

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

<br>

## Documentation

| Guide | For | Inside |
|---|---|---|
| [Setup guide](docs/MailboxTransfer-Setup.md) | The Entra ID admin | App registration, permissions, certificate, scope |
| [User guide](docs/MailboxTransfer-UserGuide.html) | The operator | Each task, screen by screen |
| [Reference guide](docs/MailboxTransfer-Guide.html) | Scripts and experts | Command line, permissions per call, formats, limits |
| [Events contract](docs/MailboxTransfer-Events.md) | Integrators | Events file, stop file, job folder |

<br>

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
<summary>What is in the folder</summary>

<br>

| Item | Role |
|---|---|
| `Start-MailboxTransferConsole.cmd`, `.ps1` | The console |
| `Invoke-MailboxTransfer.ps1` | The command line |
| `MailboxTransfer.psd1`, `.psm1`, `module\` | The PowerShell module |
| `src\` | The C# engine, compiled in memory at first use |
| `lib\sqlite\` | SQLite, for the export store |
| `config\` | Configuration: edit `*.local.psd1` only |
| `tools\New-MbtAppRegistration.ps1` | Creates the app registration (Setup guide) |
| `docs\` | The guides |

</details>

<br>

## Disclaimer

Personal project, provided **as is**. Not a Microsoft product: no support from Microsoft.
Test in a test environment first. An import writes to a real mailbox: start with a test mailbox.
