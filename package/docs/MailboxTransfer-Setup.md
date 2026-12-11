---
title: Mailbox Transfer
subtitle: Setup guide
version: 1.6.1
author: Nicolas Fabert
updated: 2026-12-11
requires: Entra ID admin · 15 minutes · once
scope: The tool never gets more than you grant
---

# Mailbox Transfer — Setup guide

> For the **Entra ID administrator**. You register the tool once for the whole company, then give the operator **two values**, or three with a certificate. The operator does the rest with the [User guide](MailboxTransfer-UserGuide.md).

> Reading from or writing into mailboxes of an **Exchange Server** (on-premises)? That side needs no app registration: see [chapter 12](#12-exchange-server-on-premises-reading-and-writing), for the Exchange administrator.

| At the end you give the operator | Looks like |
|---|---|
| Directory (tenant) ID | `00000000-0000-0000-0000-000000000000` |
| Application (client) ID | `00000000-0000-0000-0000-000000000000` |
| Certificate thumbprint *(chapter 6 only)* | 40 hexadecimal characters |

<!-- icon: flow -->
## 1. What you are setting up

Mailbox Transfer talks to Exchange Online through Microsoft Graph. Microsoft requires an **app registration** for that: the identity of the tool in your Entra ID. A mailbox of an **Exchange Server** (on-premises), read or written, is reached through Exchange Web Services with a Windows account instead: it needs **no app registration** (chapter 12).

```flow
key | App registration | created once, by you
arrow | consent | you choose the rights
user | Sign-in | a person, or a certificate
arrow | token | 1 hour, renewed
mail | Mailboxes | only those allowed
```

> [!IMPORTANT]
> **The app registration is not an account.** It has no password and no mailbox. It is the name and the list of rights the tool may ask for. Who actually signs in is explained in the next chapter.

```steps
Register the app | Chapter 4 (script) or chapter 5 (portal). 5 to 10 minutes.
Add a certificate | Chapter 6. **Only** for shared mailboxes, copies and scheduled jobs.
Write the configuration | Chapter 8. One small file on the operator's PC.
Check | Chapter 9. The console shows green lights.
```

<!-- icon: people -->
## 2. Who signs in, and what it can reach

The tool has **two sign-in modes**. The console names them **Me** and **The application (certificate)**.

| | **Me** (delegated) | **The application** (certificate) |
|---|---|---|
| Who signs in | The operator, with their own work account | Nobody: the certificate proves the identity |
| Sign-in window | Yes, the Windows one (MFA, Conditional Access) | No |
| What limits the reach | The operator's own Exchange rights | The consent, or an Exchange RBAC scope |
| Their own mailbox | ✓ export and import | ✓ |
| Shared mailbox with FullAccess | ✓ export only, primary only | ✓ export and import |
| Any other mailbox | — | ✓ every mailbox, unless scoped |
| Copy to another mailbox | — | ✓ |
| Scheduled or bulk jobs | — | ✓ |
| Certificate needed | No | Yes (chapter 6) |

### Me: the tool acts as the person

The operator signs in with the account they use for Outlook. **No admin account is needed to run the tool.**

The tool can do only what **both** allow:

```flow
key | App permissions | what you consented
arrow | AND | both needed
user | The person's rights | their mailbox, their FullAccess
arrow | = | |
check | What the tool can do | never more than the person
```

- A person who cannot open a mailbox in Outlook cannot open it with the tool either.
- Microsoft offers **no delegated right to write into another mailbox**. So with Me, imports go into the operator's own mailbox only.
- Later runs sign in silently: the token stays in the operator's Windows profile.

### The application: the tool acts as itself

Nobody signs in. The tool holds a certificate whose **private key never leaves the machine that runs it**: the operator's PC, or a server.

- With **admin consent**, it reaches **every mailbox of the tenant**, primary and archive.
- With **Exchange RBAC for Applications** instead, it reaches only the mailboxes you list (chapter 7).

> [!CAUTION]
> Whoever can use that Windows account can use the certificate. Treat the PC and the account like an admin workstation.

### Limit who can use Me

After consent, **any user of the tenant** can sign in to the tool. Their own rights still apply, but you may want to name the operators.

```steps
Open the enterprise application | *Entra ID* › *Enterprise applications* › **Mailbox Transfer** › *Properties*.
Require assignment | **Assignment required: Yes** › *Save*.
Add the operators | *Users and groups* › *Add user/group* › the operators, or their group.
```

Anyone else now gets an error at sign-in.

### Which parts do I need?

| The operator will… | App (ch. 4–5) | Certificate (ch. 6) |
|---|:-:|:-:|
| Export their own mailbox | ✓ | — |
| Import into their own mailbox | ✓ | — |
| Export a shared mailbox (with FullAccess) | ✓ | — |
| Import into a shared or another user's mailbox | ✓ | ✓ |
| Copy a mailbox into another | ✓ | ✓ |
| Run scheduled or bulk jobs | ✓ | ✓ |
| Read the archive of another mailbox | ✓ | ✓ |
| Only check or repair PST files | — | — |
| Read or write mailboxes of an Exchange Server only (no Exchange Online side) | — (chapter 12) | — |
| Copy from an Exchange Server into Exchange Online | ✓ (Exchange Online side) | only to write into another user's mailbox |

<!-- icon: shield -->
## 3. Admin roles you need

| Task | Entra / Exchange role |
|---|---|
| Register the app, delegated permissions, consent | Application Administrator or Cloud Application Administrator |
| Application permissions and their consent (certificate) | Privileged Role Administrator or Global Administrator |
| Limit the application to some mailboxes (RBAC) | Exchange Administrator |
| Give FullAccess on a shared mailbox | Exchange Administrator |

<!-- icon: terminal -->
## 4. Register the app with the script

**5 minutes.** The script is in the `setup` folder of the release ZIP, signed like the tool. Run it from the folder of the tool. It needs PowerShell 7 and `Microsoft.Graph.Authentication`, like the tool.

```powershell
.\setup\New-MbtAppRegistration.ps1 -WhatIf      # shows what it would do
.\setup\New-MbtAppRegistration.ps1              # Me: export and import
.\setup\New-MbtAppRegistration.ps1 -AppOnly     # + certificate (run it on the machine that runs the tool)
.\setup\New-MbtAppRegistration.ps1 -AppOnly -CertificateStore LocalMachine -GrantKeyAccess 'CONTOSO\gmsa-mbt$'   # server, as administrator
```

| Option | Effect |
|---|---|
| `-TenantId <id or domain>` | The tenant to register in (default: your admin account's) |
| `-UseDeviceCode` | Sign in with a code on another device (servers, remote sessions) |
| `-Tasks Export` | Read rights only |
| `-WithUserReadAll` | The tool finds the archive by itself |
| `-AssignTo <group id>` | Assignment required, and this group only (chapter 2) |
| `-AppOnly` | Creates the certificate (RSA 4096, 12 months) and the application permissions |
| `-CertificateMonths 6` | A shorter certificate lifetime |
| `-CertificateStore LocalMachine` | Server: machine store (run as administrator) |
| `-GrantKeyAccess <accounts>` | Server: who may use the private key |
| `-CertificateFile <.cer>` | Uploads an existing certificate instead |
| `-SkipApplicationConsent` | For an RBAC scope (chapter 7) |

It prints the configuration to paste. Go to [chapter 8](#8-write-the-configuration).

<!-- icon: settings -->
## 5. Register the app in the portal

**10 minutes.** Same result as the script. Open [entra.microsoft.com](https://entra.microsoft.com) › *Identity* › *Applications* › **App registrations**.

```steps
Create | *New registration* › Name `Mailbox Transfer` › *Accounts in this organizational directory only* › leave *Redirect URI* empty › **Register**.
Copy the two ids | *Overview* › **Application (client) ID** and **Directory (tenant) ID**.
Add the sign-in window address | *Authentication* › *Add a platform* › **Mobile and desktop applications** › *Custom redirect URI* › the address below › **Configure**.
Allow public client flows | Same page, bottom › *Advanced settings* › **Allow public client flows: Yes** › **Save**.
Add the permissions | *API permissions* › *Add a permission* › *Microsoft Graph* › **Delegated permissions** › tick the table below › **Add permissions**.
Grant consent | **Grant admin consent for <your tenant>** › *Yes*. Every line shows a green tick.
```

The redirect URI of step 3, with your application id at the end:

```text
ms-appx-web://microsoft.aad.brokerplugin/<application (client) id>
```

**Delegated permissions** (Microsoft Graph):

| Permission | Export | Import | Why |
|---|:-:|:-:|---|
| `MailboxFolder.Read` | ✓ | | Read the folder tree |
| `MailboxFolder.ReadWrite` | | ✓ | Create the target folders |
| `MailboxItem.Read` | ✓ | ✓ | List the items |
| `MailboxItem.Export` | ✓ | | Export the items |
| `MailboxItem.ImportExport` | | ✓ | Import (covers export too) |
| `Mail.Read` | ✓ | ✓ | Subjects while browsing, date filter |
| `User.Read.All` | ○ | ○ | Optional: finds the archive by itself |
| `Mail.Read.Shared` | ○ | | Optional: subjects while browsing a shared mailbox |

> [!TIP]
> **Export and import?** Take the *Import* column. Every permission is explained in the [Reference guide](MailboxTransfer-Guide.md).

<details>
<summary>Importing .eml files with the Exchange conversion?</summary>

Add `Mail.ReadWrite`. The tool creates a draft, exports it, then deletes its own draft.

</details>

<!-- icon: lock -->
## 6. Add a certificate (only if needed)

**For:** import into another mailbox, copy, scheduled jobs. Skip this chapter otherwise.

### 6.1 Where will the certificate live?

| The tool runs… | Store | Who can use the key | Go to |
|---|---|---|---|
| On a workstation, by one operator, in the console | `CurrentUser\My` | That operator only | 6.2 |
| On a server, as a scheduled task or by several operators | `LocalMachine\My` | The accounts you name, and the server's admins | 6.3 |

The tool looks in `CurrentUser\My` first, then in `LocalMachine\My`. The configuration is the same for both (chapter 8).

### 6.2 Workstation: create it in the operator's session

> [!IMPORTANT]
> Run this **in the operator's own Windows session**, on the PC that runs the tool. The private key is created there and cannot be exported.

```powershell
$params = @{
    Subject           = 'CN=MailboxTransfer'
    CertStoreLocation = 'Cert:\CurrentUser\My'
    Provider          = 'Microsoft Software Key Storage Provider'
    KeyAlgorithm      = 'RSA'
    KeyLength         = 4096
    HashAlgorithm     = 'SHA384'
    KeyUsage          = 'DigitalSignature'
    KeyExportPolicy   = 'NonExportable'
    NotAfter          = (Get-Date).AddMonths(12)
}
$cert = New-SelfSignedCertificate @params
Export-Certificate -Cert $cert -FilePath "$HOME\Desktop\MailboxTransfer.cer"
$cert.Thumbprint      # the third value: write it down
```

You get `MailboxTransfer.cer` on the desktop. It holds the **public** part only: safe to send by mail.

<details>
<summary>Why these settings?</summary>

| Setting | Value | Why |
|---|---|---|
| Key | RSA 4096 | The strongest key Entra ID accepts for an app certificate. Elliptic curve (ECC) keys are not accepted. |
| Provider | Microsoft Software Key Storage Provider | The modern Windows key store (CNG). Older stores cannot make every signature that the sign-in may use. |
| Export | Not exportable | The private key cannot be copied off the machine, even by its owner. |
| Certificate hash | SHA-384 | Signs the certificate itself. Entra ID reads only the public key, so this changes little. |
| Sign-in signature | SHA-256 | Set by Microsoft for every sign-in. It cannot be changed, and it matches a 4096-bit key. |
| Lifetime | 12 months | Shorter is safer. Plan the renewal (chapter 11). |

</details>

### 6.3 Server: create it in the machine store

On the server, in **PowerShell 7 run as administrator**. Same key settings as 6.2; only the store changes, and you choose who may use the private key.

```powershell
$params = @{
    Subject           = 'CN=MailboxTransfer'
    CertStoreLocation = 'Cert:\LocalMachine\My'
    Provider          = 'Microsoft Software Key Storage Provider'
    KeyAlgorithm      = 'RSA'
    KeyLength         = 4096
    HashAlgorithm     = 'SHA384'
    KeyUsage          = 'DigitalSignature'
    KeyExportPolicy   = 'NonExportable'
    NotAfter          = (Get-Date).AddMonths(12)
}
$cert = New-SelfSignedCertificate @params

# Allow the account that runs the tool to use the private key (repeat for each account or group)
$account = 'CONTOSO\gmsa-mbt$'
$key  = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
$file = Join-Path $env:ProgramData "Microsoft\Crypto\Keys\$($key.Key.UniqueName)"
$acl  = Get-Acl -LiteralPath $file
$acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($account, 'Read', 'Allow'))
Set-Acl -LiteralPath $file -AclObject $acl

Export-Certificate -Cert $cert -FilePath "$HOME\Desktop\MailboxTransfer.cer"
$cert.Thumbprint      # the third value: write it down
```

```steps
Pick the account | For a scheduled task, a **group managed service account** (gMSA): no password to store or rotate. For operators, a small AD group.
Grant only Read | The account can sign with the key. It cannot export it or change its rights.
Allow the scheduled task | A scheduled task account also needs **Log on as a batch job** (local security policy or GPO).
Check | `certlm.msc` › *Personal* › *Certificates* › the certificate › *All Tasks* › **Manage Private Keys**: the account is listed with *Read*.
```

> [!CAUTION]
> Every **administrator of the server** can also use the key, and so reach every mailbox in scope. Keep that group small, or limit the mailboxes (chapter 7).

### 6.4 Upload it and add the rights

```steps
Upload | App registration › *Certificates & secrets* › *Certificates* › **Upload certificate** › `MailboxTransfer.cer` › **Add**.
Add the application permissions | *API permissions* › *Add a permission* › *Microsoft Graph* › **Application permissions** › tick the table below.
Grant consent, or scope | **Grant admin consent** for all mailboxes, **or** skip it and limit the mailboxes (chapter 7).
```

**Application permissions** (Microsoft Graph):

| Permission | Export | Import, copy |
|---|:-:|:-:|
| `MailboxFolder.Read.All` | ✓ | |
| `MailboxFolder.ReadWrite.All` | | ✓ |
| `MailboxItem.Read.All` | ✓ | ✓ |
| `MailboxItem.Export.All` | ✓ | |
| `MailboxItem.ImportExport.All` | | ✓ |
| `Mail.Read` | ✓ | ✓ |
| `User.Read.All` | ○ | ○ |

<!-- icon: target -->
## 7. Limit the application to some mailboxes (optional)

Admin consent opens **every mailbox**. To allow only some, an Exchange admin gives the same rights through **Exchange RBAC for Applications**, limited to a management scope.

```steps
Do not consent | Leave the application permissions of chapter 6 without admin consent.
Create the scope | For example, the mailboxes whose `CustomAttribute1` is `MailboxTransfer`.
Assign the roles | One Exchange role per permission, on that scope.
Test | `Test-ServicePrincipalAuthorization` must say **InScope: True** for each mailbox.
```

The four commands and the role table are in the [Reference guide, Sign-in and permissions](MailboxTransfer-Guide.md). A change takes **30 minutes to 2 hours** to apply.

> [!WARNING]
> If the same permission is also consented in Entra, the scope no longer limits anything: the rights add up.

<!-- icon: file -->
## 8. Write the configuration

On the operator's PC, create **`config\MailboxTransfer.config.local.psd1`** in the tool's folder:

```powershell
@{
    Tenant = @{
        TenantId = '<directory (tenant) id>'
        ClientId = '<application (client) id>'
    }

    # Only with a certificate (chapter 6)
    Auth = @{
        AppClientId           = '<application (client) id>'
        CertificateThumbprint = '<thumbprint>'
    }
}
```

The console reads it at every start: nobody types the ids again.

<!-- icon: check -->
## 9. Check

```steps
Open the console | Double-click `Start-MailboxTransferConsole.cmd`.
Read the Setup page | Every light is green.
Sign in | **Me**: the Windows sign-in window opens. **The application**: no window.
Choose a task | The mailbox appears.
```

![The Setup page. 1: the box This computer, with its lights. 2: the box Sign-in. 3: the box Files and folders. 4: the button Choose a task](images/console-setup-light.png)

<!-- icon: lifebuoy -->
## 10. If it fails

| You see | Cause | Fix |
|---|---|---|
| `AADSTS50011` | Redirect URI missing or wrong | Chapter 5, step 3: check the id at the end |
| `AADSTS7000218` | Public client flows off | Chapter 5, step 4 |
| `AADSTS50105` | The person is not assigned | Chapter 2, *Limit who can use Me* |
| `403` naming a permission | Permission or consent missing | Chapter 5 or 6 |
| `403` on an import into a shared mailbox | Me cannot write there | Use the certificate (chapter 6) |
| `403 ErrorAccessDenied` with a certificate | Mailbox outside the RBAC scope | Chapter 7, or wait up to 2 hours |
| `404` on another mailbox | No FullAccess, or not applied yet | FullAccess takes up to 60 minutes |
| `Keyset does not exist` or access denied on the key (server) | The account cannot read the private key | Chapter 6.3: grant *Read* to that account |
| The certificate sign-in fails after months | Certificate expired | Chapter 11 |

<!-- icon: refresh -->
## 11. Renew the certificate

The console does not warn you. Put a reminder in your calendar.

```powershell
Get-ChildItem Cert:\CurrentUser\My, Cert:\LocalMachine\My | Where-Object Subject -eq 'CN=MailboxTransfer' |
    Format-Table PSParentPath, NotAfter, Thumbprint
```

```steps
Create a new one | Chapter 6.2 (workstation) or 6.3 (server), on the same machine. On a server, grant the key again.
Upload it | Chapter 6.4, step 1. Keep the old one until the new one works.
Update the configuration | Put the new thumbprint in `CertificateThumbprint` (chapter 8).
Remove the old one | From the app registration, then from the PC.
```

<!-- icon: server -->
## 12. Exchange Server (on-premises): reading and writing

> For the **Exchange administrator**. Only needed to **read** mailboxes of an Exchange Server (2016, 2019 or Subscription Edition), to export, browse or copy them, or to **write** into them: an import, or a copy. No app registration, no Microsoft Graph for that side. About 10 minutes.

The tool talks to **Exchange Web Services (EWS)** with a **Windows account**, by Kerberos, else NTLM. It reaches each mailbox, to read it or to write into it, in one of two ways:

| | Impersonation (recommended) | Full Access |
|---|---|---|
| Right | The role `ApplicationImpersonation`, limited by a **management scope** | `FullAccess` on each mailbox |
| Good for | Many mailboxes, one right for all | One or two mailboxes |
| Option of the tool, to write | `-TargetAccess Impersonation` (default) | `-TargetAccess FullAccess` |
| Option of the tool, to read | `-SourceAccess Impersonation` (default) | `-SourceAccess FullAccess` |

**Reading needs no write right.** The same account can serve both directions, read and write: the rights below are the same. Give the account the scope or the permission of the mailboxes to read, and of the mailboxes to fill. Reading and writing are two connections: the server to read (`-SourceServer`) and the server to write (`-TargetServer`) may be the same or two different servers, and each has its own account (`-SourceCredential`, `-TargetCredential`).

Migrating from an Exchange Server to Microsoft 365 needs this chapter for the **read** side only. The Microsoft 365 side is the app registration of chapters 4 to 7.

### 12.1 Create the service account

An ordinary Active Directory user. It needs **no mailbox**.

```powershell
New-ADUser -Name 'svc-mailboxtransfer' -UserPrincipalName 'svc-mailboxtransfer@contoso.com' `
    -AccountPassword (Read-Host -AsSecureString 'Password') -Enabled $true
```

### 12.2 Give it the right (Exchange Management Shell)

**Impersonation**, limited to the mailboxes you mark. The same scope and role serve the mailboxes to **read** and the mailboxes to **write**: mark each mailbox the tool must open, whichever way:

```powershell
# The scope: only the mailboxes whose CustomAttribute1 is MailboxTransfer
New-ManagementScope -Name 'MailboxTransfer targets' -RecipientRestrictionFilter "CustomAttribute1 -eq 'MailboxTransfer'"

# The right, on that scope only
New-ManagementRoleAssignment -Name 'MailboxTransfer impersonation' -Role ApplicationImpersonation `
    -User 'svc-mailboxtransfer' -CustomRecipientWriteScope 'MailboxTransfer targets'

# Mark each mailbox to read or to fill
Set-Mailbox 'alex@contoso.com' -CustomAttribute1 'MailboxTransfer'
```

Check what the account has:

```powershell
Get-ManagementRoleAssignment -Role ApplicationImpersonation | Format-Table Name, RoleAssignee, CustomRecipientWriteScope
Get-Mailbox -Filter "CustomAttribute1 -eq 'MailboxTransfer'" | Format-Table Name, PrimarySmtpAddress
```

**Or Full Access**, mailbox by mailbox:

```powershell
Add-MailboxPermission 'alex@contoso.com' -User 'svc-mailboxtransfer' -AccessRights FullAccess -AutoMapping $false
```

> [!IMPORTANT]
> A new right is not seen at once. Impersonation: a few minutes. Full Access: up to **2 hours** (cache of the mailbox server). The archive of a mailbox just enabled can stay unseen by EWS until the application pool `MSExchangeServicesAppPool` is recycled.

### 12.3 Check EWS

```powershell
Get-WebServicesVirtualDirectory | Format-List Server, InternalUrl, ExternalUrl, WindowsAuthentication
```

```steps
Windows authentication | `WindowsAuthentication` is `True` (the default).
The address | The tool takes the server name (`mail.contoso.com`) and adds `/EWS/Exchange.asmx`. **https only.**
The certificate | The PC that runs the tool must **trust** the certificate of that address: issuer in the trusted roots, the name in the certificate.
```

### 12.4 Run the tool as that account

The tool signs in to Exchange as **the Windows account that runs it**, unless you give it another account. **A password is never saved**, not in the configuration, not in a job, not in a batch file or its CSV.

| How it runs | What to do |
|---|---|
| The console, as the account | Start it as the account: Shift + right-click `Start-MailboxTransferConsole.cmd` › **Run as different user**. |
| The console, another account | On the page, choose **Another account** (**Sign in as**) and type its name (`CONTOSO\svc-mailboxtransfer`) and its password. The password stays in memory and is never saved; the console asks for it again when you continue such a job. For a mailbox to **read**, it is on the **From** page; for a mailbox to **write**, choose **On an Exchange Server** on the *Into which mailbox?* page and start the console as the account. |
| A command, now | `-SourceServer mail.contoso.com -SourceCredential (Get-Credential)` to read, `-TargetServer mail.contoso.com -TargetCredential (Get-Credential)` to write. |
| A command under another account | `runas /netonly /user:CONTOSO\svc-mailboxtransfer "pwsh -File C:\Tools\MailboxTransfer\Invoke-MailboxTransfer.ps1 ..."`: Windows asks for the password, the tool is not given it. |
| A scheduled task, a batch | The task runs as the service account (or a gMSA). No `-SourceCredential`, no `-TargetCredential`: a batch refuses them. |

Reading, from an Exchange Server into a store and PST files:

```powershell
.\Invoke-MailboxTransfer.ps1 -Mode Export -SourceServer mail.contoso.com -MailboxId alex@contoso.com `
    -Mailbox All -StorePath D:\stores\alex -OutputPst D:\pst\alex.pst
```

Writing, from a store into an Exchange Server:

```powershell
.\Invoke-MailboxTransfer.ps1 -Mode Import -StorePath D:\stores\alex -TargetServer mail.contoso.com `
    -MailboxId alex@contoso.com -TargetRoot 'From Microsoft 365'
```

Each mailbox is named by its **SMTP address**. `-Mailbox Archive` reads or writes its archive (In-Place archive, enabled first with `Enable-Mailbox -Archive`); `-Mailbox All` reads the Primary and the Archive. A mailbox of an Exchange Server has no auxiliary archive.

### 12.5 More than 4 workers (optional)

`-Concurrency` is 4 by default. With an Exchange Server on every side the tool reads or writes (`-SourceServer` for an export, `-TargetServer` for an import, both for a copy), it accepts up to **16**. Exchange Online keeps its limit of 4: a copy between an Exchange Server and Exchange Online stays at 4.

- **The PC that runs the tool needs spare CPU.** Decoding the answers of Exchange is the heavy part; beyond 4 workers more speed comes only if the processor is not already busy.
- **Each worker is one more concurrent EWS connection of the account.** The throttling policy of the account counts them (`EwsMaxConcurrency`); once it is reached Exchange answers `ErrorServerBusy`, the tool waits and lowers its workers. For a long transfer, give the service account a policy of its own. The values below are an example: adapt them to your own policy, and check them with `Get-ThrottlingPolicy`.

```powershell
New-ThrottlingPolicy MbtTransfer -EwsMaxConcurrency 50 -EwsMaxBurst Unlimited -EwsRechargeRate Unlimited -EwsCutoffBalance Unlimited
Set-ThrottlingPolicyAssociation -Identity svc-mailboxtransfer -ThrottlingPolicy MbtTransfer
```

A policy applies after a few minutes (the cache of the mailbox servers). Start with 8 workers and look at the *retries* and the throttling lines of the run before going higher.

### 12.6 If it fails

| You see | Cause | Fix |
|---|---|---|
| `Exchange refused the sign-in of ...` (401) | Wrong account or password, or Windows authentication off on EWS | 12.1, 12.3 |
| `... may not impersonate ...` | No `ApplicationImpersonation`, or the mailbox is outside the scope | 12.2: mark the mailbox, wait a few minutes |
| `... cannot open the mailbox ...` with `-TargetAccess FullAccess` or `-SourceAccess FullAccess` | No Full Access yet | 12.2: wait up to 2 hours |
| `Exchange has no mailbox ...` | Not the primary SMTP address | `Get-Mailbox <name> | Select PrimarySmtpAddress` |
| `Exchange cannot reach the server of ...` (`ServerLocatorError`) | The mailbox database is not mounted, or the server is down | `Get-MailboxDatabase -Status`, the DAG |
| `The archive of ... cannot be found` | No archive, or enabled just now | `Enable-Mailbox -Archive`; recycle `MSExchangeServicesAppPool` |
| `The certificate of ... must be trusted` | The PC does not trust the EWS certificate | 12.3 |
| `Kerberos sign-in refused, Windows authentication continues with NTLM` (a warning, the run goes on) | The name of the server is a load balancer and its Kerberos service account (alternate service account) is not in step with the servers | Check the Kerberos setup of the name: the service principal names (`setspn -Q HTTP/<name>`) and the alternate service account (`Get-ClientAccessService -WithAlternateServiceAccountConfiguration`, `RollAlternateServiceAccountPassword.ps1`); until then the tool uses NTLM |
| `-Concurrency 8: Exchange Online allows 4 concurrent requests per mailbox ...` | More than 4 workers asked, and a side of the run is Exchange Online | Use 4, or an Exchange Server on every side (12.5) |
