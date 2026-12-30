---
title: Mailbox Transfer
subtitle: Setup guide
version: 1.7.0
author: Nicolas Fabert
updated: 2026-12-30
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

<!-- flow: key user mail -->
- **App registration**: created once, by you
- *consent*: you choose the rights
- **Sign-in**: a person, or a certificate
- *token*: 1 hour, renewed
- **Mailboxes**: only those allowed

> [!IMPORTANT]
> **The app registration is not an account.** It has no password and no mailbox. It is the name and the list of rights the tool may ask for. Who actually signs in is explained in the next chapter.

<!-- steps -->
1. **Register the app**: chapter 4 (script) **or** chapter 5 (portal). 5 to 15 minutes.
2. **Add a certificate**: chapter 6. **Only** to write into another mailbox, to copy, or for scheduled jobs. Already done if the script ran with `-AppOnly`.
3. **Write the configuration**: chapter 8. One small file on the operator's PC.
4. **Check**: chapter 9. The console shows green lights.

<!-- icon: people -->
## 2. Who signs in, and what it can reach

The tool has **two ways to sign in**. The console names them **Me** and **The application (certificate)**. Microsoft gives each one **its own list of permissions**:

![Two ways to sign in. Me, with delegated permissions: you sign in with your work account, the tool opens what you can open in Outlook, a permission looks like MailboxItem.Read. The application, with application permissions: nobody signs in, a certificate does, it opens every mailbox or only those on a list you make, a permission looks like MailboxItem.Read.All](images/permissions-choose-light.png)

| | **Me** | **The application** |
|---|---|---|
| Its list in the Entra portal | **Delegated permissions** | **Application permissions** |
| Who signs in | The operator, with their own work account | Nobody: the certificate proves the identity |
| Sign-in window | Yes, the Windows one (MFA, Conditional Access) | No |
| What limits the reach | The operator's own Exchange rights | The consent, or an Exchange RBAC scope |
| Their own mailbox | ✓ export and import | ✓ |
| Shared mailbox with FullAccess | ✓ export only, primary only | ✓ export and import |
| Any other mailbox | — | ✓ every mailbox, unless scoped |
| Copy to another mailbox | — | ✓ |
| Scheduled or bulk jobs | — | ✓ |
| Certificate needed | No | Yes (chapter 6) |

> [!IMPORTANT]
> **Never mix the two lists.** A delegated permission does nothing for the application. An application permission does nothing for Me. Fill only the list of the sign-in you use, or both lists if you use both.

### Almost the same names

| | **Me**: delegated | **The application**: application |
|---|---|---|
| Folders and items of the mailbox | No ending: `MailboxItem.Read` | Ends in `.All`: `MailboxItem.Read.All` |
| Messages: the exception | `Mail.Read`: your own mailbox | **Also** `Mail.Read`, with no `.All`: every mailbox |
| Subjects of a shared mailbox | `Mail.Read.Shared` | Nothing more: `Mail.Read` is enough |
### Me: the tool acts as the person

The operator signs in with the account they use for Outlook. **No admin account is needed to run the tool.**

The tool can do only what **both** allow:

<!-- flow: key user check -->
- **Delegated permissions**: what you consented to
- *AND*: both are needed
- **The person's rights**: their mailbox, their FullAccess
- *gives*
- **What the tool can do**: never more than the person

Three consequences:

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

<!-- steps -->
1. **Open the enterprise application**: *Entra ID* › *Enterprise apps* › **Mailbox Transfer** › *Properties*.
2. **Require assignment**: *Assignment required?* › **Yes** › *Save*.
3. **Add the operators**: *Users and groups* › *Add user/group* › the operators, or their group.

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

**5 minutes.** The script is in the `setup` folder of the release ZIP, signed like the tool.

**Get ready**, once per PC:

<!-- steps -->
1. **PowerShell 7.6 or later**: `winget install Microsoft.PowerShell`
2. **The Microsoft module**: `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`
3. **Unblock the files of the ZIP**: from the folder of the tool, `Get-ChildItem . -Recurse -File -Force | Unblock-File`

**Then run it** in PowerShell 7, from the folder of the tool. One line is enough: the second one for **Me**, the third one for **Me and the application**.

```powershell
.\setup\New-MbtAppRegistration.ps1 -WhatIf      # shows what it would do
.\setup\New-MbtAppRegistration.ps1              # Me: export and import
.\setup\New-MbtAppRegistration.ps1 -AppOnly     # Me and the application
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

It prints the configuration to paste. **Skip chapters 5 and 6** and go to [chapter 8](#8-write-the-configuration).

<!-- icon: settings -->
## 5. Register the app in the portal

**15 minutes.** Same result as the script: skip this chapter if the script ran.

Open [entra.microsoft.com](https://entra.microsoft.com). In the menu on the left: **Entra ID** › **App registrations**.

> [!NOTE]
> The pictures show the portal of December 2026. Microsoft moves a button now and then: look for the same words.

### Step 1 · Create the app

1. Click **New registration**.

<img src="images/setup-portal-app-registrations.png" width="620" alt="The page App registrations. New registration is the first button, at the top left">

2. **Name**: type `Mailbox Transfer`.
3. **Supported account types**: keep **Single tenant only**.
4. **Redirect URI**: leave it empty.
5. Click **Register**.

<img src="images/setup-portal-register.png" width="620" alt="The page Register an application, with the name typed. Register is at the bottom">

### Step 2 · Copy two numbers

The page **Overview** opens. Copy two of its numbers into a note: you need them in chapter 8.

![Overview: copy the Application (client) ID, it goes into the configuration as ClientId; copy the Directory (tenant) ID, it goes in as TenantId; the Object ID is not needed](images/setup-two-ids-light.png)

### Step 3 · Add the address of the sign-in window

1. In the menu of the app, click **Authentication**, then **Add Redirect URI**.

<img src="images/setup-portal-authentication.png" width="620" alt="The page Authentication. Add Redirect URI is on the right">

2. Find the **last** tile, **Mobile and desktop applications** (Windows, UWP, Console), and click its **Select**.

<img src="images/setup-portal-platform.png" width="620" alt="The page Select a platform. The tile to choose is the last one, Mobile and desktop applications">

3. Tick nothing. In the **empty box**, type this address, with your application id at the end:

```text
ms-appx-web://microsoft.aad.brokerplugin/<application (client) id>
```

4. Click **Configure**.

### Step 4 · Allow the sign-in window

1. Still in **Authentication**, open the tab **Settings**. If you do not see it, click **…** at the end of the tabs.
2. **Allow public client flows**: switch it to **Enabled**.
3. Click **Save**.

<img src="images/setup-portal-public-client.png" width="620" alt="Authentication, tab Settings: Allow public client flows is Enabled. Save is at the bottom">

> [!NOTE]
> An older version of this page says *Add a platform* instead of *Add Redirect URI*, and shows *Allow public client flows* at its bottom, without tabs.

### Step 5 · Choose the permissions of Me

1. In the menu of the app, click **API permissions**, then **Add a permission**, then **Microsoft Graph**.

<img src="images/setup-portal-api-permissions.png" width="620" alt="The page API permissions. Add a permission and Grant admin consent are at the bottom right">

2. The portal asks which list. For **Me**, click **Delegated permissions**.

<img src="images/setup-portal-two-lists.png" width="620" alt="The question of the portal: Delegated permissions, for the signed-in user (Me), or Application permissions, without a signed-in user (the application)">

3. Type a name in the search box, open its group, tick the permission. Do it again for each one.
4. Click **Add permissions**.

<img src="images/setup-portal-delegated-list.png" width="620" alt="The delegated list, filtered on MailboxItem, with MailboxItem.Export and MailboxItem.Read ticked. No name ends in .All">

**Which ones?** It depends on what the operators do:

![The delegated permissions of Me. Browse: MailboxFolder.Read, MailboxItem.Read, optional Mail.Read. Export: the same, and MailboxItem.Export. Import into your own mailbox: MailboxFolder.ReadWrite, MailboxItem.Read, MailboxItem.ImportExport. A shared mailbox: Mail.Read.Shared for its subjects, and no import. Optional: User.Read.All, Mail.ReadWrite](images/permissions-delegated-light.png)

The same list as a table, to copy the names. **Delegated permissions** (Microsoft Graph):

| Permission | Export | Import | Why |
|---|:-:|:-:|---|
| `MailboxFolder.Read` | ✓ | | Read the folder tree |
| `MailboxFolder.ReadWrite` | | ✓ | Create the target folders |
| `MailboxItem.Read` | ✓ | ✓ | List the items |
| `MailboxItem.Export` | ✓ | | Export the items |
| `MailboxItem.ImportExport` | | ✓ | Import (covers export too) |
| `Mail.Read` | ○ | ○ | Recommended: subjects while browsing, a period, `.eml` files |
| `Mail.Read.Shared` | ○ | | Optional: subjects while browsing a shared mailbox |
| `User.Read.All` | ○ | ○ | Optional: finds the archive by itself |

The portal added `User.Read` by itself: leave it.

### Step 6 · Say yes for the company

1. Click **Grant admin consent for** *your company*, then **Yes**.
2. Check: every line shows a green tick.

> [!TIP]
> **Export and import?** Take the *Import* column. Every permission is explained in the [Reference guide](MailboxTransfer-Guide.md).

<details>
<summary>Importing .eml files with the Exchange conversion?</summary>

Add `Mail.ReadWrite`. The tool creates a draft, exports it, then deletes its own draft.

</details>

<!-- icon: lock -->
## 6. Add a certificate (only if needed)

**For:** import into another mailbox, copy, scheduled jobs. **Skip this chapter** otherwise, and also if the script ran with `-AppOnly`: it did all of this.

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

<!-- steps -->
1. **Pick the account**: for a scheduled task, a **group managed service account** (gMSA): no password to store or rotate. For operators, a small AD group.
2. **Grant only Read**: the account can sign with the key. It cannot export it or change its rights.
3. **Allow the scheduled task**: a scheduled task account also needs **Log on as a batch job** (local security policy or GPO).
4. **Check**: `certlm.msc` › *Personal* › *Certificates* › the certificate › *All Tasks* › **Manage Private Keys**: the account is listed with *Read*.

> [!CAUTION]
> Every **administrator of the server** can also use the key, and so reach every mailbox in scope. Keep that group small, or limit the mailboxes (chapter 7).

### 6.4 Upload it and add the rights

**First, the certificate.**

1. In the menu of the app, click **Certificates & secrets**. On the tab **Certificates**, click **Upload certificate**.

<img src="images/setup-portal-certificates.png" width="620" alt="The page Certificates and secrets, tab Certificates. Upload certificate is above the list">

2. Choose `MailboxTransfer.cer`, then click **Add**.

<img src="images/setup-portal-upload.png" width="620" alt="The panel Upload certificate: the file to choose, a description, and Add at the bottom">

**Then, the permissions of the application.**

3. **API permissions** › **Add a permission** › **Microsoft Graph**. This time, click **Application permissions**.
4. Tick the names below, then click **Add permissions**.

<img src="images/setup-portal-application-list.png" width="620" alt="The application list, filtered on MailboxItem, with MailboxItem.Export.All and MailboxItem.Read.All ticked. Every name ends in .All">

![The application permissions. Browse: MailboxFolder.Read.All, MailboxItem.Read.All, Mail.Read. Export: MailboxFolder.Read.All, MailboxItem.Read.All, MailboxItem.Export.All, optional Mail.Read. Import and copy: MailboxFolder.ReadWrite.All, MailboxItem.Read.All, MailboxItem.ImportExport.All. Mail.Read has no .All and still opens every mailbox. Optional: User.Read.All, Mail.ReadWrite](images/permissions-application-light.png)

The same list as a table, to copy the names. **Application permissions** (Microsoft Graph):

| Permission | Export | Import, copy |
|---|:-:|:-:|
| `MailboxFolder.Read.All` | ✓ | |
| `MailboxFolder.ReadWrite.All` | | ✓ |
| `MailboxItem.Read.All` | ✓ | ✓ |
| `MailboxItem.Export.All` | ✓ | |
| `MailboxItem.ImportExport.All` | | ✓ |
| `Mail.Read` | ✓ | ✓ |
| `User.Read.All` | ○ | ○ |

**Last, the consent.** You choose which mailboxes the application may open:

5. **Every mailbox**: click **Grant admin consent for** *your company*, then **Yes**. Every line shows a green tick.
6. **Only some mailboxes**: do **not** consent. Go to chapter 7.

<img src="images/setup-portal-consent.png" width="620" alt="After the consent: a message says it was granted, and every line of the list shows Granted, with a green tick">

> [!TIP]
> **Which list is a permission in?** On the page **API permissions**, read the column **Type**: *Delegated* is for Me, *Application* is for the application. `Mail.Read` may be there twice, once for each.

<img src="images/setup-portal-types.png" width="620" alt="An app that uses both sign-ins. The column Type says Delegated or Application on each line. Mail.Read is there twice">

<!-- icon: target -->
## 7. Limit the application to some mailboxes (optional)

Admin consent opens **every mailbox**. To allow only some, an Exchange admin gives the same rights through **Exchange RBAC for Applications**, limited to a management scope.

<!-- steps -->
1. **Do not consent**: leave the application permissions of chapter 6 without admin consent.
2. **Create the scope**: for example, the mailboxes whose `CustomAttribute1` is `MailboxTransfer`. Take an attribute your organisation does not use yet.
3. **Assign the roles**: one Exchange role per permission, on that scope.
4. **Test**: `Test-ServicePrincipalAuthorization` must say **InScope: True** for each mailbox.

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

<!-- steps -->
1. **Open the console**: double-click `Start-MailboxTransferConsole.cmd`.
2. **Read the Setup page**: every light is green.
3. **Sign in**: with **Me**, the Windows sign-in window opens. With **The application**, no window.
4. **Choose a task**: the mailbox appears.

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

<!-- steps -->
1. **Create a new one**: chapter 6.2 (workstation) or 6.3 (server), on the same machine. On a server, grant the key again.
2. **Upload it**: chapter 6.4, first part. Keep the old one until the new one works.
3. **Update the configuration**: put the new thumbprint in `CertificateThumbprint` (chapter 8).
4. **Remove the old one**: from the app registration, then from the PC.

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

> [!WARNING]
> `Set-Mailbox -CustomAttribute1` **replaces** the value this attribute already has. This command lists the mailboxes that have one: `Get-Mailbox -ResultSize Unlimited -Filter 'CustomAttribute1 -ne $null' | Format-Table Name, CustomAttribute1`. If your organisation uses it, take a free one (`CustomAttribute2` to `CustomAttribute15`), in the scope and in the mark.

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

<!-- steps -->
1. **Windows authentication**: `WindowsAuthentication` is `True` (the default).
2. **The address**: the tool takes the server name (`mail.contoso.com`) and adds `/EWS/Exchange.asmx`. **https only.**
3. **The certificate**: the PC that runs the tool must **trust** the certificate of that address: issuer in the trusted roots, the name in the certificate.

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

### 12.5 A long transfer: lift the limits of Exchange

Exchange Server gives each mailbox a **budget of server time** (its throttling policy). With the default policy, a big transfer uses it up in a few minutes. Exchange then answers `ErrorServerBusy`, the tool waits **5 minutes**, and so on. Nothing is lost, but the transfer is several times slower.

For the time of the transfer, create a policy without this budget. The values are an example: adapt them to your servers.

```powershell
New-ThrottlingPolicy MbtTransfer -EwsMaxConcurrency 50 -EwsMaxBurst Unlimited -EwsRechargeRate Unlimited -EwsCutoffBalance Unlimited
```

**Who gets this policy depends on the right given in 12.2:**

| Right | Give the policy to |
|---|---|
| Impersonation | **Each mailbox** read or filled. On the service account it changes nothing. |
| Full Access | The **service account**. |

```powershell
# Impersonation: every mailbox of the scope
Get-Mailbox -ResultSize Unlimited -Filter "CustomAttribute1 -eq 'MailboxTransfer'" | Set-ThrottlingPolicyAssociation -ThrottlingPolicy MbtTransfer

# Full Access: the service account
Set-ThrottlingPolicyAssociation -Identity svc-mailboxtransfer -ThrottlingPolicy MbtTransfer
```

A policy applies after a few minutes (the cache of the mailbox servers). Once the transfer is over, put the default policy back:

```powershell
Get-Mailbox -ResultSize Unlimited -Filter "CustomAttribute1 -eq 'MailboxTransfer'" | Set-ThrottlingPolicyAssociation -ThrottlingPolicy $null
Set-ThrottlingPolicyAssociation -Identity svc-mailboxtransfer -ThrottlingPolicy $null
Remove-ThrottlingPolicy MbtTransfer
```

**More than 4 workers (optional).** `-Concurrency` is 4 by default. With an Exchange Server on every side the tool reads or writes (`-SourceServer` for an export, `-TargetServer` for an import, both for a copy), it accepts up to **16**. Exchange Online keeps its limit of 4: a copy between an Exchange Server and Exchange Online stays at 4.

- **The PC that runs the tool needs spare CPU.** Decoding the answers of Exchange is the heavy part; beyond 4 workers more speed comes only if the processor is not already busy.
- **Each worker uses the budget too.** Without the policy above, more workers only empty it sooner.
- Start with 8 workers and look at the *retries* and the throttling lines of the run before going higher.

### 12.6 If it fails

| You see | Cause | Fix |
|---|---|---|
| `Exchange refused the sign-in of ...` (401) | Wrong account or password, or Windows authentication off on EWS | 12.1, 12.3 |
| `... may not impersonate ...` | No `ApplicationImpersonation`, or the mailbox is outside the scope | 12.2: mark the mailbox, wait a few minutes |
| `... cannot open the mailbox ...` with `-TargetAccess FullAccess` or `-SourceAccess FullAccess` | No Full Access yet | 12.2: wait up to 2 hours |
| `Exchange has no mailbox ...` | Not the primary SMTP address | `Get-Mailbox <name> | Select PrimarySmtpAddress` |
| `Exchange cannot reach the server of ...` (`ServerLocatorError`) | The mailbox database is not mounted, or the server is down | `Get-MailboxDatabase -Status`, the DAG |
| `throttled: ... 503 ... Retry-After 300 s`, again and again | The budget of the default throttling policy is used up | 12.5 |
| `The archive of ... cannot be found` | No archive, or enabled just now | `Enable-Mailbox -Archive`; recycle `MSExchangeServicesAppPool` |
| `The certificate of ... must be trusted` | The PC does not trust the EWS certificate | 12.3 |
| `Kerberos sign-in refused, Windows authentication continues with NTLM` (a warning, the run goes on) | The name of the server is a load balancer and its Kerberos service account (alternate service account) is not in step with the servers | Check the Kerberos setup of the name: the service principal names (`setspn -Q HTTP/<name>`) and the alternate service account (`Get-ClientAccessService -WithAlternateServiceAccountConfiguration`, `RollAlternateServiceAccountPassword.ps1`); until then the tool uses NTLM |
| `-Concurrency 8: Exchange Online allows 4 concurrent requests per mailbox ...` | More than 4 workers asked, and a side of the run is Exchange Online | Use 4, or an Exchange Server on every side (12.5) |
