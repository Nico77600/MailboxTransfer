---
title: Mailbox Transfer
subtitle: User guide
version: 1.7.0
author: Nicolas Fabert
updated: 2026-12-30
requires: PowerShell 7.6+
scope: Export only reads · Import only adds
---

# Mailbox Transfer — User guide

> This guide takes you through the console, task by task and page by page. Each step says what to do, what you should see, and what to do if not. Every setting and format is in the [Reference guide](MailboxTransfer-Guide.md). The admin's part is in the [Setup guide](MailboxTransfer-Setup.md).

> [!WARNING]
> **Stop and ask.** If a step does not go as written, do not guess and do not click again and again. Take a photo of the screen and call your admin. Export never changes a mailbox. Import adds to a real mailbox: do your first import into a **test mailbox**.

<!-- icon: flow -->
## 1. Start here

| | |
|---|---|
| **For** | the operator: the person who runs the tool |
| **Time** | 5 minutes to read |
| **You get** | the task you need, and the path every task follows |

![Three ideas: a mailbox (Primary and Archive); a PST file or an export store, checked and in parts; another mailbox, which only gets new items](images/readme-why-light.png)

### Which task is mine?

| I want to… | Task | Changes a mailbox? | Chapter |
|---|---|---|---|
| keep a copy of a mailbox, or some folders, on my disk | **Browse and export** | No, it only reads | 4 |
| put a PST file, an export or `.eml` files into a mailbox | **Import** | Yes, it only adds | 5 |
| do an import or an export for many mailboxes, from one list | **Many mailboxes** | An import only adds; an export only reads | 9.7 |
| fix a PST file that Outlook calls damaged, or check a whole folder of them | **Check and repair a PST** | No, it works on files | 6 |
| only look inside a PST file or an export | **Open an export or a PST** | No | 7 |
| copy one mailbox into another, in one task | **Copy to another mailbox** | Yes, it only adds | 8 |

![The six task cards: Browse and export, Import, Many mailboxes, Copy to another mailbox, Check and repair a PST, Open an export or a PST](images/readme-tasks-light.png)

> [!NOTE]
> **My mailbox is on an Exchange Server of my company** (on-premises, not in Microsoft 365)? You can export it, browse it and copy it like any other mailbox: on the **From** page, choose **On an Exchange Server of your organisation**. See *My mailbox is on an Exchange Server of my company* in 4.2, and in chapter 8 for a copy.

### The path: five pages

You set up the PC once (chapter 3). After that, every task follows the same five pages.

<!-- steps -->
1. **Setup**: is this PC ready? How do you sign in? Nothing to type if the configuration file is filled in.
2. **Task**: **what** you want to do, **from** where, **to** where.
3. **Verify**: read the checks and the plan. Nothing starts before you press **Start**.
4. **Run**: wait. You can stop and continue later.
5. **Next steps**: read the result in plain words. Buttons offer what to do next.

![The path in five pages: Setup, Task (What, From, To), Verify, Run, Next steps](images/readme-path-light.png)

### The screen in four places

| Where | What it is |
|---|---|
| **Top: the row of five circles** | The stepper. The crimson circle is your page; a tick is a page you finished. Click a finished page to go back. Nothing can be clicked there while a job runs. A short line at its right end recalls what you chose. |
| **Top right** | **System**, **Light**, **Dark** (the look), the version, and the links **User guide** and **Latest release**. |
| **Middle** | One question per page. The answer marked **recommended** is the safe one. |
| **Bottom strip** | **Back** on the left, the main button on the right. If the main button is grey, the sentence between them says why. |

![The Task page. 1: the stepper. 2: the six task cards. 3: the jobs you can continue. 4: what will happen](images/console-task-light.png)

> [!TIP]
> **Every run is also a command.** The Verify and Next steps pages show **The same from the command line**, with a **Copy** button. You never have to type it.

### The example in this guide

The pictures use `contoso.com` and the mailbox `adele.vance@contoso.com`. Replace them with your company and your mailbox. Paths such as `D:\Exports\adele` are examples too.

An export gives an **export store** (the tool's own folder, checked item by item, that a stopped job continues from), **PST files** (what Outlook opens), or both:

![An export store (a folder with catalog.db and packs) next to PST files (adele.pst, adele-002.pst and a manifest)](images/readme-formats-light.png)

<!-- icon: checklist -->
## 2. Before you start

| | |
|---|---|
| **For** | the operator, before the first task |
| **Time** | 5 minutes |
| **You get** | the right sign-in mode, and the values to ask your admin for |

### Tick every box

If one box stays empty, stop and ask.

- [ ] I have a quiet hour for a small job, or a night for a big one (chapter 9).
- [ ] The PC is plugged in. If it sleeps, the job stops; **Continue** does the rest later.
- [ ] There is free disk space: about **twice the size** of what I copy.
- [ ] I know the address of the mailbox, for example `adele.vance@contoso.com`.
- [ ] For a first try I have a **test mailbox** or a small folder.
- [ ] My admin gave me the values below.
- [ ] I know who to call if a step fails.

### Who does what

| Who | Does |
|---|---|
| **You** (the operator) | Run the tool and read the result. |
| **Your admin** | Registers the tool once and gives you the values below (Setup guide). |
| **The owner of the mail** | Decides what is copied, where it is kept and who may read the copy. A PST file or an export store holds private mail. |

### How you sign in

The Setup page offers two sign-in modes. Choose the one your task needs.

| | **Me** | **The application (certificate)** |
|---|---|---|
| **Who signs in** | You, with your own work account (the one you use for Outlook) | Nobody: a certificate on this PC proves the identity |
| **Your own mailbox: browse, export** | ✓ primary and archive | ✓ primary and archive |
| **Your own mailbox: import** | ✓ (adds only) | ✓ (adds only) |
| **Shared or other mailbox: browse, export** | ✓ primary only, with **FullAccess** | ✓ primary and archive |
| **Shared or other mailbox: import** | — | ✓ |
| **Copy to another mailbox** | — (not offered) | ✓ |
| **Scheduled or bulk jobs** | — | ✓ |
| **Any other mailbox** | — | ✓ (every mailbox the admin allowed) |

**Me** is the usual choice. Remember three things:

- The tool can do only what **you** may already do in Exchange. It never gets more.
- Your company's rules apply as usual: password, MFA, Conditional Access. No admin account is needed.
- The sign-in is kept on this PC, encrypted for your Windows account. Later runs sign in silently.

**The application (certificate)** reaches every mailbox your admin allowed: the whole company, or a limited list. Use it only when the table says so. Two cautions:

- Anyone who can use your Windows account can use the certificate. Lock your PC.
- The console does not show the end date of the certificate. An expired one makes the sign-in fail. Check it:

```powershell
Get-ChildItem Cert:\CurrentUser\My | Format-Table Subject, NotAfter, Thumbprint
```

> [!NOTE]
> **Check and repair a PST** and **Open an export or a PST** need no sign-in at all. They work on files and never contact Microsoft.

> [!NOTE]
> **A mailbox on an Exchange Server of your company** (on-premises) is not reached through Microsoft 365. A **Windows account** opens it: the account that runs the console, or another one you type. No tenant id, no application id and no certificate are needed for that mailbox. A copy that writes into Microsoft 365 still signs in as above, for the mailbox that receives.

### What your admin gives you

Your admin does a one-time setup for the whole company. It is described in the [Setup guide](MailboxTransfer-Setup.md). You receive:

| Value | Looks like | Needed for |
|---|---|---|
| **Tenant id** | `00000000-0000-0000-0000-000000000000` | every sign-in |
| **Application (client) id** | `00000000-0000-0000-0000-000000000000` | every sign-in |
| **Certificate thumbprint** | 40 characters, `A1B2C3…` | **The application (certificate)** only |

Also ask for:

- **FullAccess** on each shared or other mailbox you must export with **Me**. It can take up to 60 minutes to apply.
- The certificate itself, installed on **your** PC, if you need **The application (certificate)**.
- For a mailbox on an **Exchange Server** of your company, ask your **Exchange administrator** (not the Entra ID admin) for: the name of the server (the one of Outlook on the web, for example `mail.contoso.com`); the Windows account to use (for example `CONTOSO\svc-mailboxtransfer`) and its password, unless it is your own account; and the confirmation that this account may open your mailbox: the role **ApplicationImpersonation** limited to the mailboxes, or **FullAccess** on your mailbox. Reading needs no write right. It is described in the [Setup guide, chapter 12](MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing).

<details>
<summary>Which permission does each task need? (for your admin)</summary>

Each sign-in mode has its own list in the Entra portal. A permission of one list does nothing for the other mode.

**With Me: delegated permissions**

![The delegated permissions of Me, by task: browse, export, import into your own mailbox, a shared mailbox, and the optional ones](images/permissions-delegated-light.png)

| Delegated permission | Export | Import | What happens without it |
|---|:-:|:-:|---|
| `MailboxFolder.Read` | ✓ | | Export fails |
| `MailboxFolder.ReadWrite` | | ✓ | Import fails |
| `MailboxItem.Read` | ✓ | ✓ | The task fails |
| `MailboxItem.Export` | ✓ | | Export fails |
| `MailboxItem.ImportExport` | | ✓ | Import fails (it also covers export) |
| `Mail.Read` | ✓ | ✓ | No subjects in the list; the period uses the arrival date |
| `Mail.Read.Shared` (optional) | ✓ | | No subjects in the list of a **shared** mailbox |
| `User.Read.All` (optional) | ✓ | ✓ | You type the archive id once (3.6) |
| `Mail.ReadWrite` | | `.eml` with Exchange conversion only | That option fails |

**With The application (certificate): application permissions**

![The application permissions, by task: browse, export, import and copy, which mailboxes they open, and the optional ones](images/permissions-application-light.png)

How to give them, picture by picture: [Setup guide, chapter 5](MailboxTransfer-Setup.md#5-register-the-app-in-the-portal) for Me, [chapter 6](MailboxTransfer-Setup.md#6-add-a-certificate-only-if-needed) for the application.

</details>

<!-- icon: download -->
## 3. Set up once

| | |
|---|---|
| **For** | the operator, once per PC |
| **Time** | 15 minutes |
| **You get** | the console open on the Setup page, all lights green |

### 3.1 Download and extract

**Do:**

1. Open **https://github.com/Nico77600/MailboxTransfer/releases/latest**.
2. Under **Assets**, click **`MailboxTransfer-1.7.0.zip`** (the number may be newer). Not *Source code*.
3. Right-click the ZIP › **Extract All** into a folder such as `C:\Tools\MailboxTransfer`.

**You should see:** `Start-MailboxTransferConsole.cmd` directly in that folder, not one level deeper.

**If not:** move the files up one level.

### 3.2 Check the publisher

**Do:** right-click `Invoke-MailboxTransfer.ps1` › *Properties* › **Digital Signatures**.

**You should see:** `Nicolas Fabert` in the list.

**If not:** do not run the tool. Download the ZIP again from the release page, and stop and ask if it still fails.

### 3.3 Unblock the files

Windows marks downloaded files. Run this once in PowerShell, with your own folder:

```powershell
Get-ChildItem "C:\Tools\MailboxTransfer" -Recurse -File -Force | Unblock-File
```

**You should see:** nothing. No message means it worked.

**If not:** a red message naming a path means the path is wrong. Fix it and run it again.

> [!NOTE]
> **The tool checks itself.** Each time it starts, it verifies the signature of its files. If a file was changed or is missing, it stops and names the file (chapter 10, *The tool's own files*).

### 3.4 Write the configuration file

**Do:** in the `config` folder, create a text file named `MailboxTransfer.config.local.psd1` with your two values:

```powershell
@{
    Tenant = @{
        TenantId = '00000000-0000-0000-0000-000000000000'
        ClientId = '00000000-0000-0000-0000-000000000000'
    }
}
```

**You should see:** a file of six lines.

**If not:** keep the quotes and braces exactly as shown. A missing brace gives a red message when the console opens.

A file written for version 1.1.0, with a `Lab` section instead of `Tenant`, still works.

<details>
<summary>With the certificate: the <code>Auth</code> section</summary>

Your admin usually fills it in. The console then reads it by itself at each run.

```powershell
@{
    Tenant = @{
        TenantId = '00000000-0000-0000-0000-000000000000'
        ClientId = '00000000-0000-0000-0000-000000000000'
    }
    Auth = @{
        AppClientId           = '00000000-0000-0000-0000-000000000000'
        CertificateThumbprint = 'A1B2C3...'
    }
}
```

- `AppTenantId` is optional. Empty, it is the `TenantId` of `Tenant`.
- `CertificatePath` (a `.pfx` file) can replace `CertificateThumbprint`.
- The mailbox to work on is never in the file: you type it in the console.

</details>

### 3.5 Open the console

**Do:** double-click **`Start-MailboxTransferConsole.cmd`** in the tool's folder. Or, in PowerShell 7:

```powershell
cd C:\Tools\MailboxTransfer
.\Start-MailboxTransferConsole.ps1
```

**You should see:** after a few seconds, the window on its first page, **Setup**. The first start takes a little longer. Nothing is installed.

**If not:** a message about the PowerShell version means you need **PowerShell 7.6** or later. Ask your admin: `winget install Microsoft.PowerShell` if PowerShell 7 is not there, `winget upgrade Microsoft.PowerShell` if it is older. Windows PowerShell 5.1 is not enough.

> [!TIP]
> **Look around safely.** In PowerShell 7, in the tool's folder, run `.\Start-MailboxTransferConsole.ps1 -Demo`. The window shows made-up data and touches nothing.

### 3.6 Read the Setup page

The Setup page opens each time. It answers one question: *Is this PC ready?*

![The Setup page. 1: This computer, with its lights. 2: Sign-in. 3: Files and folders. 4: Choose a task](images/console-setup-light.png)

**Do:**

1. Check that **This computer** says **Ready** at the top right.
2. In **Sign-in**, choose **Me** or **The application (certificate)** (chapter 2).
3. Click **Choose a task**.

**You should see:** three boxes.

| Box | What it shows |
|---|---|
| **This computer** | Five lights: PowerShell 7.6, **Sign-in component (MSAL)**, **Work folder** (red if it cannot be created or written to, or has less than 5 GiB free), **Network connection**, **Files unblocked**. **Check again** looks again. If the Windows sign-in window cannot load, the console signs in with a code instead. |
| **Sign-in** | The mode, and the values read from the configuration file. **Change for this run** lets you type others; nothing is saved, and a changed value is marked *modified · this run only*. |
| **Files and folders** | The configuration file (**Reload**; **Open** shows it in your editor) and the work folder. **Choose a folder...** changes it for this run only. |

**If not:** a red light says what to fix. Fix it, then click **Check again**. The two file tasks work even with a red network light.

![The Setup page with The application (certificate) chosen: the values come from the configuration file; one of them is marked as changed for this run only](images/console-setup-application-light.png)

<details>
<summary>Expert: the ids of your mailbox (only with Me)</summary>

Without `User.Read.All`, Microsoft may not say where your archive is. Then the archive is missing from the list.

1. Ask your admin for the ids. They find them with `Get-MailboxLocation -User <your address>` (the archive is the *MainArchive* line), or `(Get-Mailbox <your address>).ArchiveGuid` for the archive.
2. Open the **Expert** fold of **Sign-in**.
3. Type **Primary mailbox id** and **Archive mailbox id**: a bare guid or `MBX:<guid>@<tenant>`.

They win over the configuration file for this run only. A wrong value turns red.

![The Expert fold of the Setup page: the two optional ids of your mailbox](images/console-setup-expert-light.png)

</details>

<!-- icon: search -->
## 4. Browse and export

| | |
|---|---|
| **For** | keeping a copy of a mailbox, or of some folders, on your disk |
| **Changes the mailbox?** | No. It only reads. |
| **You get** | PST files Outlook opens, an export store, or `.eml` files |

> [!TIP]
> **Try small first.** Export one small folder end to end. When it works, export the whole mailbox: the steps are the same.

### 4.1 Choose the task

**Do:**

1. On **Setup**, click **Choose a task**.
2. Click the card **Browse and export**.
3. Click **Continue**.

**You should see:** the card turns pink, and **From** turns crimson under **Task**.

**If not:** **Continue** is grey while no card is chosen.

### 4.2 Sign in

**Do:**

1. Type the address of the mailbox.
2. Click **Sign in...**.
3. In the Microsoft window that opens over the console, sign in with your work account.

**You should see:** a green line: *Signed in as adele.vance@contoso.com.* The sign-in is a Windows window; nothing opens in your browser. To switch between **Me** and **The application (certificate)**, go **Back** to Setup (**Change in Setup**).

![Before signing in. 1: the Sign in box. 2: the address. 3: the Sign in button](images/console-signin-light.png)

> [!TIP]
> If Windows asks whether to stay signed in to all your apps, choose **No, sign in to this app only**: the account is used by this tool only and is not added to Windows.

<details>
<summary>If not: the window does not open, or a red message appears</summary>

- **Nothing opens.** Look in the taskbar: the window may be behind. Or click **Use a code instead**. On any device, open the web address shown and type the code. It is valid 15 minutes.
- **A red message names a redirect address.** Send the address (`ms-appx-web://microsoft.aad.brokerplugin/…`) to your admin. Meanwhile, use **Use a code instead**.
- **A red message names a permission.** Send that name to your admin.
- **Your sign-in has expired.** Sign in again. Nothing is lost.

![The sign-in with a code. 1: the Sign in box. 2: the code, the web address and when the code ends](images/console-signin-code-light.png)

</details>

#### My mailbox is on an Exchange Server of my company

For a mailbox of Exchange 2016, 2019 or Subscription Edition in your own servers. **Nobody signs in to Microsoft** for it: a Windows account opens the mailbox. Your Exchange administrator prepares that account once ([Setup guide, chapter 12](MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing)): ask for the name of the server, the account and its right (**Impersonation** or **Full Access**), as in chapter 2.

**Do:**

1. On **From**, under **Where is the mailbox?**, choose **On an Exchange Server of your organisation (on-premises)**. The other choice, **In Microsoft 365 (Exchange Online)**, is the usual sign-in above.
2. In the card **Exchange Server**, type the **Exchange Server** (a name such as `mail.contoso.com`) and, in **Mailbox to read**, the SMTP address of the mailbox.
3. Under **Sign in as**, keep **The Windows account running this console**, or choose **Another account** and type its name (`DOMAIN\account`) and its password. The password stays in memory only and is never saved.
4. Under **How the tool may open it**, keep **Impersonation (recommended)**, or choose **Full Access on this mailbox** if that is the right your administrator gave.
5. Click **Connect to the Exchange Server**.

![The From page with an Exchange Server, before Connect (the card is scrolled to its end). 1: Sign in as: the account of the console, or another account. 2: how the tool may open the mailbox. 3: Connect to the Exchange Server](images/console-from-exchange-server-connect-light.png)

**You should see:** a **Connected** pill, then the usual cards: **Where to look**, **Everything** or **Only what I tick**, the folders, the messages with the reading pane at the right, and the period on the received date. The rest of this chapter (4.3 to 4.10) is the same.

![Connected to the Exchange Server. 1: Where is the mailbox? 2: the card Exchange Server, connected. 3: Where to look. 4: the folders. 5: the messages and the reading pane, as for a mailbox in Microsoft 365](images/console-from-exchange-server-light.png)

**If not:** a red message, in plain words, says what is missing: the account, its right, the address of the mailbox or the server. Send it to your Exchange administrator; [Setup guide, 12.6](MailboxTransfer-Setup.md#126-if-it-fails) lists every case.

<details>
<summary>What is different with an Exchange Server</summary>

- **Where to look:** **Primary mailbox**, **Archive** when the mailbox has one, and **Include deleted items (Recoverable Items)**. There is no auxiliary archive: you see one Archive.
- **The period** uses the **received date** that the Exchange Server gives. A message without one, or an item that is not a message (a calendar item, a contact), uses its arrival date in the mailbox; the end of the job says so.
- **The recipients (To, Cc)** shown in the list come from display names: they can be names, not addresses.
- **No Microsoft 365 sign-in** is asked on Setup or on Verify when you export to a store, to PST files or to `.eml` files.
- **Continue.** The job, its store, the reports and **Next steps** name the source *Exchange Server mail.contoso.com*. If you used **Another account**, the console asks for its password again when you continue the job: it was never saved.

</details>

### 4.3 Pick the places to look

**Do:** in **Where to look**, tick **Primary mailbox**, **Archive**, or both.

**You should see:** the folder list appears, with a count and size under each place.

<details>
<summary>If not: the archive is missing or not ready</summary>

- **"Some folders of the archive may not be ready yet".** Normal on a very big archive. Those folders say **not ready**. The tool tries them later; nothing is exported empty.
- **This mailbox has no archive.** There is nothing to find.
- **The archive could not be looked up.** `User.Read.All` is missing. Ask your admin for it, or for the archive id. Type the id in **Archive mailbox id**, then click **Look again**. Without an id, the box **The archive is missing from this list** explains how to load a locations file instead.

</details>

<details>
<summary>Another mailbox, or deleted items</summary>

- **A shared or other mailbox.** Click **A shared mailbox, or another user's mailbox** and type its address. With **Me** you need FullAccess, and only its Primary is listed. With **The application (certificate)**, its archive is listed too.
- **Deleted items.** Tick **Include deleted items (Recoverable Items)** in **Where to look**. The folder **Recoverable Items** comes first in the list, in the Primary and in the archive. Open it to read what was emptied from *Deleted Items*: *Deletions* (deleted by the person) and *Purges* (removed from there too). Exchange keeps it 14 days by default, up to 30. What you ticked before stays ticked. Those items are saved apart, in a *Recoverable Items* folder.

![Deleted items. 1: the box in Where to look. 2: the folder Recoverable Items, first in the list, with Deletions and Purges. 3: a deleted message, open for reading](images/console-from-deleted-items-light.png)

</details>

### 4.4 Choose what to take

**Do:** above the tree, choose one:

- **Everything (recommended)**: all the places ticked in **Where to look**. Nothing more to tick. Ticks made before are kept but not used; a blue line says so. Verify counts everything.
- **Only what I tick**: tick folders in the tree, or open a folder and tick single messages.

**You should see:** the line at the bottom counts your choice, for example *3 folders ticked: 1,240 items*. A half-filled box means "part of this folder".

![Browsing. 1: Mailbox. 2: Where to look. 3: folders and messages. 4: reading pane. 5: deleted items. 6: Period. 7: Everything or Only what I tick](images/console-from-browse-light.png)

**If not:** messages without a subject mean `Mail.Read` is missing; you can still export. A very big archive may show only sizes and dates for some folders: that is normal.

![Everything chosen: all the places ticked in Where to look are taken, nothing more to tick](images/console-from-everything-light.png)

> [!NOTE]
> **Browsing is read only.** Clicking a message shows it in the reading pane. Nothing in the mailbox changes.

### 4.5 Keep only some dates (optional)

**Do:**

1. Under the browser, on the line **Period: all dates**, click **Change**.
2. Pick the first day in **From** and the last day in **To**. Leave one empty for no limit.
3. Click **Done**.

**You should see:** *Period: items received between 2026-10-28 and 2026-11-01*. Messages outside it turn grey. **All dates** removes the period.

![The Period line open. 1: Done and All dates. 2: the From and To days. 3: what received means](images/console-from-period-light.png)

**If not:** if the first day is after the last, a red line says so and **Continue to destination** stays grey.

<details>
<summary>What "received" means, and what is left out</summary>

- The period uses the **received date**: the date Outlook shows. Both days count, in this PC's time zone.
- It needs `Mail.Read` (or `Mail.ReadBasic`). Without it, or in a folder Microsoft will not read, the **arrival date** is used. In an archive, the arrival date is the day the item was moved there. The end of the job says so in **Date used**, in orange.
- Calendar items, contacts, tasks and notes have no received date. They use their arrival date.
- An item with no date at all is kept.
- A message you tick one by one is always exported, whatever its date.
- Items outside the period are **skipped, not an error**. The end of the job counts them.

</details>

When ready, click **Continue to destination**.

### 4.6 Choose where to save

**Do:**

1. Pick a format: **PST files** (Outlook opens them), **Export store only** (quick to import later; only this tool reads it, Outlook does not), or **EML files** (one file per message).
2. Pick a folder on this PC and a file name.
3. Click **Continue to Verify**.

**You should see:** the **Disk space** box, with *There is enough disk space.*

![Where to save. 1: format, folder and file name. 2: disk space. 3: Continue to Verify](images/console-to-pst-light.png)

**If not:** a red line says the disk is too small. Pick a bigger disk, or tick less.

<details>
<summary>Split PST files, reserved names, the working store</summary>

- A big PST is **split** into parts of about 50 GB: `adele.pst`, `adele-002.pst`… Keep them together. **More options** changes the size.
- Windows reserves some names (`AUX`, `CON`, `NUL`, `COM1`…), and Outlook crashes on a PST named so. The box refuses them.
- **Keep the working store** (ticked by default) lets you rewrite the PST or import later without downloading again. It uses more disk.

</details>

### 4.7 Verify

**Do:** read the page, then click **Start the export**.

**You should see:**

- **Checks**: a green tick each: every folder found, the sign-in, the disk space, nothing overwritten.
- **What will be done**: the steps, where it is saved, the size and the **time** as a range.
- **What is in it**: the folders, items and sizes.
- **The same from the command line**, with **Copy**.

![The Verify page of an export. 1: checks. 2: what will be done, with the time range. 3: what is in it. 4: the command line. 5: Start](images/console-verify-export-light.png)

From an Exchange Server, a line such as *Exchange Server mail.contoso.com: CONTOSO\svc-mailboxtransfer opens alex@contoso.com (impersonation)* replaces the sign-in line, and **The same from the command line** shows the command with `-SourceServer`.

![The Verify page of an export from an Exchange Server. 1: the Exchange Server line. 2: the plan. 3: the command line](images/console-verify-export-exchange-server-light.png)

After **Start**, the button reads *Starting...*, then the Run page opens on *Preparing*.

**If not:** amber is a warning to read. Red means something does not fit: go **Back**. *Microsoft did not answer correctly* is a service hiccup: click **Check again**.

<details>
<summary>Start is not ready yet, the numbers say "at most", Expert mode</summary>

- **Start unlocks when the plan is checked.** The first check reads the folders, for example *1,240 folders read, 34 s*. On a big mailbox it takes up to a minute.
- **Size unknown.** Microsoft gives no size for big calendar, contact or task folders in advance.
- **With a period, numbers say "at most".** The exact count comes at the end of the job.
- **Expert mode** (bottom) holds four tuning numbers (the [Reference guide](MailboxTransfer-Guide.md) explains each) and **Keep this PC awake while it runs**. For this run only; you do not need them.
- **What if this PC sleeps, or I close the window?** The page answers it before you start (chapter 9).

![The Verify page while the plan is checked: Checking the plan with the service, with the folders read so far and the time. Start waits](images/console-verify-export-checking-light.png)

![The Verify page of an export with a period. 1: the checks. 2: the Period line of what will be done. 3: the note under what is in it. 4: the command line with the two days. 5: the Start button](images/console-verify-export-period-light.png)

</details>

### 4.8 Run

**Do:** nothing. Leave the window open; you can do other things.

**You should see:** a bar, the items, the size, the time elapsed and the time left. Below: the **Steps** and the **Folders**.

![The run. 1: summary and bar. 2: steps. 3: folders. 4: details of a folder. 5: Stop and keep progress. 6: Pause on the running step](images/console-run-export-light.png)

| You see | It means | You do |
|---|---|---|
| **Preparing**, with folders read | The tool reads the tree | Wait |
| A **crimson** triangle | This step runs | Wait |
| An **amber** triangle, *Not ready* | Microsoft is still moving this folder | **Continue** later |
| *Microsoft slowed us down 7 times* | Throttling: normal | Wait |
| *Resumed after sleep* | The PC slept | Nothing |
| A **red** message | A real problem | Chapter 10 |

![The Run page while an export prepares: the folder tree is being read, 1,240 folders so far](images/console-run-export-preparing-light.png)

What the steps mean:

| Step | What happens |
|---|---|
| Read the folder tree | The tool asks Microsoft for the list of folders. |
| List the items you chose | It lists the items in them. |
| Download the items | It downloads them, 20 at a time, and checks each one. An item that fails is tried again. |
| Check the downloads | It checks everything it downloaded. |
| Write the PST files | It writes the PST parts. |
| Check every PST file | It reads each part back. |

To stop, click **Stop and keep progress**, or **Pause** on the running step. Both ask you to confirm. Nothing is lost (chapter 9). After a stop, the button reads **Resume** and carries on.

### 4.9 Next steps

**Do:** read the title and its colour.

| Title | Colour | Meaning |
|---|---|---|
| **Complete** | green | All done and checked. |
| **Finished, with refused items** | amber | Microsoft refuses some items for good. Open the list (CSV). |
| **Not finished** | amber | Something is left. Press **Continue** later. |
| **Needs a decision** | amber | An item needs your choice (5.6). |
| **Error** | red | The job stopped. Read the message. Your files are kept. |

![The end of an export: complete. 1: the result and the files. 2: what to do next. 3: the command line](images/console-done-export-complete-light.png)

**You should see:** **What to do next** with buttons, for example **Import into a mailbox**, **How to open the PST in Outlook** or **Continue**. **Reports and log** opens the report, the log (**Open the log**) or the folder (**Open the folder**). **Start another task** (bottom right) goes back to the Task page.

![The end of an export that is not finished: a folder was not ready at Microsoft, with the button Continue](images/console-done-export-partial-light.png)

![The end of an export with an error: the message, and the button Try again](images/console-done-export-error-light.png)

> [!NOTE]
> **The report** (`report.html`) is written at the end of every job. It holds the result, the steps with times, the waits, the warnings and one row per folder. It needs no network and can be sent as is. With a period, it counts **Items kept**, **Outside the period** and **Kept without a date**. `report.csv`, next to it, opens in a spreadsheet; a job made by an older version has only the CSV.

### 4.10 Open the PST in Outlook

**Do:** in Outlook, **File** › **Open & Export** › **Open Outlook Data File**, and pick `adele.pst`. Open each part the same way.

**You should see:** the folders of the mailbox. The file `adele.manifest.json` lists the parts: keep it with them.

**If not:** chapter 10, *PST files*.

<!-- icon: upload -->
## 5. Import

| | |
|---|---|
| **For** | putting a PST file, an export store or `.eml` files into a mailbox, in Microsoft 365 or on an Exchange Server of your organisation |
| **Changes the mailbox?** | Yes. It only adds. Nothing is deleted or overwritten. |
| **Time** | hours for a big file (1 to 3 GiB per hour) |

> [!CAUTION]
> **An import writes to a real mailbox and cannot be undone by the tool.** Do your first one into a test mailbox. To remove what was added, delete it yourself in the mailbox.

> [!TIP]
> **Several people to fill?** The task **Many mailboxes** does them from one list, several at the same time (9.7).

### 5.1 Pick the source

**Do:**

1. On **Setup**, click **Choose a task**, then the card **Import**, then **Continue**.
2. Choose the kind: a PST file (or a folder of parts), an export store, or EML files.
3. Click **Browse…** and pick it.

**You should see:** its size, its parts and its folders. The whole file is checked on Verify.

![The import source. 1: the file and what the check found. 2: what is inside, a tick per folder](images/console-import-from-light.png)

**If not:** an amber line *This file is damaged* means that its folders cannot be shown. You can go on: the import repairs the file into a copy first, and imports everything that can be read.

> [!TIP]
> **Everything (recommended)** imports the whole source. **Only what I tick** imports the folders you tick, with the folders below them. In an export store you can also tick single messages, in the Primary or in the Archive, one of them at a time. Nothing ticked still means everything.

### 5.2 Choose the destination

**Do:**

1. Under **Where is the mailbox?**, keep **In Microsoft 365** (the usual case), or see *On an Exchange Server* below.
2. Sign in, as in 4.2.
3. Pick **Primary mailbox** or **Archive**.
4. Choose **a new folder** (recommended) or **the same folder names** (items go into the folders that already have those names, which are created when missing).
5. Click **Continue to Verify**.

**You should see:** the mailbox, and for an archive its size and quota when known. The new folder is named for you, for example *Imported archive-2019 2026-11-12*.

![Importing: the destination. 1: Where is the mailbox? In Microsoft 365 or on an Exchange Server. 2: the mailbox you sign in to. 3: where to import: the part of the mailbox, its room, and the folder](images/console-import-to-light.png)

![Importing as Me: it goes into your own mailbox, Primary or Archive; no other address can be typed](images/console-import-to-me-light.png)

**If not:** with **Me**, there is no box for another address: you import into your own mailbox. For a shared or other mailbox, choose **The application (certificate)** on Setup. **Use a code instead**, for an import, is on this **To** page.

> [!WARNING]
> **"The same folder names" twice creates duplicates** for an export store and for `.eml` files: the tool adds; it does not compare with what is there. Use a new folder each time. A PST is remembered: it is not sent twice (*More options*, below).

<details>
<summary>More options: a damaged PST, import again, two PST files with the same messages, a big archive</summary>

| Box | When to tick it |
|---|---|
| **Repair a damaged PST file** | Ticked already. The import repairs the file into a copy, imports the copy, then deletes it. Your file is never changed. The copy needs as much disk space as the file. Clear the box to leave a damaged file out. |
| **Import again what is already in the mailbox** | The tool remembers what each PST gave to each mailbox, and does not send it twice. Tick this if you deleted it from the mailbox and want it back. |
| **Leave out the messages another PST has already given** | Two PST files of the same person often hold the same messages. Without this box they are imported twice, and counted. |
| **No size limit for the archive** | The import into an archive stops at 95 GB, so that Exchange has the time to give it more room (up to 30 days). Tick this if the archive has its room already. |

</details>

#### On an Exchange Server (on-premises)

For a mailbox of Exchange 2016, 2019 or Subscription Edition in your own servers. There is no Microsoft 365 sign-in: the **Windows account that runs the console** signs in to Exchange. Your Exchange administrator prepares that account once ([Setup guide, chapter 12](MailboxTransfer-Setup.md#12-exchange-server-on-premises-reading-and-writing)).

**Do:**

1. Start the console **as that account**: Shift + right-click `Start-MailboxTransferConsole.cmd` › **Run as different user**.
2. Under **Where is the mailbox?**, choose **On an Exchange Server of your organisation**.
3. Type the **server** (the name of Outlook on the web, for example `mail.contoso.com`) and the **address** of the mailbox.
4. Keep **Impersonation (recommended)**, or choose **Full Access** if that is the right your administrator gave.
5. Pick **Primary mailbox** or **Archive**, and the folder, as above. Click **Continue to Verify**.

![Importing into an Exchange Server: the server, the mailbox address and how the tool may open it; the Windows account of the console signs in](images/console-import-to-exchange-server-light.png)

**You should see:** on Verify, the line **Exchange Server** turns green once the tool has signed in and opened the mailbox.

**If not:** the message says what is missing, in Exchange words: the account, the right, the address. Give it to your Exchange administrator; [Setup guide, 12.6](MailboxTransfer-Setup.md#126-if-it-fails) lists every case.

<details>
<summary>Deleted items in the source</summary>

Exchange does not accept an import into the hidden deleted-items folder. So deleted items come back as ordinary items, in a folder named **Restored deleted items**, inside your new folder. The page says so in a blue box.

</details>

### 5.3 Verify and tick the box

**Do:**

1. Read the checks, the steps and the time.
2. Read the target in big letters on the right.
3. Tick the box under it. It names what, where and how much, for example *I checked: add 9,860 items to adele.vance@contoso.com · Archive · new folder …*.
4. Click **Start the import into** that mailbox.

**You should see:** after the tick, *Ready. Nothing is written before you press Start.* **Start** turns crimson.

![The import before the tick. 1: checks. 2: the target. 3: the box that names what, where and how much. 4: Start, grey until you tick](images/console-verify-import-light.png)

**If not:** **Start** stays grey until you tick. If you go **Back** and change anything, the tick clears: tick again.

![The import, after you ticked the box: Start is ready](images/console-verify-import-ticked-light.png)

### 5.4 Run

**Do:** nothing. A big import takes hours: Microsoft accepts only a few GiB per hour per mailbox. A faster PC does not help.

**You should see:** the steps *Check the PST files*, *Create the folders*, *Send the items*, *Check the uncertain items*, *Final check*. The time left is a range, for example *between 5 h 10 min and 6 h 30 min*.

![An import running. 1: the bar and the time range. 2: the steps. 3: the folders](images/console-run-import-light.png)

> [!NOTE]
> The time left is measured on the last 30 minutes. It stays empty for the first 10 minutes, and again after a sleep.

### 5.5 Check in Outlook

The end of the import has the same titles as an export (4.9):

![The end of an import: complete](images/console-done-import-complete-light.png)

![The end of an import that is not finished: press Continue later](images/console-done-import-partial-light.png)

![The end of an import stopped by an error, here an expired sign-in: the message, what is kept, and Continue](images/console-done-import-error-light.png)

**Do:** open the mailbox in Outlook or Outlook on the web. Find the new folder.

**You should see:** the folders of the source, with the messages. The received date is the original. The created and modified dates are the import time: Exchange sets them.

**If not:** the folder can take a few minutes to appear.

**The end page can also say:**

| It says | What to do |
|---|---|
| *PST files could not be imported* | The list gives the reason for each one: a repair that failed, a file open in Outlook (close it), or an old format. The other files are done. |
| *Damaged PST file was repaired into a copy* | Nothing: your own file was not changed. |
| *Messages of a damaged PST could not be read completely* | The list says what is missing in each one. Everything else is in the mailbox. Keep the damaged file. |
| *Waiting for room* | The mailbox or the archive is full. Nothing is lost. When there is room, press **Continue**. |
| *Imported into this mailbox before* | The PST was already imported: nothing was sent twice. |

### 5.6 An item needs your decision

Sometimes Microsoft never answers for an item sent. Five minutes later, the tool looks for it in the folder:

- exactly one match: it is marked done;
- no match: it is sent again;
- two or more matches: the tool does not guess, and asks you.

![The decision card. 1: the item and why. 2: the three buttons. 3: the job goes on](images/console-run-import-decision-light.png)

| Button | What it does | Risk |
|---|---|---|
| **It arrived: mark done** | Counts it as imported. | If it is not there, one item is missing. |
| **It did not arrive: send again** | Sends it again. | If it was there, it appears twice. |
| **Decide later** | Leaves it. The job ends *needs a decision*. | None. |

![The end of an import that needs a decision: the item, the matches found, and the buttons](images/console-done-import-decision-light.png)

> [!TIP]
> **Command line:** an import is `-Mode ImportPst`, `ImportEml` or `Import`. Copy the exact line from the Verify page. Details in the [Reference guide](MailboxTransfer-Guide.md).

<!-- icon: tool -->
## 6. Check and repair a PST

| | |
|---|---|
| **For** | a PST file Outlook calls damaged, or will not open; or a whole folder of PST files (6.4) |
| **Changes the original?** | Never. The repair writes a new file. |
| **Needs** | no sign-in, no network |

### 6.1 Pick the file

**Do:**

1. On **Setup**, click **Choose a task**, then **Check and repair a PST**, then **Continue**.
2. Under **What to check**, keep **One PST file**. Click **Browse…** and pick the file.

**You should see:** the check starts by itself. It only reads. Then a title gives the number of **errors** and **warnings**, with a sentence such as *The file has damage, but it can probably be repaired*.

![The check of a damaged file. 1: the file. 2: what was found, and the level that repairs it. 3: Repair into a new file](images/console-repair-from-damaged-light.png)

**If not:** if the file is clean, the page says so: nothing to repair. The **Exit code** line is for your admin: 0 clean, 2 warnings, 1 errors.

![The result of the check on a clean file: nothing to repair](images/console-repair-from-clean-light.png)

### 6.2 Repair into a new file

**Do:**

1. Click **Repair into a new file**.
2. Keep or change the proposed name, for example `contoso-archive-2019.repaired.pst`. The disk needs as much room as the file.
3. Click **Continue to Verify**, then **Start the repair**.

**You should see:** the Run page, step by step.

![Repair: the new file and the room it needs](images/console-repair-to-light.png)

![Repair, Verify: what will be done, and the same from the command line](images/console-verify-repair-light.png)

![Repair running, step by step](images/console-run-repair-light.png)

<details>
<summary>Repair levels and damaged attachments</summary>

The level is **Automatic**. It starts at the level the check recommends and goes higher if needed. **More options** lets you choose one.

![The three repair levels: Recompute, Rebuild, Salvage](images/guide-repair-levels-light.png)

**Keep damaged attachments** is off by default. Ticked, a damaged attachment is kept as *name (damaged).ext*. It may not open.

</details>

### 6.3 Read before and after

**You should see:** errors and warnings **before** and **after**, and the messages counted:

| Word | Meaning |
|---|---|
| **Kept** | Read completely. |
| **Partly recovered** | There, but a part (often an attachment) could not be read. |
| **Lost** | Nothing could be read. |
| **Recovered items** | A folder in the new file for messages whose folder was lost. Look there first. |

![The repair report: before and after, and the messages kept](images/console-repair-done-light.png)

**Then:** open the new file in Outlook (4.10). Keep the original until you are sure. Next steps also offers **Import into a mailbox** and **How to open the PST in Outlook**.

### 6.4 A whole folder of PST files

Ten files or ten thousand: one job checks them all, and repairs the ones that need it.

**Do:**

1. Under **What to check**, choose **A folder of PST files**, then click **Browse…** and pick the folder. Its subfolders are included.
2. Click **Continue**. Choose **Check, and repair the damaged files**, or **Only check**.
3. For a repair, choose the folder of the copies. It must be outside the folder you check.
4. Click **Continue to Verify**, then **Start the check and the repair**.

**You should see:** how many files the folder holds and their size, before anything is read. Then the Run page, with the file being read and the list of the files to look at.

![A folder of PST files: how many there are, their size, and how it goes](images/console-repair-folder-from-light.png)

![A folder being repaired: the file being read, and the files to look at as they are found](images/console-run-repair-folder-light.png)

**At the end**, each file has one state:

| State | Meaning | What to do |
|---|---|---|
| **Clean** | Ready to use. It was not copied. | Nothing |
| **Repaired** | A repaired copy is in the folder of the copies, with the same name and subfolder | Use the copy; keep the original until you are sure |
| **To repair** (after **Only check**) | It needs a repair | **Repair the damaged files**: the files are not read a second time |
| **Repaired in part** | The copy holds what could be read, and still has errors | Open the copy and look at what it holds |
| **Not repaired** | No copy was written | Read the reason in the list, often the disk space, then **Try the files that are left** |
| **Open elsewhere** | Another program has it open, Outlook for instance | Close it there, then run it again |
| **Old format** | Written by Outlook 97 to 2002 | In Outlook, move its content into a new PST |
| **Not readable** | Not a PST file, or no right to read it | Look at the rights and the disk |

![The end of a check of a folder: what was found, and Repair the damaged files](images/console-done-check-folder-light.png)

![The end of a repair of a folder: the numbers, the files to look at, and the folder of the copies](images/console-repair-folder-done-light.png)

- **Your files are never changed.** A file that is already in the folder of the copies, and that this job did not write, is never replaced.
- **Stop** when you want. **Continue** does not read again a file that is done.
- **The list of the files** (`pst-check.csv`, and `pst-repair.csv` in the folder of the copies) opens in Excel: one line for each file. Close it before you continue the job.
- **Command line:** `-Mode CheckPst -Path <folder>`, or `-Mode RepairPst -Path <folder> -Destination <other folder>`.

<!-- icon: folder -->
## 7. Open an export or a PST

| | |
|---|---|
| **For** | looking inside a PST file or an export store |
| **Writes** | nothing |
| **Needs** | no sign-in, no network |

**Do:**

1. On **Setup**, click **Choose a task**, then **Open an export or a PST**, then **Continue**.
2. Pick the file or the export folder.

**You should see:** the browser of 4.4 on your file. Click a message to read it: text, HTML and attachment names.

![Opening a PST: the browser on a file](images/console-open-light.png)

> [!TIP]
> Tick folders or messages, then send them to **Import**, or to a new PST with **Export my ticks to a PST...**. Both go through To, Verify, Run and Next steps.

<!-- icon: mail -->
## 8. Copy to another mailbox

| | |
|---|---|
| **For** | copying a mailbox, some folders or some days into another mailbox, in one task |
| **Sign-in** | **The application (certificate)** only |
| **Changes** | the target only gets new items; the source is only read |

> [!CAUTION]
> **A copy writes to a real mailbox and cannot be undone by the tool.** Do the first one into a test mailbox.

### How it works

<!-- flow: mail database mail -->
- **Source mailbox**: only read
- *first*: read into a store
- **Store on this PC**: stays as proof
- *then*: add to the target
- **Target mailbox**: only gets new items

Good to know:

- The store in the middle is what lets you stop and continue.
- Copying Primary **and** Archive uses one store, added once per part, the Primary part first.
- With **Me**, copying a mailbox of Microsoft 365 needs the application sign-in: the card says so, and the **From** page stops there (Microsoft refuses a delegated write into another mailbox). Copying **from an Exchange Server** does not need it: into another Exchange Server nothing is signed in to in Microsoft 365, and into Microsoft 365 the console asks for the sign-in on the **To** page and writes into your own mailbox. To copy a mailbox of Microsoft 365 into your own mailbox as Me, export, then import.

![With the application, the Task page offers Copy to another mailbox](images/console-task-application-light.png)

![As Me, the card Copy to another mailbox says that a mailbox of Microsoft 365 needs the application sign-in and an Exchange Server does not; a copy started with the application says so in Continue a job](images/console-jobs-me-light.png)

### 8.1 Pick what to copy

**Do:**

1. On **Setup**, choose **The application (certificate)**, then click **Choose a task**.
2. Click **Copy to another mailbox**, then **Continue**.
3. On **From**, sign in and choose as in 4.2 to 4.5: the mailbox, the places, **Everything** or **Only what I tick**, the period.
4. Click **Continue to the mailbox that receives**.

**You should see:** the export browser, with a blue note: *Choose Everything, or tick what to copy*.

![Copy to another mailbox: what to copy. 1: the mailbox you copy from. 2: the places you can look in. 3: the browser, with the folders and messages ticked. 4: the period. 5: the choice Everything or Only what I tick](images/console-copy-from-light.png)

![What to copy: the Primary mailbox and the Archive both ticked](images/console-copy-from-both-light.png)

**If not:** the button stays grey until a place or an item is ticked.

#### The mailbox you copy from is on an Exchange Server

On **From**, under **Where is the mailbox?**, choose **On an Exchange Server of your organisation**, then fill the card **Exchange Server** and click **Connect to the Exchange Server**, exactly as in 4.2. The places, the choice **Everything** or **Only what I tick** and the period are the same. A copy that writes into Microsoft 365 still needs **The application (certificate)** chosen on Setup.

### 8.2 Pick the mailbox that receives

**Do:**

1. Type the address of the target mailbox. The page looks up its archive.
2. Choose where each part goes (below).
3. For each part, choose **a new folder** (recommended) or **the same folder names**.
4. Click **Continue to Verify**.

| You copy | Choices |
|---|---|
| One place | **Primary mailbox** or **Archive** of the target. |
| Both places | **Mirror (recommended)**: Primary into Primary, Archive into Archive. Or **All into the Primary mailbox**, or **All into the Archive**. |

![Copy of one place: where to put it. 1: what you ticked. 2: the mailbox that receives, typed with the application. 3: the part of the mailbox. 4: the new folder and its name](images/console-copy-to-light.png)

![Both places, Mirror: each part has its own folder](images/console-copy-to-both-light.png)

A new folder whose name already exists in the target is used as it is.

#### The mailbox that receives is on an Exchange Server, or the one you copy from is

The **To** page asks the same first question, **Where is the mailbox?**, for the mailbox that **receives** the copy: **In Microsoft 365** or **On an Exchange Server**. For an Exchange Server, fill the server, the address and the access as in 5.2.

When the source is on an Exchange Server and the target is in Microsoft 365, a card at the left signs the application in (Setup chooses the application) for the mailbox that receives the copy: type its address in that card and press **Connect**. The page asks where each part goes once it is connected; **Continue to Verify** stays grey until then.

![The To page of a copy whose source is an Exchange Server and whose target is Microsoft 365. 1: Where is the mailbox that receives? 2: the card that signs the application in for the mailbox that receives. 3: where each part goes](images/console-copy-to-exchange-server-source-light.png)

**If not:** *This is the mailbox you copy from* means a part would write into the place it reads. A bad folder name (empty, starting with a dash, two slashes) shows an amber line.

<details>
<summary>The target has no archive, or Microsoft cannot tell</summary>

- **No archive:** *Mirror* and *All into the Archive* are not offered. The Archive part goes into the Primary mailbox.

![The target has no archive: the Archive part goes into the Primary mailbox](images/console-copy-to-both-noarchive-light.png)
- **Cannot tell** (`User.Read.All` missing): type the target's id in **Archive mailbox id**, then click **Look again**. Until then only the Primary is offered.

![The target's archive could not be looked up: type its archive mailbox id](images/console-copy-to-both-archive-unknown-light.png)

</details>

> [!WARNING]
> **"The same folder names" twice creates duplicates.** Use a new folder each time. Running the same copy again never adds an item twice.

### 8.3 Verify and tick the box

**Do:**

1. Read the checks: the plan, the sign-in, *A different place*, *The application writes into the target*, the disk space.
2. Tick the box that names what, from where and into where.
3. Click **Start the copy into** that mailbox.

**You should see:** **Start** turns crimson. The time is mostly the second part, the import.

![The copy of one place, before you tick. 1: the checks. 2: the steps and the store that stays. 3: the target, in big letters. 4: the box that names what, from where and into where. 5: Start, grey until you tick](images/console-verify-copy-light.png)

![The copy of one place, after you ticked the box: Start is ready](images/console-verify-copy-ticked-light.png)

![The copy of both places, after the tick: Start is ready](images/console-verify-copy-both-light.png)

**If not:** if you go **Back** and change anything, the tick clears: tick again.

### 8.4 Run

**Do:** nothing.

**You should see:** the export steps, then *Verify the export store*, *Create the folders*, *Send the items*, *Check the uncertain items*, *Final check*. With both places, the import steps come twice: *(Primary part)*, then *(Archive part)*.

![The first part of a copy: the items are read into the store](images/console-run-copy-reading-light.png)

![A copy of both places: the Primary part is done, the Archive part is being added](images/console-run-copy-both-light.png)

The line *Why is it slow?* explains the time; it is measured again when the second part starts. **Pause** works in every part. A stopped part keeps the next one waiting.

**If not:** items that could not be read do not block the copy. What was read is added, and the job ends *Not finished*. **Continue** does only what is left; a finished part is never redone.

### 8.5 Next steps

**Do:** open the target mailbox in Outlook. Find the new folders, for example *Copy of projects 2026-11-12* and *… (Archive)*.

**You should see:** the items read, the items added, the folders created, and the **store** kept on the PC. As for an import, the received date is the original; the created and modified dates are the copy time.

![The end of a copy of both places: complete](images/console-done-copy-both-complete-light.png)

![A copy that is not finished: nothing is lost, the button says Continue](images/console-done-copy-partial-light.png)

- **The store stays** as proof of what was read. **Open the store** shows it like a mailbox. Delete its folder, or the job (9.4), when you no longer need it.
- **Running the same copy again** adds nothing. To take what arrived since, run the command with `-Force`.
- **Uncertain items** get the same decision card as an import (5.6).

> [!TIP]
> **Command line:** a copy is one `-Mode Copy` command; `-WhatIf` shows the plan first. Every parameter is in the [Reference guide](MailboxTransfer-Guide.md).

<!-- icon: clock -->
## 9. Long jobs

| At a glance | |
|---|---|
| **Realistic time** | Import: **1 to 3 GiB per hour** per mailbox (about 1.3 with ordinary mail), so 50 GB takes one to two days. Export: 30 to 150 GiB per hour. PST work: disk speed. |
| **Stop and continue** | Stop, close or switch off at any time. **Continue** does only what is left. |
| **Sleep** | If the PC sleeps, the job stops. On wake it says *Resumed after sleep*, or you press **Continue**. |

### 9.1 How long it takes

Microsoft limits how much goes into one mailbox, on purpose. Your PC does not change that. The console shows a **range** before you start, and a better one while it runs.

![How fast: import 1 to 3 GiB per hour, export 30 to 150, PST at disk speed](images/readme-speed-light.png)

> [!NOTE]
> **Keep the PC awake.** Tick **Keep this PC awake while it runs** in **Expert mode** on Verify (off by default). It stops sleep from inactivity. It cannot stop a closed lid, a sleep you choose, or a restart.

### 9.2 What happened, and what to do

| What happened | What you see | What to do |
|---|---|---|
| You clicked **Stop and keep progress** | *Stopped*; the Run page stays and its button says **Continue** | **Continue** now or later |
| The window was closed | The job is in **Continue a job** | **Continue** |
| The PC slept | *Resumed after sleep* | Nothing |
| The PC restarted or lost power | The job is in **Continue a job** | **Continue**. An uncertain item is looked for, never guessed. |
| The network dropped | *We cannot reach Microsoft. Trying again every 30 seconds.* | Check the connection |

![An import that was stopped: nothing is lost, the button says Continue](images/console-run-import-stopped-light.png)

![An import after the PC slept: the page says so and carries on](images/console-run-import-sleep-light.png)

### 9.3 Continue a job

![Run, then stop, sleep or close, then continue: only what is left is done](images/guide-continue-light.png)

**Do:**

1. Open the console. On **Task**, find your job in **Continue a job**. Unfinished jobs are on top; finished ones are in the fold **Finished (n)**.
2. Click **Continue** on its line.
3. Read the **Resume** page: what is done, what is checked again, where it restarts.
4. Click **Continue** (or **Back to the jobs**).

**You should see:** the Run page, starting with *Resume: reading what is already done*. Only what is left is done.

![The Resume page of an export that stopped on an error: what is kept, what is read again, where it restarts](images/console-resume-export-light.png)

![The Resume page of an import: what is already done, what is checked again, where it restarts](images/console-resume-import-light.png)

![The Resume page of a copy: the first part, reading the source mailbox, is the one that resumes](images/console-resume-copy-light.png)

![The Run page of a job that is continued: the first step reads what is already done](images/console-run-export-resumed-light.png)

![Continue a job: why each job stopped, when, and the step reached, with Continue, Open the report and Delete](images/console-jobs-light.png)

| The line says | What to do |
|---|---|
| *Interrupted on …: the PC was shut down or restarted, or the tool was closed* | **Continue** |
| *Stopped by you on … (Stop and keep progress)* | **Continue** when you want |
| *Stopped by an error on …* (for example *The disk is full*) | Fix the reason, then **Continue** |
| *Stopped on … because the sign-in expired* | Sign in again on Setup, then **Continue** |
| *Almost done on …: an item needs your decision* | **Continue**; the item is looked for again (5.6) |
| *Not finished on …* | **Continue** later |
| *This job needs the application sign-in* | Choose **The application (certificate)** on Setup, then **Continue** |
| *Running now, in another window or process* (no button) | Wait, or stop it where it runs |
| *Finished on …* | **Open the report**, or **Delete** (9.4) |

A job started from the command line is in the same list. A list of mailboxes (9.7) is one line: **Continue** on that line does what is left of the whole list.

**A job that reads an Exchange Server** continues from the same server. If you signed in with **Another account**, the console asks for its password again: it is never saved. From the command line, a job started with `-SourceCredential` is run again with it; `-ResumeJob` alone refuses and says so.

### 9.4 Delete a job you do not need

**Do:** on **Task**, in **Continue a job**, click **Delete** on the line. Read the dialog, then click **Delete the job**. Nothing is deleted before you click; **Cancel** keeps everything. An unfinished job cannot be continued once deleted.

**You should see:** the job leaves the list. Only its folder goes (log, report, events). Your store, PST files, source files and mailboxes are never touched.

![The question before a job is deleted: it names the job and says exactly what goes](images/console-delete-job-light.png)

<details>
<summary>The copy store, and when Delete is refused</summary>

- **A finished copy** offers **Also delete the copy store**, unticked. Tick it only when you no longer need the proof. For an unfinished copy it is grey: the import part still reads the store.

![A copy that is not finished: the box for the copy store is grey, and says why](images/console-delete-job-unfinished-light.png)
- **A PST import** that is not finished cannot be continued once its folder is deleted. Import the same PST again: the messages already sent are not sent twice.
- **Refused:** a job that is running; a job of a batch that is not complete; a job whose folder another job uses.

</details>

### 9.5 All jobs, and old jobs

- **All jobs** (on **Task**, or in **Reports and log**) opens `overview.html`: one row per job, with result, items, data, duration and a link to its report.
- Jobs that need you come first. Filter by result, task or period (today, 7, 30 or 90 days), or search a mailbox or folder. **Reset the filters and the order** starts again. It shows 200 rows; **Show more** adds more. It follows the theme of your browser.
- Two jobs that end together cannot damage it. If it cannot be written, the job is not affected: a warning says so.
- After **90 days**, the folder of a **finished** job is removed (the log names each one). Jobs you can still continue are never removed. Stores, selections and PST or EML files are never touched.
- To change the delay, add `Jobs = @{ RetentionDays = 30 }` to your configuration file (0 keeps everything).

### 9.6 From the command line

In PowerShell 7, in the tool's folder:

| Command | What it does |
|---|---|
| `.\Invoke-MailboxTransfer.ps1 -Mode Status` | Lists the jobs, unfinished first, each with its name |
| `.\Invoke-MailboxTransfer.ps1 -ResumeJob <name>` | Continues a job, in the folder it first ran in |
| `.\Invoke-MailboxTransfer.ps1 -RemoveJob <name>` | Deletes a job, after asking (`-RemoveCopyStore` for a finished copy) |

### 9.7 Many mailboxes

| At a glance | |
|---|---|
| **For** | importing into many mailboxes, or exporting them, from one list |
| **Where** | the console, task **Many mailboxes**; or the command line, which also copies many mailboxes |
| **You get** | up to four mailboxes at the same time, one report, and **Continue** for what is left |

**The list** is a CSV file: the first line names the columns, then one line for each mailbox. The console makes it for you, and reads it again each time you save it in Excel.

![The list of an import. 1: import or export. 2: the list, and the buttons that make one. 3: every line, checked](images/console-many-from-light.png)

#### Import many PST files

**Before:** put the PST files in one folder, with **one subfolder for each person**. Name each subfolder after the address, for example `alex@contoso.com`.

**Do:**

1. On **Setup**, choose **The application (certificate)**: with **Me** you import into your own mailbox only. Click **Choose a task**, then **Many mailboxes**, then **Continue**.
2. Keep **Import into these mailboxes** and **PST files**. Click **Make it from a folder…**, pick the folder, then **Make the list**. If the names are not addresses (`alex`), type the domain (`contoso.com`): it completes them.
3. Look at the lines. A line to correct comes first and says why: click **Open the list**, correct it, save it.
4. Click **Continue**. Choose **Archive** or **Primary mailbox**, the folder, and how many mailboxes work at the same time. Give the job a name.
5. Click **Continue to Verify**. Read the checks, tick the box, then **Start the imports**.

**You should see:** every mailbox with what it is doing. **To look at** keeps the ones that need you.

![A list with two lines to correct: they come first, each with its reason](images/console-many-from-problems-light.png)

![Where the items go, and how it runs](images/console-many-to-light.png)

![Verify: what will be done, the checks, the box to tick and the same from the command line](images/console-verify-many-light.png)

![The run: each mailbox, its progress, and the filters](images/console-run-many-light.png)

**At the end:** each line to look at says why and what to do. **Continue** tries these lines again; the ones that are complete are not done again. A mailbox that is finished except for messages that were refused, or that could not be read in a damaged PST, is not tried again either: it would change nothing. **Open the report** gives one page for the whole list.

![The end of a list: what is complete, what to look at, and Continue](images/console-done-many-light.png)

> [!TIP]
> **First time?** Start with a list of two or three mailboxes. Four mailboxes at the same time go about four times as fast as one: Microsoft limits the speed of each mailbox, not of the whole.

#### Export many mailboxes

**Do:**

1. As above, choose **Many mailboxes**, then **Export these mailboxes**.
2. Click **Type the addresses…** and paste them, one on each line or a column of Excel. Or **Browse…** to a list you have.
3. Click **Continue**. Choose what to export (Primary, Archive or both) and the folder of the PST files.
4. Click **Continue to Verify**, then **Start the exports**.

**You should see:** one PST for each mailbox, named after its address. Plan the disk: about twice the size of the mailboxes.

![An export of a list: the mailboxes and what is exported of each one](images/console-many-from-export-light.png)

#### Stop, close, continue

**Stop and keep progress** lets the mailboxes that are working finish the items being sent, and starts no other. After a stop, a restart or a closed window, find the job on the **Task** page, in **Continue a job**, and click **Continue** on its line.

#### The list in detail

In Excel, any CSV format works; comma or semicolon. The columns:

| For | Mode | Required columns | Useful optional columns |
|---|---|---|---|
| Export | `-Mode Export` | `UserPrincipalName` | `Location` (`Primary`, `Archive`, `Both`), `OutputPst`, `SelectionFile`, `Notes` |
| Import | `ImportPst`, `ImportEml` or `Import` | `Mailbox`, `Source` | `Location`, `TargetRoot`, `SourceMailbox`, `ArchiveStopGB`, `Notes` |
| Copy (command line) | `-Mode Copy` | `SourceAddress`, `TargetAddress` | `SourceLocation`, `TargetLocation`, `TargetLayout`, `TargetRoot`, `TargetArchiveRoot`, `SelectionFile`, `Notes` |

```text
Mailbox;Source;Location
adele.vance@contoso.com;D:\pst\adele;Archive
alex.wilber@contoso.com;D:\pst\alex.pst;Archive
```

- **The whole file is checked first.** Every problem is given with its line. Nothing starts while one is left. An export list ignores unknown columns; an import or copy list refuses them. A copy list written for an earlier version, without the newer columns, is still read.
- **The same address on two lines** is allowed for different places; its store and PST names then carry the Location. The same Location twice is refused (`Both` already covers Primary and Archive), and so are two lines that write the same PST. In an import, one mailbox can have several lines: they run one after the other.
- **Sign in once**, before the first line. Use **The application (certificate)**: it does not expire at night and reaches every allowed mailbox. With **Me**, only lines that write into **your own** mailbox are accepted, and only your own archive is read.
- **Never twice.** A line run again adds only what is not there yet.
- **On an Exchange Server:** choose it on the **To** page. The job runs as **the Windows account that runs the console** (or the command): no password goes in a list.

#### From the command line

The page **Verify** shows the exact line, with **Copy**. First the list, made from a folder that holds one subfolder for each person; then an import; then an export:

```powershell
Import-Module .\MailboxTransfer.psd1
New-MbtImportList -Path D:\pst -Domain contoso.com -Destination D:\lists\imports.csv
.\Invoke-MailboxTransfer.ps1 -Mode ImportPst -MailboxCsv D:\lists\imports.csv -BatchName Wave1 -Mailbox Archive -TargetRoot 'Imported PST' -ParallelMailboxes 4 -AppOnly
.\Invoke-MailboxTransfer.ps1 -Mode Export -MailboxCsv D:\lists\mailboxes.csv -BatchName Leavers -Mailbox All -OutputPst D:\Exports -ParallelMailboxes 4 -AppOnly
```

- **Try it first** with `-WhatIf` at the end: the list is checked and shown, nothing is written.
- **You should see** one line per mailbox as it ends: `+` complete, `!` not complete, `x` failed.
- **To continue**, run the same command again, or `-Mode ImportPst -ResumeBatch Wave1`. A list started here can be continued in the console, and the other way round.
- **Stop** with **Ctrl+C**, or create `stop.request` in `<work folder>\batches\<name>\`. Nothing is lost.
- **Exchange Server:** add `-TargetServer mail.contoso.com` for an import, `-SourceServer mail.contoso.com` for an export or a copy. Run it as the Windows account that has the right (a scheduled task, or `runas /netonly`).
- **Report:** `<work folder>\batches\<name>\report.html`. **Exit codes:** 0 all complete, 2 not complete (run again), 1 a problem in the file or a failed line.
- **Limits:** up to 4 lines at a time (`-ParallelMailboxes`, default 1).
- **A list never finished** keeps its job folders for good. Remove `<work folder>\batches\<name>` when you give it up.

Every column and option is in the [Reference guide](MailboxTransfer-Guide.md).

<!-- icon: lifebuoy -->
## 10. When something goes wrong

| | |
|---|---|
| **For** | any message or result you did not expect |
| **How** | find your theme, then your symptom; one row says what to do |
| **Still stuck** | stop and ask: send a photo of the screen and the **technical message** (click under the red message) |

### Sign-in and permissions

| Symptom | Cause | What to do |
|---|---|---|
| The sign-in window does not appear | It is behind another window, or the sign-in component is missing (Setup light) | Look in the taskbar, or click **Use a code instead** |
| *The code has expired. Get a new code.* | A code lasts 15 minutes | Click for a new code |
| Error **AADSTS7000218**, *public client* | The app registration does not allow the code sign-in | Ask your admin: **Allow public client flows: Yes** |
| Error **AADSTS50011**, *redirect URI* | The app registration lacks the Windows sign-in address | Send the address in the message to your admin; meanwhile use a code |
| *This sign-in is not allowed to do this…* | A permission is missing (403) | Send the permission name to your admin |
| *Your sign-in has expired* | Your company asks for a new sign-in | Sign in again, then **Continue** |
| **Continue to destination** grey, *Sign in first.* | You are not signed in | Sign in on **From** (4.2) |
| **From** of a copy says *Needs the application sign-in* | You chose **Me** and a mailbox of Microsoft 365 | Choose **The application (certificate)** on Setup, or read the mailbox from an Exchange Server |
| **Exchange Server** red on Verify, or a red message after **Connect to the Exchange Server** | The Windows account, its right, the server or the address of the mailbox | The message names it; see [Setup guide, 12.6](MailboxTransfer-Setup.md#126-if-it-fails) |
| *This job was started with a password … which is never saved* (from the command line) | A job started with `-SourceCredential`, `-TargetCredential` or a certificate password | Run its command again with it. In the console, **Another account** asks for the password again |
| The certificate sign-in fails | The certificate may have expired | Check its end date (chapter 2), then ask your admin |

### Mailboxes and Microsoft

| Symptom | Cause | What to do |
|---|---|---|
| *Microsoft slowed us down 7 times* | Throttling: Microsoft asks the tool to wait | Nothing; this is why imports take hours |
| *Not ready*, then *Not finished* | Microsoft is rearranging a very big archive | **Continue** later, usually the same day |
| *We cannot find this mailbox* | Wrong address, mailbox not in Exchange Online, or no archive | Check the address |
| *…cannot be reached by the mailbox import-export API* | The mailbox is soft-deleted or inactive | Ask your admin to restore or recover it, then run again |
| The archive is missing from **Where to look** | `User.Read.All` is missing | Type the **Archive mailbox id** (4.3) |
| No subjects in the message list | `Mail.Read` is missing | Export still works; ask your admin if you need subjects |
| *Checking…* or *Needs your decision* | An uncertain item: sent, no answer | See 5.6 |
| Slow even on a fast PC | Microsoft's limit per mailbox | Nothing; see chapter 9. Only several target mailboxes at once go faster (9.7). |

### Import and copy results

| Symptom | Cause | What to do |
|---|---|---|
| *Waiting for room*, *The mailbox is full* | No room left in the mailbox or archive | Ask your admin for more room, then **Continue**: nothing was refused |
| *The archive has reached the size limit of the import* | An archive gets more room from Exchange at 90 GB, which can take 30 days | **Continue** later, or tick **No size limit for the archive** |
| *PST files in use* | Outlook, or another job, has the file open | Close it there, then **Continue** |
| A PST is *not imported again* | It was imported into this mailbox before | Nothing; or tick **Import again what is already in the mailbox** (5.2) |
| *…larger than Exchange accepts* | One item exceeds your company's limit | It is listed and skipped; ask your admin to raise the limit |
| Duplicates after **the same folder names** | Import adds; it does not compare | Delete the extras yourself; use a new folder next time |
| Created date is the import date | Exchange sets it | Nothing; the received date is kept |
| A folder *Restored deleted items* appears | The source held deleted items | Nothing; they are ordinary items now |
| **Start** grey, *Tick the box to unlock Start.* | The box is not ticked, or a change cleared it | Tick the box again (5.3) |

### Files, disk and PST

| Symptom | Cause | What to do |
|---|---|---|
| *The disk D: is full* | No room for the store or the PST | Free space or choose another disk, then **Try again** |
| *"AUX" is a name Windows keeps for itself* | `AUX`, `CON`, `NUL`, `COM1`… are reserved | Type another name |
| Amber line on **From**: *This file is damaged* | Its folders cannot be read as they are | Go on: the import repairs it into a copy first |
| A damaged PST *could not be repaired: Not enough disk space* | The copy needs the size of the file and 1 GB more | Free some space, then import the same file again |
| After a repair: *partly recovered* or *lost* | Part of the data could not be read | Look in **Recovered items**; keep the original |
| The PST opens but a part is missing | A split PST has several files | Open `adele-002.pst`… too; the manifest lists them |
| An import of a split PST: only one part is there | A part was moved or renamed | Put `adele.pst`, `adele-002.pst`… in the same folder and pick `adele.pst`: the import takes them all |
| Outlook says the PST is too big, or asks to repair it | Outlook's own limit, or Outlook rebuilding its index | Use the split size; if our **Check** says clean, let Outlook finish |
| *The export is already open by another process* | One job at a time per store | Wait for the other job, or close it |
| *Resumed after sleep*, *Stopped* | The PC slept or the job was stopped | **Continue**; nothing is lost |

### Start-up and the tool's own files

| Symptom | Cause | What to do |
|---|---|---|
| A red light on Setup, or an error before the window opens | Files blocked, or PowerShell older than 7.6 | Unblock (3.3); update PowerShell; **Check again** |
| *Package integrity: SHA256 mismatch*, *missing inventory path*, *unexpected stable file* | A file of the tool was changed, removed or added, or the ZIP was re-saved by another program | Download the release ZIP again into a clean folder, then unblock |
| *verifier must have the trusted, timestamped owner signature* | The files are not those of the release | Download the release ZIP again (not *Source code*) |
| *PackageIntegrity.psd1 is missing* | You started a copy of the repository | Use the ZIP of the latest release |

> [!TIP]
> Never edit the tool's files. Your settings go in `config\MailboxTransfer.config.local.psd1`, which is not checked. Keep your exports outside the tool's folder.

<!-- icon: book -->
## 11. Words

![Eight words in pictures: mailbox, archive, export store, PST file, plan, throttling, uncertain item, job](images/guide-dictionary-light.png)

![What happens to an item that is sent and not answered: looked for after five minutes, then marked done, sent again, or left for your decision](images/guide-uncertain-light.png)

![A PST split into parts of 50 GB: adele.pst, adele-002.pst, and the manifest that lists them](images/guide-pst-split-light.png)

Every word below is a word you see on the screen or in this guide. **Where to look** says where you find it.

| Word | What it is | Where to look |
|---|---|---|
| **Admin** | The person who registers the tool in Entra ID and grants the permissions. | The [Setup guide](MailboxTransfer-Setup.md). |
| **Another account** | On the **From** page with an Exchange Server: a Windows account other than the one running the console. You type its name (`DOMAIN\account`) and its password; the password stays in memory and is never saved. | **Sign in as**, in the card **Exchange Server**. |
| **App registration** | The tool's identity in Microsoft Entra ID, created once by the admin. Not an account. | The [Setup guide](MailboxTransfer-Setup.md). |
| **Archive** | A second mailbox for old mail. The console shows it as one place. | **Where to look**, second line. |
| **Certificate** | A file on your PC that proves the tool's identity for **The application (certificate)**. | The box **Sign-in** of the **Setup** page. |
| **Check / Repair** | Check: a read-only test of a PST file. Repair: writing a new, repaired PST from a damaged one. | The **From** and **To** pages of *Check and repair a PST*. |
| **Command line** | The same job written as one line of text. The console shows it, with **Copy**. | **The same from the command line**, on **Verify** and **Next steps**. |
| **Configuration file** | `config\MailboxTransfer.config.local.psd1`: your tenant id and application id. | The box **Files and folders** of the **Setup** page. |
| **Connect** | The button that opens the Exchange Server with the server, the mailbox and the account you typed. A **Connected** pill says it worked. | **Connect to the Exchange Server**, on the **From** page. |
| **Continue** | Run a job again: only what is left is done. | The **Task** page, and the **Next steps** page. |
| **Device code** | A short code you type on a web page, on any device, to sign in. | **Use a code instead**. |
| **Exchange Server** | Exchange in your organisation's own servers (on-premises), not in Microsoft 365. | **Where is the mailbox?** on the **From** page of an export or a copy, and on the **To** page of an import or a copy. |
| **Expert mode** | Four tuning numbers and **Keep this PC awake while it runs**. Not needed. | The bottom of the **Verify** page. |
| **Export store** | A folder holding what the tool downloaded, checked item by item. Only this tool reads it. | The **To** page, *Export store only*. |
| **FullAccess** | An Exchange right that lets you open another mailbox. On an Exchange Server, **Full Access on this mailbox**. | Ask your admin (chapter 2). |
| **Impersonation** | An Exchange right that lets one account open the mailboxes of a list, as if it were their owner. The recommended way to open a mailbox on an Exchange Server. Reading needs no write right. | **How the tool may open it**, in the card **Exchange Server**. |
| **Item** | One thing in a mailbox: a message, an appointment, a contact. | The counts next to each folder. |
| **Job** | One run: an export, an import, a copy, a check. | **Continue a job** on the **Task** page. |
| **Log file** | A text file of what a run did, line by line, with the time. Send it when something fails. | **Open the log**, on the **Next steps** page. |
| **Mailbox** | Your mail, calendar and contacts on Microsoft's servers (or on your Exchange Server). | The box **Mailbox** on the **From** page. |
| **Me** | The sign-in mode where you sign in with your own work account (delegated). | The box **Sign-in** of the **Setup** page. |
| **Not ready** | A folder Microsoft is still moving in a very big archive. It cannot be read yet. | An amber note and *not ready* on the Run page. |
| **Operator** | The person who runs the tool: you. | |
| **Period** | The days between which a message was received. Default: all dates. | The line **Period**, under the browser of the **From** page. |
| **Permission** | A right the tool asks Microsoft for, granted once by the admin (admin consent). | Chapter 2. |
| **Plan** | What will be done, with the time. Nothing starts before **Start**. | The **Verify** page. |
| **Primary mailbox** | The main mailbox of a person. | **Where to look**, first line. |
| **PST file** | A file Outlook opens that holds folders and messages. Big ones are split into parts. | The **To** page, *PST files*. |
| **Recoverable Items** | A hidden folder where deleted mail waits, 14 to 30 days. | The box **Include deleted items**, and the folder in the browser. |
| **Refused item** | An item the mailbox would not accept. Listed with the reason, then skipped. | The **Next steps** page. |
| **Selection** | What you ticked. | **Your selection**, on the **From** page. |
| **Shared mailbox** | A mailbox used by several people, with no password of its own. | The link **A shared mailbox, or another user's mailbox**. |
| **Sign-in window** | The Microsoft window that opens over the console, where you type your account. | **Sign in...** on the **From** page. |
| **Signed** | A digital stamp that proves a file comes from its author and was not changed. The tool checks it at each start. | Right-click a `.ps1`, *Properties*, *Digital Signatures*. |
| **Stop and keep progress** | Stops the job cleanly. Nothing is lost. | Bottom left of the Run page, or **Pause** on the running step. |
| **Tenant id** | The id of your company's space at Microsoft. | The box **Sign-in** of the **Setup** page, and the configuration file. |
| **The application (certificate)** | The sign-in mode where nobody signs in: a certificate proves the identity (app-only). | The box **Sign-in** of the **Setup** page. |
| **Throttling** | Microsoft makes the tool wait because it asks too much, too fast. Normal. | *Microsoft slowed us down N times* on the Run page. |
| **Uncertain item** | An item sent with no answer. It may be in the mailbox or not; the tool looks for it, or asks you. | The step *Check the uncertain items*, and *1 item needs your decision*. |
| **Work folder** | Where the tool keeps its jobs, stores and logs. | The box **Files and folders** of the **Setup** page. |

---

**Next:** the [Reference guide](MailboxTransfer-Guide.md) has every setting, permission, format, exit code and limit.
