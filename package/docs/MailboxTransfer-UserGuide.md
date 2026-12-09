---
title: Mailbox Transfer
subtitle: User guide
version: 1.5.0
author: Nicolas Fabert
updated: 2026-12-08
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

### Which task is mine?

| I want to… | Task | Changes a mailbox? | Chapter |
|---|---|---|---|
| keep a copy of a mailbox, or some folders, on my disk | **Browse and export** | No, it only reads | 4 |
| put a PST file, an export or `.eml` files into a mailbox | **Import** | Yes, it only adds | 5 |
| fix a PST file that Outlook calls damaged | **Check and repair a PST** | No, it works on files | 6 |
| only look inside a PST file or an export | **Open an export or a PST** | No | 7 |
| copy one mailbox into another, in one task | **Copy to another mailbox** | Yes, it only adds | 8 |

![The five task cards: Browse and export, Import, Copy to another mailbox, Check and repair a PST, Open an export or a PST](images/readme-tasks-light.png)

### The path: five pages

You set up the PC once (chapter 3). After that, every task follows the same five pages.

```steps
Setup | Is this PC ready? How do you sign in? Nothing to type if the configuration file is filled in.
Task | **What** you want to do, **From** where, **To** where.
Verify | Read the checks and the plan. Nothing starts before you press **Start**.
Run | Wait. You can stop and continue later.
Next steps | Read the result in plain words. Buttons offer what to do next.
```

### The screen in four places

| Where | What it is |
|---|---|
| **Top: the row of five circles** | The stepper. The crimson circle is your page; a tick is a page you finished. Click a finished page to go back. |
| **Top right** | **System**, **Light**, **Dark** (the look), the version, and the links **User guide** and **Latest release**. |
| **Middle** | One question per page. The answer marked **recommended** is the safe one. |
| **Bottom strip** | **Back** on the left, the main button on the right. If the main button is grey, the sentence between them says why. |

![The Task page. 1: the stepper. 2: the five task cards. 3: the jobs you can continue. 4: what will happen](images/console-task-light.png)

> [!TIP]
> **Every run is also a command.** The Verify and Next steps pages show **The same from the command line**, with a **Copy** button. You never have to type it.

### The example in this guide

The pictures use `contoso.com` and the mailbox `adele.vance@contoso.com`. Replace them with your company and your mailbox. Paths such as `D:\Exports\adele` are examples too.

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

<details>
<summary>Which permission does each task need? (for your admin)</summary>

| Permission (Microsoft Graph) | Export | Import | What happens without it |
|---|:-:|:-:|---|
| `MailboxFolder.Read` | ✓ | | Export fails |
| `MailboxFolder.ReadWrite` | | ✓ | Import fails |
| `MailboxItem.Read` | ✓ | ✓ | The task fails |
| `MailboxItem.Export` | ✓ | | Export fails |
| `MailboxItem.ImportExport` | | ✓ | Import fails (it also covers export) |
| `Mail.Read` | ✓ | ✓ | No subjects in the list; the period uses the arrival date |
| `User.Read.All` (optional) | ✓ | ✓ | You type the archive id once (3.6) |
| `Mail.ReadWrite` | | `.eml` with Exchange conversion only | That option fails |

With **The application (certificate)**, the same names end in `.All`. The exact list is in the [Setup guide](MailboxTransfer-Setup.md).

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
2. Under **Assets**, click **`MailboxTransfer-1.5.0.zip`** (the number may be newer). Not *Source code*.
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

**Do:** double-click **`Start-MailboxTransferConsole.cmd`** in the tool's folder.

**You should see:** after a few seconds, the window on its first page, **Setup**. The first start takes a little longer. Nothing is installed.

**If not:** a message about the PowerShell version means you need **PowerShell 7.6** or later. Ask your admin (`winget upgrade Microsoft.PowerShell`). Windows PowerShell 5.1 is not enough.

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
| **This computer** | Five lights: PowerShell 7.6, **Sign-in component (MSAL)**, **Work folder** (needs 5 GiB free), **Network connection**, **Files unblocked**. **Check again** looks again. |
| **Sign-in** | The mode, and the values read from the configuration file. **Change for this run** lets you type others; nothing is saved. |
| **Files and folders** | The configuration file (**Reload**, **Open**) and the work folder. **Choose a folder...** changes it for this run only. |

**If not:** a red light says what to fix. Fix it, then click **Check again**. The two file tasks work even with a red network light.

<details>
<summary>Expert: the ids of your mailbox (only with Me)</summary>

Without `User.Read.All`, Microsoft may not say where your archive is. Then the archive is missing from the list.

1. Ask your admin for the ids. They find them with `Get-MailboxLocation -User <your address>`.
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

### 4.2 Sign in

**Do:**

1. Type the address of the mailbox.
2. Click **Sign in...**.
3. In the Microsoft window that opens over the console, sign in with your work account.

**You should see:** a green line: *Signed in as adele.vance@contoso.com.*

![Before signing in. 1: the Sign in box. 2: the address. 3: the Sign in button](images/console-signin-light.png)

> [!TIP]
> If Windows asks whether to stay signed in to all your apps, choose **No, sign in to this app only**.

<details>
<summary>If not: the window does not open, or a red message appears</summary>

- **Nothing opens.** Look in the taskbar: the window may be behind. Or click **Use a code instead**. On any device, open the web address shown and type the code. It is valid 15 minutes.
- **A red message names a redirect address.** Send the address (`ms-appx-web://microsoft.aad.brokerplugin/…`) to your admin. Meanwhile, use **Use a code instead**.
- **A red message names a permission.** Send that name to your admin.
- **Your sign-in has expired.** Sign in again. Nothing is lost.

![The sign-in with a code. 1: the Sign in box. 2: the code, the web address and when the code ends](images/console-signin-code-light.png)

</details>

### 4.3 Pick the places to look

**Do:** in **Where to look**, tick **Primary mailbox**, **Archive**, or both.

**You should see:** the folder list appears, with a count and size under each place.

<details>
<summary>If not: the archive is missing or not ready</summary>

- **"Some folders of the archive may not be ready yet".** Normal on a very big archive. Those folders say **not ready**. The tool tries them later; nothing is exported empty.
- **This mailbox has no archive.** There is nothing to find.
- **The archive could not be looked up.** `User.Read.All` is missing. Ask your admin for it, or for the archive id. Type the id in **Archive mailbox id**, then click **Look again**.

</details>

<details>
<summary>Another mailbox, or deleted items</summary>

- **A shared or other mailbox.** Click **A shared mailbox, or another user's mailbox** and type its address. With **Me** you need FullAccess, and only its Primary is listed. With **The application (certificate)**, its archive is listed too.
- **Deleted items.** Tick **Include deleted items (Recoverable Items)** to also get what was emptied from *Deleted Items*. Exchange keeps it 14 days by default, up to 30. Tick it first: changing it reloads the list. Those items are saved apart, in a *Recoverable Items* folder.

</details>

### 4.4 Choose what to take

**Do:** above the tree, choose one:

- **Everything (recommended)**: all the places ticked in **Where to look**. Nothing more to tick.
- **Only what I tick**: tick folders in the tree, or open a folder and tick single messages.

**You should see:** the line at the bottom counts your choice, for example *3 folders ticked: 1,240 items*. A half-filled box means "part of this folder".

![Browsing. 1: Mailbox. 2: Where to look. 3: folders and messages. 4: reading pane. 5: deleted items and your selection. 6: Period. 7: Everything or Only what I tick](images/console-from-browse-light.png)

**If not:** messages without a subject mean `Mail.Read` is missing; you can still export. A very big archive may show only sizes and dates for some folders: that is normal.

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
- It needs `Mail.Read`. Without it, or in a folder Microsoft will not read, the **arrival date** is used. The end of the job says so in **Date used**.
- Calendar items, contacts, tasks and notes have no received date. They use their arrival date.
- An item with no date at all is kept.
- A message you tick one by one is always exported, whatever its date.
- Items outside the period are **skipped, not an error**. The end of the job counts them.

</details>

When ready, click **Continue to destination**.

### 4.6 Choose where to save

**Do:**

1. Pick a format: **PST files** (Outlook opens them), **Export store only** (quick to import later), or **EML files** (one file per message).
2. Pick a folder on this PC and a file name.
3. Click **Continue to Verify**.

**You should see:** the **Disk space** box, with *There is enough disk space.*

![Where to save. 1: format, folder and file name. 2: disk space. 3: Continue to Verify](images/console-to-pst-light.png)

**If not:** a red line says the disk is too small. Pick a bigger disk, or tick less.

<details>
<summary>Split PST files, reserved names, the working store</summary>

- A big PST is **split** into parts of about 50 GB: `adele.pst`, `adele-002.pst`… Keep them together. **More options** changes the size.
- Windows reserves some names (`AUX`, `CON`, `NUL`, `COM1`…). The box refuses them.
- **Keep the working store** (ticked by default) lets you rewrite the PST or import later without downloading again. It uses more disk.

</details>

### 4.7 Verify

**Do:** read the page, then click **Start the export**.

**You should see:**

- **Checks**: a green tick each.
- **What will be done**: the steps, where it is saved, the size and the **time** as a range.
- **What is in it**: the folders, items and sizes.
- **The same from the command line**, with **Copy**.

![The Verify page of an export. 1: checks. 2: what will be done, with the time range. 3: what is in it. 4: the command line. 5: Start](images/console-verify-export-light.png)

**If not:** amber is a warning to read. Red means something does not fit: go **Back**. *Microsoft did not answer correctly* is a service hiccup: click **Check again**.

<details>
<summary>Start is not ready yet, the numbers say "at most", Expert mode</summary>

- **Start unlocks when the plan is checked.** The first check reads the folders, for example *1,240 folders read, 34 s*. On a big mailbox it takes up to a minute.
- **Size unknown.** Microsoft gives no size for big calendar, contact or task folders in advance.
- **With a period, numbers say "at most".** The exact count comes at the end of the job.
- **Expert mode** (bottom) holds four tuning numbers and **Keep this PC awake while it runs**. For this run only; you do not need them.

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

To stop, click **Stop and keep progress**, or **Pause** on the running step. Nothing is lost (chapter 9).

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

**You should see:** **What to do next** with buttons, for example **Import into a mailbox** or **Continue**. **Reports and log** opens the report.

> [!NOTE]
> **The report** (`report.html`) is written at the end of every job. It holds the result, the steps with times, the waits, the warnings and one row per folder. It needs no network and can be sent as is. With a period, it counts **Items kept**, **Outside the period** and **Kept without a date**.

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
| **Time** | hours for a big file (about 4 GiB per hour) |

> [!CAUTION]
> **An import writes to a real mailbox and cannot be undone by the tool.** Do your first one into a test mailbox. To remove what was added, delete it yourself in the mailbox.

### 5.1 Pick the source

**Do:**

1. On **Setup**, click **Choose a task**, then the card **Import**, then **Continue**.
2. Choose the kind: a PST file (or a folder of parts), an export store, or EML files.
3. Click **Browse…** and pick it.

**You should see:** the file is checked at once: its size, its parts, and whether it is clean.

![The import source. 1: the file and what the check found. 2: what is inside, a tick per folder](images/console-import-from-light.png)

**If not:** an amber line *the file has errors* means the file is damaged. Repair it first (chapter 6), or import anyway: unreadable items are listed and skipped.

> [!TIP]
> **Everything (recommended)** imports the whole source. **Only what I tick** imports the folders you tick, with the folders below them.

### 5.2 Choose the destination

**Do:**

1. Under **Where is the mailbox?**, keep **In Microsoft 365** (the usual case), or see *On an Exchange Server* below.
2. Sign in, as in 4.2.
3. Pick **Primary mailbox** or **Archive**.
4. Choose **a new folder** (recommended) or **the same folder names**.
5. Click **Continue to Verify**.

**You should see:** the mailbox, and for an archive its size and quota when known. The new folder is named for you, for example *Imported archive-2019 2026-11-12*.

![Importing as Me: it goes into your own mailbox, Primary or Archive; no other address can be typed](images/console-import-to-me-light.png)

**If not:** with **Me**, there is no box for another address: you import into your own mailbox. For a shared or other mailbox, choose **The application (certificate)** on Setup.

> [!WARNING]
> **"The same folder names" twice creates duplicates.** The tool adds; it does not compare with what is there. Use a new folder each time.

#### On an Exchange Server (on-premises)

For a mailbox of Exchange 2016, 2019 or Subscription Edition in your own servers. There is no Microsoft 365 sign-in: the **Windows account that runs the console** signs in to Exchange. Your Exchange administrator prepares that account once ([Setup guide, chapter 12](MailboxTransfer-Setup.md#12-import-into-an-exchange-server-on-premises)).

**Do:**

1. Start the console **as that account**: Shift + right-click `Start-MailboxTransferConsole.cmd` › **Run as different user**.
2. Under **Where is the mailbox?**, choose **On an Exchange Server of your organisation**.
3. Type the **server** (the name of Outlook on the web, for example `mail.contoso.com`) and the **address** of the mailbox.
4. Keep **Impersonation (recommended)**, or choose **Full Access** if that is the right your administrator gave.
5. Pick **Primary mailbox** or **Archive**, and the folder, as above. Click **Continue to Verify**.

![Importing into an Exchange Server: the server, the mailbox address and how the tool may open it; the Windows account of the console signs in](images/console-import-to-exchange-server-light.png)

**You should see:** on Verify, the line **Exchange Server** turns green once the tool has signed in and opened the mailbox.

**If not:** the message says what is missing, in Exchange words: the account, the right, the address. Give it to your Exchange administrator; [Setup guide, 12.5](MailboxTransfer-Setup.md#125-if-it-fails) lists every case.

<details>
<summary>Deleted items in the source</summary>

Exchange does not accept an import into the hidden deleted-items folder. So deleted items come back as ordinary items, in a folder named **Restored deleted items**. The page says so in a blue box.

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

### 5.4 Run

**Do:** nothing. A big import takes hours: Microsoft accepts only a few GiB per hour per mailbox. A faster PC does not help.

**You should see:** the steps *Check the PST files*, *Create the folders*, *Send the items*, *Check the uncertain items*, *Final check*. The time left is a range, for example *between 5 h 10 min and 6 h 30 min*.

![An import running. 1: the bar and the time range. 2: the steps. 3: the folders](images/console-run-import-light.png)

> [!NOTE]
> The time left is measured on the last 30 minutes. It stays empty for the first 10 minutes, and again after a sleep.

### 5.5 Check in Outlook

**Do:** open the mailbox in Outlook or Outlook on the web. Find the new folder.

**You should see:** the folders of the source, with the messages. The received date is the original. The created and modified dates are the import time: Exchange sets them.

**If not:** the folder can take a few minutes to appear.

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

> [!TIP]
> **Command line:** an import is `-Mode ImportPst`, `ImportEml` or `Import`. Copy the exact line from the Verify page. Details in the [Reference guide](MailboxTransfer-Guide.md).

<!-- icon: tool -->
## 6. Check and repair a PST

| | |
|---|---|
| **For** | a PST file Outlook calls damaged, or will not open |
| **Changes the original?** | Never. The repair writes a new file. |
| **Needs** | no sign-in, no network |

### 6.1 Pick the file

**Do:**

1. On **Setup**, click **Choose a task**, then **Check and repair a PST**, then **Continue**.
2. Click **Browse…** and pick the file.

**You should see:** the check starts by itself. It only reads. Then a title gives the number of **errors** and **warnings**, with a sentence such as *The file has damage, but it can probably be repaired*.

![The check of a damaged file. 1: the file. 2: what was found, and the level that repairs it. 3: Repair into a new file](images/console-repair-from-damaged-light.png)

**If not:** if the file is clean, the page says so: nothing to repair. The **Exit code** line is for your admin: 0 clean, 2 warnings, 1 errors.

### 6.2 Repair into a new file

**Do:**

1. Click **Repair into a new file**.
2. Keep or change the proposed name, for example `contoso-archive-2019.repaired.pst`. The disk needs as much room as the file.
3. Click **Continue to Verify**, then **Start the repair**.

**You should see:** the Run page, step by step.

![Repair: the new file and the room it needs](images/console-repair-to-light.png)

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

**Then:** open the new file in Outlook (4.10). Keep the original until you are sure.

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

```flow
mail | Source mailbox | only read
arrow | 1 | read into a store
database | Store on this PC | stays as proof
arrow | 2 | add to the target
mail | Target mailbox | only gets new items
```

- The store in the middle is what lets you stop and continue.
- Copying Primary **and** Archive uses one store, added once per part, the Primary part first.
- With **Me**, the card is not shown: Microsoft refuses a delegated write into another mailbox. To copy into your own mailbox as Me, export, then import.

![With the application, the Task page offers Copy to another mailbox](images/console-task-application-light.png)

### 8.1 Pick what to copy

**Do:**

1. On **Setup**, choose **The application (certificate)**, then click **Choose a task**.
2. Click **Copy to another mailbox**, then **Continue**.
3. On **From**, sign in and choose as in 4.2 to 4.5: the mailbox, the places, **Everything** or **Only what I tick**, the period.
4. Click **Continue to the mailbox that receives**.

**You should see:** the export browser, with a blue note: *Choose Everything, or tick what to copy*.

![What to copy: the Primary mailbox and the Archive both ticked](images/console-copy-from-both-light.png)

**If not:** the button stays grey until a place or an item is ticked.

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

![Both places, Mirror: each part has its own folder](images/console-copy-to-both-light.png)

**If not:** *This is the mailbox you copy from* means a part would write into the place it reads. A bad folder name (empty, starting with a dash, two slashes) shows an amber line.

<details>
<summary>The target has no archive, or Microsoft cannot tell</summary>

- **No archive:** *Mirror* and *All into the Archive* are not offered. The Archive part goes into the Primary mailbox.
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

![The copy of both places, after the tick: Start is ready](images/console-verify-copy-both-light.png)

**If not:** if you go **Back** and change anything, the tick clears: tick again.

### 8.4 Run

**Do:** nothing.

**You should see:** the export steps, then *Verify the export store*, *Create the folders*, *Send the items*, *Check the uncertain items*, *Final check*. With both places, the import steps come twice: *(Primary part)*, then *(Archive part)*.

![A copy of both places: the Primary part is done, the Archive part is being added](images/console-run-copy-both-light.png)

**If not:** items that could not be read do not block the copy. What was read is added, and the job ends *Not finished*. **Continue** does only what is left; a finished part is never redone.

### 8.5 Next steps

**Do:** open the target mailbox in Outlook. Find the new folders, for example *Copy of projects 2026-11-12* and *… (Archive)*.

**You should see:** the items read, the items added, the folders created, and the **store** kept on the PC.

![The end of a copy of both places: complete](images/console-done-copy-both-complete-light.png)

- **The store stays** as proof of what was read. **Open the store** shows it like a mailbox. Delete its folder, or the job (9.4), when you no longer need it.
- **Running the same copy again** adds nothing. To take what arrived since, run the command with `-Force`.
- **Uncertain items** get the same decision card as an import (5.6).

> [!TIP]
> **Command line:** a copy is one `-Mode Copy` command; `-WhatIf` shows the plan first. Every parameter is in the [Reference guide](MailboxTransfer-Guide.md).

<!-- icon: clock -->
## 9. Long jobs

| At a glance | |
|---|---|
| **Realistic time** | Import: about **4 GiB per hour** per mailbox, so 50 GB takes about half a day. Export: 30 to 150 GiB per hour. PST work: disk speed. |
| **Stop and continue** | Stop, close or switch off at any time. **Continue** does only what is left. |
| **Sleep** | If the PC sleeps, the job stops. On wake it says *Resumed after sleep*, or you press **Continue**. |

### 9.1 How long it takes

Microsoft limits how much goes into one mailbox, on purpose. Your PC does not change that. The console shows a **range** before you start, and a better one while it runs.

![How fast: import about 4 GiB per hour, export 30 to 150, PST at disk speed](images/readme-speed-light.png)

> [!NOTE]
> **Keep the PC awake.** Tick **Keep this PC awake while it runs** in **Expert mode** on Verify (off by default). It stops sleep from inactivity. It cannot stop a closed lid, a sleep you choose, or a restart.

### 9.2 What happened, and what to do

| What happened | What you see | What to do |
|---|---|---|
| You clicked **Stop and keep progress** | *Stopped* | **Continue** later |
| The window was closed | The job is in **Continue a job** | **Continue** |
| The PC slept | *Resumed after sleep* | Nothing |
| The PC restarted or lost power | The job is in **Continue a job** | **Continue**. An uncertain item is looked for, never guessed. |
| The network dropped | *We cannot reach Microsoft. Trying again every 30 seconds.* | Check the connection |

### 9.3 Continue a job

**Do:**

1. Open the console. On **Task**, find your job in **Continue a job**. Unfinished jobs are on top; finished ones are in the fold **Finished (n)**.
2. Click **Continue** on its line.
3. Read the **Resume** page: what is done, what is checked again, where it restarts.
4. Click **Continue** (or **Back to the jobs**).

**You should see:** the Run page, starting with *Resume: reading what is already done*. Only what is left is done.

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

A job started from the command line is in the same list. A job of a batch continues from the command line only: a dialog gives the command.

### 9.4 Delete a job you do not need

**Do:** on **Task**, in **Continue a job**, click **Delete** on the line. Read the dialog, then click **Delete the job**.

**You should see:** the job leaves the list. Only its folder goes (log, report, events). Your store, PST files, source files and mailboxes are never touched.

![The question before a job is deleted: it names the job and says exactly what goes](images/console-delete-job-light.png)

<details>
<summary>The copy store, and when Delete is refused</summary>

- **A finished copy** offers **Also delete the copy store**, unticked. Tick it only when you no longer need the proof. For an unfinished copy it is grey: the import part still reads the store.
- **A PST import** keeps its record in its job folder. Delete it before it ends, import the same PST again, and messages are added twice.
- **Refused:** a job that is running; a job of a batch that is not complete; a job whose folder another job uses.

</details>

### 9.5 All jobs, and old jobs

- **All jobs** (on **Task**, or in **Reports and log**) opens `overview.html`: one row per job, with result, items, data, duration and a link to its report.
- Jobs that need you come first. Filter by result, task or period, or search a mailbox or folder.
- After **90 days**, the folder of a **finished** job is removed. Jobs you can still continue are never removed. Stores, selections and PST or EML files are never touched.
- To change the delay, add `Jobs = @{ RetentionDays = 30 }` to your configuration file (0 keeps everything).

### 9.6 From the command line

In PowerShell 7, in the tool's folder:

| Command | What it does |
|---|---|
| `.\Invoke-MailboxTransfer.ps1 -Mode Status` | Lists the jobs, unfinished first, each with its name |
| `.\Invoke-MailboxTransfer.ps1 -ResumeJob <name>` | Continues a job, in the folder it first ran in |
| `.\Invoke-MailboxTransfer.ps1 -RemoveJob <name>` | Deletes a job, after asking (`-RemoveCopyStore` for a finished copy) |

### 9.7 Many mailboxes (batch)

| At a glance | |
|---|---|
| **For** | exporting, importing or copying many mailboxes from one list |
| **Where** | the command line only; the console shows a batch, read only |
| **You get** | one job per line, one batch report, and *the same command again continues* |

**The list** is a CSV file in UTF-8, comma or semicolon. One line per mailbox (or per import or copy):

| Batch | Mode | Required columns | Useful optional columns |
|---|---|---|---|
| Export | `-Mode Export` | `UserPrincipalName` | `Location` (`Primary`, `Archive`, `Both`), `OutputPst`, `SelectionFile`, `Notes` |
| Import | `ImportPst`, `ImportEml` or `Import` | `Mailbox`, `Source` | `Location`, `TargetRoot`, `SourceMailbox`, `Notes` |
| Copy | `-Mode Copy` | `SourceAddress`, `TargetAddress` | `SourceLocation`, `TargetLocation`, `TargetLayout`, `TargetRoot`, `TargetArchiveRoot`, `SelectionFile`, `Notes` |

```text
UserPrincipalName;Location;OutputPst;Notes
adele.vance@contoso.com;Both;;Finance
alex.wilber@contoso.com;Primary;;
```

**Do:**

1. Check the list and see the plan; nothing is written:

```powershell
.\Invoke-MailboxTransfer.ps1 -Mode Export -MailboxCsv D:\Batch\mailboxes.csv -BatchName Wave1 -OutputPst D:\Exports -StorePath D:\Stores -WhatIf
```

2. Run it, with the certificate, two mailboxes at a time:

```powershell
.\Invoke-MailboxTransfer.ps1 -Mode Export -MailboxCsv D:\Batch\mailboxes.csv -BatchName Wave1 -OutputPst D:\Exports -StorePath D:\Stores -ParallelMailboxes 2 -AppOnly
```

3. To continue, run the same command again, or `-ResumeBatch Wave1`.

**You should see:** one line per mailbox as it ends: `+` complete, `!` not complete, `x` failed.

- **The whole file is checked first.** Every problem is printed with its line. Nothing starts while one is left.
- **Sign in once**, before the first line. Use **The application (certificate)** (`-AppOnly`): it does not expire at night and reaches every allowed mailbox.
- **With Me**, only lines that write into **your own** mailbox are accepted, and only your own archive is read.
- **Into an Exchange Server:** add `-TargetServer mail.contoso.com`; each line names its mailbox by its address. Run the batch **as the Windows account** that may write there (no password in a batch).
- **Stop** with **Ctrl+C**, or create `stop.request` in `<work folder>\batches\<name>\`. Nothing is lost.
- **Never twice.** A line run again adds only what is not there yet.
- **Report:** `<work folder>\batches\<name>\report.html`. **Exit codes:** 0 all complete, 2 not complete (run again), 1 a problem in the file or a failed line.
- **Limits:** up to 4 lines at a time (`-ParallelMailboxes`, default 1). Lines that write into the same mailbox wait for each other.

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
| **Copy to another mailbox** is grey, *Not available now* | You chose **Me** | Choose **The application (certificate)** on Setup |
| **Exchange Server** red on Verify | The Windows account, its right or the address | The message names it; see [Setup guide, 12.5](MailboxTransfer-Setup.md#125-if-it-fails) |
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
| Slow even on a fast PC | Microsoft's limit per mailbox | Nothing; see chapter 9 |

### Import and copy results

| Symptom | Cause | What to do |
|---|---|---|
| Many items **Refused**, *The mailbox is full* | No room left in the mailbox or archive | Import elsewhere, or ask your admin for more room |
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
| Amber line on **From**: the PST has errors | The file is damaged | Repair it first (chapter 6), or import anyway |
| After a repair: *partly recovered* or *lost* | Part of the data could not be read | Look in **Recovered items**; keep the original |
| The PST opens but a part is missing | A split PST has several files | Open `adele-002.pst`… too; the manifest lists them |
| Outlook says the PST is too big, or asks to repair it | Outlook's own limit, or Outlook rebuilding its index | Use the split size; if our **Check** says clean, let Outlook finish |
| *The export is already open by another process* | One job at a time per store | Wait for the other job, or close it |
| *Resumed after sleep*, *Stopped* | The PC slept or the job was stopped | **Continue**; nothing is lost |

### Start-up and the tool's own files

| Symptom | Cause | What to do |
|---|---|---|
| A red light on Setup, or an error before the window opens | Files blocked, or PowerShell older than 7.6 | Unblock (3.3); update PowerShell; **Check again** |
| *Package integrity: SHA256 mismatch*, *missing inventory path*, *unexpected stable file* | A file of the tool was changed, removed or added | Download the release ZIP again into a clean folder, then unblock |
| *verifier must have the trusted, timestamped owner signature* | The files are not those of the release | Download the release ZIP again (not *Source code*) |
| *PackageIntegrity.psd1 is missing* | You started a copy of the repository | Use the ZIP of the latest release |

> [!TIP]
> Never edit the tool's files. Your settings go in `config\MailboxTransfer.config.local.psd1`, which is not checked. Keep your exports outside the tool's folder.

<!-- icon: book -->
## 11. Words

![Eight words in pictures: mailbox, archive, export store, PST file, plan, throttling, uncertain item, job](images/guide-dictionary-light.png)

| Word | Meaning |
|---|---|
| **Admin** | The person who registers the tool in Entra ID and grants the permissions. |
| **App registration** | The tool's identity in Microsoft Entra ID, created once by the admin. Not an account. |
| **Archive** | A second mailbox for old mail. The console shows it as one place. |
| **Certificate** | A file on your PC that proves the tool's identity for **The application (certificate)**. |
| **Configuration file** | `config\MailboxTransfer.config.local.psd1`: your tenant id and application id. |
| **Continue** | Run a job again: only what is left is done. |
| **Device code** | A short code you type on a web page, on any device, to sign in. |
| **Expert mode** | Tuning numbers and **Keep this PC awake**, at the bottom of Verify. Not needed. |
| **Export store** | A folder holding what the tool downloaded, checked item by item. |
| **FullAccess** | An Exchange right that lets you open another mailbox. |
| **Item** | One thing in a mailbox: a message, an appointment, a contact. |
| **Job** | One run: an export, an import, a copy, a check. |
| **Log file** | A text file of what a run did, line by line. Send it when something fails. |
| **Me** | The sign-in mode where you sign in with your own work account (delegated). |
| **Not ready** | A folder Microsoft is still moving in a very big archive. |
| **Operator** | The person who runs the tool: you. |
| **Period** | The days between which a message was received. Default: all dates. |
| **Permission** | A right the tool asks Microsoft for, granted once by the admin (admin consent). |
| **Plan** | What will be done, with the time. Shown on Verify. |
| **Primary mailbox** | The main mailbox of a person. |
| **PST file** | A file Outlook opens that holds folders and messages. Big ones are split into parts. |
| **Recoverable Items** | A hidden folder where deleted mail waits, 14 to 30 days. |
| **Refused item** | An item the mailbox would not accept. Listed with the reason, then skipped. |
| **Selection** | What you ticked. |
| **Shared mailbox** | A mailbox used by several people, with no password of its own. |
| **Stop and keep progress** | Stops the job cleanly. Nothing is lost. |
| **Tenant id** | The id of your company's space at Microsoft. |
| **The application (certificate)** | The sign-in mode where nobody signs in: a certificate proves the identity (app-only). |
| **Throttling** | Microsoft makes the tool wait. Normal. |
| **Uncertain item** | An item sent with no answer. The tool looks for it, or asks you. |
| **Work folder** | Where the tool keeps its jobs, stores and logs. |

---

**Next:** the [Reference guide](MailboxTransfer-Guide.md) has every setting, permission, format, exit code and limit.
