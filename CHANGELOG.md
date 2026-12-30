# Changelog

All notable changes of Mailbox Transfer. Author: Nicolas Fabert. Versions follow `MAJOR.MINOR.PATCH`: a MAJOR version changes the command line or the configuration file, a MINOR version adds a feature, a PATCH version fixes a defect.

## 1.7.0 — in preparation

Importing PST files: many files, big files, files already imported.

### Added
- **A PST is not imported twice into the same mailbox**, even renamed, moved, from another job or another computer (`-RegisterPath` on a share). When Outlook opened it since, only its new messages are sent. `-ImportAgain` sends everything again.
- **The same messages in two PST files** are counted, and left out with `-SkipDuplicates`.
- **A full mailbox or archive stops the import without refusing anything**: the same command goes on once there is room. An import into an archive stops at 95 GB, so that Exchange has the time to expand it; `-ArchiveStopGB` changes or removes this limit, also line by line in an import list.
- **A damaged PST is repaired by the import itself**: into a copy, which is imported, then deleted. The file itself is never changed. What could not be read is counted and listed. `-NoRepair`, or a box in the console, leaves a damaged file out instead.
- **Console, Many mailboxes**: import into many mailboxes, or export them, from one list. The console makes the list (from the folder of the PST files, or from addresses you paste), checks every line, runs up to four mailboxes at the same time, shows each one, and continues what is left.
- **Check or repair a whole folder of PST files**, in the console or with one command (`-Mode CheckPst` and `-Mode RepairPst` with a folder): one report says what each file needs.
- **Console**: the end of an import lists the PST files left out with what to do for each one, and **More options** has the new choices.

### Changed
- **One PST that cannot be read no longer stops the others**: a file that cannot be repaired, open in Outlook, in the old format or not readable is left out with its reason, and the rest is imported.
- **Big PST files**: a run that continues does not check nor list a file again, and a file that is finished is not read again. A repair checks the disk space first.
- The import follows a folder that Exchange moved to an auxiliary archive, whatever answer Exchange gives.
- **Time estimates**: an import into one mailbox of Microsoft 365 goes at 1 to 3 GiB per hour (about 1.3 with ordinary mail), the upload limit of the service. The plan, the console and the guides said 4.
- **Setup guide, Exchange Server**: the throttling policy of a long transfer goes on each mailbox when the account uses impersonation, on the service account with Full Access.
- An import, a check or a repair that went to its end says what it left out or found, instead of "failed" or "stopped".
- Microsoft.Data.Sqlite 11.0.1. PowerShell 7.6 stays the minimum; 7.7 is supported.

### Fixed
- **Split PST**: picking its first file imports all its parts, also when they are named `-0002`, and the console shows the folders of all of them.
- A list saved by Excel in the code page of Windows is read with its accents, also while Excel has it open.
- **Console**: a repair whose copy still has errors said that no file was written.
- **Console**: an export can be prepared by an account that has no Documents folder, such as a service account; the page did not open.
- An export that was stopped and continued showed only the items of its last run, on the page of the end, in the reports and in the list of many mailboxes. It now shows everything that is exported.
- **Many mailboxes**: a mailbox that is finished except for messages that were refused, or that could not be read in a damaged PST, was done again each time the list was continued, and the list never ended.
- A share that is away for a moment no longer makes items refused: the file is opened again, or the run stops and the next one goes on.
- A stop lets the requests in flight finish, up to one minute, instead of leaving their items uncertain. A long wait asked by the service ends at once.
- **Exchange Server**: when the front end loses the answer of the mailbox server (error 503 during an upload), the item is looked up in the target folder instead of being sent a second time.
- After Ctrl+C the job says that it was stopped, how much is done and how to go on; `-Mode Status` no longer shows it as running.
- An export or an import could stop with *Unknown mailbox* when two workers discovered the same auxiliary archive at the same moment.
- The list of the items that were not imported can be opened in a spreadsheet safely: a subject that looks like a formula stays text.

## 1.6.2 — 2026-12-29

### Fixed
- **Console**: ticking **Include deleted items (Recoverable Items)** did not show the folder in the list. It now comes first, in the Primary and in the Archive, and can be opened, read and ticked.
- **Recoverable Items of an Exchange Online archive** can be browsed and exported: Exchange refused the way the tool asked for them.
- **Console**: the messages of a PST file, an export store or a folder of `.eml` files are listed again.
- **Import from an export store**: **Only what I tick** (`-SelectionFile` on the command line) imports only the folders and messages you chose. `-SelectionFile` is refused for a PST file or `.eml` files, which have `-IncludeFolder`.
- **Signed in as the application**: folders ticked in the Archive can be exported and copied, alone or with folders of the Primary.
- **Console**: before a copy into one place, the box **INTO** names the place and the folder you chose.
- **Command line**: the title card is no longer cut, and a plan without any failure is no longer yellow.
- Recoverable Items that cannot be read no longer stop an export: the rest is exported, and the result says what is missing.

### Changed
- **Console**: changing **Include deleted items** keeps what you ticked.
- **Permissions explained in two separate lists**, in the console and in the guides: *delegated* for **Me**, *application* for **The application**, with new pictures.
- **Setup guide**: the registration in the Entra portal is shown step by step, with pictures of the portal, and names its buttons as they are today.
- The guides read well on GitHub: steps and diagrams are ordinary lists there.

## 1.6.1 — 2026-12-11

### Changed
- **Faster with an Exchange Server (on-premises)**: the answers of the server are no longer compressed and the items are decoded faster, so the computer that runs the tool has more processor left.
- **`-Concurrency` goes up to 16** when every mailbox the run reads or writes is on an Exchange Server (Exchange Online keeps 4); the Setup guide (chapter 12) says what it asks of the computer and of the Exchange throttling policy.

### Fixed
- Some imported items were refused by Exchange as corrupt (`ErrorCorruptData`, about one item in a few thousand, depending only on its size): the stream the tool builds for an import (`.eml`, PST, copy) is now cut where Exchange expects it.
- A sign-in that Exchange refuses now and then during a long run (many connections at once) is asked again instead of stopping the job.
- A load-balanced name whose Kerberos setup is not in step with the servers no longer blocks the tool: it signs in with NTLM and says so.

## 1.6.0 — 2026-12-11

### Added
- **Export, browse and copy from an Exchange Server (on-premises)**: read a mailbox of Exchange 2016, 2019 or Subscription Edition, its Primary, its Archive or both, into a store, PST files or `.eml` files, or copy it into Exchange Online or into another Exchange Server, through Exchange Web Services (`-SourceServer`, `-SourceAccess Impersonation|FullAccess`, `-SourceCredential`); no Microsoft 365 sign-in unless a copy writes into Exchange Online.
- **Console**: the **From** page of an export and of a copy asks **Where is the mailbox?** (Microsoft 365, or an Exchange Server with its own account and a **Connect** button); the **To** page of a copy asks the same for the mailbox that receives.
- **Batches and resume**: a list of mailboxes can be read from an Exchange Server, and a job or a store continues from the server it was started on.
- **Guides**: the User guide, the Reference guide and the Setup guide (chapter 12, now *reading and writing*) cover an Exchange Server as the source.

## 1.5.2 — 2026-12-10

### Fixed
- The app registration script of the Setup guide is now in the release ZIP (`setup\New-MbtAppRegistration.ps1`, signed); 1.5.0 and 1.5.1 did not ship it.
- A message about a missing application permission pointed to a developer script that is not in the release; it now points to the Setup guide.
- User guide: the pictures and explanations that 1.5.0 had dropped are back (resume pages, partial and error results, copy checks, export steps, batches, the glossary with *Where to look*).
- HTML guides of the ZIP: links between the guides and to their chapters work (they pointed to Markdown files that are not shipped), and the footer names the right source.
- README: the visual style of 1.4.0 is back, with links that work.

## 1.5.1 — 2026-12-10

The same content as 1.5.0, whose release was published without its package: download 1.5.1.

## 1.5.0 — 2026-12-09

### Added
- **Import into an Exchange Server (on-premises)**: an import (export store, PST, `.eml` files) or a copy from Exchange Online can write into a mailbox of Exchange 2016, 2019 or Subscription Edition, its Primary or its Archive, through Exchange Web Services (`-TargetServer`, `-TargetAccess Impersonation|FullAccess`, `-TargetCredential`; console: **Where is the mailbox? › On an Exchange Server**). Resumable, nothing created twice, batches included. No app registration for that side.
- **Setup guide**: a new guide for the administrators (app registration, certificate, the server variant in the machine store, the Exchange Server account).
- **The console explains more**: what the words mean, numbered steps after a job that needs something from you, a first-time hint, and *Copy to another mailbox* shown with the reason when it is not available.

### Changed
- The certificate made by the setup script is RSA 4096 with a non-exportable key; the tool checks that the account can use the private key and says how to grant it (instead of *Keyset does not exist*).
- SQLite libraries: Microsoft.Data.Sqlite 11.0.0, SQLitePCLRaw 3.0.5, SQLite 3.55.0 (stores of earlier versions open as before).
- Every parameter of the command line has its help (`Get-Help .\Invoke-MailboxTransfer.ps1 -Parameter *`); `-MaxAttempts` is checked (1 to 20) as in the console.

### Fixed
- The console's *Reset* of *Tries per item* came back to 6 instead of the default 3.
- PowerShell 7.7 printed a warning (*NoTypeInformation is obsolete*) when a report was written to CSV.

## 1.4.0 — 2026-11-27

### Added
- **Copy the Primary and the Archive together**: one copy reads both places into one store and adds them in two parts, each into the place and the folder you choose (`-Mailbox All`, `-TargetLayout Mirror|Primary|Archive`, `-TargetArchiveRoot`; the same columns in the CSV of a batch). A target without an archive takes both into the Primary.
- **Everything, or only what you tick**: an explicit choice above the tree for an export, a copy and an import.
- **Setup, Expert**: optional Primary and Archive mailbox ids of your own mailbox, like the configuration file's.
- **One Archive**: the archive and its auxiliary archives are shown and handled as one Archive (one place in Where to look, one root in the tree, nothing refused in a copy); `-Mailbox AuxArchive` still works but is no longer advertised.
- **The archive of another mailbox**: with the application sign-in, a shared or another user's mailbox lists its archive too (and asks for its id when Microsoft cannot say); as Me the console says that only the application can read it, and the command line refuses it before any request.

### Changed
- **The console follows your rights**: as Me it names your mailbox and does not offer *Copy to another mailbox*, which needs the application sign-in.
- **The export period now filters on the received date** (the date the list shows) instead of the date the item arrived in the mailbox: `-ReceivedFrom` / `-ReceivedTo` (`-ArrivedFrom` / `-ArrivedTo` still work), and the messages outside the period are greyed in the list; items without a received date, a folder Microsoft refuses and a sign-in without Mail.Read keep the arrival date, and the report says so.

### Fixed
- **The archive no longer disappears silently**: when Microsoft Graph cannot look it up (no `User.Read.All`), the console says so and lets you type the archive mailbox id (**Where to look**); a mailbox without an archive says that too.
- The command line gives the same reason when you ask for an archive it cannot find.
- The command line finds your own Primary mailbox by its address, as the console does, when Microsoft Graph cannot give its id (no `User.Read.All`).

## 1.3.0 — 2026-11-25

### Added
- **Copy a mailbox into another, in one task**: `-Mode Copy` (console: **Copy to another mailbox**) reads a mailbox, some folders or one period into a store, then adds the store to another mailbox; resumable, nothing created twice, a list of copies with `-MailboxCsv`.
- **Export only some dates**: `-ArrivedFrom` and `-ArrivedTo` (console: the **Period** line under the browser) keep the items that arrived between two days; the report says how many were left out.
- **Import many mailboxes from a list**: `-MailboxCsv` with `-Mode Import`, `ImportPst` or `ImportEml`, one ordinary import job for each, up to 4 at a time, resumable.
- **Continue a job is complete and clear**: the jobs that are not finished come first, all of them, in a list that scrolls; the finished ones are in a fold. Each line says why the job stopped (the PC was shut down or the tool was closed, you stopped it, an error, a decision is waited for), when, and the step it reached. **Continue** first shows what is already done and will not be redone, what is checked again and where the job restarts.
- **Delete a job** from the console (**Delete**, with a dialog that says what goes) or with `-RemoveJob <name>` (`-WhatIf`, `-Confirm`): only the folder of the job; your stores, PST files and mailboxes are never touched. A finished copy can delete its copy store too (`-RemoveCopyStore`).
- **A job started from the command line is listed in the console** and continued with `-ResumeJob <name>` (from any folder); `-Mode Status` lists the jobs, and a run that is not complete says this command in its Next steps.

### Changed
- **PowerShell 7.6 or later is the minimum**, for the console and the command line (`winget install Microsoft.PowerShell`).
- **Runs from a OneDrive-synced folder**: the package check accepts OneDrive, deduplicated and CompactOS files; symbolic links and junctions are still refused.
- **The browser fits the window**: the folder tree and the message list are no longer cut off in a small window.
- **Pause and Resume** on the running step of a job.

## 1.2.0 — 2026-11-14

### Added
- **Export many mailboxes from a list**: `-Mode Export -MailboxCsv list.csv` exports the mailboxes of a CSV file, one ordinary job for each, one after the other or up to 4 at a time (`-ParallelMailboxes`). The file is checked first and every problem is printed together; sign-in is done once; the same command again (or `-ResumeBatch`) continues what is not complete. A mailbox that needs a sign-in counts as not complete, not failed. `batches\<name>\report.html` is the report of the batch. Export only.
- **An HTML report for every job**, with a chronology: the result, the numbers, each step with its duration, the waits for Microsoft, the warnings and the errors in time order. One file, no network; `report.csv` stays. A job of 50,000 folders is reported in under a minute in a page of about 1 MB.
- **One page for all your jobs**: `jobs\overview.html` lists every job with its result, items, data and duration, the ones that need a look first, filters and a search. It is rewritten at the end of every job, and the **All jobs** button of the console opens it. A job links to its report, else its CSV, else its status.
- **Old job folders are tidied away** after 90 days (`Jobs.RetentionDays`, 0 keeps everything); a job that can still be continued, your stores, selections, PST and EML files are never touched.
- **One command for a multi-location export**: the primary mailbox, the archive and the auxiliary archives ticked in the console are exported by one `-SelectionFile` command. New `-RetryWaitSeconds`.

### Changed
- **A simpler console, in five steps**: Setup, Task (What, From, To), Verify, Run, Next steps. Setup shows the lights of the computer, the sign-in (**Me** or **The application**) and the work folder.
- **Import confirmation**: you tick a box that names the target mailbox, the folder and the number of items, instead of typing a word.
- **The command line is shown** on the Verify and Next steps pages, with a Copy button.
- **Sign-in in a Windows window** over the console, no browser tab; the code stays as the alternative. Your administrator adds one redirect address to the application (user guide, chapter 2).
- **An export prepares faster and says what it does**: the folder tree of a large mailbox is read by several requests at once, and the console shows the progress while it waits. An export of a few folders reads only those folders.
- **The plan check is quicker and more reliable**: a folder is counted from the folder down, a temporary Microsoft error is tried again, and a check that fails says so with a **Check again** button.
- The configuration section an operator fills in is now **`Tenant`**; a file that still says `Lab` keeps working. **Keep this PC awake** moved to the Expert mode of the Verify pages. Tries per item are 3 in the console, as on the command line.

### Fixed
- The console no longer freezes at the end of a very large job.
- Works with **PowerShell 7.6** (the console of 1.1.0 closed at the first click).
- Names, addresses, paths and job names are **not case sensitive**: resuming or importing again no longer creates duplicates because of a capital letter. Every number is written the same way (en-US), whatever the language of Windows.

## 1.1.0 — 2026-11-10

### Changed
- **PST export**: the folder of an auxiliary archive (`-SeparateAuxArchives`) now has an English name, "Auxiliary archive 1 (xxxxxxxx)". An export started with 1.0.x and continued keeps the name it already has, and a PST made by 1.0.x is read and imported as before.
- README banner redrawn to the same template as the other projects.

## 1.0.1 — 2026-11-10

Documentation only: no change to the engine, the console or the command line.

### Changed
- README and guide pictures redrawn to the house standard (white or dark background, 2160 px wide, framed banner); a new Get started picture; the real console pages shown in the README.
- The unblock note says to check the publisher first, with the example folder `C:\Tools\MailboxTransfer`.

### Fixed
- The permission picture of the user guide no longer says that writing into a shared mailbox with an app-only sign-in is "coming": it has been available since 1.0.0 (reference guide, 4.6).

## 1.0.0 — 2026-11-10

First public version.

### Added
- **Guided console** (`-Gui`, English): Task, From, To, Plan, Run, Done. Browse a mailbox before exporting it, tick what to keep, settings for the current run only, real step progress, and an honest time range for long jobs.
- **Export** of the primary mailbox, the archive and the auxiliary archives of auto-expanding archives to a local store (verified, resumable) or to **PST files** (real folder tree, split at 50 GB by default, each file checked), or to EML files.
- **Import** from a store, a PST or EML files into a mailbox: create only, resumable, uncertain items looked for by the tool; a person is asked only when two items could be the one.
- **PST check and repair** (own implementation, no Outlook needed): a repaired copy with a before and after report; the original is never changed.
- **Open** an export or a PST and browse it like a mailbox.
- Shared mailboxes by address: browse and export with the FullAccess right.
- **Sign-in with a certificate** (app-only, no person at the keyboard): `-CertificateThumbprint` / `-CertificatePath` on every mode and "The application (certificate)" in the console, for scheduled or bulk jobs and for writing into shared mailboxes. Permissions per task, with Exchange RBAC for Applications to limit the application to some mailboxes.
- **Choose folders** of a PST or of `.eml` files to import (`-IncludeFolder`, `-ExcludeFolder`, `-FolderFile`, ticks in the console); a PST is read in the reading pane, and the ticks can be copied to new PST files (`Copy-MbtPst`, `-Mode ExportPst -PstPath`).
- The plan shows the item counts and sizes counted by the service; the Done page explains items refused for good, with a CSV.
- **Deleted items**: export Recoverable Items (`-IncludeRecoverableItems`, a box in the console), kept apart in the store and the PST; an import puts them in a normal folder, *Restored deleted items*. A soft-deleted or inactive mailbox now stops with a clear explanation.
- A user guide for beginners (glossary, troubleshooting) and a reference guide with the minimum permissions for each task.
- **Signed release**: every PowerShell file carries the author's Authenticode signature and the package a signed manifest of the SHA-256 of every other file; the scripts and the module verify them before anything runs, and say so when a source checkout is started with `-DevelopmentMode`.
- Output in the style of the author's other tools: a banner, numbered-looking step headers, one icon per result line, a summary card with the exit code, the counts and the duration, and a daily log file (`logs\MailboxTransfer_<date>.log`). `MBT_ICONS` and `NO_COLOR` control icons and colours.
- The console has a theme switch (System, Light, Dark) and links to the user guide and to the latest release.

### Changed
- One exit-code rule for every mode: 3 (uncertain items), then 2 (resumable), then 1 (error or items refused for good), then 0.

### Fixed
- Long jobs: stop honoured while waiting to retry, no stalled download, upload time that follows the size, secrets of pre-authenticated URLs never logged.
- Safer files: a PST export never deletes a file that is not one of its own parts; the import journal and the token cache survive a power cut and two processes; spreadsheet formulas in `report.csv` are neutralised.
- A moved message is exported once; an uncertain `.eml` import can be settled (`Resolve-MbtEmlUnknown`).
- Exporting one folder to a PST no longer writes the empty folder tree of the whole mailbox: the store keeps the folders exported and the path to them.
- A mailbox id written in the configuration is used only for its own user; a sign-in without tenant or application stops with a clear message.

Validated offline and on one Microsoft 365 test tenant, including writing into a shared mailbox with a certificate.
