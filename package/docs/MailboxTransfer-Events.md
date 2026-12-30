# Mailbox Transfer — events contract

The contract between a job and the console, field by field.

**At a glance**
- **Who runs the job:** `Invoke-MailboxTransfer.ps1`, in a child process (export, PST write, import, check, repair…).
- **What the console reads:** `events.jsonl` (written by the script) and `status.json`. It never parses the script's text.
- **How it stops a job:** with a **stop file**.
- The text the script writes on the console is unchanged.

Back to the [Reference guide](MailboxTransfer-Guide.md).

## Command line

### Contract parameters

| Parameter | Meaning |
|---|---|
| `-EventsFile <path>` | Appends the job's events to this file. Its folder is the job folder; `status.json` is written beside it. |
| `-JobId <text>` | Job id in the events and in `status.json`. Default: the name of the job folder. |
| `-StopFile <path>` | When this file exists, the job stops like Ctrl+C. |
| `-KeepAwake` | Windows does not go to sleep by idle while the script runs. |
| `-NoPrompt` | Silent sign-in only: no sign-in window, no device code. |
| `-ConfigPath <psd1>` | The configuration file. The sign-in uses it too (token cache, Graph settings). |

- **Events file:** one JSON object per line, UTF-8 without BOM, flushed at each line.
- **Stop file:** checked once when the script starts, then every second. Requests in flight finish and the state is saved. Exit code 2, `result.next = "continue"`, `result.reason = "stopped"`.
- **KeepAwake:** uses `SetThreadExecutionState`, held by its own thread, released when the script ends. A closed lid, Sleep chosen by hand and a restart still stop the PC.
- **NoPrompt:** without a valid cached token, the script ends with exit code 2, an `error` event with code `signin-required`, `result.reason = "signin-required"` and `result.next = "signin"`.
- **ConfigPath:** run-only settings are never written to `config\`.

Every mode that runs as a console job takes `-EventsFile`, `-StopFile`, `-KeepAwake`, `-NoPrompt` and `-WhatIf`: Export, ExportPst, Import, ImportPst, ExportEml, ImportEml, CheckPst, RepairPst. All modes take `-WhatIf`.

A mailbox that is not the signed-in user's (a shared mailbox) is given by its address in `-MailboxId`.

### Modes and their arguments

The other modes keep their parameters and exit codes.

| Mode | Arguments |
|---|---|
| `CheckPst` | `-Path <pst>` (read only) |
| `RepairPst` | `-Path <pst> -Destination <new pst> [-Level Automatic\|Recompute\|Rebuild\|Salvage] [-KeepDamagedAttachments]` |
| `ImportPst` | `-PstPath <pst or folder> -TargetRoot <folder> [-MergeWellKnown] [-IncludeFolder ...] [-ExcludeFolder ...] [-FolderFile <file>] [-Mailbox ...] [-MailboxId <address>]` |
| `Copy` | `-UserPrincipalName <account> [-MailboxId <address>] [-Mailbox Primary\|Archive\|All] [-Folder ...] [-SelectionFile <file>] [-ReceivedFrom ...]` and the target (below) |
| `ExportEml` | `-EmlPath <folder>` with `-StorePath`, `-PstPath` or the live mailbox |
| `ImportEml` | `-EmlPath <folder> -TargetRoot <folder>` |
| `ExportPst` from a PST | `-PstPath <pst> -OutputPst <file or folder> [-IncludeFolder ...] [-ExcludeFolder ...] [-FolderFile <file>] [-IncludeItemFile <file>] [-PstMaxSizeGB n] [-SkipCheck]` |
| `Export`, `ExportPst` (store), `Import`, `Status`, `Browse` | As before. `Export` and `ExportEml` (live) also take `-ReceivedFrom <day or time> -ReceivedTo <day or time>`. |

- **RepairPst** never overwrites and never touches the original. `aux.pst` and the other Windows device names are refused.
- **RepairPst `-Level Automatic`** (default) checks the file once, then repairs at the level the check recommends (`Repair-MbtPst -Level Automatic`).
- **ImportPst** keeps its journal in `-TempPath`.
- **Copy target:** `-TargetMailbox Primary|Archive` or `-TargetLayout Mirror|Primary|Archive`, then `[-TargetMailboxId <address>] [-TargetArchiveMailboxId <id>] [-TargetRoot <folder>] [-TargetArchiveRoot <folder>] [-StorePath <folder>]`.
- **Copy** is one job: an export into a store, then the import of that store into the other mailbox. With `-Mailbox All`, the import runs once per part (Primary, Archive). One events file, one `status.json`, one report. The store stays.
- **ExportPst from a PST** writes chosen folders and messages into new PST files. The source is only read. A stopped copy leaves no file.
- `-ArrivedFrom` and `-ArrivedTo` are other names of `-ReceivedFrom` and `-ReceivedTo`.

### Exit codes by mode

| Mode | Exit codes |
|---|---|
| `CheckPst` | 0 clean; 2 warnings; 1 errors; **2 with reason `stopped`** when stopped. A folder: 1 when one file or more is not clean |
| `RepairPst` | 0 repaired and clean; 2 stopped (`stopped`) or errors remain (`errors-remain`); 1 error. A folder: 1 with `refused-files` when one file or more has no usable copy |
| `ImportPst` | 0 complete; 3 Unknown rows; 2 resumable (or stopped); 1 error **or finished with items refused for good** (`refused-items`) **or PST files left out** (`refused-files`) **or messages lost to a repair** (`damaged-items`) |
| `Copy` | As an import: 0 complete; 3 Unknown rows; 2 resumable (or stopped); 1 error |
| `ExportEml`, `ImportEml` | 0; 2 failed items or stopped; 3 (ImportEml: Unknown); 1 error |
| `ExportPst` from a PST | 0 finished; 2 stopped; 1 error, or finished with messages not copied (`refused-items`) |
| `Export`, `ExportPst` (store), `Import`, `Status`, `Browse` | As before (Import: 0, 1, 2, 3). A store with items not exported yet: `ExportPst` 2, `Import` 2. Items left out by a period change no exit code. |

### Exit codes: one rule for every mode

| Code | Meaning | `result.next` |
|---|---|---|
| 0 | Complete: nothing is left to do and nothing was lost. | `done` |
| 1 | An error stopped the run, **or** (ImportPst, ExportPst from a PST) the job finished with items refused for good, files left out or messages lost to a repair. | `retry` (error), `done` (refused) |
| 2 | Not complete and resumable: run the same command again; it does only what is left. | `continue`, `signin` |
| 3 | Rows are Unknown: the item may exist. | `decide` |

- **When several apply**, the order is 3, 2, 1, 0.
- **Code 1, refused items:** `reason` `refused-items`, `complete` true, `status.json` state `complete`. There is nothing to continue. The list `<TempPath>\<JobName>-not-imported.csv` (`counts.report`, one line per item with its reason) and one `item` event per refused item (the first 200) say which.
- **Code 1, files left out:** `reason` `refused-files`, `complete` true. Some PST files could not be repaired, are in the old format or not readable. One `item` event per file (`state` `left-out`, the first 200); the same list begins with them.
- **Code 1, messages lost:** `reason` `damaged-items`, `complete` true. A damaged PST was repaired, and some of its messages could not be read. One `item` event per message (`state` `lost` or `partial`, the first 200); the same list has them all.
- When several apply, the reason is `refused-files`, then `refused-items`, then `damaged-items`.
- **Code 2 causes:** Pending or Failed rows, a deferred folder, a stopped run, store items not exported yet, a target folder that could not be created, a sign-in to renew, and what waits for something outside the job:

| `reason` | The job waits for |
|---|---|
| `mailbox-full` | Room in the mailbox: Exchange says that it is full. |
| `archive-limit` | Room in the archive: it holds `-ArchiveStopGB` (95 GB). |
| `files-in-use` | PST files another program, or another job, has open. The other files are done. |


- **Code 3:** Unknown rows are never replayed by themselves. Settle them (`-Mode Status -Unknown -Check`; `Resolve-MbtEmlUnknown` for `.eml` files), then run again.
- **Refused** (final): trying again cannot change the answer. The service refuses the content (HTTP 400, 413, 415, 422), or it cannot be read from the PST or expressed as a FastTransfer stream, or it failed with nothing created on every attempt allowed (`-MaxAttempts`).
- A job is complete when every row is Done, Refused or, for ImportPst, Present (in the mailbox already).
- A 2xx answer of `importItem` that cannot be read means the item exists: Unknown, never sent again.
- A console chain of commands ends with the worst code of its commands.

### Capabilities

`Get-MbtCapability` tells what an engine can do: the modes and parameters of the entry script, and the commands of the module. The console shows a missing feature as "coming" and lights it up when it exists.

| Capability | Means |
|---|---|
| `Events` | `-EventsFile` |
| `StopFile` | `-StopFile` |
| `KeepAwake` | `-KeepAwake` |
| `PstExport` | mode `ExportPst` |
| `PstCheck` | mode `CheckPst` |
| `PstRepair` | mode `RepairPst` |
| `PstImport` | mode `ImportPst` and parameter `-PstPath` |
| `EmlExport` | mode `ExportEml` |
| `EmlImport` | mode `ImportEml` |
| `SharedMailbox` | parameter `-MailboxId` and command `Resolve-MbtMailboxAddress`: a mailbox is given by its address |
| `ExchangeSource` | parameter `-SourceServer`: an Exchange Server (on-premises) is read by an export, a browse or a copy |

## The line

Every line has three fields:

| Field | Meaning |
|---|---|
| `v` | Format version: 1. |
| `t` | Time, UTC: `2026-11-09T14:02:11.123Z`. |
| `e` | The kind of event. |

- Unknown fields are **left out**: unknown is not zero.
- A reader ignores the kinds and fields it does not know.
- A job ends with exactly one `result`, also after an error (`error`, then `result` with `exit` 1, `next` `retry`).

### Kinds

| Kind | Fields |
|---|---|
| `plan` | `job`, `task`, `mode`, `steps` [`{id,title}`], `period` |
| `step` | `id`, `state`, `done`, `total` (items), `bytes`, `bytesTotal`, `msg` |
| `object` | `step`, `key` (folder path or group), `state`, `done`, `total`, `bytes`, `msg` |
| `item` | `step`, `key`, `state`, `msg`, `detail` (+ `count`, `layer` for a check finding) |
| `wait` | `reason` (`throttle`), `seconds` (this wait), `count` (waits so far), `waited` (seconds so far) |
| `rate` | `window` (`5m`), `gibPerHour` of that 5-minute window |
| `warn` | `code`, `step`, `key`, `msg` (an item refused, an unknown row…) |
| `decision` | `key` (the import row), `msg` (plain sentence), `candidates` (ids of items that could be it), `item`, `folder`, `size` |
| `error` | `code`, `msg` (plain sentence: what happened, what is safe), `tech` (the raw message, for "Technical message") |
| `slept` | `from`, `to`, `seconds`: the process was frozen (sleep, hibernation) |
| `info` | `msg` |
| `result` | `exit` (the script's exit code), `complete` (`exit == 0`), `counts` (object), `next`, `reason` |

**Values:**

- `plan.task`: `export`, `exportpst`, `import`, `mailcopy`, `check`, `repair`, `status`, `browse`.
- `plan.steps`: all known before the start. A copy lists the steps of both parts (`tree`, `list`, `download`, `verify`, `check`, `folders`, `send`, `reconcile`, `final`); the events of the second part follow those of the first.
- A copy of the Primary and the Archive lists the five import steps twice. The second set is `check-2`, `folders-2`, `send-2`, `reconcile-2`, `final-2`, with the part in their titles.
- `plan.period` (export with `-ReceivedFrom` / `-ReceivedTo`): `from`, `to` as UTC ISO 8601 text (a side left out is open), and `text`, the period in words, for instance `received between 2026-03-01 and 2026-03-31`.
- `step.state`: `waiting`, `running`, `done`, `failed`.
- `object.state`: `planned`, `refused`, `running`, `done`, `check`, `notready`… With `-WhatIf`, the plan is `object` events with `step = "plan"`: `key` the folder, `total` its items, `bytes` its size (-1: unknown).
- `item`, CheckPst: one per finding code. `state` `error` or `warning`, `count` how many, `msg` the first finding, `detail` where.
- `item`, RepairPst: one per message not fully recovered. `state` `partial` or `lost`, `msg` what was lost, `detail` its folder.
- `error.code`: `signin-required`, `disk-full`, `reserved-name`, `destination-exists`, `mailbox-not-found`, `access-denied`, `store-busy`, `error`.
- `slept`: a heartbeat every 5 s sees a clock jump over 120 s.
- `result.next`: `done`, `continue`, `decide`, `retry`, `signin`, `repair`.

### Examples

```json
{"v":1,"t":"...","e":"plan","job":"imp-7c1e","task":"import","mode":"Import","steps":[{"id":"check","title":"Verify the export store"},{"id":"folders","title":"Create the folders"},{"id":"send","title":"Send the items"},{"id":"reconcile","title":"Check the uncertain items"},{"id":"final","title":"Final check"}]}
{"v":1,"t":"...","e":"step","id":"send","state":"running","done":5120,"total":9860,"bytes":26391000000,"bytesTotal":50784000000}
{"v":1,"t":"...","e":"object","step":"plan","key":"R/Inbox","state":"planned","total":6,"bytes":18233}
{"v":1,"t":"...","e":"item","step":"check","key":"MSG-NOT-LISTED","state":"error","msg":"...","count":3}
{"v":1,"t":"...","e":"wait","reason":"throttle","seconds":38,"count":7,"waited":252}
{"v":1,"t":"...","e":"rate","window":"5m","gibPerHour":3.9}
{"v":1,"t":"...","e":"warn","code":"engine","step":"send","msg":"..."}
{"v":1,"t":"...","e":"decision","key":"42","msg":"Two or more items in the folder could be 'Signed contract'. We do not guess. Is it already in the mailbox?","candidates":["AAMk1","AAMk2"]}
{"v":1,"t":"...","e":"error","code":"disk-full","msg":"The disk is full. Free some space and press Try again. What was downloaded is kept.","tech":"..."}
{"v":1,"t":"...","e":"slept","from":"2026-11-09T02:14:00.000Z","to":"2026-11-09T06:48:00.000Z","seconds":16440}
{"v":1,"t":"...","e":"result","exit":2,"complete":false,"counts":{"done":5120,"failed":2},"next":"continue","reason":"stopped"}
```

### Steps by mode

Titles are the UI text.

| Mode | Step ids and titles |
|---|---|
| Export | `tree` Read the folder tree, `list` List the items you chose, `download` Download the items, `verify` Check the downloads. With `-OutputPst`: `pst` Write the PST files, `pstcheck` Check every PST file (not with `-SkipCheck`). |
| ExportPst | `pst`, `pstcheck` |
| Import | `check` Verify the export store, `folders` Create the folders, `send` Send the items, `reconcile` Check the uncertain items, `final` Final check |
| Copy | The four steps of an export, then the five of an import. With `-Mailbox All`, the five again as `check-2` … `final-2` (the Archive part). |
| ImportPst | The same five steps (`check` is Check the PST files). |
| ExportEml | `export` Write the .eml files |
| ImportEml | `send` Import the messages |
| CheckPst | `check` Check the file |
| RepairPst | `before` Check the file (before), `scan` Scan and read what can be read, `write` Write the new file, `after` Check the new file (after) |
| Status, Browse | `run` |

- **ExportEml** `step` events carry the items done and to do, and the bytes.
- **CheckPst** `step` events: `bytes` / `bytesTotal` are the blocks of the file verified; `done` / `total` the messages checked; `msg` is the phase.
- **RepairPst:** `scan` and `write` run together and carry the same `done` / `total` messages.
- **A job that runs again** begins its `plan` event with the step `resume` (*Resume: reading what is already done*). It ends when the job's first step begins.

### What a long silent phase says

**The period.** With a period, the step `list` ends `done` with a `msg` that says how many items it left out, for all the locations of the run together:

```text
4,612 items outside the period left out; 3 without a date kept; on the received date
```

The last words name the date the period used: `on the received date`, `on the arrival date, not the received date`, or `on the received date, 2 folders on the arrival date`. The console shows it under the step.

**Preparing an export.** An export is not silent while it prepares.

1. The step `tree` is `running` from the start of the script, with `msg` "Signing in to Microsoft".
2. Then "Reading your selection" (or "Reading the folder tree" without a selection file).
3. While the folders are read, `msg` says how far it is: `{"v":1,"t":"...","e":"step","id":"tree","state":"running","msg":"1,240 folders read"}`.
4. While a selection is checked, it can also say "Reading the other folders: 18 of 90" or "Measuring 3 folders the service gives no size for: 1 done".
5. `tree` ends `done` when the tree is read (with `-WhatIf`, when the plan is made).

- The size of a calendar, contact or task folder is found from its items when the plan holds at most 2,000 of them.
- A new `step` event is written at most about once a second (the first text at once). A console always has something to show within a couple of seconds.
- `-WhatIf` (the console's plan check) and the real run write the same events.
- The console shows `msg` as it is and ignores a step that has no `msg`.
- `done` and `total` are not given for this step: the number of folders is in the text.

**A narrow read of a selection.** An export of a selection does not read the whole tree when it does not need it.

- It applies to a selection of ordinary folders of the mailbox (not Recoverable Items, not an auxiliary archive).
- It reads the first level in one listing, the folders chosen, the folders below those that take their subfolders (level by level, a level at once), and the folders above each of them up to the first level.
- The store gets the same folders, paths, counts and items as with the whole tree.
- `msg` counts the folders read. `ExportResult.FolderTreeNarrow` says it happened.
- Anything it cannot prove the same reads the whole tree: a folder that cannot be read, a chain of parents that does not end at the first level.

**Shared trees.** A read-only run reads each folder tree once: the selection check and the export of the same mailbox share it. Up to 4 requests at once (the service limit), 1,000 folders to the page. A run that creates folders (Import) never shares a tree.

### The folders of a run

Every job reports each folder's progress as `object` events of the step that works on items.

| Mode | Step | `key` |
|---|---|---|
| Export | `download` | Folder path in the export store |
| Import | `send` | Folder path in the export store |
| ImportPst | `send` | Folder path in the target (below `-TargetRoot`) |
| ImportEml | `send` | The target folder and the path below it |
| ExportPst, Export with `-OutputPst` | `pst` | Path in the PST (`Primary/Inbox`) |
| ExportEml | `export` | Folder path in the source |

- Store paths look like `Inbox/Projects`, with `Archive/` or `Auxiliary archive/` in front outside the primary mailbox.
- `state`: `planned` (to do), `running`, `done`, `partial` (some items failed or were not exported), `check` (some are Unknown), `failed`, `refused` (not exported; the reason is in `msg`), `notready`.
- `done` and `total` are items. `msg` says what failed when the folder is not simply done.
- An event is written when a folder changes: at most once per second for a job that runs in the calling thread, at each poll for transfer jobs.
- With `-WhatIf`, the same folders are `object` events of the step `plan`.

### Counts of the result

| Mode | `counts` |
|---|---|
| Export | `done`, `failed`, `deferred`, `bytes`; with PST `parts`, `itemsWritten`; with a period `kept`, `outsidePeriod`, `withoutDate` |
| ExportPst | `parts`, `itemsWritten`, `failed` |
| Import, ImportPst | `done`, `failed`, `unknown`, `pending`, `total`, `foldersCreated`; ImportPst also `refused`, `report`, `present`, `duplicates`, `filesImportedBefore`, `filesLeftOut`, `filesRepaired`, `lost`, `partial` |
| ExportEml | `done`, `resumed`, `skipped`, `failed`, `bytes`, `folders`; with a period on the live mailbox `kept`, `outsidePeriod`, `withoutDate` |
| ImportEml | `done`, `resumed`, `failed`, `unknown`, `foldersCreated` |
| CheckPst | `errors`, `warnings`, `infos`, `fileBytes`; a folder: `files`, `report`, `clean`, `damaged`, `inUse`, `oldFormat`, `unreadable` |
| RepairPst | `recovered`, `partial`, `lost`, `orphan`, `levelUsed`, `recommended`, `destination`, `before` and `after` (`errors`, `warnings`); a folder: `files`, `report`, `destination`, `clean`, `repaired`, `errorsRemain`, `notRepaired`, `damaged`, `inUse`, `oldFormat`, `unreadable` |

- **Import and ImportPst** counts cover the whole job, earlier runs included.
- **ImportPst `report`** is the path of the list of items not imported.
- **ImportPst, in the mailbox already:** `present` = items an earlier job sent; `filesImportedBefore` = PST files imported before and not read; `duplicates` = items another PST also gave (sent, or left out with `-SkipDuplicates`). With `-WhatIf`, the three are those of the plan.
- **ImportPst `filesLeftOut`** = PST files that were not imported. With `-WhatIf`, `filesToRepair` = damaged PST files the import will repair first.
- **ImportPst `filesRepaired`** = damaged PST files imported from a repaired copy; `lost` = messages the repair could not read; `partial` = messages imported without a part that could not be read.
- A count of ImportPst or of a folder that is zero can be missing.
- **Period counts:** `kept` = items listed for export. `outsidePeriod` = items left out (by received date, or by arrival date where the received date could not be used): skipped, neither an error nor a reason for exit code 2. `withoutDate` = items with no date of arrival, which were kept.
- **CheckPst:** `reason` `clean`, `warnings` or `errors`; `next` `done` or `repair`.

### Reading the file

`[MailboxTransfer.EventTail]::Read(path, offset)` returns the complete new lines and the offset for the next call.

- A last line still being written is left for the next call.
- A file shorter than the offset is read again from zero.
- The file is opened with `FileShare.ReadWrite`: the console reads while the script writes.

## status.json

Written in the job folder. It is what the **Continue** list reads: `Get-MbtJob -WorkFolder <dir>` lists `<dir>\jobs\*\status.json`, newest first.

| When | What changes |
|---|---|
| At the start | `state` `running`. |
| While the job runs | At most every 15 seconds, when a step or folder event is written: `updated`, `lastEvent`, and `counts.done` / `counts.total` when the counting step gives them. |
| At the end | The result closes it. Nothing changes it afterwards. |

```json
{ "v": 1, "jobId": "imp-7c1e", "task": "import", "title": "Import - adele@contoso.com", "mode": "Import", "store": "D:\\MailboxTransfer\\stores\\adele", "source": "D:\\MailboxTransfer\\stores\\adele", "destination": "adele@contoso.com, folder Restore",
  "state": "resumable", "exitCode": 2, "counts": { "done": 5120, "pending": 4738 }, "next": "continue", "reason": "stopped",
  "step": { "id": "send", "title": "Send the items", "index": 3, "of": 5, "done": 5120, "total": 9860 }, "error": null,
  "started": "2026-11-09T14:02:11.000Z", "runStarted": "2026-11-09T14:02:11.000Z", "updated": "2026-11-09T22:41:03.000Z", "lastEvent": "2026-11-09T22:41:03.000Z", "pid": 10432 }
```

### Fields

| Field | Meaning |
|---|---|
| `step` | The step that works: `id` and `title` of the `plan` event, `index` of `of` steps, and `done` / `total` when it counts. |
| `error` | `code` and `message` (the plain sentence of the `error` event). Written when an error ended the job. |
| `runStarted` | Start of the process that writes the file. |
| `source`, `destination` | What the job reads from and writes to, in a few words. The job report shows them. |
| `period` | Export with a period only: same fields as in the `plan` event. |
| `counts` | With a period: `kept`, `outsidePeriod`, `withoutDate`, and the texts `periodDate` and `periodNote`. |
| `batch` | Optional: the name of the batch the job belongs to (`Open-MbtEventLog -Batch`). |

- From `step`, the console and `-Mode Status` say "Step 3 of 5, Send the items, 5,120 of 9,860 done".
- A job that runs again (the same folder, `-ResumeJob`, the console's **Continue**) has a new `runStarted`. That is how a rerun job is told from one left behind.
- `periodDate` is `received`, `arrival` or `mixed`. `periodNote` is the sentence that says which date the period used, with the folders that used the arrival date and the reason.
- The overview of all jobs (`<work folder>\jobs\overview.html`, `Write-MbtJobOverview`) lists `batch` and filters by it. It ignores a job that has none.
- A file written by an older version has fewer fields: what is missing is simply not said.

### States

| `state` | When |
|---|---|
| `running` | The job runs. |
| `stopped` | A stop request. |
| `resumable` | Exit 2. |
| `needs-decision` | Exit 3. |
| `complete` | Exit 0, and a check that ended, whatever it found. |
| `error` | Exit 1. |

`Get-MbtJob` adds:

- `EffectiveState`: a `running` job whose process is gone (crash, power loss, killed) is `resumable`, with `Interrupted = $true`.
- `Alive`: true when the process is still there ("running elsewhere").

## Stop, sleep, errors

| Event | What happens |
|---|---|
| **Stop** | Create the stop file. The script cancels as Ctrl+C does. Exit 2, `result.reason = "stopped"`, `next = "continue"`. |
| **Sleep** | A `slept` event after the wake-up. The engine retries the requests that timed out. |
| **Sign-in** | With `-NoPrompt`, a missing or expired sign-in ends the job resumable (exit 2, `signin-required`). The same error mid-run has the same result. |
| **Other errors** | An `error` event with the plain sentence and the raw message in `tech`, then `result` with `exit` 1. |

- **Stop:** Export, Import and the PST jobs finish the requests in flight and save their state. A check or a repair stops between two blocks or messages. A stopped repair writes no file.
- **Sleep:** items whose answer was lost become Unknown and are looked up (`item` / `decision` events).
- **Other errors:** the exception is thrown as before; the script's exit code is 1.

## report.html

Every job of Export, ExportPst, Import, ImportPst, ExportEml, ImportEml, CheckPst and RepairPst that has an events file ends by writing **report.html** in the job folder.

- Built by `Write-MbtJobHtmlReport` from `events.jsonl` and `status.json`.
- The console writes it again beside `report.csv` and `report.json`, then links it.
- Its path is on the line `Report` of the summary card.

| Part | Content |
|---|---|
| Header | Task, source, destination, started, finished, duration, result |
| Tiles | The counts of the result, data size, PST files, throttling waits |
| Next | What to do next; the error |
| Chronology | A picture and a table: each step with start, end, duration, state and message; service waits, PC sleeps, warnings and errors in time order |
| Folders | One row per folder |
| Attention | Items that need a look, and warnings |

- Waits that follow each other are one row of the chronology.
- Every text of a job is HTML-encoded.
- The page needs no network. The same data is in it as JSON (`script` element `mbt-report-data`).
- A job with no `result` event is reported as interrupted.
- A `-WhatIf` run, `Status` and `Browse` write no report.
