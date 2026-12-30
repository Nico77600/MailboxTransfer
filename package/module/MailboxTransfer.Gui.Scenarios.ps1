#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - scenarios for the documentation images and the tests (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Each scenario puts the window in one state of one page, on synthetic data (contoso.com) and the fake engine: no network, no mailbox. They are
    the states of a run (Running, PC slept, Needs a decision, Stopped), of a result (Complete, Not finished, Needs a decision, Error) and of a PST check (Damaged, Clean).
    The run model of a scenario is built from events, the way a real job feeds it, with the times set back so that elapsed time and ETA read
    like a job of hours.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

function Get-MbtGuiScenarioName {
    @('Start', 'StartImport', 'ExportFromSignedOut', 'ExportFromCode', 'ExportFrom', 'ExportTo', 'ExportPlan', 'RunExport', 'RunImport', 'RunImportSleep', 'RunImportDecision', 'RunImportStopped', 'RunRepair',
        'DoneExportComplete', 'DoneExportPartial', 'DoneExportError', 'ImportFrom', 'ImportTo', 'ImportPlan', 'DoneImportComplete', 'DoneImportPartial', 'DoneImportDecision', 'DoneImportError',
        'RepairFromDamaged', 'RepairFromClean', 'RepairTo', 'RepairPlan', 'DoneRepair', 'RepairFolderFrom', 'RepairFolderTo', 'RepairFolderToCheck', 'RepairFolderPlan', 'RunRepairFolder', 'DoneCheckFolder', 'DoneRepairFolder', 'DoneRepairFolderClean', 'DoneRepairErrors', 'Open',
        'ImportFromChoice', 'ImportPlanChoice', 'DoneImportRefused', 'OpenPreview', 'CopyTo', 'CopyPlan', 'DoneCopy', 'ExportPlanShared', 'Setup', 'SetupApplication', 'TaskWhat', 'ExportToMore', 'ExportPlanExpert', 'ImportPlanTicked', 'ImportPlanChanged', 'ExportPlanChecking', 'RunExportPreparing', 'ExportFromPeriod', 'ExportFromPeriodOpen', 'ExportPlanPeriod', 'RunExportPeriod', 'DoneExportPeriod',
        'CopyMailboxFrom', 'CopyMailboxTo', 'CopyMailboxPlan', 'CopyMailboxPlanTicked', 'RunCopyMailboxReading', 'RunCopyMailbox', 'DoneCopyMailbox', 'DoneCopyMailboxPartial',
        'StartApplication', 'SetupExpert', 'ExportFromEverything', 'ExportFromDeletedItems', 'ExportPlanEverything', 'ImportToMe', 'StartJobsMe', 'CopyMailboxFromBoth', 'CopyMailboxToBoth', 'CopyMailboxToBothNoArchive', 'CopyMailboxToBothArchiveUnknown', 'CopyMailboxPlanBoth', 'RunCopyMailboxBoth', 'DoneCopyMailboxBoth',
        'ExportPeriodReceived', 'DoneExportPeriodArrival', 'DoneExportPeriodMixed', 'StartJobs', 'ResumeExport', 'ResumeImport', 'ResumeCopy', 'RunExportResumed', 'JobDelete', 'JobDeleteUnfinished', 'ImportToExchangeServer',
        'ExportFromExchangeServerConnect', 'ExportFromExchangeServer', 'ExportPlanExchangeServer', 'CopyMailboxFromExchangeServer', 'CopyMailboxToFromExchangeServer',
        'ManyFromEmpty', 'ManyFromProblems', 'ManyFrom', 'ManyTo', 'ManyPlan', 'RunMany', 'DoneMany', 'DoneManyStopped', 'ManyFromExport', 'ManyToExport', 'ManyPlanExport', 'RunManyExport', 'DoneManyExport', 'ResumeMany')
}

function Get-MbtGuiEdgeScenarioName {
    <# The states with exactly one of something (one folder, one message, one finding, one step...) or with none, and a plan check that failed: the lists of the pages are built from loops that run once or not at all. Walked by the tests, not drawn for the documentation. #>
    @('StartOneJob', 'StartNoJob', 'ExportFromOneLocation', 'ExportFromNoLocation', 'ExportFromArchiveUnknown', 'ExportFromArchiveIdInvalid', 'ExportFromNoArchive', 'CopyMailboxFromArchiveUnknown', 'ExportFromOneMessage', 'ExportPlanOneFolder', 'ExportPlanOneMessage', 'ImportToOneLocation', 'ImportPlanOneFolder',
        'RepairFromOneFinding', 'CopyPlanOneFolder', 'RunOneStep', 'DoneExportOneStep', 'DoneImportOneRefused', 'DoneImportOneDecision', 'DoneRepairOneIncomplete', 'DoneCopyOneRefused', 'ExportPlanFailed', 'ImportFromManyFolders', 'ExportFromPeriodInvalid', 'ExportFromPeriodOpenEnd',
        'CopyMailboxFromSeveralPlaces', 'CopyMailboxToApplication', 'CopyMailboxToSame', 'CopyMailboxToArchive', 'CopyMailboxPlanChecking', 'DoneCopyMailboxError', 'DoneCopyMailboxDecision',
        'ExportFromOtherMailboxApp', 'ExportFromOtherMailboxArchiveUnknown', 'ExportFromOtherMailboxDelegated', 'ExportFromEverythingTicksIgnored', 'ExportFromEverythingNoPlace', 'ExportFromEverythingArchive', 'ImportFromTicks', 'SetupExpertInvalid', 'StartMeNoName', 'CopyMailboxToBothArchiveId', 'CopyMailboxToBothPrimary', 'CopyMailboxToBothArchive', 'CopyMailboxToBothSame', 'CopyMailboxToBothReading', 'CopyMailboxToOneNoArchive', 'CopyMailboxToOneArchiveUnknown', 'CopyMailboxPlanBothTicks', 'DoneCopyMailboxBothPartial',
        'ExportFromExchangeServerOtherAccount', 'ExportFromExchangeServerFailed', 'ExportFromExchangeServerNoArchive', 'ExportFromExchangeServerConnecting', 'ExportFromExchangeServerEverything', 'CopyMailboxToFromExchangeServerSignedOut', 'CopyMailboxToExchangeServer', 'CopyMailboxPlanExchangeServer', 'ResumeExportExchangeServer',
        'CopyMailboxFromMicrosoft365Me', 'CopyMailboxToExchangeServerMe', 'CopyMailboxPlanExchangeServerMe',
        'ImportToMore', 'ImportFromDamaged', 'ImportPlanAgain', 'ImportPlanDamaged', 'DoneImportAgain', 'DoneImportRepaired', 'DoneImportDamaged', 'DoneImportLeftOut', 'DoneImportOneLeftOut', 'DoneImportInUse', 'DoneImportFull', 'DoneImportLimit', 'DoneCopyMailboxLimit', 'ResumeImportLimit')
}

function New-MbtGuiEvt {
    param([string]$Kind, [datetime]$At, [hashtable]$Fields = @{})
    $o = [ordered]@{ v = 1; t = $At.ToString('o'); e = $Kind }
    foreach ($k in $Fields.Keys) { $o[$k] = $Fields[$k] }
    return [pscustomobject]$o
}

function New-MbtGuiScenarioRun {
    <# A run model for a task in a state, built from events. -Period: an export of a period (the listing says how many items it left out). #>
    param([string]$Task, [string]$State = 'running', [switch]$Period, [switch]$Both)
    $run = New-MbtGuiRun -Task $Task -Title $(if ($Both -and $Task -eq 'mailcopy') { 'Copy ' + [char]0x00B7 + ' projects@contoso.com (Primary + Archive) ' + [char]0x2192 + ' adele.vance@contoso.com (Primary + Archive)' } else { switch ($Task) { 'export' { 'Export ' + [char]0x00B7 + ' adele.vance@contoso.com' } 'import' { 'Import ' + [char]0x00B7 + ' archive-2019.pst ' + [char]0x2192 + ' adele.vance@contoso.com (Archive)' } 'mailcopy' { 'Copy ' + [char]0x00B7 + ' projects@contoso.com (Primary) ' + [char]0x2192 + ' adele.vance@contoso.com (Primary)' } 'copy' { 'Copy ' + [char]0x00B7 + ' archive-2019.pst ' + [char]0x2192 + ' archive-2019-copy.pst' } default { 'Repair ' + [char]0x00B7 + ' contoso-archive-2019.pst ' + [char]0x2192 + ' contoso-archive-2019.repaired.pst' } } })
    $hours = switch ($Task) { 'import' { 12.53 } 'repair' { 0.05 } 'mailcopy' { $(if ($State -eq 'reading') { 0.18 } elseif ($Both) { 6.33 } else { 1.6 }) } default { 0.18 } }
    $t0 = [datetime]::UtcNow.AddHours(-$hours)
    $at = { param($min) $t0.AddMinutes($min) }
    $ev = { param($k, $min, $f) $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt $k (& $at $min) $f) }
    switch ($Task) {
        'mailcopy' {
            if ($Both) {
                # the Primary and the Archive: the store is imported once for each part, the steps of the second part carry -2
                $steps = @(@{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' })
                foreach ($p in 1, 2) { $suffix = $(if ($p -gt 1) { "-$p" } else { '' }); $of = $(if ($p -eq 1) { ' (Primary part)' } else { ' (Archive part)' }); $steps += @(@{ id = "check$suffix"; title = "Verify the export store$of" }, @{ id = "folders$suffix"; title = "Create the folders$of" }, @{ id = "send$suffix"; title = "Send the items$of" }, @{ id = "reconcile$suffix"; title = "Check the uncertain items$of" }, @{ id = "final$suffix"; title = "Final check$of" }) }
                & $ev 'plan' 0 @{ steps = $steps }
                & $ev 'step' 0.2 @{ id = 'tree'; state = 'done'; msg = '3,612 folders' }
                & $ev 'step' 1.9 @{ id = 'list'; state = 'done'; msg = '13,566 items ' + [char]0x00B7 + ' 40.4 GiB'; total = 13566 }
                & $ev 'step' 12 @{ id = 'download'; state = 'done'; done = 13566; total = 13566; bytes = [long](40.4GB); bytesTotal = [long](40.4GB) }
                & $ev 'step' 12.5 @{ id = 'verify'; state = 'done'; msg = 'Each item is checked against its fingerprint as it arrives.' }
                & $ev 'step' 13 @{ id = 'check'; state = 'done'; msg = 'The export store is open.' }
                & $ev 'step' 14 @{ id = 'folders'; state = 'done'; msg = '214 folders created' }
                & $ev 'step' 15 @{ id = 'send'; state = 'done'; done = 3496; total = 3496; bytes = [long](5.1GB); bytesTotal = [long](5.1GB) }
                & $ev 'step' 15.5 @{ id = 'reconcile'; state = 'done' }
                & $ev 'step' 16 @{ id = 'final'; state = 'done'; done = 3496; total = 3496; msg = 'complete: 3,496 of 3,496 done' }
                & $ev 'step' 17 @{ id = 'check-2'; state = 'done'; msg = 'The export store is open.' }
                & $ev 'step' 18 @{ id = 'folders-2'; state = 'done'; msg = '96 folders created' }
                & $ev 'step' 18.2 @{ id = 'send-2'; state = 'running'; done = 2310; total = 10070; bytes = [long](8.1GB); bytesTotal = [long](35.3GB) }
                & $ev 'step' 18.3 @{ id = 'reconcile-2'; state = 'running'; done = 0; total = 1; msg = '1 waiting for a check' }
                & $ev 'object' 15 @{ step = 'send'; key = 'Inbox'; state = 'done'; done = 1180; total = 1180 }
                & $ev 'object' 19 @{ step = 'send-2'; key = 'Archive/Finance/Budgets'; state = 'done'; done = 212; total = 212 }
                & $ev 'object' 19 @{ step = 'send-2'; key = 'Archive/Old Mail/2019'; state = 'running'; done = 900; total = 3120 }
                & $ev 'object' 19 @{ step = 'send-2'; key = 'Archive/Projects/Fabrikam Pilot'; state = 'check'; msg = '1 to check' }
                foreach ($m in 330..380) {
                    & $ev 'step' $m @{ id = 'send-2'; state = 'running'; done = 2200 + ($m - 330) * 2; total = 10070; bytes = [long](7.9GB + ($m - 330) * 4MB); bytesTotal = [long](35.3GB) }
                    if ($m % 5 -eq 0) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 1.7 + (($m / 5) % 6) * 0.1 } }
                }
                $run.ImportHalf = $true
                return $run
            }
            & $ev 'plan' 0 @{ steps = @(@{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' }, @{ id = 'check'; title = 'Verify the export store' }, @{ id = 'folders'; title = 'Create the folders' }, @{ id = 'send'; title = 'Send the items' }, @{ id = 'reconcile'; title = 'Check the uncertain items' }, @{ id = 'final'; title = 'Final check' }) }
            & $ev 'step' 0.2 @{ id = 'tree'; state = 'done'; msg = '312 folders' }
            & $ev 'step' 1.9 @{ id = 'list'; state = 'done'; msg = '1,208 items ' + [char]0x00B7 + ' 6.2 GiB'; total = 1208 }
            if ($State -eq 'reading') {
                & $ev 'step' 2 @{ id = 'download'; state = 'running'; done = 744; total = 1208; bytes = [long](3.8GB); bytesTotal = [long](6.2GB) }
                & $ev 'object' 3 @{ step = 'download'; key = 'Inbox'; state = 'done'; done = 410; total = 410 }
                & $ev 'object' 5 @{ step = 'download'; key = 'Inbox/Projects/Contoso Rollout'; state = 'running'; done = 260; total = 410 }
                & $ev 'object' 5 @{ step = 'download'; key = 'Archive/Finance/Budgets'; state = 'planned'; done = 0; total = 212 }
                foreach ($m in 5, 6, 7, 8, 9, 10) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 38 + $m % 3 } }
                & $ev 'step' 11 @{ id = 'download'; state = 'running'; done = 744; total = 1208; bytes = [long](3.8GB); bytesTotal = [long](6.2GB) }
            } else {
                & $ev 'step' 12 @{ id = 'download'; state = 'done'; done = 1208; total = 1208; bytes = [long](6.2GB); bytesTotal = [long](6.2GB) }
                & $ev 'step' 12.5 @{ id = 'verify'; state = 'done'; msg = 'Each item is checked against its fingerprint as it arrives.' }
                & $ev 'step' 13 @{ id = 'check'; state = 'done'; msg = 'The export store is open.' }
                & $ev 'step' 14 @{ id = 'folders'; state = 'done'; msg = '37 folders created' }
                & $ev 'step' 14.2 @{ id = 'send'; state = 'running'; done = 523; total = 1208; bytes = [long](2.7GB); bytesTotal = [long](6.2GB) }
                & $ev 'step' 14.3 @{ id = 'reconcile'; state = 'running'; done = 0; total = 2; msg = '2 waiting for a check' }
                & $ev 'object' 15 @{ step = 'send'; key = 'Inbox'; state = 'done'; done = 410; total = 410 }
                & $ev 'object' 16 @{ step = 'send'; key = 'Projects/Contoso Rollout'; state = 'running'; done = 113; total = 410 }
                & $ev 'object' 16 @{ step = 'send'; key = 'Finance/Budgets'; state = 'planned'; done = 0; total = 212 }
                & $ev 'object' 16 @{ step = 'send'; key = 'Projects/Fabrikam Pilot'; state = 'check'; msg = '2 to check' }
                foreach ($m in 45..95) {
                    & $ev 'step' $m @{ id = 'send'; state = 'running'; done = 500 + ($m - 45) / 2; total = 1208; bytes = [long](2.6GB + ($m - 45) * 2MB); bytesTotal = [long](6.2GB) }
                    if ($m % 5 -eq 0) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 1.7 + (($m / 5) % 6) * 0.1 } }
                }
                & $ev 'step' 95 @{ id = 'send'; state = 'running'; done = 523; total = 1208; bytes = [long](2.7GB); bytesTotal = [long](6.2GB) }
            }
        }
        'copy' {
            & $ev 'plan' 0 @{ steps = @(@{ id = 'pst'; title = 'Write the PST files' }, @{ id = 'pstcheck'; title = 'Check every PST file' }) }
            & $ev 'step' 0.5 @{ id = 'pst'; state = 'running'; done = 600; total = 1198; bytes = [long](0.5GB); bytesTotal = [long](1.1GB) }
            & $ev 'object' 0.5 @{ step = 'pst'; key = 'Projects/Contoso Rollout'; state = 'running'; done = 410; total = 780 }
        }
        'export' {
            & $ev 'plan' 0 @{ steps = @(@{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' }, @{ id = 'pst'; title = 'Write the PST files' }, @{ id = 'pstcheck'; title = 'Check every PST file' }) }
            & $ev 'step' 0.2 @{ id = 'tree'; state = 'done'; msg = '4,439 folders' }
            & $ev 'step' 1.9 @{ id = 'list'; state = 'done'; msg = $(if ($Period) { '4,612 items outside the period left out; 3 without a date kept; on the received date' } else { '1,208 items ' + [char]0x00B7 + ' 6.2 GiB' }); total = 1208 }
            & $ev 'step' 2 @{ id = 'download'; state = 'running'; done = 744; total = 1208; bytes = [long](3.8GB); bytesTotal = [long](6.2GB) }
            & $ev 'object' 3 @{ step = 'download'; key = 'Inbox'; state = 'done'; done = 410; total = 410 }
            & $ev 'object' 5 @{ step = 'download'; key = 'Inbox/Projects/Contoso Rollout'; state = 'running'; done = 260; total = 410 }
            & $ev 'object' 5 @{ step = 'download'; key = 'Archive/Finance/Budgets'; state = 'planned'; done = 0; total = 212 }
            & $ev 'object' 5.5 @{ step = 'download'; key = 'Archive / Old Mail/2018'; state = 'notready'; msg = 'not ready' }
            foreach ($m in 5, 6, 7, 8, 9, 10) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 38 + $m % 3 } }
            & $ev 'step' 11 @{ id = 'download'; state = 'running'; done = 744; total = 1208; bytes = [long](3.8GB); bytesTotal = [long](6.2GB) }
        }
        'import' {
            & $ev 'plan' 0 @{ steps = @(@{ id = 'check'; title = 'Check the PST file' }, @{ id = 'folders'; title = 'Create the folders' }, @{ id = 'send'; title = 'Send the items' }, @{ id = 'reconcile'; title = 'Check the uncertain items' }, @{ id = 'final'; title = 'Final check' }) }
            & $ev 'step' 3.3 @{ id = 'check'; state = 'done'; msg = '4 parts, clean' }
            & $ev 'step' 4.1 @{ id = 'folders'; state = 'done'; msg = '214 folders created' }
            & $ev 'step' 4.2 @{ id = 'send'; state = 'running'; done = 5120; total = 9860; bytes = [long](24.6GB); bytesTotal = [long](47.3GB) }
            & $ev 'step' 4.3 @{ id = 'reconcile'; state = 'running'; done = 1; total = 5; msg = '3 waiting for a check' }
            & $ev 'object' 5 @{ step = 'send'; key = 'Inbox'; state = 'done'; done = 1180; total = 1180 }
            & $ev 'object' 6 @{ step = 'send'; key = 'Projects/Contoso Rollout'; state = 'running'; done = 2010; total = 4300 }
            & $ev 'object' 6 @{ step = 'send'; key = 'Old Mail/2019'; state = 'planned'; done = 0; total = 3120 }
            & $ev 'object' 6 @{ step = 'send'; key = 'Finance/Budgets'; state = 'refused'; msg = '2 refused' }
            & $ev 'object' 6 @{ step = 'send'; key = 'Projects/Fabrikam Pilot'; state = 'check'; msg = '3 to check' }
            & $ev 'item' 6 @{ step = 'send'; key = 'Specification-v3 (31 MiB)'; state = 'check'; detail = 'Projects/Fabrikam Pilot' }
            & $ev 'item' 6 @{ step = 'send'; key = 'Site visit photos (12 MiB)'; state = 'check'; detail = 'Projects/Fabrikam Pilot' }
            & $ev 'wait' 672 @{ reason = 'throttle'; seconds = 38; count = 7; waited = 252 }
            foreach ($m in 684..744) {
                & $ev 'step' $m @{ id = 'send'; state = 'running'; done = 5000 + $m - 684; total = 9860; bytes = [long](24.5GB + ($m - 684) * 1MB); bytesTotal = [long](47.3GB) }
                if ($m % 5 -eq 0) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 1.7 + (($m / 5) % 6) * 0.1 } }
            }
            & $ev 'step' 744 @{ id = 'send'; state = 'running'; done = 5120; total = 9860; bytes = [long](24.6GB); bytesTotal = [long](47.3GB) }
            $run.Waits.Active = $null
        }
        default {
            & $ev 'plan' 0 @{ steps = @(@{ id = 'before'; title = 'Check the file (before)' }, @{ id = 'scan'; title = 'Scan and read what can be read' }, @{ id = 'write'; title = 'Write the new file' }, @{ id = 'after'; title = 'Check the new file (after)' }) }
            & $ev 'step' 1 @{ id = 'before'; state = 'done'; msg = '6 errors, 5 warnings' }
            & $ev 'step' 1.1 @{ id = 'scan'; state = 'done'; msg = '1,203 messages found'; total = 1203; done = 1203 }
            & $ev 'step' 2 @{ id = 'write'; state = 'running'; done = 740; total = 1203; bytes = [long](2.6GB); bytesTotal = [long](4.2GB) }
            & $ev 'object' 2 @{ step = 'write'; key = 'Inbox'; state = 'done'; msg = '412 recovered' }
            & $ev 'object' 2 @{ step = 'write'; key = 'Projects'; state = 'running'; done = 210; total = 480 }
            & $ev 'object' 2 @{ step = 'write'; key = 'Recovered items/Lost folder 0x8021'; state = 'check'; msg = '7 messages' }
            & $ev 'object' 2 @{ step = 'write'; key = 'Sent Items'; state = 'planned'; done = 0; total = 306 }
        }
    }
    switch ($State) {
        'sleep' { & $ev 'slept' 744 @{ from = (& $at 702).ToString('o'); to = (& $at 738).ToString('o'); seconds = 2160 }; $run.Sleep.From = [datetime]::UtcNow.Date.AddHours(2).AddMinutes(14); $run.Sleep.To = [datetime]::UtcNow.Date.AddHours(6).AddMinutes(48); $run.EpochStart = [datetime]::UtcNow.AddMinutes(-3) }
        'decision' { & $ev 'decision' 744 @{ key = '7114'; title = 'Signed contract (final)'; msg = '"Signed contract (final)" was sent, but Microsoft did not answer, and **two items in the folder could be it** (both 4 MiB, both created after the attempt). We do not guess.'; candidates = @('A', 'B') } }
        'stopped' { $run.StopRequested = $true; & $ev 'result' 744 @{ exit = 2; complete = $false; next = 'continue'; reason = 'stopped'; counts = @{ done = 5120; pending = 4738 } } }
    }
    return $run
}

function New-MbtGuiScenarioPreparingRun {
    <# An export that has not counted an item yet: it reads the folders of the mailbox, and says how far it is. #>
    $run = New-MbtGuiRun -Task export -Title ('Export ' + [char]0x00B7 + ' adele.vance@contoso.com')
    $t0 = [datetime]::UtcNow.AddSeconds(-34)
    $ev = { param($k, $sec, $f) $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt $k $t0.AddSeconds($sec) $f) }
    & $ev 'plan' 0 @{ steps = @(@{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' }, @{ id = 'pst'; title = 'Write the PST files' }, @{ id = 'pstcheck'; title = 'Check every PST file' }) }
    & $ev 'step' 0.5 @{ id = 'tree'; state = 'running'; msg = 'Signing in to Microsoft' }
    & $ev 'step' 3 @{ id = 'tree'; state = 'running'; msg = 'Reading your selection' }
    & $ev 'step' 33 @{ id = 'tree'; state = 'running'; msg = '1,240 folders read' }
    return $run
}

function New-MbtGuiScenarioOneRun {
    <#
        A run with exactly one step, one folder and one warning: every list of the Run page holds one row. -Outcome: running, or how it ended (complete, refused, decision). -Item: one item of that
        state (refused, partial, lost) is listed as well.
    #>
    param([Parameter(Mandatory)][string]$Task, [ValidateSet('running', 'complete', 'refused', 'decision')][string]$Outcome = 'running', [string]$Item)
    $run = New-MbtGuiRun -Task $Task -Title "One step $([char]0x00B7) $Task"
    $t0 = [datetime]::UtcNow.AddMinutes(-20)
    $ev = { param($k, $min, $f) $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt $k $t0.AddMinutes($min) $f) }
    $id = switch ($Task) { 'import' { 'send' } 'repair' { 'write' } 'copy' { 'pst' } default { 'download' } }
    & $ev 'plan' 0 @{ steps = @(@{ id = $id; title = 'The only step' }) }
    & $ev 'step' 1 @{ id = $id; state = 'running'; done = 3; total = 10; bytes = [long](3MB); bytesTotal = [long](10MB) }
    & $ev 'object' 2 @{ step = $id; key = 'Inbox'; state = 'running'; done = 3; total = 10 }
    & $ev 'warn' 3 @{ code = 'throttled'; step = $id; key = 'Inbox'; msg = 'Microsoft asked to slow down.' }
    if ($Item) { & $ev 'item' 4 @{ step = $id; key = 'Signed contract (final)'; state = $Item; msg = $(if ($Item -eq 'refused') { 'refused by the service: ErrorItemTooLarge' } else { 'one attachment dropped' }); detail = 'Inbox' } }
    if ($Outcome -eq 'decision') { & $ev 'decision' 5 @{ key = '7114'; title = 'Signed contract (final)'; msg = 'Two items in the folder could be this one. We do not guess.'; candidates = @('A') } }
    if ($Outcome -ne 'running') {
        $exit = switch ($Outcome) { 'complete' { 0 } 'decision' { 3 } default { 1 } }
        $counts = switch ($Task) { 'import' { @{ done = 9; failed = 0; refused = 1; unknown = 1; pending = 0; foldersCreated = 1 } } 'repair' { @{ recovered = 9; partial = 1; lost = 0 } } 'copy' { @{ itemsWritten = 9; failed = 0; refused = 1; parts = 1; bytes = [long](1MB) } } default { @{ done = 1; failed = 0; bytes = [long](10MB); parts = 1 } } }
        & $ev 'result' 10 @{ exit = $exit; complete = ($exit -eq 0 -or $Outcome -eq 'refused'); counts = $counts; next = 'done'; reason = $(if ($Outcome -eq 'refused') { 'refused-items' } else { '' }) }
        foreach ($step in $run.Steps) { $step.State = 'done' }
    }
    return $run
}

function New-MbtGuiScenarioDone {
    <#
        A run model at its end: Task, Outcome complete / partial / decision / error. -Period: an export of a period (the result counts the items kept, outside the period and without a date).
        -Reason: why the job ended (instead of the one of the outcome). -Count: counts added to those of the outcome. -LeftOut: the PST files that were not imported, with the state of each one.
    #>
    param([string]$Task, [string]$Outcome, [switch]$Period, [switch]$Both, [ValidateSet('received', 'arrival', 'mixed')][string]$PeriodDate = 'received', [string]$Reason, [hashtable]$Count = @{}, [Collections.IDictionary]$LeftOut = @{})
    $run = New-MbtGuiScenarioRun -Task $Task -Period:($Period) -Both:($Both)
    $exit = switch ($Outcome) { 'complete' { 0 } 'partial' { 2 } 'decision' { 3 } default { 1 } }   # refused: finished, some items refused for good (exit 1, reason refused-items)
    $counts = switch ("$Task/$Outcome") {
        'export/complete' { @{ done = 1208; failed = 0; bytes = [long](6.2GB); parts = 3 } }
        'export/partial' { @{ done = 1004; pending = 204; failed = 0 } }
        'export/error' { @{ done = 744; failed = 0 } }
        'mailcopy/complete' { if ($Both) { @{ exported = 13566; done = 13566; failed = 0; unknown = 0; pending = 0; total = 13566; foldersCreated = 310; bytes = [long](40.4GB) } } else { @{ exported = 1208; done = 1208; failed = 0; unknown = 0; pending = 0; total = 1208; foldersCreated = 37; bytes = [long](6.2GB) } } }
        'mailcopy/partial' { if ($Both) { @{ exported = 13566; done = 5806; failed = 0; unknown = 0; pending = 7760; total = 13566; foldersCreated = 310; bytes = [long](40.4GB) } } else { @{ exported = 1208; done = 523; failed = 0; unknown = 0; pending = 685; total = 1208; foldersCreated = 37; bytes = [long](6.2GB) } } }
        'mailcopy/decision' { @{ exported = 1208; done = 1207; failed = 0; unknown = 1; pending = 0; total = 1208; foldersCreated = 37; bytes = [long](6.2GB) } }
        'mailcopy/error' { @{ exported = 1208; done = 523; failed = 0; pending = 685; total = 1208 } }
        'import/complete' { @{ done = 9860; failed = 0; unknown = 0; pending = 0; total = 9860; foldersCreated = 214 } }
        'import/partial' { @{ done = 5120; failed = 2; unknown = 0; pending = 4738; total = 9860; foldersCreated = 214 } }
        'import/decision' { @{ done = 9859; failed = 0; unknown = 1; pending = 0; total = 9860; foldersCreated = 214 } }
        'import/error' { @{ done = 5120; failed = 2; unknown = 0; pending = 0; total = 9860 } }
        'import/leftout' { @{ done = 9860; failed = 0; refused = 0; unknown = 0; pending = 0; total = 9860; foldersCreated = 214; report = 'D:\MailboxTransfer\jobs\20261109-1402-import-7c1e\work\pstimport-not-imported.csv' } }
        'import/refused' { @{ done = 9857; failed = 0; refused = 3; unknown = 0; pending = 0; total = 9860; foldersCreated = 214; report = 'D:\MailboxTransfer\jobs\20261109-1402-import-7c1e\work\pstimport-not-imported.csv' } }
        'copy/complete' { @{ itemsWritten = 1198; failed = 0; parts = 1; bytes = [long](1.1GB) } }
        'repair/complete' { @{ recovered = 1198; partial = 4; lost = 1; levelUsed = 'Rebuild'; destination = 'D:\PST\contoso-archive-2019.repaired.pst'; before = @{ errors = 6; warnings = 5 }; after = @{ errors = 0; warnings = 0 }; sizeBytes = [long](3.9GB) } }
        default { @{} }
    }
    if ($Period -and $Task -eq 'export') {
        $dateNote = switch ($PeriodDate) {
            'arrival' { 'arrival date in the mailbox (the date the item arrived in this mailbox, not the received date): the token has neither Mail.Read nor Mail.ReadBasic, so the Mail API cannot give the received date: grant the application the delegated permission Mail.Read (or Mail.ReadBasic) and sign in again' }
            'mixed' { 'received date of the messages; 2 folder(s) filtered on the arrival date: ''Recoverable Items/Purges'' (the Mail API answered HTTP 404 ErrorItemNotFound); ''Archive/Old projects'' (the Mail API answered HTTP 403 ErrorAccessDenied)' }
            default { 'received date of the messages; 212 item(s) that are not messages (calendar items, contacts, tasks, notes) have no received date: their arrival date decided' }
        }
        $counts = $counts + @{ kept = [long]1208; outsidePeriod = [long]4612; withoutDate = [long]3; periodDate = $PeriodDate; periodNote = $dateNote }
    }
    $counts = $counts.Clone()
    foreach ($k in $Count.Keys) { $counts[$k] = $Count[$k] }
    if ($LeftOut.Count) { $counts['filesLeftOut'] = $LeftOut.Count }
    $at = [datetime]::UtcNow
    foreach ($path in $LeftOut.Keys) {
        $why = switch ($LeftOut[$path]) {
            'InUse' { 'is open in another program (Outlook, for instance). Close it there, then run the same command again.' }
            'OldFormat' { 'has the old ANSI format (Outlook 97 to 2002), which this tool does not read. In Outlook, move its content into a new Outlook data file (.pst).' }
            default { 'is damaged (3 error(s)). It could not be repaired: Not enough disk space in D:\MailboxTransfer\jobs\20261109-1402-import-7c1e\work\pstimport-work for the repaired copy: 101.0 GB are needed, 38.2 GB are free.' }
        }
        $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'item' $at @{ step = 'check'; key = $path; state = 'left-out'; msg = $why; detail = $LeftOut[$path] })
    }
    if ($Outcome -eq 'error') {
        $err = switch ($Task) { 'mailcopy' { @{ code = 'throttled-out'; msg = 'Microsoft refused the requests of the second part again and again. What was read is kept in the store and what was added stays in the mailbox. Press Try again in a while.'; tech = 'HTTP 503 ErrorServerBusy on importItem (7 times in a row)' } } 'export' { @{ code = 'disk-full'; msg = 'The disk D: is full. Free some space (about 5 GiB) and press Try again. The 744 items already downloaded are kept.'; tech = 'IOException: There is not enough space on the disk. (store pack-000003.bin)' } } 'import' { @{ code = 'signin-required'; msg = 'Your sign-in has expired. Sign in again to continue. Nothing is lost.'; tech = 'AADSTS50173: The provided grant has expired due to it being revoked.' } } default { @{ code = 'destination-exists'; msg = 'The destination file already exists. Choose another name. The repair never overwrites a file.'; tech = '' } } }
        $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'error' $at $err)
    }
    if (($Task -eq 'repair' -and $Outcome -eq 'complete') -or $Reason -eq 'damaged-items') {
        foreach ($x in @(@('Signed contract (final)', 'partial', 'one attachment: 3 blocks unreadable (kept as Specification-v3 (damaged).pdf when "keep damaged attachments" is on)', 'Projects/Contoso Rollout'), @('Quarterly report draft', 'partial', 'the recipient list could not be read', 'Inbox'),
                @('Site visit photos', 'partial', 'one attachment dropped', 'Inbox'), @('Budget forecast Q4', 'partial', 'one attachment dropped', 'Finance/Budgets'), @('(no subject)', 'lost', 'its own data blocks are damaged; nothing could be read', 'Recovered items'))) {
            $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'item' $at @{ step = $(if ($Task -eq 'repair') { 'write' } else { 'check' }); key = $x[0]; state = $x[1]; msg = $x[2]; detail = $x[3] })
        }
    }
    if ($Task -eq 'import' -and $Outcome -eq 'refused') {
        foreach ($x in @(@('Signed contract (final)', 'refused by the service: ErrorItemTooLarge The item is larger than the limit of the mailbox.', 'Projects/Contoso Rollout'), @('Site visit photos', 'cannot be read from the PST: the data block 0x4F2A is damaged', 'Inbox'), @('(no subject)', 'gave up after 3 attempt(s), nothing was created. Last error: HTTP 404 ErrorItemNotFound', 'Old Mail/2019'))) {
            $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'item' $at @{ step = 'send'; key = $x[0]; state = 'refused'; msg = $x[1]; detail = $x[2] })
        }
    }
    if ($Task -in 'import', 'mailcopy' -and $Outcome -eq 'decision') {
        $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'decision' $at @{ key = '7114'; title = 'Signed contract (final)'; msg = 'Two items in the folder could be this one. We do not guess.'; candidates = @('A', 'B') })
    }
    $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt 'result' $at @{ exit = $exit; complete = ($exit -eq 0 -or $Outcome -in 'refused', 'leftout'); counts = $counts; next = $(if ($Outcome -in 'refused', 'leftout') { 'done' } else { switch ($exit) { 0 { 'done' } 3 { 'decide' } 1 { 'retry' } default { 'continue' } } }); reason = $(if ($Reason) { $Reason } elseif ($Task -eq 'import' -and $Outcome -eq 'error') { 'signin-required' } elseif ($Outcome -eq 'refused') { 'refused-items' } else { '' }) })
    if ($Outcome -eq 'complete') { foreach ($s in $run.Steps) { $s.State = 'done' } }
    if ($Task -eq 'export' -and $Outcome -eq 'partial') { $run.Objects[3].State = 'notready' }
    return $run
}

function New-MbtGuiScenarioFolderRun {
    <# The run of a folder of PST files. -Outcome: '' while it runs, checked (some files to repair), repaired (some files left), clean (all repaired). #>
    param([string]$Outcome)
    $check = $script:Gui.S.RpDo -eq 'check'
    $run = New-MbtGuiRun -Task repair -Title "$(if ($check) { 'Check' } else { 'Check and repair' }) $([char]0x00B7) PST files of D:\PST" -Unit 'file'
    $t0 = [datetime]::UtcNow.AddHours(-9.4)
    $ev = { param($k, $min, $f) $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt $k ($t0.AddMinutes($min)) $f) }
    $id = if ($check) { 'check' } else { 'before' }
    $steps = @(@{ id = $id; title = 'Check the files' }); if (-not $check) { $steps += @{ id = 'write'; title = 'Write the repaired copies' } }
    & $ev 'plan' 0 @{ steps = $steps }
    if (-not $Outcome) {
        foreach ($r in @(@('D:\PST\Finance\henrietta.mueller\old-mail.pst', 'Damaged', '14 errors, 3 warnings'), @('D:\PST\Finance\megan.bowen\current.pst', 'InUse', 'the file is open in another program'), @('D:\PST\Legal\grady.archie\contracts-1999.pst', 'OldFormat', 'the ANSI format of Outlook 97 to 2002'))) {
            & $ev 'item' 300 @{ step = $(if ($check) { 'check' } else { 'write' }); key = $r[0]; state = 'left-out'; msg = $r[2]; detail = $r[1] }
        }
        foreach ($m in 520..560) {
            & $ev 'step' $m @{ id = $id; state = 'running'; done = 700 + $m - 520; total = 1240; bytes = [long](1.7TB + ($m - 520) * 5.8GB); bytesTotal = [long](3.1TB); msg = 'Sales\lynne.robbins\archive-2021.pst' }
            if ($m % 5 -eq 0) { & $ev 'rate' $m @{ window = '5m'; gibPerHour = 340 + (($m / 5) % 6) * 4 } }
        }
        return $run
    }
    & $ev 'step' 560 @{ id = $id; state = 'done'; done = 1240; total = 1240 }
    $inUse = @('D:\PST\Finance\megan.bowen\current.pst', 'InUse', 'the file is open in another program')
    $old = @('D:\PST\Legal\grady.archie\contracts-1999.pst', 'OldFormat', 'the ANSI format of Outlook 97 to 2002')
    $rows = switch ($Outcome) {
        'checked' { @('D:\PST\Finance\henrietta.mueller\old-mail.pst', 'Damaged', '14 errors, 3 warnings'), @('D:\PST\Sales\diego.siciliani\archive-2016.pst', 'Damaged', '2 errors'), @('D:\PST\Sales\lynne.robbins\archive-2021.pst', 'Damaged', 'the header of the file is damaged'), $inUse, $old }
        'repaired' { @('D:\PST\Sales\lynne.robbins\archive-2021.pst', 'NotRepaired', 'not enough disk space in E:\PST-repaired for the repaired copy: 47.8 GB are needed, 12.4 GB are free'), $inUse, $old }
        default { }
    }
    foreach ($r in $rows) { & $ev 'item' 564 @{ step = $(if ($check) { 'check' } else { 'write' }); key = $r[0]; state = 'left-out'; msg = $r[2]; detail = $r[1] } }
    if (-not $check) { & $ev 'step' 565 @{ id = 'write'; state = 'done'; done = 3; total = 3 } }
    $counts = switch ($Outcome) {
        'checked' { @{ files = 1240; clean = 1235; damaged = 3; inUse = 1; oldFormat = 1; report = 'D:\MailboxTransfer\checks\PST-5a1c09be\pst-check.csv' } }
        'repaired' { @{ files = 1240; clean = 1235; repaired = 2; notRepaired = 1; inUse = 1; oldFormat = 1; report = 'E:\PST-repaired\pst-repair.csv'; destination = 'E:\PST-repaired' } }
        default { @{ files = 1240; clean = 1237; repaired = 3; report = 'E:\PST-repaired\pst-repair.csv'; destination = 'E:\PST-repaired' } }
    }
    $left = $Outcome -ne 'clean'
    & $ev 'result' 566 @{ exit = $(if ($left) { 1 } else { 0 }); complete = $true; counts = $counts; next = 'done'; reason = $(if (-not $left) { '' } elseif ($check) { 'errors' } else { 'refused-files' }) }
    return $run
}

function Initialize-MbtGuiScenarioFolder {
    <# The repair of a folder of PST files, on one of its pages. -Check: only the check. #>
    param([string]$Page, [switch]$Check)
    $s = $script:Gui.S
    $s.Task = 'repair'; $s.Sel = 'repair'; $s.RpKind = 'folder'; $s.RpDo = $(if ($Check) { 'check' } else { 'repair' }); $s.RpPath = 'D:\PST'; $s.RpDest = 'E:\PST-repaired'
    $s.Step = Get-MbtGuiScenarioStep 'repair' $Page
    Start-MbtGuiPstCount
}

function Show-MbtGuiRunScenario {
    param([string]$Task, $Run)
    $g = $script:Gui; $s = $g.S
    $s.Task = $Task; $s.Sel = $Task; $s.Signed = $true; $s.Mailbox = 'adele.vance@contoso.com'; $s.Account = $s.Mailbox
    if ($Task -eq 'mailcopy') { $both = ($s.McFromKind -eq 'All'); Initialize-MbtGuiScenarioCopy -Both:$both -Everything:($both -and $s.SelMode -eq 'all') }
    if ($Task -eq 'copy') { $s.OpSrc = 'pst'; $s.OpPath = 'D:\PST\archive-2019.pst'; $s.OutFolder = 'D:\PST'; $s.OutName = 'archive-2019-copy.pst' }
    $g.Run = $Run; $g.Job = $null
    $idx = $script:Flows[$Task].IndexOf($(if ($Run.Result -and $Run.State -ne 'stopped') { 'done' } else { 'run' }))
    $s.Step = $idx; $s.Outcome = $Run.State
    Show-MbtGuiPage
}

function Initialize-MbtGuiScenarioExport {
    <#
        Signed in, the three locations, some folders and messages ticked. -Kinds: only the locations of these kinds ('None': no location). -OneFolder: one folder ticked alone, nothing else.
        -OneMessage: the one message of a folder, ticked alone. -Archive: what the lookup of the archive answers (Known, None: the mailbox has no archive, Unknown: it could not be looked up).
    #>
    param([switch]$Ticks, [string[]]$Kinds, [switch]$OneFolder, [switch]$OneMessage, [switch]$OnePlace, [switch]$BothPlaces, [switch]$Everything, [string]$Shared, [switch]$Application, [ValidateSet('Known', 'None', 'Unknown')][string]$Archive = 'Known')
    $g = $script:Gui; $s = $g.S
    $g.Engine.State.Archive = $Archive
    # the choice above the tree: Everything unless something is ticked on purpose (-Everything with ticks: the ticks are kept and ignored)
    $s.SelMode = $(if ($Everything -or -not ($Ticks -or $OneFolder -or $OneMessage)) { 'all' } else { 'ticks' })
    $s.Task = 'export'; $s.Sel = 'export'; $s.Mailbox = 'adele.vance@contoso.com'; $s.Signed = $true; $s.Account = $s.Mailbox
    $s.Token = [pscustomobject]@{ Access = 'Delegated (you, with your rights)'; CanReadMail = $true; Missing = @(); TenantId = 'contoso.onmicrosoft.com' }
    # another mailbox, open by its address: with the application every place is looked up, with a delegated sign-in only its Primary
    $s.Shared = $Shared
    if ($Application) { $s.AuthMode = 'app'; $s.Token = [pscustomobject]@{ Access = 'Application (certificate, no user)'; CanReadMail = $true; Missing = @(); TenantId = 'contoso.onmicrosoft.com' } }
    & $g.Engine.Locations $s.Mailbox '' { param($l, $archive) $s.Locations = @($l | Where-Object { -not $Kinds -or $_.Kind -in $Kinds }); $s.ArchiveState = $archive; foreach ($x in $s.Locations) { $s.LocationChecked[$x.Kind] = $true } } { } $Shared
    $browser = Get-MbtGuiBrowser 'export'
    & $g.Engine.Roots @($s.Locations | Where-Object { $_.Kind -ne 'AuxArchive' }) { param($r) Set-MbtGuiBrowserRoots -Browser $browser -Roots @($r) } { }
    $inbox = $null
    foreach ($r in $browser.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -eq 'inbox') { $inbox = $n } } }
    if ($inbox) {
        $inbox.IsExpanded = $true; $inbox.IsSelected = $true
        Open-MbtGuiFolder $inbox
    }
    if ($OneFolder) {
        foreach ($r in $browser.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -eq 'p-c') { $n.Check = $true } } }
    }
    if ($OneMessage) {
        # a folder that holds one message: the list has one row, and it is the one that is ticked
        foreach ($r in $browser.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -eq 'drafts') { $n.Count = 1; $n.IsSelected = $true; Open-MbtGuiFolder $n } } }
        $browser.Rows[0].IsChecked = $true
    }
    if ($Ticks) {
        $tickIds = if ($OnePlace) { 'p-c', 'p-f' } elseif ($BothPlaces) { 'p-c', 'fin-b' } else { 'p-c', 'fin-b', 'x-18' }
        foreach ($r in $browser.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -in $tickIds) { $n.Check = $true } } }
        $rows = @($browser.Rows | Select-Object -First 5)
        foreach ($row in $rows) { $row.IsChecked = $true }
        $browser.Rows[0].IsChecked = $true
    }
    $g.ExportSelection = Get-MbtGuiExportSelection
    $s.OutFolder = 'D:\Exports\adele'; $s.OutName = 'adele.pst'
}

function Initialize-MbtGuiScenarioExchangeSource {
    <#
        An export (or a copy: -Copy) of a mailbox of an Exchange Server (on-premises): connected, the Primary and the Archive (-Archive None: no archive), some folders and messages ticked (-Ticks).
        -Disconnected: the fields and Connect only; -Other: another account (its user, no password). -CloudTarget: the copy writes into Microsoft 365 as the application, signed in for the mailbox that receives
        (-SignedOut: not signed in yet).
    #>
    param([switch]$Ticks, [switch]$Disconnected, [switch]$Copy, [switch]$Other, [switch]$CloudTarget, [switch]$SignedOut, [ValidateSet('Known', 'None')][string]$Archive = 'Known')
    $g = $script:Gui; $s = $g.S
    $s.Task = $(if ($Copy) { 'mailcopy' } else { 'export' }); $s.Sel = $s.Task
    $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.SrcAccess = 'Impersonation'; $s.WinAccount = 'CONTOSO\svc-mailboxtransfer'
    $s.SrcAccount = $(if ($Other) { 'other' } else { 'windows' }); $s.SrcUser = $(if ($Other) { 'CONTOSO\svc-mailboxtransfer' } else { '' })
    $s.SrcProblem = ''; $s.SrcConnecting = $false; $s.SrcConnected = $false; $s.SrcWho = ''
    $s.Signed = $false; $s.Account = ''; $s.Mailbox = ''; $s.Locations = @(); $s.ArchiveState = $null
    if ($Disconnected) { Clear-MbtGuiSourceBrowse; return }
    $g.Engine.State.ExchangeArchive = $Archive
    Initialize-MbtGuiScenarioExport -Ticks:$Ticks -Kinds $(if ($Archive -eq 'None') { 'Primary' } else { 'Primary', 'Archive' })
    $s.Task = $(if ($Copy) { 'mailcopy' } else { 'export' }); $s.Sel = $s.Task
    $s.Signed = $false; $s.Account = ''; $s.Mailbox = ''; $s.Token = $null
    $s.SrcConnected = $true; $s.SrcWho = 'CONTOSO\svc-mailboxtransfer'; $s.ArchiveState = [pscustomobject]@{ State = $(if ($Archive -eq 'None') { 'None' } else { 'Known' }); Detail = '' }
    if ($Copy) {
        $s.AuthMode = 'app'; $s.AppThumb = '5D41402ABC4B2A76B9719D911017C59228F3D1AE'; $s.McFromKind = 'Primary'; $s.TgtLoc = 'Primary'; $s.TgtMode = 'new'; $s.TgtName = 'Copy of alex.wilber 2026-12-11'
        $null = Get-MbtGuiExportSelection; $g.ExportSelection = Get-MbtGuiExportSelection
    }
    if ($CloudTarget) {
        $s.Mailbox = 'adele.vance@contoso.com'; $s.McTarget = $s.Mailbox
        if (-not $SignedOut) { $s.Signed = $true; $s.Account = $s.Mailbox; $s.Token = [pscustomobject]@{ Access = 'Application (certificate, no user)'; CanReadMail = $true; Missing = @(); TenantId = 'contoso.onmicrosoft.com' } }
        $g.Engine.State.ArchiveOf = @{ 'adele.vance@contoso.com' = 'Known' }
        $g.McTargetArchive = $null
    }
}

function Initialize-MbtGuiScenarioCopy {
    <# A copy to another mailbox: a shared mailbox is read, the signed-in account receives, the folder is named. -Ticks: the ticks, in one place. -Archive: the target is the archive. #>
    param([switch]$Ticks, [switch]$Archive, [switch]$Both, [switch]$Everything, [ValidateSet('Known', 'None', 'Unknown')][string]$TargetArchive = 'Known')
    $g = $script:Gui; $s = $g.S
    # "Copy to another mailbox" is a task of the application: the pages of its scenarios are the ones of that sign-in
    if ($Both) { Initialize-MbtGuiScenarioExport -Ticks -BothPlaces -Everything:$Everything }
    elseif ($Ticks) { Initialize-MbtGuiScenarioExport -Ticks -OnePlace -Everything:$Everything }
    $s.Task = 'mailcopy'; $s.Sel = 'mailcopy'; $s.Signed = $true
    $s.Mailbox = 'adele.vance@contoso.com'; $s.Account = $s.Mailbox; $s.Shared = ''; $s.McFromKind = $(if ($Both) { 'All' } else { 'Primary' })
    $s.TgtLoc = $(if ($Archive) { 'Archive' } else { 'Primary' }); $s.TgtMode = 'new'; $s.TgtName = 'Copy of projects 2026-11-12'
    $s.AuthMode = 'app'; $s.AppThumb = '5D41402ABC4B2A76B9719D911017C59228F3D1AE'; $s.Mailbox = 'projects@contoso.com'; $s.Account = $s.Mailbox; $s.McTarget = 'adele.vance@contoso.com'
    $s.Token = [pscustomobject]@{ Access = 'Application (certificate, no user)'; CanReadMail = $true; Missing = @(); TenantId = 'contoso.onmicrosoft.com' }
    # the tree shows the mailbox that is read
    if ($Both -or $Ticks -or $Everything) { foreach ($root in (Get-MbtGuiBrowser 'export').Roots) { if ($root.Kind -eq 'primary') { $root.Name = 'Primary mailbox'; $root.Sub = $s.Mailbox } } }
    if ($Both) { $s.McLayout = 'Mirror'; $s.TgtName2 = 'Archive of projects 2026-11-12' }
    # what the lookup of the archive of the mailbox that receives the copy answers
    $g.Engine.State.ArchiveOf = @{ 'adele.vance@contoso.com' = $TargetArchive }
    $g.McTargetArchive = $null
    if ($Ticks -or $Both -or $Everything) { $null = Get-MbtGuiExportSelection; $g.ExportSelection = Get-MbtGuiExportSelection }
}

function New-MbtGuiScenarioResumedRun {
    <# A job that runs again: its first step reads what the earlier run did, then the steps of the job follow. #>
    $run = New-MbtGuiRun -Task export -Title ('Export ' + [char]0x00B7 + ' adele.vance@contoso.com')
    $run.Resumed = $true
    $t0 = [datetime]::UtcNow.AddSeconds(-6)
    $ev = { param($k, $sec, $f) $null = Add-MbtGuiEvent -Run $run -Event (New-MbtGuiEvt $k $t0.AddSeconds($sec) $f) }
    & $ev 'plan' 0 @{ steps = @(@{ id = 'resume'; title = 'Resume: reading what is already done' }, @{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' }) }
    & $ev 'step' 0.3 @{ id = 'resume'; state = 'running'; msg = 'Looking at what the earlier run already did' }
    return $run
}

function Show-MbtGuiResumeScenario {
    <# The Resume view of a job of the fake list (the state of the job comes from the engine's list, as when Continue is pressed). #>
    param([Parameter(Mandatory)][string]$Task, [Parameter(Mandatory)][string]$Name)
    $g = $script:Gui; $s = $g.S
    $s.Task = $Task; $s.Sel = $Task; $s.Signed = $true; $s.Mailbox = 'adele.vance@contoso.com'; $s.Account = $s.Mailbox
    $entry = @(@(& $g.Engine.Jobs $s.WorkFolder) | Where-Object { $_.Name -eq $Name })[0]
    $s.Resume = @{ Entry = $entry; Info = @(& $g.Engine.JobResume $s.WorkFolder $Name)[0]; Request = $null }
    $s.Step = (Get-MbtGuiScenarioStep $Task 'run') - 1
    Show-MbtGuiPage
}

function Initialize-MbtGuiScenarioMany {
    <# The list of twelve mailboxes, connected as the application, on one page of the task: an import of PST files into the archives, or an export (-Export). #>
    param([Parameter(Mandatory)][string]$Page, [switch]$Export)
    $g = $script:Gui; $s = $g.S
    Initialize-MbtGuiScenarioSignIn
    $s.Task = 'many'; $s.Sel = 'many'; $s.AuthMode = 'app'; $s.MnCsv = 'D:\pst\list.csv'; $s.MnOut = 'D:\Exports'; $s.MnLoc = 'Archive'
    $s.MnWhat = $(if ($Export) { 'export' } else { 'import' }); $s.MnName = $(if ($Export) { 'Paris office - export' } else { 'Paris office - import' })
    $g.Engine.State.ListId = ''
    $s.Step = Get-MbtGuiScenarioStep 'many' $Page
    Read-MbtGuiManyList
}

function Show-MbtGuiManyRunScenario {
    <# The run of the list after some readings of its progress, and held there. #>
    param([int]$Tick, [switch]$Export, [switch]$Stop)
    $g = $script:Gui
    Initialize-MbtGuiScenarioMany -Page 'mnPlan' -Export:$Export
    Start-MbtGuiManyRun
    $g.Run.Started = [datetime]::UtcNow.AddMinutes(-212)
    $g.S.MnRan = $true; $g.S.MnFrom = 0.0
    $g.Engine.State.ListId = $g.Job.Id; $g.Engine.State.ListTick = $Tick - 1; $g.Engine.State.ListStop = [bool]$Stop
    Read-MbtGuiManyProgress
    $g.MnNext = [datetime]::MaxValue
}

function Set-MbtGuiScenario {
    <# Puts the window in a state. Names: Get-MbtGuiScenarioName. #>
    param([Parameter(Mandatory)][string]$Name)
    $g = $script:Gui; $s = $g.S
    $s.WorkFolder = 'D:\MailboxTransfer'
    $script:FakeJobCount = $null
    $script:FakePstExtraFolders = 0
    $g.Engine.State.Archive = 'Known'
    $g.Engine.State.ArchiveOf = @{}
    $g.Engine.State.ExchangeError = ''; $g.Engine.State.ExchangeArchive = 'Known'
    # an Exchange Server read or written by the earlier scenario does not carry over
    $s.SrcKind = 'cloud'; $s.SrcServer = ''; $s.SrcAddress = ''; $s.SrcAccess = 'Impersonation'; $s.SrcAccount = 'windows'; $s.SrcUser = ''; $s.SrcConnected = $false; $s.SrcConnecting = $false; $s.SrcProblem = ''; $s.SrcWho = ''; $s.McDest = 'cloud'
    $g.SrcPassword = $null; $g.SrcPasswordFor = ''
    # what the earlier scenario chose does not carry over: signed in as you, Everything, nothing typed
    $s.AuthMode = 'user'; $s.SelMode = 'all'; $s.ImSelMode = 'all'; $s.McLayout = 'Mirror'; $s.TgtMode = 'new'; $s.TgtMode2 = 'new'; $s.TgtName = ''; $s.TgtName2 = ''; $s.McTarget = ''; $s.McFromKind = ''
    $s.McArchive = @{}; $s.McArchiveText = ''; $s.McArchiveProblem = ''; $s.PrimaryId = ''; $s.ArchiveId = ''; $s.PrimaryIdValue = ''; $s.ArchiveIdValue = ''; $s.EvPlaces = @(); $s.Shared = ''; $s.ImShared = ''
    $g.McTargetArchive = $null
    # a dialog of the earlier scenario does not stay on the page of this one
    Close-MbtGuiDialog
    switch ($Name) {
        'Start' { $s.Step = 1; Show-MbtGuiPage }
        'ManyFromEmpty' { $s.Task = 'many'; $s.Sel = 'many'; $s.AuthMode = 'app'; $s.Step = (Get-MbtGuiScenarioStep 'many' 'mnFrom'); Show-MbtGuiPage }
        'ManyFromProblems' { $g.Engine.State.ListWrong = $true; Initialize-MbtGuiScenarioMany -Page 'mnFrom'; $g.Engine.State.ListWrong = $false }
        'ManyFrom' { Initialize-MbtGuiScenarioMany -Page 'mnFrom' }
        'ManyFromExport' { Initialize-MbtGuiScenarioMany -Page 'mnFrom' -Export }
        'ManyTo' { Initialize-MbtGuiScenarioMany -Page 'mnTo'; Show-MbtGuiPage }
        'ManyToExport' { Initialize-MbtGuiScenarioMany -Page 'mnTo' -Export; Show-MbtGuiPage }
        'ManyPlan' { Initialize-MbtGuiScenarioMany -Page 'mnPlan'; $s.Confirmed = $true; Show-MbtGuiPage }
        'ManyPlanExport' { Initialize-MbtGuiScenarioMany -Page 'mnPlan' -Export }
        'RunMany' { Show-MbtGuiManyRunScenario -Tick 9 }
        'RunManyExport' { Show-MbtGuiManyRunScenario -Tick 9 -Export }
        'DoneManyStopped' { Show-MbtGuiManyRunScenario -Tick 9 -Stop; Complete-MbtGuiManyRun }
        'DoneMany' { Show-MbtGuiManyRunScenario -Tick 60; Complete-MbtGuiManyRun }
        'DoneManyExport' { Show-MbtGuiManyRunScenario -Tick 60 -Export; Complete-MbtGuiManyRun }
        'ResumeMany' { $g.Engine.State.ListId = ''; $s.AuthMode = 'app'; Open-MbtGuiManyResume ([pscustomobject]@{ Batch = 'Paris office - import' }) }
        'StartImport' { $s.Step = 1; $s.Sel = 'import'; Show-MbtGuiPage }
        'StartJobs' { $s.Step = 1; Show-MbtGuiPage }
        'JobDelete' { $s.Step = 1; Show-MbtGuiPage; Show-MbtGuiJobDelete (@(@(& $g.Engine.Jobs $s.WorkFolder) | Where-Object { $_.Name -eq '20261110-0915-mailcopy-9b1c' })[0]) }
        'JobDeleteUnfinished' { $s.Step = 1; Show-MbtGuiPage; Show-MbtGuiJobDelete (@(@(& $g.Engine.Jobs $s.WorkFolder) | Where-Object { $_.Name -eq '20261123-1630-mailcopy-7c1e' })[0]) }
        'ResumeExport' { Show-MbtGuiResumeScenario -Task export -Name '20261122-0912-export-b8f8' }
        'ResumeImport' { Show-MbtGuiResumeScenario -Task import -Name '20261124-2241-import-3fa2' }
        'ResumeCopy' { Show-MbtGuiResumeScenario -Task mailcopy -Name '20261123-1630-mailcopy-7c1e' }
        'RunExportResumed' { Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioResumedRun) }
        'ExportFromSignedOut' { $s.Task = 'export'; $s.Sel = 'export'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); $s.Mailbox = 'adele.vance@contoso.com'; Show-MbtGuiPage }
        'ExportFromCode' { $s.Task = 'export'; $s.Sel = 'export'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); $s.Mailbox = 'adele.vance@contoso.com'; $s.SigningIn = $true; $s.CodeShown = $true; $s.Code = @{ Code = 'ABCD1EFGH'; Url = 'https://microsoft.com/devicelogin'; Until = (Get-Date).Date.AddHours(14).AddMinutes(32) }; Show-MbtGuiPage }
        'ExportFrom' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportTo' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exTo'); Show-MbtGuiPage }
        'ExportPlan' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'RunExport' { Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioRun -Task export) }
        'RunExportPreparing' { Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioPreparingRun) }
        'ExportPlanChecking' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage; $g.PlanRun = New-MbtGuiScenarioPreparingRun; $g.PlanStarted = [datetime]::UtcNow.AddSeconds(-34); $g.PlanShown = ''; Set-MbtGuiPlanState checking }
        'RunImport' { Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioRun -Task import) }
        'RunImportSleep' { Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioRun -Task import -State sleep) }
        'RunImportDecision' { Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioRun -Task import -State decision) }
        'RunImportStopped' { Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioRun -Task import -State stopped) }
        'RunRepair' { Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioRun -Task repair) }
        'DoneExportComplete' { Initialize-MbtGuiScenarioExport -Ticks; $s.OutName = 'adele.pst'; $s.OutFolder = 'D:\Exports\adele'; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export complete) }
        'ExportFromPeriod' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromPeriodOpen' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-10-28'; $s.ArrTo = '2026-11-01'; $s.PeriodOpen = $true; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromPeriodOpenEnd' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2025-07-01'; $s.ArrTo = ''; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromPeriodInvalid' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-04-01'; $s.ArrTo = '2026-03-01'; $s.PeriodOpen = $true; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportPlanPeriod' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'RunExportPeriod' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioRun -Task export -Period) }
        'ExportPeriodReceived' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-10-28'; $s.ArrTo = '2026-11-01'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'DoneExportPeriodArrival' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.OutName = 'adele.pst'; $s.OutFolder = 'D:\Exportsdele'; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export complete -Period -PeriodDate arrival) }
        'DoneExportPeriodMixed' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.OutName = 'adele.pst'; $s.OutFolder = 'D:\Exportsdele'; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export complete -Period -PeriodDate mixed) }
        'DoneExportPeriod' { Initialize-MbtGuiScenarioExport -Ticks; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.OutName = 'adele.pst'; $s.OutFolder = 'D:\Exports\adele'; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export complete -Period) }
        'DoneExportPartial' { Initialize-MbtGuiScenarioExport -Ticks; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export partial) }
        'DoneExportError' { Initialize-MbtGuiScenarioExport -Ticks; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioDone export error) }
        'ImportFrom' { $s.Task = 'import'; $s.Sel = 'import'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imFrom'); $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; Open-MbtGuiSource -Use import }
        'ImportFromManyFolders' { $script:FakePstExtraFolders = 400; $s.Task = 'import'; $s.Sel = 'import'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imFrom'); $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; Open-MbtGuiSource -Use import }
        'ImportTo' { Set-MbtGuiScenario 'ImportFrom'; Initialize-MbtGuiScenarioSignIn; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imTo'); $s.TgtLoc = 'Archive'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiPage }
        'ImportPlan' { Set-MbtGuiScenario 'ImportTo'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imPlan'); Show-MbtGuiPage }
        'DoneImportComplete' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioDone import complete) }
        'DoneImportPartial' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioDone import partial) }
        'DoneImportDecision' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioDone import decision) }
        'DoneImportError' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioDone import error) }
        'RepairFromDamaged' { $script:FakePstState = 'damaged'; $s.Task = 'repair'; $s.Sel = 'repair'; $s.Step = (Get-MbtGuiScenarioStep 'repair' 'rpFrom'); $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; Start-MbtGuiPstCheck }
        'RepairFromClean' { $script:FakePstState = 'clean'; $s.Task = 'repair'; $s.Sel = 'repair'; $s.Step = (Get-MbtGuiScenarioStep 'repair' 'rpFrom'); $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; Start-MbtGuiPstCheck; $script:FakePstState = 'damaged' }
        'RepairTo' { Set-MbtGuiScenario 'RepairFromDamaged'; $s.Step = (Get-MbtGuiScenarioStep 'repair' 'rpTo'); $s.RpDest = 'D:\PST\contoso-archive-2019.repaired.pst'; Show-MbtGuiPage }
        'RepairPlan' { Set-MbtGuiScenario 'RepairFromDamaged'; $s.Step = (Get-MbtGuiScenarioStep 'repair' 'rpPlan'); $s.RpDest = 'D:\PST\contoso-archive-2019.repaired.pst'; Show-MbtGuiPage }
        'DoneRepairErrors' { $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; $s.RpDest = 'D:\PST\contoso-archive-2019.repaired.pst'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioDone repair partial -Reason errors-remain -Count @{ recovered = 1102; partial = 88; lost = 13; levelUsed = 'Rebuild'; before = @{ errors = 61; warnings = 5 }; after = @{ errors = 2; warnings = 0 } }) }
        'RepairFolderFrom' { Initialize-MbtGuiScenarioFolder -Page 'rpFrom' }
        'RepairFolderTo' { Initialize-MbtGuiScenarioFolder -Page 'rpTo' }
        'RepairFolderToCheck' { Initialize-MbtGuiScenarioFolder -Page 'rpTo' -Check }
        'RepairFolderPlan' { Initialize-MbtGuiScenarioFolder -Page 'rpPlan' }
        'RunRepairFolder' { Initialize-MbtGuiScenarioFolder -Page 'rpPlan'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioFolderRun) }
        'DoneCheckFolder' { Initialize-MbtGuiScenarioFolder -Page 'rpPlan' -Check; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioFolderRun -Outcome checked) }
        'DoneRepairFolder' { Initialize-MbtGuiScenarioFolder -Page 'rpPlan'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioFolderRun -Outcome repaired) }
        'DoneRepairFolderClean' { Initialize-MbtGuiScenarioFolder -Page 'rpPlan'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioFolderRun -Outcome clean) }
        'DoneRepair' { $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; $s.RpDest = 'D:\PST\contoso-archive-2019.repaired.pst'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioDone repair complete) }
        'Open' { $s.Task = 'open'; $s.Sel = 'open'; $s.Step = (Get-MbtGuiScenarioStep 'open' 'opFrom'); $s.OpSrc = 'pst'; $s.OpPath = 'D:\PST\archive-2019.pst'; Open-MbtGuiSource -Use open; Open-MbtGuiFirstFolder 'open' }
        'ImportFromChoice' { Set-MbtGuiScenario 'ImportFrom'; $s.ImSelMode = 'ticks'; Set-MbtGuiScenarioTicks 'import' 'o-p1', 'o-bud'; Show-MbtGuiPage }
        'ImportPlanChoice' { Set-MbtGuiScenario 'ImportTo'; $s.ImSelMode = 'ticks'; Set-MbtGuiScenarioTicks 'import' 'o-p1', 'o-bud'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imPlan'); Show-MbtGuiPage }
        'ImportToMore' { Set-MbtGuiScenario 'ImportTo'; $s.ImSrc = 'pst'; $s.TgtLoc = 'Archive'; $s.ImAgain = $true; $s.ImSkipTwins = $true; $s.ImRepair = $false; $s.ImNoLimit = $true; Show-MbtGuiPage }
        'ImportFromDamaged' {
            Set-MbtGuiScenario 'ImportFrom'; $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\damaged-2019.pst'; $s.ImInfo = $null
            Open-MbtGuiSource -Use import
        }
        'ImportPlanDamaged' {
            Set-MbtGuiScenario 'ImportFromDamaged'; Initialize-MbtGuiScenarioSignIn; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported damaged-2019 2026-11-12'
            $s.Step = (Get-MbtGuiScenarioStep 'import' 'imPlan'); Show-MbtGuiPage
            $script:Gui.PlanRun = New-MbtGuiScenarioDone import complete -Count @{ filesToRepair = 1 }
            Show-MbtGuiPage
        }
        'ImportPlanAgain' {
            Set-MbtGuiScenario 'ImportPlan'
            $script:Gui.PlanRun = New-MbtGuiScenarioDone import complete -Count @{ present = 9740; duplicates = 312; filesImportedBefore = 1 }
            Show-MbtGuiPage
        }
        { $_ -in 'DoneImportAgain', 'DoneImportRepaired', 'DoneImportDamaged', 'DoneImportLeftOut', 'DoneImportOneLeftOut', 'DoneImportInUse', 'DoneImportFull', 'DoneImportLimit' } {
            $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'
            $three = [ordered]@{ 'D:\PST\projects.pst' = 'Damaged'; 'D:\PST\2001.pst' = 'OldFormat'; 'D:\PST\2004.pst' = 'OldFormat' }
            Show-MbtGuiRunScenario 'import' $(switch ($Name) {
                    'DoneImportAgain' { New-MbtGuiScenarioDone import complete -Count @{ done = 120; present = 9740; duplicates = 1; filesImportedBefore = 2 } }
                    'DoneImportRepaired' { New-MbtGuiScenarioDone import complete -Count @{ filesRepaired = 1 } }
                    'DoneImportDamaged' { New-MbtGuiScenarioDone import leftout -Reason 'damaged-items' -Count @{ filesRepaired = 2; lost = 1; partial = 4 } }
                    'DoneImportLeftOut' { New-MbtGuiScenarioDone import leftout -Reason 'refused-files' -LeftOut $three -Count @{ duplicates = 312 } }
                    'DoneImportOneLeftOut' { New-MbtGuiScenarioDone import leftout -Reason 'refused-files' -LeftOut ([ordered]@{ 'D:\PST\projects.pst' = 'Damaged' }) }
                    'DoneImportInUse' { New-MbtGuiScenarioDone import partial -Reason 'files-in-use' -LeftOut ([ordered]@{ 'D:\PST\projects.pst' = 'Damaged'; 'D:\PST\mailbox.pst' = 'InUse' }) -Count @{ done = 9860; failed = 0; pending = 0 } }
                    'DoneImportFull' { New-MbtGuiScenarioDone import partial -Reason 'mailbox-full' }
                    default { New-MbtGuiScenarioDone import partial -Reason 'archive-limit' }
                })
        }
        'DoneCopyMailboxLimit' { Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy partial -Reason 'archive-limit') }
        'ResumeImportLimit' { Set-MbtGuiScenario 'ResumeImport'; $s.Resume.Info | Add-Member -NotePropertyName Reason -NotePropertyValue 'archive-limit' -Force; Show-MbtGuiPage }
        'DoneImportRefused' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioDone import refused) }
        'OpenPreview' {
            Set-MbtGuiScenario 'Open'
            $b = Get-MbtGuiBrowser 'open'
            Set-MbtGuiScenarioTicks 'open' 'o-p1', 'o-bud'
            Show-MbtGuiPage
            # let the tree settle (it opens the folder again when its items are realised), then read a message as a person would
            $script:Gui.Window.Content.UpdateLayout(); [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action] { }, [Windows.Threading.DispatcherPriority]::ContextIdle)
            $row = @($b.Rows | Where-Object HasAttachment | Select-Object -First 1)[0]; if (-not $row -and $b.Rows.Count) { $row = $b.Rows[0] }
            if ($row) { $row.IsChecked = $true; Show-MbtGuiMessage $b $row }
        }
        'CopyTo' { Set-MbtGuiScenario 'OpenPreview'; $s.Task = 'copy'; $s.Sel = 'copy'; $s.Step = (Get-MbtGuiScenarioStep 'copy' 'cpTo'); Initialize-MbtGuiCopy; $s.OutFolder = 'D:\PST'; $s.OutName = 'archive-2019-copy.pst'; Show-MbtGuiPage }
        'CopyPlan' { Set-MbtGuiScenario 'CopyTo'; $s.Step = (Get-MbtGuiScenarioStep 'copy' 'cpPlan'); Show-MbtGuiPage }
        'DoneCopy' { $s.OpPath = 'D:\PST\archive-2019.pst'; $s.OutFolder = 'D:\PST'; $s.OutName = 'archive-2019-copy.pst'; Show-MbtGuiRunScenario 'copy' (New-MbtGuiScenarioDone copy complete) }
        'CopyMailboxFrom' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxFromSeveralPlaces' { Initialize-MbtGuiScenarioExport -Ticks; $s.Task = 'mailcopy'; $s.Sel = 'mailcopy'; $s.AuthMode = 'app'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxTo' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToApplication' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToSame' { Initialize-MbtGuiScenarioCopy -Ticks; $s.McTarget = $s.Mailbox; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToArchive' { Initialize-MbtGuiScenarioCopy -Ticks -Archive; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxPlan' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage }
        'CopyMailboxPlanTicked' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; $s.Confirmed = $true; $s.ConfirmKey = (Get-MbtGuiPlanKey); Show-MbtGuiPage }
        'CopyMailboxPlanChecking' { Initialize-MbtGuiScenarioCopy -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; $g.PlanRun = New-MbtGuiScenarioPreparingRun; $g.PlanStarted = [datetime]::UtcNow.AddSeconds(-34); $g.PlanShown = ''; Set-MbtGuiPlanState checking; Show-MbtGuiPage }
        'RunCopyMailboxReading' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioRun -Task mailcopy -State reading) }
        'RunCopyMailbox' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioRun -Task mailcopy) }
        'DoneCopyMailbox' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy complete) }
        'DoneCopyMailboxPartial' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy partial) }
        'DoneCopyMailboxError' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy error) }
        'DoneCopyMailboxDecision' { Initialize-MbtGuiScenarioCopy -Ticks; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy decision) }
        'ExportPlanShared' { Initialize-MbtGuiScenarioExport -Ticks; $s.Shared = 'projects@contoso.com'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'Setup' { $s.Step = 0; Show-MbtGuiPage }
        'SetupExpert' { $s.Step = 0; $s.PrimaryId = '{1A2B3C03-5E7F-4A1B-9C2D-3E4F5A6B7C8D}'; $s.PrimaryIdValue = 'MBX:1a2b3c03-5e7f-4a1b-9c2d-3e4f5a6b7c8d@contoso.onmicrosoft.com'; Show-MbtGuiPage; Expand-MbtGuiScenarioFold 'Expert'; $script:Gui.C.PageScroll.ScrollToEnd() }
        'SetupExpertInvalid' { $s.Step = 0; $s.PrimaryId = '1a2b3c03-5e7f-4a1b-9c2d-3e4f5a6b7c8d'; $s.PrimaryIdValue = 'MBX:1a2b3c03-5e7f-4a1b-9c2d-3e4f5a6b7c8d@contoso.onmicrosoft.com'; $s.ArchiveId = 'archive of adele'; Show-MbtGuiPage; Expand-MbtGuiScenarioFold 'Expert'; $script:Gui.C.PageScroll.ScrollToEnd() }
        'StartApplication' { $s.Step = 1; $s.AuthMode = 'app'; $s.Sel = 'mailcopy'; Show-MbtGuiPage }
        'StartJobsMe' { $s.Step = 1; $s.Sel = 'import'; $s.Mailbox = 'adele.vance@contoso.com'; $s.Account = $s.Mailbox; Show-MbtGuiPage }
        'StartMeNoName' { $s.Step = 1; $s.Mailbox = ''; $s.Account = ''; $s.Sel = 'import'; Show-MbtGuiPage }
        'ExportFromOtherMailboxApp' { Initialize-MbtGuiScenarioExport -Ticks -Shared projects@contoso.com -Application; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromOtherMailboxArchiveUnknown' { Initialize-MbtGuiScenarioExport -Ticks -Shared projects@contoso.com -Application -Archive Unknown; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromOtherMailboxDelegated' { Initialize-MbtGuiScenarioExport -Ticks -Shared projects@contoso.com; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromEverything' { Initialize-MbtGuiScenarioExport; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromDeletedItems' {
            Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage
            Set-MbtGuiRecoverable $true
            $browser = Get-MbtGuiBrowser 'export'
            $nodes = @($browser.Roots[0].Descendants())
            ($nodes | Where-Object { $_.Id -eq 'inbox' }).IsExpanded = $false
            ($nodes | Where-Object { $_.Id -eq 'rec' }).IsExpanded = $true
            $deletions = $nodes | Where-Object { $_.Id -eq 'rec-del' }
            $browser.C.FolderTree.UpdateLayout()   # the tree draws the folders just opened: only a drawn folder can be selected
            $deletions.IsSelected = $true
            Open-MbtGuiFolder $deletions
            $browser.C.MessageList.SelectedIndex = 0
        }
        'ExportFromEverythingTicksIgnored' { Initialize-MbtGuiScenarioExport -Ticks -Everything; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage; Update-MbtGuiBrowseTrays }
        'ExportFromEverythingNoPlace' { Initialize-MbtGuiScenarioExport -Kinds None; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromEverythingArchive' { Initialize-MbtGuiScenarioExport -Kinds Archive; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportPlanEverything' { Initialize-MbtGuiScenarioExport; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'ImportFromTicks' { Set-MbtGuiScenario 'ImportFrom'; $s.ImSelMode = 'ticks'; Set-MbtGuiScenarioTicks 'import' 'o-p1', 'o-bud'; Show-MbtGuiPage }
        'ExportFromExchangeServerConnect' { Initialize-MbtGuiScenarioExchangeSource -Disconnected; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage; Scroll-MbtGuiScenarioLeftColumn }
        'ExportFromExchangeServer' { Initialize-MbtGuiScenarioExchangeSource -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromExchangeServerEverything' { Initialize-MbtGuiScenarioExchangeSource; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromExchangeServerOtherAccount' { Initialize-MbtGuiScenarioExchangeSource -Disconnected -Other; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromExchangeServerConnecting' { Initialize-MbtGuiScenarioExchangeSource -Disconnected; $s.SrcConnecting = $true; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromExchangeServerFailed' { Initialize-MbtGuiScenarioExchangeSource -Disconnected; $s.SrcProblem = 'Exchange Server https://mail.contoso.com/EWS/Exchange.asmx: CONTOSO\svc-mailboxtransfer may not impersonate alex.wilber@contoso.com: give it the ApplicationImpersonation role with a management scope that holds this mailbox, or use -SourceAccess FullAccess.'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromExchangeServerNoArchive' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Archive None; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportPlanExchangeServer' { Initialize-MbtGuiScenarioExchangeSource -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'CopyMailboxFromExchangeServer' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Copy; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxToFromExchangeServer' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Copy -CloudTarget; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToFromExchangeServerSignedOut' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Copy -CloudTarget -SignedOut; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToExchangeServer' { Initialize-MbtGuiScenarioCopy -Ticks; $s.McDest = 'onprem'; $s.WinAccount = 'CONTOSO\svc-mailboxtransfer'; $s.ExServer = 'mail.contoso.com'; $s.ExAddress = 'alex.wilber@contoso.com'; $s.ExAccess = 'Impersonation'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxPlanExchangeServer' { Set-MbtGuiScenario 'CopyMailboxToFromExchangeServer'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; $s.Confirmed = $true; $s.ConfirmKey = (Get-MbtGuiPlanKey); Show-MbtGuiPage }
        'CopyMailboxFromMicrosoft365Me' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Copy; $s.AuthMode = 'user'; $s.AppThumb = ''; $s.SrcKind = 'cloud'; Clear-MbtGuiSourceBrowse; $s.Signed = $false; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxToExchangeServerMe' { Initialize-MbtGuiScenarioExchangeSource -Ticks -Copy; $s.AuthMode = 'user'; $s.AppThumb = ''; $s.McDest = 'onprem'; $s.WinAccount = 'CONTOSO\svc-mailboxtransfer'; $s.ExServer = 'mail2.contoso.com'; $s.ExAddress = 'adele.vance@contoso.com'; $s.ExAccess = 'Impersonation'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxPlanExchangeServerMe' { Set-MbtGuiScenario 'CopyMailboxToExchangeServerMe'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; $s.Confirmed = $true; $s.ConfirmKey = (Get-MbtGuiPlanKey); Show-MbtGuiPage }
        'ResumeExportExchangeServer' { Show-MbtGuiResumeScenario -Task export -Name '20261122-0912-export-b8f8'; $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.SrcAccount = 'other'; $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'; Show-MbtGuiPage }
        'ImportToExchangeServer' { Set-MbtGuiScenario 'ImportFrom'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imTo'); $s.ImDest = 'onprem'; $s.WinAccount = 'CONTOSO\svc-mailboxtransfer'; $s.ExServer = 'mail.contoso.com'; $s.ExAddress = 'alex.wilber@contoso.com'; $s.ExAccess = 'Impersonation'; $s.TgtLoc = 'Primary'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiPage }
        'ImportToMe' { Set-MbtGuiScenario 'ImportFrom'; Initialize-MbtGuiScenarioSignIn; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imTo'); $s.TgtLoc = 'Archive'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiPage }
        'CopyMailboxFromBoth' { Initialize-MbtGuiScenarioCopy -Both; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxToBoth' { Initialize-MbtGuiScenarioCopy -Both; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothReading' { Initialize-MbtGuiScenarioCopy -Both; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); $g.McTargetArchive = @{ Key = 'adele.vance@contoso.com'; State = 'Reading'; Id = ''; Detail = '' }; Show-MbtGuiPage }
        'CopyMailboxToBothNoArchive' { Initialize-MbtGuiScenarioCopy -Both -TargetArchive None; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothArchiveUnknown' { Initialize-MbtGuiScenarioCopy -Both -TargetArchive Unknown; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothArchiveId' { Initialize-MbtGuiScenarioCopy -Both -TargetArchive Unknown; $s.McArchive['adele.vance@contoso.com'] = 'MBX:1a2b3c04-5e7f-4a1b-9c2d-3e4f5a6b7c8d@contoso.onmicrosoft.com'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothPrimary' { Initialize-MbtGuiScenarioCopy -Both; $s.McLayout = 'Primary'; $s.TgtMode2 = 'same'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothArchive' { Initialize-MbtGuiScenarioCopy -Both; $s.McLayout = 'Archive'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToBothSame' { Initialize-MbtGuiScenarioCopy -Both; $s.McTarget = $s.Mailbox; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToOneNoArchive' { Initialize-MbtGuiScenarioCopy -Ticks -Archive -TargetArchive None; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxToOneArchiveUnknown' { Initialize-MbtGuiScenarioCopy -Ticks -Archive -TargetArchive Unknown; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcTo'); Show-MbtGuiPage }
        'CopyMailboxPlanBoth' { Initialize-MbtGuiScenarioCopy -Both -Everything; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; $s.Confirmed = $true; $s.ConfirmKey = (Get-MbtGuiPlanKey); Show-MbtGuiPage }
        'CopyMailboxPlanBothTicks' { Initialize-MbtGuiScenarioCopy -Both; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage }
        'RunCopyMailboxBoth' { Initialize-MbtGuiScenarioCopy -Both -Everything; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioRun -Task mailcopy -Both) }
        'DoneCopyMailboxBoth' { Initialize-MbtGuiScenarioCopy -Both -Everything; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy complete -Both) }
        'DoneCopyMailboxBothPartial' { Initialize-MbtGuiScenarioCopy -Both -Everything; Show-MbtGuiRunScenario 'mailcopy' (New-MbtGuiScenarioDone mailcopy partial -Both) }
        'SetupApplication' { $s.Step = 0; $s.AuthMode = 'app'; $s.AppThumb = '5D41402ABC4B2A76B9719D911017C59228F3D1AE'; Show-MbtGuiPage }
        'TaskWhat' { $s.Step = 1; $s.Sel = 'export'; $s.AuthMode = 'app'; Show-MbtGuiPage }
        'ExportToMore' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exTo'); Show-MbtGuiPage; Expand-MbtGuiScenarioFold 'More options' }
        'ExportPlanExpert' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage; Expand-MbtGuiScenarioFold 'Expert mode'; $script:Gui.C.PageScroll.ScrollToEnd() }
        'ImportPlanTicked' { Set-MbtGuiScenario 'ImportPlan'; $s.Confirmed = $true; $s.ConfirmKey = (Get-MbtGuiPlanKey); Show-MbtGuiPage }
        'ImportPlanChanged' { Set-MbtGuiScenario 'ImportPlanTicked'; $s.Mailbox = 'Adele.Vance@Contoso.com'; Show-MbtGuiPage; $s.TgtName = 'Imported archive-2019 2026-11-13'; Show-MbtGuiPage }
        'StartOneJob' { $script:FakeJobCount = 1; $s.Step = 1; Show-MbtGuiPage }
        'StartNoJob' { $script:FakeJobCount = 0; $s.Step = 1; Show-MbtGuiPage }
        'ExportFromOneLocation' { Initialize-MbtGuiScenarioExport -Kinds Primary -OneFolder; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromNoLocation' { Initialize-MbtGuiScenarioExport -Kinds None; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromArchiveUnknown' { Initialize-MbtGuiScenarioExport -Ticks -Archive Unknown; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromArchiveIdInvalid' { Initialize-MbtGuiScenarioExport -Ticks -Archive Unknown; $s.ArchiveText = 'not-a-guid'; $s.ArchiveProblem = 'This is not a mailbox id. Type the guid, or MBX:<guid>@<tenant>.'; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportFromNoArchive' { Initialize-MbtGuiScenarioExport -Ticks -Archive None; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'CopyMailboxFromArchiveUnknown' { Initialize-MbtGuiScenarioExport -Ticks -Archive Unknown; $s.Task = 'mailcopy'; $s.Sel = 'mailcopy'; $s.AuthMode = 'app'; $s.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'exFrom'); Show-MbtGuiPage }
        'ExportFromOneMessage' { Initialize-MbtGuiScenarioExport -OneMessage; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exFrom'); Show-MbtGuiPage }
        'ExportPlanFailed' { Initialize-MbtGuiScenarioExport -Ticks; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage; Set-MbtGuiPlanState error '**The plan cannot be used.** Microsoft did not answer correctly (a temporary problem). Press Check again.' }
        'ExportPlanOneFolder' { Initialize-MbtGuiScenarioExport -OneFolder; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'ExportPlanOneMessage' { Initialize-MbtGuiScenarioExport -OneMessage; $s.Step = (Get-MbtGuiScenarioStep 'export' 'exPlan'); Show-MbtGuiPage }
        'ImportToOneLocation' { Set-MbtGuiScenario 'ImportFrom'; Initialize-MbtGuiScenarioSignIn -Kinds Primary; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imTo'); $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiPage }
        'ImportPlanOneFolder' { Set-MbtGuiScenario 'ImportTo'; $s.ImSelMode = 'ticks'; Set-MbtGuiScenarioTicks 'import' 'o-p1'; $s.Step = (Get-MbtGuiScenarioStep 'import' 'imPlan'); Show-MbtGuiPage }
        'RepairFromOneFinding' { $script:FakePstState = 'one'; $s.Task = 'repair'; $s.Sel = 'repair'; $s.Step = (Get-MbtGuiScenarioStep 'repair' 'rpFrom'); $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; Start-MbtGuiPstCheck; $script:FakePstState = 'damaged' }
        'CopyPlanOneFolder' { Set-MbtGuiScenario 'Open'; Set-MbtGuiScenarioTicks 'open' 'o-p1'; $s.Task = 'copy'; $s.Sel = 'copy'; $s.Step = (Get-MbtGuiScenarioStep 'copy' 'cpPlan'); Initialize-MbtGuiCopy; $s.OutFolder = 'D:\PST'; $s.OutName = 'archive-2019-copy.pst'; Show-MbtGuiPage }
        'RunOneStep' { Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioOneRun -Task export) }
        'DoneExportOneStep' { Initialize-MbtGuiScenarioExport -OneFolder; Show-MbtGuiRunScenario 'export' (New-MbtGuiScenarioOneRun -Task export -Outcome complete) }
        'DoneImportOneRefused' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioOneRun -Task import -Outcome refused -Item refused) }
        'DoneImportOneDecision' { $s.ImSrc = 'pst'; $s.ImPath = 'D:\PST\archive-2019.pst'; $s.TgtLoc = 'Archive'; $s.TgtMode = 'new'; $s.TgtName = 'Imported archive-2019 2026-11-12'; Show-MbtGuiRunScenario 'import' (New-MbtGuiScenarioOneRun -Task import -Outcome decision) }
        'DoneRepairOneIncomplete' { $s.RpPath = 'D:\PST\contoso-archive-2019.pst'; $s.RpDest = 'D:\PST\contoso-archive-2019.repaired.pst'; Show-MbtGuiRunScenario 'repair' (New-MbtGuiScenarioOneRun -Task repair -Outcome complete -Item partial) }
        'DoneCopyOneRefused' { $s.OpPath = 'D:\PST\archive-2019.pst'; $s.OutFolder = 'D:\PST'; $s.OutName = 'archive-2019-copy.pst'; Show-MbtGuiRunScenario 'copy' (New-MbtGuiScenarioOneRun -Task copy -Outcome refused -Item refused) }
        default { throw "Unknown scenario '$Name'. Known: $((Get-MbtGuiScenarioName) -join ', '), $((Get-MbtGuiEdgeScenarioName) -join ', ')." }
    }
    if ($Name -in 'ImportFrom') { Open-MbtGuiFirstFolder 'import' }
    if ($Name -in 'ImportTo', 'ImportPlan') { }
}

function Scroll-MbtGuiScenarioLeftColumn {
    <# The left column of a page with two columns is scrolled to its end (the picture of the Connect button of the Exchange Server). #>
    $script:Gui.Window.Content.UpdateLayout()
    $find = $null
    $find = {
        param($node)
        if ($node -is [Windows.Controls.ScrollViewer] -and $node.ScrollableHeight -gt 0 -and $node -ne $script:Gui.C.PageScroll) { $node.ScrollToEnd(); return $true }
        for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($node); $i++) { if (& $find ([Windows.Media.VisualTreeHelper]::GetChild($node, $i))) { return $true } }
        return $false
    }
    $null = & $find $script:Gui.C.Page
    $script:Gui.Window.Content.UpdateLayout()
}

function Get-MbtGuiScenarioStep {
    <# The index of a page in the flow of a task. #>
    param([string]$Task, [string]$Screen)
    return $script:Flows[$Task].IndexOf($Screen)
}

function Expand-MbtGuiScenarioFold {
    <# Opens the fold ("More options", "Expert mode") whose header starts with the text, in the page that is shown. #>
    param([string]$Summary)
    $find = $null
    $find = {
        param($node)
        if ($node -is [Windows.Controls.Expander] -and $node.Header -is [Windows.Controls.TextBlock] -and $node.Header.Text -like "$Summary*") { $node.IsExpanded = $true }
        foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($node)) { if ($c -is [Windows.DependencyObject]) { & $find $c } }
    }
    & $find $script:Gui.C.Page.Content
    $script:Gui.Window.Content.UpdateLayout()
}

function Set-MbtGuiScenarioTicks {
    <# Ticks folders of a browser by node id (a whole folder, with what is below it). #>
    param([string]$Use, [string[]]$Ids)
    $b = Get-MbtGuiBrowser $Use
    foreach ($r in $b.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -in $Ids) { $n.Check = $true } } }
    Update-MbtGuiTray $b
}

function Open-MbtGuiFirstFolder {
    param([string]$Use)
    $b = Get-MbtGuiBrowser $Use
    foreach ($r in $b.Roots) { foreach ($n in $r.Descendants()) { if ($n.Id -eq 'o-in') { $n.IsSelected = $true; Open-MbtGuiFolder $n; return } } }
}

function Initialize-MbtGuiScenarioSignIn {
    <# Signed in, the locations (-Kinds: only these kinds), the quota of the archive. #>
    param([string[]]$Kinds)
    $g = $script:Gui; $s = $g.S
    $s.Mailbox = 'adele.vance@contoso.com'; $s.Signed = $true; $s.Account = $s.Mailbox
    $s.Token = [pscustomobject]@{ Access = 'Delegated (you, with your rights)'; CanReadMail = $true; Missing = @() }
    & $g.Engine.Locations $s.Mailbox '' { param($l) $s.Locations = @($l | Where-Object { -not $Kinds -or $_.Kind -in $Kinds } | ForEach-Object { if ($_.Kind -eq 'Archive') { $_ | Add-Member Quota ([long](110GB)) -PassThru | Add-Member Used ([long](35.3GB)) -PassThru } else { $_ } }) } { }
}

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAol+D+B3FF1ED1
# mCA6VHV4kH+zXx0gk2M/Ni5i7bj8r6CCDW8wggZyMIIEWqADAgECAghkM1HTxzif
# CDANBgkqhkiG9w0BAQsFADB8MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMx
# EDAOBgNVBAcMB0hvdXN0b24xGDAWBgNVBAoMD1NTTCBDb3Jwb3JhdGlvbjExMC8G
# A1UEAwwoU1NMLmNvbSBSb290IENlcnRpZmljYXRpb24gQXV0aG9yaXR5IFJTQTAe
# Fw0xNjA2MjQyMDQ0MzBaFw0zMTA2MjQyMDQ0MzBaMHgxCzAJBgNVBAYTAlVTMQ4w
# DAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENv
# cnAxNDAyBgNVBAMMK1NTTC5jb20gQ29kZSBTaWduaW5nIEludGVybWVkaWF0ZSBD
# QSBSU0EgUjEwggIiMA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQCfgxNzqrDG
# bSHL24t6h3TQcdyOl3Ka5LuINLTdgAPGL0WkdJq/Hg9Q6p5tePOf+lEmqT2d0bKU
# Vz77OYkbkStW72fL5gvjDjmMxjX0jD3dJekBrBdCfVgWQNz51ShEHZVkMGE6ZPKX
# 13NMfXsjAm3zdetVPW+qLcSvvnSsXf5qtvzqXHnpD0OctVIFD+8+sbGP0EmtpuNC
# GVQ/8y8Ooct8/hP5IznaJRy4PgBKOm8yMDdkHseudQfYVdIYyQ6KvKNc8HwKp4WB
# wg6vj5lc02AlvINaaRwlE81y9eucgJvcLGfE3ckJmNVz68Qho+Uyjj4vUpjGYDdk
# jLJvSlRyGMwnh/rNdaJjIUy1PWT9K6abVa8mTGC0uVz+q0O9rdATZlAfC9KJpv/X
# gAbxwxECMzNhF/dWH44vO2jnFfF3VkopngPawismYTJboFblSSmNNqf1x1KiVgMg
# Lzh4gL32Bq5BNMuURb2bx4kYHwu6/6muakCZE93vUN8BuvIE1tAx3zQ4XldbyDge
# VtSsSKbt//m4wTvtwiS+RGCnd83VPZhZtEPqqmB9zcLlL/Hr9dQg1Zc0bl0EawUR
# 0tOSjAknRO1PNTFGfnQZBWLsiePqI3CY5NEv1IoTGEaTZeVYc9NMPSd6Ij/D+KNV
# t/nmh4LsRR7Fbjp8sU65q2j3m2PVkUG8qQIDAQABo4H7MIH4MA8GA1UdEwEB/wQF
# MAMBAf8wHwYDVR0jBBgwFoAU3QQJB6L1en1SUxKSle44gCUNplkwMAYIKwYBBQUH
# AQEEJDAiMCAGCCsGAQUFBzABhhRodHRwOi8vb2NzcHMuc3NsLmNvbTARBgNVHSAE
# CjAIMAYGBFUdIAAwEwYDVR0lBAwwCgYIKwYBBQUHAwMwOwYDVR0fBDQwMjAwoC6g
# LIYqaHR0cDovL2NybHMuc3NsLmNvbS9zc2wuY29tLXJzYS1Sb290Q0EuY3JsMB0G
# A1UdDgQWBBRUwv4QlQCTzWr158DX2bJLuI8M4zAOBgNVHQ8BAf8EBAMCAYYwDQYJ
# KoZIhvcNAQELBQADggIBAPUPJodwr5miyvXWyfCNZj05gtOII9iCv49UhCe204MH
# 154niU2EjlTRIO5gQ9tXQjzHsJX2vszqoz2OTwbGK1mGf+tzG8rlQCbgPW/M9r1x
# xs19DiBAOdYF0q+UCL9/wlG3K7V7gyHwY9rlnOFpLnUdTsthHvWlM98CnRXZ7WmT
# V7pGRS6AvGW+5xI+3kf/kJwQrfZWsqTU+tb8LryXIbN2g9KR+gZQ0bGAKID+260P
# Z+34fdzZcFt6umi1s0pmF4/n8OdX3Wn+vF7h1YyfE7uVmhX7eSuF1W0+Z0duGwdc
# +1RFDxYRLhHDsLy1bhwzV5Qe/kI0Ro4xUE7bM1eV+jjk5hLbq1guRbfZIsr0WkdJ
# LCjoT4xCPGRo6eZDrBmRqccTgl/8cQo3t51Qezxd96JSgjXktefTCm9r/o35pNfV
# HUvnfWII+NnXrJlJ27WEQRQu9i5gl1NLmv7xiHp0up516eDap8nMLDt7TAp4z5T3
# NmC2gzyKVMtODWgqlBF1JhTqIDfM63kXdlV4cW3iSTgzN9vkbFnHI2LmvM4uVEv9
# XgMqyN0eS3FE0HU+MWJliymm7STheh2ENH+kF3y0rH0/NVjLw78a3Z9UVm1F5VPz
# iIorMaPKPlDRADTsJwjDZ8Zc6Gi/zy4WZbg8Zv87spWrmo2dzJTw7XhQf+xkR6Od
# MIIG9TCCBN2gAwIBAgIQBof4ljXihJpmCqqt2mhAWzANBgkqhkiG9w0BAQsFADB4
# MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMxEDAOBgNVBAcMB0hvdXN0b24x
# ETAPBgNVBAoMCFNTTCBDb3JwMTQwMgYDVQQDDCtTU0wuY29tIENvZGUgU2lnbmlu
# ZyBJbnRlcm1lZGlhdGUgQ0EgUlNBIFIxMB4XDTI2MTAxMzAyNDgwMloXDTI3MTAx
# MzAyNDgwMlowXDELMAkGA1UEBhMCRlIxGzAZBgNVBAcMEkNoYW50ZWxvdXAtRW4t
# QnJpZTEXMBUGA1UECgwOTmljb2xhcyBGYWJlcnQxFzAVBgNVBAMMDk5pY29sYXMg
# RmFiZXJ0MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAsg6CT0mFQ4jB
# V2plIS4uWFSoVqRHd82Y7XYZ4CUTe/7nPBRUlXXdKTZMMHzGgiG8dEXNE8K1Xe90
# Dgl/FnorzAFlrNWSwf6t27UAUw9xkqtRDVVpVgpixpWkAwjcQeLG+YMqBkGbFi35
# TGvS23lPFWvLp4DxARrv15MtZ/NjNTCAAGUlMP2hFVBknEmrnYjEGyeJ93sl20RS
# WXQQLNqlenBdkGCrQW4XjHtRjJAEqAC68hN6nWevopSQ8CLUV7A1RFfHFarDrzrL
# zr0/NjIdSyIfM9hShln31NDrktB6Ups2XIyrtPDNB7fjkW4jpLlOqQGfYKsU9ErE
# 4SnFsh0yOOjitegyh1RvZ9wH++3DF4CmJfTli5l/gEIm8xCCryxI+K5EogW3wu1y
# u8NT2hcvHjdh7OpRyPyFAuLZ8MfX7kPAJpnuCeOuktzY/20eVD8bDglj+4zgqzsn
# cR/t6T/7w1/HxpRyrVoKvEyRx+mphYh5jMdEa0BjxOL0vAJpdGZSfXGmPm/yPqRn
# 5STTkMtzkVQXPbcvgKM0luzFcQKPHk3qdHLEXa8gf93ktYDbLE5Wd2UHrXz3SZxN
# URHPdIXCr1qgrqQve7041kMpzrkDI5DnG2lvRG4108gp02bHG0muKyZlDdCOra7h
# Zonu2nO79sFallruzzNi0o994PoWksUCAwEAAaOCAZUwggGRMAwGA1UdEwEB/wQC
# MAAwHwYDVR0jBBgwFoAUVML+EJUAk81q9efA19myS7iPDOMwegYIKwYBBQUHAQEE
# bjBsMEgGCCsGAQUFBzAChjxodHRwOi8vY2VydC5zc2wuY29tL1NTTGNvbS1TdWJD
# QS1Db2RlU2lnbmluZy1SU0EtNDA5Ni1SMS5jZXIwIAYIKwYBBQUHMAGGFGh0dHA6
# Ly9vY3Nwcy5zc2wuY29tMFEGA1UdIARKMEgwCAYGZ4EMAQQBMDwGDCsGAQQBgqkw
# AQMDATAsMCoGCCsGAQUFBwIBFh5odHRwczovL3d3dy5zc2wuY29tL3JlcG9zaXRv
# cnkwEwYDVR0lBAwwCgYIKwYBBQUHAwMwTQYDVR0fBEYwRDBCoECgPoY8aHR0cDov
# L2NybHMuc3NsLmNvbS9TU0xjb20tU3ViQ0EtQ29kZVNpZ25pbmctUlNBLTQwOTYt
# UjEuY3JsMB0GA1UdDgQWBBRoUx3630l9wA1fUpkKkw2GUIxl/jAOBgNVHQ8BAf8E
# BAMCB4AwDQYJKoZIhvcNAQELBQADggIBAE3oj6cNuwlDToi1BwjgsA5djfRN4DIi
# BYDFZIRYaIRe/rEdnItz3aqQQdFuwXnJA/MQEmi2WAGek8GeZF+R41s8FbcDxBUE
# BoSt98TuBE+0xgxQWDiPhhXaX1Aw9V0GF4ZnlfCSw1eu2KiASaKn7Bo0PLbEAXff
# vftRXof/kyqtw8iID6I4Rhrf5DI3WVZQodakUUmWnbnziWvEZOWbNOfzwP+7BwEt
# 7jQANfbmEfb4p75rfy5dQVwniTDSvdo6xkrbe1Cr93GS7cJta18IG5CoIVUmdK+s
# W38B1sLuy8Mi0MstMXV3004yaRuzLdNaAM0f9WAFerxemiQC0kdmA44/lWV3lVkM
# WJSwkHBkkSg8Eh0hxcGzTH2xmtDhLJHNNLRwkI9u2Ur+HbLCt50oBgSV8BcCs/1i
# qi884iC/yuX+HIv9YgTUNZ8c4lLaq4VuliJpXLu2buHIsTkO0v0+5oCM91zjTVZm
# ULeH38N0Vr83psiJVuBSxQyt5nRVrpYz7FACq5gtXELkyViq/rGOlJKaRrgQ6WWq
# eoIXqKhVFAdP/jAEm2M8ezoVYsUgPyKY2OcuecV9coulAcxUIUydx6qYiOfsGj5u
# Dy7l4aYjvB771wkUMzUQwxzcDYXJtMMTaWRe6n9EemR67jc73u5CJyFg3PfA5WR1
# wZislcdCZuS6MYIX/jCCF/oCAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAKY0AUZ4wo
# RXK9YZAAoc23Y2Q2pSl4z3sImF7ZiSEFOjANBgkqhkiG9w0BAQEFAASCAgCMPMU+
# DsvahuDk+GfcFxwIrR4iddcasIvsIsujv1xjme9ZrFOOFz3JRPJ0Ae61YOowZsFR
# BJkphceh02DVEkYxnEiEUnAdFzw0rzUCVJ6M7kpGzyP2QbeFotKn7jjTcxOCrRT4
# wTAMAQ/78oz7C1bUgRgNtwiB8+ZV4JVqw3z0lcuT/Y8azh1w2z6VOHgrRMCBTGIX
# rsMeQCmUTJbvCm2b51eNH5BSw8COVPJ1R3u3EmzoK2zYz2YdvMR02cMqJ1l7asJv
# zDXnE9qmEPsVubPSj0CY60p8ZqBZZn+VLG0PIYUQuveE1gw3LwPi8xTF6c0jrltk
# lXkZ2oG143pMQpbICjhiloDsiSZtRFsJmScZFpTZsdwNhUjr7ckwhYAURodk4mRD
# uHXFDNYfB14Tme2/caNJ/acUiNM70SetqXGXCnoaSzalKOkVY4Ln49AHPSXxo4SU
# Kq7n+/Ofs2G8QgDouk1E/V5vBkvM5mWknk4+oAxUncQ0Bf4nZl1M0LcaGH1GQxUC
# +4w8FxhmO5lgAsAg/7cceo2FwsxmlTWxorwJbXejNotoxGXKj4w3cegajyQUQlVq
# zVtEGX/hWfhECZ0YqfX7AC32IY20Ydu0xNyoBuTnpwCcXJcVlUSr5mcDjMFynfEP
# QEAY5z9+0OKEn32/Jdbw22Mf0VKliosWtT9IM6GCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgPHsr629/5QHvbZ5s7LT5lNb52QSckwVwdL8+brRutWwCCB7hxn7yAtWb
# GA8yMDI2MTIyOTA4MjkwNVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
# GAGEcrhc2o7jMA0GCSqGSIb3DQEBCwUAMHIxCzAJBgNVBAYTAlVTMQ4wDAYDVQQI
# DAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENvcnAxLjAs
# BgNVBAMMJVNTTC5jb20gVGltZXN0YW1waW5nIElzc3VpbmcgUlNBIENBIDIwHhcN
# MjYwNjEyMTcyMjQ2WhcNMzYwNjA5MTcyMjQ1WjBuMQswCQYDVQQGEwJVUzEOMAwG
# A1UECAwFVGV4YXMxEDAOBgNVBAcMB0hvdXN0b24xETAPBgNVBAoMCFNTTCBDb3Jw
# MSowKAYDVQQDDCFTU0wuY29tIFRpbWVzdGFtcGluZyBVbml0IDIwMjYgRTEwWTAT
# BgcqhkjOPQIBBggqhkjOPQMBBwNCAAToJYu4ZhMuSJI48ws2yQ4G2FewiFFIDjp9
# 45DC9ItwNo2Hq/FTMEoTHUp0UFEWzs4eucf8rRUDoxsNAgWlSDQ9o4IBUjCCAU4w
# HwYDVR0jBBgwFoAUcJplwUOAo/zpsWSJbvEwnAkhyXwwTQYIKwYBBQUHAQEEQTA/
# MD0GCCsGAQUFBzAChjFodHRwOi8vY2VydC5zc2wuY29tL1NTTC5jb20tdGltZVN0
# YW1waW5nLUktUjIuY2VyMFEGA1UdIARKMEgwPAYMKwYBBAGCqTABAwYBMCwwKgYI
# KwYBBQUHAgEWHmh0dHBzOi8vd3d3LnNzbC5jb20vcmVwb3NpdG9yeTAIBgZngQwB
# BAIwFgYDVR0lAQH/BAwwCgYIKwYBBQUHAwgwQgYDVR0fBDswOTA3oDWgM4YxaHR0
# cDovL2NybHMuc3NsLmNvbS9TU0wuY29tLXRpbWVTdGFtcGluZy1JLVIyLmNybDAd
# BgNVHQ4EFgQUJ6wDVrooaroXO4M9QH95qCTswzwwDgYDVR0PAQH/BAQDAgeAMA0G
# CSqGSIb3DQEBCwUAA4ICAQBPdm7O/AOewhlNcGf6GOa4FeDMHXZ9tjFP25h7pm+G
# +ltlYpzINCBpwROQ/DyTrJ6qdgJjIVnTreUw8SoCEAPacwbrXhmHs+0db0Nap+yC
# K/Fs9gF4363tTGCRhPd7GltYx08SoG1ZXIc68twq8zGAlZ8mMA3BWTBUN+TL+Ptx
# /bz6KKY3w8pztL+7z8t6dFGdXZbZh+dxGeTP0J+zmdEPNpmC6IeuunYbHCCc1BIf
# gYGMc6Xc/MuydVsahkqLhkSOBe6mziYYY4rv4YHYcCVCf45L3jhweqWQfSASW3ZZ
# 7OgI1GkQumH2prG4GeNISpdZZ+ATrIYHA7S7Eo2qlZVMeYDCvpK8E+h/G5tci4Sf
# 2K9HgIs64DFRKsnjVkGD+qobSgmMXoaREpvGrtzJZKQRlgmGYoKDYeDl9cdqA7GL
# Buafkk9nW+FYKtuTe/91PHaC9Mrn56sLkf3+tNyWNQjvvrJ3at+GN+Sm/ICxu1ez
# gPueufDyL3Civn5921FIkFXGrMubKQV+2gvRSnZD763IoJR2uJt1yesHgcpLez63
# cCN1xsDToMIvwaJ9CL18vTJEFE2UDijoE/5KvvnkxoI2NRFhkO8PLEkcEFPtyqNk
# jCyJHyz7rzrSegVsEG12B7YjDsI8L/VDfUjbuFWiVLsHTJqje/xfYy1bLeaxmVdN
# wTCCBd0wggPFoAMCAQICCHssm9MWgDKZMA0GCSqGSIb3DQEBCwUAMHwxCzAJBgNV
# BAYTAlVTMQ4wDAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjEYMBYGA1UE
# CgwPU1NMIENvcnBvcmF0aW9uMTEwLwYDVQQDDChTU0wuY29tIFJvb3QgQ2VydGlm
# aWNhdGlvbiBBdXRob3JpdHkgUlNBMB4XDTE2MDIxMjE3MzkzOVoXDTQxMDIxMjE3
# MzkzOVowfDELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdI
# b3VzdG9uMRgwFgYDVQQKDA9TU0wgQ29ycG9yYXRpb24xMTAvBgNVBAMMKFNTTC5j
# b20gUm9vdCBDZXJ0aWZpY2F0aW9uIEF1dGhvcml0eSBSU0EwggIiMA0GCSqGSIb3
# DQEBAQUAA4ICDwAwggIKAoICAQD5D92jK33L0Cr+7GeFpucuG7p34eP1r6Ts+kpd
# kcRXR2sYd2t28v2T5D0PwhaeC2bDVpSeF4OFzlbv8hb9AGL1IglU6GUXTkG54E9G
# l6obyLhuYl5psV/bKgJ+/GzK80HY7dDo/D9hSO2wAxQdEA5LGeC7TuyGZf82815n
# AgudhlVh/Xo47f7iGQC3b6FQYnV0PKD6yCWStG56Isf4HqHjst2RMasrHQT/pUoE
# N+mFpDMr/eLWVTR8GaRKaMeyqNO3yqGTiOvBl7yM+R3ZIoQkdMcEPWqpKZPM67hb
# 4f5fJao0WMjBI1SdG5gRwzicfj2GbKUPQIZ8AvRcAk8oy65xnw86yDP+ESU16vy6
# xWA92XwY1bKp03V4A3IiyjrDH+8s5S6p+p4stlFG/a8D1upgaOqFFjZrhekewLPd
# xCTcgCqBQW2UPsjgyYFBAJ5ev3/FCJiiGCxCQLP5bzgnS06A9D2BR+CIfOoczrV1
# XFEuHCt/GnIo5wC10XTG1+SfrQeTtlM1Nfw35MP2XRa+IXPekgr4oGNqvJaSaj74
# vGVVm971DYkmBPwlGqYlacvCbcp84llfl6zr7y7IvNcbWTwrzPIZyJNrJ2MZz/zp
# JvjKcZt/k/40Z4ROmev8s3gJM3C6ZqZ27Rtz6xqlDcQiEyCUVgpOLGxOsf3PnAm6
# ojPthwIDAQABo2MwYTAdBgNVHQ4EFgQU3QQJB6L1en1SUxKSle44gCUNplkwDwYD
# VR0TAQH/BAUwAwEB/zAfBgNVHSMEGDAWgBTdBAkHovV6fVJTEpKV7jiAJQ2mWTAO
# BgNVHQ8BAf8EBAMCAYYwDQYJKoZIhvcNAQELBQADggIBACAYEZQp+yadHB4ecGHx
# lXKTcSStaJNYjjKvG7NwA/wlK3SFkD14avS5i6WXO7UYkbsep/lAW5H5VZmvHhHQ
# XB2nZuOxlAcMMjmm6huwedgdnHBE44rdxPmVH4o4Qz8BhaVHpz1GsrzlImj3e5zY
# LD4KIcgtM6y/xYGZMXTBdXHFvrHwI0X0nWv8GWOdo7wExhgLJbtTiQ+zgFDeRe5E
# f6uUeGSY0/Yo3YfYcGV0+w65E+unD2GpMpbM3rvtY0wYu6lA96BUbiCIcXUY6nq0
# NHLgIyd3XLaQ6oYlQKvvMw/Ln4K+oiD79rUtGubChbF0D/vIZQKkUgFH3Ukiwb/Y
# 62usft7sYzMVtyMIj8YPjUFa3Y7FuY/lRT9427rSG0Cx/nFNP+CBorpetOwV4JPd
# CB9+4VWZCyHek54K++ajSb02MP7nd7KgdZe1LYGIF2Ug99qQAJ/JUswyyjV89T0P
# 2CvX9SZsyQY0lhbqcFkaMnl5C7aIfw9SSD2/bNiiRC7RTrdyWNOJE5X+RKv414sb
# bpy8LKBb1WoAr1834dX6EAuYnIbnJo/O8OxuilcLgONOssCgY2GQulVoN3RqtpLb
# n6GGIrZlJw7stp9CYORnwrXaQQvE04thG7z6H5Er10QHXroprNnF6e9TSFrrgPEo
# WCHNsAZV+yc/U5BwqQQeVye5MIIGyzCCBLOgAwIBAgIQUp27wriJh/WDgOCw66IG
# NjANBgkqhkiG9w0BAQsFADB8MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMx
# EDAOBgNVBAcMB0hvdXN0b24xGDAWBgNVBAoMD1NTTCBDb3Jwb3JhdGlvbjExMC8G
# A1UEAwwoU1NMLmNvbSBSb290IENlcnRpZmljYXRpb24gQXV0aG9yaXR5IFJTQTAe
# Fw0yNjA2MTIxNjQyMTVaFw00MTAyMTIxNzM5MzlaMHIxCzAJBgNVBAYTAlVTMQ4w
# DAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENv
# cnAxLjAsBgNVBAMMJVNTTC5jb20gVGltZXN0YW1waW5nIElzc3VpbmcgUlNBIENB
# IDIwggIiMA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQCfL6vmc02QvDFGmzYH
# eVpQY1T3Lu9aInnTXfJ/SJfPrltB3Br1uOPyX9KR5eocap9KHYWhp77zQTyYMR/3
# egjCOzLYJfZxeYrGq0XwckZgHh/rJGEoQPnTCRs7KwvTYhd/78RmdrjiN9+GFXPg
# 5T+TnbFD8+ciD+4WFzZaT5Jz8IeoCv6VhWQ/PsvLlGoH1/VEoav0kLftbUuBV0cL
# nR00h2xrdBc+GW1hm5tHeekTgFt+LSOhRbmfk7RrLB43jlH9hUvEDRgaWnU4dV9W
# eyperxuGfDUtziSMnpc6BeU6XD9rzN7ntO9t25mXd6F7BOa87QCTL+eo5YNL0g8/
# F3F0bq+msFtK4eXE0A0EBsdOIWCR9mZ/R1liVP8CdkigXECrQcgs+iV/g6BaARPv
# pKJZKWbZdhEhfBWOl6obSmW9fBEhAHNKIQmPtB5AWcK8fHiBAwg283f7Ib/WvGER
# tqMa97S1M/eVfg884dUATRAmnhnM8jVhgmSFVGuJVXFVFTgWyDgE/A/oj5guYdvW
# 1nhEvA4U0uH+AlgOA+UKEKjE6iAXFeDA9lmsPIRFgHRp457FbQ4ppw3hFG71yoXY
# oq78BvkAvt5gMtUZQ+sQTJhsgwClUqql5tzT+MNCeIL7euRq5ECOBVzybWKn8JCA
# bUPDhn26VVEBj1VHplrbouxNtQIDAQABo4IBUTCCAU0wEgYDVR0TAQH/BAgwBgEB
# /wIBADAfBgNVHSMEGDAWgBTdBAkHovV6fVJTEpKV7jiAJQ2mWTBNBggrBgEFBQcB
# AQRBMD8wPQYIKwYBBQUHMAKGMWh0dHA6Ly9jZXJ0LnNzbC5jb20vU1NMY29tLVJv
# b3RDQS1SU0EtNDA5Ni1SMS5jZXIwPwYDVR0gBDgwNjA0BgRVHSAAMCwwKgYIKwYB
# BQUHAgEWHmh0dHBzOi8vd3d3LnNzbC5jb20vcmVwb3NpdG9yeTATBgNVHSUEDDAK
# BggrBgEFBQcDCDBCBgNVHR8EOzA5MDegNaAzhjFodHRwOi8vY3Jscy5zc2wuY29t
# L1NTTGNvbS1Sb290Q0EtUlNBLTQwOTYtUjEuY3JsMB0GA1UdDgQWBBRwmmXBQ4Cj
# /OmxZIlu8TCcCSHJfDAOBgNVHQ8BAf8EBAMCAYYwDQYJKoZIhvcNAQELBQADggIB
# AGUUW80x6YDqIGIFijnogpCNaFa5Bpgq6jiql/Qok0REC3WDP4ewDZIvfED9X4QD
# xJE80/1K9fSKz7mYOymli+krJgapg/fpgVbSZsXUXRm1fG6YJRQ79lXmYE0oN/lD
# g9jtBvR5YB6lRzSs0mv8y+flmJd8k/ENvbGZyDxpEPrnb+ev46uTZQE/QTjeIl0j
# gsXtWzb1HdIZEthk7EzXkMjhB5uwpGXQoOV/g6ZgYIpzu6ZPGJuRm03ULUpaCd/2
# Np1T8nCfJJpgQGDHr+/4VULpIY43OJjtNy8j0xX6pjEdQ+U6boBpA/Z1LhuNZeeb
# zqV0JtSTG04AK6ZJ9P3vTvsk2JVrs9nUgGR3/Y8TUALyCztT79iTUE31dE8iLXmT
# +4DXEX2h557koaPKIYqSohPtbxCSBRPnN4KKcUqRwpp9kxxE5JVile2a1CoYZHaD
# i49ionQrWGazqAlese3/finwz0+tXyg1Z7RmXUSsMy1ed1SDeqEkvikDdlSWjvDm
# UzmaX4DuKOv/caTa/hBGgN4TZKGZNd0eC2qjwv99PXX2ZhwRPJwTY1gZFewGXc3S
# vMOwdGvw/dOumuqFGtfTiJLQ/t5D6UPGBLfKEafc7NYaEO30Z/bHWp7T+p2EUBU6
# RfHMxnPhRq3rGwB/NfT7+bwYQpbk6PD8dj6Qu9XDNI87MYICVjCCAlICAQEwgYYw
# cjELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9u
# MREwDwYDVQQKDAhTU0wgQ29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBp
# bmcgSXNzdWluZyBSU0EgQ0EgMgIQVEP4N71a7hgBhHK4XNqO4zALBglghkgBZQME
# AgGgggFgMBoGCSqGSIb3DQEJAzENBgsqhkiG9w0BCRABBDAcBgkqhkiG9w0BCQUx
# DxcNMjYxMjI5MDgyOTA1WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgxzHJ0iPIv5uiQ5adK8Yaxgz3/9FJ
# bOtXfcpykDdfpk0wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIH3Q8p9z0vG3
# r4FVjoRRzrqAss2f6A0DnwxntimhtfZiAiEAzc0B++hm3mC86jMgmxZoBz3/BYsL
# gBqUjWQ14DmGQMc=
# SIG # End signature block
