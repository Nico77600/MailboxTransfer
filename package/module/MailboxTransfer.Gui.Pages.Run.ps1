#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - starting a job, the Run page and the Done page (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Run: three columns (steps, what the step works on, details) under a header card with the status, the overall bar, the counters and the honest
    ETA. Everything on it comes from the run model (MailboxTransfer.Gui.Run.ps1), which the events of the job feed. Done: one card, one headline,
    one pill, tiles, facts and the next step, by the exit code of the engine.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

#region Plan check and start -----------------------------------------------------------------------------

function Get-MbtGuiTaskSelection {
    <# What is ticked for the current task: the export tree, the tree of the PST or of the .eml folder to import, the tree of the PST that is open (copy). #>
    $g = $script:Gui; $s = $g.S
    $use = switch ($s.Task) { 'import' { 'import' } 'copy' { 'open' } default { $null } }
    if (-not $use) { return $g.ExportSelection }
    # an import takes everything unless "Only what I tick" is chosen: the ticks are then not looked at
    if ($use -eq 'import' -and [string]$s.ImSelMode -ne 'ticks') { return [pscustomobject]@{ Entries = @(); Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false } }
    if ($g.Browsers.ContainsKey($use)) { return (Get-MbtGuiSelection -Roots @($g.Browsers[$use].Roots)) }
    return $null
}

function Test-MbtGuiSelectionFile {
    <# True when what is ticked goes to the engine as a selection file: folders and messages of a mailbox (export, copy) or of an export store (import). The ticks of a PST or of .eml files go as lists (Write-MbtGuiChoiceFiles). #>
    param([Parameter(Mandatory)][string]$Task, $Selection)
    return [bool]($Selection -and @($Selection.Entries).Count -and ($Task -in 'export', 'mailcopy' -or ($Task -eq 'import' -and $script:Gui.S.ImSrc -eq 'store')))
}

function Write-MbtGuiChoiceFiles {
    <# The folders (and messages) ticked in a PST or in .eml files, written in the job folder for the entry script (folders.txt, items.txt). #>
    param([Parameter(Mandatory)][hashtable]$Job, $Selection)
    $s = $script:Gui.S
    $src = if ($s.Task -eq 'copy') { 'pst' } elseif ($s.Task -eq 'import' -and $s.ImSrc -in 'pst', 'eml') { $s.ImSrc } else { return }
    $choice = if ($Selection -and @($Selection.Entries).Count) { Get-MbtGuiFolderChoice -Selection $Selection -Source $src } else { [pscustomobject]@{ Include = @(); Exclude = @(); Nids = @() } }
    Write-MbtGuiFolderFiles -Job $Job -Choice $choice
}

function Get-MbtGuiPlanKey {
    <# The plan is valid for exactly this request: selection, destination, effective settings (any change voids it, as in PRA). #>
    $g = $script:Gui; $s = $g.S
    $sb = [Text.StringBuilder]::new()
    # what is typed or picked (addresses, names, paths) does not depend on the case; the ids of the folders ticked are machine ids and stay exact
    [void]$sb.Append("$($s.Task)|$($s.Dest)|$($s.OutFolder)|$($s.OutName)|$($s.SplitGB)|$($s.CheckEach)|$($s.SepAux)|$($s.KeepStore)|$($s.Conc)|$($s.Retry)|$($s.Tries)|$($s.Reconcile)|$($s.ImSrc)|$($s.ImPath)|$($s.ImAgain)|$($s.ImSkipTwins)|$($s.ImRepair)|$($s.ImNoLimit)|$($s.TgtLoc)|$($s.TgtMode)|$($s.TgtName)|$($s.Mapping)|$($s.Shared)|$($s.ImShared)|$($s.McTarget)|$($s.RecoverableItems)|$($s.RpPath)|$($s.RpDest)|$($s.RpLevel)|$($s.RpKeep)|$($s.OpPath)|$($s.Mailbox)|$($s.AuthMode)|$($s.TenantId)|$($s.ClientId)|$($s.AppTenant)|$($s.AppClient)|$($s.AppThumb)|$($s.Awake)".ToLowerInvariant())
    $period = Get-MbtGuiPeriod $s
    [void]$sb.Append("|$($period.Active)|$($period.From)|$($period.To)|$($s.SelMode)|$($s.ImSelMode)|$($s.McLayout)|$($s.TgtMode2)|$($s.TgtName2)|$($s.PrimaryIdValue)|$($s.ArchiveIdValue)|$($s.ImDest)|$($s.ExServer)|$($s.ExAddress)|$($s.ExAccess)|$($s.SrcKind)|$($s.SrcServer)|$($s.SrcAddress)|$($s.SrcAccess)|$($s.SrcAccount)|$($s.SrcUser)|$($s.McDest)".ToLowerInvariant())
    $sel = Get-MbtGuiTaskSelection
    if ($sel) {
        foreach ($e in $sel.Entries) { [void]$sb.Append("|$($e.Kind):$($e.Node.Id):$($e.Items)") }
        if ($sel.PSObject.Properties['Places']) { foreach ($p in @($sel.Places)) { [void]$sb.Append("|all:$($p.Kind):$($p.Id)") } }
    }
    $typedArchive = Get-MbtGuiProp $s 'McArchive' $null
    if ($typedArchive -is [Collections.IDictionary]) { foreach ($k in @($typedArchive.Keys | Sort-Object)) { [void]$sb.Append("|archive:$k=$($typedArchive[$k])") } }
    $bytes = [Text.Encoding]::UTF8.GetBytes($sb.ToString())
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
}

function Get-MbtGuiSelectionKey {
    <# What was chosen for the operation (the source, the mailbox, the ticks): the selection file and the folder files are named after it, so the same choice is the same file. #>
    $g = $script:Gui; $s = $g.S
    $sb = [Text.StringBuilder]::new()
    [void]$sb.Append("$($s.Task)|$($s.Mailbox)|$($s.Shared)|$($s.ImSrc)|$($s.ImPath)|$($s.OpPath)|$($s.RecoverableItems)|$($s.SelMode)|$($s.ImSelMode)|$($s.SrcKind)|$($s.SrcServer)|$($s.SrcAddress)".ToLowerInvariant())
    $sel = Get-MbtGuiTaskSelection
    if ($sel) {
        foreach ($e in $sel.Entries) { [void]$sb.Append("|$($e.Kind):$($e.Node.Id):$($e.Items)") }
        if ($sel.PSObject.Properties['Places']) { foreach ($p in @($sel.Places)) { [void]$sb.Append("|all:$($p.Kind):$($p.Id)") } }
    }
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($sb.ToString())))
}

function Get-MbtGuiJobName {
    <# The name of the import job of this plan (the same in the line that is shown and in the run); a new plan gets a new one. #>
    $s = $script:Gui.S
    if (-not $s.JobName) { $s.JobName = "import-$(New-MbtGuiJobId)" }
    return $s.JobName
}

function New-MbtGuiPlanStateMessage {
    <# The first check of a Verify page: what the service said about this exact request. #>
    $s = $script:Gui.S
    $name = if ($s.Task -in 'import', 'mailcopy') { 'The plan is valid' } else { 'Every folder matched' }
    switch ($s.PlanState) {
        'checking' {
            $g = $script:Gui
            $run = if ($g.ContainsKey('PlanRun')) { $g.PlanRun } else { $null }
            $started = if ($g.ContainsKey('PlanStarted')) { $g.PlanStarted } else { $null }
            return (New-MbtGuiCheckRow -State wait -Text 'Checking the plan with the service' -Detail (Get-MbtGuiPlanProgressText -Run $run -Started $started))
        }
        'ok' {
            $atMost = (Get-MbtGuiPeriod $s).Active
            $counted = if ($s.PlanTotals) { "counted by the service: $(Format-MbtGuiPlanTotals $s.PlanTotals -AtMost:$atMost)" + $(if ($atMost) { ' (the period is applied to the received date while the items are listed)' }) + $(if ($s.PlanTotals.FoldersToCreate -gt 0) { "; $(Format-MbtGuiQuantity $s.PlanTotals.FoldersToCreate 'folder') will be created" } else { '' }) } else { '' }
            $row = New-MbtGuiCheckRow -State ok -Text $name -Detail $counted
            $already = if ($s.Task -eq 'import' -and $s.ImSrc -eq 'pst' -and $script:Gui.ContainsKey('PlanRun')) { @(New-MbtGuiDamagedBlock -Run $script:Gui.PlanRun -Planned) + @(New-MbtGuiAlreadyThereBlock -Run $script:Gui.PlanRun -Planned) }
            return $(if ($already) { New-GuiStack (@($row) + $already) } else { $row })
        }
        'error' {
            $row = New-MbtGuiCheckRow -State bad -Text 'The plan cannot be used' -Detail (($s.PlanMsg -replace '^\*\*[^*]+\*\*\s*', '') -replace '\*\*', '')
            $again = New-GuiButton -Text 'Check again' -Small -Icon refresh -OnClick { Start-MbtGuiPlanCheck }
            $again.Margin = [Windows.Thickness]::new(26, 4, 0, 0); $again.HorizontalAlignment = 'Left'
            $panel = [Windows.Controls.StackPanel]::new()
            $panel.Children.Add($row) | Out-Null; $panel.Children.Add($again) | Out-Null
            return $panel
        }
        default { return (New-MbtGuiCheckRow -State wait -Text 'The plan is not checked yet') }
    }
}
function Get-MbtGuiPlanFooter {
    <# The text beside Start on a Verify page: why Start waits while the plan is checked, why it stays grey when the plan is refused, else what the page asks. #>
    $g = $script:Gui; $s = $g.S
    switch ($s.PlanState) {
        'ok' {
            switch (Get-MbtGuiScreen) {
                { $_ -in 'imPlan', 'mcPlan' } { return $(if ($s.Confirmed) { 'Ready. Nothing is written before you press Start.' } else { 'Tick the box to unlock Start.' }) }
                'cpPlan' { return 'Read the plan. Nothing starts before you press Start.' }
                default { return 'Read the checks and the plan. Nothing starts before you press Start.' }
            }
        }
        'error' { return 'The plan cannot be used. Press Check again, or go back and change your choice.' }
        default { return 'Start unlocks when the plan is checked.' }
    }
}

function Get-MbtGuiPlanFailureText {
    <# One sentence for a plan check that failed: a temporary problem of the service or of the network says to press Check again; any other known cause is said in its own words; else the sentence the engine gave. #>
    param([string]$Raw, [string]$Message = '')
    $m = ConvertTo-MbtGuiMessage $Raw
    switch ($m.Temporary) {
        'service' { return 'Microsoft did not answer correctly (a temporary problem). Press Check again.' }
        'network' { return 'We cannot reach Microsoft. Check your internet connection, then press Check again.' }
    }
    if ($m.Known) { return $m.Text }
    if ($Message) { return $Message }
    return 'The service did not accept the request.'
}

function Set-MbtGuiPlanState {
    param([ValidateSet('idle', 'checking', 'ok', 'error')][string]$State, [string]$Message = '')
    $g = $script:Gui; $s = $g.S
    $s.PlanState = $State; $s.PlanMsg = $Message
    if ((Get-MbtGuiScreen) -notin 'exPlan', 'imPlan', 'cpPlan', 'mcPlan') { return }
    if ($g.PlanHolder) { $g.PlanHolder.Content = New-MbtGuiPlanStateMessage }
    if ($g.AccessHolder -and (Get-MbtGuiScreen) -eq 'imPlan' -and $s.ImDest -eq 'onprem') { $g.AccessHolder.Content = New-MbtGuiExchangeCheckRow }
    if ($g.AccessHolder -and (Get-MbtGuiScreen) -eq 'mcPlan' -and (Get-MbtGuiProp $s 'McDest' 'cloud') -eq 'onprem') { $g.AccessHolder.Content = New-MbtGuiExchangeCheckRow }
    if ((Get-MbtGuiProp $g 'SourceHolder' $null) -and (Get-MbtGuiScreen) -in 'exPlan', 'mcPlan' -and (Get-MbtGuiSourceOnPrem)) { $g.SourceHolder.Content = New-MbtGuiExchangeSourceCheckRow }
    $ok = ($State -eq 'ok')
    if ((Get-MbtGuiScreen) -in 'imPlan', 'mcPlan') { $ok = $ok -and $s.Confirmed }
    if ($State -eq 'ok' -and (Get-MbtGuiScreen) -eq 'exPlan') { Update-MbtGuiExportPlanSizes }
    $footer = Get-MbtGuiPlanFooter
    Update-MbtGuiPrimary -Enabled $ok -Footer $footer
    $g.C.Footer.Tag = $footer
}

function Set-MbtGuiPrimaryBusy {
    <# The primary button says at once that its action is under way (disabled, with the text), and is painted before the handler goes on with the work. #>
    param([Parameter(Mandatory)][string]$Text, [string]$Footer = '')
    $g = $script:Gui; $c = $g.C
    $c.Primary.IsEnabled = $false
    $c.PrimaryLabel.Text = $Text
    $c.PrimaryIcon.Visibility = 'Collapsed'
    ConvertTo-MbtGuiRuns $c.Footer $Footer
    $c.Footer.Tag = $Footer
    try { $g.Window.Dispatcher.Invoke([Action] { }, [Windows.Threading.DispatcherPriority]::Render) } catch { Write-Verbose "not painted: $($_.Exception.Message)" }
}

function New-MbtGuiRequest {
    <# Everything a job needs, from the state: selection files (one per location), store, config. #>
    param([Parameter(Mandatory)][string]$Task)
    $g = $script:Gui; $s = $g.S
    $storeRoot = [IO.Path]::Combine($s.WorkFolder, 'stores')
    $store = switch ($Task) {
        'export' { [IO.Path]::Combine($storeRoot, (((Get-MbtGuiStoreMailboxName) + (Get-MbtGuiPeriodStoreSuffix $s)) -replace '[^\w\.\-@]', '_')) }
        'import' { if ($s.ImSrc -eq 'store') { $s.ImPath } else { [IO.Path]::Combine($storeRoot, 'import') } }
        # a copy: one store for what is read (the mailbox, the ticks, the days), whatever the target; another choice has another store
        'mailcopy' { $key = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Get-MbtGuiSelectionKey) + (Get-MbtGuiPeriodStoreSuffix $s)))).Substring(0, 8).ToLowerInvariant(); [IO.Path]::Combine($storeRoot, ('copy-' + (((Get-MbtGuiStoreMailboxName) -replace '[^\w\.\-@]', '_') + '-' + $key))) }
        default { $null }
    }
    [pscustomobject]@{ Task = $Task; StorePath = $store }
}

function New-MbtGuiPreviewJob {
    <# The job the Start button would begin, without making its folder: the paths the command line names (the selection files are the ones the job will write). #>
    param([Parameter(Mandatory)][string]$Task)
    $g = $script:Gui; $s = $g.S
    $req = New-MbtGuiRequest -Task $Task
    $folder = [IO.Path]::Combine($s.WorkFolder, 'jobs', ((Get-Date).ToString('yyyyMMdd-HHmm') + "-$Task"))
    $base = Get-MbtGuiSelectionBase -WorkFolder $s.WorkFolder -Task $Task -Key (Get-MbtGuiSelectionKey)
    $sel = Get-MbtGuiTaskSelection
    $hasSel = [bool]($sel -and @($sel.Entries).Count)
    $files = @(); $folderFile = $null; $itemsFile = $null
    if (Test-MbtGuiSelectionFile -Task $Task -Selection $sel) { $files = @("$base.json") }
    $source = if ($Task -eq 'copy') { 'pst' } elseif ($Task -eq 'import' -and $s.ImSrc -in 'pst', 'eml') { $s.ImSrc } else { $null }
    if ($hasSel -and $source) {
        $choice = Get-MbtGuiFolderChoice -Selection $sel -Source $source
        if (@($choice.Include).Count -or @($choice.Exclude).Count) { $folderFile = "$base.folders.txt" }
        if (@($choice.Nids).Count) { $itemsFile = "$base.items.txt" }
    }
    return @{ Id = "$Task-job"; Task = $Task; Folder = $folder; EventsPath = [IO.Path]::Combine($folder, 'events.jsonl'); StopPath = [IO.Path]::Combine($folder, 'stop.request')
        StorePath = $req.StorePath; SelectionFiles = $files; JobName = (Get-MbtGuiJobName); FolderFile = $folderFile; ItemsFile = $itemsFile; SelectionBase = $base }
}

function Save-MbtGuiSelectionFile {
    <# The selection of the export (one selection per location, in one file). Calls OnDone with the path in an array. #>
    param([Parameter(Mandatory)]$Selection, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui
    $groups = @($Selection.Entries | Group-Object { (Get-MbtGuiRootNode $_.Node).Id } | ForEach-Object { @{ Root = (Get-MbtGuiRootNode $_.Group[0].Node); Entries = @($_.Group) } })
    if (-not $groups.Count) { & $OnDone @(); return }
    & $g.Engine.SaveSelections $groups $Path { param($p) & $OnDone @([string]$p) }.GetNewClosure() $OnError
}

function Start-MbtGuiPlanCheck {
    <# Plan page: the read-only run of the engine (-WhatIf) of exactly this request. Start unlocks only when it is valid. #>
    $g = $script:Gui; $s = $g.S
    $s.PlanTotals = $null; $s.JobName = ''
    $g.PlanRun = $null; $g.PlanShown = ''; $g.PlanStarted = [datetime]::UtcNow
    Set-MbtGuiPlanState checking
    $req = New-MbtGuiRequest -Task $s.Task
    $base = Get-MbtGuiSelectionBase -WorkFolder $s.WorkFolder -Task $s.Task -Key (Get-MbtGuiSelectionKey)
    $fail = { param($msg) Set-MbtGuiPlanState error ("**The plan cannot be used.** $(Get-MbtGuiPlanFailureText -Raw $msg -Message $msg)") }
    if ($g.Engine.Name -eq 'Fake') {
        & $g.Engine.Plan $req { param($r) if ($r.Ok) { if ($r.PSObject.Properties['Totals']) { $s.PlanTotals = $r.Totals }; Set-MbtGuiPlanState ok } else { & $fail $r.Message } }.GetNewClosure() $fail
        return
    }
    $sel = Get-MbtGuiTaskSelection
    $job = New-MbtGuiJob -WorkFolder $s.WorkFolder -Task "$($s.Task)-plan" -EntryScript $g.EntryScript -StorePath $req.StorePath -JobName (Get-MbtGuiJobName) -SelectionBase $base
    $begin = {
        param($files)
        $job.SelectionFiles = @($files)
        Write-MbtGuiChoiceFiles -Job $job -Selection $sel
        foreach ($c in (Get-MbtGuiCommand -Task $s.Task -S $s -Job $job -Plan)) { $job.Queue.Enqueue($c) }
        $g.PlanRun = New-MbtGuiRun -Task $s.Task; $g.PlanJob = $job
        $null = Start-MbtGuiProcess -Job $job
    }.GetNewClosure()
    if (Test-MbtGuiSelectionFile -Task $s.Task -Selection $sel) { Save-MbtGuiSelectionFile -Selection $sel -Path "$base.json" -OnDone $begin -OnError $fail }
    else { & $begin @() }
}

function Step-MbtGuiPlanJob {
    $g = $script:Gui
    if (-not $g.ContainsKey('PlanJob') -or -not $g.PlanJob) { return }
    $null = Step-MbtGuiJob -Job $g.PlanJob -Run $g.PlanRun
    # while the check runs the line says what it does and for how long (it is drawn again about once a second)
    if (-not $g.PlanRun.Result -and $g.S.PlanState -eq 'checking' -and $g.PlanHolder -and ((Get-MbtGuiScreen) -in 'exPlan', 'imPlan', 'cpPlan', 'mcPlan')) {
        $text = Get-MbtGuiPlanProgressText -Run $g.PlanRun -Started $g.PlanStarted
        if ($text -ne $g.PlanShown) { $g.PlanShown = $text; $g.PlanHolder.Content = New-MbtGuiPlanStateMessage }
    }
    if ($g.PlanRun.Result) {
        $r = $g.PlanRun.Result; $g.PlanJob = $null
        if ($r.Exit -eq 0) { $g.S.PlanTotals = Get-MbtGuiPlanTotals $g.PlanRun; Set-MbtGuiPlanState ok }
        else {
            $msg = if ($g.PlanRun.Error) { Get-MbtGuiPlanFailureText -Raw "$($g.PlanRun.Error.Code) $($g.PlanRun.Error.Msg) $($g.PlanRun.Error.Tech)" -Message $g.PlanRun.Error.Msg }
                elseif ($g.PlanRun.Warnings.Count) { $g.PlanRun.Warnings[0].Msg } else { 'The service did not accept the request.' }
            Set-MbtGuiPlanState error "**The plan cannot be used.** $msg"
        }
    }
}

function Start-MbtGuiRun {
    <# Start: the job folder, the command(s), the child process; the Run page opens. The button says at once that it is starting. #>
    $g = $script:Gui; $s = $g.S
    Set-MbtGuiPrimaryBusy -Text 'Starting...' -Footer 'Starting the task. This takes a few seconds.'
    $req = New-MbtGuiRequest -Task $s.Task
    $base = Get-MbtGuiSelectionBase -WorkFolder $s.WorkFolder -Task $s.Task -Key (Get-MbtGuiSelectionKey)
    $job = New-MbtGuiJob -WorkFolder $s.WorkFolder -Task $s.Task -EntryScript $g.EntryScript -StorePath $req.StorePath -JobName (Get-MbtGuiJobName) -SelectionBase $base
    $run = New-MbtGuiRun -Task $s.Task -Title (Get-MbtGuiRunTitle) -Unit (Get-MbtGuiRunUnit)
    $begin = {
        param($files)
        $job.SelectionFiles = @($files)
        Write-MbtGuiChoiceFiles -Job $job -Selection $sel
        if ($g.Engine.Name -eq 'Fake') { $job.Fake = $false; $job.EntryScript = $g.EntryScript }
        foreach ($c in (Get-MbtGuiCommand -Task $s.Task -S $s -Job $job)) { $job.Queue.Enqueue($c) }
        Write-MbtGuiRequestFile -Job $job
        $g.Job = $job; $g.Run = $run; $s.RStep = $null; $s.RObj = $null
        $null = Start-MbtGuiProcess -Job $job
        Move-MbtGuiStep 1
    }.GetNewClosure()
    $sel = Get-MbtGuiTaskSelection
    if (Test-MbtGuiSelectionFile -Task $s.Task -Selection $sel) { Save-MbtGuiSelectionFile -Selection $sel -Path "$base.json" -OnDone $begin -OnError { param($m) Set-MbtGuiPlanState error ((ConvertTo-MbtGuiMessage $m).Text); Show-MbtGuiPage } }
    else { & $begin @() }
}

function Write-MbtGuiRequestFile {
    <# request.json: what was asked, no secrets; the Continue list and a resumed job read it. #>
    param([Parameter(Mandatory)][hashtable]$Job)
    $s = $script:Gui.S
    $keys = 'Task', 'OpSrc', 'OpPath', 'Mailbox', 'Shared', 'ImShared', 'ImDest', 'ExServer', 'ExAddress', 'ExAccess', 'SrcKind', 'SrcServer', 'SrcAddress', 'SrcAccess', 'SrcAccount', 'SrcUser', 'McDest', 'McTarget', 'McFromKind', 'AuthMode', 'RecoverableItems', 'Period', 'ArrFrom', 'ArrTo', 'Dest', 'KeepStore', 'SplitGB', 'CheckEach', 'SepAux', 'OutFolder', 'OutName', 'Conc', 'Retry', 'Tries', 'Reconcile', 'Awake', 'ImSrc', 'ImPath', 'ImAgain', 'ImSkipTwins', 'ImRepair', 'ImNoLimit', 'TgtLoc', 'TgtMode', 'TgtName', 'TgtMode2', 'TgtName2', 'McLayout', 'McArchive', 'SelMode', 'ImSelMode', 'EvPlaces', 'PrimaryIdValue', 'ArchiveIdValue', 'Mapping', 'RpKind', 'RpDo', 'RpPath', 'RpLevel', 'RpDest', 'RpKeep'
    $req = [ordered]@{ Title = (Get-MbtGuiRunTitle); Created = [datetime]::UtcNow.ToString('o'); JobId = $Job.Id; JobName = $Job.JobName; StorePath = $Job.StorePath; SelectionFiles = @($Job.SelectionFiles); Commands = @($Job.Queue | ForEach-Object { , $_.Arguments }) }
    foreach ($k in $keys) { $req[$k] = $s[$k] }
    $req | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Job.Folder 'request.json') -Encoding utf8
}

function Get-MbtGuiRunTitle {
    $s = $script:Gui.S
    $mid = [char]0x00B7; $arrow = [char]0x2192
    switch ($s.Task) {
        'export' { return "Export $mid $(Get-MbtGuiSourceTitle)" }
        'import' { return "Import $mid $([IO.Path]::GetFileName($s.ImPath)) $arrow $(Get-MbtGuiImportTarget) ($($s.TgtLoc))$(if ($s.ImDest -eq 'onprem') { ' on ' + $s.ExServer })" }
        'repair' {
            if ($s.RpKind -eq 'folder') { return "$(if ($s.RpDo -eq 'check') { 'Check' } else { 'Check and repair' }) $mid PST files of $($s.RpPath)" }
            return "Repair $mid $([IO.Path]::GetFileName($s.RpPath)) $arrow $([IO.Path]::GetFileName($s.RpDest))"
        }
        'copy' { return "Copy $mid $([IO.Path]::GetFileName($s.OpPath)) $arrow $($s.OutName)" }
        'mailcopy' { $ends = Get-MbtGuiMailCopyEnds; return "Copy $mid $($ends.FromLabel) ($($ends.FromKind)) $arrow $($ends.ToLabel) ($($ends.ToKind))" }
        default { return $script:Tasks[$s.Task].Title }
    }
}

function Get-MbtGuiRunUnit {
    <# What the numbers of the run count. #>
    if ($script:Gui.S.Task -eq 'repair' -and $script:Gui.S.RpKind -eq 'folder') { return 'file' }
    return 'item'
}

function Open-MbtGuiBatchReport {
    <# The report of a batch: the file in its folder, written again by the worker when it is not there (the batch was made by an older version, or the file was removed). #>
    param([Parameter(Mandatory)]$Entry)
    $g = $script:Gui
    $say = { param([string]$Title, [string]$Body) Show-MbtGuiDialog -Title $Title -Body $Body -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    $open = { param($path) if ($path -and (Test-Path -LiteralPath ([string]$path))) { Start-Process -FilePath ([string]$path) } else { & $say 'Nothing to open here' 'No file was written: this is the demonstration.' } }.GetNewClosure()
    $report = [string](Get-MbtGuiProp $Entry 'Report' '')
    if ($report -and (Test-Path -LiteralPath $report)) { & $open $report; return }
    $fail = { param($message) & $say 'The report of the batch could not be written' ([string]$message) }.GetNewClosure()
    try { & $g.Engine.BatchReport $g.S.WorkFolder ([string]$Entry.Batch) $open $fail } catch { & $fail $_.Exception.Message }
}

function Open-MbtGuiJobReport {
    <# The report of a job of the list: the file in its folder, written again by the worker when it is not there. #>
    param([Parameter(Mandatory)]$Entry)
    $g = $script:Gui
    $say = { param([string]$Title, [string]$Body) Show-MbtGuiDialog -Title $Title -Body $Body -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    $open = { param($path) if ($path -and (Test-Path -LiteralPath ([string]$path))) { Start-Process -FilePath ([string]$path) } else { & $say 'Nothing to open here' 'No file was written: this is the demonstration.' } }.GetNewClosure()
    $folder = [string](Get-MbtGuiProp $Entry 'Folder' '')
    if (-not $folder) { & $open $null; return }
    $report = Join-Path $folder 'report.html'
    if (Test-Path -LiteralPath $report) { & $open $report; return }
    $fail = { param($message) & $say 'The report of the job could not be written' ([string]$message) }.GetNewClosure()
    try { & $g.Engine.JobReport $folder $open $fail } catch { & $fail $_.Exception.Message }
}

function Show-MbtGuiJobDelete {
    <# Delete on a job of the list: the engine says what the deletion would do (and refuse), then the dialog names the job and says exactly what goes. #>
    param([Parameter(Mandatory)]$Entry)
    $g = $script:Gui
    $name = [string](Get-MbtGuiProp $Entry 'Name' '')
    $fail = { param($message) Show-MbtGuiDialog -Title 'The job cannot be deleted' -Body ([string]$message) -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    $ask = { param($info) Show-MbtGuiJobDeleteQuestion -Entry $Entry -Info @($info)[0] }.GetNewClosure()
    try { & $g.Engine.JobDeleteInfo $g.S.WorkFolder $name $ask $fail } catch { & $fail $_.Exception.Message }
}

function Show-MbtGuiJobDeleteQuestion {
    param([Parameter(Mandatory)]$Entry, [Parameter(Mandatory)]$Info)
    $name = [string](Get-MbtGuiProp $Entry 'Name' '')
    if (-not [bool](Get-MbtGuiProp $Info 'Allowed' $false)) {
        Show-MbtGuiDialog -Title 'This job cannot be deleted' -Body ([string](Get-MbtGuiProp $Info 'Reason' 'The job is kept.')) -Buttons @(@{ Text = 'Close'; Accent = $true })
        return
    }
    $when = { param($v) if ($v -is [datetime]) { $v.ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } else { '' } }
    $lines = [Collections.Generic.List[object]]::new()
    $lines.Add((New-GuiText ('**' + [string](Get-MbtGuiProp $Info 'Title' $name) + '**') 'Body'))
    $source = [string](Get-MbtGuiProp $Info 'Source' ''); $destination = [string](Get-MbtGuiProp $Info 'Destination' '')
    if ($source -or $destination) { $lines.Add((New-GuiText ((@($source, $destination) | Where-Object { $_ }) -join (' ' + [char]0x2192 + ' ')) 'Small')) }
    $dates = @(); $started = & $when (Get-MbtGuiProp $Info 'Started'); $updated = & $when (Get-MbtGuiProp $Info 'Updated')
    if ($started) { $dates += "started $started" }
    if ($updated) { $dates += "last activity $updated" }
    if ($dates.Count) { $lines.Add((New-GuiText ($dates -join (' ' + [char]0x00B7 + ' ')) 'Small')) }
    $lines.Add((New-GuiText ('This deletes the folder of the job on this PC: its log, its report and its events. ' + [string](Get-MbtGuiProp $Info 'Folder' '')) 'Body' -Margin '0,10,0,0'))
    $lines.Add((New-GuiText 'Your data is never deleted: the export store you chose, PST files, source files and the mailboxes are not touched.' 'Body' -Margin '0,6,0,0'))
    foreach ($w in @(Get-MbtGuiProp $Info 'Warnings' @())) { $lines.Add((New-GuiMessage -Kind warn -Icon warn -Text ([string]$w))) }
    $store = Get-MbtGuiProp $Info 'Store'
    $check = $null
    if ($store -and [bool](Get-MbtGuiProp $store 'Offered' $false)) {
        $bytes = Get-MbtGuiProp $store 'Bytes'
        $size = $(if ($null -ne $bytes) { Format-MbtGuiBytes ([double]$bytes) } else { 'size unknown' })
        $allowed = [bool](Get-MbtGuiProp $store 'Allowed' $false)
        $hint = if ($allowed) { [string]$store.Path + ': the items read from the source mailbox. The copy is complete, so nothing reads them any more.' } else { [string]$store.Reason }
        $check = New-GuiOption -Type Check -Title "Also delete the copy store ($size)" -Hint $hint -Checked $false -Disabled:(-not $allowed) -Margin '0,12,0,0'
        [Windows.Automation.AutomationProperties]::SetName($check, 'Also delete the copy store')
        $lines.Add($check)
    } elseif ($store -and (Get-MbtGuiProp $store 'Reason')) { $lines.Add((New-GuiText ([string]$store.Reason) 'Hint')) }
    $body = New-GuiStack $lines.ToArray()
    Show-MbtGuiDialog -Title 'Delete this job?' -Body $body -Buttons @(
        @{ Text = 'Cancel' }
        @{ Text = 'Delete the job'; Danger = $true; Action = { Invoke-MbtGuiJobDelete -Entry $Entry -WithStore ([bool]($check -and $check.IsChecked)) }.GetNewClosure() })
}

function Invoke-MbtGuiJobDelete {
    param([Parameter(Mandatory)]$Entry, [bool]$WithStore)
    $g = $script:Gui
    $name = [string](Get-MbtGuiProp $Entry 'Name' '')
    $fail = { param($message) Show-MbtGuiDialog -Title 'The job could not be deleted' -Body ([string]$message) -Buttons @(@{ Text = 'Close'; Accent = $true }); Show-MbtGuiPage }
    $done = { param($result) Show-MbtGuiPage }
    try { & $g.Engine.JobDelete $g.S.WorkFolder $name $WithStore $done $fail } catch { & $fail $_.Exception.Message }
}

function Resume-MbtGuiJob {
    <# Continue on a job of the list: the Resume view first (what is done, what is checked again, where it restarts); the job starts when the button of that view is pressed. #>
    param($Entry)
    $g = $script:Gui; $s = $g.S
    if ($g.Engine.Name -eq 'Fake' -and $Entry.PSObject.Properties['Demo'] -and $Entry.Demo) { & $Entry.Demo; return }
    # a batch: its report (Open-MbtGuiManyResume continues it)
    if ($Entry.PSObject.Properties['Task'] -and $Entry.Task -eq 'batch') { Open-MbtGuiBatchReport $Entry; return }
    $folder = [string](Get-MbtGuiProp $Entry 'Folder' '')
    $name = [string](Get-MbtGuiProp $Entry 'Name' '')
    $info = $null
    try { if ($name) { $info = @(& $g.Engine.JobResume $s.WorkFolder $name)[0] } } catch { Write-Verbose "resume: $_" }
    if (-not $info) { Show-MbtGuiDialog -Title 'This job cannot be read' -Body 'Its folder or its status file is not there any more.' -Buttons @(@{ Text = 'Close'; Accent = $true }); return }
    $req = $null
    $reqFile = if ($folder) { Join-Path $folder 'request.json' } else { '' }
    if ($reqFile -and (Test-Path -LiteralPath $reqFile)) {
        $req = Get-Content -LiteralPath $reqFile -Raw | ConvertFrom-Json
        foreach ($p in $req.PSObject.Properties) { if ($s.ContainsKey($p.Name) -and $p.Name -notin 'Task') { $s[$p.Name] = $p.Value } }
        $s.Task = [string]$req.Task; $s.Sel = $s.Task
    }
    if (-not $s.Task -or -not $script:Flows.ContainsKey($s.Task)) {
        Show-MbtGuiDialog -Title 'This job cannot be continued here' -Body ([string](Get-MbtGuiProp $info 'Problem' 'Its request says nothing the console can run again. Run its command again from the command line.')) -Buttons @(@{ Text = 'Close'; Accent = $true })
        return
    }
    $s.Resume = @{ Entry = $Entry; Info = $info; Request = $req }
    $s.Step = [math]::Max(0, $script:Flows[$s.Task].IndexOf('run') - 1)
    Show-MbtGuiPage
}

function New-MbtGuiNoLimitOption {
    <# The check box that takes away the size limit of an import into an archive. #>
    New-GuiOption -Type Check -Title 'No size limit for the archive' -Hint 'The import stops once the archive holds 95 GB, so that Exchange has the time to give it more room (up to 30 days). Tick this when the archive has its room already: the import then stops only if Exchange says that the archive is full.' `
        -Checked $script:Gui.S.ImNoLimit -OnChange { param($x, $e) $script:Gui.S.ImNoLimit = [bool]$x.IsChecked }
}

function New-MbtGuiResumeList {
    <# A list of sentences under a small heading, each with the icon of its kind. #>
    param([string]$Heading, [string]$Icon, [string]$Brush, [string[]]$Lines)
    $stack = [Windows.Controls.StackPanel]::new()
    $stack.Children.Add((New-GuiText $Heading 'Label')) | Out-Null
    foreach ($line in @($Lines)) {
        $row = [Windows.Controls.Grid]::new(); $row.Margin = [Windows.Thickness]::new(0, 3, 0, 3)
        $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(24)
        $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(1, 'Star')
        $row.ColumnDefinitions.Add($c1); $row.ColumnDefinitions.Add($c2)
        $ic = New-GuiIcon $Icon 13 $Brush; $ic.VerticalAlignment = 'Top'; $ic.Margin = [Windows.Thickness]::new(0, 2, 0, 0)
        $tx = New-GuiText $line 'Body'; $tx.FontSize = 13; [Windows.Controls.Grid]::SetColumn($tx, 1)
        $row.Children.Add($ic) | Out-Null; $row.Children.Add($tx) | Out-Null
        $stack.Children.Add($row) | Out-Null
    }
    return $stack
}

function Build-MbtGuiResumePage {
    <# The Resume view: what happened to the job, and for its mode what is already done and not done again, what is checked again, where it restarts. Nothing starts before Continue is pressed. #>
    $g = $script:Gui; $s = $g.S
    if ($s.Resume['Many']) { return (Build-MbtGuiManyResumePage) }
    $info = $s.Resume.Info
    $problem = [string](Get-MbtGuiProp $info 'Problem' '')
    $kind = [string](Get-MbtGuiProp $info 'Kind' '')
    $label = switch ($kind) { 'interrupted' { 'Interrupted' } 'stopped' { 'Stopped by you' } 'error' { 'Stopped by an error' } 'decision' { 'Needs a decision' } 'signin' { 'Sign-in expired' } default { 'Not finished' } }
    $pill = New-GuiPill $label $(if ($kind -eq 'error') { 'bad' } else { 'warn' })
    $left = [Collections.Generic.List[object]]::new()
    $left.Add((New-GuiText ([string](Get-MbtGuiProp $info 'Title' '')) 'Title'))
    $why = [string](Get-MbtGuiProp $info 'Why' ''); if ($why) { $left.Add((New-GuiText $why 'Body' -Margin '0,6,0,0')) }
    $progress = [string](Get-MbtGuiProp $info 'Progress' ''); if ($progress) { $left.Add((New-GuiText $progress 'Muted' -Margin '0,4,0,0')) }
    $facts = @()
    $started = Get-MbtGuiProp $info 'Started'; $updated = Get-MbtGuiProp $info 'Updated'
    if ($started -is [datetime]) { $facts += , @('Started', $started.ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)) }
    if ($updated -is [datetime]) { $facts += , @('Last sign of life', $updated.ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)) }
    if ($facts.Count) { $left.Add((New-GuiFacts $facts)) }
    $leftCard = New-GuiCard -Title 'The job' -Right $pill -Content $left.ToArray()
    $right = [Collections.Generic.List[object]]::new()
    $right.Add((New-GuiText ([string](Get-MbtGuiProp $info 'Heading' 'Continue the job')) 'Body'))
    if ($problem) { $right.Add((New-GuiMessage -Kind bad -Icon x -Text $problem)) }
    else {
        $right.Add((New-MbtGuiResumeList -Heading 'Already done, and not done again' -Icon check -Brush MbtSuccess -Lines @(Get-MbtGuiProp $info 'Already' @())))
        $right.Add((New-MbtGuiResumeList -Heading 'Checked again' -Icon refresh -Brush MbtBrandText -Lines @(Get-MbtGuiProp $info 'Again' @())))
        $from = [string](Get-MbtGuiProp $info 'From' '')
        if ($from) { $right.Add((New-MbtGuiResumeList -Heading 'Where it restarts' -Icon play -Brush MbtBrandText -Lines @($from))) }
        foreach ($note in @(Get-MbtGuiProp $info 'Notes' @())) { $right.Add((New-GuiMessage -Kind info -Icon info -Text ([string]$note))) }
        if ((Get-MbtGuiProp $info 'Reason' '') -eq 'archive-limit' -and [string](Get-MbtGuiProp $s.Resume.Request 'Source' '') -ne 'cli') { $right.Add((New-MbtGuiNoLimitOption)) }
        if ((Get-MbtGuiProp $s 'SrcKind' 'cloud') -eq 'onprem' -and (Get-MbtGuiProp $s 'SrcAccount' 'windows') -eq 'other') { $right.Add((New-GuiMessage -Kind info -Icon shield -Text "**Password.** This job reads the Exchange Server $(Get-MbtGuiServerHost $s.SrcServer) as $($s.SrcUser). Its password was never saved: Continue asks for it again.")) }
    }
    $rightCard = New-GuiCard -Title 'When you press Continue' -Content $right.ToArray()
    $back = New-GuiButton -Text 'Back to the jobs' -Icon refresh -OnClick { $s = $script:Gui.S; $s.Resume = $null; $s.Task = $null; $s.Sel = $null; $s.Step = 1; Show-MbtGuiPage }
    Set-MbtGuiActions -Back $false -Left $back -Footer $(if ($problem) { 'This job cannot be continued from here.' } else { 'Nothing starts before you press Continue. Everything done so far is kept.' }) -Label 'Continue' -Icon play -Enabled (-not $problem) -OnClick { Start-MbtGuiResumeRun }
    return (New-GuiStack @((New-GuiText 'Resume this job' 'H2'), (New-GuiTwoColumns -Left $leftCard -Right $rightCard -LeftWidth 380)))
}

function Start-MbtGuiResumeRun {
    <# Continue on the Resume view: the recorded command again, in the same job folder, so only what is left is done. #>
    $g = $script:Gui; $s = $g.S
    $resume = $s.Resume
    if (-not $resume) { return }
    # a job that reads an Exchange Server as another account: its password was never saved, so it is asked for again
    if ((Get-MbtGuiProp $s 'SrcKind' 'cloud') -eq 'onprem' -and (Get-MbtGuiProp $s 'SrcAccount' 'windows') -eq 'other' -and -not (Get-MbtGuiSourceSecret -S $s)) {
        Show-MbtGuiSourcePasswordDialog -User ([string]$s.SrcUser) -Server ([string]$s.SrcServer) -OnSecret { Start-MbtGuiResumeRun }
        return
    }
    $Entry = $resume.Entry; $req = $resume.Request
    $s.Resume = $null
    if ($g.Engine.Name -eq 'Fake' -and (Get-MbtGuiProp $Entry 'ResumeDemo')) { & $Entry.ResumeDemo; return }
    if (-not $req) { return }
    $job = New-MbtGuiJob -WorkFolder $s.WorkFolder -Task $s.Task -EntryScript $g.EntryScript -StorePath ([string](Get-MbtGuiProp $req 'StorePath' '')) -SelectionFiles @(Get-MbtGuiProp $req 'SelectionFiles' @()) -JobName ([string](Get-MbtGuiProp $req 'JobName' ''))
    $job.Folder = $Entry.Folder
    foreach ($k in 'EventsPath', 'StopPath', 'StatusPath', 'StdOut', 'StdErr') { $job[$k] = Join-Path $Entry.Folder (Split-Path $job[$k] -Leaf) }
    if (Test-Path -LiteralPath $job.StopPath) { Remove-Item -LiteralPath $job.StopPath -Force }
    # the events of the earlier runs stay in the file (with their result): the new run reads only what the new process writes
    $job.Offset = $(if (Test-Path -LiteralPath $job.EventsPath) { (Get-Item -LiteralPath $job.EventsPath).Length } else { 0L })
    if ([string](Get-MbtGuiProp $req 'Source' '') -eq 'cli') {
        # a job of the command line runs again by its name: the recorded command, in the folder it ran in
        $job.ResumeArguments = @('-ResumeJob', [string]$Entry.Name, '-WorkFolder', $s.WorkFolder, '-StopFile', $job.StopPath, '-NoPrompt')
        $job.Queue.Enqueue([pscustomobject]@{ Title = 'Continue'; Arguments = $job.ResumeArguments })
    } else {
        foreach ($c in @($req.Commands)) { $job.Queue.Enqueue([pscustomobject]@{ Title = 'Continue'; Arguments = $(if ('-ArchiveStopGB' -in @($c)) { @($c) } else { @($c) + @(Get-MbtGuiLimitArguments -S $s) }) }) }
    }
    $g.Job = $job; $g.Run = New-MbtGuiRun -Task $s.Task -Title ([string]$req.Title) -Unit (Get-MbtGuiRunUnit)
    $g.Run.Resumed = $true
    $g.Run.Dirty = $true
    $null = Start-MbtGuiProcess -Job $job
    Set-MbtGuiStep ($script:Flows[$s.Task].IndexOf('run'))
}

#endregion

#region Run page ------------------------------------------------------------------------------------------------

function Get-MbtGuiSelectedStep {
    <# The step shown in the middle column: the one clicked, else the first that runs, else the first. #>
    param($Run, $S)
    if ($null -ne $S.RStep) { return [int]$S.RStep }
    for ($i = 0; $i -lt $Run.Steps.Count; $i++) { if ($Run.Steps[$i].State -eq 'running') { return $i } }
    return 0
}

function Get-MbtGuiStepTone {
    param($Step, [string]$RunState)
    switch ($Step.State) {
        'done' { return @('ok', 'check') }
        'failed' { return @('bad', 'x') }
        'running' { if ($RunState -in 'sleep', 'stopped') { return @('warn', 'pause') } else { return @('run', 'play') } }
        default { return @('', 'clock') }
    }
}

function Get-MbtGuiRunStepControl {
    <# The button the icon of the running step becomes: 'pause' while the job runs (when the Stop button of the action bar is shown), 'resume' once it is stopped (when Continue is shown), $null otherwise. #>
    param($Run)
    if ($Run.State -eq 'stopped') { return 'resume' }
    if ($Run.State -in 'running', 'sleep', 'decision' -and -not $Run.StopRequested -and -not $Run.Result) { return 'pause' }
    return $null
}

function New-MbtGuiStepControlButton {
    <# The pause or resume button in the place of the icon of the running step: a small icon button, reachable with the keyboard. Pause opens the dialog of Stop and keep progress; Resume does what Continue does. #>
    param([ValidateSet('pause', 'resume')][string]$Kind, [string]$Brush)
    $btn = [Windows.Controls.Button]::new()
    $btn.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtIconButton')
    $text = if ($Kind -eq 'pause') { 'Pause (stop and keep progress)' } else { 'Resume (continue where it stopped)' }
    $btn.Content = New-GuiIcon $(if ($Kind -eq 'pause') { 'pause' } else { 'play' }) 13 $Brush
    $btn.ToolTip = $text
    $btn.VerticalAlignment = 'Top'; $btn.HorizontalAlignment = 'Left'
    $btn.Margin = [Windows.Thickness]::new(-4, -3, 0, 0)
    [Windows.Automation.AutomationProperties]::SetName($btn, $text)
    [Windows.Automation.AutomationProperties]::SetAutomationId($btn, $(if ($Kind -eq 'pause') { 'RunStepPause' } else { 'RunStepResume' }))
    if ($Kind -eq 'pause') { Add-MbtGuiHandler $btn 'Click' { Show-MbtGuiStopDialog } }
    else { Add-MbtGuiHandler $btn 'Click' { Invoke-MbtGuiContinue } }
    return $btn
}

function Get-MbtGuiStepSub {
    param($Step)
    if ($Step.State -eq 'waiting') { return $Step.Msg }
    if ($Step.Total -gt 0 -and $Step.State -eq 'running') { return (Format-MbtGuiFraction $Step.Done $Step.Total -Unit (Get-MbtGuiRunUnit)) }
    if ($Step.Msg) { return $Step.Msg }
    if ($Step.Total -gt 0) { return (Format-MbtGuiFraction $Step.Done $Step.Total -Unit (Get-MbtGuiRunUnit) -Finished) }
    return ''
}

function Get-MbtGuiStepHelp {
    param([string]$Task, [string]$Id, [string]$Title)
    if ($Task -eq 'repair') {
        $folder = $script:Gui.S.RpKind -eq 'folder'
        switch ($Id) {
            { $_ -in 'check', 'before' } { return $(if ($folder) { 'Reads each PST file from its beginning to its end and notes what is wrong. A file checked earlier and not changed since is not read again. Nothing is changed.' } else { 'Reads the file from its beginning to its end and notes what is wrong. Nothing is changed.' }) }
            'scan' { return 'Reads every folder and message that can still be read in the damaged file.' }
            'write' { return $(if ($folder) { 'Writes a new, clean PST for each damaged file, in the folder you chose, and checks it. Your own files are not touched.' } else { 'Writes a new, clean PST with what could be read. The damaged original is not touched.' }) }
            'after' { return 'Reads the new file in the same way, to be sure it is clean.' }
        }
    }
    switch -Regex ("$Id $Title") {
        '^resume|Resume: reading' { return 'Reads what the earlier run of this job already did (the store, the journal or the manifest it keeps), so that only what is left is done. Nothing is changed.' }
        '^tree|Read the folder tree' { return 'Reads the folders of the mailbox, 4 requests at a time. A mailbox with thousands of folders takes a minute or two. Nothing is changed.' }
        '^list|List the items' { return 'Lists the items of the folders you chose, so that the number and the size are known before they are downloaded. With a period, only the messages received in it are kept (the arrival date for what has no received date).' }
        '^verify|Check the downloads' { return 'Each item was checked against its fingerprint when it arrived in the store. Nothing else to do.' }
        '^check|Verify the export store' { return 'The second part begins: the store that was just filled is opened and verified before anything is written into the other mailbox.' }
        '^folders|Create the folders' { return 'Creates the folders that are missing in the mailbox that receives the copy. A folder that exists is used as it is; none is renamed or deleted.' }
        '^final|Final check' { return 'Counts what is done in the job, the earlier runs included. The job is complete when every item is done.' }
        'send|Send the items' { return 'Reads each message and sends it to the mailbox. Only creates; never deletes or replaces.' }
        'reconcile|uncertain' { return 'When Microsoft did not answer, we cannot know if an item arrived. We look in the folder and decide for each one.' }
        'download|Download' { return 'Downloads the items, 20 at a time, and checks each against its fingerprint. An item that fails is tried again.' }
        'write|Write the new file' { return 'Writes the PST files with the real folder tree. A message is never cut in two.' }
        default { return 'Click a step to see what it does.' }
    }
}

function New-MbtGuiRunHead {
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    $st = $run.State
    $pill = switch ($st) { 'running' { New-GuiPill 'Running' 'run' } 'sleep' { New-GuiPill 'Resumed after sleep' 'warn' } 'stopped' { New-GuiPill 'Stopped' 'warn' } 'decision' { New-GuiPill 'Needs a decision' 'warn' } default { New-GuiPill 'Finishing' 'run' } }
    $frac = if ($run.BytesTotal -gt 0) { $run.Bytes / $run.BytesTotal } elseif ($run.Total -gt 0) { $run.Done / $run.Total } else { 0 }
    $bar = New-GuiProgressBar -Fraction $frac -Tone $(if ($st -in 'running', 'finishing') { 'run' } else { 'warn' }) -Height 8
    $dock = [Windows.Controls.DockPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($pill, 'Right'); $pill.Margin = [Windows.Thickness]::new(12, 0, 0, 0); $dock.Children.Add($pill) | Out-Null
    $title = New-GuiText $run.Title 'Big' -NoWrap; $title.TextTrimming = 'CharacterEllipsis'; $dock.Children.Add($title) | Out-Null
    $kp = [Windows.Controls.WrapPanel]::new(); $kp.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $kpi = { param($text) $t = New-GuiText $text 'Muted' -NoWrap; $t.FontSize = 13; $t.Margin = [Windows.Thickness]::new(0, 0, 22, 2); $kp.Children.Add($t) | Out-Null }
    $preparing = Get-MbtGuiPreparingText $run
    if ($preparing) { & $kpi **Preparing** } else { & $kpi ((Format-MbtGuiProgressOf $run.Done $run.Total $run.Unit) -replace '^([\d,]+)', '**$1**') }
    if ($run.BytesTotal -gt 0) { & $kpi ((Format-MbtGuiBytesOf $run.Bytes $run.BytesTotal) -replace '^(\S+ \S+)', '**$1**') }
    $elapsed = if ($run.Started) { Format-MbtGuiDuration (([datetime]::UtcNow - $run.Started).TotalSeconds) } else { '0 s' }
    if ($run.LastEvent -and $run.Started -and $run.State -in 'stopped') { $elapsed = Format-MbtGuiDuration (($run.LastEvent - $run.Started).TotalSeconds) }
    & $kpi ("Elapsed **$elapsed**")
    if ($run.Waits.Count -gt 0) { & $kpi ("Microsoft slowed us down **$(Format-MbtGuiQuantity $run.Waits.Count 'time')** ($(Format-MbtGuiDuration $run.Waits.Seconds -WithSeconds) waited)") }
    $items = [Collections.Generic.List[object]]::new()
    foreach ($x in @($dock, $bar, $kp)) { $items.Add($x) }
    $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    if ($run.Waits.Active -and $run.Waits.Active.Reason -eq 'throttle') {
        $items.Add((New-GuiMessage -Kind info -Icon info -Text "Microsoft asks us to slow down. Waiting $(Format-MbtGuiQuantity ([math]::Round($run.Waits.Active.Seconds)) 'second'). This is normal."))
    }
    if ($preparing) { $items.Add((New-GuiMessage -Kind info -Icon info -Text $preparing)) }
    switch ($st) {
        'sleep' {
            $from = if ($run.Sleep.From) { $run.Sleep.From.ToLocalTime().ToString('HH:mm') } else { '?' }; $to = if ($run.Sleep.To) { $run.Sleep.To.ToLocalTime().ToString('HH:mm') } else { '?' }
            $items.Add((New-GuiMessage -Kind warn -Icon moon -Text "**This PC slept from $from to $to.** The job paused and has now started again. The time left is being measured again; it shows after about 10 minutes."))
        }
        'stopped' {
            $items.Add((New-GuiMessage -Kind info -Icon pause -Text "**Stopped by you.** $(Format-MbtGuiProgressOf $run.Done $run.Total $run.Unit) $(Get-MbtGuiPlural $(if ($run.Done -gt $run.Total) { $run.Done } else { $run.Total }) 'is' 'are') done. Press **Continue** to do only what is left."))
        }
        default {
            $eta = Get-MbtGuiEta -Run $run -Task $(if ($s.Task -eq 'mailcopy') { if ($run.ImportHalf) { 'import' } else { 'export' } } else { $s.Task })
            if ($eta.State -eq 'ready') { $e = New-GuiText ("**$($eta.Text)**") 'Body'; $e.FontSize = 13; $e.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $b2 = New-GuiText $eta.Basis 'Small'; $b2.Margin = [Windows.Thickness]::new(0, 2, 0, 0); $items.Add((New-GuiStack @($e, $b2))) }
            elseif ($eta.State -eq 'measuring') { $e = New-GuiText "**Measuring...** $($eta.Basis)" 'Body'; $e.FontSize = 13; $e.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $items.Add($e) }
        }
    }
    if ($run.Waits.Active -and $run.Waits.Active.Reason -eq 'network') { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text 'We cannot reach Microsoft. Trying again every 30 seconds. Check your internet connection.')) }
    $head = New-GuiCard -Content $items.ToArray()
    $head.Margin = [Windows.Thickness]::new(0, 0, 0, 12)
    return $head
}

function New-MbtGuiDecisionPanel {
    $run = $script:Gui.Run
    if (-not $run.Decisions.Count) { return $null }
    $d = $run.Decisions[0]
    $title = New-GuiStack @((New-GuiIcon warn 14 'MbtCaution'), (New-GuiText (Format-MbtGuiDecisionTitle $run.Decisions.Count) 'Title')) -Orientation Horizontal
    $title.Children[0].Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    $btns = [Windows.Controls.WrapPanel]::new(); $btns.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $btns.Children.Add((New-GuiButton -Text 'It arrived: mark done' -Small -OnClick { Show-MbtGuiDecisionDialog $d 'arrived' }.GetNewClosure())) | Out-Null
    $btns.Children.Add((New-GuiButton -Text 'It did not arrive: send again' -Small -OnClick { Show-MbtGuiDecisionDialog $d 'again' }.GetNewClosure())) | Out-Null
    $btns.Children.Add((New-GuiButton -Text 'Decide later' -Small -OnClick { })) | Out-Null
    $card = New-GuiCard -Content @($title, (New-GuiText $d.Msg 'Body'), $btns, (New-GuiText 'The job goes on with the other items. It finishes as "needs a decision" until this is settled.' 'Hint')) -BorderKey 'MbtCaution'
    $card.Margin = [Windows.Thickness]::new(0, 0, 0, 12)
    return $card
}

function Show-MbtGuiDecisionDialog {
    param($Decision, [ValidateSet('arrived', 'again')][string]$Choice)
    if ($Choice -eq 'arrived') {
        Show-MbtGuiDialog -Title 'Mark it as done?' -Body 'You are telling us the item is already in the folder. We will not send it again.' -Buttons @(@{ Text = 'Cancel' }, @{ Text = 'It arrived: mark done'; Accent = $true; Action = { Resolve-MbtGuiDecision $Decision 'Imported' }.GetNewClosure() })
    } else {
        Show-MbtGuiDialog -Title 'Send it again?' -Body 'If the item did arrive after all, the mailbox will hold it twice. Use this only when you looked in the folder and it is not there.' -Buttons @(@{ Text = 'Cancel' }, @{ Text = 'Send it again'; Accent = $true; Action = { Resolve-MbtGuiDecision $Decision 'NotImported' }.GetNewClosure() })
    }
}

function Resolve-MbtGuiDecision {
    <# Settles one uncertain item (engine: -Mode Status -ResolveUnknown <importKey> -As Imported|NotImported). The job keeps going; the row leaves the list. #>
    param($Decision, [string]$As)
    $g = $script:Gui; $run = $g.Run
    $null = $run.Decisions.Remove($Decision)
    if (-not $run.Decisions.Count -and $run.State -eq 'decision') { $run.State = 'running' }
    $run.Dirty = $true
    if ($g.Engine.Name -ne 'Fake' -and $g.Job -and $g.Job.Exited) {
        $args = @('-NoProfile', '-NonInteractive', '-File', $g.EntryScript, '-Mode', 'Status', '-StorePath', $g.Job.StorePath, '-ResolveUnknown', [string]$Decision.Key, '-As', $As, '-UserPrincipalName', $g.S.Mailbox) + @(Get-MbtGuiAuthArguments -S $g.S)
        Start-MbtGuiDetached -Argument $args
    }
    Sync-MbtGuiRunPage
}

function New-MbtGuiStepsColumn {
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    $sel = Get-MbtGuiSelectedStep $run $s
    $stack = [Windows.Controls.StackPanel]::new()
    $g.RunStepControl = $null
    $i = 0
    if (-not $run.Steps.Count -and -not $run.Result) {
        $first = New-GuiStack @((New-GuiIcon play 13 'MbtBrandText'), (New-GuiText $(if ($run.Resumed) { 'Resume: reading what is already done' } else { 'Starting the task...' }) 'Body')) -Orientation Horizontal
        $first.Children[0].Margin = [Windows.Thickness]::new(0, 2, 8, 0)
        $stack.Children.Add($first) | Out-Null
    }
    foreach ($step in $run.Steps) {
        $tone = Get-MbtGuiStepTone $step $run.State
        $btn = [Windows.Controls.Primitives.ToggleButton]::new(); $btn.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtPick')
        $btn.IsChecked = ($i -eq $sel); $btn.Tag = $i; $btn.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
        $grid = [Windows.Controls.Grid]::new()
        foreach ($w in 26, '*', 'Auto') { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } elseif ($w -eq 'Auto') { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new($w) }; $grid.ColumnDefinitions.Add($cd) }
        foreach ($r in 1..3) { $grid.RowDefinitions.Add([Windows.Controls.RowDefinition]::new()) }
        $brush = switch ($tone[0]) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } 'bad' { 'MbtCritical' } 'run' { 'MbtBrandText' } default { 'TextFillColorTertiaryBrush' } }
        $control = if ($step.State -eq 'running' -and -not $g.RunStepControl) { Get-MbtGuiRunStepControl $run } else { $null }
        if ($control) { $ic = New-MbtGuiStepControlButton -Kind $control -Brush $brush; $g.RunStepControl = $ic }
        else { $ic = New-GuiIcon $tone[1] 13 $brush; $ic.VerticalAlignment = 'Top'; $ic.Margin = [Windows.Thickness]::new(0, 2, 0, 0) }
        [Windows.Controls.Grid]::SetRowSpan($ic, 2)
        $tt = New-GuiText ("$($i + 1). $($step.Title)") 'Body'; $tt.FontSize = 13; $tt.FontWeight = [Windows.FontWeights]::SemiBold; [Windows.Controls.Grid]::SetColumn($tt, 1)
        $tm = ''
        if ($step.Started) { $end = if ($step.Finished) { $step.Finished } else { [datetime]::UtcNow }; if ($step.State -in 'done', 'failed') { $tm = Format-MbtGuiDuration (($end - $step.Started).TotalSeconds) } }
        $tmb = New-GuiText $tm 'Small' -NoWrap; [Windows.Controls.Grid]::SetColumn($tmb, 2)
        $sub = New-GuiText (Get-MbtGuiStepSub $step) 'Small'; $sub.Margin = [Windows.Thickness]::new(0); [Windows.Controls.Grid]::SetRow($sub, 1); [Windows.Controls.Grid]::SetColumn($sub, 1); [Windows.Controls.Grid]::SetColumnSpan($sub, 2)
        $grid.Children.Add($ic) | Out-Null; $grid.Children.Add($tt) | Out-Null; $grid.Children.Add($tmb) | Out-Null; $grid.Children.Add($sub) | Out-Null
        if ($step.State -eq 'running') {
            $frac = if ($step.Total -gt 0) { $step.Done / $step.Total } else { 0 }
            $pb = New-GuiProgressBar -Fraction $frac -Tone $(if ($run.State -in 'sleep', 'stopped') { 'warn' } else { 'run' }); $pb.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
            [Windows.Controls.Grid]::SetRow($pb, 2); [Windows.Controls.Grid]::SetColumn($pb, 1); [Windows.Controls.Grid]::SetColumnSpan($pb, 2)
            $grid.Children.Add($pb) | Out-Null
        }
        $btn.Content = $grid
        Add-MbtGuiHandler $btn 'Click' { param($sender, $e) $script:Gui.S.RStep = [int]$sender.Tag; $script:Gui.S.RObj = $null; Sync-MbtGuiRunPage -Force }
        $stack.Children.Add($btn) | Out-Null
        $i++
    }
    return (New-GuiCard -Title 'Steps' -Info 'all known before the start' -Content @($stack))
}

function Get-MbtGuiRunObject {
    <# What the Run page lists for a step: the folders of the step, or, for a folder of PST files, the files found that need something (50 at most). #>
    param($Step)
    $run = $script:Gui.Run
    if ((Get-MbtGuiRunUnit) -eq 'file') {
        $root = ([string]$script:Gui.S.RpPath).TrimEnd('\') + '\'
        foreach ($i in ($run.Items | Select-Object -First 50)) {
            $what = if ($i.State -eq 'repaired') { @('Repaired', "The copy is clean ($($i.Msg)).") } else { ConvertTo-MbtGuiPstStateText -State $i.Detail -Text $i.Msg }
            @{ Key = $(if ($i.Key.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $i.Key.Substring($root.Length) } else { $i.Key }); Step = $i.Step; State = $i.State; Tone = $i.Tone; Done = 0L; Total = 0L; Msg = $what[0]; Detail = $what[1] }
        }
        return
    }
    $objs = @($run.Objects | Where-Object { -not $Step -or $_.Step -eq $Step.Id -or -not $_.Step })
    if (-not $objs.Count) { $objs = @($run.Objects) }
    $objs
}

function New-MbtGuiObjectRows {
    param($Objects, [int]$Selected)
    $stack = [Windows.Controls.StackPanel]::new()
    $i = 0
    foreach ($o in $Objects) {
        $btn = [Windows.Controls.Primitives.ToggleButton]::new(); $btn.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtPick')
        $btn.Padding = [Windows.Thickness]::new(4, 7, 4, 7); $btn.IsChecked = ($i -eq $Selected); $btn.Tag = $i
        $grid = [Windows.Controls.Grid]::new()
        foreach ($w in 24, '*', 'Auto') { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } elseif ($w -eq 'Auto') { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new($w) }; $grid.ColumnDefinitions.Add($cd) }
        $gl = switch ($o.Tone) { 'ok' { 'check' } 'warn' { 'warn' } 'bad' { 'x' } 'run' { 'play' } default { 'clock' } }
        $brush = switch ($o.Tone) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } 'bad' { 'MbtCritical' } 'run' { 'MbtBrandText' } default { 'TextFillColorTertiaryBrush' } }
        $ic = New-GuiIcon $gl 12 $brush
        $name = New-GuiText $o.Key 'Body' -NoWrap; $name.FontSize = 13; $name.TextTrimming = 'CharacterEllipsis'; [Windows.Controls.Grid]::SetColumn($name, 1)
        $right = if ($o.Msg) { $o.Msg } elseif ($o.Total -gt 0) { Format-MbtGuiFraction $o.Done $o.Total -Finished:($o.Tone -eq 'ok') } else { '' }
        $rt = New-GuiText $right 'Small' -NoWrap; $rt.Margin = [Windows.Thickness]::new(8, 0, 0, 0); [Windows.Controls.Grid]::SetColumn($rt, 2)
        $grid.Children.Add($ic) | Out-Null; $grid.Children.Add($name) | Out-Null; $grid.Children.Add($rt) | Out-Null
        $btn.Content = $grid
        Add-MbtGuiHandler $btn 'Click' { param($sender, $e) $script:Gui.S.RObj = [int]$sender.Tag; Sync-MbtGuiRunPage -Force }
        $stack.Children.Add($btn) | Out-Null
        $i++
    }
    return $stack
}

function New-MbtGuiStepDetailsColumn {
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    $selIdx = Get-MbtGuiSelectedStep $run $s
    $step = if ($run.Steps.Count -gt $selIdx) { $run.Steps[$selIdx] } else { $null }
    $pill = if ($step) { switch ($step.State) { 'done' { New-GuiPill 'Done' 'ok' } 'running' { New-GuiPill 'Running' 'run' } 'failed' { New-GuiPill 'Failed' 'bad' } default { New-GuiPill 'Waiting' '' } } } else { $null }
    $objs = @(Get-MbtGuiRunObject $step)
    $files = (Get-MbtGuiRunUnit) -eq 'file'
    $content = [Collections.Generic.List[object]]::new()
    $help = New-GuiText (Get-MbtGuiStepHelp $s.Task $(if ($step) { $step.Id } else { '' }) $(if ($step) { $step.Title } else { '' })) 'Hint'; $help.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    $content.Add($help)
    if ($files -and $step -and $step.State -eq 'running' -and $step.Msg) { $content.Add((New-GuiText "Now: **$($step.Msg)**" 'Body' -Margin '0,0,0,6')) }
    $lbl = New-GuiText ($(if ($files) { 'FILES TO LOOK AT ' } else { 'FOLDERS ' }) + [char]0x00B7 + ' click one for details') 'Small'; $lbl.Margin = [Windows.Thickness]::new(0, 6, 0, 2)
    $content.Add($lbl)
    if ($files -and -not $objs.Count) { $content.Add((New-GuiText 'None so far.' 'Muted')) }
    $selObj = if ($null -ne $s.RObj) { [int]$s.RObj } else { -1 }
    $content.Add((New-MbtGuiObjectRows -Objects $objs -Selected $selObj))
    if ($s.Task -eq 'import' -or ($s.Task -eq 'mailcopy' -and $run.ImportHalf)) { $content.Add((New-GuiMessage -Kind info -Icon info -Text '**Why is it slow?** Microsoft accepts only a few GiB per hour into one mailbox. The tool waits exactly as long as Microsoft asks. This is normal.')) }
    $logStack = [Windows.Controls.StackPanel]::new()
    foreach ($l in ($run.Log | Select-Object -First 40)) {
        $row = [Windows.Controls.Grid]::new()
        foreach ($w in 48, 20, '*') { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new($w) }; $row.ColumnDefinitions.Add($cd) }
        $tm = New-GuiText $(if ($l.T) { ([datetime]$l.T).ToLocalTime().ToString('HH:mm') } else { '' }) 'Small' -NoWrap; $tm.Margin = [Windows.Thickness]::new(0); Set-MbtGuiResource $tm ([Windows.Controls.TextBlock]::ForegroundProperty) 'TextFillColorTertiaryBrush'
        $gn = switch ($l.Kind) { 'ok' { 'check' } 'warn' { 'warn' } 'bad' { 'x' } default { 'play' } }
        $gb = switch ($l.Kind) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } 'bad' { 'MbtCritical' } default { 'MbtBrandText' } }
        $gi = New-GuiIcon $gn 11 $gb; [Windows.Controls.Grid]::SetColumn($gi, 1)
        $tx = New-GuiText $l.Text 'Body'; $tx.FontSize = 12; [Windows.Controls.Grid]::SetColumn($tx, 2)
        $row.Children.Add($tm) | Out-Null; $row.Children.Add($gi) | Out-Null; $row.Children.Add($tx) | Out-Null
        $row.Margin = [Windows.Thickness]::new(0, 0, 0, 3)
        $logStack.Children.Add($row) | Out-Null
    }
    if (-not $run.Log.Count) { $logStack.Children.Add((New-GuiText 'Nothing yet.' 'Hint')) | Out-Null }
    $more = New-GuiMore -Summary 'Activity log' -Content @($logStack) -Open:([bool]$s.LogOpen)
    Add-MbtGuiHandler $more 'Expanded' { $script:Gui.S.LogOpen = $true }
    Add-MbtGuiHandler $more 'Collapsed' { $script:Gui.S.LogOpen = $false }
    $content.Add($more)
    return (New-GuiCard -Title $(if ($step) { $step.Title } else { 'Details' }) -Right $pill -Content $content.ToArray())
}

function New-MbtGuiObjectDetailsColumn {
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    $items = [Collections.Generic.List[object]]::new()
    $selIdx = Get-MbtGuiSelectedStep $run $s
    $step = if ($run.Steps.Count -gt $selIdx) { $run.Steps[$selIdx] } else { $null }
    $objs = @(Get-MbtGuiRunObject $step)
    $files = (Get-MbtGuiRunUnit) -eq 'file'
    $o = $null
    if ($null -ne $s.RObj -and $s.RObj -lt $objs.Count) { $o = $objs[[int]$s.RObj] }
    elseif ($null -eq $s.RObj) { $o = $objs | Where-Object { $_.Tone -in 'warn', 'bad' } | Select-Object -First 1 }
    if (-not $o) { $items.Add((New-GuiText $(if ($files) { 'Click a file of the list to read what it needs.' } else { 'Click a step or a folder to read what it does.' }) 'Muted')); return (New-GuiCard -Title 'Details' -Content $items.ToArray()) }
    $h = New-GuiText $o.Key 'Body'; $h.FontWeight = [Windows.FontWeights]::SemiBold; $items.Add($h)
    if ($files) {
        $items.Add((New-GuiFacts @(, @('State', $o.Msg)))); $items.Add((New-GuiText $o.Detail 'Body'))
        return (New-GuiCard -Title 'Details' -Content $items.ToArray())
    }
    $rel = @($run.Items | Where-Object { $_.Step -eq $o.Step -and ($_.Detail -eq $o.Key -or $_.Key -like "$($o.Key)*") -or $_.Detail -eq $o.Key })
    if ($o.State -in 'notready', 'not-ready') {
        $items.Add((New-GuiMessage -Kind warn -Icon warn -Text '**Not ready.** Microsoft is still moving this folder inside the archive, so it cannot be read yet. It is kept on the list. Press **Continue** later (the same day is usually enough).'))
    } elseif ($o.Tone -eq 'bad' -or $o.State -eq 'refused') {
        $items.Add((New-GuiText $(if ($o.Msg) { $o.Msg } else { 'Microsoft refused it. Nothing was created.' }) 'Hint'))
    } elseif ($rel.Count) {
        $items.Add((New-GuiText "$(Format-MbtGuiQuantity $rel.Count 'item') $(Get-MbtGuiPlural $rel.Count 'was' 'were') sent but Microsoft did not answer. We are looking in the folder to see if $(Get-MbtGuiPlural $rel.Count 'it' 'they') arrived." 'Hint'))
        $rows = @(foreach ($r in $rel) { , @($r.Key, (New-GuiPill $(if ($r.State -eq 'decision') { 'Two matches' } else { 'Checking' }) 'warn')) })
        $items.Add((New-GuiTable -Headers @('Item', 'State') -Rows @($rows) -Widths @('*', 'Auto')))
    } else {
        $stateWord = switch ($o.Tone) { 'ok' { 'Done' } 'run' { 'Running' } 'warn' { 'Needs attention' } default { 'Waiting' } }
        $items.Add((New-GuiFacts @(@('Progress', $(if ($o.Msg) { $o.Msg } else { Format-MbtGuiFraction $o.Done $o.Total -Finished:($o.Tone -eq 'ok') })), @('State', $stateWord))))
        if ($o.Msg -and $o.Tone -eq 'warn') { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text $o.Msg)) }
    }
    return (New-GuiCard -Title 'Details' -Content $items.ToArray())
}

function Build-MbtGuiRunPage {
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    if (-not $run) { $run = New-MbtGuiRun -Task $s.Task; $g.Run = $run }
    $g.RunHeadHolder = [Windows.Controls.ContentControl]::new()
    $g.RunDecisionHolder = [Windows.Controls.ContentControl]::new()
    $g.RunCols = [Windows.Controls.Grid]::new()
    foreach ($w in '264', '12', '*', '12', '300') { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new([double]$w) }; $g.RunCols.ColumnDefinitions.Add($cd) }
    $g.RunStepsHolder = [Windows.Controls.ContentControl]::new(); $g.RunMidHolder = [Windows.Controls.ContentControl]::new(); $g.RunDetailHolder = [Windows.Controls.ContentControl]::new()
    [Windows.Controls.Grid]::SetColumn($g.RunMidHolder, 2); [Windows.Controls.Grid]::SetColumn($g.RunDetailHolder, 4)
    $g.RunStepsHolder.VerticalAlignment = 'Top'; $g.RunMidHolder.VerticalAlignment = 'Top'; $g.RunDetailHolder.VerticalAlignment = 'Top'
    foreach ($h in $g.RunStepsHolder, $g.RunMidHolder, $g.RunDetailHolder) { $g.RunCols.Children.Add($h) | Out-Null }
    $page = New-GuiStack @($g.RunHeadHolder, $g.RunDecisionHolder, $g.RunCols)
    Sync-MbtGuiRunPage -Force
    return $page
}

function Sync-MbtGuiRunPage {
    <# The run page follows the model: each region is built again (cheap), the page itself is kept, so scroll and open sections stay. #>
    param([switch]$Force)
    $g = $script:Gui
    if ((Get-MbtGuiScreen) -ne 'run' -or -not $g.Run -or -not $g.ContainsKey('RunHeadHolder')) { return }
    $now = [datetime]::UtcNow
    if (-not $Force -and ($now - $g.LastEtaPaint).TotalMilliseconds -lt 400) { return }
    # a press of the mouse button is not interrupted by building the buttons again
    if (-not $Force -and [Windows.Input.Mouse]::LeftButton -eq 'Pressed') { return }
    $g.LastEtaPaint = $now
    $run = $g.Run
    $controlHadFocus = [bool]($g.ContainsKey('RunStepControl') -and $g.RunStepControl -and $g.RunStepControl.IsKeyboardFocused)
    $g.RunHeadHolder.Content = New-MbtGuiRunHead
    $g.RunDecisionHolder.Content = New-MbtGuiDecisionPanel
    $g.RunStepsHolder.Content = New-MbtGuiStepsColumn
    if ($controlHadFocus -and $g.RunStepControl) {
        $control = $g.RunStepControl
        [void]$control.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action] { [void]$control.Focus() }.GetNewClosure())
    }
    $g.RunMidHolder.Content = New-MbtGuiStepDetailsColumn
    $g.RunDetailHolder.Content = New-MbtGuiObjectDetailsColumn
    $run.Dirty = $false
    Update-MbtGuiRunActions
    # the taskbar button follows the run
    $info = $g.Window.TaskbarItemInfo
    if ($info) {
        $frac = if ($run.BytesTotal -gt 0) { $run.Bytes / $run.BytesTotal } elseif ($run.Total -gt 0) { $run.Done / $run.Total } else { 0 }
        $info.ProgressState = if ($run.Result) { 'None' } elseif ($run.State -in 'sleep', 'stopped') { 'Paused' } else { 'Normal' }
        $info.ProgressValue = [math]::Max(0.0, [math]::Min(1.0, [double]$frac))
    }
}

function Update-MbtGuiRunClock { if ($script:Gui.Run -and -not $script:Gui.Run.Result) { Sync-MbtGuiRunPage } }

function Update-MbtGuiRunActions {
    <# The action bar of the run: Stop and keep progress at the left while it runs, Continue when it is stopped. #>
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    $active = $run.State -in 'running', 'sleep', 'decision'
    $left = $null
    if ($active -and -not $run.StopRequested) {
        $left = New-GuiButton -Text 'Stop and keep progress' -Danger -Icon stop -OnClick { Show-MbtGuiStopDialog }
    } elseif ($run.StopRequested -and -not $run.Result) {
        $left = New-GuiText 'Stopping... the items in flight are finished first (seconds to a minute).' 'Small'
        $wait = Get-MbtGuiStopWait $g.Job
        if ($wait -ge ($script:Throughput.ForceStopMinutes * 60)) { $left = New-GuiButton -Text 'Force stop' -Danger -OnClick { Stop-MbtGuiProcessTree -Job $g.Job } }
    }
    $footer = if ($run.State -eq 'stopped') { 'Stopped. Nothing is lost.' } elseif ($active -and $s.Awake) { 'Keeping this PC awake. You can leave this window open and do other things.' } else { '' }
    if ($run.State -eq 'stopped') { Set-MbtGuiActions -Back $false -Footer $footer -Left $left -Label 'Continue' -Icon play -OnClick { Invoke-MbtGuiContinue } }
    else { Set-MbtGuiActions -Back $false -Footer $footer -Left $left }
    $g.C.Primary.Visibility = $(if ($run.State -eq 'stopped') { 'Visible' } else { 'Collapsed' })
}

function Show-MbtGuiStopDialog {
    Show-MbtGuiDialog -Title 'Stop this job?' -Body 'The items being sent right now are finished first (a few seconds to a minute). Everything done so far is kept. You can continue later: only what is left will be done.' -Buttons @(
        @{ Text = 'Keep running' }
        @{ Text = 'Stop and keep progress'; Danger = $true; Action = { $g = $script:Gui; Request-MbtGuiStop -Job $g.Job; $g.Run.StopRequested = $true; Sync-MbtGuiRunPage -Force } })
}

function Invoke-MbtGuiContinue {
    <# Continue: the same command again with the same store and job name: it does only what is left (Done items are skipped, items in flight are checked first). #>
    $g = $script:Gui; $s = $g.S
    if (-not $g.Job) { return }
    $job = $g.Job
    if (Test-Path -LiteralPath $job.StopPath) { Remove-Item -LiteralPath $job.StopPath -Force }
    $job.StopAsked = $null; $job.PartExit = $null
    # a job of the command line runs again by its name; the others are built again from the state of the console
    if ($job.ContainsKey('ResumeArguments') -and $job.ResumeArguments) { $job.Queue.Enqueue([pscustomobject]@{ Title = 'Continue'; Arguments = $job.ResumeArguments }) }
    else { foreach ($c in (Get-MbtGuiCommand -Task $s.Task -S $s -Job $job)) { $job.Queue.Enqueue($c) } }
    $g.Run = New-MbtGuiRun -Task $s.Task -Title (Get-MbtGuiRunTitle) -Unit (Get-MbtGuiRunUnit)
    $g.Run.Resumed = $true
    $s.RStep = $null; $s.RObj = $null
    $null = Start-MbtGuiProcess -Job $job
    Set-MbtGuiStep ($script:Flows[$s.Task].IndexOf('run'))
}

function Complete-MbtGuiRun {
    <# The result arrived: the Done page opens by itself (a run stopped by the user stays on the Run page, with Continue). #>
    $g = $script:Gui; $run = $g.Run; $s = $g.S
    if ($run.State -eq 'stopped') { $run.Dirty = $true; Sync-MbtGuiRunPage -Force; return }
    if ($s.Task -eq 'export' -and $s.Dest -eq 'pst' -and -not $s.KeepStore -and $run.Result.Exit -eq 0 -and $g.Job.StorePath -and (Test-Path -LiteralPath $g.Job.StorePath)) {
        try { Remove-Item -LiteralPath $g.Job.StorePath -Recurse -Force; Add-MbtGuiLog $run 'ok' 'The working store was removed, as you chose.' ([datetime]::UtcNow) } catch { Add-MbtGuiLog $run 'warn' "The working store could not be removed: $($_.Exception.Message)" ([datetime]::UtcNow) }
    }
    $s.Outcome = $run.State
    # report.json and report.csv are small and are written here; report.html of a big job takes about a minute, so the worker writes it while the Done page is usable ("Open the report" says so until it is there)
    try { $g.Reports = @(Write-MbtGuiRunReport -Run $run -Folder $g.Job.Folder -Task $s.Task -RepairDestination $(if ($s.RpKind -eq 'file') { $s.RpDest }) -NoHtml) } catch { Add-MbtGuiLog $run 'warn' "The report could not be written: $($_.Exception.Message)" ([datetime]::UtcNow) }
    $g.ReportState = 'writing'
    $work = $s.WorkFolder
    $reportDone = {
        param($path)
        $g.ReportState = 'ready'
        if ($path) { $g.Reports = @($g.Reports) + [string]$path }
        if ($g.ReportHint) { try { $g.ReportHint.Visibility = 'Collapsed' } catch { Write-Verbose "hint: $_" } }
        # this job is one more row of the overview of all the jobs (written by the worker, so the page does not wait for it)
        try { & $g.Engine.JobOverview $work { param($overview) } { param($message) Write-MbtGuiFault 'job overview' $message } } catch { Write-MbtGuiFault 'job overview' $_ }
    }.GetNewClosure()
    $reportFailed = { param($message) $g.ReportState = 'failed'; Write-MbtGuiFault 'job report' $message; try { $g.ReportHint.Text = "The report could not be written: $message"; $g.ReportHint.Visibility = 'Visible' } catch { Write-Verbose "hint: $_" } }.GetNewClosure()
    try { & $g.Engine.JobReport $g.Job.Folder $reportDone $reportFailed } catch { & $reportFailed $_.Exception.Message }
    Set-MbtGuiStep ($script:Flows[$s.Task].IndexOf('done'))
}

#endregion

#region Done page -----------------------------------------------------------------------------------------------

function Get-MbtGuiCount {
    param($Run, [string]$Name, $Default = 0)
    $c = $Run.Result.Counts
    if ($null -ne $c) { return (Get-MbtGuiProp $c $Name $Default) }
    return $Default
}

function Build-MbtGuiDonePage {
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    if (-not $run) { $run = New-MbtGuiRun -Task $s.Task; $run.State = 'complete'; $run.Result = @{ Exit = 0; Complete = $true; Counts = $null; Next = ''; Reason = '' }; $g.Run = $run }
    $k = $s.Task
    $o = $run.State
    $outcome = switch ($o) { 'complete' { 'complete' } 'decision-final' { 'decision' } 'error' { 'error' } 'refused' { 'refused' } default { 'partial' } }
    $verb = switch ($k) { 'import' { 'imported' } 'repair' { 'repaired' } 'copy' { 'copied' } 'mailcopy' { 'copied' } default { 'exported' } }
    $head = switch ($outcome) {
        'complete' { @{ Pill = 'ok'; Text = "Done. Everything was $verb."; Icon = 'check'; Label = 'Complete' } }
        { $_ -eq 'refused' -and (Get-MbtGuiCount $run 'filesLeftOut' 0) } { @{ Pill = 'warn'; Text = "Finished. $(Format-MbtGuiQuantity (Get-MbtGuiCount $run 'filesLeftOut' 0) 'PST file') could not be $verb."; Icon = 'warn'; Label = 'Finished, with files left out' }; break }
        { $_ -eq 'refused' -and $run.Result.Reason -eq 'damaged-items' } { $n = (Get-MbtGuiCount $run 'lost' 0) + (Get-MbtGuiCount $run 'partial' 0); @{ Pill = 'warn'; Text = "Finished. $(Format-MbtGuiQuantity $n 'message') of a damaged PST could not be read completely."; Icon = 'warn'; Label = 'Finished, with damaged messages' }; break }
        'refused' { $n = Get-MbtGuiCount $run 'refused' (Get-MbtGuiCount $run 'failed' 0); @{ Pill = 'warn'; Text = "Finished. $(Format-MbtGuiQuantity $n 'item') could not be $verb."; Icon = 'warn'; Label = 'Finished, with refused items' } }
        'decision' { @{ Pill = 'warn'; Text = 'Almost done. One item needs your decision.'; Icon = 'warn'; Label = 'Needs a decision' } }
        'error' { @{ Pill = 'bad'; Text = 'Stopped by an error.'; Icon = 'x'; Label = 'Error' } }
        default { @{ Pill = 'warn'; Text = 'Not finished. Nothing is lost.'; Icon = 'warn'; Label = $(if ($k -eq 'repair') { 'Stopped' } else { 'Resumable' }) } }
    }
    $folder = $k -eq 'repair' -and $s.RpKind -eq 'folder'
    if ($folder) { $head = Get-MbtGuiRepairFolderHead -Outcome $outcome -Head $head }
    elseif ($k -eq 'repair' -and $outcome -eq 'complete') {
        $kept = Get-MbtGuiCount $run 'recovered' 0; $part = Get-MbtGuiCount $run 'partial' 0; $lost = Get-MbtGuiCount $run 'lost' 0
        $head.Text = "Repair finished. $(Format-MbtGuiCount ($kept + $part)) of $(Format-MbtGuiQuantity ($kept + $part + $lost) 'message') kept."; $head.Label = 'Finished'
    }
    elseif ($k -eq 'repair' -and $outcome -eq 'refused') { $head.Text = 'Finished. The new file still has errors.'; $head.Label = 'Finished, errors remain' }
    elseif ($k -eq 'repair' -and $outcome -eq 'partial') { $head.Text = 'Stopped. No file was written.' }
    $body = switch ($k) { 'repair' { if ($folder) { New-MbtGuiRepairFolderDone $outcome } else { New-MbtGuiRepairDone $outcome } } 'import' { New-MbtGuiImportDone $outcome } 'copy' { New-MbtGuiCopyDone $outcome } 'mailcopy' { New-MbtGuiMailCopyDone $outcome } default { New-MbtGuiExportDone $outcome } }
    $title = New-GuiStack @((New-GuiIcon $head.Icon 18 $(switch ($head.Pill) { 'ok' { 'MbtSuccess' } 'bad' { 'MbtCritical' } default { 'MbtCaution' } })), (New-GuiText $head.Text 'Big' -NoWrap)) -Orientation Horizontal
    $title.Children[0].Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    $pill = New-GuiPill $head.Label $head.Pill
    $headRow = [Windows.Controls.DockPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($pill, 'Right'); $pill.Margin = [Windows.Thickness]::new(12, 0, 0, 0); $headRow.Children.Add($pill) | Out-Null
    $headRow.Children.Add($title) | Out-Null
    $card = New-GuiCard -Content (@($headRow) + @($body))
    Set-MbtGuiActions -Back $false -Label 'Start another task' -Secondary -OnClick { $g = $script:Gui; $g.S.Task = $null; $g.S.Sel = $null; $g.S.Step = 1; $g.Run = $null; $g.Job = $null; Show-MbtGuiPage }
    return (New-GuiStack @($card, (New-MbtGuiNextCard -Task $k -Outcome $outcome), (New-MbtGuiCommandLineCard -Task $k -Job $g.Job), (New-MbtGuiReportsCard)))
}
function Start-MbtGuiOpenOf {
    <# An export store goes to the Open task: its source is already chosen and read. #>
    param([Parameter(Mandatory)][string]$Path)
    $g = $script:Gui; $s = $g.S
    $s.OpSrc = 'store'; $s.OpPath = $Path; $s.OpInfo = $null
    $s.Task = 'open'; $s.Sel = 'open'
    $s.Step = $script:Flows.open.IndexOf('opFrom')
    Initialize-MbtGuiTask
    Open-MbtGuiSource -Use open
}

function Start-MbtGuiImportOf {
    <# What a task made (a PST, an export store) goes to the Import task: its source is already chosen and checked. #>
    param([Parameter(Mandatory)][ValidateSet('pst', 'store')][string]$Kind, [Parameter(Mandatory)][string]$Path)
    $g = $script:Gui; $s = $g.S
    $s.ImSrc = $Kind; $s.ImPath = $Path; $s.ImInfo = $null
    $s.Task = 'import'; $s.Sel = 'import'
    $s.Step = $script:Flows.import.IndexOf('imFrom')
    Initialize-MbtGuiTask
    Open-MbtGuiSource -Use import
}

function Get-MbtGuiNextSteps {
    <# What to do next, in one sentence, and the buttons to the logical next task. Task: export, import, repair, copy. Outcome: complete, partial, decision, error, refused. #>
    param([string]$Task, [string]$Outcome)
    $g = $script:Gui; $s = $g.S
    if ($Task -eq 'repair' -and $s.RpKind -eq 'folder' -and $Outcome -in 'complete', 'refused') { return (Get-MbtGuiRepairFolderNext) }
    $howTo = @{ Text = 'How to open the PST in Outlook'; Icon = 'open'; Action = { Open-MbtGuiHelp -Target Guide } }
    $again = @{ Text = 'Continue'; Icon = 'play'; Accent = $true; Action = { Invoke-MbtGuiContinue } }
    $retry = @{ Text = 'Try again'; Icon = 'refresh'; Accent = $true; Action = { Invoke-MbtGuiContinue } }
    $pstPath = switch ($Task) { 'repair' { $s.RpDest } default { [IO.Path]::Combine($s.OutFolder, $s.OutName) } }
    $importPst = @{ Text = 'Import into a mailbox'; Icon = 'up'; Accent = $true; Action = { Start-MbtGuiImportOf -Kind pst -Path $pstPath }.GetNewClosure() }
    switch ("$Task/$Outcome") {
        'export/complete' {
            if ($s.Dest -eq 'pst') { return @{ Text = 'The export is finished and every PST file was checked. Most people now put it into a mailbox, or open the PST in Outlook.'; Buttons = @($importPst, $howTo) } }
            $store = (New-MbtGuiRequest -Task export).StorePath
            return @{ Text = 'The export store is finished and checked. You can put it into a mailbox now.'; Buttons = @(@{ Text = 'Import into a mailbox'; Icon = 'up'; Accent = $true; Action = { Start-MbtGuiImportOf -Kind store -Path $store }.GetNewClosure() }) }
        }
        'export/partial' { return @{ Text = 'Press Continue (later, for a folder that is not ready): only what is left is done.'; Buttons = @($again); Steps = @('Press **Continue** now, or later for a folder that the service did not have ready (it says so above).', 'Only what is left is read again. The files already written stay as they are.') } }
        'import/complete' { return @{ Text = 'The items are in the mailbox. Open Outlook and look in the new folder; nothing that was there before was changed.'; Buttons = @(@{ Text = 'Import another file'; Icon = 'up'; Action = { $g = $script:Gui; $g.S.ImPath = ''; $g.S.ImInfo = $null; $g.S.Task = 'import'; $g.S.Sel = 'import'; $g.S.Step = $script:Flows.import.IndexOf('imFrom'); Initialize-MbtGuiTask; Show-MbtGuiPage } }) } }
        'import/partial' { return @{ Text = 'Press Continue: only what is left is done.'; Buttons = @($again); Steps = @('Press **Continue** now, or later: the job also waits in the Continue list of the first page, even after the console is closed.', 'Only what is left is done. No item is created twice.', 'Keep the source where it is until the job is complete.') } }
        'import/decision' { return @{ Text = 'Decide for each uncertain item above. When every one is decided, the job is finished.'; Buttons = @(); Steps = @('Look at each uncertain item above: Microsoft did not answer for it, so it may or may not be in the mailbox.', 'Open the target folder in Outlook and look for it (same subject, same date).', 'Press **It arrived: mark done** when you find it, else **It did not arrive: send again**: it is then added once more, and an item marked done is never added twice.') } }
        { $_ -eq 'import/refused' -and $g.Run -and (Get-MbtGuiCount $g.Run 'filesLeftOut' 0) } { return @{ Text = 'The job is finished, except for the files listed above.'; Buttons = @(); Steps = @('Read what each file needs: the list above says it, file by file.', 'Do it: free some disk space for a repair, for instance, or move the content of an old file into a new PST with Outlook.', 'Import the same files again: what is in the mailbox already is not sent twice.') } }
        { $_ -eq 'import/refused' -and $g.Run -and $g.Run.Result -and $g.Run.Result.Reason -eq 'damaged-items' } { return @{ Text = 'The job is finished: everything that can be read is in the mailbox.'; Buttons = @(); Steps = @('Look at the messages listed above: each line says what is missing.', 'Keep the damaged file: your own was not changed.', 'An older copy of the file, a backup for instance, may still hold them: import it too, with **Leave out the messages another PST has already given** ticked.') } }
        'import/refused' { return @{ Text = 'The job is finished. The refused items cannot be imported as they are: the list above says why, item by item.'; Buttons = @(); Steps = @('Read why each item was refused: the list above and the report say it item by item.', 'The usual reasons: an item bigger than the largest message the mailbox accepts, or an item damaged in the source.', 'Everything else is in the mailbox. Nothing needs to be run again for it.') } }
        'repair/complete' { return @{ Text = 'The repaired file is a new PST; your original was not touched. Open it in Outlook, or put what it holds into a mailbox.'; Buttons = @($importPst, $howTo) } }
        'repair/refused' { return @{ Text = 'The new file holds everything that could be read, and your original was not touched. Open the new file in Outlook, or put what it holds into a mailbox.'; Buttons = @($importPst, $howTo); Steps = @('Look at the messages listed above: each line says what is missing.', 'If too much is missing, repair the original again at the level **Salvage** (Repair level).', 'Keep the original.') } }
        'repair/partial' { return @{ Text = 'Start the repair again whenever you want.'; Buttons = @($again) } }
        'mailcopy/complete' {
            $ends = Get-MbtGuiMailCopyEnds
            $store = (New-MbtGuiRequest -Task mailcopy).StorePath
            $open = @{ Text = 'Open the store'; Icon = 'open'; Action = { Start-MbtGuiOpenOf -Path $store }.GetNewClosure() }
            $lookIn = if ($ends.Both) { "the folders **$(if ($s.TgtMode -eq 'new') { $s.TgtName } else { 'of the same names' })** (Primary part) and **$(if ($s.TgtMode2 -eq 'new') { $s.TgtName2 } else { 'of the same names' })** (Archive part)" } elseif ($s.TgtMode -eq 'new') { "the folder **$($s.TgtName)**" } else { 'the folders of the same names' }
            return @{ Text = "The items are in the mailbox $($ends.To). Open Outlook, or Outlook on the web, and look in ${lookIn}: nothing that was there before was changed. The store of the copy stays on this PC as proof and as a resume point; you can look inside it, or delete its folder when you no longer need it."; Buttons = @($open) }
        }
        'mailcopy/partial' { return @{ Text = 'Press Continue: a part that is finished is not done again, and no item is copied twice.'; Buttons = @($again); Steps = @('Press **Continue** now, or later: the job also waits in the Continue list of the first page, even after the console is closed.', 'Only what is left is done. No item is created twice.', 'Keep the source where it is until the job is complete.') } }
        'mailcopy/decision' { return @{ Text = 'Decide for each uncertain item above. When every one is decided, the job is finished.'; Buttons = @(); Steps = @('Look at each uncertain item above: Microsoft did not answer for it, so it may or may not be in the mailbox.', 'Open the target folder in Outlook and look for it (same subject, same date).', 'Press **It arrived: mark done** when you find it, else **It did not arrive: send again**: it is then added once more, and an item marked done is never added twice.') } }
        'mailcopy/refused' { return @{ Text = 'The job is finished. The refused items cannot be added as they are: the list above says why, item by item.'; Buttons = @() } }
        'copy/complete' { return @{ Text = 'The new PST is ready; your original was only read. Open it in Outlook, or put what it holds into a mailbox.'; Buttons = @($importPst, $howTo) } }
        'copy/refused' { return @{ Text = 'The new PST is ready except for the items listed above.'; Buttons = @($howTo) } }
        'copy/partial' { return @{ Text = 'Start the copy again whenever you want.'; Buttons = @() } }
        default {
            if ($Outcome -eq 'error') {
                return @{ Text = 'Fix what the message above says, then try again. Nothing that was done is lost.'; Buttons = @($retry)
                    Steps = @('Read the message above: it says in plain words what stopped the job.', 'Fix that one thing: the sign-in, the Exchange Server or the right of its account, the file, the room on the disk.', 'Press **Try again**. What was done is kept: only what is left is done.', 'If it stops again with the same message, open the report and the log (below) and give them to whoever helps you.') }
            }
            return @{ Text = 'Nothing else is needed.'; Buttons = @() }
        }
    }
}

function New-MbtGuiNextCard {
    param([string]$Task, [string]$Outcome)
    $info = Get-MbtGuiNextSteps -Task $Task -Outcome $Outcome
    $bar = [Windows.Controls.WrapPanel]::new(); $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    foreach ($b in @($info.Buttons)) { $bar.Children.Add((New-GuiButton -Text $b.Text -Icon $b.Icon -Accent:([bool](Get-MbtGuiProp $b 'Accent')) -OnClick $b.Action)) | Out-Null }
    $content = [Collections.Generic.List[object]]::new()
    $content.Add((New-GuiText $info.Text 'Body'))
    # the numbered steps, when there is something to do: one action per line, in the order to do them
    $steps = @(Get-MbtGuiProp $info 'Steps' @())
    if ($steps.Count) {
        $how = New-GuiText 'How to do it' 'Label'; $how.Margin = [Windows.Thickness]::new(0, 10, 0, 2); $content.Add($how)
        $n = 1
        foreach ($step in $steps) { $line = New-GuiText ("$n.  $step") 'Body'; $line.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $content.Add($line); $n++ }
    }
    if (@($info.Buttons).Count) { $content.Add($bar) }
    return (New-GuiCard -Title 'What to do next' -Content $content.ToArray())
}

function New-MbtGuiReportsCard {
    <# The report, the log and the folder of the job. In the demo no file exists: the buttons say so. #>
    $g = $script:Gui; $s = $g.S
    $open = {
        param($path)
        if ($path -and (Test-Path -LiteralPath $path)) { Start-Process -FilePath $path }
        else { Show-MbtGuiDialog -Title 'Nothing to open here' -Body 'No file was written: this is the demonstration.' -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    }
    $folder = if ($g.Job) { $g.Job.Folder } else { $null }
    $logPath = if ($folder) { [IO.Path]::Combine($folder, 'events.jsonl') } else { $null }
    # the report is looked for when the button is pressed: it may have been written since the page was drawn
    $openReport = {
        if ($g.ReportState -eq 'writing') { Show-MbtGuiDialog -Title 'The report is being written' -Body 'The report of a big job takes about a minute. Press the button again in a moment: the line under the buttons goes away when it is ready.' -Buttons @(@{ Text = 'Close'; Accent = $true }); return }
        & $open (Get-MbtGuiReportPath -Reports @($g.Reports) -Folder $folder)
    }.GetNewClosure()
    $dir = switch ($s.Task) { 'repair' { if ($s.RpKind -eq 'file') { Split-Path $s.RpDest -Parent } elseif ($s.RpDo -eq 'check') { $s.RpPath } else { $s.RpDest } } { $_ -in 'import', 'mailcopy' } { $folder } default { $s.OutFolder } }
    $bar = [Windows.Controls.WrapPanel]::new()
    $bar.Children.Add((New-GuiButton -Text 'Open the report' -Small -Icon doc -OnClick { & $openReport }.GetNewClosure())) | Out-Null
    $bar.Children.Add((New-GuiButton -Text 'Open the log' -Small -Icon clip -OnClick { & $open $logPath }.GetNewClosure())) | Out-Null
    $bar.Children.Add((New-GuiButton -Text 'Open the folder' -Small -Icon open -OnClick { & $open $dir }.GetNewClosure())) | Out-Null
    $bar.Children.Add((New-GuiButton -Text 'All jobs' -Small -Icon doc -OnClick { Open-MbtGuiJobOverview })) | Out-Null
    $hint = New-GuiText 'The report is being written: it takes about a minute for a big job. You can keep working.' 'Small'
    $hint.Visibility = $(if ($g.ReportState -eq 'writing') { 'Visible' } else { 'Collapsed' })
    $g.ReportHint = $hint
    return (New-GuiCard -Title 'Reports and log' -Content @($bar, $hint))
}

function New-MbtGuiTiles {
    param([object[]]$Tiles)
    $p = [Windows.Controls.WrapPanel]::new(); $p.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    foreach ($t in $Tiles) { $p.Children.Add((New-GuiTile $t[0] $t[1] $t[2])) | Out-Null }
    return $p
}

function New-MbtGuiErrorBlock {
    param($Run, [string]$Fallback)
    $m = ConvertTo-MbtGuiMessage $(if ($Run.Error) { "$($Run.Error.Code) $($Run.Error.Msg) $($Run.Error.Tech)" } else { $Fallback })
    $text = if ($Run.Error -and $Run.Error.Msg) { $Run.Error.Msg } else { $m.Text }
    if ($Run.Result -and $Run.Result.Reason -eq 'signin-required') { $text = 'Your sign-in has expired. Sign in again to continue. Nothing is lost.' }
    $tech = if ($Run.Error -and $Run.Error.Tech) { New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $Run.Error.Tech 'Small')) } else { $null }
    return @((New-GuiMessage -Kind bad -Icon x -Text $text -After @($tech)))
}

function New-MbtGuiPeriodNote {
    <# What the period did, from the result of the job: the items kept, the ones outside it (skipped, not an error), the ones without a date that were kept. $null for an export without a period. #>
    param($Run)
    $s = $script:Gui.S
    $outside = [long](Get-MbtGuiCount $Run 'outsidePeriod' -1)
    $period = Get-MbtGuiPeriod $s
    if ($outside -lt 0 -and -not $period.Active) { return $null }
    $kept = [long](Get-MbtGuiCount $Run 'kept' (Get-MbtGuiCount $Run 'done' 0))
    $undated = [long](Get-MbtGuiCount $Run 'withoutDate' 0)
    $text = "**Period: items $($period.Text).** $(Format-MbtGuiQuantity $kept 'item') kept"
    if ($outside -ge 0) { $text += ", $(Format-MbtGuiCount $outside) outside the period (skipped, not an error)" }
    if ($undated -gt 0) { $text += ". $(Format-MbtGuiQuantity $undated 'item') had no date and $(Get-MbtGuiPlural $undated 'was' 'were') kept" }
    $date = [string](Get-MbtGuiCount $Run 'periodDate' '')
    $dateNote = [string](Get-MbtGuiCount $Run 'periodNote' '')
    if ($dateNote) { $text += ". Date used: $dateNote" }
    $kind = $(if ($date -and $date -ne 'received') { 'warn' } else { 'info' })
    return (New-GuiMessage -Kind $kind -Icon $(if ($kind -eq 'warn') { 'warn' } else { 'info' }) -Text ($text + '.'))
}

function New-MbtGuiExportDone {
    param([string]$Outcome)
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    $periodNote = New-MbtGuiPeriodNote $run
    $done = Get-MbtGuiCount $run 'done' (Get-MbtGuiCount $run 'exported' $run.Done)
    $failed = Get-MbtGuiCount $run 'failed' 0; $pending = Get-MbtGuiCount $run 'pending' 0
    $pst = $s.Dest -eq 'pst'
    $parts = Get-MbtGuiCount $run 'parts' 0
    switch ($Outcome) {
        'complete' {
            $real = [double](Get-MbtGuiCount $run 'bytes' 0); if ($real -le 0) { $real = [double]$run.Bytes }; if ($real -le 0) { $real = [double]$run.BytesTotal }
            $size = Format-MbtGuiBytes $real
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' exported'), 'ok'), @($(if ($pst -and $parts) { "$size in $(Format-MbtGuiQuantity $parts 'PST file')" } else { $size }), $(if ($pst) { 'written' } else { 'in the store' }), 'ok'), @((Format-MbtGuiCount $failed), 'failed', $(if ($failed) { 'bad' } else { 'ok' })))
            $facts = New-GuiFacts @(@('Saved to', $s.OutFolder), @('Files', $(if ($pst) { "$($s.OutName) and its parts + manifest" } else { 'the export store' })), @('Checked', $(if ($pst -and -not $s.CheckEach) { 'not checked (you turned it off)' } else { 'every file checked: clean' })))
            return @($t, $periodNote, $facts)
        }
        'partial' {
            $notReady = @($run.Objects | Where-Object { $_.State -in 'notready', 'not-ready' })
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' exported'), 'ok'), @((Format-MbtGuiCount $pending), 'waiting', 'warn'), @((Format-MbtGuiCount $failed), 'failed', $(if ($failed) { 'bad' } else { 'ok' })))
            $msg = if ($notReady.Count) { "**$($notReady[0].Key)** is not ready at Microsoft yet. It was not exported as empty, and it stays on the list." } else { "**$(Format-MbtGuiStillToDo $pending)**" }
            $extra = @()
            if ($run.Result -and $run.Result.Reason -eq 'signin-required') { $extra = New-MbtGuiErrorBlock $run '' }
            return @($t, $periodNote, (New-GuiMessage -Kind warn -Icon warn -Text $msg)) + @($extra)
        }
        'decision' { return @((New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' exported'), 'ok'), @('1', 'needs a decision', 'warn'), @((Format-MbtGuiCount $failed), 'failed', 'ok'))), (New-GuiMessage -Kind warn -Icon warn -Text 'One item could not be read twice. See the list and choose.')) }
        default {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' exported'), 'ok'), @('0', 'waiting', ''), @('1', 'error', 'bad'))
            return @($t) + @(New-MbtGuiErrorBlock $run 'The export stopped.')
        }
    }
}

function New-MbtGuiImportDone {
    param([string]$Outcome)
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    $done = Get-MbtGuiCount $run 'done' $run.Done; $pending = Get-MbtGuiCount $run 'pending' 0; $failed = Get-MbtGuiCount $run 'failed' 0; $unknown = Get-MbtGuiCount $run 'unknown' 0; $folders = Get-MbtGuiCount $run 'foldersCreated' 0
    switch ($Outcome) {
        'complete' {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $folders), ((Get-MbtGuiPlural $folders 'folder') + ' created'), 'ok'), @((Format-MbtGuiCount $failed), 'refused', 'ok'), @((Format-MbtGuiCount $unknown), 'uncertain', 'ok'))
            $facts = New-GuiFacts @(@('Mailbox', "$(Get-MbtGuiImportTarget) $([char]0x00B7) $($s.TgtLoc)$(if ($s.TgtMode -eq 'new') { " $([char]0x00B7) folder **$($s.TgtName)**" })"), @('Final check', 'every item of the job is done'))
            return @($t, $facts) + @(New-MbtGuiDamagedBlock -Run $run) + @(New-MbtGuiAlreadyThereBlock -Run $run)
        }
        'refused' {
            $refused = Get-MbtGuiCount $run 'refused' $failed
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $folders), ((Get-MbtGuiPlural $folders 'folder') + ' created'), 'ok'), @((Format-MbtGuiCount $refused), 'refused for good', 'bad'), @((Format-MbtGuiCount $unknown), 'uncertain', 'ok'))
            return @($t) + @(New-MbtGuiLeftOutBlock) + @(if ($refused -gt 0) { New-MbtGuiRefusedBlock -Verb 'imported' }) + @(New-MbtGuiDamagedBlock -Run $run) + @(New-MbtGuiAlreadyThereBlock -Run $run)
        }
        'partial' {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $pending), 'still to do', 'warn'), @((Format-MbtGuiCount $failed), 'refused', $(if ($failed) { 'bad' } else { 'ok' })), @((Format-MbtGuiCount $unknown), 'uncertain', $(if ($unknown) { 'warn' } else { 'ok' })))
            $hours = ''
            if ($pending -gt 0 -and $run.Total -gt 0) { $left = $run.BytesTotal - $run.Bytes; if ($left -gt 0) { $e = Get-MbtGuiPlanEta -Task import -Bytes $left; $span = ($e.Text -split " \(")[0] -replace "^about ", ""; $hours = " About $span of work remain at Microsoft's speed." } }
            $extra = @(); if ($run.Result -and $run.Result.Reason -eq 'signin-required') { $extra = New-MbtGuiErrorBlock $run '' }
            $box = @(New-MbtGuiLimitBlock)
            $wait = if ($run.Result) { Get-MbtWaitText -Reason ([string]$run.Result.Reason) -NoParameter:($box.Count -gt 0) }
            if ($wait) { return @($t, (New-GuiMessage -Kind warn -Icon warn -Text "**$(if ($pending -gt 0) { Format-MbtGuiStillToDo $pending } else { $wait.Title + '.' })** $($wait.Sentence) $($wait.Next)")) + @(New-MbtGuiLeftOutBlock) + $box }
            return @($t, (New-GuiMessage -Kind warn -Icon warn -Text "**$(Format-MbtGuiStillToDo $pending)** $(if ($done -eq 1) { 'The item already done is skipped.' } else { 'The items already done are skipped.' })$hours")) + @($extra)
        }
        'decision' {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @('0', 'still to do', 'ok'), @((Format-MbtGuiCount $failed), 'refused', 'ok'), @((Format-MbtGuiCount ([math]::Max(1, $unknown))), 'needs your decision', 'warn'))
            $list = @($run.Decisions | ForEach-Object {
                    $d = $_
                    $btns = [Windows.Controls.WrapPanel]::new(); $btns.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
                    $btns.Children.Add((New-GuiButton -Text 'It arrived: mark done' -Small -OnClick { Show-MbtGuiDecisionDialog $d 'arrived' }.GetNewClosure())) | Out-Null
                    $btns.Children.Add((New-GuiButton -Text 'It did not arrive: send again' -Small -OnClick { Show-MbtGuiDecisionDialog $d 'again' }.GetNewClosure())) | Out-Null
                    New-GuiMessage -Kind warn -Icon warn -Text "**$($d.Title)**: $($d.Msg) Is it already in the mailbox?" -After @($btns)
                })
            $bulk = New-GuiButton -Text 'Send again every item that was not found' -Small -OnClick { Show-MbtGuiBulkDialog }
            $bulk.Margin = [Windows.Thickness]::new(0, 10, 0, 0); $bulk.HorizontalAlignment = 'Left'
            return @($t) + $list + @($bulk)
        }
        default {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $pending), 'still to do', ''), @((Format-MbtGuiCount $failed), 'refused', $(if ($failed) { 'bad' } else { '' })), @((Format-MbtGuiCount $unknown), 'uncertain', ''))
            return @($t) + @(New-MbtGuiErrorBlock $run 'The import stopped.')
        }
    }
}

function New-MbtGuiAlreadyThereBlock {
    <# What an import from PST does not send because the mailbox has it: PST files imported before, items of an earlier import; and the items that are in two PST files. Nothing when there is none. #>
    param($Run, [switch]$Planned)
    if (-not $Run -or -not $Run.Result) { return }
    $files = [long](Get-MbtGuiCount $Run 'filesImportedBefore' 0); $present = [long](Get-MbtGuiCount $Run 'present' 0); $twins = [long](Get-MbtGuiCount $Run 'duplicates' 0)
    $again = "Was it deleted there? $(if ($Planned) { 'Go back to the mailbox page' } else { 'Import the same file once more' }), open **More options** and tick **Import again what is already in the mailbox**."
    if ($files) { New-GuiMessage -Kind info -Icon info -Text "**$(Format-MbtGuiQuantity $files 'PST file') $(if ($files -eq 1) { 'was' } else { 'were' }) imported into this mailbox before.** Nothing of $(if ($files -eq 1) { 'it' } else { 'them' }) $(if ($Planned) { 'will be' } else { 'was' }) sent again. $again" }
    if ($present) { New-GuiMessage -Kind info -Icon info -Text "**$(Format-MbtGuiQuantity $present 'item') $(if ($present -eq 1) { 'is' } else { 'are' }) in this mailbox already.** An earlier import put $(if ($present -eq 1) { 'it' } else { 'them' }) there: $(if ($Planned) { 'not sent again' } else { 'nothing was sent twice' }). $again" }
    if ($twins) { New-GuiMessage -Kind info -Icon info -Text "**$(Format-MbtGuiQuantity $twins 'item') $(if ($twins -eq 1) { 'is' } else { 'are' }) also in another PST imported into this mailbox.** $(if ($script:Gui.S.ImSkipTwins) { "Left out, as you asked." } else { "Imported all the same. To leave such items out, open **More options** on the mailbox page$(if (-not $Planned) { ' of the next import' })." })" }
}

function New-MbtGuiIncompleteList {
    <# The messages a repair could not read, or only in part, under a title that opens. Nothing when there is none. #>
    param($Run, [switch]$Open)
    $incomplete = @($Run.Items | Where-Object { $_.State -in 'partial', 'lost' })
    if (-not $incomplete.Count) { return }
    $rows = @(foreach ($w in $incomplete) { $name = New-GuiStack @((New-GuiText $(if ($w.Key) { $w.Key } else { '(no subject)' }) 'Body'), (New-GuiText $w.Detail 'Small')); , @($name, (New-GuiPill $(if ($w.State -eq 'lost') { 'Lost' } else { 'Partial' }) $(if ($w.State -eq 'lost') { 'bad' } else { 'warn' })), $w.Msg) })
    New-GuiMore -Summary (Format-MbtGuiIncompleteSummary $incomplete.Count) -Open:$Open -Content @((New-GuiTable -Headers @('Message', 'Result', 'What was lost') -Rows @($rows) -Widths @('*', '90', '*')))
}

function New-MbtGuiDamagedBlock {
    <# The damaged PST files of an import: the ones to repair or to leave out (-Planned), the ones that were repaired and what was lost. Nothing when there is none. #>
    param($Run, [switch]$Planned)
    if (-not $Run -or -not $Run.Result) { return }
    if ($Planned) {
        $repair = [long](Get-MbtGuiCount $Run 'filesToRepair' 0); $out = [long](Get-MbtGuiCount $Run 'filesLeftOut' 0)
        if ($repair) { New-GuiMessage -Kind info -Icon wrench -Text "**$(Format-MbtGuiQuantity $repair 'PST file') $(if ($repair -eq 1) { 'is' } else { 'are' }) damaged.** The import repairs $(if ($repair -eq 1) { 'it' } else { 'them' }) into a copy first, which takes time and disk space. What $(if ($repair -eq 1) { 'it holds' } else { 'they hold' }) is not counted here." }
        if ($out) { New-GuiMessage -Kind warn -Icon warn -Text "**$(Format-MbtGuiQuantity $out 'PST file') will not be imported**: damaged, open in another program, or in an old format. The end of the import says why, file by file." }
        return
    }
    $files = [long](Get-MbtGuiCount $Run 'filesRepaired' 0); $lost = [long](Get-MbtGuiCount $Run 'lost' 0); $partial = [long](Get-MbtGuiCount $Run 'partial' 0)
    if (-not $files -and -not ($lost + $partial)) { return }
    $text = if ($files) { "**$(Format-MbtGuiQuantity $files 'damaged PST file') $(if ($files -eq 1) { 'was' } else { 'were' }) repaired into a copy, and the copy was imported.** Your own $(Get-MbtGuiPlural $files 'file') $(if ($files -eq 1) { 'was' } else { 'were' }) not changed." } else { '**The repair of a damaged PST file could not read everything.**' }
    if ($lost) { $text += " $(Format-MbtGuiQuantity $lost 'message') could not be read." }
    if ($partial) { $text += " $(Format-MbtGuiQuantity $partial 'message') $(if ($partial -eq 1) { 'was' } else { 'were' }) imported without a part that could not be read." }
    New-GuiMessage -Kind $(if ($lost + $partial) { 'warn' } else { 'info' }) -Icon wrench -Text $text
    New-MbtGuiIncompleteList -Run $Run -Open
}

function New-MbtGuiLimitBlock {
    <# After an import that stopped at the size limit of the archive: the box that takes the limit away, for Continue. A job of the command line runs again with its own parameters. #>
    $g = $script:Gui
    if ($g.Run.Result.Reason -ne 'archive-limit' -or ($g.Job -and $g.Job.ContainsKey('ResumeArguments') -and $g.Job.ResumeArguments)) { return }
    $box = New-MbtGuiNoLimitOption
    $box.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    return $box
}

function ConvertTo-MbtGuiLeftOutReason {
    <# Why a PST file was not imported and what to do in the console; -State and -Text are those of the engine. #>
    param([string]$State, [string]$Text)
    switch ($State) {
        'Damaged' {
            if ($Text -notmatch 'could not be repaired: (?<why>.+)$') { return 'It is damaged, and the repair was turned off. Import it again with the box Repair a damaged PST file (More options).' }
            $why = $Matches.why
            return "It is damaged, and it could not be repaired. $($why.Substring(0, 1).ToUpperInvariant() + $why.Substring(1))$(if ($why -like '*disk space*') { ' Free some space, then import the same file again.' })"
        }
        'OldFormat' { return 'It has the old format of Outlook 97 to 2002, which this tool does not read. In Outlook, move its content into a new Outlook data file (.pst), then import that file.' }
        'InUse' {
            if ($Text -like '*another job*') { return 'Another job is importing it into this mailbox. Press Continue when that job has ended.' }
            return 'It is open in another program, Outlook for instance. Close it there, then press Continue.'
        }
        default { return "This file $Text" }
    }
}

function New-MbtGuiLeftOutBlock {
    <# The PST files that were not imported: why, and what to do for each one. Nothing when every file was imported. #>
    $run = $script:Gui.Run
    $files = @($run.Items | Where-Object { $_.State -eq 'left-out' })
    if (-not $files.Count) { return }
    $n = [math]::Max((Get-MbtGuiCount $run 'filesLeftOut' 0), $files.Count)
    $rows = @(foreach ($f in ($files | Select-Object -First 25)) { , @($f.Key, (ConvertTo-MbtGuiLeftOutReason -State $f.Detail -Text $f.Msg)) })
    New-GuiMessage -Kind warn -Icon warn -Text "**$(Format-MbtGuiQuantity $n 'PST file') could not be imported.** The other files are done, and they are not read again when you import the same files once more."
    New-GuiMore -Summary $(if ($n -gt $rows.Count) { "The first $($rows.Count) of $(Format-MbtGuiCount $n) files left out" } else { 'The files left out' }) -Open -Content @((New-GuiTable -Headers @('PST file', 'Why, and what to do') -Rows $rows -Widths @('*', '*')))
}

function New-MbtGuiRefusedBlock {
    <# The items refused for good, in plain words: why they are not retried, the list with the reason of each one, the CSV with all of them. #>
    param([string]$Verb = 'imported')
    $g = $script:Gui; $run = $g.Run
    $parts = [Collections.Generic.List[object]]::new()
    $n = Get-MbtGuiCount $run 'refused' 0
    $parts.Add((New-GuiMessage -Kind warn -Icon warn -Text ("**$(Format-MbtGuiQuantity $n 'item') could not be $Verb, and trying again would not help.** $(if ($n -eq 1) { 'It was' } else { 'Each one was' }) refused by Microsoft or could not be read from the file; the job tried as many times as allowed. " +
                    "Everything else is done: the job is finished, so **Continue** has nothing left to do. The list below says why$(if ($n -eq 1) { '.' } else { ', item by item.' })")))
    $items = @($run.Items | Where-Object { $_.State -eq 'refused' })
    if ($items.Count) {
        $rows = @(foreach ($i in ($items | Select-Object -First 25)) { , @((New-GuiStack @((New-GuiText $(if ($i.Key) { $i.Key } else { '(no subject)' }) 'Body'), (New-GuiText $i.Detail 'Small'))), (ConvertTo-MbtGuiRefusalReason $i.Msg)) })
        $parts.Add((New-GuiMore -Summary (Format-MbtGuiRefusedSummary $rows.Count $n) -Open -Content @((New-GuiTable -Headers @('Item', 'Why it was refused') -Rows @($rows) -Widths @('*', '*')))))
    }
    $csv = [string](Get-MbtGuiCount $run 'report' '')
    if ($csv) {
        $open = New-GuiButton -Text 'Open the list of refused items (CSV)' -Small -Icon open -OnClick { if (Test-Path -LiteralPath $csv) { Start-Process -FilePath $csv } }.GetNewClosure()
        $open.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $open.HorizontalAlignment = 'Left'
        $parts.Add($open)
        $parts.Add((New-GuiText "One line per item with the folder, the reason and the technical message: $csv" 'Hint'))
    }
    return $parts.ToArray()
}

function New-MbtGuiCopyDone {
    param([string]$Outcome)
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    $done = Get-MbtGuiCount $run 'itemsWritten' $run.Done; $failed = Get-MbtGuiCount $run 'failed' 0; $parts = Get-MbtGuiCount $run 'parts' 0; $bytes = Get-MbtGuiCount $run 'bytes' 0
    switch ($Outcome) {
        { $_ -in 'complete', 'refused' } {
            $t = New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'message') + ' copied'), 'ok'), @($(if ($parts) { "$(Format-MbtGuiBytes $bytes) in $(Format-MbtGuiQuantity $parts 'PST file')" } else { Format-MbtGuiBytes $bytes }), 'written', 'ok'), @((Format-MbtGuiCount $failed), 'not copied', $(if ($failed) { 'bad' } else { 'ok' })))
            $facts = New-GuiFacts @(@('Source', "$($s.OpPath) $([char]0x00B7) **not changed**"), @('Saved to', "$($s.OutFolder) ($($s.OutName) and its parts)"), @('Checked', $(if ($s.CheckEach) { 'every file checked: clean' } else { 'not checked (you turned it off)' })))
            $out = @($t, $facts)
            if ($Outcome -eq 'refused') { $out += @(New-MbtGuiRefusedBlock -Verb 'copied') }
            return $out
        }
        'partial' { return @((New-GuiMessage -Kind warn -Icon warn -Text 'A stopped copy leaves no file, and your original was never touched.')) }
        default { return @((New-MbtGuiTiles @(@((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'message') + ' copied'), 'ok'), @('1', 'error', 'bad'))) + @(New-MbtGuiErrorBlock $run 'The copy stopped. No file was kept.')) }
    }
}

function New-MbtGuiMailCopyDone {
    <# The end of a copy to another mailbox: what was read, what was added, what is left; both parts in one card. #>
    param([string]$Outcome)
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    $mid = [char]0x00B7
    $read = Get-MbtGuiCount $run 'exported' 0; $done = Get-MbtGuiCount $run 'done' $run.Done; $pending = Get-MbtGuiCount $run 'pending' 0; $failed = Get-MbtGuiCount $run 'failed' 0; $folders = Get-MbtGuiCount $run 'foldersCreated' 0
    $ends = Get-MbtGuiMailCopyEnds
    $periodNote = New-MbtGuiPeriodNote $run
    $readTile = @((Format-MbtGuiCount $read), ((Get-MbtGuiPlural $read 'item') + ' read'), 'ok')
    switch ($Outcome) {
        'complete' {
            $t = New-MbtGuiTiles @($readTile, @((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $folders), ((Get-MbtGuiPlural $folders 'folder') + ' created'), 'ok'), @((Format-MbtGuiCount $failed), 'refused', 'ok'))
            $into = if ($ends.Both) { "$($ends.To) $mid Primary part: $(if ($s.TgtMode -eq 'new') { "folder **$($s.TgtName)**" } else { 'same folder names' }) $mid Archive part: $(if ($s.TgtMode2 -eq 'new') { "folder **$($s.TgtName2)**" } else { 'same folder names' }) ($($ends.ToKind))" } else { "$($ends.To) $mid $($ends.ToKind)$(if ($s.TgtMode -eq 'new') { " $mid folder **$($s.TgtName)**" })" }
            $facts = New-GuiFacts @(@('From', "$($ends.From) $mid $($ends.FromKind) $mid **not changed**"), @('Into', $into), @('Store', "$((New-MbtGuiRequest -Task mailcopy).StorePath) (kept)"), @('Final check', 'every item of the job is done'))
            return @($t, $periodNote, $facts)
        }
        'refused' {
            $refused = Get-MbtGuiCount $run 'refused' $failed
            $t = New-MbtGuiTiles @($readTile, @((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $folders), ((Get-MbtGuiPlural $folders 'folder') + ' created'), 'ok'), @((Format-MbtGuiCount $refused), 'refused for good', 'bad'))
            return @($t) + @(New-MbtGuiRefusedBlock -Verb 'copied')
        }
        'partial' {
            $t = New-MbtGuiTiles @($readTile, @((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @((Format-MbtGuiCount $pending), 'still to do', 'warn'), @((Format-MbtGuiCount $failed), 'failed', $(if ($failed) { 'bad' } else { 'ok' })))
            $extra = @(); if ($run.Result -and $run.Result.Reason -eq 'signin-required') { $extra = New-MbtGuiErrorBlock $run '' }
            $box = @(New-MbtGuiLimitBlock)
            $wait = if ($run.Result) { Get-MbtWaitText -Reason ([string]$run.Result.Reason) -NoParameter:($box.Count -gt 0) }
            if ($wait) { return @($t, $periodNote, (New-GuiMessage -Kind warn -Icon warn -Text "**$(Format-MbtGuiStillToDo $pending)** $($wait.Sentence) $($wait.Next)")) + $box }
            $left = if ($run.ImportHalf) { "**$(Format-MbtGuiStillToDo $pending)** The part that was read is kept in the store." } else { '**The reading is not finished.** What was read is kept in the store; the part that adds the items to the mailbox follows it.' }
            return @($t, $periodNote, (New-GuiMessage -Kind warn -Icon warn -Text "$left Press **Continue**: a part that is finished is not done again, and no item is added twice.")) + @($extra)
        }
        'decision' { return (New-MbtGuiImportDone 'decision') }
        default {
            $t = New-MbtGuiTiles @($readTile, @((Format-MbtGuiCount $done), ((Get-MbtGuiPlural $done 'item') + ' in the mailbox'), 'ok'), @('0', 'still to do', ''), @('1', 'error', 'bad'))
            return @($t) + @(New-MbtGuiErrorBlock $run 'The copy stopped.')
        }
    }
}

function Show-MbtGuiBulkDialog {
    Show-MbtGuiDialog -Title 'Send again every item that was not found?' -Body 'For each uncertain item that is not in the folder, the item is sent again. An item for which the folder holds a candidate stays as it is. If an item did arrive after all, the mailbox will hold it twice.' -Buttons @(
        @{ Text = 'Cancel' }
        @{ Text = 'Send again'; Accent = $true; Action = {
                $g = $script:Gui
                if ($g.Engine.Name -ne 'Fake') { Start-MbtGuiDetached -Argument (@('-NoProfile', '-NonInteractive', '-File', $g.EntryScript, '-Mode', 'Status', '-StorePath', $g.Job.StorePath, '-Unknown', '-Check', '-ResolveAbsent', '-JobName', $g.Job.JobName, '-UserPrincipalName', $g.S.Mailbox) + @(Get-MbtGuiAuthArguments -S $g.S)) }
            } })
}

function Get-MbtGuiRepairFolderHead {
    <# The title of the result of a folder of PST files. #>
    param([string]$Outcome, [hashtable]$Head)
    $run = $script:Gui.Run; $check = $script:Gui.S.RpDo -eq 'check'
    if ($Outcome -eq 'partial') { $Head.Text = 'Stopped. What was done is kept.'; $Head.Label = 'Stopped'; return $Head }
    if ($Outcome -notin 'complete', 'refused') { return $Head }
    $total = Get-MbtGuiCount $run 'files' 0; $clean = Get-MbtGuiCount $run 'clean' 0
    $damaged = Get-MbtGuiCount $run 'damaged' 0; $repaired = Get-MbtGuiCount $run 'repaired' 0
    $other = $total - $clean - $(if ($check) { $damaged } else { $repaired })
    $Head.Text = if ($clean -eq $total) { "Finished. $(if ($total -eq 1) { 'The file is' } else { "All $(Format-MbtGuiCount $total) files are" }) clean." }
    elseif ($check -and $damaged) { "Finished. $(Format-MbtGuiQuantity $damaged 'file') to repair." }
    elseif ($other) { "Finished. $(Format-MbtGuiQuantity $other 'file') to look at." }
    else { "Finished. $(Format-MbtGuiQuantity $repaired 'damaged file') repaired." }
    $Head.Label = 'Finished'
    if ($other -or ($check -and $damaged)) { $Head.Pill = 'warn'; $Head.Icon = 'warn' } else { $Head.Pill = 'ok'; $Head.Icon = 'check' }
    return $Head
}

function ConvertTo-MbtGuiPstStateText {
    <# What a file of a checked folder needs, in plain words: the state (a short name), and what it means. #>
    param([string]$State, [string]$Text)
    $reason = ([string]$Text).Trim().TrimEnd('.')
    if ($reason) { $reason = $reason.Substring(0, 1).ToUpperInvariant() + $reason.Substring(1) + '.' }
    switch ($State) {
        'Damaged' { return @('To repair', $reason) }
        'InUse' { return @('Open elsewhere', 'Close it in the other program (Outlook, for instance), then run the check again.') }
        'OldFormat' { return @('Old format', 'Written by Outlook 97 to 2002. In Outlook, move its content into a new Outlook data file (.pst).') }
        'ErrorsRemain' { return @('Repaired in part', "The copy holds what could be read, and still has errors. $reason") }
        'NotRepaired' { return @('Not repaired', $reason) }
        default { return @('Not readable', $reason) }
    }
}

function New-MbtGuiRepairFolderDone {
    <# The result of a folder of PST files: how many are in each state, and the ones that need something. #>
    param([string]$Outcome)
    $g = $script:Gui; $run = $g.Run; $check = $g.S.RpDo -eq 'check'
    switch ($Outcome) {
        'partial' { return @((New-GuiMessage -Kind warn -Icon warn -Text 'The files already checked are not read again, and the copies already written are kept. Your own files were not touched.')) }
        'error' { return @(New-MbtGuiErrorBlock $run $(if ($check) { 'The check stopped.' } else { 'The repair stopped.' })) }
    }
    $n = @{}
    foreach ($k in 'files', 'clean', 'damaged', 'repaired', 'errorsRemain', 'notRepaired', 'inUse', 'oldFormat', 'unreadable') { $n[$k] = [long](Get-MbtGuiCount $run $k 0) }
    $tiles = [Collections.Generic.List[object]]::new()
    $tiles.Add(@((Format-MbtGuiCount $n.clean), 'clean', 'ok'))
    if ($check) { $tiles.Add(@((Format-MbtGuiCount $n.damaged), 'to repair', $(if ($n.damaged) { 'warn' } else { '' }))) }
    else {
        $tiles.Add(@((Format-MbtGuiCount $n.repaired), 'repaired', $(if ($n.repaired) { 'ok' } else { '' })))
        if ($n.errorsRemain) { $tiles.Add(@((Format-MbtGuiCount $n.errorsRemain), 'repaired in part', 'warn')) }
        if ($n.notRepaired) { $tiles.Add(@((Format-MbtGuiCount $n.notRepaired), 'not repaired', 'bad')) }
    }
    $unusable = $n.inUse + $n.oldFormat + $n.unreadable
    if ($unusable) { $tiles.Add(@((Format-MbtGuiCount $unusable), 'not read', 'bad')) }
    $parts = @(New-MbtGuiTiles $tiles.ToArray())
    $files = @($run.Items | Where-Object { $_.State -eq 'left-out' })
    if ($files.Count) {
        $root = ([string]$g.S.RpPath).TrimEnd('\') + '\'
        $total = $n.files - $n.clean - $n.repaired
        $rows = @(foreach ($f in ($files | Select-Object -First 100)) {
                $what = ConvertTo-MbtGuiPstStateText -State $f.Detail -Text $f.Msg
                , @($(if ($f.Key.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $f.Key.Substring($root.Length) } else { $f.Key }), $what[0], $what[1])
            })
        $parts += New-GuiMore -Summary $(if ($total -gt $rows.Count) { "The first $($rows.Count) of $(Format-MbtGuiCount $total) files to look at (the list of the files has them all)" } else { 'The files to look at' }) -Open -Content @((New-GuiTable -Headers @('PST file', 'State', 'What it means') -Rows $rows -Widths @('*', '130', '*')))
    }
    return $parts
}

function Get-MbtGuiRepairFolderNext {
    <# What to do after a folder of PST files, and the buttons. #>
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    $check = $s.RpDo -eq 'check'
    $report = [string](Get-MbtGuiCount $run 'report' ''); $to = [string]$s.RpDest
    $open = {
        param([string]$Path)
        if ($Path -and (Test-Path -LiteralPath $Path)) { Start-Process -FilePath $Path }
        else { Show-MbtGuiDialog -Title 'Nothing to open here' -Body 'No file was written: this is the demonstration.' -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    }
    $list = @{ Text = 'Open the list of the files'; Icon = 'doc'; Action = { & $open $report }.GetNewClosure() }
    # a file that was open elsewhere, or without room for its copy: the same run again takes only what is left
    $retry = @(if ((Get-MbtGuiCount $run 'inUse' 0) + (Get-MbtGuiCount $run 'unreadable' 0) + (Get-MbtGuiCount $run 'notRepaired' 0)) { @{ Text = $(if ($check) { 'Check again' } else { 'Try the files that are left' }); Icon = 'refresh'; Action = { Invoke-MbtGuiContinue } } })
    if ($check -and (Get-MbtGuiCount $run 'damaged' 0)) {
        $go = @{ Text = 'Repair the damaged files'; Icon = 'wrench'; Accent = $true; Action = { $s = $script:Gui.S; $s.RpDo = 'repair'; $s.RpKnown = $s.RpPath; Set-MbtGuiStep ($script:Flows.repair.IndexOf('rpTo')) } }
        return @{ Text = 'Write a repaired copy of the damaged files. The files already checked are not read again.'; Buttons = @($go, $list) + $retry }
    }
    if ($check) { return @{ Text = 'No file needs a repair. The list says the state of each file.'; Buttons = @($list) + $retry } }
    if ((Get-MbtGuiCount $run 'repaired' 0) + (Get-MbtGuiCount $run 'errorsRemain' 0)) {
        $folder = @{ Text = 'Open the folder of the copies'; Icon = 'open'; Action = { & $open $to }.GetNewClosure() }
        return @{ Text = "The repaired copies are in **$to**, with the same names and subfolders. The clean files were not copied: they are still in **$($s.RpPath)**. The list says the state of each file."; Buttons = @($folder, $list) + $retry }
    }
    return @{ Text = 'No copy was written. The list says the state of each file.'; Buttons = @($list) + $retry }
}

function New-MbtGuiRepairDone {
    param([string]$Outcome)
    $g = $script:Gui; $s = $g.S; $run = $g.Run
    switch ($Outcome) {
        'partial' { return @((New-GuiMessage -Kind warn -Icon warn -Text 'The new file is written under a temporary name and moved only when complete, so no half-written file is left. Your original was never touched.')) }
        'error' { return @(New-MbtGuiErrorBlock $run 'The repair stopped.') }
    }
    $c = $run.Result.Counts
    $rec = Get-MbtGuiCount $run 'recovered' 0; $part = Get-MbtGuiCount $run 'partial' 0; $lost = Get-MbtGuiCount $run 'lost' 0
    $total = [math]::Max(1, $rec + $part + $lost)
    $pct = ('{0}%' -f ([math]::Round(100 * ($rec + $part) / $total, 1)).ToString([cultureinfo]::InvariantCulture))
    $tiles = New-MbtGuiTiles @(@((Format-MbtGuiCount $rec), 'recovered as they were', 'ok'), @((Format-MbtGuiCount $part), 'partly recovered', 'warn'), @((Format-MbtGuiCount $lost), 'lost', $(if ($lost) { 'bad' } else { 'ok' })), @($pct, 'kept (recovered + partial)', ''))
    $bef = Get-MbtGuiCount $run 'before' $null; $aft = Get-MbtGuiCount $run 'after' $null
    $be = [int](Get-MbtGuiProp $bef 'errors' 0); $bw = [int](Get-MbtGuiProp $bef 'warnings' 0); $ae = [int](Get-MbtGuiProp $aft 'errors' 0); $aw = [int](Get-MbtGuiProp $aft 'warnings' 0)
    $mkpills = { param($e, $w) $p = [Windows.Controls.StackPanel]::new(); $p.Orientation = 'Horizontal'; $a = New-GuiPill (Format-MbtGuiQuantity $e 'error') $(if ($e) { 'bad' } else { 'ok' }); $a.Margin = [Windows.Thickness]::new(0, 0, 8, 0); $b = New-GuiPill (Format-MbtGuiQuantity $w 'warning') $(if ($w) { 'warn' } else { 'ok' }); $p.Children.Add($a) | Out-Null; $p.Children.Add($b) | Out-Null; $p }
    $before = New-GuiStack @((New-GuiText 'BEFORE (original, untouched)' 'Small'), (& $mkpills $be $bw)); $after = New-GuiStack @((New-GuiText 'AFTER (new file)' 'Small'), (& $mkpills $ae $aw))
    $ba = New-GuiGrid -Children @($before, $after); $ba.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
    $level = [string](Get-MbtGuiProp $c 'levelUsed' $s.RpLevel)
    $destFile = [string](Get-MbtGuiProp $c 'destination' $s.RpDest)
    $facts = New-GuiFacts @(@('New file', $destFile), @('Level used', "$level$(if ($s.RpLevel -eq 'Automatic') { ' (chosen automatically)' })"), @('Named properties', [string](Get-MbtGuiProp $c 'nameMap' 'recovered from the file (calendar and contact fields kept)')))
    $parts = @($tiles, $ba, $facts)
    $parts += @(New-MbtGuiIncompleteList -Run $run)
    $did = @($run.Steps | Where-Object { $_.State -eq 'done' } | ForEach-Object { $x = New-GuiText ([char]0x2022 + '  ' + $_.Title + $(if ($_.Msg) { ': ' + $_.Msg } else { '' })) 'Body'; $x.FontSize = 13; $x })
    if ($did.Count) { $parts += New-GuiMore -Summary 'What the repair did' -Content (@($did) + @(New-GuiText 'Counters, sizes and indexes are recomputed; messages no folder listed are put back in their folders.' 'Hint')) }
    $parts += New-GuiText "The report is saved next to the new file: $([IO.Path]::GetFileNameWithoutExtension($s.RpDest)).repair-report.csv and .json." 'Hint'
    return $parts
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDNAKf+vag856FU
# aI1VY/pCA+8k6AJBGZfBFCdQ1X25WaCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCCoSvWMwGZn
# 4Tjs4ty9Afhb1MJE7yWN3FLi7DnWAEP9ZjANBgkqhkiG9w0BAQEFAASCAgCEZE3t
# WF14UGge41S0YON4X6fVWKb98FL+XwSePl9RJyQLNNKFfHUAQNU3j3wHuJFoNcjR
# vAH6c0ylfEKCBCTi6WmLqzAI1d+rnU5y3edIt3TA14B2N6QebP4lTAZprZRFGrtD
# I1Nh8EWxAK+QBn6ptfYSZErJHtBfybC/FKammhCsRyd6Hzlx+erBOxv63Zsb/9lW
# PKMccnlML6UQ8z56Q8LA0NwqR4bIT3ZS0Ih3luZNVhyAx4+Gy142Lh+jIyW6VPF2
# 5QJzkpSzMe/w99dUCuggdpWKJaF+QA+7nUZSBiYePhqP8nvYP6AD9OK5ithXtI10
# V2wsrfZsrEXfldTBIpJHCCDifK/z3eCNg+JTGzuGgDcL1SIGJr8j43OLJwyeev2j
# msUI6C9vCYj6pFKvmM+bhj4BwrU7S91hHnBu74dEOrFvXhu+HgV+Q2pyZnph+btq
# SrI8HgQ/AyHyp8XB4wbciiBFcDpL+7Jy5cQEKY2PWr8Va9lUI3n/6usQlOxy4uxB
# 8hbL1H1CWZhAlaj0TEvAxY1BOTMBxTKqpUqHUGGffCraF5yhIpQ6kqnyhgdubY2d
# b+pIwpFW/aJvYQ9qM0Cb8Shm8CWvajOJYtOQY3NBCLkfFXyV9ZJ+KN8/hPVjcsqw
# eACt7dqFAsmFuHRiVHzAUiRKvtcvJZDhytg16aGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQggNOQYAehGrhH6qUVUH039TuurM0Esm5pKrqTDn1XUQsCCG1f0ur9inHs
# GA8yMDI2MTIzMDE5NDczOVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjMwMTk0NzM5WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgkQjPl7oilVVajAnBSZ2SjB/VUxVX
# oNa0vezwrTvoOOcwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIEibihBkamGX
# WaFYn5Tzi7h/q/WUo/8Oa/ElORbbB/3WAiEAgr+Gbs0bNJePZdlrwEuwlz+krQet
# 2So6ny7+oFbJoqA=
# SIG # End signature block
