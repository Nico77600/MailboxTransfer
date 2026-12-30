<#
.SYNOPSIS
    Mailbox Transfer - events of a job, stop request, keep awake, job status (dot-sourced by MailboxTransfer.psm1).

.DESCRIPTION
    The console reads what a job does from events.jsonl in the job folder (format: docs\MailboxTransfer-Events.md). This file holds
    the module side of it:

        Open-MbtEventLog / Write-MbtEvent / Close-MbtEventLog    the JSON-lines log of the current job (a no-op when none is open)
        Write-MbtJobPlan / Write-MbtJobStep / Write-MbtJobResult / Write-MbtJobError    helpers of the entry script and of the module
        Write-MbtJobStatus / Get-MbtJob                          status.json of a job folder, and the list of the jobs of a work folder
        Start-MbtStopWatch / Stop-MbtStopWatch / Test-MbtStopRequested / Get-MbtStopToken    a stop-request file stops a job gracefully
        Start-MbtKeepAwake / Stop-MbtKeepAwake                   Windows does not sleep by idle while a long job runs
        Get-MbtCapability                                        what the engine can do (the console shows the rest as "coming")

.NOTES
    Author  : Nicolas Fabert
#>

$script:EventLog = $null
$script:StopWatcher = $null
$script:KeepAwake = $null
$script:JobInfo = $null
$script:JobProgress = $null
$script:PhaseProgress = $null
# the API whose folder trees the phase progress reports (the session of Microsoft Graph, or the Exchange Server of the source)
$script:PhaseApi = $null

#region Event log ------------------------------------------------------------------------------

function Open-MbtEventLog {
    <#
    .SYNOPSIS
        Opens the events file of the job (appends to it) and writes status.json (state running) in the same folder.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$JobId,
        [string]$Task,
        [string]$Title,
        [string]$Mode,
        [string]$Store,
        # what the job reads from and writes to, in a few words: the report of the job says it (status.json: source, destination)
        [string]$Source,
        [string]$Destination,
        # the batch this job belongs to (status.json: batch): the overview lists the jobs of a batch together; left out, the job belongs to none
        [string]$Batch,
        # period of the heartbeat that detects a sleep (milliseconds, 0 = none)
        [int]$HeartbeatMs = 5000,
        # the period of an export (a [MailboxTransfer.ArrivalPeriod]): written in the plan event and in status.json; left out when there is none
        $Period
    )
    Initialize-MbtEngine
    Close-MbtEventLog
    $full = [IO.Path]::GetFullPath($Path)
    # a folder whose events file already holds lines is a job that runs again: the run begins with a step that reads what the earlier run did
    $resumed = [IO.File]::Exists($full) -and ([IO.FileInfo]::new($full)).Length -gt 0
    $script:EventLog = [MailboxTransfer.EventLog]::new($full, $null, $HeartbeatMs, 120)
    if (-not $JobId) { $JobId = (Split-Path (Split-Path $full -Parent) -Leaf) }
    $script:JobInfo = @{ Folder = (Split-Path $full -Parent); Id = $JobId; Task = $Task; Title = $Title; Mode = $Mode; Store = $Store; Started = [DateTime]::UtcNow; Steps = @{}; Counts = @{}; StatusAt = [DateTime]::UtcNow; Finished = $false; Period = $null; PeriodOutside = 0L; Phase = $null; Resumed = $resumed; PlanSteps = @(); Current = $null; Failure = $null }
    $script:JobProgress = @{ Step = ''; Detail = ''; ThrottleSeen = 0; Waited = 0.0; WindowsSeen = 0; Warns = 0; Last = [DateTime]::MinValue }
    $script:JobInfo.Period = ConvertTo-MbtPeriodField $Period
    Write-MbtJobStatus -JobFolder $script:JobInfo.Folder -State running -JobId $JobId -Task $Task -Title $Title -Mode $Mode -Store $Store -Source $Source -Destination $Destination -Batch $Batch -Period $script:JobInfo.Period -NewRun
}

function ConvertTo-MbtPeriodField {
    <# The period of an export as the field of the events and of status.json: from and to (UTC, ISO 8601, a bound left out is open) and text (in words, local time zone); $null for no period. #>
    param($Period)
    if (-not $Period -or $Period.IsEmpty) { return $null }
    $iso = { param($d) $d.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", [Globalization.CultureInfo]::InvariantCulture) }
    $field = [ordered]@{}
    if ($Period.From) { $field.from = & $iso $Period.From }
    if ($Period.To) { $field.to = & $iso $Period.To }
    $field.text = [string]$Period.Describe()
    return $field
}

function Close-MbtEventLog {
    [CmdletBinding()]
    param()
    if ($script:EventLog) { $script:EventLog.Dispose(); $script:EventLog = $null }
}

function Start-MbtPhaseProgress {
    <#
    .SYNOPSIS
        A read-only job that reads the folder trees before it transfers anything: the trees are read once for the whole run (the reading of the selection and the export share them),
        and the reading says how far it is, as step events of -Step (the first one at once, then every second at most): "1,240 folders read".
    .DESCRIPTION
        Needs Connect-MbtGraph first (-OnPremisesSource: Connect-MbtExchangeServer -Role Source, the trees of the Exchange Server of the source). Without an event log (no -EventsFile) only the sharing of the trees is switched on.
        Call Stop-MbtPhaseProgress when the phase is over.
    #>
    [CmdletBinding()]
    param([string]$Step = 'tree', [switch]$OnPremisesSource)
    Initialize-MbtEngine
    Stop-MbtPhaseProgress
    $session = if ($OnPremisesSource) { Get-MbtExchangeServer -Role Source } else { Get-MbtSession }
    if (-not $session) { throw 'The Exchange Server of the source is not connected: Connect-MbtExchangeServer -Role Source first.' }
    $script:PhaseApi = $session.Api
    $session.Api.CacheFolderTrees = $true
    if ($script:EventLog) {
        $script:PhaseProgress = [MailboxTransfer.PhaseProgress]::new($script:EventLog, $Step)
        $session.Api.TreeProgress = $script:PhaseProgress.FolderCount()
    }
}

function Stop-MbtPhaseProgress {
    <# Writes the last progress text and stops the reports. The trees already read stay shared. #>
    [CmdletBinding()]
    param()
    if ($script:PhaseProgress) {
        $script:PhaseProgress.Dispose()
        $script:PhaseProgress = $null
        if ($script:PhaseApi) { $script:PhaseApi.TreeProgress = $null }
    }
}

function Write-MbtEvent {
    <# One line of the events file: {"v":1,"t":...,"e":Kind, ...Data}. Does nothing when no log is open. #>
    [CmdletBinding()]
    param([Parameter(Mandatory, Position = 0)][string]$Kind, [Parameter(Position = 1)][System.Collections.IDictionary]$Data)
    if (-not $script:EventLog) { return }
    $script:EventLog.Write($Kind, $Data)
}

function Write-MbtJobPlan {
    <# The plan event: the steps of the job, all known before the start. -Steps: @( @{ Id = 'tree'; Title = 'Read the folder tree' }, ... ) #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable[]]$Steps)
    if (-not $script:EventLog) { return }
    # a job that runs again begins with a step that reads what the earlier run did (the store, the journal, the manifest): the events show it at once
    if ($script:JobInfo.Resumed) { $Steps = @(@{ Id = 'resume'; Title = 'Resume: reading what is already done' }) + @($Steps) }
    $script:JobInfo.PlanSteps = @($Steps | Where-Object { $_.Id -ne 'resume' } | ForEach-Object { @{ Id = [string]$_.Id; Title = [string]$_.Title } })
    $list = @($Steps | ForEach-Object { [ordered]@{ id = $_.Id; title = $_.Title } })
    foreach ($s in $Steps) { $script:JobInfo.Steps[$s.Id] = 'waiting' }
    $plan = [ordered]@{ job = $script:JobInfo.Id; task = $script:JobInfo.Task; mode = $script:JobInfo.Mode; steps = $list }
    if ($script:JobInfo.Period) { $plan.period = $script:JobInfo.Period }
    Write-MbtEvent plan $plan
    if ($script:JobInfo.Resumed) { Write-MbtJobStep -Id resume -State running -Msg 'Looking at what the earlier run already did' }
}

function Update-MbtJobStatusTick {
    <#
    .SYNOPSIS
        Keeps status.json of a running job alive: at most every 15 seconds it writes state running with the time of the last event and, when the
        step that is counting gives them, counts.done and counts.total (items). The Continue list of the console reads it for a job whose process
        is gone ("stopped <time>, N items done"): without this the file keeps the state of the start of the job for hours.
    #>
    [CmdletBinding()]
    param([long]$Done = -1, [long]$Total = -1)
    if (-not $script:EventLog -or -not $script:JobInfo -or $script:JobInfo.Finished) { return }
    $now = [DateTime]::UtcNow
    if (($now - $script:JobInfo.StatusAt).TotalSeconds -lt 15) { return }
    $script:JobInfo.StatusAt = $now
    $counts = $null
    if ($Done -ge 0) { $counts = @{ done = $Done }; if ($Total -ge 0) { $counts.total = $Total } }
    $write = @{ JobFolder = $script:JobInfo.Folder; State = 'running' }
    if ($counts) { $write.Counts = $counts }
    if ($script:JobInfo.Current) { $write.Step = $script:JobInfo.Current }
    try { Write-MbtJobStatus @write } catch { Write-Verbose "status.json not refreshed: $($_.Exception.Message)" }
}

function Write-MbtJobStep {
    <# A step event (state waiting | running | done | failed) with its counters. Counters left out are unknown, not zero. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][ValidateSet('waiting', 'running', 'done', 'failed')][string]$State,
        [long]$Done = -1, [long]$Total = -1, [long]$Bytes = -1, [long]$BytesTotal = -1, [string]$Msg
    )
    if (-not $script:EventLog) { return }
    $Id = Get-MbtJobStepKey $Id
    # the step that reads what an earlier run did ends when the next step begins
    if ($Id -ne 'resume' -and $State -eq 'running' -and $script:JobInfo.Steps.ContainsKey('resume') -and $script:JobInfo.Steps['resume'] -eq 'running') {
        $script:JobInfo.Steps['resume'] = 'done'
        $script:EventLog.Step('resume', 'done', -1, -1, -1, -1, $null)
    }
    $script:JobInfo.Steps[$Id] = $State
    $script:EventLog.Step($Id, $State, $Done, $Total, $Bytes, $BytesTotal, $(if ($Msg) { $Msg }))
    if ($State -ne 'running' -or $Id -eq 'resume') { return }
    # the step that works is written to status.json at once when it changes (the console says "step 3 of 5" from it), and with the counts while it runs
    $current = $script:JobInfo.Current
    if (-not $current -or $current.id -ne $Id) {
        $plan = @($script:JobInfo.PlanSteps)
        $index = 0; for ($i = 0; $i -lt $plan.Count; $i++) { if ($plan[$i].Id -eq $Id) { $index = $i + 1; break } }
        $title = if ($index) { $plan[$index - 1].Title } else { $Id }
        $current = @{ id = $Id; title = $title; index = $index; of = $plan.Count }
        $script:JobInfo.Current = $current
        $script:JobInfo.StatusAt = [DateTime]::MinValue
    }
    if ($Done -ge 0) { $current.done = $Done } else { $null = $current.Remove('done') }
    if ($Total -ge 0) { $current.total = $Total } else { $null = $current.Remove('total') }
    Update-MbtJobStatusTick -Done $Done -Total $Total
}

function Write-MbtJobObject {
    <# An object event: a folder or a group of items with its state and counters (state e.g. planned, running, done, check, refused, notready). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Step, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$State, [long]$Done = -1, [long]$Total = -1, [long]$Bytes = -1, [string]$Msg)
    if (-not $script:EventLog) { return }
    $script:EventLog.Object($Step, $Key, $State, $Done, $Total, $(if ($Msg) { $Msg }), $Bytes)
    Update-MbtJobStatusTick
}

function Write-MbtJobResult {
    <#
    .SYNOPSIS
        The result event (exit code of the script, counts, what to do next) and the final status.json.
    .PARAMETER Next
        continue (run the same command again), decide (rows to settle), retry (after an error), done, signin (sign in again, then continue).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$ExitCode, [hashtable]$Counts, [string]$Next, [string]$Reason, [switch]$Complete)
    if (-not $script:EventLog) { return }
    if (-not $Next) { $Next = switch ($ExitCode) { 0 { 'done' } 2 { 'continue' } 3 { 'decide' } default { 'retry' } } }
    $isComplete = [bool]$Complete -or ($ExitCode -eq 0)
    # a job that never got to a step of its own (a check, a repair) ends the step that reads what an earlier run did with the result
    if ($script:JobInfo.Steps.ContainsKey('resume') -and $script:JobInfo.Steps['resume'] -eq 'running') { $script:JobInfo.Steps['resume'] = 'done'; $script:EventLog.Step('resume', 'done', -1, -1, -1, -1, $null) }
    $script:EventLog.Result($ExitCode, $isComplete, $(if ($Counts) { $Counts } else { @{} }), $Next, $(if ($Reason) { $Reason }))
    $state = if ($ExitCode -eq 0 -or ($ExitCode -eq 1 -and $Reason -in 'refused-items', 'refused-files', 'damaged-items')) { 'complete' } elseif ($ExitCode -eq 3) { 'needs-decision' } elseif ($ExitCode -eq 2) { if ($Reason -eq 'stopped') { 'stopped' } else { 'resumable' } } else { 'error' }
    $script:JobInfo.Finished = $true
    $write = @{ JobFolder = $script:JobInfo.Folder; State = $state; ExitCode = $ExitCode; Next = $Next; Reason = $Reason }
    if ($Counts) { $write.Counts = $Counts }
    if ($script:JobInfo.Current) { $write.Step = $script:JobInfo.Current }
    if ($script:JobInfo.Failure -and $state -eq 'error') { $write.Failure = $script:JobInfo.Failure }
    Write-MbtJobStatus @write
}

function ConvertTo-MbtPlainError {
    <# The plain sentence for an engine message: what happened, what is safe. The raw message goes to "tech". Returns Code and Message. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Message)
    $map = @(
        @{ Re = 'Not signed in|AADSTS(50173|70043|700082|50076|50079)|interaction_required|invalid_grant'; Code = 'signin-required'; Text = 'Your sign-in has expired. Sign in again to continue. Nothing is lost.' }
        @{ Re = 'not enough space on the disk|disk is full|No space left'; Code = 'disk-full'; Text = 'The disk is full. Free some space and press Try again. What was downloaded is kept.' }
        @{ Re = 'Windows device name|reserved name|FileNaming'; Code = 'reserved-name'; Text = 'This file name is a name Windows keeps for itself (or has a character Windows refuses). Choose another file name.' }
        @{ Re = 'target exists|already exists|Overwrite'; Code = 'destination-exists'; Text = 'This file already exists. The tool never overwrites a file. Choose another name.' }
        @{ Re = 'ErrorMailboxNotFound|MailboxNotFound'; Code = 'mailbox-not-found'; Text = 'We cannot find this mailbox. Check the address. Mailboxes that are not in Exchange Online cannot be used.' }
        @{ Re = '403|ErrorAccessDenied|Access is denied|Forbidden'; Code = 'access-denied'; Text = 'This sign-in is not allowed to do this. Ask your administrator for the permission named in the technical message.' }
        @{ Re = 'database is locked|SQLITE_BUSY|being used by another process'; Code = 'store-busy'; Text = 'Another MailboxTransfer is working on this folder. Wait for it, or open it from Continue.' }
    )
    foreach ($m in $map) { if ($Message -match $m.Re) { return [pscustomobject]@{ Code = $m.Code; Message = $m.Text } } }
    [pscustomobject]@{ Code = 'error'; Message = 'The task stopped because of an error. What was done is kept.' }
}

function Write-MbtJobError {
    <# The error event for an exception or a message (code and plain sentence from ConvertTo-MbtPlainError, the raw text in "tech"). Returns the plain error. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Message, [string]$Code, [string]$Plain)
    $p = ConvertTo-MbtPlainError -Message $Message
    if (-not $Code) { $Code = $p.Code }
    if (-not $Plain) { $Plain = $p.Message }
    if ($script:EventLog) { $script:EventLog.Error($Code, $Plain, $Message) }
    if ($script:JobInfo) { $script:JobInfo.Failure = @{ code = $Code; message = $Plain } }
    if ($Plain -ne $Message) { Write-MbtLog DETAIL "Technical message: $Message" }
    [pscustomobject]@{ Code = $Code; Message = $Plain }
}

#endregion

#region Job status -----------------------------------------------------------------------------

function Read-MbtJsonFile {
    <# A JSON file as an object (or a hashtable): dates stay text (ConvertFrom-Json turns ISO strings into dates, from which -DateKind String is the way back, PowerShell 7.5). #>
    param([Parameter(Mandatory)][string]$Path, [switch]$AsHashtable)
    $text = Get-Content -LiteralPath $Path -Raw
    $args = @{}
    if ($AsHashtable) { $args.AsHashtable = $true }
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $args.DateKind = 'String' }
    $text | ConvertFrom-Json @args
}

function Write-MbtJobStatus {
    <#
    .SYNOPSIS
        Writes (or updates) status.json in a job folder: what the Continue list of the console reads.
    .DESCRIPTION
        Fields: v, jobId, task, title, mode, store, source, destination, batch (when the job belongs to one), state (running | stopped | resumable | needs-decision | complete | error), exitCode,
        counts, next, reason, step (the step that works: id, title, index, of, done, total), error (code and plain message of the failure that ended the job), started, runStarted (the start of the
        process that writes the file: a job that runs again has a new one), updated, lastEvent, pid. A call updates the fields it is given and keeps the others; -NewRun starts a run: the
        process start is written and the reason, the next step and the error of the run before are cleared.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$JobFolder,
        [Parameter(Mandatory)][ValidateSet('running', 'stopped', 'resumable', 'needs-decision', 'complete', 'error')][string]$State,
        [string]$JobId, [string]$Task, [string]$Title, [string]$Mode, [string]$Store, [string]$Source, [string]$Destination, [string]$Batch,
        [hashtable]$Counts, [Nullable[int]]$ExitCode, [string]$Next, [string]$Reason,
        # the period of an export (see ConvertTo-MbtPeriodField); a job without one has no period field
        [System.Collections.IDictionary]$Period,
        # the step that works (id, title, index, of, done, total) and the failure that ended the job (code, message)
        [System.Collections.IDictionary]$Step,
        [System.Collections.IDictionary]$Failure,
        [switch]$NewRun
    )
    if (-not (Test-Path -LiteralPath $JobFolder)) { New-Item -ItemType Directory -Path $JobFolder -Force | Out-Null }
    $file = Join-Path $JobFolder 'status.json'
    $s = [ordered]@{ v = 1; jobId = $null; task = $null; title = $null; mode = $null; store = $null; source = $null; destination = $null; batch = $null; state = $null; exitCode = $null; counts = @{}; next = $null; reason = $null; started = $null; updated = $null; lastEvent = $null; pid = $PID }
    if (Test-Path -LiteralPath $file) {
        try { $old = Read-MbtJsonFile -Path $file -AsHashtable; foreach ($k in $old.Keys) { $s[$k] = $(if ($old[$k] -is [datetime]) { $old[$k].ToUniversalTime().ToString('yyyy-MM-dd\THH:mm:ss.fff\Z') } else { $old[$k] }) } } catch { }
    }
    $now = [DateTime]::UtcNow.ToString('yyyy-MM-dd\THH:mm:ss.fff\Z')
    if (-not $s.started) { $s.started = $now }
    $s.state = $State; $s.updated = $now; $s.pid = $PID
    if ($NewRun -or -not $s.Contains('runStarted') -or -not $s.runStarted) { $s.runStarted = $now }
    if ($NewRun) { $s.reason = $null; $s.next = $null; $s.error = $null }
    $s.lastEvent = if ($script:EventLog) { [MailboxTransfer.EventLog]::Iso($script:EventLog.LastEventUtc) } else { $now }
    foreach ($pair in @(@('jobId', $JobId), @('task', $Task), @('title', $Title), @('mode', $Mode), @('store', $Store), @('source', $Source), @('destination', $Destination), @('batch', $Batch), @('next', $Next), @('reason', $Reason))) { if ($pair[1]) { $s[$pair[0]] = $pair[1] } }
    if ($Counts) { $s.counts = $Counts }
    if ($Period) { $s.period = $Period }
    if ($Step) { $s.step = $Step }
    if ($Failure) { $s.error = $Failure }
    if ($PSBoundParameters.ContainsKey('ExitCode') -and $null -ne $ExitCode) { $s.exitCode = [int]$ExitCode }
    $json = $s | ConvertTo-Json -Depth 6
    $tmp = "$file.$PID.tmp"
    [IO.File]::WriteAllText($tmp, $json, [Text.UTF8Encoding]::new($false))
    try { Move-Item -LiteralPath $tmp -Destination $file -Force } catch { [IO.File]::WriteAllText($file, $json, [Text.UTF8Encoding]::new($false)); Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}

function Get-MbtJob {
    <#
    .SYNOPSIS
        The jobs found in a work folder (<WorkFolder>\jobs\<job>\status.json), newest first: the list of "Continue a job". -ExcludeFolder: names of job folders that are left out without being read. -Name: only the job whose folder has that name (whatever the case).
    .DESCRIPTION
        A job whose state is running but whose process is gone (crash, power loss, killed) is reported with EffectiveState resumable and
        Interrupted = $true; if the process is still there, Alive is $true ("running elsewhere").
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$WorkFolder, [int]$Limit = 50, [string[]]$ExcludeFolder, [string]$Name)
    $jobs = Join-Path $WorkFolder 'jobs'
    if (-not (Test-Path -LiteralPath $jobs)) { return }
    # the newest folders only (a status.json is replaced with every update, which touches its folder), and not the ones the caller already knows about (the jobs of a batch that is complete)
    $skip = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($n in $ExcludeFolder) { if ($n) { [void]$skip.Add($n) } }
    $newest = if ($Name) { @([IO.DirectoryInfo]::new($jobs).EnumerateDirectories() | Where-Object { $_.Name -ieq $Name }) }
    else { @([IO.DirectoryInfo]::new($jobs).EnumerateDirectories() | Where-Object { -not $skip.Contains($_.Name) } | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First ([math]::Max($Limit * 4, 200))) }
    $found = foreach ($dir in $newest) {
        $file = Join-Path $dir.FullName 'status.json'
        if (-not (Test-Path -LiteralPath $file)) { continue }
        try { $s = Read-MbtJsonFile -Path $file } catch { continue }
        $get = { param($n) $p = $s.PSObject.Properties[$n]; if ($p) { $p.Value } }
        $parse = { param($v, $fallback) if ($v -is [datetime]) { $v.ToUniversalTime() } elseif ($v) { [DateTime]::Parse([string]$v, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal) } else { $fallback } }
        $started = & $parse (& $get 'started') $dir.CreationTimeUtc
        $updated = & $parse (& $get 'updated') $dir.LastWriteTimeUtc
        $runStarted = & $parse (& $get 'runStarted') $started
        $state = [string](& $get 'state'); $jobPid = & $get 'pid'
        $alive = $false
        if ($state -eq 'running' -and $jobPid) {
            $proc = Get-Process -Id ([int]$jobPid) -ErrorAction SilentlyContinue
            if ($proc) { try { $alive = $proc.StartTime.ToUniversalTime() -le $runStarted.AddSeconds(30) } catch { $alive = $true } }
        }
        $effective = if ($state -eq 'running' -and -not $alive) { 'resumable' } else { $state }
        [pscustomobject]@{
            JobId = & $get 'jobId'; Task = & $get 'task'; Title = & $get 'title'; Mode = & $get 'mode'; Store = & $get 'store'; State = $state; EffectiveState = $effective
            Alive = $alive; Interrupted = ($state -eq 'running' -and -not $alive); ExitCode = & $get 'exitCode'; Counts = & $get 'counts'; Next = & $get 'next'; Reason = & $get 'reason'; Batch = & $get 'batch'
            Source = & $get 'source'; Destination = & $get 'destination'; Step = & $get 'step'; Failure = & $get 'error'; Name = $dir.Name
            Started = $started; Updated = $updated; Folder = $dir.FullName; EventsFile = (Join-Path $dir.FullName 'events.jsonl')
        }
    }
    @($found | Sort-Object Updated -Descending | Select-Object -First $Limit)
}

function Test-MbtFolderLink {
    <# True when a folder entry is a link that must not be followed: a reparse point that redirects to another path, or whose type is not known. A cloud file or folder (OneDrive), a deduplicated or a compressed item is an ordinary entry. #>
    param([Parameter(Mandatory)][IO.FileSystemInfo]$Entry)
    if (-not ($Entry.Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $false }
    try { return [bool](Get-RefusedReparseTag $Entry) } catch { return $true }
}

function Remove-MbtFolderTree {
    <# Removes what is in a folder, the folder itself stays; a link (junction or symbolic link) is removed and never followed, so what it points to is never touched. -KeepFirst: a file of the folder that is left for the caller. #>
    param([Parameter(Mandatory)][string]$Path, [string]$KeepFirst)
    foreach ($entry in [IO.DirectoryInfo]::new($Path).EnumerateFileSystemInfos()) {
        if ($KeepFirst -and $entry.Name -ieq $KeepFirst) { continue }
        $link = Test-MbtFolderLink $entry
        if ($entry -is [IO.DirectoryInfo]) {
            if (-not $link) { Remove-MbtFolderTree -Path $entry.FullName }
            [IO.Directory]::Delete($entry.FullName)
        } else {
            if ($entry.Attributes -band [IO.FileAttributes]::ReadOnly) { $entry.Attributes = [IO.FileAttributes]::Normal }
            $entry.Delete()
        }
    }
}

function Invoke-MbtJobRetention {
    <#
    .SYNOPSIS
        Deletes the folders of the jobs that are finished and older than the retention (Jobs.RetentionDays of the configuration, 90 days; 0 keeps everything).
    .DESCRIPTION
        Only the direct subfolders of <WorkFolder>\jobs are ever looked at, and only a job whose status.json says that it is finished (state complete or error) and whose last
        update is older than the retention is deleted. Kept, always: a job that can still be continued (not complete or error: stopped, partial, waiting for a decision, still
        running, or that never wrote its end), a job of a batch that is not finished (a mailbox of the batch is not complete: the batch may be run again), a folder without a readable status.json, a folder that is a link
        to somewhere else, the folder named by -Keep (the job that is starting), and a folder that a job that is kept names in its request (a store, an output, a file). The checks of a plan
        (task ending in -plan) write nothing: their folders are removed after one day, whatever their state. The stores, the selections and the files a job wrote
        (PST, EML) are not in the jobs folder: they are never touched. The overview of all the jobs is written again when something was removed. What was removed is written
        to the log, one line for each folder. Returns RetentionDays, JobsFolder, Removed, Failed, Protected (names of folders) and Overview.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Work')][string]$WorkFolder,
        [Parameter(Mandatory, ParameterSetName = 'Job')][string]$JobFolder,
        [ValidateRange(0, 3650)][Nullable[int]]$RetentionDays,
        [Parameter(ParameterSetName = 'Work')][string]$Keep,
        # the overview that is written after a purge is stopped after this many seconds (0 = no limit): the next job or the console finishes it
        [ValidateRange(0, 86400)][int]$OverviewBudgetSeconds = 0
    )
    Set-StrictMode -Version Latest
    if ($PSCmdlet.ParameterSetName -eq 'Job') {
        # the entry script knows its own job folder only: its work folder is the one that holds its jobs folder, and the job that starts is never removed
        $parent = Split-Path ([IO.Path]::GetFullPath($JobFolder)) -Parent
        if (-not $parent -or (Split-Path $parent -Leaf) -ine 'jobs') { return $null }
        $WorkFolder = Split-Path $parent -Parent
        $Keep = $JobFolder
    }
    $days =if ($null -ne $RetentionDays) { [int]$RetentionDays } else { [int](Import-MbtConfiguration).Jobs.RetentionDays }
    $jobsFolder = [IO.Path]::GetFullPath((Join-Path $WorkFolder 'jobs')).TrimEnd('\')
    $result = [pscustomobject]@{ RetentionDays = $days; JobsFolder = $jobsFolder; Removed = @(); Failed = @(); Protected = @(); Overview = $null }
    $batchHeld = [Collections.Generic.List[string]]::new()
    if ($days -le 0 -or -not [IO.Directory]::Exists($jobsFolder)) { return $result }
    $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
    $limit = [datetime]::UtcNow.AddDays(-$days)
    $limitSeconds = [long][math]::Floor(($limit - $epoch).TotalSeconds)
    $planLimit = [datetime]::UtcNow.AddDays(-1)
    $planLimitSeconds = [long][math]::Floor(($planLimit - $epoch).TotalSeconds)
    $keepName = if ($Keep) { [IO.Path]::GetFileName([IO.Path]::GetFullPath($Keep).TrimEnd('\')) } else { '' }
    $held = Get-MbtBatchProtection -WorkFolder $WorkFolder

    # the folders of finished jobs that were last touched before the limit (a folder that was touched since cannot be old: its status.json is rewritten with every update), and the checks of a plan after a day
    $old = [Collections.Generic.List[IO.DirectoryInfo]]::new()
    $planFolder = [regex]::new('-plan-[0-9a-fA-F]{4}$', [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    foreach ($dir in [IO.DirectoryInfo]::new($jobsFolder).EnumerateDirectories()) {
        if ((Test-MbtFolderLink $dir) -or $dir.Name -ieq $keepName) { continue }
        if ($dir.LastWriteTimeUtc -ge $planLimit) { continue }
        $isPlan = $planFolder.IsMatch($dir.Name)
        if (-not $isPlan -and $dir.LastWriteTimeUtc -ge $limit) { continue }
        $status = Read-MbtOverviewStatus -Path ([IO.Path]::Combine($dir.FullName, 'status.json'))
        # the check of a plan is a job of its own that writes nothing: its folder name says it (<time>-<task>-plan-<id>)
        if ($isPlan) {
            $stamp = if ($null -ne $status) { ConvertTo-MbtOverviewSeconds $(if ($status.ContainsKey('updated')) { $status.updated } elseif ($status.ContainsKey('lastEvent')) { $status.lastEvent } else { $null }) } else { $null }
            if ($null -eq $stamp) { $stamp = [long][math]::Floor(($dir.LastWriteTimeUtc - $epoch).TotalSeconds) }
            if ($stamp -lt $planLimitSeconds) { $old.Add($dir) }
            continue
        }
        if ($null -eq $status -or -not $status.ContainsKey('state') -or [string]$status.state -notin 'complete', 'error') { continue }
        $updated = ConvertTo-MbtOverviewSeconds $(if ($status.ContainsKey('updated')) { $status.updated } elseif ($status.ContainsKey('lastEvent')) { $status.lastEvent } else { $null })
        if ($null -eq $updated -or $updated -ge $limitSeconds) { continue }
        # a job of a batch that is not finished stays: the batch may be run again
        $jobBatch = if ($status.ContainsKey('batch')) { [string]$status.batch } else { '' }
        if ($held.Jobs.Contains($dir.Name) -or ($jobBatch -and $held.Batches.Contains($jobBatch))) { $batchHeld.Add($dir.Name); continue }
        $old.Add($dir)
    }
    if (-not $old.Count) { $result.Protected = $batchHeld.ToArray(); return $result }

    # a folder that a job that stays names in its request (a store, an output, a file) is not removed with its job
    $own = @('events.jsonl', 'status.json', 'stop.request', 'stdout.txt', 'stderr.txt', 'request.json', 'report.json', 'report.csv', 'report.html', 'temp', 'choice.folders.txt', 'choice.items.txt')
    $prefix = $jobsFolder + '\'
    $oldNames = @{}
    foreach ($dir in $old) { $oldNames[$dir.Name] = $true }
    $named = @{}
    $reads = {
        param([string]$Folder, [bool]$IsOwn)
        $leaf = [IO.Path]::GetFileName($Folder)
        $file =[IO.Path]::Combine($Folder, 'request.json')
        if (-not [IO.File]::Exists($file)) { return }
        $text = $null
        try { $text = [IO.File]::ReadAllText($file) } catch { return }
        foreach ($m in [regex]::Matches($text, '"([^"]*[\\/][^"]*)"')) {
            $path = $m.Groups[1].Value.Replace('\\', '\').Replace('/', '\')
            if (-not $path.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
            $parts = $path.Substring($prefix.Length).Split('\')
            if ($parts[0] -ine $leaf) { $named[$parts[0]] = $true }
            elseif ($IsOwn -and $parts.Count -gt 1 -and $parts[1] -notin $own) { $named[$leaf] = $true }
        }
    }
    foreach ($dir in [IO.Directory]::EnumerateDirectories($jobsFolder)) {
        $leaf = [IO.Path]::GetFileName($dir)
        if ($oldNames.ContainsKey($leaf)) { & $reads $dir $true } else { & $reads $dir $false }
    }

    $removed = [Collections.Generic.List[string]]::new(); $failed = [Collections.Generic.List[string]]::new(); $protected = [Collections.Generic.List[string]]::new()
    foreach ($dir in $old) {
        $name = $dir.Name
        if ($named.ContainsKey($name)) { $protected.Add($name); continue }
        # never anything but a direct subfolder of the jobs folder
        if (-not [string]::Equals([IO.Path]::GetDirectoryName($dir.FullName), $jobsFolder, [StringComparison]::OrdinalIgnoreCase)) { continue }
        if (-not $PSCmdlet.ShouldProcess($dir.FullName, 'Remove the folder of a finished job')) { $removed.Add($name); continue }
        try {
            # status.json goes last: a folder that could not be removed whole still says that it is finished, and the next job tries again; a link is removed, never followed
            Remove-MbtFolderTree -Path $dir.FullName -KeepFirst 'status.json'
            [IO.File]::Delete([IO.Path]::Combine($dir.FullName, 'status.json'))
            [IO.Directory]::Delete($dir.FullName)
            $removed.Add($name)
            Write-MbtLog INFO "Job folder removed (finished, older than $days days): $($dir.FullName)"
        } catch {
            $failed.Add($name)
            Write-MbtLog WARN "Job folder not removed ($($dir.FullName)): $($_.Exception.Message)"
        }
    }
    $result.Removed = $removed.ToArray(); $result.Failed = $failed.ToArray(); $result.Protected = @($protected.ToArray()) + @($batchHeld.ToArray())
    if ($removed.Count -and -not $WhatIfPreference) {
        try { $result.Overview = Write-MbtJobOverview -WorkFolder $WorkFolder -TimeBudgetSeconds $OverviewBudgetSeconds }
        catch { Write-MbtLog WARN "The overview of all the jobs could not be written: $($_.Exception.Message)" }
    }
    return $result
}

#endregion

#region Stop request, keep awake -----------------------------------------------------------------

function Start-MbtStopWatch {
    <# Watches a stop-request file: when it exists, Get-MbtStopToken is cancelled (as Ctrl+C does) and Test-MbtStopRequested is true. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [int]$PollMilliseconds = 1000)
    Initialize-MbtEngine
    Stop-MbtStopWatch
    $script:StopWatcher = [MailboxTransfer.StopWatcher]::new([IO.Path]::GetFullPath($Path), $PollMilliseconds)
}

function Stop-MbtStopWatch {
    [CmdletBinding()]
    param()
    if ($script:StopWatcher) { $script:StopWatcher.Dispose(); $script:StopWatcher = $null }
}

function Test-MbtStopRequested {
    [CmdletBinding()]
    [OutputType([bool])]
    param()
    return [bool]($script:StopWatcher -and $script:StopWatcher.IsRequested)
}

function Get-MbtStopToken {
    <# The token cancelled by a stop request ([Threading.CancellationToken]::None without a watcher). #>
    [CmdletBinding()]
    [OutputType([Threading.CancellationToken])]
    param()
    if ($script:StopWatcher) { return $script:StopWatcher.Token }
    return [Threading.CancellationToken]::None
}

function Start-MbtKeepAwake {
    <# Windows does not go to sleep by idle until Stop-MbtKeepAwake (a closed lid, Sleep chosen by hand or a restart still stop the PC). #>
    [CmdletBinding()]
    param()
    Initialize-MbtEngine
    if ($script:KeepAwake) { return $script:KeepAwake }
    $script:KeepAwake = [MailboxTransfer.AwakeKeeper]::Begin()
    return $script:KeepAwake
}

function Stop-MbtKeepAwake {
    [CmdletBinding()]
    param()
    if ($script:KeepAwake) { $script:KeepAwake.Dispose(); $script:KeepAwake = $null }
}

#endregion

#region Capabilities ----------------------------------------------------------------------------

function Get-MbtCapability {
    <#
    .SYNOPSIS
        What this engine can do, decided from the entry script's parameters and the module's commands: the console shows what is missing as
        "coming in this version" and lights it up when it is there.
    .DESCRIPTION
        Events        parameter -EventsFile of the entry script
        PstExport     Mode ExportPst          PstCheck  Mode CheckPst          PstRepair  Mode RepairPst
        PstImport     Mode ImportPst (an import from a PST file: the entry script takes -PstPath, -TargetRoot)
        FolderChoice  parameters -IncludeFolder / -ExcludeFolder: a PST or a folder of .eml files is imported (or a PST copied) in part
        PstCopy       Mode ExportPst with -PstPath (a PST copied into new PST files: -IncludeFolder, -FolderFile, -IncludeItemFile)
        PstPreview    command Get-MbtPstPreview (the text and attachments of a message of a PST)
        EmlExport     Mode ExportEml          EmlImport  Mode ImportEml
        AppOnly       parameter -CertificateThumbprint of the entry script (sign-in as the application with a certificate, for every mode)
        SharedMailbox parameter -MailboxId of the entry script that takes an SMTP address / UPN (command Resolve-MbtMailboxAddress): a shared
                      mailbox or another user's mailbox is given by its address
        ExchangeSource  parameter -SourceServer of the entry script (an Exchange Server, on-premises, read through EWS by an export, a browse or a copy)
    #>
    [CmdletBinding()]
    param([string]$EntryScript = (Join-Path $script:ToolRoot 'Invoke-MailboxTransfer.ps1'))
    $cmd = Get-Command -Name $EntryScript -CommandType ExternalScript -ErrorAction Stop
    $modes = @()
    if ($cmd.Parameters.ContainsKey('Mode')) { $modes = @($cmd.Parameters['Mode'].Attributes | Where-Object { $_ -is [System.Management.Automation.ValidateSetAttribute] } | ForEach-Object { $_.ValidValues }) }
    $has = { param($n) $cmd.Parameters.ContainsKey($n) }
    [pscustomobject]@{
        Events        = [bool](& $has 'EventsFile')
        StopFile      = [bool](& $has 'StopFile')
        KeepAwake     = [bool](& $has 'KeepAwake')
        PstExport     = $modes -contains 'ExportPst'
        PstCheck      = $modes -contains 'CheckPst'
        PstRepair     = $modes -contains 'RepairPst'
        PstImport     = ($modes -contains 'ImportPst') -and [bool](& $has 'PstPath')
        FolderChoice  = [bool](& $has 'IncludeFolder')
        PstCopy       = ($modes -contains 'ExportPst') -and [bool](& $has 'IncludeItemFile') -and [bool](& $has 'FolderFile')
        PstPreview    = [bool](Get-Command -Name Get-MbtPstPreview -ErrorAction SilentlyContinue)
        EmlExport     = $modes -contains 'ExportEml'
        EmlImport     = $modes -contains 'ImportEml'
        AppOnly       = [bool](& $has 'CertificateThumbprint')
        SharedMailbox = [bool]((& $has 'MailboxId') -and (Get-Command -Name Resolve-MbtMailboxAddress -ErrorAction SilentlyContinue))
        ExchangeSource = [bool](& $has 'SourceServer')
        Modes         = $modes
    }
}

#endregion

#region Progress of the long jobs -----------------------------------------------------------------

function Set-MbtJobPhase {
    <# A job that does two jobs in one process (a copy: the export, then the import) says which one it is in: the progress of the engine then follows that half, its steps and its counters. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('export', 'import')][string]$Phase, [ValidateRange(1, 9)][int]$Part = 1)
    if (-not $script:JobInfo) { return }
    $script:JobInfo.Phase = $Phase
    $script:JobInfo.Part = $Part
    $p = $script:JobProgress
    $p.Step = ''; $p.Detail = ''; $p.ThrottleSeen = 0; $p.WindowsSeen = 0
}

function Get-MbtJobPhase {
    <# export or import for the progress of the job: the half a copy is in, else the task of the job. #>
    if ($script:JobInfo.Phase) { return [string]$script:JobInfo.Phase }
    return [string]$script:JobInfo.Task
}

function Get-MbtJobStepKey {
    <# The id of a step as the events of this job write it: the steps of the import of the second part of a copy of two places (the Archive after the Primary) are check-2, folders-2, send-2, reconcile-2 and final-2. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Id)
    $part = if ($script:JobInfo -and $script:JobInfo.ContainsKey('Part')) { [int]$script:JobInfo.Part } else { 1 }
    if ($part -gt 1 -and $script:JobInfo.Phase -eq 'import' -and $Id -in 'check', 'folders', 'send', 'reconcile', 'final') { return "$Id-$part" }
    return $Id
}

function Get-MbtJobStepBase {
    <# The step without its part: send-2 is send. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Id)
    return ($Id -replace '-\d$', '')
}

function Get-MbtJobStepOrder {
    switch (Get-MbtJobPhase) {
        'export' { @('tree', 'list', 'download', 'verify', 'pst', 'pstcheck') }
        'import' { @('check', 'folders', 'send', 'reconcile', 'final' | ForEach-Object { Get-MbtJobStepKey $_ }) }
        default { @() }
    }
}

function Update-MbtJobProgress {
    <#
    .SYNOPSIS
        Called by Wait-MbtTransferJob on every poll: the step events of the job phases and counters, the wait events of the throttling
        answers, the rate events of the windows, a warn event per engine message that is a warning. Does nothing without an event log.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Job, [string[]]$Messages = @(), [switch]$Final)
    if (-not $script:EventLog -or -not $script:JobInfo) { return }
    $p = $script:JobProgress
    $snap = $Job.Snapshot()
    $order = @(Get-MbtJobStepOrder)
    $export = (Get-MbtJobPhase) -eq 'export'
    $current = switch -Regex ($snap.Phase) {
        '^tree$' { 'tree' } '^inventory$' { 'list' } '^export$' { 'download' }
        '^check$' { 'check' } '^folders$|^plan$' { 'folders' } '^import$' { 'send' } '^reconcile$' { 'reconcile' }
        default { '' }
    }
    if ($current) { $current = Get-MbtJobStepKey $current }
    if ($current -and $order -contains $current -and $current -ne $p.Step) {
        $i = [array]::IndexOf($order, $current)
        # the steps before the current one are done (a reconcile pass is a side step of the send step)
        if ((Get-MbtJobStepBase $current) -ne 'reconcile' -and $i -gt 0) {
            foreach ($s in @($order[0..($i - 1)])) {
                if ($script:JobInfo.Steps[$s] -in 'waiting', 'running') {
                    # the listing is over: with a period it says how many items were left out (all the locations of the run together)
                    $note = if ($s -eq 'list') { Get-MbtPeriodListNote -Job $Job } else { $null }
                    if ($note) { Write-MbtJobStep -Id $s -State done -Msg $note } else { Write-MbtJobStep -Id $s -State done }
                }
            }
        }
        Write-MbtJobStep -Id $current -State running
        $p.Step = $current
    }
    # what the step says it does now ("1,240 folders read"): written when it changes
    $detail = if ($snap.PSObject.Properties['Detail']) { [string]$snap.Detail } else { '' }
    if ($p.Step -and $detail -and $detail -ne $p.Detail -and $script:JobInfo.Steps[$p.Step] -eq 'running') {
        $p.Detail = $detail
        Write-MbtJobStep -Id $p.Step -State running -Msg $detail
    }
    $counting = if ($export) { 'download' } else { Get-MbtJobStepKey 'send' }
    # the folders that changed since the last poll (the Run page lists them)
    try { if ($Job.Metrics -and $Job.Metrics.Folders) { [void][MailboxTransfer.FolderEventPump]::Write($script:EventLog, $Job.Metrics.Folders, $counting) } } catch { }
    if ($p.Step -eq $counting -or ((Get-MbtJobStepBase $p.Step) -eq 'reconcile' -and -not $export)) {
        Write-MbtJobStep -Id $counting -State running -Done $snap.Items -Total $snap.TotalItems -Bytes $snap.Bytes -BytesTotal $snap.TotalBytes
    }
    # throttling answers (429 / 503) since the last poll
    try {
        $events = @($Job.GetThrottleEvents())
        if ($events.Count -gt $p.ThrottleSeen) {
            foreach ($e in $events[$p.ThrottleSeen..($events.Count - 1)]) {
                $p.Waited += $e.WaitSeconds
                $script:EventLog.Wait('throttle', [math]::Round($e.WaitSeconds, 1), ($p.ThrottleSeen + 1), [math]::Round($p.Waited, 1))
                $p.ThrottleSeen++
            }
        }
    } catch { }
    $windows = @($Job.GetWindows())
    if ($windows.Count -gt $p.WindowsSeen) {
        foreach ($w in $windows[$p.WindowsSeen..($windows.Count - 1)]) { $script:EventLog.Rate('5m', $w.GiBPerHour) }
        $p.WindowsSeen = $windows.Count
    }
    foreach ($m in $Messages) {
        if ($m -match 'failed|not listed|not created|not imported|refused|Unknown|lowered' -and $m -notmatch '^throttled' -and $p.Warns -lt 500) {
            $p.Warns++
            $script:EventLog.Warn('engine', $p.Step, $null, $m)
        }
    }
    if ($Final) {
        $done = if ($Job.Cancelled -or $Job.Error) { $null } else { 'done' }
        # the job ended well: every step of the job is done, also the ones that went by between two polls
        foreach ($s in $order) {
            if ($done -and (Get-MbtJobStepBase $s) -in 'tree', 'list', 'download', 'check', 'folders', 'send', 'reconcile' -and $script:JobInfo.Steps[$s] -ne 'done') {
                if ($s -eq $counting) { Write-MbtJobStep -Id $s -State done -Done $snap.Items -Total $snap.TotalItems -Bytes $snap.Bytes -BytesTotal $snap.TotalBytes } else { Write-MbtJobStep -Id $s -State done }
            }
        }
        if ($export) { $result = Get-MbtJobPeriodResult -Job $Job; if ($result) { $script:JobInfo.PeriodOutside = [long]$script:JobInfo.PeriodOutside + [long]$result.ItemsOutsidePeriod } }
        if ($export -and $done) { Write-MbtJobStep -Id verify -State done -Msg 'Each item is checked against its fingerprint as it arrives.' }
        if ($Job.Error) { if ($p.Step) { Write-MbtJobStep -Id $p.Step -State failed -Msg $Job.Error.Message } }
    }
}

function Get-MbtJobPeriodResult {
    <# The result of an export job that has a period (the engine's ExportResult), or $null. #>
    param($Job)
    if (-not $Job -or -not $Job.PSObject.Properties['Result'] -or -not $Job.Result) { return $null }
    if (-not $Job.Result.PSObject.Properties['Period'] -or -not $Job.Result.Period) { return $null }
    return $Job.Result
}

function Get-MbtPeriodListNote {
    <# "25 items outside the period left out; on the received date" (the items of the earlier locations of the run included), or $null when the job has no period or has not counted yet. #>
    param($Job)
    $result = Get-MbtJobPeriodResult -Job $Job
    if (-not $result) { return $null }
    $before = [long]$script:JobInfo.PeriodOutside
    $outside = $before + [long]$result.ItemsOutsidePeriod
    $text = '{0} {1} outside the period left out' -f $outside.ToString('N0', [Globalization.CultureInfo]::InvariantCulture), $(if ($outside -eq 1) { 'item' } else { 'items' })
    if ([long]$result.ItemsWithoutDate -gt 0) { $text += '; {0} without a date kept' -f ([long]$result.ItemsWithoutDate).ToString('N0', [Globalization.CultureInfo]::InvariantCulture) }
    if ($result.PSObject.Properties['PeriodDate'] -and $result.PeriodDate) {
        $folders = @($result.FoldersOnArrivalDate).Count
        $text += switch ([string]$result.PeriodDate) {
            'received' { '; on the received date' }
            'arrival' { '; on the arrival date, not the received date' }
            default { "; on the received date, $folders $(if ($folders -eq 1) { 'folder' } else { 'folders' }) on the arrival date" }
        }
    }
    return $text
}

function Get-MbtPstProgressHook {
    <#
    .SYNOPSIS
        The progress callback of a PST check (Kind Check) or of a repair (Kind Repair) that writes step events, or $null when no event log
        is open for such a job. It receives a [MailboxTransfer.PstProgress].
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Check', 'Repair')][string]$Kind)
    if (-not $script:EventLog -or -not $script:JobInfo) { return $null }
    if ($Kind -eq 'Check' -and $script:JobInfo.Task -ne 'check') { return $null }
    if ($Kind -eq 'Repair' -and $script:JobInfo.Task -ne 'repair') { return $null }
    $state = @{ Stage = 'before'; Phase = ''; Watch = [Diagnostics.Stopwatch]::StartNew() }
    if ($Kind -eq 'Check') {
        return {
            param($e)
            if ($e.Phase -ne $state.Phase -or $state.Watch.ElapsedMilliseconds -ge 500) {
                $state.Phase = $e.Phase; $state.Watch.Restart()
                Write-MbtJobStep -Id check -State running -Bytes $e.BytesDone -BytesTotal $e.BytesTotal -Done $e.Items -Total $e.ItemsTotal -Msg $e.Phase
            }
        }.GetNewClosure()
    }
    return {
        param($e)
        if ($e.Phase -eq 'repair') {
            if ($state.Stage -eq 'before') {
                Write-MbtJobStep -Id before -State done
                $state.Stage = 'repair'
            }
            if ($state.Phase -ne 'repair' -or $state.Watch.ElapsedMilliseconds -ge 500) {
                $state.Phase = 'repair'; $state.Watch.Restart()
                Write-MbtJobStep -Id scan -State running -Done $e.Items -Total $e.ItemsTotal
                Write-MbtJobStep -Id write -State running -Done $e.Items -Total $e.ItemsTotal
            }
            return
        }
        if ($state.Stage -eq 'repair') {
            $state.Stage = 'after'
            Write-MbtJobStep -Id scan -State done
            Write-MbtJobStep -Id write -State done
        }
        if ($e.Phase -ne $state.Phase -or $state.Watch.ElapsedMilliseconds -ge 500) {
            $state.Phase = $e.Phase; $state.Watch.Restart()
            Write-MbtJobStep -Id $(if ($state.Stage -eq 'after') { 'after' } else { 'before' }) -State running -Bytes $e.BytesDone -BytesTotal $e.BytesTotal -Msg $e.Phase
        }
    }.GetNewClosure()
}

function Start-MbtFolderEvents {
    <#
    .SYNOPSIS
        The progress per folder of a job that runs in the calling thread (PST export, EML export and import): a tracker to hand to the engine
        and a timer that writes the folders that changed as object events of -Step (and, with -StepEvents, the step event of the same id with the sums).
        Returns $null when no event log is open (the engine is then not asked to follow the folders).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Step, [switch]$StepEvents)
    if (-not $script:EventLog) { return $null }
    Initialize-MbtEngine
    $tracker = [MailboxTransfer.FolderTracker]::new()
    $pump = [MailboxTransfer.FolderEventPump]::new($script:EventLog, $tracker, $Step, 1000, $(if ($StepEvents) { $Step }))
    [pscustomobject]@{ Tracker = $tracker; Pump = $pump }
}

function Stop-MbtFolderEvents {
    <# Writes the last changes and stops the timer (safe on $null). #>
    [CmdletBinding()]
    param($Handle)
    if ($Handle -and $Handle.Pump) { $Handle.Pump.Dispose() }
}

function Write-MbtPstExportEvent {
    <# Maps a progress of the PST export (phase plan, write, check, manifest, done) to the steps pst and pstcheck. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Progress)
    if (-not $script:EventLog -or -not $script:JobInfo -or -not $script:JobInfo.Steps.ContainsKey('pst')) { return }
    switch ($Progress.Phase) {
        'write' { Write-MbtJobStep -Id pst -State running -Done $Progress.ItemsDone -Total $Progress.ItemsTotal -Bytes $Progress.BytesDone -BytesTotal $Progress.BytesTotal -Msg ("part {0}" -f $Progress.PartIndex) }
        'check' { if ($script:JobInfo.Steps.ContainsKey('pstcheck')) { Write-MbtJobStep -Id pstcheck -State running -Bytes $Progress.BytesDone -BytesTotal $Progress.BytesTotal -Msg ("part {0}" -f $Progress.PartIndex) } }
        'done' {
            Write-MbtJobStep -Id pst -State done -Done $Progress.ItemsDone -Total $Progress.ItemsTotal -Bytes $Progress.BytesDone -BytesTotal $Progress.BytesTotal
            if ($script:JobInfo.Steps.ContainsKey('pstcheck')) { Write-MbtJobStep -Id pstcheck -State done }
        }
    }
}

#endregion

# SIG # Begin signature block
# MIImFgYJKoZIhvcNAQcCoIImBzCCJgMCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD1l7Us1ulEDirC
# Rv7RmejzX349dzWZP1n3ta9iqufJRaCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# wZislcdCZuS6MYIX/TCCF/kCAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCCXlGsygErg
# RQvSGQSV1sBx9pa03I84hEjoJqA69X8C6zANBgkqhkiG9w0BAQEFAASCAgCqBv1O
# mlQn8umwiMf2bn52zfP7IgKdzxWlFQzqiBNpiKy5wZWoQknPTp31RgAXqo0UmTRD
# Q+rj9h15AUOSmlGxFS8vEYXVMLccqUxvm4+SOSs1vOrvsE1UXQ1z5yXvMv++jzbG
# oEi7iCbHtXuzrT3RjO2hLUYjMqb/a0asTK99a6GbIDy7dLpiuy6KU7QE+iqkl0wR
# AsFB2zh9QaXljqDtpz3o+TFDTS7FrdoB8f+xNeFgbuq4ShrBPyYOAtilvjS3QYRw
# X8HORrGg7WgmqxzMX7sS2p0okUgxKoEOLMF44dBvl139mbcRgEdAzNNb19nHw/5n
# YzJ3tfm7bAgjMeBomqrBp9T6ZhB1QEkQGHqYroS2vl/jmuqRUqdyGqeDt73/kyWe
# feKIHo1cb0LyR0pNBSY6IoWdX2AIi3nOHa1OdDd4T1Z4ONumjzblQIsAPspYdYP3
# ZBIgJtMNaP2Aqz/KRph9AKUgdm6+mNOrVOtlpKSqrgOBKl8ZDhPlIeofoqCGV2V0
# vfBfa4gk0UDt3Gs/iqwvXdd7x/Qs+rYNTpYhZO5Q3BKFi32h0nt0f4CcR53eDB8F
# hjfBLjcNReii35ggvM+9LEnoIAaRX/EohytpWVheTYhtEltgcBOUtqwye8kfoaC6
# E3Gl/rCPB1pbOwjFBJmLH+2aRlMBe9yPkRyaFKGCFLowghS2BgorBgEEAYI3AwMB
# MYIUpjCCFKIGCSqGSIb3DQEHAqCCFJMwghSPAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQg5SMO48cbfmuessyX1xy5AXiZewj7VMAFCHFjEI4qvsACCAh8m77Gfzty
# GA8yMDI2MTIzMDE5NDczNlowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# RfHMxnPhRq3rGwB/NfT7+bwYQpbk6PD8dj6Qu9XDNI87MYICVTCCAlECAQEwgYYw
# cjELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9u
# MREwDwYDVQQKDAhTU0wgQ29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBp
# bmcgSXNzdWluZyBSU0EgQ0EgMgIQVEP4N71a7hgBhHK4XNqO4zALBglghkgBZQME
# AgGgggFgMBoGCSqGSIb3DQEJAzENBgsqhkiG9w0BCRABBDAcBgkqhkiG9w0BCQUx
# DxcNMjYxMjMwMTk0NzM2WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQg6isp1Z+8/TCAZLSSh+CZGVJn2eD2
# RMvWVib6heaNrWswgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRGMEQCICcvu3GrNH7E
# 6/1E9VV8sUrgKk7Q/lm3iuQT/2HsRXYDAiAhiXa8kgwnXd66BWAtpR1/5RO0YR8M
# ioeUjO8wsqfoXA==
# SIG # End signature block
