#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the model of a run (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Pure logic, no WPF: the events of a job (package\docs\MailboxTransfer-Events.md, JSON lines) are applied to a run model; the Run and Done
    pages draw that model. The console never parses text lines of the engine. Unknown event kinds and unknown fields are ignored.

    Also here: the honest ETA (a range from the sustained rate, nothing during the first minutes and after a sleep) and the ranges of the Plan
    page (constants in $script:Throughput, Gui.Core.ps1).

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

function Get-MbtGuiProp {
    <# A property of a parsed event, or $Default (strict mode safe). #>
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) { if ($Object.Contains($Name) -and $null -ne $Object[$Name]) { return $Object[$Name] } else { return $Default } }
    $p = $Object.PSObject.Properties[$Name]
    if ($p -and $null -ne $p.Value) { return $p.Value }
    return $Default
}

function New-MbtGuiRun {
    param([string]$Task = 'export', [string]$Title = '', [string]$Unit = 'item')
    [ordered]@{
        Task = $Task; Title = $Title; Unit = $Unit; State = 'running'; Planned = $false
        Steps = [Collections.Generic.List[hashtable]]::new()
        Objects = [Collections.Generic.List[hashtable]]::new()
        Log = [Collections.Generic.List[hashtable]]::new()
        Items = [Collections.Generic.List[hashtable]]::new()
        Decisions = [Collections.Generic.List[hashtable]]::new()
        Warnings = [Collections.Generic.List[hashtable]]::new()
        Waits = @{ Count = 0; Seconds = 0.0; Active = $null }
        Rates = [Collections.Generic.List[hashtable]]::new()
        Samples = [Collections.Generic.List[hashtable]]::new()
        Started = $null; LastEvent = $null; EpochStart = $null
        Done = 0L; Total = 0L; Bytes = 0L; BytesTotal = 0L; ImportHalf = $false
        Sleep = $null; Error = $null; Result = $null; StopRequested = $false; Dirty = $true; EventCount = 0; Resumed = $false
    }
}

function Add-MbtGuiLog {
    param($Run, [string]$Kind, [string]$Text, $At)
    $Run.Log.Insert(0, @{ T = $At; Kind = $Kind; Text = $Text })
    while ($Run.Log.Count -gt 300) { $Run.Log.RemoveAt($Run.Log.Count - 1) }
}

function ConvertTo-MbtGuiTime {
    param($Value)
    if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
    if ($Value -is [string] -and $Value) { try { return [datetimeoffset]::Parse($Value, [cultureinfo]::InvariantCulture).UtcDateTime } catch { return $null } }
    return $null
}

function Find-MbtGuiStep {
    param($Run, [string]$Id)
    foreach ($s in $Run.Steps) { if ($s.Id -eq $Id) { return $s } }
    return $null
}

function Get-MbtGuiRunningNote {
    <# What the engine says it is doing right now: the message of the step that runs ("1,240 folders read"), or '' when it says nothing. #>
    param($Run)
    if (-not $Run) { return '' }
    $note = ''
    foreach ($s in $Run.Steps) { if ($s.State -eq 'running' -and $s.Msg) { $note = [string]$s.Msg } }
    return $note
}

function Get-MbtGuiPlanProgressText {
    <# The line of the plan check while it runs: what the service is being asked, then how long it has been going ("1,240 folders read, 34 s"). #>
    param($Run, $Started, [datetime]$Now = [datetime]::UtcNow)
    $note = Get-MbtGuiRunningNote $Run
    if (-not $note) { $note = 'nothing is changed' }
    if (-not $Started) { return $note }
    return ('{0}, {1}' -f $note, (Format-MbtGuiDuration (($Now - [datetime]$Started).TotalSeconds) -WithSeconds))
}

function Get-MbtGuiPreparingText {
    <# Before the first item the job connects and reads the folders: what it does then, or '' when it is past that (items are counted, the job ended). #>
    param($Run)
    if (-not $Run -or $Run.Result -or $Run.Total -gt 0 -or $Run.State -ne 'running') { return '' }
    $note = Get-MbtGuiRunningNote $Run
    if ($note) { return "**Preparing.** $note." }
    foreach ($s in $Run.Steps) { if ($s.State -eq 'running' -and $s.Title) { return "**Preparing.** $($s.Title)." } }
    if ($Run.Resumed -and -not $Run.Steps.Count) { return '**Resume.** Reading what is already done, then connecting to Microsoft.' }
    return '**Preparing.** Connecting to Microsoft and reading what you chose.'
}

function Update-MbtGuiRunTotals {
    <# The overall bar follows the step that works on items (bytes when known). #>
    param($Run)
    $active = $null
    foreach ($s in $Run.Steps) { if ($s.BytesTotal -gt 0 -and ($s.State -eq 'running' -or -not $active)) { $active = $s } }
    if (-not $active) { foreach ($s in $Run.Steps) { if ($s.State -eq 'running' -and $s.Total -gt 0 -and (-not $active -or $s.Total -gt $active.Total)) { $active = $s } } }
    if (-not $active) { foreach ($s in $Run.Steps) { if ($s.Total -gt 0 -and (-not $active -or $s.Total -ge $active.Total)) { $active = $s } } }
    if ($active) {
        $Run.Done = $active.Done; $Run.Total = $active.Total
        if ($active.BytesTotal -gt 0) { $Run.Bytes = $active.Bytes; $Run.BytesTotal = $active.BytesTotal }
    }
}

function Add-MbtGuiEvent {
    <# Applies one parsed event to the run. Returns $true when something visible changed. #>
    param([Parameter(Mandatory)]$Run, [Parameter(Mandatory)]$Event)
    $kind = [string](Get-MbtGuiProp $Event 'e' '')
    $at = ConvertTo-MbtGuiTime (Get-MbtGuiProp $Event 't')
    if (-not $at) { $at = [datetime]::UtcNow }
    if (-not $Run.Started) { $Run.Started = $at; $Run.EpochStart = $at }
    $gap = if ($Run.LastEvent) { ($at - $Run.LastEvent).TotalSeconds } else { 0 }
    $Run.LastEvent = $at
    $Run.EventCount++
    $Run.Dirty = $true
    switch ($kind) {
        'plan' {
            $Run.Planned = $true
            $Run.Steps.Clear()
            foreach ($s in @(Get-MbtGuiProp $Event 'steps' @())) {
                $Run.Steps.Add(@{ Id = [string](Get-MbtGuiProp $s 'id'); Title = [string](Get-MbtGuiProp $s 'title'); State = 'waiting'; Done = 0L; Total = 0L; Bytes = 0L; BytesTotal = 0L; Msg = ''; Started = $null; Finished = $null })
            }
        }
        'step' {
            $id = [string](Get-MbtGuiProp $Event 'id')
            $s = Find-MbtGuiStep $Run $id
            if (-not $s) { $s = @{ Id = $id; Title = $id; State = 'waiting'; Done = 0L; Total = 0L; Bytes = 0L; BytesTotal = 0L; Msg = ''; Started = $null; Finished = $null }; $Run.Steps.Add($s) }
            $state = [string](Get-MbtGuiProp $Event 'state' 'running')
            # a copy: the second part (the import) starts here; the rates of the first one say nothing about it, so the time left is measured again
            if ($Run.Task -eq 'mailcopy' -and $id -eq 'check' -and -not $Run.ImportHalf) { $Run.ImportHalf = $true; $Run.Rates.Clear(); $Run.EpochStart = $at }
            if ($state -eq 'running' -and -not $s.Started) { $s.Started = $at }
            if ($state -in 'done', 'failed') { $s.Finished = $at; if (-not $s.Started) { $s.Started = $at } }
            $s.State = $state
            $s.Done = [long](Get-MbtGuiProp $Event 'done' $s.Done)
            $s.Total = [long](Get-MbtGuiProp $Event 'total' $s.Total)
            $s.Bytes = [long](Get-MbtGuiProp $Event 'bytes' $s.Bytes)
            $s.BytesTotal = [long](Get-MbtGuiProp $Event 'bytesTotal' $s.BytesTotal)
            $s.Msg = if ($state -eq 'done') { [string](Get-MbtGuiProp $Event 'msg' '') } else { [string](Get-MbtGuiProp $Event 'msg' $s.Msg) }
            if ($state -eq 'done') { Add-MbtGuiLog $Run 'ok' "$($s.Title) done." $at }
            elseif ($state -eq 'failed') { Add-MbtGuiLog $Run 'bad' "$($s.Title) failed. $($s.Msg)" $at }
            elseif ($state -eq 'running' -and $s.Done -eq 0 -and $Run.Log.Count -lt 400) { Add-MbtGuiLog $Run 'run' "$($s.Title) started." $at }
            if ($s.Bytes -gt 0) {
                $Run.Samples.Add(@{ T = $at; Bytes = $s.Bytes })
                while ($Run.Samples.Count -gt 400) { $Run.Samples.RemoveAt(0) }
            }
            if ($Run.Waits.Active) { $Run.Waits.Active = $null }
            Update-MbtGuiRunTotals $Run
        }
        { $_ -in 'object', 'item' } {
            $key = [string](Get-MbtGuiProp $Event 'key')
            $stepId = [string](Get-MbtGuiProp $Event 'step')
            $state = [string](Get-MbtGuiProp $Event 'state' 'running')
            $tone = switch ($state) { { $_ -in 'done', 'ok', 'repaired' } { 'ok' } { $_ -in 'running', 'run', 'sending' } { 'run' } { $_ -in 'check', 'checking', 'warn', 'warning', 'partial', 'notready', 'not-ready', 'refused', 'left-out', 'decision' } { 'warn' } { $_ -in 'failed', 'bad', 'error', 'lost' } { 'bad' } default { 'wait' } }
            $list = $Run.Objects; if ($kind -eq 'item') { $list = $Run.Items }
            $o = $null
            foreach ($x in $list) { if ($x.Key -eq $key -and $x.Step -eq $stepId) { $o = $x } }
            if (-not $o) { $o = @{ Key = $key; Step = $stepId; State = $state; Tone = $tone; Done = 0L; Total = 0L; Bytes = -1L; Msg = ''; Detail = '' }; $list.Add($o) }
            $o.State = $state; $o.Tone = $tone
            $o.Done = [long](Get-MbtGuiProp $Event 'done' $o.Done); $o.Total = [long](Get-MbtGuiProp $Event 'total' $o.Total)
            $o.Bytes = [long](Get-MbtGuiProp $Event 'bytes' $o.Bytes)
            $o.Msg = [string](Get-MbtGuiProp $Event 'msg' $o.Msg); $o.Detail = [string](Get-MbtGuiProp $Event 'detail' $o.Detail)
            if ($kind -eq 'object' -and $state -in 'done', 'ok' -and $o.Total -gt 0) { Add-MbtGuiLog $Run 'ok' "Folder $key done: $(Format-MbtGuiQuantity $o.Total 'item')." $at }
            if ($kind -eq 'object' -and $tone -eq 'warn' -and $state -in 'notready', 'not-ready') { Add-MbtGuiLog $Run 'warn' "$key is not ready at Microsoft. Will try again later." $at }
        }
        'wait' {
            $secs = [double](Get-MbtGuiProp $Event 'seconds' 0)
            $Run.Waits.Count = [int](Get-MbtGuiProp $Event 'count' ($Run.Waits.Count + 1))
            $Run.Waits.Seconds = [double](Get-MbtGuiProp $Event 'waited' $Run.Waits.Seconds)
            $reason = [string](Get-MbtGuiProp $Event 'reason' 'throttle')
            $Run.Waits.Active = @{ Reason = $reason; Seconds = $secs; At = $at }
            $text = switch ($reason) {
                'throttle' { "Microsoft asked to wait $([math]::Round($secs)) s (too many requests). Waiting." }
                'network' { 'We cannot reach Microsoft. Trying again every 30 s.' }
                default { "Waiting $([math]::Round($secs)) s." }
            }
            Add-MbtGuiLog $Run 'warn' $text $at
        }
        'rate' {
            $g = [double](Get-MbtGuiProp $Event 'gibPerHour' 0)
            $Run.Rates.Add(@{ T = $at; GiBPerHour = $g; Window = [string](Get-MbtGuiProp $Event 'window' '5m'); Gap = ($gap -gt $script:Throughput.SleepGapSeconds) })
            while ($Run.Rates.Count -gt 24) { $Run.Rates.RemoveAt(0) }
        }
        'warn' {
            $msg = [string](Get-MbtGuiProp $Event 'msg' '')
            $Run.Warnings.Add(@{ Code = [string](Get-MbtGuiProp $Event 'code'); Step = [string](Get-MbtGuiProp $Event 'step'); Key = [string](Get-MbtGuiProp $Event 'key'); Msg = $msg })
            Add-MbtGuiLog $Run 'warn' $msg $at
        }
        'decision' {
            $key = [string](Get-MbtGuiProp $Event 'key')
            $Run.Decisions.Add(@{ Key = $key; Msg = [string](Get-MbtGuiProp $Event 'msg'); Candidates = @(Get-MbtGuiProp $Event 'candidates' @()); Title = [string](Get-MbtGuiProp $Event 'title' $key) })
            Add-MbtGuiLog $Run 'warn' "$key needs your decision." $at
            if ($Run.State -eq 'running') { $Run.State = 'decision' }
        }
        'slept' {
            $from = ConvertTo-MbtGuiTime (Get-MbtGuiProp $Event 'from'); $to = ConvertTo-MbtGuiTime (Get-MbtGuiProp $Event 'to')
            $Run.Sleep = @{ From = $from; To = $to; Seconds = [double](Get-MbtGuiProp $Event 'seconds' 0) }
            $Run.EpochStart = $at
            $Run.Rates.Clear()
            if ($Run.State -in 'running', 'decision') { $Run.State = 'sleep' }
            $fromText = if ($from) { $from.ToLocalTime().ToString('HH:mm') } else { '?' }; $toText = if ($to) { $to.ToLocalTime().ToString('HH:mm') } else { '?' }
            Add-MbtGuiLog $Run 'run' "Resumed after sleep. This PC slept from $fromText to $toText. Looking at the items that were in flight." $at
        }
        'info' { Add-MbtGuiLog $Run 'run' ([string](Get-MbtGuiProp $Event 'msg' '')) $at }
        'error' {
            $Run.Error = @{ Code = [string](Get-MbtGuiProp $Event 'code'); Msg = [string](Get-MbtGuiProp $Event 'msg'); Tech = [string](Get-MbtGuiProp $Event 'tech') }
            Add-MbtGuiLog $Run 'bad' $Run.Error.Msg $at
        }
        'result' {
            $exit = [int](Get-MbtGuiProp $Event 'exit' 1)
            $Run.Result = @{ Exit = $exit; Complete = [bool](Get-MbtGuiProp $Event 'complete' ($exit -eq 0)); Counts = Get-MbtGuiProp $Event 'counts' $null; Next = [string](Get-MbtGuiProp $Event 'next'); Reason = [string](Get-MbtGuiProp $Event 'reason') }
            $Run.State = switch ($exit) {
                0 { 'complete' }
                # small problems only (a check), or errors that remain in the copy (a repair): the work is done
                2 { switch ($Run.Result.Reason) { 'warnings' { 'complete' } 'errors-remain' { 'refused' } default { if ($Run.StopRequested) { 'stopped' } else { 'partial' } } } }
                3 { 'decision-final' }
                # finished, but some items were refused for good or some files were left out: not an error
                1 { if ($Run.Result.Reason -in 'refused-items', 'refused-files', 'damaged-items', 'errors') { 'refused' } else { 'error' } }
                default { 'error' }
            }
            if ($Run.Result.Reason -eq 'signin-required') { $Run.State = 'partial' }
            $Run.Waits.Active = $null
        }
        default { $Run.Dirty = $false }
    }
    return $true
}

function ConvertTo-MbtGuiRefusalReason {
    <# The reason the engine gives for a refused item, in plain words (the technical text stays in the CSV). #>
    param([string]$Reason)
    switch -Regex ($Reason) {
        '^cannot be read from the PST' { return 'This message cannot be read from the PST file (it is damaged at this message). It is the only one lost.' }
        '^cannot be expressed|^not sent, the stream built' { return 'Its content cannot be turned into what Microsoft accepts. It was not sent.' }
        '^refused by the service' { return 'Microsoft refused the content of this message (for instance it is too large).' }
        '^gave up after' { return 'Every try failed and nothing was created in the mailbox. Microsoft''s last answer is in the list (CSV).' }
        '^no matching item' { return 'It was not found in the folder after the last try, and the tries allowed are used up.' }
        default { return $(if ($Reason) { $Reason } else { 'Refused.' }) }
    }
}

function Get-MbtGuiPlanTotals {
    <#
        What the engine says the plan holds, from the "plan" objects of a -WhatIf run (one per folder): items, size, folders. A folder whose size is not given (bytes -1: an auxiliary
        archive, a folder of an unknown size) is counted apart, never summed. Returns $null when the run has no plan object.
    #>
    param([Parameter(Mandatory)]$Run)
    $objs = @($Run.Objects | Where-Object { $_.Step -eq 'plan' -and $_.State -ne 'refused' -and $_.Key -ne '(folders)' })
    if (-not $objs.Count) { return $null }
    $items = 0L; $bytes = 0L; $unknown = 0; $toCreate = 0L
    foreach ($o in $objs) {
        if ($o.Total -gt 0) { $items += $o.Total }
        if ($o.Bytes -ge 0) { $bytes += $o.Bytes } elseif ($o.Total -ne 0) { $unknown++ }
    }
    $create = @($Run.Objects | Where-Object { $_.Step -eq 'plan' -and $_.Key -eq '(folders)' })
    if ($create.Count) { $toCreate = $create[0].Total }
    [pscustomobject]@{ Items = $items; Bytes = $bytes; Folders = $objs.Count; UnknownSize = $unknown; FoldersToCreate = $toCreate }
}

function Format-MbtGuiPlanTotals {
    <# "The service counted 1,208 items in 12 folders, 6.2 GiB." with the honest words when a size is not given. -AtMost: "at most 1,208 items" (an export with a period takes at most the items of its folders). #>
    param([Parameter(Mandatory)]$Totals, [switch]$AtMost)
    $size = if ($Totals.UnknownSize -le 0) { Format-MbtGuiBytes $Totals.Bytes } elseif ($Totals.Bytes -le 0) { 'size not known' } else { '{0} + {1} of unknown size' -f (Format-MbtGuiBytes $Totals.Bytes), (Format-MbtGuiQuantity $Totals.UnknownSize 'folder') }
    return ('{0}{1} in {2}, {3}' -f $(if ($AtMost) { 'at most ' }), (Format-MbtGuiQuantity $Totals.Items 'item'), (Format-MbtGuiQuantity $Totals.Folders 'folder'), $size)
}

function Format-MbtGuiRefusedSummary {
    <# The title of the list of refused items: "The refused item", "The 3 refused items", "The first 25 of 1,234 refused items". Shown is the number of rows of the list. #>
    param([int]$Shown, [long]$Total)
    $all = [math]::Max($Total, [long]$Shown)
    if ($all -eq 1) { return 'The refused item' }
    if ($Shown -ge $all) { return ('The {0} refused items' -f (Format-MbtGuiCount $all)) }
    if ($Shown -eq 1) { return ('The first of {0} refused items' -f (Format-MbtGuiCount $all)) }
    return ('The first {0} of {1} refused items' -f (Format-MbtGuiCount $Shown), (Format-MbtGuiCount $all))
}

function Format-MbtGuiIncompleteSummary {
    <# The title of the list of messages a repair could not recover whole: "The message that is not complete", "The 3 messages that are not complete". #>
    param([int]$Count)
    if ($Count -eq 1) { return 'The message that is not complete' }
    return ('The {0} messages that are not complete' -f (Format-MbtGuiCount $Count))
}

function Format-MbtGuiDecisionTitle {
    <# "1 item needs your decision", "2 items need your decision". #>
    param([int]$Count)
    return ('{0} {1} your decision' -f (Format-MbtGuiQuantity $Count 'item'), (Get-MbtGuiPlural $Count 'needs' 'need'))
}

function Format-MbtGuiStillToDo {
    <# "1 item is still to do.", "2,000 items are still to do." #>
    param([long]$Count)
    return ('{0} {1} still to do.' -f (Format-MbtGuiQuantity $Count 'item'), (Get-MbtGuiPlural $Count 'is' 'are'))
}

function Format-MbtGuiProgressOf {
    <# "5 of 1 item", "5 of 1,208 items": the noun agrees with the total. More done than announced, or -Finished: only what was really done ("1,210 items"). #>
    param([long]$Done, [long]$Total, [string]$Unit = 'item', [switch]$Finished)
    if ($Finished) { return (Format-MbtGuiQuantity $(if ($Done -gt 0) { $Done } else { $Total }) $Unit) }
    if ($Total -le 0 -or $Done -gt $Total) { return (Format-MbtGuiQuantity $Done $Unit) }
    return ('{0} of {1}' -f (Format-MbtGuiCount $Done), (Format-MbtGuiQuantity $Total $Unit))
}

function Format-MbtGuiFraction {
    <# "5 / 8", "5 / 8 items" (with -Unit): never more done than the total ("9"); a finished one says only what was done. #>
    param([long]$Done, [long]$Total, [string]$Unit, [switch]$Finished)
    $say = { param($n) if ($Unit) { Format-MbtGuiQuantity $n $Unit } else { Format-MbtGuiCount $n } }
    if ($Finished) { return (& $say $(if ($Done -gt 0) { $Done } else { $Total })) }
    if ($Total -le 0 -or $Done -gt $Total) { return (& $say $Done) }
    return ('{0} / {1}' -f (Format-MbtGuiCount $Done), (& $say $Total))
}

function Format-MbtGuiBytesOf {
    <# "1.2 GiB of about 3 GiB": the total that Microsoft announces is only about right, so it is never shown as a limit. More than announced, or -Finished: only the real amount. #>
    param([double]$Bytes, [double]$Total, [switch]$Finished)
    if ($Finished -or $Total -le 0 -or $Bytes -gt $Total) { return (Format-MbtGuiBytes $Bytes) }
    return ('{0} of about {1}' -f (Format-MbtGuiBytes $Bytes), (Format-MbtGuiBytes $Total))
}

function Read-MbtGuiEventTail {
    <# Reads the complete new lines of the events file from an offset, with a second read-only stream (the engine keeps writing). Returns Lines and Offset. #>
    param([Parameter(Mandatory)][string]$Path, [long]$Offset = 0)
    $lines = [Collections.Generic.List[string]]::new()
    if (-not (Test-Path -LiteralPath $Path)) { return [pscustomobject]@{ Lines = $lines; Offset = $Offset } }
    $fs = [IO.FileStream]::new($Path, 'Open', 'Read', 'ReadWrite,Delete')
    try {
        if ($fs.Length -lt $Offset) { $Offset = 0 }
        $fs.Seek($Offset, 'Begin') | Out-Null
        $buf = [byte[]]::new([math]::Min($fs.Length - $Offset, 4MB))
        $n = $fs.Read($buf, 0, $buf.Length)
        $last = [Array]::LastIndexOf($buf, [byte]10, [math]::Max(0, $n - 1))
        if ($n -gt 0 -and $last -ge 0) {
            $text = [Text.Encoding]::UTF8.GetString($buf, 0, $last + 1)
            foreach ($l in ($text -split "`n")) { $t = $l.Trim(); if ($t) { $lines.Add($t) } }
            $Offset += $last + 1
        }
    } finally { $fs.Dispose() }
    return [pscustomobject]@{ Lines = $lines; Offset = $Offset }
}

function ConvertFrom-MbtGuiEventLine {
    param([string]$Line)
    try { return ($Line | ConvertFrom-Json -ErrorAction Stop) } catch { return $null }
}

#region ETA -----------------------------------------------------------------------------------

function Format-MbtGuiEtaMinutes {
    <# Rounds the time left: 5 min under 2 h, 10 min under 12 h, 30 min above. #>
    param([double]$Minutes)
    $step = if ($Minutes -lt 120) { 5 } elseif ($Minutes -lt 720) { 10 } else { 30 }
    $m = [math]::Max($step, [math]::Round($Minutes / $step) * $step)
    return $m
}

function Format-MbtGuiSpan {
    <# 12 min, 1.5 h, 9 hours: minutes under 90, tenths of an hour under 3 hours, whole hours above. #>
    param([double]$Minutes, [switch]$Short)
    if ($Minutes -lt 90) { return ('{0} min' -f [math]::Max(1, [math]::Round($Minutes))) }
    if ($Minutes -lt 180) { return ('{0} h' -f ([math]::Round($Minutes / 60, 1)).ToString([cultureinfo]::InvariantCulture)) }
    $h = [math]::Round($Minutes / 60)
    if ($Short) { return "$h" }
    return "$h hours"
}

function Get-MbtGuiPlanEta {
    <# The range shown before the run: from ceilings, never one number (constants in $script:Throughput). #>
    param([ValidateSet('import', 'export')][string]$Task, [double]$Bytes)
    $gib = $Bytes / 1GB
    $range = if ($Task -eq 'import') { $script:Throughput.ImportGiBPerHour } else { $script:Throughput.ExportGiBPerHour }
    if ($gib -lt 0.5) { return [pscustomobject]@{ Text = 'a few minutes'; Low = 2; High = 6 } }
    $lo = $gib / $range[1] * 60; $hi = $gib / $range[0] * 60
    if ($Task -eq 'export') { $lo = [math]::Max($lo, $script:Throughput.ExportMinimumMinutes[0]); $hi = [math]::Max($hi, $script:Throughput.ExportMinimumMinutes[1]) }
    $mid = [math]::Sqrt($lo * $hi)
    $text = if ($hi -ge 180) { 'about {0} (between {1} and {2})' -f (Format-MbtGuiSpan $mid), (Format-MbtGuiSpan $lo -Short), (Format-MbtGuiSpan $hi) }
    elseif ($Task -eq 'import') { 'about {0} (between {1} and {2})' -f (Format-MbtGuiSpan $mid), (Format-MbtGuiSpan $lo), (Format-MbtGuiSpan $hi) }
    else { 'between {0} and {1}' -f (Format-MbtGuiSpan $lo), (Format-MbtGuiSpan $hi) }
    [pscustomobject]@{ Text = $text; Low = $lo; High = $hi }
}
function Get-MbtGuiEta {
    <#
        The time left during a run. Nothing for the first minutes (and after a sleep): 'Measuring...'. Then a range from the sustained rate of the last
        windows (P80 to P20), rounded. Windows with a pause (gap over 2 minutes) are dropped. Returns State (measuring, ready, none), Text, Basis.
    #>
    param([Parameter(Mandatory)]$Run, [datetime]$Now = [datetime]::UtcNow, [string]$Task = 'import')
    $remaining = $Run.BytesTotal - $Run.Bytes
    $epoch = if ($Run.EpochStart) { $Run.EpochStart } else { $Run.Started }
    $age = if ($epoch) { ($Now - $epoch).TotalMinutes } else { 0 }
    if ($Run.BytesTotal -le 0 -or $remaining -le 0) { return [pscustomobject]@{ State = 'none'; Text = ''; Basis = '' } }
    $good = @($Run.Rates | Where-Object { -not $_.Gap -and $_.GiBPerHour -gt 0 } | Select-Object -Last $script:Throughput.EtaWindows)
    if ($age -lt $script:Throughput.EtaWarmupMinutes -or $good.Count -eq 0) {
        return [pscustomobject]@{ State = 'measuring'; Text = 'Measuring...'; Basis = 'The time left shows after about 10 minutes.' }
    }
    $sorted = @($good | ForEach-Object { $_.GiBPerHour } | Sort-Object)
    $p20 = $sorted[[math]::Min($sorted.Count - 1, [int][math]::Floor(0.2 * ($sorted.Count - 1)))]
    $p80 = $sorted[[math]::Min($sorted.Count - 1, [int][math]::Ceiling(0.8 * ($sorted.Count - 1)))]
    $remGiB = $remaining / 1GB
    $loMin = Format-MbtGuiEtaMinutes ($remGiB / $p80 * 60); $hiMin = Format-MbtGuiEtaMinutes ($remGiB / $p20 * 60)
    $midMin = Format-MbtGuiEtaMinutes ($remGiB / (($p20 + $p80) / 2) * 60)
    $mid = Format-MbtGuiDuration ($midMin * 60)
    $range = if ($loMin -ne $hiMin) { " (between $(Format-MbtGuiDuration ($loMin * 60)) and $(Format-MbtGuiDuration ($hiMin * 60)))" } else { '' }
    $mean = ($good | Measure-Object -Property GiBPerHour -Average).Average
    $basis = ('Based on the last {0} minutes: {1} GiB per hour.' -f ($good.Count * 5), ([math]::Round($mean, 1)).ToString([cultureinfo]::InvariantCulture))
    if ($Task -eq 'import') { $basis += ' Microsoft limits how fast one mailbox accepts items; we cannot go faster.' }
    elseif ($Task -eq 'repair') { $basis += ' It depends on the disk, or on the network when the files are on a server.' }
    else { $basis += ' It varies with Microsoft''s load.' }
    [pscustomobject]@{ State = 'ready'; Text = "About $mid left$range"; Basis = $basis }
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDCSsE0oAhUZVEO
# 1/+sPQHPDaUxsJhin+x8v4XT9qn7JaCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCB6YxX6hW2D
# CM/lYF72/gwHr32e1BrMc8DMMQcmywelbjANBgkqhkiG9w0BAQEFAASCAgCRKKcw
# nLpJfUsnQzWlRXG8Dw6B7gbUtRbt4cPe1Xb6VmzTKhpsawhA3IEkEcejGFw7bZNy
# xTK1uT11G1GMrZAau26PMS8sddR7dbNd/VzI1ruBmeBCRj21tml7f0P9TSvRFmr1
# U1cj8VyW6kldspTdNa6EqkW93LKEfGhMPBnvXYQaaS0+fe4OwfqnvHlOUi1RHNjb
# GjWnJdrWOkR/fQBOaDAFMDlE8QuQjf3R4gHINFW+tpqFwiLhGS3hmyrbJVRh0xtG
# k7WiHr03PH6Wm3aV5YN10MmDNyQrHpEJm9bLF9UbeShEERpLR2y6aAPgA6o+NBOn
# +jDsKSdcAjlhoOSiYwisnFVPZBZx+zHOMAep6mdT1UPK4TprhMRcVOW+tZPy6kDb
# 5Ig2Ha+hXu8xrt/HVZ/3a/D/jfSW3Mr5cT7zlWLUGMUqEAL6IR4fLzIn1euMpaKE
# Q6A1EyWIg3HFKIoorIL0CQGQPQswcS1iLwQv+ETVZo+Veiks+SHtq/D67VyLR3Gs
# adyj5Y3FmzQu6yPuRrQUDqKk/tVrJJXMCsvsWhcPGArBh+fzZDsMPBaKvHvf8UoV
# v6n+4VcdJe+biQY8N+gtljlyZH33x+09bHqOH4TcF+U+1mEpBA+V3tcXnKo+hOCc
# RO638F2jZn+8P3gHRnsHxTbtPcalEkrSKLI7TqGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQghu8TZ2mQph5o0Kak/rCYyLt+J8C8eBA0gVbbY4HtjEgCCHmhcgf0EXyj
# GA8yMDI2MTIzMDE5NDc0MFowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjMwMTk0NzQwWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQg1xM8O6xhalUA50104+gtt8EQ8a3g
# ULpu0x5S3vr3m/8wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQCm0Pv0EBpL
# +XgbMBCZyTCu8raSjBpaeCSkzGjSe1lFYwIgR0gZpS/F4MHWJykug/k8DmUaEUd+
# PZ0Zn5D2fFqVSrc=
# SIG # End signature block
