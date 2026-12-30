#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer - the overview of all the jobs of a work folder (dot-sourced by MailboxTransfer.psm1 and by MailboxTransfer.Gui.Jobs.ps1).

.DESCRIPTION
    <work folder>\jobs\overview.html: one row for each job (started, task, mailbox or source, destination, result, items done and failed, data, duration, a link to the
    report of the job), tiles with the totals, the jobs that failed, stopped or wait for a decision first, filters by result, task and period, a search, sortable columns.
    It is built from the status.json of every job folder only (and the counts of report.json when status.json has none): the events of a job are never read, so a folder of
    thousands of jobs is read in seconds. The jobs of a plan check (task "...-plan") are left out. The page is one self-contained file (templates\Overview.template.html):
    no network, no other file; the data is JSON in the page and every text of a job is put in the page as text, never as markup.

        Get-MbtJobOverviewModel   what the overview says, as data
        Write-MbtJobOverview      overview.html in the jobs folder; returns the path. Two jobs that end at the same time never corrupt it

    The command line and the console rewrite it at the end of every job and after the job folders were purged (Invoke-MbtJobRetention).

.NOTES
    Author  : Nicolas Fabert
#>

# The result of a job, in the order the page shows them when it starts: what needs a look first.
$script:MbtOverviewResults = @(
    @{ Code = 0; Name = 'Complete'; Tone = 'ok' }
    @{ Code = 1; Name = 'Failed'; Tone = 'fail' }
    @{ Code = 2; Name = 'Not complete'; Tone = 'warn' }
    @{ Code = 3; Name = 'Needs a decision'; Tone = 'warn' }
    @{ Code = 4; Name = 'Interrupted'; Tone = 'fail' }
    @{ Code = 5; Name = 'Running'; Tone = 'info' }
    @{ Code = 6; Name = 'Items refused'; Tone = 'warn' }
    @{ Code = 7; Name = 'Unknown'; Tone = 'wait' }
)
$script:MbtOverviewRank = @{ 1 = 0; 3 = 1; 4 = 2; 2 = 3; 6 = 4; 5 = 5; 7 = 6; 0 = 7 }
$script:MbtOverviewColumns = @('id', 'started', 'seconds', 'task', 'source', 'destination', 'result', 'code', 'done', 'failed', 'bytes', 'link', 'batch', 'outside')

function Read-MbtOverviewStatus {
    <#
        status.json (or the counts of report.json) as a hashtable of the few fields the overview needs, or $null when the file is missing, empty or not JSON.
        Read with System.Text.Json: thousands of files in a second or two.
    #>
    param([Parameter(Mandatory)][string]$Path, [switch]$CountsOnly)
    $text = $null
    try { $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) } catch { return $null }
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    $doc = $null
    try { $doc = [Text.Json.JsonDocument]::Parse($text) } catch { return $null }
    try {
        $root = $doc.RootElement
        if ($root.ValueKind -ne [Text.Json.JsonValueKind]::Object) { return $null }
        $s = @{ counts = @{} }
        foreach ($p in $root.EnumerateObject()) {
            $kind = $p.Value.ValueKind
            switch ($p.Name) {
                'counts' {
                    if ($kind -eq [Text.Json.JsonValueKind]::Object) {
                        foreach ($c in $p.Value.EnumerateObject()) {
                            if ($c.Name -in 'done', 'failed', 'bytes', 'fileBytes', 'outsidePeriod') { $n = [long]0; if ($c.Value.ValueKind -eq [Text.Json.JsonValueKind]::Number -and $c.Value.TryGetInt64([ref]$n)) { $s.counts[$c.Name] = $n } }
                        }
                    }
                }
                { $_ -in 'jobId', 'task', 'title', 'mode', 'store', 'source', 'destination', 'state', 'next', 'reason', 'started', 'updated', 'lastEvent', 'batch' } {
                    if ($CountsOnly) { break }
                    if ($kind -eq [Text.Json.JsonValueKind]::String) { $s[$p.Name] = $p.Value.GetString() }
                }
                'exitCode' { $n = [long]0; if ($kind -eq [Text.Json.JsonValueKind]::Number -and $p.Value.TryGetInt64([ref]$n)) { $s.exitCode = [int]$n } }
                'pid' { $n = [long]0; if ($kind -eq [Text.Json.JsonValueKind]::Number -and $p.Value.TryGetInt64([ref]$n)) { $s.pid = [int]$n } }
            }
        }
        return $s
    } finally { $doc.Dispose() }
}

function ConvertTo-MbtOverviewSeconds {
    <# A time of status.json (UTC text) as seconds since 1970, or $null. #>
    param($Value)
    $t = ConvertTo-MbtReportTime $Value
    if ($null -eq $t) { return $null }
    return [long][math]::Floor(([datetime]$t - [datetime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)).TotalSeconds)
}

function ConvertFrom-MbtOverviewJsonText {
    <# The JSON texts [Start, Start + Count) of a list, as hashtables, in one call; when one of them is not JSON the range is cut in two, so a damaged file costs a few small parses and not a slow one for each file. #>
    param([Parameter(Mandatory)][Collections.Generic.List[string]]$Texts, [Parameter(Mandatory)][int]$Start, [Parameter(Mandatory)][int]$Count, [Parameter(Mandatory)][hashtable]$Into, [Parameter(Mandatory)][int[]]$At)
    if ($Count -lt 1) { return }
    $parsed = $null
    try { $parsed = ('[' + [string]::Join(',', $Texts, $Start, $Count) + ']') | ConvertFrom-Json -AsHashtable -Depth 10 -NoEnumerate } catch { $parsed = $null }
    if ($null -ne $parsed -and $parsed.Count -eq $Count) {
        for ($k = 0; $k -lt $Count; $k++) { if ($parsed[$k] -is [hashtable]) { $Into[$At[$Start + $k]] = $parsed[$k] } }
        return
    }
    if ($Count -eq 1) { return }
    $half = [int][math]::Floor($Count / 2)
    ConvertFrom-MbtOverviewJsonText -Texts $Texts -Start $Start -Count $half -Into $Into -At $At
    ConvertFrom-MbtOverviewJsonText -Texts $Texts -Start ($Start + $half) -Count ($Count - $half) -Into $Into -At $At
}

function Read-MbtOverviewStatusBlock {
    <# The status.json of a block of job folders as hashtables, by position in the block (a file that is missing, empty or not JSON has none). #>
    param([Parameter(Mandatory)][string[]]$Folders)
    $texts = [Collections.Generic.List[string]]::new($Folders.Count)
    $at = [Collections.Generic.List[int]]::new($Folders.Count)
    for ($i = 0; $i -lt $Folders.Count; $i++) {
        $text = $null
        try { $text = [IO.File]::ReadAllText($Folders[$i] + '\status.json') } catch { continue }
        if ($text.Trim().Length -lt 2) { continue }
        $texts.Add($text); $at.Add($i)
    }
    $out = @{}
    if ($texts.Count) { ConvertFrom-MbtOverviewJsonText -Texts $texts -Start 0 -Count $texts.Count -Into $out -At $at.ToArray() }
    return $out
}

function ConvertTo-MbtOverviewRowJson {
    <# One row as a JSON array: the strings are escaped by System.Text.Json (< > & ' and every character above ASCII become \uXXXX, so a text can never close a script element). #>
    param([Parameter(Mandatory)][object[]]$Row, [Parameter(Mandatory)][int[]]$TextColumns)
    $copy = [object[]]$Row.Clone()
    foreach ($c in $TextColumns) { $copy[$c] = '"' + [Text.Json.JsonEncodedText]::Encode([string]$Row[$c]).ToString() + '"' }
    return '[' + [string]::Join(',', $copy) + ']'
}

function Get-MbtJobOverviewModel {
    <#
    .SYNOPSIS
        What the overview of a work folder says, as data: the rows (newest first), the strings they share, the totals.
    .DESCRIPTION
        A job folder that has not changed since the last time (its last write time is the same) is not read again: its row comes from jobs\overview.cache.json, which
        Write-MbtJobOverview keeps. A job that is running is always read. Without the cache every job is read, and the result is the same.
    .PARAMETER WorkFolder
        The work folder: its jobs are in <WorkFolder>\jobs.
    .PARAMETER Batch
        Only the jobs of this batch (the "batch" field of status.json). A job without one is never listed when a batch is asked for.
    .PARAMETER JobFolderName
        Only these job folders (the names, as in the jobs folder): a batch knows its jobs, so the other jobs of the work folder are not looked at.
    .PARAMETER MaxJobs
        The page lists the newest jobs only; Left says how many older ones were left out.
    .PARAMETER TimeBudgetSeconds
        Stops reading job folders after this many seconds (0 = no limit). What was read is kept for the next build (Incomplete is true and Unread says how many folders are left), so a folder that
        is slow to read (a virus scanner looks at every file the first time) is finished by several short builds.
    .PARAMETER NoCache
        Reads every job folder.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$WorkFolder, [string]$Batch, [string[]]$JobFolderName, [ValidateRange(1, 1000000)][int]$MaxJobs = 20000, [ValidateRange(0, 86400)][int]$TimeBudgetSeconds = 0, [switch]$NoCache)
    Set-StrictMode -Version Latest
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $jobsFolder = Join-Path $WorkFolder 'jobs'
    $strings = [Collections.Generic.List[string]]::new()
    $index = [Collections.Hashtable]::new([StringComparer]::Ordinal)
    $live = $null
    $nowTicks = [datetime]::UtcNow.Ticks
    $epochTicks = 621355968000000000L
    $nameStart = [regex]::new('^(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})-(.+)-[0-9a-fA-F]{4}$')
    $batchText = if ($Batch) { $Batch.Trim() } else { '' }
    $resultMemo = @{}
    $taskMemo = @{}
    $none = @{ counts = @{} }

    # what the last build knew: a row for each job folder (the first value is the last write time of the folder), kept for the folders that have not changed since
    $cache = @{}
    $cacheFile = Join-Path $jobsFolder 'overview.cache.json'
    if (-not $NoCache -and [IO.File]::Exists($cacheFile)) {
        try {
            $loaded = [IO.File]::ReadAllText($cacheFile) | ConvertFrom-Json -AsHashtable -Depth 4 -NoEnumerate
            if ($loaded -is [hashtable] -and $loaded['format'] -eq 2) { foreach ($r in $loaded['rows']) { $cache[[string]$r[1]] = $r } }
        } catch { $cache = @{} }
    }
    $cacheRows = [Collections.Generic.List[object]]::new()
    $cacheDirty = $false

    $dirs = [Collections.Generic.List[IO.DirectoryInfo]]::new()
    $only = $null
    if ($PSBoundParameters.ContainsKey('JobFolderName') -and $null -ne $JobFolderName) {
        $only = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($n in $JobFolderName) { if ($n) { [void]$only.Add([string]$n) } }
        foreach ($n in $only) { $d = [IO.DirectoryInfo]::new([IO.Path]::Combine($jobsFolder, $n)); if ($d.Exists) { $dirs.Add($d) } }
    }
    elseif (Test-Path -LiteralPath $jobsFolder -PathType Container) { foreach ($d in [IO.DirectoryInfo]::new($jobsFolder).EnumerateDirectories()) { $dirs.Add($d) } }
    $todo = [Collections.Generic.List[IO.DirectoryInfo]]::new()
    $known = @{}
    foreach ($d in $dirs) {
        $c = $cache[$d.Name]
        if ($null -ne $c -and $c[0] -eq $d.LastWriteTimeUtc.Ticks) { $known[$d.Name] = $c; $cacheRows.Add($c) } else { $todo.Add($d) }
    }
    if ($only) {
        # the other folders were not looked at: what the last build knew of them stays in the cache
        foreach ($k in $cache.Keys) { if (-not $only.Contains([string]$k)) { $cacheRows.Add($cache[$k]) } }
        if ($todo.Count -ne 0) { $cacheDirty = $true }
    }
    elseif ($todo.Count -ne 0 -or $cache.Count -ne $known.Count) { $cacheDirty = $true }
    $incomplete = $false
    $unread = 0
    $blockSize = if ($TimeBudgetSeconds -gt 0) { 50 } else { 250 }

    for ($block = 0; $block -lt $todo.Count; $block += $blockSize) {
        if ($TimeBudgetSeconds -gt 0 -and $clock.Elapsed.TotalSeconds -ge $TimeBudgetSeconds) { $incomplete = $true; $unread = $todo.Count - $block; break }
        $last = [math]::Min($block + $blockSize - 1, $todo.Count - 1)
        $names = [string[]]@($todo[$block..$last] | ForEach-Object { $_.FullName })
        $statuses = Read-MbtOverviewStatusBlock -Folders $names
        for ($n = 0; $n -lt $names.Length; $n++) {
            $dir = $names[$n]
            $name = $todo[$block + $n].Name
            $stamp = $todo[$block + $n].LastWriteTimeUtc.Ticks
            $status = $statuses[$n]
            $hasStatus = $null -ne $status
            if (-not $hasStatus) { $status = $none }
            $fromName = $nameStart.Match($name)
            $task = $status['task']
            if ($null -eq $task) { $task = if ($fromName.Success) { $fromName.Groups[6].Value } else { '' } }
            $task = [string]$task
            # the check of a plan is a job of its own that is not a transfer: its task says so, or the name of its folder, or its id
            $isPlan = $task.EndsWith('-plan', [StringComparison]::OrdinalIgnoreCase) -or ($fromName.Success -and $fromName.Groups[6].Value.EndsWith('-plan', [StringComparison]::OrdinalIgnoreCase)) -or ([string]$status['jobId']) -like '*-plan-*'
            if ($isPlan) { $cacheRows.Add(@($stamp, $name)); continue }
            $mode = [string]$status['mode']

            # the times, in seconds since 1970: a date of status.json is read as a date or as text
            $startTicks = 0L
            $v = $status['started']
            if ($v -is [datetime]) { $startTicks = $v.ToUniversalTime().Ticks } elseif ($v -is [string] -and $v) { $t = ConvertTo-MbtReportTime $v; if ($t) { $startTicks = $t.Ticks } }
            if (-not $startTicks) {
                if ($fromName.Success) { try { $startTicks = [datetime]::new([int]$fromName.Groups[1].Value, [int]$fromName.Groups[2].Value, [int]$fromName.Groups[3].Value, [int]$fromName.Groups[4].Value, [int]$fromName.Groups[5].Value, 0, [DateTimeKind]::Local).ToUniversalTime().Ticks } catch { $startTicks = 0L } }
                if (-not $startTicks) { $startTicks = [IO.Directory]::GetCreationTimeUtc($dir).Ticks }
            }
            $endTicks = 0L
            $v = $status['updated']; if ($null -eq $v) { $v = $status['lastEvent'] }
            if ($v -is [datetime]) { $endTicks = $v.ToUniversalTime().Ticks } elseif ($v -is [string] -and $v) { $t = ConvertTo-MbtReportTime $v; if ($t) { $endTicks = $t.Ticks } }
            if (-not $endTicks) { $endTicks = $startTicks }
            $started = [long][math]::Floor(($startTicks - $epochTicks) / 10000000)

            # the result: what status.json says; a job that says "running" with no process behind it never wrote its end
            $code = 7; $text = 'Unknown'
            $state = [string]$status['state']
            if ($state -eq 'running') {
                $alive = $false
                $processId = $status['pid']
                if ($null -ne $processId) {
                    if ($null -eq $live) { $live = @{}; foreach ($p in [Diagnostics.Process]::GetProcesses()) { $live[[int]$p.Id] = $p } }
                    $proc = $live[[int]$processId]
                    if ($proc) { try { $alive = $proc.StartTime.ToUniversalTime().Ticks -le $startTicks + 300000000L } catch { $alive = $true } }
                }
                if ($alive) { $code = 5; $text = 'Running'; $endTicks = $nowTicks } else { $code = 4; $text = 'Interrupted' }
            } elseif ($state) {
                $exit = $status['exitCode']
                if ($null -eq $exit) { $exit = switch ($state) { 'complete' { 0 } 'error' { 1 } 'needs-decision' { 3 } 'resumable' { 2 } 'stopped' { 2 } default { -1 } } }
                $exit = [int]$exit
                if ($exit -ge 0) {
                    $reason = [string]$status['reason']
                    $memo = "$exit|$reason|$($status['next'])"
                    $result = $resultMemo[$memo]
                    if ($null -eq $result) {
                        $verdict = Get-MbtReportVerdict -Result @{ Exit = $exit; Reason = $reason; Next = [string]$status['next'] } -Interrupted $false
                        $result = @{ Text = [string]$verdict.Text; Code = $(switch ($exit) { 0 { 0 } 1 { if ($reason -in 'refused-items', 'refused-files', 'damaged-items') { 6 } else { 1 } } 2 { 2 } 3 { 3 } default { 1 } }) }
                        $resultMemo[$memo] = $result
                    }
                    $code = $result.Code; $text = $result.Text
                }
            }
            $seconds = if ($hasStatus -and $code -ne 7) { [math]::Max(0L, [long][math]::Floor(($endTicks - $startTicks) / 10000000)) } else { 0L }

            $done = -1L; $failed = -1L; $bytes = -1L; $outside = -1L
            $counts = $status['counts']
            if ($counts -isnot [hashtable]) { $counts = @{} }
            if ($hasStatus -and $code -ne 7 -and -not $counts.ContainsKey('done')) {
                $reportFile = $dir + '\report.json'
                if ([IO.File]::Exists($reportFile) -and ([IO.FileInfo]::new($reportFile)).Length -lt 2MB) {
                    $fromReport = Read-MbtReportJsonFile -Path $reportFile
                    if ($fromReport -and $fromReport['counts'] -is [hashtable]) { $counts = $fromReport['counts'] }
                }
            }
            $v = $counts['done']; if ($null -ne $v) { $done = [long]$v }
            $v = $counts['failed']; if ($null -ne $v) { $failed = [long]$v }
            $v = $counts['outsidePeriod']; if ($null -ne $v) { $outside = [long]$v }
            $v = $counts['bytes']; if ($null -eq $v) { $v = $counts['fileBytes'] }
            if ($null -ne $v) { $bytes = [long]$v }

            $link = if ([IO.File]::Exists($dir + '\report.html')) { 1 } elseif ([IO.File]::Exists($dir + '\report.csv')) { 2 } elseif ($hasStatus) { 3 } else { 0 }
            $source = [string]$status['source']; $destination = [string]$status['destination']
            if (-not $source -and -not $destination) { $ends = Get-MbtJobEndpoint -Title ([string]$status['title']) -Mode $mode -Store ([string]$status['store']) -Source '' -Destination ''; $source = [string]$ends.Source; $destination = [string]$ends.Destination }
            $taskKey = "$task|$mode"
            $taskName = $taskMemo[$taskKey]
            if ($null -eq $taskName) { $taskName = Get-MbtReportTaskName -Task $task -Mode $mode; $taskMemo[$taskKey] = $taskName }
            $row = @($stamp, $name, $started, $seconds, $taskName, $source, $destination, $text, $code, $done, $failed, $bytes, $link, ([string]$status['batch']), $outside)
            # a job that is running changes without its folder changing: it is read again every time
            if ($code -ne 5) { $cacheRows.Add($row) }
            $known[$name] = $row
        }
    }
    if ($live) { foreach ($p in $live.Values) { $p.Dispose() } }

    # the rows of the page: the strings that rows share are written once
    $rows = [Collections.Generic.List[object]]::new()
    $keys = [Collections.Generic.List[long]]::new()
    foreach ($d in $dirs) {
        $r = $known[$d.Name]
        if ($null -eq $r -or $r.Count -lt 3) { continue }
        $jobBatch = [string]$r[13]
        if ($batchText -and $jobBatch -ine $batchText) { continue }
        $row = [object[]]::new(14)
        $row[0] = $r[1]; $row[1] = [long]$r[2]; $row[2] = [long]$r[3]
        $i = 3
        foreach ($s in $r[4], $r[5], $r[6], $r[7]) {
            $at = $index[[string]$s]
            if ($null -eq $at) { $at = $strings.Count; $strings.Add([string]$s); $index[[string]$s] = $at }
            $row[$i++] = $at
        }
        $row[7] = [int]$r[8]; $row[8] = [long]$r[9]; $row[9] = [long]$r[10]; $row[10] = [long]$r[11]; $row[11] = [int]$r[12]
        $row[12] = -1
        $row[13] = if ($r.Count -gt 14) { [long]$r[14] } else { -1L }
        if ($jobBatch) { $at = $index[$jobBatch]; if ($null -eq $at) { $at = $strings.Count; $strings.Add($jobBatch); $index[$jobBatch] = $at }; $row[12] = $at }
        $rows.Add($row)
        $keys.Add([long]$r[2])
    }
    # newest first (the index is sorted: Array.Sort does not carry rows that are arrays along with their keys)
    $n = $rows.Count
    $order = $keys.ToArray(); $index = [int[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $index[$i] = $i }
    [Array]::Sort($order, $index)
    $items = [object[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $items[$i] = $rows[$index[$n - 1 - $i]] }
    $left = [math]::Max(0, $items.Count - $MaxJobs)
    if ($left -gt 0) { $items = $items[0..($MaxJobs - 1)] }

    $totals = [ordered]@{ Jobs = $items.Count; Done = 0L; Failed = 0L; Bytes = 0L; ByResult = @{} }
    foreach ($r in $script:MbtOverviewResults) { $totals.ByResult[[int]$r.Code] = 0 }
    foreach ($r in $items) {
        $totals.ByResult[[int]$r[7]]++
        if ($r[8] -gt 0) { $totals.Done += $r[8] }
        if ($r[9] -gt 0) { $totals.Failed += $r[9] }
        if ($r[10] -gt 0) { $totals.Bytes += $r[10] }
    }
    return [ordered]@{
        JobsFolder = $jobsFolder; Batch = $batchText; Columns = $script:MbtOverviewColumns; Strings = $strings.ToArray(); Rows = $items; Left = $left; MaxJobs = $MaxJobs; Totals = $totals
        Incomplete = $incomplete; Unread = $unread; Folders = $dirs.Count; LinkBase = './'; Caption = ''
        CacheRows = $cacheRows; CacheDirty = ($cacheDirty -and -not $NoCache)
    }
}

function Write-MbtOverviewFile {
    <# Writes a text file beside its name and moves it into place (replacing the older one); a reader that holds the file for a moment is waited for. #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Text)
    $temporary = '{0}.{1}.{2}.tmp' -f $Path, $PID, [guid]::NewGuid().ToString('N').Substring(0, 8)
    [IO.File]::WriteAllText($temporary, $Text, [Text.UTF8Encoding]::new($false))
    $attempt = 0
    while ($true) {
        $attempt++
        try { [IO.File]::Move($temporary, $Path, $true); return }
        catch [System.IO.IOException], [System.UnauthorizedAccessException] {
            if ($attempt -ge 8) { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue; throw }
            Start-Sleep -Milliseconds (100 * $attempt)
        }
        catch { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue; throw }
    }
}

function ConvertTo-MbtOverviewJson {
    <# The model as compact JSON for the page: strings are escaped by System.Text.Json (< > & ' and every character above ASCII become \uXXXX), so the text can never close the script element. #>
    param([Parameter(Mandatory)]$Model)
    $q = { param([string]$S) '"' + [Text.Json.JsonEncodedText]::Encode($S).ToString() + '"' }
    $sb = [Text.StringBuilder]::new(256 + $Model.Rows.Count * 96)
    [void]$sb.Append('{"format":1,"columns":[' + (($Model.Columns | ForEach-Object { & $q $_ }) -join ',') + '],"results":[')
    [void]$sb.Append((($script:MbtOverviewResults | ForEach-Object { '{"code":' + $_.Code + ',"name":' + (& $q $_.Name) + ',"tone":' + (& $q $_.Tone) + ',"rank":' + $script:MbtOverviewRank[[int]$_.Code] + '}' }) -join ','))
    [void]$sb.Append('],"strings":[' + (($Model.Strings | ForEach-Object { & $q $_ }) -join ',') + '],"left":' + $Model.Left + ',"batch":' + (& $q $Model.Batch) + ',"base":' + (& $q $Model.LinkBase) + ',"rows":[')
    $lines = [string[]]::new($Model.Rows.Count)
    for ($n = 0; $n -lt $lines.Length; $n++) {
        $r = $Model.Rows[$n]
        $lines[$n] = '["' + [Text.Json.JsonEncodedText]::Encode([string]$r[0]).ToString() + '",' + ($r[1..13] -join ',') + ']'
    }
    [void]$sb.Append([string]::Join(',', $lines))
    [void]$sb.Append(']}')
    return $sb.ToString()
}

function ConvertTo-MbtOverviewCacheJson {
    <# What the next build may keep: one row for each job folder that is not running (the first value is the last write time of the folder). #>
    param([Parameter(Mandatory)]$Model)
    $lines = [string[]]::new($Model.CacheRows.Count)
    for ($n = 0; $n -lt $lines.Length; $n++) {
        $r = $Model.CacheRows[$n]
        $lines[$n] = if ($r.Count -lt 3) { '[' + $r[0] + ',"' + [Text.Json.JsonEncodedText]::Encode([string]$r[1]).ToString() + '"]' } else { ConvertTo-MbtOverviewRowJson -Row $r -TextColumns 1, 4, 5, 6, 7, 13 }
    }
    return '{"format":2,"rows":[' + [string]::Join(',', $lines) + ']}'
}

function ConvertTo-MbtJobOverviewHtml {
    <# The page for a model: the template with its markers replaced, in one pass (a text that comes from a job is never taken for a marker). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Model, [string]$TemplatePath, [string]$Version = '')
    Set-StrictMode -Version Latest
    $templateFile = if ($TemplatePath) { $TemplatePath } else { Join-Path (Split-Path $PSScriptRoot -Parent) 'templates\Overview.template.html' }
    $template = if (Test-Path -LiteralPath $templateFile -PathType Leaf) { [IO.File]::ReadAllText($templateFile, [Text.Encoding]::UTF8) }
        else { '<!doctype html><html lang="en"><head><meta charset="UTF-8"><title>{{TITLE}}</title></head><body><h1>{{TITLE}}</h1><p>{{SUBTITLE}}</p><div>{{TILES}}</div>{{CAP}}{{DATA}}<p>{{GENERATED}}</p></body></html>' }
    $enc = { param($V) ConvertTo-MbtHtmlText $V }
    $totals = $Model.Totals
    $tiles = [Text.StringBuilder]::new()
    $addTile = {
        param([string]$Label, [string]$Value, [string]$Class = '', [string]$Note = '')
        [void]$tiles.Append('<div class="tile ' + $Class + '"><div class="tile-label">' + (& $enc $Label) + '</div><div class="tile-value">' + (& $enc $Value) + '</div>' + $(if ($Note) { '<div class="tile-note">' + (& $enc $Note) + '</div>' } else { '' }) + '</div>')
    }
    $by = $totals.ByResult
    $attention = [int]$by[1] + [int]$by[2] + [int]$by[3] + [int]$by[4] + [int]$by[6]
    & $addTile 'Jobs' (Format-MbtReportNumber $totals.Jobs) 'main' $(if ($Model.Batch) { 'batch ' + $Model.Batch } else { '' })
    & $addTile 'Complete' (Format-MbtReportNumber $by[0]) 'ok'
    & $addTile 'Need a look' (Format-MbtReportNumber $attention) $(if ($attention -gt 0) { 'warn' } else { '' }) 'failed, not complete, to decide, interrupted, items refused'
    & $addTile 'Failed' (Format-MbtReportNumber $by[1]) $(if ($by[1] -gt 0) { 'fail' } else { '' })
    if ($by[5] -gt 0) { & $addTile 'Running' (Format-MbtReportNumber $by[5]) 'info' }
    & $addTile 'Items done' (Format-MbtReportNumber $totals.Done) 'ok'
    & $addTile 'Items failed' (Format-MbtReportNumber $totals.Failed) $(if ($totals.Failed -gt 0) { 'fail' } else { '' })
    & $addTile 'Data' (Format-MbtReportBytes ([double]$totals.Bytes))

    $cap = ''
    if ($Model.Caption) { $cap = '<p class="caption">' + (& $enc $Model.Caption) + '</p>' }
    if ($Model.Left -gt 0) { $cap += '<p class="caption">This page lists the ' + (Format-MbtReportNumber $Model.MaxJobs) + ' newest jobs. ' + $(if ($Model.Left -eq 1) { '1 older job is' } else { (Format-MbtReportNumber $Model.Left) + ' older jobs are' }) + ' not listed; their folders are in the jobs folder.</p>' }
    $json = ConvertTo-MbtOverviewJson -Model $Model
    $generated = 'Written ' + (Format-MbtReportTime ([datetime]::UtcNow)) + ' from the status.json of every job folder' + $(if ($Version) { ' by Mailbox Transfer ' + $Version } else { '' }) + '. The times in the table are in the time zone of the browser. The page needs no network.'
    $subtitle = (Format-MbtReportNumber $Model.Totals.Jobs) + $(if ($Model.Totals.Jobs -eq 1) { ' job' } else { ' jobs' }) + ' in ' + $Model.JobsFolder
    $values = @{
        TITLE = $(if ($Model.Batch) { 'Mailbox Transfer: jobs of batch ' + (& $enc $Model.Batch) } else { 'Mailbox Transfer: all jobs' }); HEADING = $(if ($Model.Batch) { 'Jobs of batch ' + (& $enc $Model.Batch) } else { 'All jobs' }); VERSION = (& $enc $Version)
        SUBTITLE = (& $enc $subtitle); TILES = $tiles.ToString(); CAP = $cap; GENERATED = (& $enc $generated)
        DATA = ('<script type="application/json" id="mbt-overview-data">' + $json + '</script>')
    }
    $evaluator = [Text.RegularExpressions.MatchEvaluator] { param($m) $name = $m.Groups[1].Value; if ($values.ContainsKey($name)) { [string]$values[$name] } else { $m.Value } }
    return [regex]::Replace($template, '\{\{([A-Z_]+)\}\}', $evaluator)
}

function Write-MbtJobOverview {
    <#
    .SYNOPSIS
        Writes <WorkFolder>\jobs\overview.html (or -FileName in the jobs folder), from the status.json of every job folder. Returns the path.
        -JobFolder names the folder of one job instead of the work folder (the entry script knows only that one): the work folder is the one that holds its jobs folder; a job that is not in a folder named jobs gives nothing ($null).
    .DESCRIPTION
        Safe to call from several jobs at once: the build is serialised by a named mutex, the page is written beside a temporary name and moved into place, and a reader that
        holds the file for a moment is waited for. The links to the reports of the jobs are relative to the jobs folder, so the page works where it is.
    .PARAMETER Batch
        Only the jobs of this batch (status.json: batch).
    .PARAMETER JobFolderName
        Only these job folders of the jobs folder (the report of a batch lists the jobs it started, whatever the number of other jobs).
    .PARAMETER OutputPath
        The page is written to this file instead of <jobs folder>\<FileName> (the report of a batch is in the folder of the batch); -LinkBase is then the path from that file to the jobs folder, with a slash at its end, for the links to the reports of the jobs.
    .PARAMETER Caption
        A sentence above the table (the batch report says how many mailboxes have not started).
    .PARAMETER TimeBudgetSeconds
        The build stops after this many seconds (0 = no limit). The page is then not written (the one that is there stays), what was read is kept for the next build, and $null is returned; -Info says how many job folders are left.
    .PARAMETER Info
        A hashtable that receives Complete, Unread, Folders and Seconds of the build.
    .PARAMETER NoCache
        Reads every job folder instead of the ones that changed since the last build (jobs\overview.cache.json, which holds what the last build learned of the folders that were not running).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Work')][string]$WorkFolder,
        [Parameter(Mandatory, ParameterSetName = 'Job')][string]$JobFolder,
        [string]$Batch, [string[]]$JobFolderName, [string]$FileName = 'overview.html', [string]$OutputPath, [string]$LinkBase = './', [string]$Caption,
        [string]$TemplatePath, [string]$Version, [ValidateRange(1, 1000000)][int]$MaxJobs = 20000, [ValidateRange(0, 86400)][int]$TimeBudgetSeconds = 0, [hashtable]$Info, [switch]$NoCache
    )
    Set-StrictMode -Version Latest
    if ($PSCmdlet.ParameterSetName -eq 'Job') {
        $parent = Split-Path ([IO.Path]::GetFullPath($JobFolder)) -Parent
        if (-not $parent -or (Split-Path $parent -Leaf) -ine 'jobs') { return $null }
        $WorkFolder = Split-Path $parent -Parent
    }
    if ($FileName -ne [IO.Path]::GetFileName($FileName) -or -not $FileName) { throw "The file name of the overview cannot hold a folder: $FileName" }
    $jobsFolder = [IO.Path]::GetFullPath((Join-Path $WorkFolder 'jobs'))
    [void][IO.Directory]::CreateDirectory($jobsFolder)
    $root = Split-Path $PSScriptRoot -Parent
    if (-not $Version) {
        $productFile = Join-Path $root 'product.json'
        if (Test-Path -LiteralPath $productFile -PathType Leaf) { try { $Version = [string](Get-MbtReportValue ([IO.File]::ReadAllText($productFile) | ConvertFrom-Json -AsHashtable) 'version' '') } catch { $Version = '' } }
    }
    $hash = [BitConverter]::ToString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($jobsFolder.ToLowerInvariant()))).Replace('-', '').Substring(0, 16)
    $mutex = [Threading.Mutex]::new($false, "Local\MailboxTransfer.Overview.$hash")
    $held = $false
    try {
        try { $held = $mutex.WaitOne(30000) } catch [Threading.AbandonedMutexException] { $held = $true }
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $modelArgs = @{ WorkFolder = $WorkFolder; Batch = $Batch; MaxJobs = $MaxJobs; TimeBudgetSeconds = $TimeBudgetSeconds; NoCache = $NoCache }
        if ($PSBoundParameters.ContainsKey('JobFolderName')) { $modelArgs.JobFolderName = $JobFolderName }
        $model = Get-MbtJobOverviewModel @modelArgs
        if ($Info) { $Info.Complete = -not $model.Incomplete; $Info.Unread = $model.Unread; $Info.Folders = $model.Folders; $Info.Seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1) }
        if ($model.CacheDirty) { try { Write-MbtOverviewFile -Path (Join-Path $jobsFolder 'overview.cache.json') -Text (ConvertTo-MbtOverviewCacheJson -Model $model) } catch { Write-Verbose "overview cache not written: $($_.Exception.Message)" } }
        if ($model.Incomplete) {
            Write-MbtLog WARN ('The overview was not finished in {0} s: {1} of {2} job folders are left for the next build' -f $TimeBudgetSeconds, $model.Unread, $model.Folders)
            return $null
        }
        $model.LinkBase = $LinkBase
        $model.Caption = $Caption
        $html = ConvertTo-MbtJobOverviewHtml -Model $model -TemplatePath $TemplatePath -Version $Version
        $target = if ($OutputPath) { [IO.Path]::GetFullPath($OutputPath) } else { Join-Path $jobsFolder $FileName }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
        Write-MbtOverviewFile -Path $target -Text $html
        return $target
    } finally {
        if ($held) { try { $mutex.ReleaseMutex() } catch { Write-Verbose "overview mutex: $($_.Exception.Message)" } }
        $mutex.Dispose()
    }
}

# SIG # Begin signature block
# MIImGAYJKoZIhvcNAQcCoIImCTCCJgUCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB3TWgFzXw73a3X
# 1DyFJ54QJ+DIiNNzBBZ0E8R4ouyJx6CCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# wZislcdCZuS6MYIX/zCCF/sCAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCANSFDEIw97
# xt85+Xg39SERUOw6s8brU5zJwFq/3bRUvTANBgkqhkiG9w0BAQEFAASCAgBFVnQP
# tcOfwogVYzzWC+dmG0Co5iWIOpVu0T2K7QMdTynMkPul9bugHSDDV/kkAXpi8H5i
# bMk3T3DaK2H89GCRrrHX6/T2D8kekK0HBVW3url5euphrFPge4Js2gHyWkpg+3kG
# FCsoKOSze/kn+ksW20+u+K0WkAZvtjStXp1HWHQQcv1BPohAmkGuqo3/1HL6P3PU
# Z6Si5RovR0edVxJNoQ2N/sic0xLI61YPrEEtbTuclk4EECAaXPp9/KYjVESk1iRh
# QVsJmXMmucCsz0k62FrWoSGBu7ln69DijoFXxe1S9A82yRHmGEf1ADGm33GUn+OK
# 1A1mu92IE3+g0zJOvXLm1pSNYQiL1PjejoibDi8Bn/7DTasD+LEyyGOVJiTzzYNN
# lSgDROExtK5U6Ej5G/gkBPJo+gAqdnOJWWy2RGkqLif4YLMLlVJVYbQ6FhW2O7PN
# BRrKBZEI5GhNiQWLkWcB97i85N38f4Tu3nrWdtvNqVbsq8i3XnpAVUMGGzBZ6PHN
# vO1JWveBvbxZP3/EZnPk1kilKfqZ8pSa6dky3/hI+fgO5wzGdqAq5cV4nxGqeXQJ
# Ujz7B8Vglhp+QCJS6+Gjob6nOOzAH7DR7tjWK5lqcHphO9igKVQI1dd1YPbaJeU2
# MzFBu2wA6so1rs1+OcBb4bcZnsLsq9X/ecK90qGCFLwwghS4BgorBgEEAYI3AwMB
# MYIUqDCCFKQGCSqGSIb3DQEHAqCCFJUwghSRAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgEyJWEh9epSBT/L6AbUxSfgJcRXiRs4qilWaDuW/KPcECCDbwqrWhTbNk
# GA8yMDI2MTIyOTA4MjkwNlowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# RfHMxnPhRq3rGwB/NfT7+bwYQpbk6PD8dj6Qu9XDNI87MYICVzCCAlMCAQEwgYYw
# cjELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9u
# MREwDwYDVQQKDAhTU0wgQ29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBp
# bmcgSXNzdWluZyBSU0EgQ0EgMgIQVEP4N71a7hgBhHK4XNqO4zALBglghkgBZQME
# AgGgggFgMBoGCSqGSIb3DQEJAzENBgsqhkiG9w0BCRABBDAcBgkqhkiG9w0BCQUx
# DxcNMjYxMjI5MDgyOTA2WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgLXrKIGfdZfSae1iZ65DfhJBMGjUj
# qLhVABetxuS+MzUwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRIMEYCIQDpuuDAcW/k
# KwDbFRgEwXJZQ22zBZlywbMaznsJdZ/X0gIhAMm65cSUdCMMNRanYcmDkedBM5FM
# J7MEuC5x2Ivx9v1w
# SIG # End signature block
