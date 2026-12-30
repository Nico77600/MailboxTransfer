#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer - the check and the repair of a whole folder of PST files, subfolders included (dot-sourced by MailboxTransfer.psm1).

.DESCRIPTION
        Test-MbtPstFolder     checks every PST file and writes one report (pst-check.csv): clean, damaged, old format, open in another program, unreadable
        Repair-MbtPstFolder   the same check, then a repaired copy of each damaged file in another folder, and its report beside the copies (pst-repair.csv)
        Measure-MbtPstFolder  how many PST files there are and their size; no file is opened

    A file is written in the report as soon as it is done. The same command run again reads only the files that are new, that changed or that could not be read.

.NOTES
    Author  : Nicolas Fabert
#>

# What each state of a PST file means for the person who reads the report.
$script:MbtPstStateText = [ordered]@{
    Clean      = 'ready to import'
    Damaged    = 'to repair'
    InUse      = 'open in another program'
    OldFormat  = 'in the old ANSI format'
    Unreadable = 'not readable'
}

function Get-MbtPstFolderFile {
    <# The PST files of a folder and of its subfolders, in the order of their paths. A subfolder that cannot be read is added to -Unread, or said when there is no such list. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [AllowEmptyCollection()][Collections.Generic.List[string]]$Unread)
    $denied = @()
    $files = @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -Filter '*.pst' -ErrorAction SilentlyContinue -ErrorVariable denied | Where-Object Extension -EQ '.pst' | Sort-Object FullName)
    foreach ($e in $denied) {
        if ($null -ne $Unread) { $Unread.Add([string]$e.TargetObject) } else { Write-MbtItem WARN "a subfolder could not be read, its files are not in the report: $($e.Exception.Message)" }
    }
    return $files
}

function Measure-MbtPstFolder {
    <#
    .SYNOPSIS
        Counts the PST files of a folder and of its subfolders. No file is opened.
    .DESCRIPTION
        Returns Path, Files (how many), Bytes, LargestBytes and Unread (the subfolders that could not be read).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $root = (Resolve-Path -LiteralPath $Path).ProviderPath
    $unread = [Collections.Generic.List[string]]::new()
    $bytes = 0L; $largest = 0L
    $files = @(Get-MbtPstFolderFile -Path $root -Unread $unread)
    foreach ($f in $files) { $bytes += $f.Length; $largest = [math]::Max($largest, $f.Length) }
    [pscustomobject]@{ Path = $root; Files = $files.Count; Bytes = $bytes; LargestBytes = $largest; Unread = $unread.ToArray() }
}

function Write-MbtPstFolderItem {
    <# The event of a file that needs something, 200 files at most; a file that is repaired afterwards is told again. #>
    param([Parameter(Mandatory)][string]$Step, [Parameter(Mandatory)]$Row, [Parameter(Mandatory)][AllowEmptyCollection()][Collections.Generic.HashSet[string]]$Told)
    if (-not $Told.Contains($Row.File)) {
        if ($Row.State -in 'Clean', 'Repaired' -or $Told.Count -ge 200) { return }
        $null = $Told.Add($Row.File)
    }
    Write-MbtEvent item ([ordered]@{ step = $Step; key = [string]$Row.File; state = $(if ($Row.State -eq 'Repaired') { 'repaired' } else { 'left-out' }); msg = [string]$Row.Detail; detail = [string]$Row.State })
}

function Get-MbtPstFolderProgress {
    <# The progress callback of one file among all the others, as step events of the whole folder. #>
    param([Parameter(Mandatory)][string]$Step, [Parameter(Mandatory)][hashtable]$State)
    return {
        param($e)
        if ($State.Watch.ElapsedMilliseconds -lt 500) { return }
        $State.Watch.Restart()
        if ($e.BytesTotal -gt 0) { $State.Shown = [math]::Max($State.Shown, $State.Before + [long]($State.Length * ($e.BytesDone / $e.BytesTotal))) }
        Write-MbtJobStep -Id $Step -State running -Done $State.Done -Total $State.Total -Bytes $State.Shown -BytesTotal $State.BytesTotal -Msg $State.Name
    }.GetNewClosure()
}

function Get-MbtPstFolderState {
    <# What the progress of a list of files is made of. #>
    param([long[]]$Size = @(), [int]$Done = 0, [int]$Total = 0)
    $all = 0L
    foreach ($n in $Size) { $all += $n }
    return @{ Before = 0L; Shown = 0L; BytesTotal = $all; Length = 0L; Done = $Done; Total = $Total; Name = ''; Watch = [Diagnostics.Stopwatch]::StartNew() }
}

function Read-MbtPstFolderReport {
    <# The rows of an earlier report, by path. #>
    param([Parameter(Mandatory)][string]$Path)
    $rows = @{}
    if (Test-Path -LiteralPath $Path) { foreach ($r in Import-Csv -LiteralPath $Path -Delimiter (Get-MbtPstFolderSeparator -Path $Path)) { $rows[$r.File] = $r } }
    return $rows
}
function Get-MbtPstFolderSeparator {
    <# The character that separates the columns of a report: the one of the report that is there, else the one the Excel of this user expects. #>
    param([Parameter(Mandatory)][string]$Path)
    if (Test-Path -LiteralPath $Path) {
        $names = [string](Get-Content -LiteralPath $Path -TotalCount 1)
        foreach ($sign in ';', ',') { if ($names.Contains($sign)) { return $sign } }
    }
    return Get-MbtListSeparator
}
function Assert-MbtPstFolderReport {
    <# A report that Excel holds open cannot be written: said before the files are read, not after. #>
    param([Parameter(Mandatory)][string]$Path)
    if ($WhatIfPreference -or -not (Test-Path -LiteralPath $Path)) { return }
    try { [IO.File]::Open($Path, 'Open', 'ReadWrite', 'Read').Dispose() }
    catch { throw "The list of the files cannot be written: $Path. Close it if it is open in Excel, then run this again. ($($_.Exception.GetBaseException().Message))" }
}

function Test-MbtPstFolder {
    <#
    .SYNOPSIS
        Checks every PST file of a folder and of its subfolders (read only) and writes one report, a CSV with one line per file.
    .DESCRIPTION
        State of a file: Clean (ready to import), Damaged (to repair), InUse (open in another program, Outlook for instance), OldFormat (the ANSI format of Outlook 97 to 2002, not read by
        this tool), Unreadable (the file cannot be opened).
        A file already in the report that has the same size and date is not read again, unless -NoResume.
        Returns Path, ReportPath, Files (one object per file), Count (files per state), Cancelled and ExitCode (0 all clean, 2 warnings only or stopped, 1 at least one file that is not clean).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ReportPath,
        [switch]$NoResume,
        # The step of the job the progress is written to
        [string]$StepId = 'check',
        # The step the files that are not clean are told in, and the ones already told
        [string]$ItemStep = $StepId,
        [Collections.Generic.HashSet[string]]$Told = [Collections.Generic.HashSet[string]]::new(),
        [Threading.CancellationToken]$CancellationToken = [Threading.CancellationToken]::None
    )
    Initialize-MbtEngine
    $root = (Resolve-Path -LiteralPath $Path).ProviderPath
    $files = @(Get-MbtPstFolderFile -Path $root)
    if (-not $files.Count) { throw "No .pst file in the folder $root nor in its subfolders." }
    $write = -not $WhatIfPreference
    Assert-MbtPstFolderReport -Path $ReportPath
    if ($write) { $null = New-Item -ItemType Directory -Force -Path (Split-Path $ReportPath -Parent) }
    $known = if ($NoResume) { @{} } else { Read-MbtPstFolderReport -Path $ReportPath }
    $kept = @{}
    foreach ($f in $files) {
        $row = $known[$f.FullName]
        if ($row -and $row.State -in 'Clean', 'Damaged', 'OldFormat' -and $row.SizeBytes -eq [string]$f.Length -and $row.ModifiedUtc -eq $f.LastWriteTimeUtc.ToString('o')) { $kept[$f.FullName] = $row }
    }
    if ($write) { Remove-Item -LiteralPath $ReportPath -Force -ErrorAction Ignore }
    $csv = @{ LiteralPath = $ReportPath; Encoding = 'utf8BOM'; Delimiter = (Get-MbtListSeparator) }
    if ($kept.Count) {
        if ($write) { @($kept.Values) | Export-Csv @csv }
        Write-MbtItem INFO "$($kept.Count) of $($files.Count) file(s) are in the report of an earlier check and have not changed: not read again (-NoResume reads them again)"
    }
    foreach ($row in $kept.Values) { Write-MbtPstFolderItem -Step $ItemStep -Row $row -Told $Told }
    $toRead = @($files | Where-Object { -not $kept.ContainsKey($_.FullName) })
    $state = Get-MbtPstFolderState -Size @($toRead | ForEach-Object Length) -Done $kept.Count -Total $files.Count
    $progress = Get-MbtPstFolderProgress -Step $StepId -State $state
    $cancelled = $false
    foreach ($f in $toRead) {
        if ($CancellationToken.IsCancellationRequested) { $cancelled = $true; break }
        $name = [IO.Path]::GetRelativePath($root, $f.FullName)
        $state.Length = $f.Length; $state.Name = $name
        $report = (Test-MbtPst -Path $f.FullName -MaxPerCode 5 -OnProgress $progress -CancellationToken $CancellationToken).Report
        if ($report.Cancelled) { $cancelled = $true; break }
        $row = [pscustomobject][ordered]@{
            State = [string]$report.State; File = $f.FullName; SizeBytes = [string]$f.Length; ModifiedUtc = $f.LastWriteTimeUtc.ToString('o'); Errors = [string]$report.Errors; Warnings = [string]$report.Warnings
            RepairLevel = $(if ($report.State -eq 'Damaged') { [string][MailboxTransfer.PstRepair]::Recommend($report) } else { '' }); Detail = $report.InShort()
        }
        if ($write) { $row | Export-Csv @csv -Append }
        $kept[$f.FullName] = $row
        Write-MbtPstFolderItem -Step $ItemStep -Row $row -Told $Told
        $state.Before += $f.Length; $state.Shown = $state.Before; $state.Done++
        Write-MbtItem $(if ($row.State -eq 'Clean') { 'OK' } else { 'WARN' }) ("{0} ({1}): {2}{3}" -f $name, (Format-MbtBytes $f.Length), $script:MbtPstStateText[$row.State], $(if ($row.State -ne 'Clean' -or $report.Warnings) { ', ' + $row.Detail }))
    }
    $rows = @($files | Where-Object { $kept.ContainsKey($_.FullName) } | ForEach-Object { $kept[$_.FullName] })
    if ($write -and $rows.Count) { $rows | Export-Csv @csv }
    $count = [ordered]@{}
    foreach ($s in $script:MbtPstStateText.Keys) { $count[$s] = @($rows | Where-Object State -EQ $s).Count }
    [pscustomobject]@{
        Path = $root; ReportPath = $ReportPath; Files = $rows; Total = $files.Count; Count = $count; Cancelled = $cancelled
        ExitCode = $(if ($rows.Count -gt $count.Clean) { 1 } elseif ($cancelled -or @($rows | Where-Object { [int]$_.Warnings }).Count) { 2 } else { 0 })
    }
}

function Show-MbtPstFolderCount {
    <# "12 file(s): 9 ready to import, 2 to repair, 1 open in another program" #>
    param([Parameter(Mandatory)]$Count)
    $sum = ($Count.Values | Measure-Object -Sum).Sum
    return "$sum file(s): " + (@(foreach ($s in $Count.Keys) { if ($Count[$s]) { "$($Count[$s]) $($script:MbtPstStateText[$s])" } }) -join ', ')
}

function Repair-MbtPstFolder {
    <#
    .SYNOPSIS
        Writes a repaired copy of every damaged PST file of a folder and of its subfolders into another folder. The files themselves are never changed.
    .DESCRIPTION
        The files are checked first (Test-MbtPstFolder: a check already done is not done again). A repaired copy has the same name and the same subfolder below -Destination.
        A clean file is not copied. A copy written by an earlier run and more recent than its file is kept, unless -NoResume. A file of the destination that is not in its report was not written by a repair:
        it is never replaced.
        The report (a CSV with one line per file, pst-repair.csv in -Destination unless -ReportPath says otherwise) says for each file: Clean, Repaired, ErrorsRemain (the copy still has errors), NotRepaired, InUse, OldFormat, Unreadable; Damaged is a file a stopped run
        did not get to.
        Returns Path, Destination, ReportPath, Files, Check, Count, Cancelled and ExitCode (0 every damaged file is repaired, 2 errors remain or stopped, 1 at least one file has no usable copy).
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Destination,
        [string]$ReportPath,
        [Parameter(Mandatory)][string]$CheckReportPath,
        [ValidateSet('Automatic', 'Recompute', 'Rebuild', 'Salvage')][string]$Level = 'Automatic',
        [switch]$KeepDamagedAttachments,
        [switch]$NoResume,
        [Threading.CancellationToken]$CancellationToken = [Threading.CancellationToken]::None
    )
    $root = (Resolve-Path -LiteralPath $Path).ProviderPath.TrimEnd('\')
    $target = [IO.Path]::GetFullPath($Destination, (Get-Location).ProviderPath).TrimEnd('\')
    if ("$target\".StartsWith("$root\", [StringComparison]::OrdinalIgnoreCase)) { throw "-Destination must be outside the folder of the PST files ($root): the repaired copies would be taken for files to check." }
    if (-not $ReportPath) { $ReportPath = Join-Path $target 'pst-repair.csv' }
    Assert-MbtPstFolderReport -Path $ReportPath
    $told = [Collections.Generic.HashSet[string]]::new()
    $check = Test-MbtPstFolder -Path $root -ReportPath $CheckReportPath -StepId before -ItemStep write -Told $told -NoResume:$NoResume -CancellationToken $CancellationToken
    Write-MbtItem INFO (Show-MbtPstFolderCount $check.Count)
    if (-not $check.Cancelled) { Write-MbtJobStep -Id before -State done -Done $check.Total -Total $check.Total }
    $damaged = @($check.Files | Where-Object State -EQ 'Damaged')
    $earlier = Read-MbtPstFolderReport -Path $ReportPath
    $done = @{}
    $report = @{ LiteralPath = $ReportPath; Encoding = 'utf8BOM'; Delimiter = (Get-MbtPstFolderSeparator -Path $ReportPath) }
    $cancelled = $check.Cancelled
    $state = Get-MbtPstFolderState -Size @($damaged | ForEach-Object { [long]$_.SizeBytes }) -Total $damaged.Count
    $sink = [MailboxTransfer.PstProgressSink]::new([Action[MailboxTransfer.PstProgress]](Get-MbtPstFolderProgress -Step write -State $state))
    foreach ($f in $damaged) {
        if ($cancelled -or $CancellationToken.IsCancellationRequested) { $cancelled = $true; break }
        $name = [IO.Path]::GetRelativePath($root, $f.File)
        $copy = Join-Path $target $name
        $state.Length = [long]$f.SizeBytes; $state.Name = $name
        if (-not $PSCmdlet.ShouldProcess($copy, "Write a repaired copy of '$($f.File)'")) { continue }
        $row = [pscustomobject][ordered]@{ State = 'Repaired'; File = $f.File; SizeBytes = $f.SizeBytes; RepairedFile = $copy; Recovered = ''; Partial = ''; Lost = ''; Detail = '' }
        $there = Test-Path -LiteralPath $copy
        $written = $there -and $earlier.ContainsKey($f.File) -and $earlier[$f.File].RepairedFile -ieq $copy
        if ($there -and -not $written) { $row.State = 'NotRepaired'; $row.RepairedFile = ''; $row.Detail = "$copy exists and was not written by a repair of this file: it is not replaced. Choose another destination folder." }
        elseif ($there -and -not $NoResume -and [IO.File]::GetLastWriteTimeUtc($copy) -gt [IO.File]::GetLastWriteTimeUtc($f.File)) { $row = $earlier[$f.File] }
        else {
            $null = New-Item -ItemType Directory -Force -Path (Split-Path $copy -Parent)
            $o = [MailboxTransfer.PstRepairOptions]::new()
            $o.Level = if ($Level -eq 'Automatic') { $f.RepairLevel } else { $Level }
            $o.CheckBefore = $false; $o.Overwrite = $true; $o.KeepDamagedAttachments = [bool]$KeepDamagedAttachments
            $r = [MailboxTransfer.PstRepair]::Repair($f.File, $copy, $o, $sink, $CancellationToken)
            if ($r.Cancelled) { $cancelled = $true; break }
            if ($r.Error) { $row.State = 'NotRepaired'; $row.RepairedFile = ''; $row.Detail = $r.Error }
            else {
                $row.Recovered = [string]$r.ItemsRecovered; $row.Partial = [string]$r.ItemsPartial; $row.Lost = [string]$r.ItemsLost
                if (-not $r.Success) { $row.State = 'ErrorsRemain' }
                $row.Detail = 'level ' + $r.Used + ', ' + $r.After.InShort()
                $row | Export-Csv @report -Append
            }
        }
        $done[$f.File] = $row
        Write-MbtPstFolderItem -Step write -Row $row -Told $told
        $state.Before += $state.Length; $state.Shown = $state.Before; $state.Done++
        Write-MbtItem $(if ($row.State -eq 'Repaired') { 'OK' } else { 'WARN' }) ("{0}: {1}{2}" -f $name, $(switch ($row.State) { 'Repaired' { 'repaired, ' } 'ErrorsRemain' { 'repaired as far as possible, ' } default { 'not repaired. ' } }), $(if ($row.Recovered) { "$($row.Recovered) item(s) recovered, $($row.Partial) partial, $($row.Lost) lost" } else { $row.Detail }))
    }
    $rows = @(foreach ($f in $check.Files) {
            if ($done.ContainsKey($f.File)) { $done[$f.File] }
            else { [pscustomobject][ordered]@{ State = $f.State; File = $f.File; SizeBytes = $f.SizeBytes; RepairedFile = ''; Recovered = ''; Partial = ''; Lost = ''; Detail = $f.Detail } }
        })
    if ($rows.Count -and -not $WhatIfPreference) {
        $null = New-Item -ItemType Directory -Force -Path (Split-Path $ReportPath -Parent)
        # the copies of another folder repaired into the same destination stay in its report
        @($rows) + @($earlier.Values | Where-Object { -not $_.File.StartsWith("$root\", [StringComparison]::OrdinalIgnoreCase) }) | Export-Csv @report
    }
    $count = @{}
    foreach ($s in 'Clean', 'Damaged', 'Repaired', 'ErrorsRemain', 'NotRepaired', 'InUse', 'OldFormat', 'Unreadable') { $count[$s] = @($rows | Where-Object State -EQ $s).Count }
    [pscustomobject]@{
        Path = $root; Destination = $target; ReportPath = $ReportPath; Files = $rows; Check = $check; Count = $count; Cancelled = $cancelled
        ExitCode = $(if ($cancelled) { 2 } elseif ($count.NotRepaired + $count.InUse + $count.OldFormat + $count.Unreadable) { 1 } elseif ($count.ErrorsRemain) { 2 } else { 0 })
    }
}
