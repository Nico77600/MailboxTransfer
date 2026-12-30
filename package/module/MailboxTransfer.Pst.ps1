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

# SIG # Begin signature block
# MIImGAYJKoZIhvcNAQcCoIImCTCCJgUCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCewXZgnvCyUHz0
# IX2PRPPSSVWbDJkIBM0yDjmM/X9cRqCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCCCneFO3ses
# ywbpHwTQ+9IQWjo27MyQbDhifCC3UoaMRjANBgkqhkiG9w0BAQEFAASCAgAMLMiu
# BRNgqqAeNhzveBVGNKaCEruieuFuoKdmYw2ni2pd1ApJFvcZ/8k2NQkHnEzv8kjm
# /HxKtHG/mgS3l02xsIMJtYi0IZs6V+eX5v8W1ErAzdlRhbsOICaDjDkc+YlRevvu
# tAzQtUa8j5dmvgz0P3YxWcjs7LOPw4NRllH0cm92Au8C8Om9CTS3GCmlp0PHR36e
# 89tNfOgeKBk9SeQqsP6HWizLnFnFWf/ltT81Y1Vkhvqhc2HMLbihFk+H4BhQB+9o
# ODiW8P6I9TxP7jgtVfthJ7S+7j1DL9yHPKkdd2ysn0PLvSJPUChFkFwqDJC+BiTm
# DFsS+Ku/l3G0EauWeOuWhpB8GBSzBjZSiX7TP1+GVe/jtCMLLSIW8BRFyWYjIMnL
# Aw0Xkr+injo7W95xSWCGq23iG1DSpqAGzu5MbKNu1bxhUGrK/Q4/E5puqFnPO8GV
# XXZlKSy63piPPVrODHdKfgsE1QHQ9RLiLzD0xjCvWXfASFvh+v77fmis9ivmxwjH
# jWVRV6E4uaNVbSog/+eo+bb0qLFF0wwHTIHzQt5yz1U3q8Rb3RHNA5OBHVXUEtd4
# W0sXRsyRcsI66di18itTGEBHmr1r8BTC7Y1GtLefkNCMFBKzYdKv3OHTJLRBTotW
# VvZsyOwKTqbeOxJV6wqLKvWQ0r1l0H893UAbtKGCFLwwghS4BgorBgEEAYI3AwMB
# MYIUqDCCFKQGCSqGSIb3DQEHAqCCFJUwghSRAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQguBg08ErSx4rG4FDNJI6t+BWbGsi5Rme/vEkRXKaiTrcCCGX5hQ92c+YZ
# GA8yMDI2MTIzMDE5NDc0MlowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjMwMTk0NzQyWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgYf5yCIkpac7NXe6DSNJVW4aROnHM
# IPslW4+rAA0KEQMwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRIMEYCIQDgiFxBPrjc
# VNUlZS/08xfNzmXzyKzk5tQzOkpa/iG4SAIhANfxRVtgfSV954u66qp2OQiUL3Kn
# 3XFURixm1uWhno0U
# SIG # End signature block
