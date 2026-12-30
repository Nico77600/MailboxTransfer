#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of a folder of PST files in every state (clean, damaged, open in another program, old format, something else): the import, the check and the repair of the whole folder, a run
    that is stopped and continued, a file that is lost while it is imported. Nothing here reaches the network: the import talks to FakeMailboxService.

    Run:  Invoke-Pester -Path .\tests\PstFolder.Tests.ps1 -Output Detailed
#>

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:Root = Join-Path $script:RepoRoot 'package'
    . (Join-Path $PSScriptRoot 'support\Import-StoreEngine.ps1')
    Import-StoreEngine -PackageRoot $script:Root -WithTestSupport
    . (Join-Path $PSScriptRoot 'support\Import-TestFixtures.ps1')
    Import-TestFixtures -TestsRoot $PSScriptRoot
    . (Join-Path $PSScriptRoot 'support\PstDamage.ps1')
    . (Join-Path $PSScriptRoot 'support\PstImportSupport.ps1')
    Import-Module (Join-Path $script:Root 'MailboxTransfer.psd1') -Force
    $script:Entry = Join-Path $script:Root 'Invoke-MailboxTransfer.ps1'

    # One file of each kind, in a folder and a subfolder. The one in use is held by the handle returned.
    function New-MixedFolder([string]$Name, [switch]$NoGood) {
        $dir = Join-Path $TestDrive $Name
        $null = New-Item -ItemType Directory -Force -Path (Join-Path $dir 'user2')
        if (-not $NoGood) { Move-Item -LiteralPath (New-ImportPst "$Name-good") -Destination (Join-Path $dir 'good.pst') }
        $null = New-TestPst (Join-Path $dir 'user2') 'damaged' -Faults @('dangling-nid')
        $old = New-ImportPst "$Name-old"
        $raw = [IO.File]::ReadAllBytes($old); $raw[10] = 14; [IO.File]::WriteAllBytes((Join-Path $dir 'old.pst'), $raw); Remove-Item -LiteralPath $old
        [IO.File]::WriteAllText((Join-Path $dir 'text.pst'), ('not a PST ' * 200))
        Move-Item -LiteralPath (New-ImportPst "$Name-open") -Destination (Join-Path $dir 'user2\open.pst')
        return $dir
    }
    function Lock-File([string]$Path) { [IO.File]::Open($Path, 'Open', 'ReadWrite', 'None') }
    function Get-States($Rows) { @($Rows | ForEach-Object { "$(Split-Path $_.File -Leaf) $($_.State)" } | Sort-Object) }
    # a report is separated the way the Excel of this user reads it
    function Read-FolderReport([string]$Path) { Import-Csv -LiteralPath $Path -Delimiter $(if ((Get-Content -LiteralPath $Path -TotalCount 1).Contains(';')) { ';' } else { ',' }) }
    function Invoke-Entry([string[]]$Arguments, [string]$Work) {
        $events = Join-Path $Work 'events.jsonl'
        $out = & pwsh -NoProfile -NonInteractive -File $script:Entry -DevelopmentMode @Arguments -TempPath $Work -EventsFile $events 2>&1 | Out-String
        [pscustomobject]@{ Exit = $LASTEXITCODE; Output = $out; Events = @(if (Test-Path -LiteralPath $events) { Get-Content -LiteralPath $events | ConvertFrom-Json }) }
    }
}

Describe 'the import of a folder that holds files in every state' {
    It 'imports the files that can be read, leaves the other ones out with the reason, and is not finished while one is open elsewhere' {
        $dir = New-MixedFolder 'mixed'
        $svc = New-TargetService
        $o = New-Options (Join-Path $dir 'good.pst'), (Join-Path $dir 'old.pst'), (Join-Path $dir 'text.pst'), (Join-Path $dir 'user2\damaged.pst'), (Join-Path $dir 'user2\open.pst')
        $journal = Join-Path $TestDrive 'mixed.db'
        $held = Lock-File (Join-Path $dir 'user2\open.pst')
        try { $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal } finally { $held.Dispose() }
        $run.Error | Should -BeNullOrEmpty
        $run.Result.JobDone | Should -Be 9
        $run.Result.FilesLeftOut | Should -Be 4
        $run.Result.FilesInUse | Should -Be 1
        $run.Result.ExitCode | Should -Be 2
        @($run.Result.Sources | Where-Object LeftOut | ForEach-Object { "$(Split-Path $_.SourcePath -Leaf) $($_.State)" }) | Should -Be @('old.pst OldFormat', 'text.pst Damaged', 'damaged.pst Damaged', 'open.pst InUse')
        $csv = Export-MbtPstImportReport -Result $run.Result -Path (Join-Path $TestDrive 'mixed.csv')
        $rows = @(Import-Csv -LiteralPath $csv)
        $rows.Count | Should -Be 4
        $rows[0].Reason | Should -BeLike 'the file *ANSI*'
        # the file is closed: the same command imports it, and nothing else is read or sent again
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.Done | Should -Be 9
        $again.Result.JobTotal | Should -Be 18
        $again.Result.ExitCode | Should -Be 1
        $again.Messages -join "`n" | Should -BeLike '*good.pst: finished since an earlier run, not read again*'
        $svc.RequestsOf('/importItem?') | Should -Be 18
    }
    It 'stops with the reasons when no file can be read; with one that is only open elsewhere, it says to run again' {
        $dir = New-MixedFolder 'none' -NoGood
        $svc = New-TargetService
        $bad = @((Join-Path $dir 'old.pst'), (Join-Path $dir 'text.pst'), (Join-Path $dir 'user2\damaged.pst'))
        $run = Invoke-PstJob -Service $svc -Options (New-Options $bad) -Journal (Join-Path $TestDrive 'none.db')
        $run.Error.Message | Should -BeLike 'Nothing was imported.*old.pst*text.pst*damaged.pst*'
        $held = Lock-File (Join-Path $dir 'user2\open.pst')
        try { $run = Invoke-PstJob -Service $svc -Options (New-Options (Join-Path $dir 'user2\open.pst')) -Journal (Join-Path $TestDrive 'none-2.db') } finally { $held.Dispose() }
        $run.Error | Should -BeNullOrEmpty
        $run.Result.ExitCode | Should -Be 2
        $run.Result.JobSummary() | Should -BeLike '*incomplete: 0 of 0 done, 1 PST file(s) in use by another program or another job'
        $svc.RequestsOf('/importItem?') | Should -Be 0
    }
    It 'with Repair, takes the damaged one too; its copy is made in the work folder and deleted once the file is finished' {
        $dir = New-MixedFolder 'mixed-repair'
        $svc = New-TargetService
        $o = New-Options (Join-Path $dir 'good.pst'), (Join-Path $dir 'user2\damaged.pst'); $o.Repair = $true
        $hash = (Get-FileHash -LiteralPath (Join-Path $dir 'user2\damaged.pst')).Hash
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'mixed-repair.db')
        $run.Result.ExitCode | Should -Be 0
        $run.Result.JobDone | Should -Be 65
        (Get-FileHash -LiteralPath (Join-Path $dir 'user2\damaged.pst')).Hash | Should -Be $hash
        @(Get-ChildItem -LiteralPath $o.WorkPath -Recurse -Filter '*.pst' -ErrorAction Ignore).Count | Should -Be 0
    }
}

Describe 'the repair of a damaged file by the import' {
    It 'a file that cannot be repaired is left out with the reason and leaves no copy; it is not checked again, and the others are imported' {
        $dir = New-MixedFolder 'no-repair-possible'
        $svc = New-TargetService
        $o = New-Options (Join-Path $dir 'good.pst'), (Join-Path $dir 'text.pst'); $o.Repair = $true
        $journal = Join-Path $TestDrive 'no-repair-possible.db'
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Error | Should -BeNullOrEmpty
        $run.Result.JobDone | Should -Be 9
        $run.Result.ExitCode | Should -Be 1
        $text = @($run.Result.Sources | Where-Object LeftOut)
        $text.Count | Should -Be 1
        $text[0].Why($true) | Should -Match 'is damaged \(.+\)\. It could not be repaired: \S+'
        @(Get-ChildItem -LiteralPath $o.WorkPath -Recurse -File -ErrorAction Ignore).Count | Should -Be 0
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.ExitCode | Should -Be 1
        $left = @($again.Result.Sources | Where-Object LeftOut)[0]
        $left.Note | Should -Be $text[0].Note
        $left.RepairError | Should -Be $text[0].RepairError -Because 'the repair is tried again: the disk may have room now'
        $svc.RequestsOf('/importItem?') | Should -Be 9
    }
    It 'says which messages could not be read, in this run and in the next ones, and does not call the job complete without a word' {
        $good = New-TestPst $TestDrive 'loss-good'
        $bad = New-DamagedPst $good $TestDrive 'flip-message'
        $svc = New-TargetService
        $o = New-Options $bad; $o.Repair = $true
        $journal = Join-Path $TestDrive 'loss.db'
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Error | Should -BeNullOrEmpty
        $r = $run.Result
        $r.FilesRepaired | Should -Be 1
        $r.JobLost + $r.JobPartial | Should -Be 1
        $r.JobDone + $r.JobLost | Should -Be 56
        $r.JobRefused | Should -Be 0
        $r.ExitCode | Should -Be 1
        $r.JobSummary() | Should -BeLike '*1 damaged PST file(s) imported from a repaired copy (*'
        $lost = @($r.NotImported)
        $lost.Count | Should -Be 1
        $lost[0].State | Should -BeIn 'Lost', 'Partial'
        $lost[0].Folder | Should -Be 'A'
        $lost[0].Reason | Should -Not -BeNullOrEmpty
        $rows = @(Import-Csv -LiteralPath (Export-MbtPstImportReport -Result $r -Path (Join-Path $TestDrive 'loss.csv')))
        $rows[0].State | Should -Be $lost[0].State; $rows[0].PstFile | Should -Be $bad
        $sent = $svc.RequestsOf('/importItem?')
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.ExitCode | Should -Be 1
        $again.Result.JobLost + $again.Result.JobPartial | Should -Be 1
        $svc.RequestsOf('/importItem?') | Should -Be $sent
    }
    It 'a message lost in a folder that is not chosen is not a loss of the job' {
        $good = New-TestPst $TestDrive 'loss-elsewhere-good'
        $bad = New-DamagedPst $good $TestDrive 'flip-message'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'loss-elsewhere.db'
        $o = New-Options $bad; $o.Repair = $true; $o.IncludeFolders.Add('C')
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Result.JobDone | Should -Be 1
        $run.Result.JobLost + $run.Result.JobPartial | Should -Be 0
        $run.Result.ExitCode | Should -Be 0
        $o = New-Options $bad; $o.Repair = $true; $o.IncludeFolders.Add('A')
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Result.JobLost + $run.Result.JobPartial | Should -Be 1 -Because 'the folder of the message is chosen now'
        $run.Result.ExitCode | Should -Be 1
    }
    It 'goes on with a deeper level by itself: a damaged header' {
        $good = New-TestPst $TestDrive 'header-good'
        $bad = New-DamagedPst $good $TestDrive 'hdr-crc'
        $svc = New-TargetService
        $o = New-Options $bad; $o.Repair = $true
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'header.db')
        $run.Error | Should -BeNullOrEmpty
        $run.Result.JobDone | Should -Be 56
        $run.Result.ExitCode | Should -Be 0
    }
    It 'a copy that is ready is told at once, before the next file is read' {
        $dir = Join-Path $TestDrive 'two-damaged'; $null = New-Item -ItemType Directory -Path $dir
        $files = 'one', 'two' | ForEach-Object { New-TestPst $dir $_ -Faults @('dangling-nid') }
        $o = New-Options $files; $o.Repair = $true
        $stop = [Threading.CancellationTokenSource]::new()
        $ready = [Collections.Generic.List[string]]::new()
        { [MailboxTransfer.PstImportPrepare]::Run($o, $null, $null, $false, $null, $stop.Token, [Action[MailboxTransfer.PstImportSource]] { param($s) $ready.Add($s.WorkPath); $stop.Cancel() }) } | Should -Throw
        $ready.Count | Should -Be 1
        Test-Path -LiteralPath $ready[0] | Should -BeTrue
    }
}

Describe 'a run that is continued' {
    It 'does not check a file again nor list its items again: only what is left is read' {
        $pst = New-ImportPst 'continued'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'continued.db'
        foreach ($status in 0, 0, 403) { $svc.ImportFailures.Enqueue($status) }
        $o = New-Options $pst; $o.Concurrency = 1
        (Invoke-PstJob -Service $svc -Options $o -Journal $journal).Error | Should -Not -BeNullOrEmpty
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.JobDone | Should -Be 9
        $again.Result.ExitCode | Should -Be 0
        $again.Messages -join "`n" | Should -BeLike '*its items are in the journal since an earlier run, the file is not read again to list them*'
        $svc.RequestsOf('/importItem?') | Should -Be 10 -Because '9 items and the one that was refused with 403'
    }
    It 'with more folders than before, lists the file again and sends the new ones only' {
        $pst = New-ImportPst 'more-folders'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'more-folders.db'
        $o = New-Options $pst; $o.IncludeFolders.Add('Inbox')
        (Invoke-PstJob -Service $svc -Options $o -Journal $journal).Result.JobDone | Should -Be 5
        $again = Invoke-PstJob -Service $svc -Options (New-Options $pst) -Journal $journal
        $again.Result.Done | Should -Be 4
        $again.Result.JobTotal | Should -Be 9
    }
}

Describe 'a file that cannot be read any more while it is imported' {
    It 'stops the run and refuses nothing when the whole file is gone; the next run finishes' {
        $path = Join-Path $TestDrive 'gone.pst'
        $w = [MailboxTransfer.PstWriter]::Create($path, 'gone'); $f = $w.CreateFolder($null, 'Inbox', 'IPF.Note')
        foreach ($i in 1..6) { [void]$w.AddMessage($f, (New-PstMsg "m$i" -AttachBytes 400000)) }
        $w.Close()
        $svc = New-TargetService
        $o = New-Options $path; $o.Concurrency = 1
        $journal = Join-Path $TestDrive 'gone.db'
        $cut = [MailboxTransfer.Tests.FileCut]::new($svc, $path, 2, 0, [long]::MaxValue)
        try { $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal } finally { $cut.Dispose(); $svc.OnImport = $null }
        $cut.Done | Should -BeTrue
        $run.Error | Should -BeOfType [MailboxTransfer.PstFileLostException]
        $run.Result.JobRefused | Should -Be 0
        $run.Result.JobDone | Should -BeLessThan 6
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.ExitCode | Should -Be 0
        Get-Subjects $svc (Get-FolderIdByName $svc 'Inbox' (Get-FolderIdByName $svc 'old')) | Should -Be @(1..6 | ForEach-Object { "m$_" })
    }
    It 'refuses the one item whose place on the disk cannot be read, and imports the other ones' {
        $path = Join-Path $TestDrive 'sector.pst'
        $w = [MailboxTransfer.PstWriter]::Create($path, 'sector'); $f = $w.CreateFolder($null, 'Inbox', 'IPF.Note')
        [void]$w.AddMessage($f, (New-PstMsg 'before')); [void]$w.AddMessage($f, (New-PstMsg 'big' -AttachBytes 6000000)); [void]$w.AddMessage($f, (New-PstMsg 'after'))
        $w.Close()
        $svc = New-TargetService
        $o = New-Options $path; $o.Concurrency = 1
        $cut = [MailboxTransfer.Tests.FileCut]::new($svc, $path, 1, 3000000, 4096)
        try { $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'sector.db') } finally { $cut.Dispose(); $svc.OnImport = $null }
        $run.Error | Should -BeNullOrEmpty
        $run.Result.JobDone | Should -Be 2
        $run.Result.JobRefused | Should -Be 1
        $run.Result.NotImported[0].Subject | Should -Be 'big'
        $run.Result.NotImported[0].Reason | Should -BeLike 'cannot be read from the PST*'
    }
}

Describe 'Test-MbtPstFolder and Repair-MbtPstFolder' {
    It 'writes one line per file, reads again only what changed, and says what each file needs' {
        $dir = New-MixedFolder 'check'
        $csv = Join-Path $TestDrive 'check-report\pst-check.csv'
        $held = Lock-File (Join-Path $dir 'user2\open.pst')
        try { $first = Test-MbtPstFolder -Path $dir -ReportPath $csv 6>$null } finally { $held.Dispose() }
        Get-States $first.Files | Should -Be @('damaged.pst Damaged', 'good.pst Clean', 'old.pst OldFormat', 'open.pst InUse', 'text.pst Damaged')
        $first.ExitCode | Should -Be 1
        Get-States (Read-FolderReport $csv) | Should -Be (Get-States $first.Files)
        (Read-FolderReport $csv | Where-Object File -Like '*damaged.pst').RepairLevel | Should -BeIn 'Recompute', 'Rebuild', 'Salvage'
        Show-MbtPstFolderCount $first.Count | Should -Be '5 file(s): 1 ready to import, 2 to repair, 1 open in another program, 1 in the old ANSI format'
        $said = Test-MbtPstFolder -Path $dir -ReportPath $csv 6>&1
        $second = $said | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] }
        ($second.Files | Where-Object File -Like '*open.pst').State | Should -Be 'Clean'
        ($said | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join "`n" | Should -BeLike '*4 of 5 file(s) are in the report of an earlier check and have not changed*'
    }
    It 'stops between two files when asked, keeps what it wrote, and goes on from there' {
        $dir = Join-Path $TestDrive 'stopped-check'; $null = New-Item -ItemType Directory -Path $dir
        foreach ($i in 1..3) { Move-Item -LiteralPath (New-ImportPst "stopped-$i") -Destination $dir }
        $csv = Join-Path $TestDrive 'stopped-check.csv'
        $cancel = [Threading.CancellationTokenSource]::new(); $cancel.Cancel()
        $r = Test-MbtPstFolder -Path $dir -ReportPath $csv -CancellationToken $cancel.Token 6>$null
        $r.Cancelled | Should -BeTrue
        $r.ExitCode | Should -Be 2
        $r = Test-MbtPstFolder -Path $dir -ReportPath $csv 6>$null
        $r.Count.Clean | Should -Be 3
        $r.ExitCode | Should -Be 0
    }
    It 'repairs the damaged files into another folder, same subfolders, and does not write a copy twice' {
        $dir = New-MixedFolder 'repair'
        $to = Join-Path $TestDrive 'repair-out'
        $reports = @{ CheckReportPath = (Join-Path $TestDrive 'repair-rep\pst-check.csv') }
        $hash = (Get-FileHash -LiteralPath (Join-Path $dir 'user2\damaged.pst')).Hash
        $r = Repair-MbtPstFolder -Path $dir -Destination $to @reports -Confirm:$false 6>$null
        Get-States $r.Files | Should -Be @('damaged.pst Repaired', 'good.pst Clean', 'old.pst OldFormat', 'open.pst Clean', 'text.pst NotRepaired')
        $r.ExitCode | Should -Be 1
        $copy = Join-Path $to 'user2\damaged.pst'
        (Test-MbtPst -Path $copy).ExitCode | Should -Be 0
        # the copy, and the report beside it
        @(Get-ChildItem -LiteralPath $to -Recurse -File | ForEach-Object Name | Sort-Object) | Should -Be @('damaged.pst', 'pst-repair.csv')
        $r.ReportPath | Should -Be (Join-Path $to 'pst-repair.csv')
        Get-States (Read-FolderReport $r.ReportPath) | Should -Be (Get-States $r.Files)
        (Get-FileHash -LiteralPath (Join-Path $dir 'user2\damaged.pst')).Hash | Should -Be $hash
        $written = (Get-Item -LiteralPath $copy).LastWriteTimeUtc
        $again = Repair-MbtPstFolder -Path $dir -Destination $to @reports -Confirm:$false 6>$null
        ($again.Files | Where-Object File -Like '*damaged.pst').State | Should -Be 'Repaired'
        (Get-Item -LiteralPath $copy).LastWriteTimeUtc | Should -Be $written
        # another check report: the copy is still known, its own report says it
        $third = Repair-MbtPstFolder -Path $dir -Destination $to -CheckReportPath (Join-Path $TestDrive 'repair-rep2\pst-check.csv') -Confirm:$false 6>$null
        ($third.Files | Where-Object File -Like '*damaged.pst').State | Should -Be 'Repaired'
        (Get-Item -LiteralPath $copy).LastWriteTimeUtc | Should -Be $written
        { Repair-MbtPstFolder -Path $dir -Destination (Join-Path $dir 'out') @reports -Confirm:$false 6>$null } | Should -Throw '-Destination must be outside the folder*'
    }
    It 'never replaces a file of the destination that a repair did not write, and keeps the lines of another folder in the report' {
        $to = Join-Path $TestDrive 'shared-out'; $null = New-Item -ItemType Directory -Force -Path (Join-Path $to 'user2')
        $mine = Join-Path $to 'user2\damaged.pst'
        [IO.File]::WriteAllText($mine, 'another file')
        $first = New-MixedFolder 'shared-a'; $second = New-MixedFolder 'shared-b'
        Remove-Item -LiteralPath (Join-Path $first 'text.pst'), (Join-Path $second 'text.pst')
        # one is older than the damaged file, the other one more recent: neither is touched
        foreach ($day in -3, 3) {
            [IO.File]::SetLastWriteTimeUtc($mine, [datetime]::UtcNow.AddDays($day))
            $r = Repair-MbtPstFolder -Path $first -Destination $to -CheckReportPath (Join-Path $TestDrive 'shared-a.csv') -Confirm:$false 6>$null
            $row = $r.Files | Where-Object File -Like '*damaged.pst'
            $row.State | Should -Be 'NotRepaired'; $row.Detail | Should -BeLike '*not replaced*'; $r.ExitCode | Should -Be 1
            [IO.File]::ReadAllText($mine) | Should -Be 'another file'
        }
        Remove-Item -LiteralPath $mine
        ((Repair-MbtPstFolder -Path $first -Destination $to -CheckReportPath (Join-Path $TestDrive 'shared-a.csv') -Confirm:$false 6>$null).Files | Where-Object File -Like '*damaged.pst').State | Should -Be 'Repaired'
        $hash = (Get-FileHash -LiteralPath $mine).Hash
        # the same name in another folder: the copy of the first one stays
        ((Repair-MbtPstFolder -Path $second -Destination $to -CheckReportPath (Join-Path $TestDrive 'shared-b.csv') -Confirm:$false 6>$null).Files | Where-Object File -Like '*damaged.pst').State | Should -Be 'NotRepaired'
        (Get-FileHash -LiteralPath $mine).Hash | Should -Be $hash
        $rows = @(Read-FolderReport (Join-Path $to 'pst-repair.csv') | Where-Object File -Like '*damaged.pst')
        ($rows | Where-Object File -Like "$first\*").State | Should -Be 'Repaired'
        ($rows | Where-Object File -Like "$second\*").State | Should -Be 'NotRepaired'
    }
    It 'writes its reports for the Excel of the user, and goes on with one written the other way' {
        InModuleScope MailboxTransfer -Parameters @{ Dir = (New-MixedFolder 'signs'); Work = $TestDrive } {
            param($Dir, $Work)
            $check = Join-Path $Work 'signs.csv'; $to = Join-Path $Work 'signs-out'
            foreach ($sign in ',', ';') {
                Mock Get-MbtListSeparator { $sign }.GetNewClosure()
                $r = Repair-MbtPstFolder -Path $Dir -Destination $to -CheckReportPath $check -Confirm:$false 6>$null
                @($r.Files).Count | Should -Be 5
                (Get-Content -LiteralPath $check -TotalCount 1) | Should -BeLike "`"State`"$sign`"File`"*"
                # the report of the copies keeps the sign it began with
                (Get-Content -LiteralPath $r.ReportPath -TotalCount 1) | Should -BeLike '"State","File"*'
                @(Import-Csv -LiteralPath $r.ReportPath).Count | Should -Be 5
            }
        }
    }
    It 'says before it reads the files that a report is open in another program' {
        $dir = New-MixedFolder 'held'; $to = Join-Path $TestDrive 'held-out'; $check = Join-Path $TestDrive 'held.csv'
        $null = Repair-MbtPstFolder -Path $dir -Destination $to -CheckReportPath $check -Confirm:$false 6>$null
        foreach ($file in $check, (Join-Path $to 'pst-repair.csv')) {
            $held = Lock-File $file
            try { { Repair-MbtPstFolder -Path $dir -Destination $to -CheckReportPath $check -Confirm:$false 6>$null } | Should -Throw 'The list of the files cannot be written: *Excel*' } finally { $held.Dispose() }
        }
    }
    It 'counts the files of a folder without opening one' {
        $dir = New-MixedFolder 'counted'
        $held = Lock-File (Join-Path $dir 'user2\open.pst')
        try { $r = Measure-MbtPstFolder -Path $dir } finally { $held.Dispose() }
        $sizes = Get-ChildItem -LiteralPath $dir -Recurse -File | Measure-Object -Property Length -Sum -Maximum
        $r.Files | Should -Be 5; $r.Bytes | Should -Be $sizes.Sum; $r.LargestBytes | Should -Be $sizes.Maximum; @($r.Unread).Count | Should -Be 0
        $empty = Join-Path $TestDrive 'counted-empty'; $null = New-Item -ItemType Directory -Path $empty
        (Measure-MbtPstFolder -Path $empty).Files | Should -Be 0
        { Measure-MbtPstFolder -Path (Join-Path $TestDrive 'not-there') } | Should -Throw
    }
    It 'a repair needs the size of the file and 1 GB more on the disk of the copy' {
        $free = [MailboxTransfer.PstFileAccess]::FreeSpace($TestDrive)
        $free | Should -BeGreaterThan 0
        [MailboxTransfer.PstRepair]::MissingRoom($TestDrive, $free + 1) | Should -BeLike 'Not enough disk space in *'
        [MailboxTransfer.PstRepair]::MissingRoom((Join-Path $TestDrive 'not\there\yet'), $free + 1) | Should -BeLike 'Not enough disk space in *'
        [MailboxTransfer.PstRepair]::MissingRoom($TestDrive, 0) | Should -BeNullOrEmpty
    }
    It 'a folder without a PST file is said' {
        $dir = Join-Path $TestDrive 'nothing'; $null = New-Item -ItemType Directory -Path $dir
        { Test-MbtPstFolder -Path $dir -ReportPath (Join-Path $TestDrive 'nothing.csv') } | Should -Throw 'No .pst file in the folder*'
    }
}

Describe 'CheckPst and RepairPst on a folder, through Invoke-MailboxTransfer.ps1' {
    It 'CheckPst: exit 1, one event per file that is not clean, the counts and the report' {
        $dir = New-MixedFolder 'entry-check'
        $x = Invoke-Entry @('-Mode', 'CheckPst', '-Path', $dir) (Join-Path $TestDrive 'entry-check-work')
        $x.Exit | Should -Be 1
        $result = $x.Events[-1]
        $result.reason | Should -Be 'errors'; $result.next | Should -Be 'repair'
        $result.counts.files | Should -Be 5; $result.counts.clean | Should -Be 2; $result.counts.damaged | Should -Be 2
        $result.counts.report | Should -Exist
        @($x.Events | Where-Object { $_.e -eq 'item' -and $_.state -eq 'left-out' }).Count | Should -Be 3
        $x.Output | Should -Match '5 file\(s\): 2 ready to import, 2 to repair'
        $x.Output | Should -Match 'CheckPst finished, some files are not ready to import'
        $x.Output | Should -Match 'Checks every PST file of a folder'
        $x.Output | Should -Match 'Repair the damaged files: -Mode RepairPst'
        $x.Output | Should -Not -Match 'failed|before the end'
        # the same error in several places of a file is told once
        foreach ($i in $x.Events | Where-Object { $_.e -eq 'item' }) { $codes = [regex]::Matches($i.msg, '\b[A-Z]+-[A-Z]+\b').Value; @($codes).Count | Should -Be @($codes | Select-Object -Unique).Count }
    }
    It 'CheckPst of one file: the title says how the check ended, not that the job failed or stopped' -ForEach @(
        @{ Reason = 'errors'; Damage = 'flip-message'; Exit = 1; Title = 'CheckPst finished, the file has errors' }
        @{ Reason = 'warnings'; Damage = 'unique'; Exit = 2; Title = 'CheckPst finished, warnings only' }
    ) {
        $dir = Join-Path $TestDrive "entry-one-$Reason"; $null = New-Item -ItemType Directory -Path $dir
        $pst = New-DamagedPst (New-TestPst $dir 'good') $dir $Damage
        $x = Invoke-Entry @('-Mode', 'CheckPst', '-Path', $pst) (Join-Path $dir 'work')
        $x.Exit | Should -Be $Exit
        $x.Events[-1].reason | Should -Be $Reason
        $x.Output | Should -Match $Title
        $x.Output | Should -Not -Match 'CheckPst failed|before the end|run the same command again'
    }
    It 'RepairPst: the copies in the destination, exit 1 while a file has no usable copy, 0 when all have' {
        $dir = New-MixedFolder 'entry-repair'
        $work = Join-Path $TestDrive 'entry-repair-work'; $to = Join-Path $TestDrive 'entry-repair-out'
        $x = Invoke-Entry @('-Mode', 'RepairPst', '-Path', $dir, '-Destination', $to) $work
        $x.Exit | Should -Be 1
        $x.Events[-1].reason | Should -Be 'refused-files'; $x.Events[-1].counts.repaired | Should -Be 1
        $x.Output | Should -Match 'RepairPst finished, some items or files were left out'
        $x.Output | Should -Match 'exit code 1 - done, except what could not be read or was refused'
        Join-Path $to 'user2\damaged.pst' | Should -Exist
        $x.Events[-1].counts.report | Should -Be (Join-Path $to 'pst-repair.csv')
        # a damaged file is told while the files are checked, and told again once it is repaired
        @($x.Events | Where-Object { $_.e -eq 'item' -and $_.key -like '*damaged.pst' } | ForEach-Object state) | Should -Be @('left-out', 'repaired')
        @($x.Events | Where-Object { $_.e -eq 'item' -and $_.key -like '*old.pst' } | ForEach-Object detail) | Should -Be @('OldFormat')
        Remove-Item -LiteralPath (Join-Path $dir 'old.pst'), (Join-Path $dir 'text.pst')
        $x = Invoke-Entry @('-Mode', 'RepairPst', '-Path', $dir, '-Destination', $to) $work
        $x.Exit | Should -Be 0
        $x.Events[-1].next | Should -Be 'done'
    }
}
