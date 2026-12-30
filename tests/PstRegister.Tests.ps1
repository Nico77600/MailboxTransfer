#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of what an import from PST remembers from one job to the next (Engine.PstRegister.cs, and its use in Engine.PstImportPlan.cs and Engine.PstImportJob.cs): the key of a
    message, a PST imported before, a PST that changed between two runs, two computers, the same messages in two PST files. Nothing here reaches the network: the job talks to FakeMailboxService.

    Run:  Invoke-Pester -Path .\tests\PstRegister.Tests.ps1 -Output Detailed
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

    # A message received by mail: its message id is made of its subject.
    function New-Mail([string]$Subject, [int]$AttachBytes = 0) {
        $m = New-PstMsg $Subject -AttachBytes $AttachBytes -BodyChars 20
        $m.Properties.Add($script:P::FromString(0x1035, "<$($Subject -replace '\W', '-')@contoso.example>"))
        return $m
    }

    # A PST whose Inbox holds one message per subject. -Key: the key of its store (the same PST at another moment has the same one).
    function New-MailPst([string]$Name, [string[]]$Subject, [guid]$Key = [guid]::NewGuid(), [string]$Folder = 'Inbox') {
        $path = Join-Path $TestDrive ($Name + '.pst')
        $w = [MailboxTransfer.PstWriter]::Create($path, $Name)
        [MailboxTransfer.PstWriter].GetField('_recordKey', [Reflection.BindingFlags]'NonPublic, Instance').SetValue($w, $Key.ToByteArray())
        $f = $w.CreateFolder($null, $Folder, 'IPF.Note')
        foreach ($s in $Subject) { [void]$w.AddMessage($f, (New-Mail $s)) }
        $w.Close()
        return $path
    }

    function New-RegisterOptions([string[]]$Paths, [string]$Register) {
        $o = New-Options $Paths
        $o.RegisterPath = Join-Path $TestDrive $Register; $o.Concurrency = 1
        return $o
    }

    function Get-Imported($Service) {
        @($Service.ItemsOf($script:Dst) | ForEach-Object { [MailboxTransfer.FxCodec]::Decode($_.Data).Message.GetString(0x0037) } | Sort-Object)
    }

    function Get-Register([string]$Register) { [MailboxTransfer.PstRegister]::new((Join-Path $TestDrive $Register), $script:Dst) }
}

Describe 'the key of a message' {
    It 'is the same for the same message in two PST files, whatever its folder and its read state' {
        $a = New-Mail 'Budget'; $b = New-Mail 'Budget'
        $b.Properties.RemoveAll([Predicate[MailboxTransfer.FxProperty]] { param($p) $p.Id -eq 0x0E07 }) | Out-Null
        $b.Properties.Add($script:P::FromInt32(0x0E07, 0)); $b.Properties.Add($script:P::FromBinary(0x300B, [byte[]](1..16)))
        [MailboxTransfer.MessageKey]::Of($a) | Should -Be ([MailboxTransfer.MessageKey]::Of($b))
    }
    It 'is another one when the subject, a date or an attachment is another one' {
        $key = [MailboxTransfer.MessageKey]::Of((New-Mail 'Budget' -AttachBytes 100))
        $subject = New-Mail 'Budget' -AttachBytes 100
        $subject.Properties.RemoveAll([Predicate[MailboxTransfer.FxProperty]] { param($p) $p.Id -eq 0x0037 }) | Out-Null
        $subject.Properties.Add($script:P::FromString(0x0037, 'Budget (2)'))
        $date = New-Mail 'Budget' -AttachBytes 100
        $date.Properties.Add($script:P::FromTime(0x0E06, [datetime]::new(2026, 10, 22, 9, 30, 0, [DateTimeKind]::Utc)))
        foreach ($other in $subject, $date, (New-Mail 'Budget' -AttachBytes 101), (New-Mail 'Budget')) { [MailboxTransfer.MessageKey]::Of($other) | Should -Not -Be $key }
    }
    It 'uses the search key and the last change of an item without message id, and takes an item that has neither for no other one' {
        $item = { param([byte]$first, [int]$minute)
            $m = New-PstMsg 'Alex' -Class 'IPM.Contact'
            $m.Properties.Add($script:P::FromBinary(0x300B, [byte[]](@($first) + 2..16))); $m.Properties.Add($script:P::FromTime(0x3008, [datetime]::new(2026, 10, 21, 9, $minute, 0, [DateTimeKind]::Utc)))
            [MailboxTransfer.MessageKey]::Of($m)
        }
        & $item 1 0 | Should -Be (& $item 1 0)
        & $item 1 0 | Should -Not -Be (& $item 2 0)
        & $item 1 0 | Should -Not -Be (& $item 1 5)
        [MailboxTransfer.MessageKey]::Of((New-PstMsg 'Alex' -Class 'IPM.Contact')) | Should -BeNullOrEmpty
    }
}

Describe 'a PST that was imported before' {
    It 'is not checked, read nor sent again by another job, under another name; -ImportAgain sends it once more' {
        $svc = New-TargetService
        $pst = New-MailPst 'whole' 'm1', 'm2', 'm2', 'm3'
        $first = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-whole') -Journal (Join-Path $TestDrive 'whole-1.db')
        $first.Error | Should -BeNullOrEmpty
        $first.Result.JobDone | Should -Be 4 -Because 'a PST that holds a message twice gives it twice'
        $copy = Join-Path $TestDrive 'whole renamed.pst'; Copy-Item -LiteralPath $pst -Destination $copy
        $second = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $copy 'reg-whole') -Journal (Join-Path $TestDrive 'whole-2.db')
        $second.Error | Should -BeNullOrEmpty
        $svc.RequestsOf('/importItem?') | Should -Be 4
        $second.Result.Sources[0].Checked | Should -BeFalse
        $second.Result.Sources[0].ImportedBefore | Should -BeLike "computer $([Environment]::MachineName), job 'pstimport', * UTC, folder 'Imported/old'"
        $second.Result.FilesImportedBefore | Should -Be 1
        $second.Result.ExitCode | Should -Be 0
        $second.Result.JobSummary() | Should -BeLike '*1 PST file(s) imported by an earlier job and not imported again'
        $third = 1..2 | ForEach-Object { $o = New-RegisterOptions $copy 'reg-whole'; $o.ImportAgain = $true; Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'whole-3.db') }
        $third[0].Result.JobDone | Should -Be 4
        $third[1].Result.Done | Should -Be 0 -Because 'the job that is continued does not send its own items twice'
        $svc.RequestsOf('/importItem?') | Should -Be 8
    }
    It 'gives only its new messages when it changed, in the same job or in another one' {
        $svc = New-TargetService
        $key = [guid]::NewGuid()
        $pst = New-MailPst 'grows' 'm1', 'm2', 'm3' $key
        $null = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-grows') -Journal (Join-Path $TestDrive 'grows-1.db')
        $pst = New-MailPst 'grows' 'm0', 'm1', 'm2', 'm3', 'm3', 'm4' $key
        $same = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-grows') -Journal (Join-Path $TestDrive 'grows-1.db')
        $same.Error | Should -BeNullOrEmpty
        $same.Result.Done | Should -Be 3
        $same.Result.JobTotal | Should -Be 6
        $same.Result.JobDone | Should -Be 6
        Get-Imported $svc | Should -Be @('m0', 'm1', 'm2', 'm3', 'm3', 'm4')
        $same.Messages -join "`n" | Should -BeLike '*Only its messages that are not in the mailbox yet are sent.*'
        $pst = New-MailPst 'grows' 'm4', 'm5', 'm1' $key
        $other = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-grows') -Journal (Join-Path $TestDrive 'grows-2.db')
        $other.Result.JobDone | Should -Be 1
        $other.Result.JobPresent | Should -Be 2
        $other.Result.ExitCode | Should -Be 0
        $other.Result.JobSummary() | Should -BeLike '*complete: 1 of 3 done, 2 in the mailbox already'
        @(Get-Imported $svc).Count | Should -Be 7
    }
    It 'that changed while its import was stopped is taken up where it was: what is left is sent once, what was removed from the file is not waited for' {
        $svc = New-TargetService
        $key = [guid]::NewGuid(); $journal = Join-Path $TestDrive 'stopped.db'
        foreach ($status in 0, 0, 403) { $svc.ImportFailures.Enqueue($status) }
        $first = Invoke-PstJob -Service $svc -Options (New-RegisterOptions (New-MailPst 'stopped' 'm1', 'm2', 'm3', 'm4' $key) 'reg-stopped') -Journal $journal
        $first.Error | Should -Not -BeNullOrEmpty
        $pst = New-MailPst 'stopped' 'm0', 'm2', 'm1', 'm4', 'm5' $key
        $again = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-stopped') -Journal $journal
        $again.Error | Should -BeNullOrEmpty
        Get-Imported $svc | Should -Be @('m0', 'm1', 'm2', 'm4', 'm5')
        $again.Result.JobComplete | Should -BeTrue
        $again.Result.JobTotal | Should -Be 5
        $again.Messages -join "`n" | Should -BeLike '*1 item(s) to import are not in the file any more*'
        $last = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-stopped') -Journal $journal
        $last.Result.Done | Should -Be 0
        $last.Messages -join "`n" | Should -BeLike '*finished since an earlier run, not read again*'
    }
    It 'that changed after an answer was lost: the message is looked up in the mailbox, not sent again' {
        $svc = New-TargetService
        $key = [guid]::NewGuid(); $journal = Join-Path $TestDrive 'lost.db'
        $svc.UploadDrops.Enqueue(-1); $svc.CreateOnLostAnswer = $true
        $o = New-RegisterOptions (New-MailPst 'lost' 'm1' $key) 'reg-lost'; $o.AutoReconcile = $false
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $first.Result.JobUnknown | Should -Be 1
        $again = Invoke-PstJob -Service $svc -Options (New-RegisterOptions (New-MailPst 'lost' 'm2', 'm1' $key) 'reg-lost') -Journal $journal
        $again.Result.ReconciledCreated | Should -Be 1
        $again.Result.JobClean | Should -BeTrue
        Get-Imported $svc | Should -Be @('m1', 'm2')
        @((Get-Register 'reg-lost').Keys($key.ToString('N'))).Count | Should -Be 0 -Because 'the key of the store is written byte by byte'
        @((Get-Register 'reg-lost').Keys([Convert]::ToHexString($key.ToByteArray()).ToLowerInvariant())).Count | Should -Be 2
    }
    It 'without a register, the job knows its own items only' {
        $svc = New-TargetService
        $key = [guid]::NewGuid(); $journal = Join-Path $TestDrive 'alone.db'
        $null = Invoke-PstJob -Service $svc -Options (New-Options (New-MailPst 'alone' 'm1', 'm2' $key)) -Journal $journal
        $pst = New-MailPst 'alone' 'm1', 'm2', 'm3' $key
        (Invoke-PstJob -Service $svc -Options (New-Options $pst) -Journal $journal).Result.Done | Should -Be 1
        (Invoke-PstJob -Service $svc -Options (New-Options $pst) -Journal (Join-Path $TestDrive 'alone-2.db')).Result.Done | Should -Be 3
    }
}

Describe 'two jobs, one register' {
    It 'the second job sends only what the first one did not, and the first one, continued, finds nothing left' {
        $svc = New-TargetService
        $pst = New-MailPst 'half' 'm1', 'm2', 'm3', 'm4'
        foreach ($status in 0, 0, 403) { $svc.ImportFailures.Enqueue($status) }
        $null = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-half') -Journal (Join-Path $TestDrive 'half-1.db')
        $second = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-half') -Journal (Join-Path $TestDrive 'half-2.db')
        $second.Result.JobDone | Should -Be 2
        $second.Result.JobPresent | Should -Be 2
        $first = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-half') -Journal (Join-Path $TestDrive 'half-1.db')
        $first.Result.Done | Should -Be 0
        $first.Result.JobPresent | Should -Be 2
        $first.Result.ExitCode | Should -Be 0
        Get-Imported $svc | Should -Be @('m1', 'm2', 'm3', 'm4')
    }
    It 'a PST that a job is importing is left for later, the other ones are done' {
        $svc = New-TargetService
        $held = New-MailPst 'held' 'm1'; $free = New-MailPst 'free' 'm2'
        $register = Get-Register 'reg-held'
        $other = $register.Take([MailboxTransfer.PstRegister]::KeyOf($held))
        try {
            $run = Invoke-PstJob -Service $svc -Options (New-RegisterOptions ($held, $free) 'reg-held') -Journal (Join-Path $TestDrive 'held.db')
            $run.Result.FilesInUse | Should -Be 1
            $run.Result.ExitCode | Should -Be 2
            $run.Result.Sources[0].Why($false) | Should -BeLike 'is being imported into this mailbox by another job*'
            [string]$run.Result.Sources[0].State | Should -Be 'InUse'
            Get-Imported $svc | Should -Be @('m2')
        } finally { $other.Dispose() }
        $again = Invoke-PstJob -Service $svc -Options (New-RegisterOptions ($held, $free) 'reg-held') -Journal (Join-Path $TestDrive 'held.db')
        $again.Result.ExitCode | Should -Be 0
        Get-Imported $svc | Should -Be @('m1', 'm2')
    }
    It 'a register that cannot be written stops the import before anything is sent' {
        $svc = New-TargetService
        Set-Content -LiteralPath (Join-Path $TestDrive 'not-a-folder') -Value 'x'
        $run = Invoke-PstJob -Service $svc -Options (New-RegisterOptions (New-MailPst 'nowhere' 'm1') 'not-a-folder\register') -Journal (Join-Path $TestDrive 'nowhere.db')
        $run.Error.Message | Should -BeLike 'The register of the imported PST files cannot be written in *-RegisterPath.'
        $svc.RequestsOf('/importItem?') | Should -Be 0
    }
    It 'what the register missed (the run stopped, the share was away) is written by the next run' {
        $svc = New-TargetService
        $pst = New-MailPst 'missed' 'm1', 'm2', 'm3'; $journal = Join-Path $TestDrive 'missed.db'
        foreach ($status in 0, 0, 403) { $svc.ImportFailures.Enqueue($status) }
        $null = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-missed') -Journal $journal
        $register = Get-Register 'reg-missed'; $key = [MailboxTransfer.PstRegister]::KeyOf($pst)
        $register.Keys($key).Count | Should -Be 2
        $keys = Get-ChildItem -LiteralPath (Join-Path $TestDrive 'reg-missed') -Recurse -Filter '*.keys'
        $fs = [IO.File]::OpenWrite($keys.FullName); $fs.SetLength(21); $fs.Dispose()   # one key and a piece of the next one
        $null = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-missed') -Journal $journal
        $register.Keys($key).Count | Should -Be 3
        @($register.Keys($key) | Sort-Object -Unique).Count | Should -Be 3
        $register.Read($key).State | Should -Be 'complete'
        $register.Read($key).Done | Should -Be 3
    }
    It 'a key that cannot be written is said by the writer, not thrown: the import goes on' {
        $w = (Get-Register 'reg-writer').Take('0123')
        $file = (Get-ChildItem -LiteralPath (Join-Path $TestDrive 'reg-writer') -Recurse -Filter '0123.keys').FullName
        $locker = [IO.FileStream]::new($file, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        try {
            $locker.Lock(0, 4096)
            $w.Add([guid[]]@([guid]::NewGuid()))
            $w.Error | Should -Not -BeNullOrEmpty
            $locker.Unlock(0, 4096)
            $w.Add([guid[]]@([guid]::NewGuid()))
            (Get-Item -LiteralPath $file).Length | Should -Be 0 -Because 'what is missing is written in one go, from the journal'
        } finally { $locker.Dispose(); $w.Dispose() }
    }
}

Describe 'the same messages in two PST files' {
    It 'are sent twice and counted, or once with SkipDuplicates' {
        $a = New-MailPst 'twin-a' 'm1', 'm2', 'm3'; $b = New-MailPst 'twin-b' 'm2', 'm3', 'm4'
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-RegisterOptions ($a, $b) 'reg-twin') -Journal (Join-Path $TestDrive 'twin-1.db')
        $run.Result.JobDone | Should -Be 6
        $run.Result.Duplicates | Should -Be 2
        $svc = New-TargetService
        $o = New-RegisterOptions ($a, $b) 'reg-twin-skip'; $o.SkipDuplicates = $true
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'twin-2.db')
        Get-Imported $svc | Should -Be @('m1', 'm2', 'm3', 'm4')
        $run.Result.JobPresent | Should -Be 2
        $run.Result.ExitCode | Should -Be 0
        # and in a later job: what another PST gave is known from the register
        $o = New-RegisterOptions (New-MailPst 'twin-c' 'm4', 'm5') 'reg-twin-skip'; $o.SkipDuplicates = $true
        (Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'twin-3.db')).Result.JobDone | Should -Be 1
    }
    It 'with SkipDuplicates, a message refused in one PST is sent from the other one' {
        $a = New-MailPst 'refused-a' 'm1', 'm2'; $b = New-MailPst 'refused-b' 'm1'
        $svc = New-TargetService
        $svc.ImportFailures.Enqueue(413)
        $o = New-RegisterOptions ($a, $b) 'reg-refused'; $o.SkipDuplicates = $true
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'refused.db')
        Get-Imported $svc | Should -Be @('m1', 'm2')
        $run.Result.JobRefused | Should -Be 1
        $run.Result.JobPresent | Should -Be 0
        $run.Result.ExitCode | Should -Be 1
        (Get-Register 'reg-refused').Read([MailboxTransfer.PstRegister]::KeyOf($a)).IsWhole([MailboxTransfer.PstImportFiles]::ContentOf($a), [MailboxTransfer.PstImportPlanner]::Choice($o)) | Should -BeFalse -Because 'an item of it was refused'
    }
}

Describe 'the plan of an import says what is in the mailbox already' {
    It 'the files, the items and the duplicates, and writes nothing' {
        $svc = New-TargetService
        $key = [guid]::NewGuid()
        $whole = New-MailPst 'plan-whole' 'm1', 'm2'; $changed = New-MailPst 'plan-changed' 'n1', 'n2' $key
        $null = Invoke-PstJob -Service $svc -Options (New-RegisterOptions ($whole, $changed) 'reg-plan') -Journal (Join-Path $TestDrive 'plan.db')
        $changed = New-MailPst 'plan-changed' 'n1', 'n2', 'n3', 'm1' $key
        $o = New-RegisterOptions ($whole, $changed) 'reg-plan'
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $null, $null, [Threading.CancellationToken]::None)
        $plan.Items | Should -Be 4
        $plan.Present | Should -Be 2
        $plan.Duplicates | Should -Be 1
        $plan.Notes -join "`n" | Should -BeLike "*plan-whole.pst was imported into this mailbox before (*): it is not imported again, unless -ImportAgain*"
        $o.ImportAgain = $true
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $null, $null, [Threading.CancellationToken]::None)
        $plan.Items | Should -Be 6
        $plan.Present | Should -Be 0
        $null = [MailboxTransfer.PstImportPlanner]::Build((New-RegisterOptions $whole 'reg-none'), $null, $null, [Threading.CancellationToken]::None)
        Test-Path -LiteralPath (Join-Path $TestDrive 'reg-none') | Should -BeFalse
    }
}

Describe 'a damaged PST and a journal of an earlier version' {
    It 'a repaired copy that is made again gives no item twice' {
        $bad = New-TestPst $TestDrive 'twice-repaired' -Faults @('dangling-nid')
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'twice-repaired.db'
        $o = New-RegisterOptions $bad 'reg-repaired'; $o.Repair = $true; $o.IncludeFolders.Add('A/B')
        (Invoke-PstJob -Service $svc -Options $o -Journal $journal).Result.JobDone | Should -Be 15
        $o = New-RegisterOptions $bad 'reg-repaired'; $o.Repair = $true
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Error | Should -BeNullOrEmpty
        $run.Result.Done | Should -Be 41
        $run.Result.JobTotal | Should -Be 56
        @(Get-Imported $svc | Sort-Object -Unique).Count | Should -Be 56
    }
    It 'the items of a journal without keys get them, nothing is sent again' {
        $svc = New-TargetService
        $pst = New-MailPst 'before' 'm1', 'm2'; $journal = Join-Path $TestDrive 'before.db'
        $null = Invoke-PstJob -Service $svc -Options (New-Options $pst) -Journal $journal
        $c = [Microsoft.Data.Sqlite.SqliteConnection]::new("Data Source=$journal;Pooling=False"); $c.Open()
        try { foreach ($sql in 'UPDATE item SET messageKey=NULL', 'UPDATE pst SET pstKey=NULL, listed=NULL, finished=NULL') { $cmd = $c.CreateCommand(); $cmd.CommandText = $sql; [void]$cmd.ExecuteNonQuery() } } finally { $c.Dispose() }
        $run = Invoke-PstJob -Service $svc -Options (New-RegisterOptions $pst 'reg-before') -Journal $journal
        $run.Result.Done | Should -Be 0
        $run.Result.JobClean | Should -BeTrue
        $register = Get-Register 'reg-before'; $key = [MailboxTransfer.PstRegister]::KeyOf($pst)
        $register.Keys($key).Count | Should -Be 2
        $register.Read($key).State | Should -Be 'complete'
    }
}
