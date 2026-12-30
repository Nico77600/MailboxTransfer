#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of the import from PST (Engine.FxImport.cs, Engine.PstImportPlan.cs, Engine.PstImportJob.cs, Engine.FxDiff.cs):
    the conversion of a PST message for importItem, the files and the folder plan, the journal, the job (resume, throttling, refusals,
    reconciliation, cancellation), damaged files, split PSTs and the public function Import-MbtPst. Nothing here reaches the network:
    the job talks to FakeMailboxService (tests\FakeMailboxService.cs).

    Run:  Invoke-Pester -Path .\tests\PstImport.Tests.ps1 -Output Detailed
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
}

Describe 'the conversion of a PST message for importItem' {
    It 'adds FXDelProp before the recipients and the attachments of the message, puts PidTagRowid first in every recipient, starts an embedded message with PidTagMid and drops the empty PidTagAttachDataObject' {
        $m = New-PstMsg 'x' -Embedded -AttachBytes 100
        $m.Recipients[0].Properties.Add($script:P::FromInt32(0x3000, 0))   # at the end, as a PST table lists the columns
        [void][MailboxTransfer.FxImportStream]::Prepare($m)
        $m.DelPropRecipients | Should -Not -BeNullOrEmpty
        $m.DelPropAttachments | Should -Not -BeNullOrEmpty
        $m.Recipients[0].Properties[0].Id | Should -Be 0x3000
        $emb = $m.Attachments | Where-Object { $_.Embedded } | Select-Object -First 1
        $emb.Embedded.Properties[0].Id | Should -Be 0x674A
        $emb.Embedded.DelPropRecipients | Should -BeNullOrEmpty
        @($emb.Properties | Where-Object { $_.Id -eq 0x3701 }).Count | Should -Be 0
    }
    It 'gives a stream that starts with the header record of the envelope and decodes back to the same message' {
        $m = [MailboxTransfer.FxImportStream]::Prepare((New-PstMsg 'round trip' -AttachBytes 5000))
        $src = [MailboxTransfer.FxMessageSource]::new($m, [MailboxTransfer.FxImportStream]::NewEnvelope())
        $ms = [IO.MemoryStream]::new(); $s = $src.OpenRead(); $s.CopyTo($ms); $s.Dispose()
        $bytes = $ms.ToArray()
        $bytes.Length | Should -Be $src.Length
        [BitConverter]::ToUInt32($bytes, 0) | Should -Be 1          # record type 1 ...
        [BitConverter]::ToUInt32($bytes, 4) | Should -Be 8          # ... of 8 bytes
        $doc = [MailboxTransfer.FxCodec]::Decode($bytes)
        $doc.Ok | Should -BeTrue
        $doc.Message.GetString(0x0037) | Should -Be 'round trip'
        $doc.Message.Recipients.Count | Should -Be 1
        $doc.Message.Attachments.Count | Should -Be 1
        $doc.Message.DelPropRecipients | Should -Not -BeNullOrEmpty
    }
}

Describe 'FxDiff' {
    It 'lists what changed, what was dropped and what was added' {
        $a = New-PstMsg 'one'; $b = New-PstMsg 'two'
        $b.Properties.RemoveAll([Predicate[MailboxTransfer.FxProperty]]{ param($p) $p.Id -eq 0x0E07 }) | Out-Null
        $b.Properties.Add($script:P::FromInt32(0x6000, 1))
        $d = @([MailboxTransfer.FxDiff]::Compare($a, $b))
        ($d | Where-Object { $_.Kind -eq 'Changed' -and $_.PropertyKey -eq '0037' }).Sent | Should -Be 'one'
        ($d | Where-Object { $_.Kind -eq 'Dropped' -and $_.PropertyKey -eq '0E07' }) | Should -Not -BeNullOrEmpty
        ($d | Where-Object { $_.Kind -eq 'Added' -and $_.PropertyKey -eq '6000' }) | Should -Not -BeNullOrEmpty
        @([MailboxTransfer.FxDiff]::Compare($a, $a)).Count | Should -Be 0
    }
}

Describe 'a silent loss of recipients or attachments can never pass the verification' {
    It 'counts recipients, attachments and embedded messages, embedded messages included' {
        $m = New-PstMsg 'x' -Embedded -AttachBytes 100
        $m.Attachments | Where-Object { $_.Embedded } | ForEach-Object { $r = [MailboxTransfer.FxRecipient]::new(); $r.Properties.Add($script:P::FromString(0x3001, 'inner rcpt')); $_.Embedded.Recipients.Add($r) }
        [MailboxTransfer.FxDiff]::TotalsText($m) | Should -Be '2 recipients, 2 attachments, 1 embedded messages'
    }
    It 'FxDiff reports a message that came back without its recipients and attachments (the service accepted it and dropped them)' {
        $sent = New-PstMsg 'x' -AttachBytes 100 -Embedded
        $got = New-PstMsg 'x'
        $got.Recipients.Clear()
        $d = @([MailboxTransfer.FxDiff]::Compare($sent, $got))
        ($d | Where-Object PropertyKey -EQ 'recipients').Sent | Should -Be '1'
        ($d | Where-Object PropertyKey -EQ 'recipients').Got | Should -Be '0'
        ($d | Where-Object PropertyKey -EQ 'attachments').Sent | Should -Be '2'
        [MailboxTransfer.FxDiff]::TotalsText($sent) | Should -Not -Be ([MailboxTransfer.FxDiff]::TotalsText($got))
    }
    It 'every message the job sends carries FXDelProp for its recipients and its attachments (as an export does), also when it has none' {
        $pst = New-ImportPst 'delprop'
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'delprop.db')
        $run.Result.JobDone | Should -Be 9
        foreach ($it in @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' })) {
            $m = [MailboxTransfer.FxCodec]::Decode($it.Data).Message
            $m.DelPropRecipients | Should -Not -BeNullOrEmpty
            $m.DelPropAttachments | Should -Not -BeNullOrEmpty
            $m.Recipients[0].Properties[0].Id | Should -Be 0x3000
        }
    }
}
Describe 'the files of an import' {
    It 'takes the parts of a split PST in order (name.pst, name-0002.pst, ..., name-0010.pst), folder by folder' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'parts')
        foreach ($n in 'b.pst', 'a-0010.pst', 'a-0003.pst', 'a.pst', 'a-0002.pst') { Set-Content -LiteralPath (Join-Path $dir $n) -Value 'x' }
        $names = @([MailboxTransfer.PstImportFiles]::Resolve([string[]]@($dir.FullName)) | ForEach-Object { Split-Path $_ -Leaf })
        $names | Should -Be @('a.pst', 'a-0002.pst', 'a-0003.pst', 'a-0010.pst', 'b.pst')
    }
    It 'takes the other parts of a split PST with its first file, up to the first number that is missing (<Given>)' -ForEach @(
        @{ Given = 'a.pst'; Expected = 'a.pst', 'a-002.pst', 'a-003.pst'; All = 3 }
        @{ Given = 'A.PST'; Expected = 'A.PST', 'A-002.pst', 'A-003.pst'; All = 3 }
        @{ Given = 'a-002.pst'; Expected = @('a-002.pst'); All = 3 }
        @{ Given = 'a-005.pst'; Expected = @('a-005.pst'); All = 1 }
        @{ Given = 'b.pst'; Expected = @('b.pst'); All = 1 }
        @{ Given = 'c-002.pst'; Expected = @('c-002.pst'); All = 1 }
        @{ Given = 'd.pst'; Expected = 'd.pst', 'd-0002.pst', 'd-0003.pst'; All = 3 }
        @{ Given = 'mail-2019.pst'; Expected = @('mail-2019.pst'); All = 1 }
        @{ Given = 'a.bak'; Expected = @('a.bak'); All = 1 }
    ) {
        $dir = Join-Path $TestDrive ('whole-' + [guid]::NewGuid().ToString('N').Substring(0, 8)); $null = New-Item -ItemType Directory -Path $dir
        foreach ($n in 'a.pst', 'a-002.pst', 'a-003.pst', 'a-005.pst', 'a.bak', 'b.pst', 'c-002.pst', 'd.pst', 'd-0002.pst', 'd-0003.pst', 'mail.pst', 'mail-2019.pst') { Set-Content -LiteralPath (Join-Path $dir $n) -Value 'x' }
        $file = Join-Path $dir $Given
        @([MailboxTransfer.PstImportFiles]::Resolve([string[]]@($file), $true) | ForEach-Object { Split-Path $_ -Leaf }) | Should -Be $Expected
        @([MailboxTransfer.PstImportFiles]::Resolve([string[]]@($file)) | ForEach-Object { Split-Path $_ -Leaf }) | Should -Be @($Given)
        @([MailboxTransfer.PstImportFiles]::PartsOf($file)).Count | Should -Be $All
    }
    It 'takes a part once when it is named with the first file' {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'named-twice')
        foreach ($n in 'a.pst', 'a-002.pst') { Set-Content -LiteralPath (Join-Path $dir $n) -Value 'x' }
        @([MailboxTransfer.PstImportFiles]::Resolve([string[]]@((Join-Path $dir 'a.pst'), (Join-Path $dir 'a-002.pst')), $true) | ForEach-Object { Split-Path $_ -Leaf }) | Should -Be @('a.pst', 'a-002.pst')
    }
    It 'refuses a missing file and a folder without PST' {
        { [MailboxTransfer.PstImportFiles]::Resolve([string[]]@((Join-Path $TestDrive 'nope.pst'))) } | Should -Throw '*not found*'
        $empty = New-Item -ItemType Directory -Path (Join-Path $TestDrive 'emptydir')
        { [MailboxTransfer.PstImportFiles]::Resolve([string[]]@($empty.FullName)) } | Should -Throw '*No .pst file*'
    }
}

Describe 'the plan' {
    BeforeAll { $script:Pst = New-ImportPst 'plan' }
    It 'maps the folder tree below the target folder, with the container classes, the number and the size of the items, and the estimated duration' {
        $o = New-Options @($script:Pst)
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $null, $null, [Threading.CancellationToken]::None)
        $plan.Items | Should -Be 9
        $plan.Bytes | Should -BeGreaterThan 200000
        $plan.Blocked | Should -BeFalse
        $targets = @($plan.Folders | ForEach-Object TargetPath)
        $targets | Should -Contain 'Imported/old'
        $targets | Should -Contain 'Imported/old/Inbox'
        $targets | Should -Contain 'Imported/old/Inbox/Projects'
        $targets | Should -Contain 'Imported/old/Calendar'
        ($plan.Folders | Where-Object PstPath -EQ 'Calendar').ContainerClass | Should -Be 'IPF.Appointment'
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox/Projects').Items | Should -Be 2
        $plan.PathsToCreate[0] | Should -Be 'Imported'
        $plan.EstimatedSeconds | Should -BeGreaterThan 0
        $plan.EstimatedSeconds | Should -BeLessThan 1   # 230 KB at 1.3 GiB per hour: 0.6 s
        $big = [MailboxTransfer.PstImportPlanner]::Build((New-Options @($script:Pst)), $null, $null, [Threading.CancellationToken]::None)
        [math]::Abs($big.EstimatedSeconds - $big.Bytes / (1.3 * 1GB) * 3600) | Should -BeLessThan 1e-9
    }
    It 'recognises the well-known folders of the PST and, with MergeWellKnown, maps them to the folders of the mailbox' {
        $svc = New-TargetService
        $api = [MailboxTransfer.MailboxApi]::new((New-FakeClient -Service $svc))
        $tree = $api.GetFolderTree($script:Dst)
        $o = New-Options @($script:Pst); $o.MergeWellKnown = $true
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $tree, $null, [Threading.CancellationToken]::None)
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox').WellKnown | Should -Be 'inbox'
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox').TargetPath | Should -Be 'Inbox'
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox/Projects').TargetPath | Should -Be 'Inbox/Projects'
        ($plan.Folders | Where-Object PstPath -EQ 'Sent Items').TargetPath | Should -Be 'Sent Items'
        ($plan.Folders | Where-Object PstPath -EQ 'Calendar').TargetPath | Should -Be 'Calendar'
        ($plan.Folders | Where-Object PstPath -EQ 'Contacts').WellKnown | Should -Be 'contacts'
        ($plan.Folders | Where-Object PstPath -EQ 'Contacts').TargetPath | Should -Be 'Imported/old/Contacts'   # no Contacts folder in this mailbox: below the target folder
        $plain = [MailboxTransfer.PstImportPlanner]::Build((New-Options @($script:Pst)), $tree, $null, [Threading.CancellationToken]::None)
        ($plain.Folders | Where-Object PstPath -EQ 'Inbox').TargetPath | Should -Be 'Imported/old/Inbox'   # never the real Inbox by default
    }
    It 'applies the folder map (longest prefix) and the per-file subfolder' {
        $o = New-Options @($script:Pst)
        $o.FolderMap = [System.Collections.Generic.Dictionary[string, string]]::new()
        $o.FolderMap['Inbox'] = 'Mail'; $o.FolderMap['Inbox/Projects'] = 'Work'
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $null, $null, [Threading.CancellationToken]::None)
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox').TargetPath | Should -Be 'Imported/old/Mail'
        ($plan.Folders | Where-Object PstPath -EQ 'Inbox/Projects').TargetPath | Should -Be 'Imported/old/Work'
        $o2 = New-Options @($script:Pst); $o2.PerFileSubfolder = $true
        $plan2 = [MailboxTransfer.PstImportPlanner]::Build($o2, $null, $null, [Threading.CancellationToken]::None)
        ($plan2.Folders | Where-Object PstPath -EQ 'Sent Items').TargetPath | Should -Be 'Imported/old/Old archive/Sent Items'
    }
    It 'plans only the folders chosen, says which pattern matched nothing' {
        $o = New-Options @($script:Pst); $o.IncludeFolders.Add('Sent Items'); $o.IncludeFolders.Add('Calendar'); $o.IncludeFolders.Add('Nope*')
        $plan = [MailboxTransfer.PstImportPlanner]::Build($o, $null, $null, [Threading.CancellationToken]::None)
        $plan.Items | Should -Be 3
        @($plan.Folders | ForEach-Object PstPath | Sort-Object) | Should -Be @('Calendar', 'Sent Items')
        $plan.Notes -join ' ' | Should -BeLike "*-IncludeFolder 'Nope*' matches no folder*"
        $o2 = New-Options @($script:Pst); $o2.ExcludeFolders.Add('Inbox'); $o2.ExcludeFolders.Add('Calendar')
        $plan2 = [MailboxTransfer.PstImportPlanner]::Build($o2, $null, $null, [Threading.CancellationToken]::None)
        $plan2.Items | Should -Be 2   # Sent Items and Contacts
    }
    It 'says a damaged file is blocked, with the findings' {
        $bad = New-TestPst $TestDrive 'plan-bad' -Faults @('dangling-nid')
        $plan = [MailboxTransfer.PstImportPlanner]::Build((New-Options @($bad)), $null, $null, [Threading.CancellationToken]::None)
        $plan.Blocked | Should -BeTrue
        $plan.Sources[0].CheckErrors | Should -BeGreaterThan 0
        $plan.Notes -join ' ' | Should -BeLike '*damaged*'
        $plan.Items | Should -Be 0
    }
}

Describe 'the import job' {
    It 'recreates the folder tree with the container classes and imports every message with its recipients, attachments and embedded message' {
        $pst = New-ImportPst 'basic'
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'basic.db')
        $run.Error | Should -BeNullOrEmpty
        $r = $run.Result
        $r.JobComplete | Should -BeTrue
        $r.JobDone | Should -Be 9
        $r.ExitCode | Should -Be 0
        $r.Done | Should -Be 9
        $names = @($svc.FoldersOf($script:Dst) | ForEach-Object Name)
        foreach ($n in 'Imported', 'old', 'Inbox', 'Projects', 'Sent Items', 'Calendar', 'Contacts') { $names | Should -Contain $n }
        $root = Get-FolderIdByName $svc 'old'
        $inbox = Get-FolderIdByName $svc 'Inbox' $root
        (Get-FolderIdByName $svc 'Calendar' $root | ForEach-Object { ($svc.FoldersOf($script:Dst) | Where-Object Id -EQ $_).Type }) | Should -Be 'IPF.Appointment'
        (($svc.FoldersOf($script:Dst) | Where-Object { $_.Name -eq 'Contacts' -and $_.ParentId -eq $root }).Type) | Should -Be 'IPF.Contact'
        Get-Subjects $svc $inbox | Should -Be @('in 1', 'in 2 with attachment', 'in 3 with embedded')
        # the real Inbox of the mailbox was not touched
        @($svc.ItemsOf($script:Dst, 'F-INBOX')).Count | Should -Be 0
        # the stream received: envelope, recipients, attachments with their bytes, embedded message
        $att = $svc.ItemsOf($script:Dst, $inbox) | Where-Object { [MailboxTransfer.FxCodec]::Decode($_.Data).Message.GetString(0x0037) -eq 'in 2 with attachment' }
        $doc = [MailboxTransfer.FxCodec]::Decode($att.Data)
        $doc.Envelope | Should -Not -BeNullOrEmpty
        $doc.Message.Recipients.Count | Should -Be 1
        $doc.Message.Attachments[0].Properties.Where({ $_.Id -eq 0x3701 })[0].RawLength | Should -Be 200000
        $emb = $svc.ItemsOf($script:Dst, $inbox) | Where-Object { [MailboxTransfer.FxCodec]::Decode($_.Data).Message.GetString(0x0037) -eq 'in 3 with embedded' }
        [MailboxTransfer.FxCodec]::Decode($emb.Data).Message.Attachments[0].Embedded.GetString(0x0037) | Should -Be 'Inner'
        $svc.RequestsOf('/importItem?') | Should -Be 9
    }
    It 'resumes: a second run with the same job creates nothing again, and a new part of the same set is the only thing imported' {
        $pst = New-ImportPst 'resume'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'resume.db'
        $first = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $first.Result.JobDone | Should -Be 9
        $again = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $again.Result.Done | Should -Be 0
        $again.Result.JobComplete | Should -BeTrue
        $again.Result.JobTotal | Should -Be 9
        $svc.RequestsOf('/importItem?') | Should -Be 9
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
        # another file in the same job: only its messages are added
        $pst2 = Join-Path $TestDrive 'resume2.pst'
        $w = [MailboxTransfer.PstWriter]::Create($pst2, 'Second'); $f = $w.CreateFolder($null, 'Inbox', 'IPF.Note'); [void]$w.AddMessage($f, (New-PstMsg 'later')); $w.Close()
        $more = Invoke-PstJob -Service $svc -Options (New-Options @($pst, $pst2)) -Journal $journal
        $more.Result.Done | Should -Be 1
        $more.Result.JobTotal | Should -Be 10
        $svc.RequestsOf('/importItem?') | Should -Be 10
    }
    It 'waits when the mailbox is full (<Status> <Code>), refuses nothing and sends the rest once there is room' -ForEach @(
        @{ Status = 403; Code = 'ErrorQuotaExceeded' }, @{ Status = 400; Code = 'ErrorQuotaExceeded' }, @{ Status = 413; Code = 'QuotaExceeded' }, @{ Status = 500; Code = '' }, @{ Status = 507; Code = 'InsufficientStorage' }) {
        $pst = New-ImportPst "full$Status"; $svc = New-TargetService
        $svc.FullStatus = $Status; $svc.FullCode = $Code; $svc.Quota = 220000
        $journal = Join-Path $TestDrive "full$Status.db"
        $o = New-Options @($pst)
        $first = Invoke-PstJob $svc $o $journal
        $first.Error | Should -BeNullOrEmpty
        $first.Job.Paused | Should -Be 'mailbox-full'
        $first.Result.Completed | Should -BeFalse
        $first.Result.ExitCode | Should -Be 2
        $first.Result.JobDone | Should -BeGreaterThan 0
        $first.Result.JobPending | Should -Be (9 - $first.Result.JobDone)
        $j = [MailboxTransfer.PstImportJournal]::new($journal)
        try { @($j.GetItems(1, 'Pending') | Where-Object { $_.Attempts }).Count | Should -Be 0 } finally { $j.Dispose() }
        $again = Invoke-PstJob $svc $o $journal
        $again.Job.Paused | Should -Be 'mailbox-full'
        $svc.Quota = $null
        $last = Invoke-PstJob $svc $o $journal
        $last.Job.Paused | Should -BeNullOrEmpty
        $last.Result.JobClean | Should -BeTrue
        $svc.ItemsOf($script:Dst).Count | Should -Be 9
    }
    It 'waits when the mailbox is full before the first folder is created' {
        $pst = New-ImportPst 'full-start'; $svc = New-TargetService; $svc.Quota = 0
        $journal = Join-Path $TestDrive 'full-start.db'
        $first = Invoke-PstJob $svc (New-Options $pst) $journal
        $first.Error | Should -BeNullOrEmpty
        $first.Job.Paused | Should -Be 'mailbox-full'
        $first.Result.ExitCode | Should -Be 2
        $svc.RequestsOf('POST') | Should -Be 1
        $svc.Quota = $null
        (Invoke-PstJob $svc (New-Options $pst) $journal).Result.JobClean | Should -BeTrue
        $svc.ItemsOf($script:Dst).Count | Should -Be 9
    }
    It 'stops at the size limit of an archive, Recoverable Items counted, and goes on when Exchange has made room' {
        $pst = New-ImportPst 'limit'; $svc = New-TargetService
        $null = $svc.Archives.Add($script:Dst)
        $ri = $svc.AddFolder($script:Dst, 'F-RI', 'Recoverable Items'); $ri.Hidden = $true; $ri.WellKnown = 'archiverecoverableitemsroot'
        $del = $svc.AddFolder($script:Dst, 'F-DEL', 'Deletions', 'F-RI'); $del.Hidden = $true
        $null = $svc.AddItem($script:Dst, 'F-DEL', 'OLD1', [byte[]]::new(300000)); $null = $svc.AddItem($script:Dst, 'F-INBOX', 'OLD2', [byte[]]::new(400000))
        $journal = Join-Path $TestDrive 'limit.db'
        $o = New-Options $pst; $o.StopAtBytes = 900000
        $smallest = [MailboxTransfer.MailboxRoom]::SmallestImport
        [MailboxTransfer.MailboxRoom]::SmallestImport = 1
        try {
            $first = Invoke-PstJob $svc $o $journal
            $first.Error | Should -BeNullOrEmpty
            $first.Job.Paused | Should -Be 'archive-limit'
            $first.Result.JobDone | Should -BeGreaterThan 0
            $first.Result.JobPending | Should -BeGreaterThan 0
            $first.Result.ExitCode | Should -Be 2
            $sent = $svc.RequestsOf('/importItem')
            $again = Invoke-PstJob $svc $o $journal
            $again.Job.Paused | Should -Be 'archive-limit'
            $svc.RequestsOf('/importItem') | Should -Be $sent
            $svc.ChangeItem($script:Dst, 'OLD2', [byte[]]::new(10), 'ck2')
            $last = Invoke-PstJob $svc $o $journal
            $last.Job.Paused | Should -BeNullOrEmpty
            $last.Result.JobClean | Should -BeTrue
            $svc.ItemsOf($script:Dst).Count | Should -Be 11
        } finally { [MailboxTransfer.MailboxRoom]::SmallestImport = $smallest }
    }
    It 'follows a folder that lives in an auxiliary archive (<Status>), remembers it for the next run, and looks for a lost item there' -ForEach @(@{ Status = 409 }, @{ Status = 308 }) {
        $pst = New-ImportPst "aux$Status"
        $svc = New-TargetService
        $null = $svc.AddMailbox($script:Aux)
        $svc.ImportMoved308 = $Status -eq 308
        $journal = Join-Path $TestDrive "aux$Status.db"
        $o = New-Options @($pst) ''
        $o.MergeWellKnown = $true; $o.IncludeFolders.Add('Inbox'); $o.ExcludeFolders.Add('Inbox/*'); $o.Concurrency = 1
        $svc.MovedFolderToMailbox['F-INBOX'] = $script:Aux
        # the auxiliary archive lists the folder under another id
        $f = $svc.AddFolder($script:Aux, 'X-INBOX', 'Inbox'); $f.WellKnown = 'inbox'
        foreach ($status in 0, 0, 0, 504) { $svc.ImportFailures.Enqueue($status) }
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $first.Error | Should -BeNullOrEmpty
        $first.Result.JobDone | Should -Be 3 -Because ($first.Messages -join ' | ')
        $first.Result.JobRefused | Should -Be 0
        $svc.ItemsOf($script:Aux, 'X-INBOX').Count | Should -Be 3
        $svc.ItemsOf($script:Dst).Count | Should -Be 0
        ($first.Messages | Where-Object { $_ -like "the folder lives in the auxiliary archive $($script:Aux)*" }).Count | Should -Be 1
        $pst2 = Join-Path $TestDrive "aux$Status-0002.pst"
        $w = [MailboxTransfer.PstWriter]::Create($pst2, 'Second'); $i = $w.CreateFolder($null, 'Inbox', 'IPF.Note'); [void]$w.AddMessage($i, (New-PstMsg 'later')); $w.Close()
        $o.PstPaths.Add($pst2)
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.Done | Should -Be 1
        $svc.ItemsOf($script:Aux, 'X-INBOX').Count | Should -Be 4
        ($again.Messages | Where-Object { $_ -like 'routes: 1 folder(s)*' }).Count | Should -Be 1
        ($again.Messages | Where-Object { $_ -like 'the folder lives in the auxiliary archive*' }).Count | Should -Be 0
    }
    It 'imports the parts of a split PST in order as one tree (<Given>)' -ForEach @(@{ Given = 'the folder' }, @{ Given = 'the first file' }) {
        $dir = New-Item -ItemType Directory -Path (Join-Path $TestDrive ('split-' + ($Given -replace ' ', '-')))
        $w = [MailboxTransfer.PstSplitWriter]::new((Join-Path $dir 'big.pst'), 'Big', 120000)
        foreach ($i in 1..8) { [void]$w.AddMessage('Inbox', 'IPF.Note', (New-PstMsg "msg $i" -AttachBytes 60000)) }
        $w.Close()
        $w.Files.Count | Should -BeGreaterThan 1
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($(if ($Given -eq 'the folder') { $dir.FullName } else { Join-Path $dir 'big.pst' }))) -Journal (Join-Path $dir 'split.db')
        $run.Result.JobComplete | Should -BeTrue
        $run.Result.JobDone | Should -Be 8
        $inbox = Get-FolderIdByName $svc 'Inbox' (Get-FolderIdByName $svc 'old')
        @($svc.FoldersOf($script:Dst) | Where-Object { $_.Name -eq 'Inbox' -and $_.ParentId -ne 'ROOT' }).Count | Should -Be 1   # one Inbox for all the parts
        (Get-Subjects $svc $inbox).Count | Should -Be 8
        $run.Result.Sources.Count | Should -Be $w.Files.Count
    }
    It 'obeys a 429 (Retry-After) and still imports every item once' {
        $pst = New-ImportPst 'throttle'
        $svc = New-TargetService
        $svc.Throttle(2, 0.1, '/importItem')
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'throttle.db')
        $run.Result.JobComplete | Should -BeTrue
        $svc.Throttled | Should -Be 2
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'reports an item the service refuses (400) with the reason, goes on with the others; the job is complete (nothing to run again) and exits 1' {
        $pst = New-ImportPst 'refuse'
        $svc = New-TargetService
        $svc.ImportFailures.Enqueue(400)
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'refuse.db')
        $r = $run.Result
        $r.Done | Should -Be 8
        $r.Refused | Should -Be 1
        $r.JobRefused | Should -Be 1
        $r.JobComplete | Should -BeTrue      # every row is Done or Refused for good: running again changes nothing
        $r.JobClean | Should -BeFalse
        $r.ExitCode | Should -Be 1
        $r.JobSummary() | Should -BeLike '*complete, 1 item(s) refused for good*'
        $r.NotImported.Count | Should -Be 1
        $r.NotImported[0].State | Should -Be 'Refused'
        $r.NotImported[0].Reason | Should -BeLike 'refused by the service*'
        $r.NotImported[0].Subject | Should -Not -BeNullOrEmpty
        $r.NotImported[0].Folder | Should -Not -BeNullOrEmpty
        # a Refused item is not sent again by the next run
        $again = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'refuse.db')
        $again.Result.Done | Should -Be 0
        $svc.RequestsOf('/importItem?') | Should -Be 9
    }
    It 'tries a Failed item (refused with nothing created: 404) again in the next run' {
        $pst = New-ImportPst 'failed'
        $svc = New-TargetService
        $svc.ImportFailures.Enqueue(404)
        $journal = Join-Path $TestDrive 'failed.db'
        $first = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $first.Result.JobFailed | Should -Be 1
        $first.Result.ExitCode | Should -Be 2
        $second = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $second.Result.JobComplete | Should -BeTrue
        $second.Result.Done | Should -Be 1
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'refuses for good an item that failed with nothing created on every attempt allowed (-MaxAttempts): the job is complete, exit 1' {
        $pst = New-ImportPst 'giveup'
        $svc = New-TargetService
        $svc.ImportFailures.Enqueue(404)
        $o = New-Options @($pst); $o.MaxAttempts = 1
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'giveup.db')
        $r = $run.Result
        $r.JobRefused | Should -Be 1
        $r.JobFailed | Should -Be 0
        $r.JobComplete | Should -BeTrue
        $r.ExitCode | Should -Be 1
        $r.NotImported[0].State | Should -Be 'Refused'
        $r.NotImported[0].Reason | Should -BeLike 'gave up after 1 attempt(s), nothing was created*'
        # with two attempts allowed the first failure is Failed (exit 2) and the second one is final
        $journal = Join-Path $TestDrive 'giveup2.db'
        $svc2 = New-TargetService; $svc2.ImportFailures.Enqueue(404)
        $o2 = New-Options @($pst); $o2.MaxAttempts = 2
        $first = Invoke-PstJob -Service $svc2 -Options $o2 -Journal $journal
        $first.Result.JobFailed | Should -Be 1
        $first.Result.ExitCode | Should -Be 2
        $svc2.ImportFailures.Enqueue(404)
        $second = Invoke-PstJob -Service $svc2 -Options $o2 -Journal $journal
        $second.Result.JobRefused | Should -Be 1
        $second.Result.ExitCode | Should -Be 1
    }
    It 'a folder of the target that cannot be created leaves its items as Failed rows (job not complete, exit 2), and the next run imports them once the folder exists' {
        $pst = New-ImportPst 'nofolder'
        $svc = New-TargetService
        $svc.RefuseFolderNames.Add('Sent Items'); $svc.RefuseFolderStatus = 400
        $journal = Join-Path $TestDrive 'nofolder.db'
        $first = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $r = $first.Result
        $r.JobDone | Should -Be 8
        $r.JobFailed | Should -Be 1
        $r.JobTotal | Should -Be 9
        $r.JobComplete | Should -BeFalse
        $r.ExitCode | Should -Be 2
        ($r.Problems -join ' ') | Should -BeLike "*could not be created*"
        $r.NotImported[0].Reason | Should -BeLike "*could not be created*"
        $svc.RefuseFolderNames.Clear()
        $second = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $second.Result.Done | Should -Be 1
        $second.Result.JobComplete | Should -BeTrue
        $second.Result.ExitCode | Should -Be 0
        $sent = Get-FolderIdByName $svc 'Sent Items' (Get-FolderIdByName $svc 'old')
        Get-Subjects $svc $sent | Should -Be @('sent 1')
    }
    It 'refuses to resume a job with other target options (target folder, folder map, well-known folders): the rest would go to other folders' {
        $pst = New-ImportPst 'options'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'options.db'
        $first = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $first.Result.JobComplete | Should -BeTrue
        $other = Invoke-PstJob -Service $svc -Options (New-Options @($pst) 'Elsewhere') -Journal $journal
        $other.Error.Message | Should -BeLike "*other target options*Give the same options, or another -JobName*"
        $merge = New-Options @($pst); $merge.MergeWellKnown = $true
        (Invoke-PstJob -Service $svc -Options $merge -Journal $journal).Error.Message | Should -BeLike '*other target options*'
        $map = New-Options @($pst); $map.FolderMap = [System.Collections.Generic.Dictionary[string, string]]::new(); $map.FolderMap['Inbox'] = 'Mail'
        (Invoke-PstJob -Service $svc -Options $map -Journal $journal).Error.Message | Should -BeLike '*other target options*'
        # the same options resume; choosing other folders of the same PST is allowed
        $same = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $same.Error | Should -BeNullOrEmpty
        $same.Result.JobComplete | Should -BeTrue
        $svc.RequestsOf('/importItem?') | Should -Be 9
    }
    It 'a 2xx answer of importItem that cannot be read leaves the item Unknown and never sends it again; an empty answer is a Done item without id' {
        $pst = New-ImportPst 'answer'
        $svc = New-TargetService
        $svc.ImportAnswers.Enqueue('garbage')
        $o = New-Options @($pst); $o.Concurrency = 1; $o.AutoReconcile = $false
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'answer.db')
        $r = $run.Result
        $r.JobUnknown | Should -Be 1
        $r.JobFailed | Should -Be 0
        $r.JobDone | Should -Be 8
        $r.ExitCode | Should -Be 3
        $r.NotImported[0].State | Should -Be 'Unknown'
        $r.NotImported[0].Reason | Should -BeLike '*answer*'
        $svc.RequestsOf('/importItem?') | Should -Be 9      # the item that was created is not sent again
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
        $svc2 = New-TargetService
        $svc2.ImportAnswers.Enqueue('')
        $o2 = New-Options @($pst); $o2.Concurrency = 1
        $run2 = Invoke-PstJob -Service $svc2 -Options $o2 -Journal (Join-Path $TestDrive 'answer2.db')
        $run2.Result.JobDone | Should -Be 9
        $run2.Result.ExitCode | Should -Be 0
        $svc2.RequestsOf('/importItem?') | Should -Be 9
    }
    It 'imports only the folders chosen (-IncludeFolder / -ExcludeFolder), creates the folders above them, and stops when none is chosen' {
        $pst = New-ImportPst 'choice'
        $svc = New-TargetService
        $o = New-Options @($pst); $o.IncludeFolders.Add('Inbox'); $o.ExcludeFolders.Add('Inbox/Projects')
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'choice.db')
        $run.Result.JobTotal | Should -Be 3
        $run.Result.JobComplete | Should -BeTrue
        $root = Get-FolderIdByName $svc 'old'
        Get-Subjects $svc (Get-FolderIdByName $svc 'Inbox' $root) | Should -Be @('in 1', 'in 2 with attachment', 'in 3 with embedded')
        @($svc.FoldersOf($script:Dst) | Where-Object Name -EQ 'Projects').Count | Should -Be 0
        @($svc.FoldersOf($script:Dst) | Where-Object Name -EQ 'Sent Items' | Where-Object ParentId -EQ $root).Count | Should -Be 0
        # a subfolder alone: its parent is created (empty) because the tree needs it
        $svc2 = New-TargetService
        $o2 = New-Options @($pst); $o2.IncludeFolders.Add('Inbox/Projects')
        $run2 = Invoke-PstJob -Service $svc2 -Options $o2 -Journal (Join-Path $TestDrive 'choice2.db')
        $run2.Result.JobTotal | Should -Be 2
        @($svc2.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 2
        $inbox2 = Get-FolderIdByName $svc2 'Inbox' (Get-FolderIdByName $svc2 'old')
        @($svc2.ItemsOf($script:Dst, $inbox2)).Count | Should -Be 0
        # nothing matches: the job stops before it creates anything
        $svc3 = New-TargetService
        $o3 = New-Options @($pst); $o3.IncludeFolders.Add('Inbx')
        $run3 = Invoke-PstJob -Service $svc3 -Options $o3 -Journal (Join-Path $TestDrive 'choice3.db')
        $run3.Error.Message | Should -BeLike '*No folder of the PST file(s) is chosen*'
        @($svc3.FoldersOf($script:Dst) | Where-Object Name -EQ 'Imported').Count | Should -Be 0
    }
    It 'reconciles an item whose answer was lost: found created (no duplicate)' {
        $pst = New-ImportPst 'lost-created'
        $svc = New-TargetService
        $svc.UploadDrops.Enqueue(-1); $svc.CreateOnLostAnswer = $true
        $o = New-Options @($pst); $o.Concurrency = 1
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'lost-created.db')
        $r = $run.Result
        $r.ReconciledCreated | Should -Be 1
        $r.JobComplete | Should -BeTrue
        $r.JobDone | Should -Be 9
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
        $svc.RequestsOf('/importItem?') | Should -Be 8   # the lost one (not logged: the connection dropped) was not sent again
    }
    It 'reconciles an item whose answer was lost: not created, so it is sent again' {
        $pst = New-ImportPst 'lost-absent'
        $svc = New-TargetService
        $svc.UploadDrops.Enqueue(-1)
        $o = New-Options @($pst); $o.Concurrency = 1
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'lost-absent.db')
        $r = $run.Result
        $r.ReconciledReimported | Should -Be 1
        $r.JobComplete | Should -BeTrue
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'leaves an Unknown item Unknown (exit 3) without automatic reconciliation, and settles it at the next run' {
        $pst = New-ImportPst 'unknown'
        $svc = New-TargetService
        $svc.UploadDrops.Enqueue(-1); $svc.CreateOnLostAnswer = $true
        $o = New-Options @($pst); $o.Concurrency = 1; $o.AutoReconcile = $false
        $journal = Join-Path $TestDrive 'unknown.db'
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $first.Result.JobUnknown | Should -Be 1
        $first.Result.ExitCode | Should -Be 3
        $first.Result.NotImported[0].State | Should -Be 'Unknown'
        $o2 = New-Options @($pst); $o2.Concurrency = 1
        $second = Invoke-PstJob -Service $svc -Options $o2 -Journal $journal
        $second.Result.JobComplete | Should -BeTrue
        $second.Result.ReconciledCreated | Should -Be 1
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'imports a PST of 1.0.x as before: the French name of its auxiliary archive folder is only a folder name, created once with its content' {
        $name = [string]::Format([MailboxTransfer.PstExportOptions]::LegacyAuxArchiveNameFormat, 1, 'bbbbbbbb')
        $pst = Join-Path $TestDrive 'oldaux.pst'
        $w = [MailboxTransfer.PstWriter]::Create($pst, 'MailboxTransfer u@contoso.test')
        $top = $w.CreateFolder($null, $name, 'IPF.Note'); $aux = $w.CreateFolder($top, 'Aux only', 'IPF.Note')
        [void]$w.AddMessage($aux, (New-PstMsg 'aux 1')); [void]$w.AddMessage($aux, (New-PstMsg 'aux 2'))
        $w.Close()
        $plan = [MailboxTransfer.PstImportPlanner]::Build((New-Options @($pst)), $null, $null, [Threading.CancellationToken]::None)
        $plan.Items | Should -Be 2
        @($plan.Folders | ForEach-Object TargetPath) | Should -Contain "Imported/old/$name/Aux only"
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal (Join-Path $TestDrive 'oldaux.db')
        $run.Error | Should -BeNullOrEmpty
        $run.Result.JobComplete | Should -BeTrue
        $run.Result.JobDone | Should -Be 2
        @($svc.FoldersOf($script:Dst) | Where-Object Name -EQ $name).Count | Should -Be 1
        Get-Subjects $svc (Get-FolderIdByName $svc 'Aux only') | Should -Be @('aux 1', 'aux 2')
    }
    It 'stops on Cancel and resumes later without duplicates' {
        $pst = New-ImportPst 'cancel'
        $svc = New-TargetService
        $svc.LatencyMs = 250
        $o = New-Options @($pst); $o.Concurrency = 1
        $journal = Join-Path $TestDrive 'cancel.db'
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal -CancelAfterMs 1200
        $first.Result.Completed | Should -BeFalse
        $first.Result.JobDone | Should -BeLessThan 9
        # the request in flight went on to its answer: nothing is left in doubt
        $first.Result.JobUnknown | Should -Be 0
        $first.Result.JobDone | Should -Be $svc.RequestsOf('/importItem?')
        $svc.LatencyMs = 5
        $second = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $second.Result.JobComplete | Should -BeTrue
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'a stop during a long wait asked by the service ends the wait: the item was not created, it is sent by the next run' {
        $pst = New-ImportPst 'cancel-wait'
        $svc = New-TargetService
        $svc.Throttle(1, 300, '/importItem?')
        $o = New-Options @($pst); $o.Concurrency = 1
        $journal = Join-Path $TestDrive 'cancel-wait.db'
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal -CancelAfterMs 2500 -DelayScale 1
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 30
        $svc.RequestsOf('/importItem?') | Should -Be 1
        $first.Result.JobUnknown | Should -Be 0
        $first.Result.JobPending | Should -Be 9
        $second = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $second.Result.JobComplete | Should -BeTrue
        @($svc.ItemsOf($script:Dst) | Where-Object { $_.FolderId -ne 'F-INBOX' }).Count | Should -Be 9
    }
    It 'refuses a damaged file: nothing is imported and the error says what the checker found' {
        $bad = New-TestPst $TestDrive 'job-bad' -Faults @('dangling-nid')
        $svc = New-TargetService
        $run = Invoke-PstJob -Service $svc -Options (New-Options @($bad)) -Journal (Join-Path $TestDrive 'bad.db')
        $run.Error | Should -Not -BeNullOrEmpty
        $run.Error.Message | Should -BeLike '*damaged*'
        $run.Error.Message | Should -BeLike '*without -NoRepair*'
        $run.Result.JobComplete | Should -BeFalse
        @($svc.ItemsOf($script:Dst)).Count | Should -Be 0
        $svc.RequestsOf('/importItem?') | Should -Be 0
        (Get-Item -LiteralPath $bad).Length | Should -BeGreaterThan 0
    }
    It 'with Repair, repairs into a temporary copy, leaves the file alone, imports the copy and reports it' {
        $bad = New-TestPst $TestDrive 'job-repair' -Faults @('dangling-nid')
        $hashBefore = (Get-FileHash -LiteralPath $bad).Hash
        $svc = New-TargetService
        $o = New-Options @($bad); $o.Repair = $true
        $journal = Join-Path $TestDrive 'repair.db'
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Error | Should -BeNullOrEmpty
        $run.Result.Sources[0].Repaired | Should -BeTrue
        $run.Result.Sources[0].WorkPath | Should -BeLike '*.repaired.pst'
        (Test-Path -LiteralPath $run.Result.Sources[0].WorkPath) | Should -BeFalse   # deleted: every item is settled
        $run.Result.Sources[0].Note | Should -BeLike '*repaired*'
        (Get-FileHash -LiteralPath $bad).Hash | Should -Be $hashBefore
        $run.Result.JobComplete | Should -BeTrue
        $run.Result.JobDone | Should -Be 56
        # the file is finished: the next run does not repair it again, and nothing is imported twice
        $again = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $again.Result.Done | Should -Be 0
        $again.Result.JobTotal | Should -Be 56
        $svc.RequestsOf('/importItem?') | Should -Be 56
    }
    It 'reports an item that cannot be read from the PST and imports the others (check skipped)' {
        $good = New-TestPst $TestDrive 'job-readgood'
        $bad = New-DamagedPst $good $TestDrive 'flip-message'
        $svc = New-TargetService
        $o = New-Options @($bad); $o.Check = $false
        $run = Invoke-PstJob -Service $svc -Options $o -Journal (Join-Path $TestDrive 'unreadable.db')
        $r = $run.Result
        $r.Refused | Should -BeGreaterOrEqual 1
        $r.Done | Should -BeGreaterThan 40
        $r.NotImported[0].State | Should -Be 'Refused'
        $r.NotImported[0].Reason | Should -BeLike 'cannot be read from the PST*'
        $r.ExitCode | Should -Be 1   # finished, the unreadable items are refused for good
    }
    It 'refuses a job whose name belongs to another mailbox' {
        $pst = New-ImportPst 'othertarget'
        $svc = New-TargetService
        $other = "MBX:aaaaaaaa-0000-0000-0000-00000000000a@$($script:Tenant)"
        $null = $svc.AddMailbox($other)
        $journal = Join-Path $TestDrive 'other.db'
        $null = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal
        $o = New-Options @($pst); $o.TargetMailboxId = $other
        $run = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $run.Error.Message | Should -BeLike '*targets another mailbox*'
    }
}

Describe 'PST import: nothing the operator types is case sensitive' {
    BeforeAll {
        function Invoke-JournalSql([string]$Path, [string[]]$Sql) {
            $c = [Microsoft.Data.Sqlite.SqliteConnection]::new("Data Source=$Path;Pooling=False"); $c.Open()
            try { foreach ($s in $Sql) { $cmd = $c.CreateCommand(); $cmd.CommandText = $s; [void]$cmd.ExecuteNonQuery() } } finally { $c.Dispose() }
        }
        function Get-JobRows([string]$Path) {
            $c = [Microsoft.Data.Sqlite.SqliteConnection]::new("Data Source=$Path;Pooling=False;Mode=ReadOnly"); $c.Open()
            try { $cmd = $c.CreateCommand(); $cmd.CommandText = 'SELECT jobId, name FROM job ORDER BY jobId'; $r = $cmd.ExecuteReader(); $rows = @(); while ($r.Read()) { $rows += "$($r.GetInt64(0)):$($r.GetString(1))" }; $r.Dispose(); $rows } finally { $c.Dispose() }
        }
        # the name column of a journal whose job names are case sensitive
        $script:OldJobTable = @(
            'CREATE TABLE job_old(jobId INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL, targetMailbox TEXT NOT NULL, targetRoot TEXT, createdUtc TEXT NOT NULL, options TEXT)',
            'INSERT INTO job_old SELECT jobId, name, targetMailbox, targetRoot, createdUtc, options FROM job',
            'DROP TABLE job', 'ALTER TABLE job_old RENAME TO job')
    }
    It 'a job name in another case resumes the same job: nothing is imported twice' {
        $pst = New-ImportPst 'casejob'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'casejob.db'
        $o = New-Options @($pst); $o.JobName = 'PstImport'
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $first.Result.JobDone | Should -Be 9
        $o2 = New-Options @($pst); $o2.JobName = 'pstimport'
        $again = Invoke-PstJob -Service $svc -Options $o2 -Journal $journal
        $again.Error | Should -BeNullOrEmpty
        $again.Result.JobId | Should -Be $first.Result.JobId
        $again.Result.Done | Should -Be 0
        $again.Result.JobTotal | Should -Be 9
        $svc.RequestsOf('/importItem?') | Should -Be 9
        @(Get-JobRows $journal).Count | Should -Be 1
    }
    It 'a journal created with a case-sensitive name column is found too, and a name held twice in two spellings picks the most recent job without failing' {
        $pst = New-ImportPst 'caseold'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'caseold.db'
        $o = New-Options @($pst); $o.JobName = 'Migr1'
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        Invoke-JournalSql $journal $script:OldJobTable
        $o2 = New-Options @($pst); $o2.JobName = 'migr1'
        $again = Invoke-PstJob -Service $svc -Options $o2 -Journal $journal
        $again.Error | Should -BeNullOrEmpty
        $again.Result.JobId | Should -Be $first.Result.JobId
        $again.Result.Done | Should -Be 0
        $svc.RequestsOf('/importItem?') | Should -Be 9
        # the old column accepts a second job that differs only by case: the most recent one is the job of that name
        Invoke-JournalSql $journal @("INSERT INTO job(name, targetMailbox, targetRoot, createdUtc, options) SELECT 'MIGR1', targetMailbox, targetRoot, createdUtc, options FROM job WHERE jobId=$($first.Result.JobId)")
        $j = [MailboxTransfer.PstImportJournal]::new($journal)
        try { $j.FindJob('Migr1') | Should -Be ($first.Result.JobId + 1); $j.FindJob('migr1') | Should -Be ($first.Result.JobId + 1); $j.FindJob('other') | Should -Be 0 } finally { $j.Dispose() }
    }
    It 'a new journal does not accept two names that differ by case' {
        $journal = Join-Path $TestDrive 'casenew.db'
        $j = [MailboxTransfer.PstImportJournal]::new($journal)
        try {
            $a = $j.CreateJob('Archive', $script:Dst, 'x')
            { [void]$j.CreateJob('ARCHIVE', $script:Dst, 'x') } | Should -Throw
            $j.FindJob('aRCHIVE') | Should -Be $a
        } finally { $j.Dispose() }
    }
    It 'the target folder and the folder map resume in another case, and the target mailbox id in another case is the same mailbox' {
        $pst = New-ImportPst 'casefolder'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'casefolder.db'
        $o = New-Options @($pst) 'Imported/Old'
        $o.FolderMap = [System.Collections.Generic.Dictionary[string, string]]::new(); $o.FolderMap['Inbox'] = 'Mail/Received'
        $first = Invoke-PstJob -Service $svc -Options $o -Journal $journal
        $first.Result.JobDone | Should -Be 9
        $folders = @($svc.FoldersOf($script:Dst)).Count
        $o2 = New-Options @($pst) 'imported/OLD'
        $o2.FolderMap = [System.Collections.Generic.Dictionary[string, string]]::new(); $o2.FolderMap['INBOX'] = 'mail/received'
        $o2.TargetMailboxId = $script:Dst.Replace('MBX:', 'mbx:')
        $again = Invoke-PstJob -Service $svc -Options $o2 -Journal $journal
        $again.Error | Should -BeNullOrEmpty
        $again.Result.Done | Should -Be 0
        $again.Result.JobComplete | Should -BeTrue
        $svc.RequestsOf('/importItem?') | Should -Be 9
        @($svc.FoldersOf($script:Dst)).Count | Should -Be $folders -Because 'no second tree below another spelling of the same folder'
        # another folder is still another folder
        (Invoke-PstJob -Service $svc -Options (New-Options @($pst) 'Imported/Else') -Journal $journal).Error.Message | Should -BeLike '*other target options*'
    }
    It 'the options of a journal that holds the folder as it was typed are compared without case' {
        $pst = New-ImportPst 'caseopts'
        $svc = New-TargetService
        $journal = Join-Path $TestDrive 'caseopts.db'
        $first = Invoke-PstJob -Service $svc -Options (New-Options @($pst) 'Imported/old') -Journal $journal
        Invoke-JournalSql $journal @("UPDATE job SET options='targetFolder=IMPORTED/OLD; mergeWellKnown=False; perFileSubfolder=False; folderMap='")
        $again = Invoke-PstJob -Service $svc -Options (New-Options @($pst) 'imported/old') -Journal $journal
        $again.Error | Should -BeNullOrEmpty
        $again.Result.Done | Should -Be 0
    }
    It 'recognises the file of an earlier run whatever the case of its path, and says it changed' {
        $journal = Join-Path $TestDrive 'casepath.db'
        $j = [MailboxTransfer.PstImportJournal]::new($journal)
        try {
            $id = $j.CreateJob('paths', $script:Dst, 'x')
            $j.SavePst($id, [MailboxTransfer.PstImportSource]@{ PstId = 'a.pst|10|aaaaaaaaaaaaaaaa'; SourcePath = 'C:\X\a.pst' })
            $j.OtherPstIdForPath($id, 'c:\x\A.PST', 'a.pst|11|bbbbbbbbbbbbbbbb') | Should -Be 'a.pst|10|aaaaaaaaaaaaaaaa'
            $j.OtherPstIdForPath($id, 'c:\x\A.PST', 'a.pst|10|aaaaaaaaaaaaaaaa') | Should -BeNullOrEmpty -Because 'it is the same file'
            $j.OtherPstIdForPath($id, 'c:\x\b.pst', 'b.pst|1|cccccccccccccccc') | Should -BeNullOrEmpty
        } finally { $j.Dispose() }
        # a run that finds the file changed and spelled in another case
        $pst = Join-Path $TestDrive 'CaseChanged\Old.pst'
        $null = New-Item -ItemType Directory -Force -Path (Split-Path $pst)
        $w = [MailboxTransfer.PstWriter]::Create($pst, 'one'); $f = $w.CreateFolder($null, 'Inbox', 'IPF.Note'); [void]$w.AddMessage($f, (New-PstMsg 'one')); $w.Close()
        $svc = New-TargetService
        $journal2 = Join-Path $TestDrive 'casechanged.db'
        $null = Invoke-PstJob -Service $svc -Options (New-Options @($pst)) -Journal $journal2
        Remove-Item -LiteralPath $pst -Force
        $w = [MailboxTransfer.PstWriter]::Create($pst, 'two'); $f = $w.CreateFolder($null, 'Inbox', 'IPF.Note'); [void]$w.AddMessage($f, (New-PstMsg 'one')); [void]$w.AddMessage($f, (New-PstMsg 'two')); $w.Close()
        $changed = Invoke-PstJob -Service $svc -Options (New-Options @($pst.ToUpperInvariant())) -Journal $journal2
        ($changed.Messages -join "`n") | Should -Match 'is not the file this job imported before'
    }
}

Describe 'An import stopped with Ctrl+C' {
    It 'the job says that it was stopped and can go on; the same command does the rest' {
        $pst = New-ImportPst 'ctrl-c'
        $svc = New-TargetService; $svc.LatencyMs = 400
        $dir = Join-Path $TestDrive 'ctrl-c'; $null = New-Item -ItemType Directory -Path $dir
        $parameters = @{
            Mode = 'ImportPst'; PstPath = $pst; PrimaryMailboxId = $script:Dst; TargetRoot = 'Imported'; Concurrency = 1; IntervalSeconds = 1; DevelopmentMode = $true; NoPrompt = $true; Confirm = $false; ReconcileDelaySeconds = 0
            WorkFolder = $dir; StorePath = (Join-Path $dir 'store'); TempPath = (Join-Path $dir 'temp'); LogFolder = (Join-Path $dir 'logs'); EventsFile = (Join-Path $dir 'job\events.jsonl')
        }
        $run = {
            param($Entry, $Parameters, $Module, $Client)
            Import-Module $Module
            function global:Connect-Fake {
                $session = Set-MbtSession -Graph $Client
                $session.Token = [pscustomobject]@{
                    Account = 'adele.vance@contoso.com'; Name = 'Adele Vance'; TenantId = '1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d'; AppId = '1a2b3c02-5e7f-4a1b-9c2d-3e4f5a6b7c8d'
                    Audience = 'https://graph.microsoft.com'; Scopes = @('MailboxFolder.ReadWrite', 'MailboxItem.Read', 'MailboxItem.ImportExport'); ExpiresOn = [DateTimeOffset]::UtcNow.AddHours(1)
                }
                $session
            }
            $global:Client = $Client
            Set-Alias -Name Connect-MbtGraph -Value Connect-Fake -Scope Global
            & $Entry @Parameters *>&1
        }
        $start = {
            $ps = [powershell]::Create()
            $null = $ps.AddScript($run.ToString()).AddArgument((Join-Path $script:Root 'Invoke-MailboxTransfer.ps1')).AddArgument($parameters).AddArgument((Join-Path $script:Root 'MailboxTransfer.psd1')).AddArgument((New-FakeClient -Service $svc))
            $ps
        }
        $ps = & $start
        try {
            $wait = $ps.BeginInvoke()
            $deadline = [DateTime]::UtcNow.AddSeconds(60)
            while ($svc.RequestsOf('/importItem?') -lt 2 -and -not $wait.IsCompleted -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 50 }
            $svc.RequestsOf('/importItem?') | Should -BeGreaterOrEqual 2
            $ps.Stop()
        } finally { $ps.Dispose() }
        $events = @(Get-Content -LiteralPath $parameters.EventsFile | ConvertFrom-Json)
        $events[-1].e | Should -Be 'result'
        $events[-1].exit | Should -Be 2; $events[-1].reason | Should -Be 'stopped'; $events[-1].next | Should -Be 'continue'
        $status = Get-Content -LiteralPath (Join-Path $dir 'job\status.json') -Raw | ConvertFrom-Json
        $status.reason | Should -Be 'stopped'; $status.exitCode | Should -Be 2
        $svc.ItemsOf($script:Dst).Count | Should -BeLessThan 9
        $svc.LatencyMs = 0
        $ps = & $start
        try { $text = $ps.Invoke() | Out-String } finally { $ps.Dispose() }
        @(Get-Content -LiteralPath $parameters.EventsFile | ConvertFrom-Json)[-1].exit | Should -Be 0 -Because $text
        $svc.ItemsOf($script:Dst).Count | Should -Be 9
    }
}

Describe 'Import-MbtPst' {
    It 'shows the plan with -WhatIf and creates nothing, then imports through the function' {
        $pst = New-ImportPst 'cmdlet'
        $svc = New-TargetService
        $null = Set-MbtSession -Graph (New-FakeClient -Service $svc)
        $journal = Join-Path $TestDrive 'cmdlet.db'
        $dry = Import-MbtPst -Path $pst -MailboxId $script:Dst -TargetFolder 'Imported/cmd' -JournalPath $journal -WhatIf 6>$null
        $dry.Plan.Items | Should -Be 9
        $dry.Result | Should -BeNullOrEmpty
        @($svc.FoldersOf($script:Dst) | Where-Object Name -EQ 'cmd').Count | Should -Be 0
        $svc.RequestsOf('/importItem?') | Should -Be 0
        $r = Import-MbtPst -Path $pst -MailboxId $script:Dst -TargetFolder 'Imported/cmd' -JournalPath $journal -Concurrency 2 -ReconcileDelaySeconds 0 -Confirm:$false 6>$null
        $r.Result.JobComplete | Should -BeTrue
        $r.Result.ExitCode | Should -Be 0
        $r.Result.JobDone | Should -Be 9
        { Import-MbtPst -Path $pst -MailboxId $script:Dst -JournalPath $journal -Confirm:$false } | Should -Throw '*-TargetFolder is required*'
        Disconnect-MbtGraph
    }
    It 'repairs a damaged file by default; -NoRepair leaves it out' {
        $dir = Join-Path $TestDrive 'cmdlet-damaged'; $null = New-Item -ItemType Directory -Path $dir
        $bad = New-TestPst $dir 'damaged' -Faults @('dangling-nid')
        $null = Set-MbtSession -Graph (New-FakeClient -Service (New-TargetService))
        $common = @{ Path = $bad; MailboxId = $script:Dst; ReconcileDelaySeconds = 0; Confirm = $false }
        (Import-MbtPst @common -TargetFolder 'Imported/left' -JournalPath (Join-Path $dir 'left.db') -NoRepair 6>$null).Error.Message | Should -BeLike 'Nothing was imported.*is damaged*without -NoRepair*'
        $plan = (Import-MbtPst @common -TargetFolder 'Imported/repaired' -JournalPath (Join-Path $dir 'repaired.db') -WhatIf 6>$null).Plan
        $plan.Sources[0].WillRepair | Should -BeTrue
        $r = Import-MbtPst @common -TargetFolder 'Imported/repaired' -JournalPath (Join-Path $dir 'repaired.db') 6>$null
        $r.Result.FilesRepaired | Should -Be 1
        $r.Result.JobDone | Should -Be 56
        $r.ReportPath | Should -BeNullOrEmpty -Because 'nothing was lost'
        Disconnect-MbtGraph
    }
    It 'says what it waits for when the mailbox is full, and how to go on' {
        $pst = New-ImportPst 'cmdlet-full'
        $svc = New-TargetService; $svc.Quota = 0
        $null = Set-MbtSession -Graph (New-FakeClient -Service $svc)
        $said = Import-MbtPst -Path $pst -MailboxId $script:Dst -TargetFolder 'Imported/full' -JournalPath (Join-Path $TestDrive 'cmdlet-full.db') -ReconcileDelaySeconds 0 -Confirm:$false 6>&1
        $r = @($said | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })[-1]
        $r.Job.Paused | Should -Be 'mailbox-full'
        $r.Result.JobRefused | Should -Be 0
        (@($said | Where-Object { $_ -is [System.Management.Automation.InformationRecord] }) -join "`n") | Should -Match 'The mailbox is full\. Nothing was refused and nothing is lost.*Make room in the mailbox, then continue\.'
        Disconnect-MbtGraph
    }
}
