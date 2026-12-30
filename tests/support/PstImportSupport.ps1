# The import from PST against FakeMailboxService: the mailbox, the messages, the PST files and the run of a PstImportJob. Dot-source this file inside BeforeAll (it needs the engine and the
# fixtures loaded). Used by PstImport.Tests.ps1 and PstRegister.Tests.ps1.

$script:Tenant = '1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d'
$script:Dst = "MBX:99999999-8888-7777-6666-555555555555@$($script:Tenant)"
$script:Aux = "MBX:88888888-7777-6666-5555-444444444444@$($script:Tenant)"
$script:P = [MailboxTransfer.FxProperty]

# A message of the PST: class, subject, one recipient, a named property, optionally a file attachment, an embedded message, a big body.
function New-PstMsg {
    param([string]$Subject, [string]$Class = 'IPM.Note', [int]$AttachBytes = 0, [switch]$Embedded, [int]$BodyChars = 400)
    $m = [MailboxTransfer.FxMessage]::new()
    $m.Properties.Add($script:P::FromString(0x001A, $Class))
    $m.Properties.Add($script:P::FromString(0x0037, $Subject))
    $m.Properties.Add($script:P::FromString(0x1000, ('body ' * $BodyChars)))
    $m.Properties.Add($script:P::FromTime(0x0039, [datetime]::new(2026, 10, 21, 9, 30, 0, [DateTimeKind]::Utc)))
    $m.Properties.Add($script:P::FromInt32(0x0E07, 1))
    $m.Properties.Add($script:P::FromInt32(0x8001, 5).Named([guid]'11111111-2222-3333-4444-555555555555', [uint32]0x8501))
    $r = [MailboxTransfer.FxRecipient]::new()
    $r.Properties.Add($script:P::FromInt32(0x0C15, 1)); $r.Properties.Add($script:P::FromString(0x3001, 'Bob')); $r.Properties.Add($script:P::FromString(0x39FE, 'bob@contoso.example'))
    $m.Recipients.Add($r)
    if ($AttachBytes -gt 0) {
        $a = [MailboxTransfer.FxAttachment]::new()
        $b = [byte[]]::new($AttachBytes); [Random]::new(7).NextBytes($b)
        $a.Properties.Add($script:P::FromInt32(0x3705, 1)); $a.Properties.Add($script:P::FromBinary(0x3701, $b)); $a.Properties.Add($script:P::FromString(0x3707, 'file.bin'))
        $m.Attachments.Add($a)
    }
    if ($Embedded) {
        $e = [MailboxTransfer.FxMessage]::new()
        $e.Properties.Add($script:P::FromString(0x001A, 'IPM.Note')); $e.Properties.Add($script:P::FromString(0x0037, 'Inner'))
        $ea = [MailboxTransfer.FxAttachment]::new()
        $ea.Properties.Add($script:P::FromInt32(0x3705, 5)); $ea.Properties.Add($script:P::Create(0x3701, 0x000D, [byte[]]@()))
        $ea.Embedded = $e
        $m.Attachments.Add($ea)
    }
    return $m
}

# Inbox (3, one with a 200 KB attachment, one with an embedded message), Inbox/Projects (2), Sent Items (1), Calendar (2), Contacts (1) : 9 messages.
function New-ImportPst {
    param([string]$Name, [string]$Store = 'Old archive')
    $path = Join-Path $TestDrive ($Name + '.pst')
    $w = [MailboxTransfer.PstWriter]::Create($path, $Store)
    $inbox = $w.CreateFolder($null, 'Inbox', 'IPF.Note'); $proj = $w.CreateFolder($inbox, 'Projects', 'IPF.Note')
    $sent = $w.CreateFolder($null, 'Sent Items', 'IPF.Note'); $cal = $w.CreateFolder($null, 'Calendar', 'IPF.Appointment'); $con = $w.CreateFolder($null, 'Contacts', 'IPF.Contact')
    [void]$w.AddMessage($inbox, (New-PstMsg 'in 1'))
    [void]$w.AddMessage($inbox, (New-PstMsg 'in 2 with attachment' -AttachBytes 200000))
    [void]$w.AddMessage($inbox, (New-PstMsg 'in 3 with embedded' -Embedded))
    [void]$w.AddMessage($proj, (New-PstMsg 'proj 1')); [void]$w.AddMessage($proj, (New-PstMsg 'proj 2'))
    [void]$w.AddMessage($sent, (New-PstMsg 'sent 1'))
    [void]$w.AddMessage($cal, (New-PstMsg 'meeting 1' -Class 'IPM.Appointment')); [void]$w.AddMessage($cal, (New-PstMsg 'meeting 2' -Class 'IPM.Appointment'))
    [void]$w.AddMessage($con, (New-PstMsg 'Contact One' -Class 'IPM.Contact'))
    $w.Close()
    return $path
}

function New-FakeClient {
    param([Parameter(Mandatory)]$Service, [double]$DelayScale = 0)
    $o = [MailboxTransfer.GraphOptions]::new()
    $o.DelayScale = $DelayScale
    $o.UseJitter = $false
    return [MailboxTransfer.GraphClient]::new([MailboxTransfer.Tests.FixedToken]::Provider, $o, $Service)
}

function New-TargetService {
    $svc = [MailboxTransfer.Tests.FakeMailboxService]::new()
    $null = $svc.AddMailbox($script:Dst)
    $f = $svc.AddFolder($script:Dst, 'F-INBOX', 'Inbox'); $f.WellKnown = 'inbox'
    $f = $svc.AddFolder($script:Dst, 'F-SENT', 'Sent Items'); $f.WellKnown = 'sentitems'
    $f = $svc.AddFolder($script:Dst, 'F-CAL', 'Calendar', 'ROOT', 'IPF.Appointment'); $f.WellKnown = 'calendar'
    return $svc
}

function New-Options {
    param([string[]]$Paths, [string]$TargetFolder = 'Imported/old')
    $o = [MailboxTransfer.PstImportOptions]::new()
    foreach ($p in $Paths) { $o.PstPaths.Add($p) }
    $o.TargetMailboxId = $script:Dst; $o.TargetFolder = $TargetFolder
    $o.Concurrency = 2; $o.ReconcileDelaySeconds = 0; $o.WorkPath = Join-Path $TestDrive 'work'
    return $o
}

# Runs a PstImportJob to its end; returns the job, its messages and the client.
function Invoke-PstJob {
    param([Parameter(Mandatory)]$Service, [Parameter(Mandatory)]$Options, [Parameter(Mandatory)][string]$Journal, [int]$TimeoutSeconds = 90, [int]$CancelAfterMs = 0, [double]$DelayScale = 0)
    $client = New-FakeClient -Service $Service -DelayScale $DelayScale
    $j = [MailboxTransfer.PstImportJournal]::new($Journal)
    try {
        $job = [MailboxTransfer.PstImportJob]::Start([MailboxTransfer.MailboxApi]::new($client), $j, $Options, (Join-Path $TestDrive 'work'), $null)
        $messages = [System.Collections.Generic.List[string]]::new()
        $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
        $cancelAt = if ($CancelAfterMs -gt 0) { [DateTime]::UtcNow.AddMilliseconds($CancelAfterMs) } else { $null }
        while (-not $job.Wait(100)) {
            foreach ($m in $job.TakeMessages()) { $messages.Add($m) }
            if ($cancelAt -and [DateTime]::UtcNow -gt $cancelAt) { $job.Cancel(); $cancelAt = $null }
            if ([DateTime]::UtcNow -gt $deadline) { $job.Cancel(); throw 'the PST import job did not finish in time' }
        }
        foreach ($m in $job.TakeMessages()) { $messages.Add($m) }
        return [pscustomobject]@{ Job = $job; Messages = $messages; Client = $client; Result = $job.Result; Error = $job.Error }
    } finally { $j.Dispose() }
}

function Get-Subjects($svc, [string]$FolderId) {
    @($svc.ItemsOf($script:Dst, $FolderId) | ForEach-Object { [MailboxTransfer.FxCodec]::Decode($_.Data).Message.GetString(0x0037) } | Sort-Object)
}
function Get-FolderIdByName($svc, [string]$Name, [string]$ParentId) {
    (@($svc.FoldersOf($script:Dst) | Where-Object { $_.Name -eq $Name -and ((-not $ParentId) -or $_.ParentId -eq $ParentId) }) | Select-Object -First 1).Id
}
