#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the fake engine (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Synthetic data and canned answers (contoso.com names only) behind the same interface as the real engine adapter
    (MailboxTransfer.Gui.Engine.ps1). It serves the documentation scenarios (-DocScenario), the screenshots and the headless tests: no network, no
    mailbox, no file outside the work folder. Every member answers at once through its OnDone callback.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

$script:FakePstState = 'damaged'
# The mailboxes of the list of the task Many mailboxes: the data and the items of each, and what to know when its import ends.
$script:FakeListPeople = @(
    @{ Name = 'adele.vance'; GB = 18; Items = 61240 }, @{ Name = 'alex.wilber'; GB = 24; Items = 88115 }, @{ Name = 'diego.siciliani'; GB = 9; Items = 30418 }
    @{ Name = 'grady.archie'; GB = 31; Items = 97302 }, @{ Name = 'henrietta.mueller'; GB = 12; Items = 40977; Note = 'Finished, but some PST files were left out. The report lists them and says what to do.' }
    @{ Name = 'isaiah.langer'; GB = 22; Items = 70561 }, @{ Name = 'johanna.lorenz'; GB = 45; Items = 143820 }, @{ Name = 'lynne.robbins'; GB = 16; Items = 52096 }, @{ Name = 'megan.bowen'; GB = 27; Items = 91433 }
    @{ Name = 'nestor.wilke'; GB = 8; Items = 25730 }, @{ Name = 'patti.fernandez'; GB = 36; Items = 118204 }, @{ Name = 'pradeep.gupta'; GB = 20; Items = 66019 }
) | ForEach-Object { [pscustomobject]@{ Name = $_.Name; GB = [double]$_.GB; Items = [long]$_.Items; Note = [string]$_['Note'] } }
# How many of the jobs of the Continue list the fake engine gives (all of them when it is $null): the scenarios with one job, or none.
$script:FakeJobCount = $null
# The number of extra folders of the fake PST (0: the short tree of the documentation).
$script:FakePstExtraFolders = 0

function New-MbtGuiFakeRandom {
    <# A small deterministic generator, so the screenshots are the same every time. #>
    param([string]$Seed)
    $a = 0
    foreach ($c in $Seed.ToCharArray()) { $a = [int](([long]$a * 31 + [int]$c) -band 0x7FFFFFFF) }
    $state = @{ A = $a }
    return { $state.A = [int](([long]$state.A * 1103515245 + 12345) -band 0x7FFFFFFF); return ($state.A / 2147483648.0) }.GetNewClosure()
}

function New-MbtGuiFakeNode {
    param([string]$Id, [string]$Name, [string]$Glyph, [long]$Count, [double]$SizeGiB, [object[]]$Kids = @(), [string]$Kind, [switch]$Root, [string]$Sub, [switch]$HeadersOnly, [switch]$Dim)
    $size = if ($SizeGiB -lt 0) { -1L } else { [long]($SizeGiB * 1GB) }
    $n = [MailboxTransferGui.FolderNode]::new($Id, $Name, $Count, $size)
    $n.Glyph = Get-MbtGlyph $Glyph
    $n.IsRoot = [bool]$Root; $n.Sub = $Sub; $n.Kind = $Kind; $n.HeadersOnly = [bool]$HeadersOnly; $n.Dim = [bool]$Dim
    if ($Root) { $n.Glyph = Get-MbtGlyph $Glyph }
    $kidNodes = @($Kids | Where-Object { $_ })
    $n.Tag = @{ Fake = $true; Count = $Count; HeadersOnly = [bool]$HeadersOnly }
    if ($kidNodes.Count) { $n.SetChildren([MailboxTransferGui.FolderNode[]]$kidNodes) }
    return $n
}

function Get-MbtGuiFakeTree {
    <# A mailbox with its two places: Primary and Archive (the part of the archive that Microsoft is still filling is merged into the Archive tree). -Recoverable: with Recoverable Items (the box "Include deleted items"). #>
    param([switch]$Recoverable)
    $f = { param($id, $name, $glyph, $count, $gib, $kids = @()) New-MbtGuiFakeNode -Id $id -Name $name -Glyph $glyph -Count $count -SizeGiB $gib -Kids $kids }
    $deleted = @(); $deletedOld = @()
    if ($Recoverable) {
        $deleted = @(& $f 'rec' 'Recoverable Items' trash 0 0 @((& $f 'rec-del' 'Deletions' folder 24 0.12), (& $f 'rec-pur' 'Purges' folder 4 0.02), (& $f 'rec-ver' 'Versions' folder 0 0), (& $f 'rec-dis' 'DiscoveryHolds' folder 0 0)))
        $deletedOld = @(& $f 'rea' 'Recoverable Items' trash 0 0 @((& $f 'rea-del' 'Deletions' folder 118 0.4), (& $f 'rea-pur' 'Purges' folder 12 0.05), (& $f 'rea-ver' 'Versions' folder 0 0)))
        foreach ($n in @($deleted) + @($deletedOld)) { $n.IsRecoverable = $true; $n.Sub = 'Deleted mail that Exchange still keeps' }
    }
    $primary = New-MbtGuiFakeNode -Id 'r-p' -Name 'Adele Vance - Primary mailbox' -Glyph person -Count 0 -SizeGiB 0 -Root -Kind primary -Sub 'adele.vance@contoso.com' -Kids @(
        $deleted
        (& $f 'inbox' 'Inbox' mail 1284 2.1 @((& $f 'projects' 'Projects' folder 598 1.4 @((& $f 'p-c' 'Contoso Rollout' folder 410 1.0), (& $f 'p-f' 'Fabrikam Pilot' folder 188 0.4)))))
        (& $f 'sent' 'Sent Items' send 842 1.2), (& $f 'drafts' 'Drafts' pencil 3 0.02), (& $f 'cal' 'Calendar' cal 214 0.05), (& $f 'contacts' 'Contacts' people 96 0.01), (& $f 'del' 'Deleted Items' trash 57 0.2))
    $archive = New-MbtGuiFakeNode -Id 'r-a' -Name 'Archive' -Glyph archive -Count 0 -SizeGiB 0 -Root -Kind archive -Sub 'In-Place Archive' -Kids @(
        $deletedOld
        (& $f 'old' 'Old Mail' folder 9210 31.4 @((& $f 'y19' '2019' folder 3120 10.1), (& $f 'y20' '2020' folder 3380 11.7), (& $f 'y21' '2021' folder 2710 9.6), (& $f 'x-18' '2018' folder 204 -1), (& $f 'x-17' '2017' folder 74 -1)))
        (& $f 'fin' 'Finance' folder 860 3.9 @((& $f 'fin-b' 'Budgets' folder 212 0.9))))
    # what Microsoft keeps in another part of a very big archive (2018, 2017) appears in the Archive tree at its path: its details come after the export
    foreach ($n in $archive.Descendants()) { if ($n.Id -in 'x-18', 'x-17') { $n.Tag.HeadersOnly = $true } }
    return @($primary, $archive)
}

function Get-MbtGuiFakePstTree {
    $f = { param($id, $name, $glyph, $count, $gib, $kids = @()) New-MbtGuiFakeNode -Id $id -Name $name -Glyph $glyph -Count $count -SizeGiB $gib -Kids $kids }
    # extra folders in groups of 20 (every fifth folder of a group has two folders below it), up to the number asked
    $extra = @()
    $made = 0; $group = 0
    while ($made -lt $script:FakePstExtraFolders) {
        $group++; $made++
        $kids = @()
        for ($i = 1; $i -le 19 -and $made -lt $script:FakePstExtraFolders; $i++) {
            $made++
            $sub = @()
            if ($i % 5 -eq 0) { for ($j = 1; $j -le 2 -and $made -lt $script:FakePstExtraFolders; $j++) { $made++; $sub += (& $f "o-x$group-$i-$j" ('Case {0:00}.{1:00}.{2}' -f $group, $i, $j) folder 12 0.01) } }
            $kids += (& $f "o-x$group-$i" ('Project {0:00}.{1:00}' -f $group, $i) folder 40 0.05 $sub)
        }
        $extra += (& $f "o-x$group" ('Archive {0:00}' -f $group) folder 0 0 $kids)
    }
    $root = New-MbtGuiFakeNode -Id 'r-o' -Name 'archive-2019.pst' -Glyph pst -Count 0 -SizeGiB 0 -Root -Kind pst -Sub '4 parts - 47.3 GiB - read only' -Kids (@(
            (& $f 'o-in' 'Inbox' mail 1180 6.2)
            (& $f 'o-proj' 'Projects' folder 0 0 @((& $f 'o-p1' 'Contoso Rollout' folder 4300 21), (& $f 'o-p2' 'Fabrikam Pilot' folder 780 4.1)))
            (& $f 'o-old' 'Old Mail' folder 0 0 @((& $f 'o-19' '2019' folder 3120 12)))
            (& $f 'o-fin' 'Finance' folder 0 0 @((& $f 'o-bud' 'Budgets' folder 480 4)))) + $extra)
    # a PST gives no folder size before the import, and the engine takes folders by their path below the top folder (-IncludeFolder)
    $walk = $null
    $walk = { param($node, $path) foreach ($k in @($node.Children)) { if ($k.Id -eq "`0placeholder") { continue }; $p = if ($path) { "$path/$($k.Name)" } else { $k.Name }; $k.Tag.FolderPath = $p; $k.Tag.Nid = [uint32]0x8000; $k.SizeBytes = -1; & $walk $k $p } }
    & $walk $root ''
    return @($root)
}

$script:FakePeople = @(@('Alex Wilber', 'alex.wilber@contoso.com'), @('Diego Siciliani', 'diego.siciliani@contoso.com'), @('Grady Archie', 'grady.archie@contoso.com'),
    @('Isaiah Langford', 'isaiah.langford@contoso.com'), @('Lee Gu', 'lee.gu@contoso.com'), @('Megan Bowen', 'megan.bowen@contoso.com'))
$script:FakeSubjects = @('Rollout plan: week 46', 'Invoice 2026-0412 for review', 'Re: Meeting notes and next steps', 'Budget forecast Q4', 'Signed contract (final)', 'Training schedule',
    'Re: Mailbox migration window', 'Quarterly report draft', 'Shared folder access request', 'Site visit photos', 'Updated price list', 'Re: Holiday coverage')
$script:FakeBodies = @("Hello Adele,`n`nPlease find the latest version attached. I have kept the same structure as last time so the comparison is easy.`n`nCould you confirm by Friday?`n`nThanks,",
    "Hi,`n`nThe window we agreed is Saturday evening. Nothing is needed from your side except keeping Outlook closed until Sunday morning.`n`nBest regards,",
    "Adele,`n`nA short reminder about the review. The numbers are in the table below; the open points are marked in yellow.`n`nRegards,")

function Get-MbtGuiFakeItems {
    <# Up to 12 synthetic messages of a folder, as rows of the list. #>
    param([Parameter(Mandatory)]$Node)
    $rand = New-MbtGuiFakeRandom $Node.Id
    $n = [math]::Min([int]$Node.Count, 12)
    $headers = $Node.Tag -is [hashtable] -and $Node.Tag.HeadersOnly
    $rows = for ($i = 0; $i -lt $n; $i++) {
        $p = $script:FakePeople[[int][math]::Floor((& $rand) * $script:FakePeople.Count)]
        $s = $script:FakeSubjects[[int][math]::Floor((& $rand) * $script:FakeSubjects.Count)]
        $d = ([datetime]'2026-11-03T12:00:00Z').AddDays(-$i * (1 + [math]::Floor((& $rand) * 4))).AddSeconds(-[math]::Floor((& $rand) * 40000))
        $size = [long]([math]::Floor(((& $rand) * (& $rand) * 900 + 8) * 1KB))
        $att = (& $rand) -lt 0.3
        $body = $script:FakeBodies[[int][math]::Floor((& $rand) * 3)]
        $row = [MailboxTransferGui.MessageRow]::new()
        $row.Id = "$($Node.Id)-$i"
        $row.From = if ($headers) { '(sender not available)' } else { $p[0] }
        $row.Address = $p[1]
        $row.Subject = if ($headers) { '(subject not available before export)' } else { $s }
        $row.SubjectNa = [bool]$headers
        $row.SizeBytes = $size; $row.SizeText = Format-MbtGuiBytes $size
        $row.DateText = Format-MbtGuiLocalTime $d
        $row.When = [datetimeoffset]$d
        $row.HasAttachment = $att -and -not $headers
        $row.Tag = @{ Body = $body + "`n$($p[0])"; Name = $p[0]; Address = $p[1]; Subject = $s; Date = $d; Attachment = $att }
        $row
    }
    return @($rows)
}

function Get-MbtGuiFakePreview {
    param($Row, $Node)
    $t = $Row.Tag
    $root = $Node; while ($root.Parent) { $root = $root.Parent }
    [pscustomobject]@{
        Subject = $t.Subject; From = $t.Name; Address = $t.Address; To = 'Adele Vance'; Received = (Format-MbtGuiLocalTime $t.Date)
        Location = "$(($root.Name -replace '^.* - ', '')) / $($Node.Name)"; Details = ('IPM.Note - {0}{1}' -f $Row.SizeText, $(if ($t.Attachment) { ' - 1 attachment' } else { '' }))
        Attachment = $(if ($t.Attachment) { 'Specification-v3.pdf   ' + (Format-MbtGuiBytes ($Row.SizeBytes * 0.7)) } else { '' }); Body = $t.Body; Available = -not $root.HeadersOnly
    }
}

function Get-MbtGuiSignInMode {
    <# The sign-in chosen in Setup (user or app), for the engine that has no window of its own. #>
    return [string]$script:Gui.S.AuthMode
}

function Get-MbtGuiFakeList {
    <# What the reader of a list answers: twelve mailboxes, two of them with something to correct when State.ListWrong is set. #>
    param([Parameter(Mandatory)][hashtable]$Request, [Parameter(Mandatory)][hashtable]$State)
    $export = $Request.Mode -eq 'Export'
    $people = @($script:FakeListPeople)
    $wrong = if ($State.ListWrong) { [ordered]@{ '5' = "'grady.archie' is not a mailbox address (user@domain)."; '9' = 'The Source was not found: D:\pst\lynne' } } else { @{} }
    $rows = [Collections.Generic.List[MailboxTransferGui.LineRow]]::new()
    foreach ($n in $wrong.Keys) { $rows.Add([MailboxTransferGui.LineRow]@{ Line = [int]$n; Name = "Line $n"; Detail = ''; Place = ''; Job = ''; State = 'problem'; StateText = 'to correct'; Message = $wrong[$n] }) }
    $line = 1
    foreach ($p in $people) {
        $line++
        if ($wrong.Contains([string]$line)) { continue }
        $short = $p.Name -replace '\..*$'
        $detail = switch ($Request.Mode) { 'Export' { $(if ($Request.Output) { "$($Request.Output)\$($p.Name)@contoso.com.pst" } elseif ($Request.Measure) { 'export store' } else { '' }) } 'Import' { "D:\stores\$short" } 'ImportEml' { "D:\eml\$short" } default { "D:\pst\$short" } }
        $rows.Add([MailboxTransferGui.LineRow]@{ Line = $line; Name = "$($p.Name)@contoso.com"; Detail = $detail; Place = $(if ($Request.Location -eq 'All') { 'Both' } else { $Request.Location }); Job = ''; State = 'ready'; StateText = $(if ($export) { '' } elseif ($Request.TargetRoot) { $Request.TargetRoot } else { 'same folder names' }); Message = '' })
    }
    $good = $people.Count - $wrong.Count
    $size = $people | Measure-Object -Property GB -Sum -Maximum
    [pscustomobject]@{
        Rows = $rows.ToArray(); General = @(); Lines = $good; Wrong = $wrong.Count; First = "$($people[0].Name)@contoso.com"; Stamp = 0L; Mailboxes = $good
        Bytes = [long]$(if ($export) { 0 } else { $size.Sum * 1GB }); Largest = [long]$(if ($export) { 0 } else { $size.Maximum * 1GB }); BytesKnown = (-not $export)
    }
}

function Get-MbtGuiFakeListProgress {
    <# How far the list is. Each reading moves the run on; a mailbox takes the first place that is free and lasts as long as its data; one import ends with files left out. Asked for the end of a run that never began: a job that was stopped. A run that was over goes on (Continue). #>
    param([string]$Id, [bool]$Ended, [Parameter(Mandatory)][hashtable]$State)
    $s = $script:Gui.S
    $export = $s.MnWhat -eq 'export'
    if ($State.ListId -ne $Id) { $State.ListId = $Id; $State.ListTick = 0; $State.ListStop = $false; $State.ListOver = $false }
    if ($Ended) { if ($State.ListTick -eq 0) { $State.ListTick = 9; $State.ListStop = $true } }
    else {
        if ($State.ListOver) { $State.ListStop = $false }
        if (-not $State.ListStop) { $State.ListTick++ }
    }
    $now = $State.ListTick; $stopped = $State.ListStop
    $counts = [ordered]@{ Total = 0; Pending = 0; Running = 0; Complete = 0; Partial = 0; Failed = 0; Done = 0L; Bytes = 0L; Left = 0 }
    $free = [double[]]::new([int]$s.MnParallel)
    $location = if ($export) { $s.MnFromLoc } else { $s.MnLoc }
    $line = 1
    $lines = foreach ($p in $script:FakeListPeople) {
        $line++; $counts.Total++
        $place = [array]::IndexOf($free, [double]($free | Measure-Object -Minimum).Minimum)
        $start = $free[$place]; $lasts = $p.GB / 4; $free[$place] = $start + $lasts
        $row = [MailboxTransferGui.LineRow]@{ Line = $line; Name = "$($p.Name)@contoso.com"; Place = $(if ($location -eq 'All') { 'Both' } else { $location }); Job = "job-$line"; State = 'waiting'; StateText = 'waiting'; Message = ''
            Detail = $(if ($export) { "$($s.MnOut)\$($p.Name)@contoso.com.pst" } else { "D:\pst\$($p.Name -replace '\..*$')" }) }
        if ($now -ge $free[$place]) {
            $row.State = 'complete'; $row.Percent = 100; $row.StateText = '{0} items, {1}' -f (Format-MbtGuiCount $p.Items), (Format-MbtGuiBytes ($p.GB * 1GB))
            $counts.Done += $p.Items; $counts.Bytes += [long]($p.GB * 1GB)
            if ($p.Note -and -not $export) { $row.State = 'failed'; $row.Percent = -1; $row.Message = $p.Note; $counts.Failed++ } else { $counts.Complete++ }
        } elseif ($now -le $start) { $row.Job = ''; $counts.Pending++ }
        elseif ($stopped) { $row.State = 'partial'; $row.StateText = 'not finished'; $row.Message = 'It was stopped before the end. Continue does only what is left.'; $counts.Partial++ }
        else { $row.State = 'running'; $row.Percent = [math]::Floor(100 * ($now - $start) / $lasts); $row.StateText = "$(if ($export) { 'Download the items' } else { 'Send the items' }) $($row.Percent)%"; $counts.Running++ }
        $row
    }
    $over = $stopped -or ($counts.Running + $counts.Pending -eq 0); $State.ListOver = $over
    $counts.Left = $counts.Total - $counts.Complete
    [pscustomobject]@{
        Id = $Id; Mode = $(if ($export) { 'Export' } else { 'ImportPst' }); State = $(if ($counts.Complete -eq $counts.Total) { 'complete' } else { 'partial' }); Updated = [datetime]::UtcNow; Csv = 'D:\pst\list.csv'
        Parallel = [int]$s.MnParallel; SignInUser = ''; Counts = $counts; Lines = @($lines); Over = $over
    }
}

function New-MbtGuiFakeEngine {
    <#
        The engine adapter with synthetic data. Same members as New-MbtGuiRealEngine; Worker is Inline. Capability: PstImport, Eml and SharedMailbox are
        switched on by the scenarios that show them.
    #>
    param([hashtable]$Capability = @{})
    $cap = @{ Events = $true; AppOnly = $true; PstExport = $true; PstCheck = $true; PstRepair = $true; PstImport = $false; EmlExport = $false; SharedMailbox = $false; FolderChoice = $false; PstCopy = $false; PstPreview = $false }
    foreach ($k in $Capability.Keys) { $cap[$k] = $Capability[$k] }
    $engine = [ordered]@{
        Name = 'Fake'
        Worker = [pscustomobject]@{ Inline = $true }
        Capability = $cap
        State = @{ Signed = $false; ExchangeError = ''; ExchangeArchive = 'Known' }
    }
    $engine.Readiness = { $work = $script:Gui.S.WorkFolder; [pscustomobject]@{ Lights = @(
                @{ Name = 'PowerShell 7.6 or later'; Detail = '7.6.10'; Ok = $true },
                @{ Name = 'Sign-in component (MSAL)'; Detail = 'found in Microsoft.Graph.Authentication 2.41.1; the Windows sign-in window is available'; Ok = $true },
                @{ Name = 'Work folder'; Detail = "$work - 412 GiB free"; Ok = $true },
                @{ Name = 'Network connection'; Detail = 'login.microsoftonline.com answers'; Ok = $true },
                @{ Name = 'Files unblocked'; Detail = 'no file of this tool is marked as downloaded'; Ok = $true }
            ) | ForEach-Object { $_ } } }
    $engine.WindowSignIn = { [pscustomobject]@{ Available = $true; Reason = ''; Directory = '' } }
    $engine.ConfigPath = { 'D:\MailboxTransfer\config\MailboxTransfer.config.psd1' }
    $engine.SignInSettings = { [pscustomobject]@{ TenantId = 'contoso.onmicrosoft.com'; ClientId = '7c0d1e2f-4a5b-4c6d-8e9f-0a1b2c3d4e5f'; AppTenantId = 'contoso.onmicrosoft.com'; AppClientId = '3f9a6b21-8d44-4c07-b5e2-91a7d0c4e6f8'; CertificateThumbprint = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678' } }
    $engine.SignIn = { param($Mailbox, $UseCode, $CodeFile, $OnDone, $OnError, $Silent, $TenantId, $ClientId, $App, $ParentWindow)
        $engine.State.Signed = $true
        & $OnDone ([pscustomobject]@{ Account = $Mailbox; TenantId = 'contoso.onmicrosoft.com'; Scopes = @('MailboxFolder.Read', 'MailboxItem.Read', 'MailboxItem.ImportExport', 'Mail.Read', 'MailboxFolder.ReadWrite'); Missing = @(); CanReadMail = $true; Access = $(if ($App) { 'Application (certificate, no user)' } else { 'Delegated (you, with your rights)' }) }) }.GetNewClosure()
    $engine.SignOut = { $engine.State.Signed = $false }.GetNewClosure()
    # State.Archive: Known (default), None (the lookup answered: no archive) or Unknown (the lookup could not be made, unless an archive id is typed)
    $engine.Locations = { param($Mailbox, $LocationsFile, $OnDone, $OnError, $Shared, $AuxIds, $ArchiveId, $PrimaryId)
        # ArchiveOf: the answer for one address (the mailbox that receives a copy); Archive: the answer for the others
        $owner = if ($Shared) { $Shared } else { $Mailbox }
        # another mailbox read with a delegated sign-in: its Primary only, and nothing said about its archive
        if ($Shared -and (Get-MbtGuiSignInMode) -ne 'app') {
            & $OnDone @([pscustomobject]@{ Kind = 'Primary'; Label = "Shared mailbox $Shared"; Hint = 'Counts appear as you open folders.'; Root = 'r-p'; MailboxId = 'MBX:shared' }) $null
            return
        }
        $mode = if ($engine.State.ContainsKey('ArchiveOf') -and $engine.State.ArchiveOf.ContainsKey(([string]$owner).ToLowerInvariant())) { [string]$engine.State.ArchiveOf[([string]$owner).ToLowerInvariant()] } elseif ($engine.State.ContainsKey('Archive')) { [string]$engine.State.Archive } else { 'Known' }
        $typed = ($mode -eq 'Unknown') -and $ArchiveId
        $all = @(
            [pscustomobject]@{ Kind = 'Primary'; Label = $(if ($Shared) { "Shared mailbox $Shared" } else { 'Primary mailbox' }); Hint = '3,496 items - 5.1 GiB'; Root = 'r-p'; MailboxId = 'MBX:primary' }
            [pscustomobject]@{ Kind = 'Archive'; Label = $(if ($Shared) { "Archive of $Shared" } else { 'Archive' }); Hint = '10,348 items - 35.3 GiB'; Root = 'r-a'; MailboxId = 'MBX:archive' }
            [pscustomobject]@{ Kind = 'AuxArchive'; Label = 'Archive (more of it)'; Hint = '278 items - size not given by Microsoft'; Root = 'r-x'; MailboxId = 'MBX:aux1'; Filling = $true })
        $keep = if ($mode -eq 'Known' -or $typed) { $all } else { @($all | Where-Object Kind -EQ 'Primary') }
        & $OnDone $keep ([pscustomobject]@{ State = $(if ($typed) { 'Known' } else { $mode }); Detail = $(if ($mode -eq 'Unknown' -and -not $typed) { 'https://graph.microsoft.com/beta/users/adele.vance@contoso.com/settings/exchange HTTP 403 Authorization_RequestDenied' } else { '' }) }) }.GetNewClosure()
    $engine.ParseMailboxId = { param($Text, $TenantId)
        $guid = [guid]::Empty; $tenant = [guid]::Empty
        $v = ([string]$Text).Trim()
        if ($v -match '^(?i:MBX):(?<m>[^@]+)@(?<t>.+)$' -and [guid]::TryParse($Matches.m, [ref]$guid) -and [guid]::TryParse($Matches.t, [ref]$tenant)) { return [pscustomobject]@{ Ok = $true; Id = "MBX:$guid@$tenant"; Problem = '' } }
        if ([guid]::TryParse($v, [ref]$guid)) { return [pscustomobject]@{ Ok = $true; Id = "MBX:$guid@$TenantId"; Problem = '' } }
        return [pscustomobject]@{ Ok = $false; Id = ''; Problem = 'This is not a mailbox id. Type the guid, or MBX:<guid>@<tenant>.' } }
    $engine.Roots = { param($Locations, $OnDone, $OnError, $IncludeRecoverable)
        $all = Get-MbtGuiFakeTree -Recoverable:([bool]$IncludeRecoverable)
        $keep = @($all | Where-Object { $r = $_; @($Locations | Where-Object { $_.Root -eq $r.Id }).Count -gt 0 })
        # the roots carry the name of the mailbox that is open (another mailbox, or the one the task reads), as the real adapter names them
        $owner = Get-MbtGuiSourceMailbox
        foreach ($root in $keep) {
            if ($root.Kind -ne 'primary' -and -not $script:Gui.S.Shared) { continue }
            $loc = @($Locations | Where-Object { $_.Root -eq $root.Id })[0]
            if ($script:Gui.S.Shared -or $owner -ine 'adele.vance@contoso.com') { $root.Name = [string]$loc.Label }
            if ($root.Kind -eq 'primary') { $root.Sub = $owner }
        }
        & $OnDone $keep }
    # An Exchange Server (on-premises) as the source: State.ExchangeError makes the connection fail with that message, State.ExchangeArchive None gives a mailbox without archive
    $engine.ExchangeConnect = { param($Server, $Address, $Access, $User, $Password, $OnDone, $OnError)
        if ([string]$engine.State.ExchangeError) { & $OnError ([string]$engine.State.ExchangeError); return }
        $hasArchive = ([string]$engine.State.ExchangeArchive -ne 'None')
        $locs = @([pscustomobject]@{ Kind = 'Primary'; Label = 'Primary mailbox'; Hint = 'Counts appear as you open folders.'; Root = 'r-p'; MailboxId = "EWS:$Address"; Filling = $false })
        if ($hasArchive) { $locs += [pscustomobject]@{ Kind = 'Archive'; Label = 'Archive'; Hint = 'The In-Place archive. Counts appear as you open folders.'; Root = 'r-a'; MailboxId = "EWS:$Address#archive"; Filling = $false } }
        & $OnDone ([pscustomobject]@{ Account = $(if ($User) { $User } else { Get-MbtGuiWindowsAccount }); Url = "https://$(Get-MbtGuiServerHost $Server)/EWS/Exchange.asmx"; Locations = $locs; Archive = [pscustomobject]@{ State = $(if ($hasArchive) { 'Known' } else { 'None' }); Detail = '' } }) }.GetNewClosure()
    $engine.ExchangeDisconnect = { }
    $engine.Children = { param($Node, $OnDone, $OnError)
        $same = Get-MbtGuiFakeTree -Recoverable:([bool]$script:Gui.S.RecoverableItems) | Where-Object { $Node.IsRoot -and $_.Id -eq $Node.Id } | Select-Object -First 1
        & $OnDone $(if ($same) { @($same.Children) } else { @() }) @() }
    $engine.Items = { param($Node, $Token, $OnDone, $OnError) & $OnDone ([pscustomobject]@{ Rows = (Get-MbtGuiFakeItems $Node); Next = $null; Total = $Node.Count; Note = $null }) }
    $engine.Preview = { param($Row, $Node, $OnDone, $OnError) & $OnDone (Get-MbtGuiFakePreview $Row $Node) }
    $engine.OpenSource = { param($Kind, $Path, $OnDone, $OnError, $Split)
        if ($Kind -eq 'pst' -and $Path -like '*damaged-*') { & $OnDone ([pscustomobject]@{ Ok = $false; Damaged = $true; Level = 'bad'; Message = '**This file is damaged:** what it holds cannot be shown.'; Tech = 'Header CRC mismatch (file offset 0x4)'; Items = 0; Bytes = [long](4.2GB); Folders = 0; Parts = 1; Roots = @() }) }
        elseif ($Kind -eq 'pst') { & $OnDone ([pscustomobject]@{ Ok = $true; Level = 'ok'; Message = '**4 parts found** (archive-2019.pst ... -004) - 47.3 GiB - checked: **clean**. The check only reads.'; Items = 9860; Bytes = [long](47.3GB); Folders = 7; Parts = 4; Roots = (Get-MbtGuiFakePstTree) }) }
        else { & $OnDone ([pscustomobject]@{ Ok = $true; Level = 'ok'; Message = '**Store verified:** 1,208 of 1,208 items match their fingerprint.'; Items = 1208; Bytes = [long](6.2GB); Folders = 12; Parts = 0; Roots = (Get-MbtGuiFakePstTree) }) } }
    # FakePstState: damaged (five findings), one (a single finding), clean (none)
    $engine.CheckPst = { param($Path, $OnDone, $OnError)
        $state = $script:FakePstState
        $bad = $state -ne 'clean'
        $findings = @(
            @{ Severity = 'Error'; Text = '3 messages exist, but the folder does not list them'; Code = 'MSG-NOT-LISTED'; Count = 3; Level = 'Rebuild' }
            @{ Severity = 'Error'; Text = 'A folder points to a parent that is gone'; Code = 'FOLDER-PARENT-MISMATCH'; Count = 1; Level = 'Rebuild' }
            @{ Severity = 'Error'; Text = 'A folder line points to a message that no longer exists'; Code = 'DANGLING-ROW'; Count = 2; Level = 'Recompute' }
            @{ Severity = 'Warning'; Text = 'Folder counters are out of date'; Code = 'CONTENTS-CELL'; Count = 4; Level = 'Recompute' }
            @{ Severity = 'Warning'; Text = 'A message size differs from the sum of its parts'; Code = 'MSG-SIZE-COMPUTED'; Count = 1; Level = 'Recompute' })
        if ($state -eq 'one') { $findings = @($findings[0]) } elseif (-not $bad) { $findings = @() }
        & $OnDone ([pscustomobject]@{ Path = $Path; SizeBytes = [long](4.2GB); Elapsed = '1 min 5 s'; Errors = $(if ($state -eq 'one') { 1 } elseif ($bad) { 6 } else { 0 }); Warnings = $(if ($bad -and $state -ne 'one') { 5 } else { 0 }); ExitCode = $(if ($bad) { 1 } else { 0 }); Recommended = 'Rebuild'; Findings = $findings }) }
    $engine.CountPst = { param($Path, $OnDone, $OnError) & $OnDone ([pscustomobject]@{ Path = $Path; Files = 1240; Bytes = [long](3.1TB); LargestBytes = [long](46.8GB); Unread = @() }) }
    $engine.SaveSelection = { param($Root, $Entries, $Path, $OnDone, $OnError) & $OnDone $Path }
    $engine.SaveSelections = { param($Groups, $Path, $OnDone, $OnError) & $OnDone $Path }
    $engine.Jobs = { param($Work)
        $mid = [char]0x00B7; $arrow = [char]0x2192
        $line = {
            param($Name, $Task, $Title, $Sub, $Sub2, $State, [bool]$Finished, [bool]$CanContinue, [bool]$Alive, $Demo, $ResumeDemo)
            [pscustomobject]@{ Task = $Task; Kind = 'job'; Name = $Name; Title = $Title; Sub = $Sub; Sub2 = $Sub2; State = $State; Button = $(if ($CanContinue) { 'Continue' } else { 'Open' }); Folder = ''; Finished = $Finished; CanContinue = $CanContinue; Alive = $Alive; Demo = $Demo; ResumeDemo = $ResumeDemo }
        }
        # the jobs that are not finished first, the finished ones after them (the real adapter lists them the same way)
        $jobs = @(
            (& $line '20261124-2241-import-3fa2' 'import' "Import $mid archive-2019.pst $arrow Adele Vance (Archive)" 'Interrupted on 2026-11-24 22:41: the PC was shut down or restarted, or the tool was closed, while it was running. What was done is kept.' 'Step 3 of 5, Send the items, 5,120 of 9,860 done' 'run' $false $true $false { Set-MbtGuiScenario 'ResumeImport' } { Set-MbtGuiScenario 'RunImportStopped' })
            (& $line '20261123-1630-mailcopy-7c1e' 'mailcopy' "Copy $mid Adele Vance (Primary) $arrow projects@contoso.com (Archive)" 'Stopped by you on 2026-11-23 17:05 (Stop and keep progress). Nothing is lost.' 'Step 3 of 9, Download the items (reading the source mailbox), 12,400 of 31,000 done' 'run' $false $true $false { Set-MbtGuiScenario 'ResumeCopy' } { Set-MbtGuiScenario 'RunCopyMailbox' })
            (& $line '20261122-0912-export-b8f8' 'export' "Export $mid Primary + Archive $arrow D:\Exports\adele" 'Stopped by an error on 2026-11-22 09:12: The disk is full. Free some space and press Try again. What was downloaded is kept.' 'Step 3 of 4, Download the items, 2,300 of 4,100 done' 'warn' $false $true $false { Set-MbtGuiScenario 'ResumeExport' } { Set-MbtGuiScenario 'RunExport' })
            (& $line '20261124-2300-export-5a90' 'export' "Export $mid Archive $arrow D:\Exports\fabrikam" 'Running now, in another window or process.' 'Step 3 of 4, Download the items, 640 of 8,200 done' 'run' $false $false $true $null $null)
            (& $line '20261110-0915-mailcopy-9b1c' 'mailcopy' "Copy $mid projects@contoso.com (Primary) $arrow Adele Vance (Primary)" 'Finished on 2026-11-10 11:48.' '14,200 items done' 'ok' $true $false $false $null $null)
            (& $line '20261102-1000-export-0d44' 'export' "Export $mid finished 2026-11-02 $mid 3 PST files" 'Finished on 2026-11-02 11:00.' '' 'ok' $true $false $false $null $null))
        if ($null -ne $script:FakeJobCount) { $jobs = @($jobs | Select-Object -First $script:FakeJobCount) }
        $jobs }
    # what Delete says for each fake job: the one that runs is refused, a copy that is complete can delete its store, a copy that is not complete cannot
    $engine.JobDeleteInfo = { param($Work, $Name, $OnDone, $OnError)
        $jobs = @(& $engine.Jobs $Work)
        $job = @($jobs | Where-Object { $_.Name -eq $Name })
        if (-not $job.Count) { & $OnError "The job $Name is not there any more."; return }
        $job = $job[0]
        $at = { param($text) [datetime]::SpecifyKind([datetime]::Parse($text, [cultureinfo]::InvariantCulture), [DateTimeKind]::Local).ToUniversalTime() }
        $times = @{ '20261124-2241-import-3fa2' = @('2026-11-24 20:10', '2026-11-24 22:41'); '20261123-1630-mailcopy-7c1e' = @('2026-11-23 16:30', '2026-11-23 17:05'); '20261122-0912-export-b8f8' = @('2026-11-22 08:40', '2026-11-22 09:12'); '20261124-2300-export-5a90' = @('2026-11-24 22:30', '2026-11-24 23:00'); '20261110-0915-mailcopy-9b1c' = @('2026-11-10 09:15', '2026-11-10 11:48'); '20261102-1000-export-0d44' = @('2026-11-02 10:00', '2026-11-02 11:00') }
        $store = $null
        if ($job.Task -eq 'mailcopy') {
            $complete = [bool]$job.Finished
            $store = [pscustomobject]@{ Path = 'D:\MailboxTransfer\stores\copy-projects-contoso.com-1a2b3c4d'; Offered = $true; Allowed = $complete; Reason = $(if ($complete) { '' } else { 'The copy is not complete: its second part, adding the items to the target mailbox, is not finished, and it reads this store. Finish the copy first.' }); Bytes = [long](4.2GB) }
        }
        $plan = [pscustomobject]@{
            Name = $job.Name; Folder = "D:\MailboxTransfer\jobs\$($job.Name)"; Title = $job.Title; Source = ''; Destination = ''; Started = (& $at $times[$job.Name][0]); Updated = (& $at $times[$job.Name][1]); State = $(if ($job.Finished) { 'complete' } else { 'resumable' }); Unfinished = (-not $job.Finished)
            Allowed = (-not $job.Alive); Reason = $(if ($job.Alive) { "The job '$($job.Name)' is running now, in another window or process. Stop it first (Stop and keep progress), then delete it." } else { '' })
            Warnings = @($(if (-not $job.Finished) { 'This job is not finished. After it is deleted you can no longer continue it from the console or with -ResumeJob.' })); Store = $store
        }
        & $OnDone $plan
    }.GetNewClosure()
    $engine.JobDelete = { param($Work, $Name, $WithStore, $OnDone, $OnError) & $OnDone ([pscustomobject]@{ Name = $Name; Removed = $true; StoreRemoved = [bool]$WithStore }) }
    # what Continue says for each fake job, in the words of the engine (Get-MbtJobResumeText; the tests compare the two)
    $engine.JobResume = { param($Work, $Name)
        $reading = 'The folder tree and the list of the items are read again from the source mailbox, so that what arrived or changed since is taken. An item that changed since is read again.'
        $uncertain = 'Items that were being sent when it stopped may or may not have reached the mailbox. They are looked up in the target folder first, after a short wait so that Microsoft can finish creating them: an item found there counts as done, an item that is not found is sent again, and when several items could be it you are asked.'
        $at = { param($text) [datetime]::SpecifyKind([datetime]::Parse($text, [cultureinfo]::InvariantCulture), [DateTimeKind]::Local).ToUniversalTime() }
        $times = @{ '20261124-2241-import-3fa2' = @('2026-11-24 20:10', '2026-11-24 22:41'); '20261123-1630-mailcopy-7c1e' = @('2026-11-23 16:30', '2026-11-23 17:05'); '20261122-0912-export-b8f8' = @('2026-11-22 08:40', '2026-11-22 09:12') }
        $pair = if ($times.ContainsKey($Name)) { $times[$Name] } else { $times['20261122-0912-export-b8f8'] }
        $common = @{ Started = (& $at $pair[0]); Updated = (& $at $pair[1]); Problem = '' }
        switch ($Name) {
            '20261124-2241-import-3fa2' {
                [pscustomobject]($common + @{ Name = $Name; Title = 'Import - archive-2019.pst to Adele Vance (Archive)'; Kind = 'interrupted'
                        Why = 'Interrupted on 2026-11-24 22:41: the PC was shut down or restarted, or the tool was closed, while it was running. What was done is kept.'; Progress = 'Step 3 of 5, Send the items, 5,120 of 9,860 done'
                        Heading = 'Import from a PST file'
                        Already = @('The messages already added to the mailbox, as the journal of the import records them (D:\MailboxTransfer\jobs\20261124-2241-import-3fa2\work\pstimport.db), are not added again, even when the same PST file is given again.')
                        Again = @('The PST files are checked again.', $uncertain.Replace('Items', 'Messages').Replace('an item', 'a message').Replace('items', 'messages'), 'Messages that failed are tried again, up to 3 tries in all. A message that Microsoft refused for good is not tried again.')
                        From = 'It restarts from step 1, Check the PST files, then sends only the messages that are left. Before it stopped it had reached step 3 of 5, Send the items.'
                        Notes = @('The PC was shut down, or the tool was closed, while it ran: it could not finish the item it was working on, and an item that was being sent is uncertain until it is looked up.') })
            }
            '20261123-1630-mailcopy-7c1e' {
                [pscustomobject]($common + @{ Name = $Name; Title = 'Copy - Adele Vance (Primary) to projects@contoso.com (Archive)'; Kind = 'stopped'
                        Why = 'Stopped by you on 2026-11-23 17:05 (Stop and keep progress). Nothing is lost.'; Progress = 'Step 3 of 9, Download the items (reading the source mailbox), 12,400 of 31,000 done'
                        Heading = 'Copy to another mailbox'
                        Already = @('The items already read into the store are not read again.')
                        Again = @($reading, 'Items that failed are tried again, up to 3 tries in all.', 'When the reading is complete, the second part follows: adding the items to the target mailbox.')
                        From = 'It resumes the first part, reading the source mailbox: from step 1 of 9, Read the folder tree. Before it stopped it had reached step 3 of 9, Download the items.'
                        Notes = @('A copy has two parts: reading the source mailbox into the store on this PC, then adding the items to the target mailbox. The source mailbox is only read.') })
            }
            default {
                [pscustomobject]($common + @{ Name = $Name; Title = 'Export - Primary + Archive to D:\Exports\adele'; Kind = 'error'
                        Why = 'Stopped by an error on 2026-11-22 09:12: The disk is full. Free some space and press Try again. What was downloaded is kept.'; Progress = 'Step 3 of 4, Download the items, 2,300 of 4,100 done'
                        Heading = 'Export to an export store'
                        Already = @('The items already downloaded and checked in the export store are not downloaded again.')
                        Again = @('The folder tree and the list of the items are read again from the mailbox, so that what arrived or changed since is taken. An item that changed since is downloaded again.', 'Items that failed are tried again, up to 3 tries in all.', 'Then the PST files: the parts already written and checked are kept; the part that was being written when it stopped is written again from its start.')
                        From = 'It restarts from step 1, Read the folder tree, and downloads only what is left. Before it stopped it had reached step 3 of 4, Download the items.'
                        Notes = @() })
            }
        }
    }.GetNewClosure()
    # the demonstration writes no overview and removes no folder
    $engine.JobOverview = { param($Work, $OnDone, $OnError) & $OnDone $null }
    $engine.BatchReport = { param($Work, $Id, $OnDone, $OnError) & $OnDone $null }
    # Many mailboxes (Get-MbtGuiFakeList, Get-MbtGuiFakeListProgress). State.ListWrong: two lines to correct; State.ListTick: how far the run is
    $engine.State.ListWrong = $false; $engine.State.ListId = ''; $engine.State.ListTick = 0; $engine.State.ListStop = $false; $engine.State.ListOver = $false
    $engine.ReadList = { param($Request, $OnDone, $OnError) & $OnDone (Get-MbtGuiFakeList -Request $Request -State $engine.State) }.GetNewClosure()
    $engine.MakeList = { param($Request, $OnDone, $OnError) & $OnDone ([pscustomobject]@{ Path = 'D:\pst\list.csv'; Lines = 12; Named = 12; Unread = @() }) }
    $engine.ListNameProblem = { param($Work, $Name) if ([string]::IsNullOrWhiteSpace($Name)) { 'The name of the job is empty.' } else { '' } }
    $engine.ListStop = { $engine.State.ListStop = $true }.GetNewClosure()
    $engine.ListProgress = { param($Work, $Id, $Ended, $OnDone, $OnError) & $OnDone (Get-MbtGuiFakeListProgress -Id $Id -Ended $Ended -State $engine.State) }.GetNewClosure()
    $engine.JobReport = { param($Folder, $OnDone, $OnError) & $OnDone $null }
    $engine.Retention = { param($Work) }
    $engine.FreeSpace ={ param($Path) 412GB }
    # what the check of the plan would count: the ticks, as the service counts them (an auxiliary archive and a PST give no size)
    $engine.Plan = { param($Request, $OnDone, $OnError)
        $sel = Get-MbtGuiTaskSelection
        if ($sel -and $sel.PSObject.Properties['Everything'] -and $sel.Everything) {
            # Everything: the whole tree of each place, as the service would count it
            $items = 0L; $bytes = 0L; $unknown = 0; $folders = 0
            foreach ($place in @($sel.Places)) { switch ([string]$place.Kind) { 'Primary' { $items += 3496; $bytes += [long](5.1GB); $folders += 9 } 'Archive' { $items += 10348; $bytes += [long](35.3GB); $folders += 15; $unknown++ } default { if ($sel.PSObject.Properties['Everything'] -and (Get-MbtGuiProp $script:Gui.S 'Task' '') -ne 'mailcopy') { $items += 278; $unknown++; $folders++ } } } }
            & $OnDone ([pscustomobject]@{ Ok = $true; Message = ''; Totals = [pscustomobject]@{ Items = $items; Bytes = $bytes; Folders = $folders; UnknownSize = $unknown; FoldersToCreate = 0 } })
            return
        }
        $totals = if ($sel -and $sel.Items -gt 0) { [pscustomobject]@{ Items = [long]$sel.Items; Bytes = [long]$sel.Bytes; Folders = [int]$sel.Folders; UnknownSize = [int]$sel.UnknownSize; FoldersToCreate = 0 } } else { $null }
        & $OnDone ([pscustomobject]@{ Ok = $true; Message = ''; Totals = $totals }) }
    return [pscustomobject]$engine
}

# SIG # Begin signature block
# MIImFgYJKoZIhvcNAQcCoIImBzCCJgMCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBKrzjAhBUHUiij
# xrjhMphI4yQX1kRKvJG1VGe5cirunqCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAmOjeyauf3
# QVK3qTGPX6Tf+bidW+N4bT5bi0NsHxAwDDANBgkqhkiG9w0BAQEFAASCAgCdLMc7
# yja+nYUQ981wErIvzkmMPBDRFbGj34guDkTezA6TNIQJDOfrBj8zo7HaGrET+DZ5
# BBtI4GvWeCZVz1QkQ5us11/CXAG2Ywagwjp0XDr6wR1TSJ7XvDFMu28zB/mqSGRh
# 6zEulhPGR2quvlAtHv33SAIetoOOjfM/9sM/iOWp8bCHxnLf9wtQHoK9qV0JTSLB
# 618aICl7f+0IBiWsBHo/YVKrHK8vT4DcjfBOtM4WOyHnLZF7JGVCnWDfjem+Ck6Z
# D2TJkm7uSFn49DwRlFfxwFaMsJnVCIwT90c1J0GZHMS96j0un6xac1N0K8l1E5Kd
# wzZ8o8EjxvWmeYefasy5cr0vplQGFXPH7kmOMgg2ddUqpux25t3EQnCKiVyJa1F8
# PcCpjqKW5GICAL2u2/GlNMrbcK3RrQC6Yjy2ngVzv/vgkgTlzlr0oO20NMWvibrO
# rlzqNaD6z0TG5sK6Pc7V3xV1yjsnNztjkWdKotGohkwdDAHh8Cf8kzLf4PkeS0NG
# 7ELLMt4T7yPeOjtxoOnfOQpeM8vvHxn6c9M2nJE6VllSDcyDK3uLTj/3ZCcmfjt5
# IiqhrpRHO1Zi2Egt4068NeJLVYpa9JfiCBddy++mOTOFfJhRmbW3yEeKxc/XZ9wH
# RYHg0C7H7U9HHK9iZB26yfd1ncLy8j3Pn4Jc3aGCFLowghS2BgorBgEEAYI3AwMB
# MYIUpjCCFKIGCSqGSIb3DQEHAqCCFJMwghSPAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgqfDVTqJjZ9r6obuo4g0ZubHODa9YYfqpbUCkp9q5U9UCCDod556JO8U/
# GA8yMDI2MTIyOTA4MjkwMVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjI5MDgyOTAxWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQg2lvcHTZMXKIoDpR8UnguQE17LeUE
# dIkh3nfTOnKiKqcwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRGMEQCIFdpxsVBivrT
# 9xc6S4bKx8EINY8PaAYZ4JDw1dRWxMB3AiAXXRcPr3PU0MODZDGNznfhHt98yt6g
# X0ZCmdngiM5iFQ==
# SIG # End signature block
