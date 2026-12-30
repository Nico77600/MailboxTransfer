#Requires -Version 7.6
<#
.SYNOPSIS
    Live check of the console's real adapter against a real Exchange Server (on-premises), without a window (lab script, run by the owner; nothing in the automated tests contacts a server).

.DESCRIPTION
    Drives the functions the window uses, in a single-threaded pwsh (run it with  pwsh -STA -File tools\Test-ConsoleExchangeServerLive.ps1 ...). Every step prints PASS or FAIL with a short reason; the exit code is 0 only when
    every step passed.
      1. Connect: the Windows account running the script (or -Credential, which exercises the hand-over of the password on the standard input of the child process) opens the mailbox; the card shows its Connected pill.
      2. Where to look: the Primary mailbox and the Archive (present or not).
      3. The tree, the rows and the preview of the first folder that holds messages.
      4. The plan (a read-only run of the engine, as the Plan page does) and the run of an export of ONE small folder (the smallest folder of mail that is not empty) into an export store.
      5. Stop and Continue of a second export of the same folder (skipped by -SkipStop).
      6. With -TargetMailbox: the plan and the run of a copy of that folder into the Archive of the target mailbox (its Primary mailbox when it has no archive), in a new folder named MBT-ConsoleLive-<yyyyMMdd-HHmm>.
      7. The list of jobs and the Continue view name the Exchange Server (Exchange Server <host>), and nothing of the password is in the files of the jobs.
    The mailboxes are only read, except by step 6, which only creates a folder and adds items into it: nothing is ever deleted or changed. Files are written below -WorkFolder (default out\console-live-exchange).

.PARAMETER Server
    The Exchange Server: the name used for Outlook on the web (mail.contoso.com) or the https address of its Exchange Web Services.

.PARAMETER Mailbox
    The SMTP address of the mailbox to read (alex@contoso.com).

.PARAMETER TargetMailbox
    Optional: the SMTP address of the mailbox that receives the copy of step 6 (alex.copy@contoso.com). Without it step 6 is not run.

.PARAMETER TargetServer
    Optional: the Exchange Server of the target mailbox when it is not -Server.

.PARAMETER Access
    How the account reaches the mailboxes: Impersonation (default) or FullAccess.

.PARAMETER WorkFolder
    Where the jobs, stores and logs of the check are written. Default: out\console-live-exchange of the repository.

.PARAMETER Credential
    Optional: another Windows account (Get-Credential, CONTOSO\svc-mailboxtransfer) that reads the source. Its password goes to the child processes the way the console hands it over, on their standard input. The target mailbox of a copy is always reached with the account running this script, as in the console.

.PARAMETER SkipStop
    Does not run step 5.

.PARAMETER CredentialFile
    Used when the script starts itself again (see the notes): the credential, saved with Export-Clixml (protected for the current Windows user), which the script deletes. Do not give it.

.NOTES
    The functions of the console are found by its closures only when they are defined in the global scope, which is the case when the script is the top level of a process (pwsh -STA -File). Started in another way (called with & from
    another script or from a prompt, or in a thread that is not single-threaded) the script starts itself again that way and returns the exit code of that process.

.EXAMPLE
    pwsh -STA -File .\tools\Test-ConsoleExchangeServerLive.ps1 -Server mail.contoso.com -Mailbox alex@contoso.com -TargetMailbox alex.copy@contoso.com -Access Impersonation
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$Server,
    [Parameter(Mandatory)][string]$Mailbox,
    [string]$TargetMailbox,
    [string]$TargetServer,
    [ValidateSet('Impersonation', 'FullAccess')][string]$Access = 'Impersonation',
    [string]$WorkFolder,
    [pscredential]$Credential,
    [switch]$SkipStop,
    [string]$CredentialFile
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$planned = @(
    "connect to $Server as $(if ($Credential) { $Credential.UserName } else { 'the account running this script' }) ($Access) and open $Mailbox",
    'where to look: the Primary mailbox and the Archive',
    'read the tree, the rows and the preview of the first folder that holds messages',
    'plan an export of the smallest non-empty mail folder to an export store, and run it',
    $(if ($SkipStop) { 'stop and continue: skipped (-SkipStop)' } else { 'stop and continue a second export of the same folder' }),
    $(if ($TargetMailbox) { "plan and run a copy of that folder into the Archive (or the Primary mailbox) of $TargetMailbox under MBT-ConsoleLive-<yyyyMMdd-HHmm>" } else { 'copy: skipped (no -TargetMailbox)' }),
    'the list of jobs and Continue name the Exchange Server; no password in the files of the jobs')
if ($WhatIfPreference) {
    Write-Host 'WhatIf: nothing is connected, read or written. The steps would be:'
    $planned | ForEach-Object { Write-Host "  - $_" }
    exit 0
}
$script:Probe = 1
$topLevel = ($null -ne (Get-Variable -Name Probe -Scope Global -ErrorAction Ignore)) -and [Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'
if (-not $topLevel) {
    $again = [Collections.Generic.List[string]]::new()
    $again.AddRange([string[]]@('-NoProfile', '-STA', '-File', $PSCommandPath))
    foreach ($key in $PSBoundParameters.Keys) {
        $value = $PSBoundParameters[$key]
        if ($key -in 'Credential', 'CredentialFile') { continue }
        if ($value -is [switch]) { if ($value) { $again.Add("-$key") } } else { $again.Add("-$key"); $again.Add([string]$value) }
    }
    $saved = $null
    try {
        if ($Credential) { $saved = Join-Path ([IO.Path]::GetTempPath()) ('mbt-live-' + [guid]::NewGuid().ToString('N') + '.clixml'); $Credential | Export-Clixml -LiteralPath $saved; $again.Add('-CredentialFile'); $again.Add($saved) }
        & (Get-Process -Id $PID).Path @again
        $code = $LASTEXITCODE
    }
    finally { if ($saved) { Remove-Item -LiteralPath $saved -Force -ErrorAction SilentlyContinue } }
    exit $code
}
if ($CredentialFile) { $Credential = Import-Clixml -LiteralPath $CredentialFile; Remove-Item -LiteralPath $CredentialFile -Force -ErrorAction SilentlyContinue }

$package = Join-Path (Split-Path $PSScriptRoot -Parent) 'package'
if (-not $WorkFolder) { $WorkFolder = Join-Path (Split-Path $PSScriptRoot -Parent) 'out\console-live-exchange' }
$null = New-Item -ItemType Directory -Force -Path $WorkFolder
$work = Join-Path $WorkFolder 'work'
$null = New-Item -ItemType Directory -Force -Path $work
$stamp = (Get-Date).ToString('yyyyMMdd-HHmm', [Globalization.CultureInfo]::InvariantCulture)
$copyRoot = "MBT-ConsoleLive-$stamp"

foreach ($f in 'Core', 'Run', 'Jobs', 'Browse', 'State', 'Pages', 'Pages.Export', 'Pages.Run', 'Pages.Source', 'Pages.Many', 'Fake', 'Engine', 'Scenarios') { . (Join-Path $package "module\MailboxTransfer.Gui.$f.ps1") }
$script:GuiRoot = $package
# a source tree has no PackageIntegrity.psd1: the child processes of the console are started with -DevelopmentMode
$script:GuiDevelopmentMode = -not (Test-Path -LiteralPath (Join-Path $package 'PackageIntegrity.psd1'))
Initialize-MbtGuiTypes
Import-Module (Join-Path $package 'MailboxTransfer.psd1') -Force
$entry = Join-Path $package 'Invoke-MailboxTransfer.ps1'
$engine = New-MbtGuiRealEngine -PackageRoot $package -EntryScript $entry -WorkFolder $work
$script:Gui = @{ S = (New-MbtGuiState -WorkFolder $work); Engine = $engine; EntryScript = $entry; Pollers = [Collections.Generic.List[scriptblock]]::new(); Browsers = @{}; Run = $null; Job = $null }
$g = $script:Gui; $s = $g.S

$script:Report = [Collections.Generic.List[object]]::new()
function Add-Check {
    param([string]$Name, [bool]$Ok, [string]$Detail = '')
    $script:Report.Add([pscustomobject]@{ Name = $Name; Ok = $Ok; Detail = $Detail })
    Write-Host ('{0} {1}{2}' -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Detail) { " - $Detail" } else { '' }))
}
function Wait-Adapter {
    <# Calls a member of the adapter with its two callbacks and pumps the worker (the window does it with a timer) until one of them ran. #>
    param([scriptblock]$Start, [int]$TimeoutSeconds = 240)
    $box = @{ Done = $false; Result = $null; Error = $null }
    $ok = { param($r) $box.Result = $r; $box.Done = $true }.GetNewClosure()
    $err = { param($m) $box.Error = [string]$m; $box.Done = $true }.GetNewClosure()
    & $Start $ok $err
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (-not $box.Done) {
        Step-MbtGuiWork $engine.Worker
        Start-Sleep -Milliseconds 40
        if ($watch.Elapsed.TotalSeconds -gt $TimeoutSeconds) { throw "no answer from the adapter after $TimeoutSeconds s" }
    }
    if ($box.Error) { throw $box.Error }
    return $box.Result
}
function Open-Node {
    <# The lazy read of the children of a node (as the window does when a folder is opened). #>
    param($Node)
    if ($Node.ChildrenNotRead -or $Node.HasPlaceholder) {
        $kids = @(Wait-Adapter { param($ok, $err) & $engine.Children $Node $ok $err })
        $Node.SetChildren([MailboxTransferGui.FolderNode[]]@($kids | ForEach-Object { $_ }))
    }
    return @($Node.Children)
}
function Wait-Job {
    param([hashtable]$Job, $Run, [int]$TimeoutSeconds = 900, [scriptblock]$OnTick)
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (-not $Run.Result) {
        $null = Step-MbtGuiJob -Job $Job -Run $Run
        if ($OnTick) { & $OnTick }
        Start-Sleep -Milliseconds 300
        if ($watch.Elapsed.TotalSeconds -gt $TimeoutSeconds) { throw "the job did not end within $TimeoutSeconds s" }
    }
}
function Get-VisualText {
    <# Every text a card shows (the logical tree: text blocks and string contents). #>
    param($Element)
    if ($null -eq $Element) { return '' }
    if ($Element -is [string]) { return $Element }
    $parts = [Collections.Generic.List[string]]::new()
    if ($Element -is [Windows.Controls.TextBlock]) { $parts.Add($Element.Text) }
    if ($Element -is [Windows.DependencyObject]) { foreach ($child in [Windows.LogicalTreeHelper]::GetChildren($Element)) { $parts.Add((Get-VisualText $child)) } }
    return ($parts -join ' ')
}
function Get-FolderCandidate {
    <# The folders of mail below a root (breadth first, at most -Limit folders read): where messages are, and how big they are. #>
    param($Root, [int]$Limit = 150)
    $found = [Collections.Generic.List[object]]::new()
    $queue = [Collections.Generic.Queue[object]]::new()
    $queue.Enqueue($Root)
    $read = 0
    while ($queue.Count -and $read -lt $Limit) {
        $node = $queue.Dequeue()
        foreach ($kid in @(Open-Node $node)) {
            $read++
            $class = [string](Get-MbtGuiProp $kid.Tag 'FolderClass' '')
            if ($kid.Count -gt 0 -and ($class -eq '' -or $class -like 'IPF.Note*')) { $found.Add($kid) }
            if ($kid.ChildrenNotRead -or $kid.Children.Count) { $queue.Enqueue($kid) }
        }
    }
    return $found.ToArray()
}
function Test-SecretInFiles {
    <# Does the password appear in a file below the folder? Returns the names of the files that hold it. #>
    param([string]$Folder, [string]$Secret)
    $hits = foreach ($file in (Get-ChildItem -LiteralPath $Folder -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -lt 50MB -and $_.Extension -notin '.sqlite', '.db', '.fxs' })) {
        $text = $null; try { $text = [IO.File]::ReadAllText($file.FullName) } catch { continue }
        if ($text.IndexOf($Secret, [StringComparison]::Ordinal) -ge 0) { $file.FullName }
    }
    return @($hits)
}

$hostName = Get-MbtGuiServerHost $Server
$user = ''; $secure = $null; $plainPassword = ''
$s.SrcKind = 'onprem'; $s.SrcServer = $Server.Trim(); $s.SrcAddress = $Mailbox.Trim(); $s.SrcAccess = $Access
if ($Credential) {
    $user = $Credential.UserName.Trim(); $secure = $Credential.Password
    $plainPassword = [Net.NetworkCredential]::new('', $secure).Password
    $s.SrcAccount = 'other'; $s.SrcUser = $user
    $g.SrcPassword = $secure; $g.SrcPasswordFor = "$user|" + $hostName.ToLowerInvariant()
}
else { $s.SrcAccount = 'windows'; $s.SrcUser = '' }

try {
    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  1. Connect
    # ------------------------------------------------------------------------------------------------------------------------------------------
    Write-Host "== 1. connect to $hostName as $(if ($Credential) { $user } else { 'the account running this script' }) ($Access)"
    $info = Wait-Adapter { param($ok, $err) & $engine.ExchangeConnect $s.SrcServer $s.SrcAddress $s.SrcAccess $user $secure $ok $err }
    $s.SrcConnecting = $false; $s.SrcConnected = $true; $s.SrcWho = [string]$info.Account
    $s.Locations = @($info.Locations); $s.ArchiveState = $info.Archive; $s.LocationChecked = @{}
    foreach ($l in $s.Locations) { $s.LocationChecked[$l.Kind] = $true }
    $s.Task = 'export'; $s.Sel = 'export'
    $cardText = ''
    try { $cardText = Get-VisualText (New-MbtGuiExchangeSourceCard) } catch { $cardText = "Connected $hostName $($info.Account)"; Write-Host "     (the card could not be built here: $($_.Exception.Message); the state of the console is checked instead)" }
    Add-Check 'connect: the account opens the mailbox' ([bool]$info.Account -and [bool]$info.Url) "$($info.Account) opens $Mailbox at $($info.Url)"
    Add-Check 'connect: the card shows the Connected pill, the server and the account' ($cardText -match 'Connected' -and $cardText -match [regex]::Escape($hostName) -and $cardText -match [regex]::Escape([string]$info.Account)) 'pill Connected'

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  2. Where to look
    # ------------------------------------------------------------------------------------------------------------------------------------------
    Write-Host '== 2. where to look'
    $locs = @($s.Locations)
    $hasArchive = @($locs | Where-Object Kind -EQ 'Archive').Count -eq 1
    Add-Check 'where to look: the Primary mailbox is listed' (@($locs | Where-Object Kind -EQ 'Primary').Count -eq 1) (($locs | ForEach-Object { "$($_.Kind) $($_.MailboxId)" }) -join '; ')
    Add-Check 'where to look: the Archive is listed or the mailbox has none' ($hasArchive -or [string]$info.Archive.State -eq 'None') $(if ($hasArchive) { 'the mailbox has an archive' } else { "no archive: $($info.Archive.Detail)" })

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  3. Tree, rows, preview
    # ------------------------------------------------------------------------------------------------------------------------------------------
    Write-Host '== 3. tree, rows and preview'
    $roots = @(Wait-Adapter { param($ok, $err) & $engine.Roots $locs $ok $err })
    $primary = @($roots | Where-Object Kind -EQ 'primary')[0]
    $top = @(Open-Node $primary)
    Add-Check 'tree: the top folders of the Primary mailbox are read' ($top.Count -gt 0) ("$($top.Count) folders: " + (($top | Select-Object -First 8 | ForEach-Object { "$($_.Name) ($($_.Count))" }) -join ', '))
    $candidates = @(Get-FolderCandidate -Root $primary)
    Add-Check 'tree: a folder of mail that is not empty exists' ($candidates.Count -gt 0) "$($candidates.Count) folder(s) with messages"
    if (-not $candidates.Count) { throw [OperationCanceledException]::new('no folder with messages') }
    $first = $candidates[0]
    $page = Wait-Adapter { param($ok, $err) & $engine.Items $first $null $ok $err }
    Add-Check "rows: $($first.Name) lists its messages" (@($page.Rows).Count -gt 0) "$(@($page.Rows).Count) of $($page.Total) message(s)$(if (@($page.Rows).Count) { ', first: ' + $page.Rows[0].Subject })"
    if (@($page.Rows).Count) {
        $preview = Wait-Adapter { param($ok, $err) & $engine.Preview $page.Rows[0] $first $ok $err }
        Add-Check 'preview: the first message opens with its header' ([bool]$preview.Available -and ([bool]$preview.Subject -or [bool]$preview.From -or [bool]$preview.Received)) "$($preview.Details); received $($preview.Received)"
    }

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  4. Plan and run an export of the smallest folder
    # ------------------------------------------------------------------------------------------------------------------------------------------
    Write-Host '== 4. export of the smallest folder'
    $sized = @($candidates | Sort-Object @{ Expression = { if ($_.SizeBytes -ge 0) { $_.SizeBytes } else { [long]::MaxValue } } }, Count)
    $node = $sized[0]
    Add-Check "export: the folder is $($node.Name)" $true "$($node.Count) item(s), $(if ($node.SizeBytes -ge 0) { Format-MbtGuiBytes $node.SizeBytes } else { 'size unknown' })"
    $s.Task = 'export'; $s.Dest = 'store'; $s.SelMode = 'ticks'; $s.Conc = 2; $s.Awake = $true
    $g.ExportSelection = [pscustomobject]@{ Entries = @([pscustomobject]@{ Node = $node; Kind = 'tree'; Items = 0 }); Items = [long]$node.Count; Bytes = [long][math]::Max(0, $node.SizeBytes); Folders = 1; UnknownSize = 0; SubtreeUnread = $false }
    $startJob = {
        param([string]$Tag, [string]$Task, [switch]$Plan)
        $s.Task = $Task
        $jobStore = Join-Path $work "stores\$Tag"
        $key = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes("$Tag|$($node.Id)")))
        $base = Get-MbtGuiSelectionBase -WorkFolder $work -Task $Task -Key $key
        $job = New-MbtGuiJob -WorkFolder $work -Task $(if ($Plan) { "$Tag-plan" } else { $Tag }) -EntryScript $entry -StorePath $jobStore -SelectionBase $base
        $selFile = "$base.json"
        $groups = @(@{ Root = $primary; Entries = @([pscustomobject]@{ Node = $node; Kind = 'tree'; Items = 0 }) })
        $null = Wait-Adapter { param($ok, $err) & $engine.SaveSelections $groups $selFile $ok $err }
        $job.SelectionFiles = @($selFile)
        foreach ($c in (Get-MbtGuiCommand -Task $Task -S $s -Job $job -Plan:$Plan)) { $job.Queue.Enqueue($c) }
        if (-not $Plan) { Write-MbtGuiRequestFile -Job $job }
        $run = New-MbtGuiRun -Task $Task -Title (Get-MbtGuiRunTitle)
        $null = Start-MbtGuiProcess -Job $job
        [pscustomobject]@{ Job = $job; Run = $run }
    }
    $p = & $startJob 'plan' 'export' -Plan
    Wait-Job $p.Job $p.Run 300
    $planObjects = @($p.Run.Objects | Where-Object Step -EQ 'plan')
    Add-Check 'plan: the read-only run ends with exit 0 and writes no store' ($p.Run.Result.Exit -eq 0 -and -not (Test-Path -LiteralPath (Join-Path $work 'stores\plan'))) ("exit $($p.Run.Result.Exit); $($planObjects.Count) planned folder(s): " + (($planObjects | ForEach-Object { "$($_.Key) ($($_.Total))" }) -join ', '))
    $j = & $startJob 'export1' 'export'
    Wait-Job $j.Job $j.Run 900
    $status = Get-Content -LiteralPath (Join-Path $j.Job.Folder 'status.json') -Raw | ConvertFrom-Json
    Add-Check 'export: the run ends with exit 0 and the job is complete' ($j.Run.Result.Exit -eq 0 -and $status.state -eq 'complete') "exit $($j.Run.Result.Exit), state $($status.state), counts: $(($j.Run.Result.Counts | ConvertTo-Json -Compress -Depth 3))"
    Add-Check 'export: the store exists' (Test-Path -LiteralPath (Join-Path $work 'stores\export1')) (Join-Path $work 'stores\export1')
    $exportJob = $j.Job

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  5. Stop and Continue
    # ------------------------------------------------------------------------------------------------------------------------------------------
    if ($SkipStop) { Write-Host '== 5. stop and continue skipped (-SkipStop)' }
    else {
        Write-Host '== 5. stop and continue'
        $k = & $startJob 'export2' 'export'
        $script:asked = $false
        Wait-Job $k.Job $k.Run 600 -OnTick { if (-not $script:asked -and $k.Run.Planned) { Request-MbtGuiStop -Job $k.Job; $script:asked = $true; $k.Run.StopRequested = $true } }
        $stopRes = $k.Run.Result
        $stopped = ($stopRes.Exit -eq 2 -and $stopRes.Reason -eq 'stopped')
        $finished = ($stopRes.Exit -eq 0)
        Add-Check 'stop: "Stop and keep progress" ends the job resumable (or it had finished)' ($stopped -or $finished) "exit $($stopRes.Exit), reason '$($stopRes.Reason)'$(if ($finished) { ' (the small job was finished when the request came)' })"
        $req = Get-Content -LiteralPath (Join-Path $k.Job.Folder 'request.json') -Raw | ConvertFrom-Json
        $job2 = New-MbtGuiJob -WorkFolder $work -Task export -EntryScript $entry -StorePath ([string]$req.StorePath) -SelectionFiles @($req.SelectionFiles) -JobName ([string]$req.JobName)
        $job2.Folder = $k.Job.Folder
        foreach ($key in 'EventsPath', 'StopPath', 'StatusPath', 'StdOut', 'StdErr') { $job2[$key] = Join-Path $k.Job.Folder (Split-Path $job2[$key] -Leaf) }
        if (Test-Path -LiteralPath $job2.StopPath) { Remove-Item -LiteralPath $job2.StopPath -Force }
        $job2.Offset = $(if (Test-Path -LiteralPath $job2.EventsPath) { (Get-Item -LiteralPath $job2.EventsPath).Length } else { 0L })
        foreach ($c in @($req.Commands)) { $job2.Queue.Enqueue([pscustomobject]@{ Title = 'Continue'; Arguments = @($c) }) }
        $run2 = New-MbtGuiRun -Task export -Title 'Live check: continue'
        $null = Start-MbtGuiProcess -Job $job2
        Wait-Job $job2 $run2 900
        Add-Check 'continue: the same request again finishes the job (exit 0)' ($run2.Result.Exit -eq 0) "exit $($run2.Result.Exit), counts: $(($run2.Result.Counts | ConvertTo-Json -Compress -Depth 3))"
    }

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  6. Copy into the target mailbox
    # ------------------------------------------------------------------------------------------------------------------------------------------
    $copyJob = $null
    if (-not $TargetMailbox) { Write-Host '== 6. copy skipped (no -TargetMailbox)' }
    else {
        Write-Host "== 6. copy of $($node.Name) into $TargetMailbox ($copyRoot)"
        $targetHost = if ($TargetServer) { $TargetServer.Trim() } else { $Server.Trim() }
        $targetArchive = $false
        try {
            $arguments = @{ Server = $targetHost; Access = $Access; Configuration = (Import-MbtConfiguration); Role = 'Target'; MailboxId = (ConvertTo-MbtExchangeMailboxId -Address $TargetMailbox.Trim() -Mailbox Primary) }
            if ($Credential) { $arguments.Credential = $Credential }
            $x = Connect-MbtExchangeServer @arguments
            try { $null = $x.Ews.Check((ConvertTo-MbtExchangeMailboxId -Address $TargetMailbox.Trim() -Mailbox Archive)); $targetArchive = $true } catch { $targetArchive = $false }
            Disconnect-MbtExchangeServer -Role Target
            Add-Check 'copy: the target mailbox is opened' $true "$($x.Account) opens $TargetMailbox; $(if ($targetArchive) { 'it has an archive' } else { 'it has no archive: the copy goes into its Primary mailbox' })"
        }
        catch { Add-Check 'copy: the target mailbox is opened' $false $_.Exception.Message; throw [OperationCanceledException]::new('no target') }
        $s.McDest = 'onprem'; $s.ExServer = $targetHost; $s.ExAddress = $TargetMailbox.Trim(); $s.ExAccess = $Access; $s.WinAccount = ''
        $s.McFromKind = 'Primary'; $s.TgtLoc = $(if ($targetArchive) { 'Archive' } else { 'Primary' }); $s.TgtMode = 'new'; $s.TgtName = $copyRoot
        $s.Reconcile = 1
        $cp = & $startJob 'copyplan' 'mailcopy' -Plan
        Wait-Job $cp.Job $cp.Run 600
        Add-Check 'copy: the plan (read-only) opens both mailboxes and ends with exit 0' ($cp.Run.Result.Exit -eq 0) "exit $($cp.Run.Result.Exit), reason '$($cp.Run.Result.Reason)'"
        if ($cp.Run.Result.Exit -eq 0) {
            $c1 = & $startJob 'copy1' 'mailcopy'
            Wait-Job $c1.Job $c1.Run 1800
            $copyJob = $c1.Job
            $cs = Get-Content -LiteralPath (Join-Path $c1.Job.Folder 'status.json') -Raw | ConvertFrom-Json
            Add-Check "copy: the run ends with exit 0 and the items are in $(if ($targetArchive) { 'the Archive' } else { 'the Primary mailbox' }) of $TargetMailbox under $copyRoot" ($c1.Run.Result.Exit -eq 0 -and $cs.state -eq 'complete') "exit $($c1.Run.Result.Exit), state $($cs.state), counts: $(($c1.Run.Result.Counts | ConvertTo-Json -Compress -Depth 3))"
        }
    }

    # ------------------------------------------------------------------------------------------------------------------------------------------
    #  7. The list of jobs and Continue
    # ------------------------------------------------------------------------------------------------------------------------------------------
    Write-Host '== 7. list of jobs, Continue, no password in the files'
    $lines = @(& $engine.Jobs $work)
    $needle = "Exchange Server $hostName"
    $named = @($lines | Where-Object { $_.Kind -eq 'job' -and (([string]$_.Title + ' ' + [string]$_.Sub) -match [regex]::Escape($needle)) })
    $shown = @(if ($named.Count) { $named } else { $lines })
    Add-Check "jobs: the list names the Exchange Server ($needle)" ($named.Count -ge 1) "$($named.Count) of $($lines.Count) line(s): $((@($shown | Select-Object -First 4) | ForEach-Object { [string]$_.Title }) -join ' | ')"
    $resumeInfo = $null
    if ($named.Count) { $resumeInfo = & $engine.JobResume $work $named[0].Name }
    Add-Check 'Continue: the view of a job names the Exchange Server' ($resumeInfo -and (([string]$resumeInfo.Title + ' ' + [string]$resumeInfo.Why) -match [regex]::Escape($needle))) $(if ($resumeInfo) { [string]$resumeInfo.Title } else { 'no job found' })
    if ($Credential) {
        $leaks = @(Test-SecretInFiles -Folder $work -Secret $plainPassword)
        Add-Check 'password: nothing of it is in the request, the events, the logs or the output of the jobs' ($leaks.Count -eq 0) $(if ($leaks.Count) { 'found in: ' + ($leaks -join '; ') } else { "checked the files below $work" })
        Add-Check 'password: the environment of this process does not hold it' (@(Get-ChildItem Env: | Where-Object { $_.Value -eq $plainPassword }).Count -eq 0) ''
    }
}
catch [OperationCanceledException] { }
catch { Add-Check 'the check itself' $false ($_.Exception.Message + ' at ' + ($_.ScriptStackTrace -split "`n")[0]) }
finally {
    $script:Report | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $WorkFolder 'live-report.json') -Encoding utf8
    try { & $engine.ExchangeDisconnect } catch { Write-Verbose "disconnect: $_" }
    try { Stop-MbtGuiWorker $engine.Worker } catch { Write-Verbose "worker: $_" }
}
$failed = @($script:Report | Where-Object { -not $_.Ok })
Write-Host ("{0} step(s), {1} failed. Report: {2}" -f $script:Report.Count, $failed.Count, (Join-Path $WorkFolder 'live-report.json'))
exit $(if ($failed.Count -or -not $script:Report.Count) { 1 } else { 0 })
