#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the real engine adapter (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    The same members as the fake engine (MailboxTransfer.Gui.Fake.ps1), over the module. In the console's own process, on one worker runspace (the
    sign-in session lives there): sign in, locations, browse (folders, messages, preview), selection files, the look into a PST or a store.
    Long work (export, PST write, import, check, repair) runs in a child pwsh: Gui.Jobs.ps1. Every call answers through callbacks that run on the
    UI thread. A feature the engine does not have (PST import, EML export and import, shared mailboxes) is reported by Capability and shown
    "coming in this version" by the pages; with the merged engine every one of them is there.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

function ConvertTo-MbtGuiFolderNode {
    <# BrowseFolder objects of the engine to nodes of the tree. #>
    param([object[]]$Folders)
    $glyphs = @{ inbox = 'mail'; sentitems = 'send'; drafts = 'pencil'; calendar = 'cal'; contacts = 'people'; deleteditems = 'trash'; archive = 'archive' }
    foreach ($f in $Folders) {
        $n = [MailboxTransferGui.FolderNode]::new([string]$f.Id, [string]$f.DisplayName, [long]$f.TotalItemCount, [long]$f.SizeBytes)
        $wk = [string]$f.WellKnownName
        $gname = if ($wk -and $glyphs.ContainsKey($wk.ToLowerInvariant())) { $glyphs[$wk.ToLowerInvariant()] } else { 'folder' }
        $n.Glyph = Get-MbtGlyph $gname
        $n.Tag = $f
        if ($f.Recoverable -and $f.Path -eq [MailboxTransfer.RecoverableItems]::TopName) { $n.IsRecoverable = $true; $n.Glyph = Get-MbtGlyph 'trash'; $n.Sub = 'Deleted mail that Exchange still keeps' }
        if ($f.MoveText) { $n.Sub = [string]$f.MoveText }
        if ($f.State -eq 'ContentNotAvailable') { $n.Dim = $true; $n.Sub = 'Not ready: Microsoft is still moving this folder' }
        if ($f.ChildFolderCount -gt 0) { $n.MarkNotRead() }
        $n
    }
}

function ConvertTo-MbtGuiMessageRow {
    param($Item, [bool]$HeadersOnly)
    $r = [MailboxTransferGui.MessageRow]::new()
    $r.Id = [string]$Item.Id; $r.Tag = $Item
    $r.SizeBytes = [long]$Item.Size; $r.SizeText = Format-MbtGuiBytes $Item.Size
    $d = if ($Item.Received) { $Item.Received } elseif ($Item.Created) { $Item.Created } else { $null }
    $r.DateText = if ($d) { Format-MbtGuiLocalTime $d } else { '' }
    if ($d) { $r.When = [datetimeoffset]$d }
    if ($HeadersOnly -or -not $Item.HasDetails) {
        $r.From = '(sender not available)'; $r.Subject = '(subject not available before export)'; $r.SubjectNa = $true
    } else {
        $r.From = if ($Item.FromName) { [string]$Item.FromName } else { [string]$Item.FromAddress }
        $r.Address = [string]$Item.FromAddress
        $r.Subject = if ($Item.Subject) { [string]$Item.Subject } else { '(no subject)' }
        $r.HasAttachment = [bool]$Item.HasAttachments
    }
    return $r
}

function New-MbtGuiRealEngine {
    <# The adapter over the module. #>
    param([Parameter(Mandatory)][string]$PackageRoot, [Parameter(Mandatory)][string]$EntryScript, [string]$WorkFolder)
    $modulePath = Join-Path $PackageRoot 'MailboxTransfer.psd1'
    Import-Module -Name $modulePath -Force -ErrorAction Stop
    $capObj = Get-MbtCapability -EntryScript $EntryScript
    $cap = @{}
    foreach ($p in $capObj.PSObject.Properties) { if ($p.Value -is [bool]) { $cap[$p.Name] = $p.Value } }
    $worker = New-MbtGuiWorker -ModulePath $modulePath
    $e = [ordered]@{ Name = 'Real'; Worker = $worker; Capability = $cap; PackageRoot = $PackageRoot; EntryScript = $EntryScript; State = @{} }

    $e.Readiness = { param($Work)
        $lights = [Collections.Generic.List[object]]::new()
        $ps = $PSVersionTable.PSVersion
        $lights.Add(@{ Name = 'PowerShell 7.6 or later'; Detail = $ps.ToString(); Ok = ($ps -ge [version]'7.6') })
        $msal = $null; try { $msal = Find-MbtMsal } catch { $msal = $null }
        $window = $null; if ($msal) { try { $window = Get-MbtWindowsSignIn } catch { $window = $null } }
        $msalDetail = if (-not $msal) { 'not found: see the guide, "Start here"' }
        elseif ($window -and $window.Available) { 'found; the Windows sign-in window is available' }
        elseif ($window) { "found; the Windows sign-in window is not available ($($window.Reason)): a code is used instead" }
        else { 'found' }
        $lights.Add(@{ Name = 'Sign-in component (MSAL)'; Detail = $msalDetail; Ok = [bool]$msal })
        $folder = if ($Work) { $Work } else { $WorkFolder }
        $wf = Get-MbtWorkFolderStatus -Path $folder
        $bytes = if (Get-Command Format-MbtGuiBytes -ErrorAction SilentlyContinue) { 'Format-MbtGuiBytes' } else { 'Format-MbtBytes' }
        $wfDetail = if ($wf.Problem) { "$($wf.Path) $($wf.Problem)" } elseif ($null -ne $wf.FreeBytes) { "$($wf.Path) - $(& $bytes $wf.FreeBytes) free" } else { "$($wf.Path) - free space unknown" }
        $lights.Add(@{ Name = 'Work folder'; Detail = $wfDetail; Ok = $wf.Ok })
        $configProblem = $null
        try { $null = Import-MbtConfiguration } catch { $configProblem = $_.Exception.Message }
        $lights.Add(@{ Name = 'Configuration file'; Detail = $(if ($configProblem) { "cannot be read: $configProblem" } else { 'read' }); Ok = (-not $configProblem) })
        $net = [Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()
        $lights.Add(@{ Name = 'Network connection'; Detail = $(if ($net) { 'a connection is present' } else { 'no connection found' }); Ok = $net })
        $blocked = $false; try { $blocked = [bool](Get-Item -LiteralPath $PackageRoot -Stream Zone.Identifier -ErrorAction SilentlyContinue) -or [bool](Get-Item -LiteralPath $EntryScript -Stream Zone.Identifier -ErrorAction SilentlyContinue) } catch { }
        if ($blocked) { $lights.Add(@{ Name = 'Files unblocked'; Detail = 'Windows blocked a file of this tool. Unblock the folder (see the guide, "Start here").'; Ok = $false }) }
        [pscustomobject]@{ Lights = $lights.ToArray() }
    }.GetNewClosure()

    $e.Jobs = {
        param($Work)
        # a batch is one line (its numbers, Continue and its report); the jobs of a batch that is complete are not listed one by one, the jobs of a batch that is not
        # complete are listed with the name of the batch, three at most. The lines of the jobs that are not finished come first, then the finished ones (Finished = $true).
        $batches = @(Get-MbtBatchList -WorkFolder $Work -Limit 20)
        $lines = [Collections.Generic.List[object]]::new()
        foreach ($b in $batches) {
            $sub = '{0} of {1} {2} complete' -f (Format-MbtNumber $b.Complete), (Format-MbtNumber $b.Total), $(if ($b.Mode -ne 'Export') { 'import' + $(if ($b.Total -eq 1) { '' } else { 's' }) } elseif ($b.Total -eq 1) { 'mailbox' } else { 'mailboxes' })
            if ($b.Partial + $b.Running) { $sub += ', {0} not complete' -f (Format-MbtNumber ($b.Partial + $b.Running)) }
            if ($b.Failed) { $sub += ', {0} failed' -f (Format-MbtNumber $b.Failed) }
            if ($b.Pending) { $sub += ', {0} not started' -f (Format-MbtNumber $b.Pending) }
            if ($b.Alive) { $sub += '. Running now, in another window or process.' }
            $lines.Add([pscustomobject]@{ Task = 'batch'; Kind = 'batch'; Title = "$(if ($b.Mode -ne 'Export') { 'Import batch' } else { 'Batch' }) $($b.Id)"; Sub = $sub; Sub2 = ''; State = $(if ($b.State -eq 'complete' -and -not $b.Failed) { 'ok' } else { 'warn' }); Button = 'Open the report'; Folder = $b.Folder; Report = $b.Report; Batch = $b.Id; Name = $b.Id; Finished = ($b.State -eq 'complete'); CanContinue = ($b.State -ne 'complete' -and -not $b.Alive); Alive = $b.Alive })
        }
        $finished = @($(foreach ($b in @(Get-MbtBatchList -WorkFolder $Work -Limit 1000 | Where-Object { $_.State -eq 'complete' })) { $b.Jobs }))
        $listing = Get-MbtJobListing -WorkFolder $Work -FinishedLimit 50 -ExcludeFolder $finished
        $ofBatch = 0
        foreach ($j in @($listing.Unfinished) + @($listing.Finished)) {
            if ($j.Batch -and $ofBatch -ge 3) { continue }
            if ($j.Batch) { $ofBatch++ }
            $isDone = [string]$j.EffectiveState -eq 'complete'
            $state = switch ([string]$j.EffectiveState) { 'complete' { 'ok' } 'error' { 'warn' } 'needs-decision' { 'warn' } default { 'run' } }
            $sub = [string]$j.Why
            if ($j.Batch) { $sub = "batch $($j.Batch) - $sub" }
            $canContinue = (-not $isDone) -and (-not [bool]$j.Alive)
            # a copy started with the application sign-in is continued with it; a copy made as the signed-in user, or between Exchange Servers, is not
            $needsApplication = $true
            if ([string]$j.Task -eq 'mailcopy') { $asked = Read-MbtJobRequest -Folder $j.Folder; if ($asked) { $needsApplication = ([string](Get-MbtJobField $asked 'AuthMode' 'app') -eq 'app') } }
            $lines.Add([pscustomobject]@{ Task = $j.Task; NeedsApplication = $needsApplication; Kind = 'job'; Title = $(if ($j.Title) { $j.Title } else { $j.JobId }); Sub = $sub; Sub2 = [string]$j.Progress; State = $state; Button = $(if ($canContinue) { 'Continue' } else { 'Open' }); Folder = $j.Folder; Name = $j.Name; Batch = $j.Batch; Finished = $isDone; CanContinue = $canContinue; Alive = [bool]$j.Alive })
        }
        # not finished first, every one of them; the batches and the jobs each newest first
        @(@($lines | Where-Object { -not $_.Finished }) + @($lines | Where-Object { $_.Finished }))
    }.GetNewClosure()

    # the list of the task Many mailboxes: read and checked the way the command line does it. Measure: the size of what is imported too, for ten seconds at most (BytesKnown says whether it is all of it)
    $e.ReadList = { param($Request, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Request) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($r)
            $export = $r.Mode -eq 'Export'
            $stamp = [IO.File]::GetLastWriteTimeUtc($r.Path).Ticks
            $how = @{ Path = $r.Path; DefaultLocation = $r.Location; SignedInUser = $r.SignedInUser; AppOnly = (-not $r.SignedInUser) }
            $read = if ($export) { Read-MbtBatchCsv @how -OutputPst $r.Output -StoreBase ([IO.Path]::Combine($r.WorkFolder, 'stores')) -OnPremisesSource:$r.OnPremises }
            else { Read-MbtImportBatchCsv @how -Mode $r.Mode -DefaultTargetRoot $r.TargetRoot -MergeWellKnown:$r.Merge -WorkFolder $r.WorkFolder -OnPremisesTarget:$r.OnPremises }
            $general = [Collections.Generic.List[string]]::new(); $wrong = [Collections.Generic.SortedDictionary[int, string]]::new()
            foreach ($p in $read.Problems) {
                if ($p -match '(?s)^line (\d+): (.*)$') { $n = [int]$Matches[1]; $wrong[$n] = $(if ($wrong.ContainsKey($n)) { $wrong[$n] + ' ' } else { '' }) + $Matches[2] } else { $general.Add($p) }
            }
            $rows = [Collections.Generic.List[MailboxTransferGui.LineRow]]::new()
            foreach ($n in $wrong.Keys) { $rows.Add([MailboxTransferGui.LineRow]@{ Line = $n; Name = "Line $n"; Detail = ''; Place = ''; Job = ''; State = 'problem'; StateText = 'to correct'; Message = $wrong[$n].Substring(0, 1).ToUpperInvariant() + $wrong[$n].Substring(1) }) }
            $good = @($read.Rows | Where-Object { -not $wrong.ContainsKey([int]$_.Line) })
            $sizes = @{}; $known = $true; $first = ''
            $clock = [Diagnostics.Stopwatch]::StartNew()
            foreach ($row in $good) {
                $name = if ($export) { $row.UserPrincipalName } else { $row.Mailbox }
                if (-not $first) { $first = $name }
                $detail = if (-not $export) { $row.Source } elseif ($row.Output) { $row.Output } elseif ($r.Measure) { 'export store' } else { '' }
                $rows.Add([MailboxTransferGui.LineRow]@{ Line = $row.Line; Name = $name; Detail = $detail; Place = $(if ($row.Location -eq 'All') { 'Both' } else { $row.Location }); Job = ''; State = 'ready'; StateText = $(if ($export) { '' } elseif ($row.TargetRoot) { $row.TargetRoot } else { 'same folder names' }); Message = '' })
                # the speed limit is the one of each mailbox: a primary mailbox and its archive are two
                $key = ("$name|$($row.Location)").ToLowerInvariant()
                if (-not $sizes.ContainsKey($key)) { $sizes[$key] = 0L }
                if ($export -or -not $r.Measure -or -not $known) { continue }
                try {
                    $files = if (-not [IO.File]::Exists($row.Source)) { [IO.Directory]::EnumerateFiles($row.Source, $(switch ($r.Mode) { 'ImportPst' { '*.pst' } 'ImportEml' { '*.eml' } default { '*' } }), $(if ($r.Mode -eq 'ImportPst') { 'TopDirectoryOnly' } else { 'AllDirectories' })) }
                    elseif ($r.Mode -eq 'ImportPst') { [MailboxTransfer.PstImportFiles]::PartsOf($row.Source) }
                    else { $row.Source }
                    foreach ($f in $files) { $sizes[$key] += [IO.FileInfo]::new($f).Length; if ($clock.Elapsed.TotalSeconds -gt 10) { $known = $false; break } }
                } catch { $known = $false }
            }
            $total = $sizes.Values | Measure-Object -Sum -Maximum
            [pscustomobject]@{
                Rows = $rows.ToArray(); General = $general.ToArray(); Lines = $good.Count; Wrong = $wrong.Count; First = $first; Stamp = $stamp
                Mailboxes = @($good | ForEach-Object { if ($export) { $_.UserPrincipalName } else { $_.Mailbox } } | Sort-Object -Unique).Count
                Bytes = [long]$(if ($sizes.Count) { $total.Sum } else { 0 }); Largest = [long]$(if ($sizes.Count) { $total.Maximum } else { 0 }); BytesKnown = ($known -and [bool]$r.Measure)
            }
        }
    }.GetNewClosure()

    # a new list: the names of the columns only, one line for each address, or one line for each folder of PST files. OnDone gets Path, Lines, Named and Unread
    $e.MakeList = { param($Request, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Request) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($r)
            if ($r.Kind -eq 'folder') { return (New-MbtImportList -Path $r.Folder -Destination $r.Path -Domain $r.Domain) }
            $rows = @(foreach ($a in $r.Address) { @{ UserPrincipalName = $a } })
            [pscustomobject]@{ Path = (Save-MbtMailboxList -Path $r.Path -Mode $r.Mode -Row $rows); Lines = $rows.Count; Named = $rows.Count; Unread = @() }
        }
    }.GetNewClosure()

    # why a job of the task Many mailboxes cannot have this name, empty when it can
    $e.ListNameProblem = { param($Work, $Name)
        $why = Test-MbtBatchName -Name $Name
        if ($why) { return ($why -replace '^The batch name', 'The name of the job') }
        if ([IO.Directory]::Exists([IO.Path]::Combine($Work, 'batches', $Name))) { return 'A job has this name already. Type another one.' }
        return ''
    }

    # how far each line of a batch is (Lines, for the page), or nothing while the batch has not begun. Ended: no command runs it any more
    $e.ListProgress = { param($Work, $Id, $Ended, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work, $Id, [bool]$Ended) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($work, $id, $ended)
            $now = Get-MbtBatchProgress -WorkFolder $work -Name $id -Ended:$ended
            if ($null -eq $now) { return $null }
            $lines = @(foreach ($r in $now.Rows) { [MailboxTransferGui.LineRow]@{ Line = $r.Line; Name = $r.Name; Detail = $r.Detail; Place = $(if ($r.Place -eq 'All') { 'Both' } else { $r.Place }); Job = $r.Job; State = $r.State; StateText = $r.Text; Message = $r.Message; Percent = $r.Percent } })
            $now | Select-Object -Property * -ExcludeProperty Rows | Add-Member -NotePropertyName Lines -NotePropertyValue $lines -PassThru
        }
    }.GetNewClosure()

    # what Delete would do for a job (and why it would be refused), with the size of the copy store: the worker reads it, the page asks the question
    $e.JobDeleteInfo = { param($Work, $Name, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work, $Name) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($work, $name)
            $job = Find-MbtJob -WorkFolder $work -Name $name
            if (-not $job) { throw "The job $name is not there any more." }
            Get-MbtJobRemovalPlan -WorkFolder $work -Job $job -WithSize
        }
    }.GetNewClosure()

    # the deletion itself (the folder of the job, and the copy store when it was ticked): the engine checks everything again
    $e.JobDelete = { param($Work, $Name, $WithStore, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work, $Name, [bool]$WithStore) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($work, $name, $withStore)
            try { $null = Start-MbtLog -Directory (Join-Path $work 'logs') } catch { Write-Verbose "no log: $_" }
            Remove-MbtJob -WorkFolder $work -Name $name -IncludeStore:$withStore -Confirm:$false
        }
    }.GetNewClosure()

    # what Continue does for a job, for its mode, read from its folder (the Resume view)
    $e.JobResume = { param($Work, $Name)
        $job = Find-MbtJob -WorkFolder $Work -Name $Name
        if (-not $job) { return $null }
        $request = Read-MbtJobRequest -Folder $job.Folder
        $description = Get-MbtJobDescription -Job $job
        $text = Get-MbtJobResumeText -Job $job -Request $request
        [pscustomobject]@{
            Name = $job.Name; Title = $(if ($job.Title) { [string]$job.Title } else { [string]$job.JobId }); Kind = $description.Kind; Reason = [string]$job.Reason; Why = $description.Why; Progress = $description.Progress
            Heading = $text.Heading; Already = $text.Already; Again = $text.Again; From = $text.From; Notes = $text.Notes; Problem = $text.Problem; Started = $job.Started; Updated = $job.Updated
        }
    }.GetNewClosure()

    # "All jobs": the overview page of the work folder, written by the worker; OnDone gets its path
    $e.JobOverview = { param($Work, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script { param($work) Write-MbtJobOverview -WorkFolder $work }
    }.GetNewClosure()

    # the report of a job (report.html in its folder), written by the worker: a job of 50,000 folders takes about a minute; OnDone gets its path
    $e.JobReport = { param($Folder, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Folder) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script { param($folder) Write-MbtJobHtmlReport -Folder $folder }
    }.GetNewClosure()

    # the report of a batch (<work folder>\batches\<batch>\report.html), written by the worker when it is not there yet; OnDone gets its path
    $e.BatchReport = { param($Work, $Id, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work, $Id) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($work, $id)
            $folder = Get-MbtBatchFolder -WorkFolder $work -Name $id
            $batch = Read-MbtBatch -Folder $folder
            if ($null -eq $batch) { throw "The batch $id cannot be read." }
            Write-MbtBatchReport -WorkFolder $work -Batch $batch -Folder $folder
        }
    }.GetNewClosure()

    # when the console starts: the folders of the jobs that are finished and older than Jobs.RetentionDays are removed, in the background; a job that can still be continued never is
    $e.Retention = { param($Work)
        Start-MbtGuiWork -Worker $worker -Arguments @($Work) -OnError { param($message) Write-MbtGuiFault 'job retention' $message } -Script {
            param($work)
            try { $null = Start-MbtLog -Directory (Join-Path $work 'logs') } catch { Write-Verbose "no log: $_" }
            $null = Invoke-MbtJobRetention -WorkFolder $work
        }
    }.GetNewClosure()

    $e.FreeSpace = { param($Path) try { $r = [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($Path)); return ([IO.DriveInfo]::new($r)).AvailableFreeSpace } catch { return $null } }

    # -Silent: only the cached token (no sign-in window, no device code): fails at once when there is none (the live check of tools\Test-ConsoleLive.ps1)
    # the tenant and the application of the configuration (empty: the Sign-in card asks for them)
    $e.SignInSettings = { $c = Import-MbtConfiguration; [pscustomobject]@{ TenantId = [string]$c.Tenant.TenantId; ClientId = [string]$c.Tenant.ClientId; AppTenantId = [string]$c.Auth.AppTenantId; AppClientId = [string]$c.Auth.AppClientId; CertificateThumbprint = [string]$c.Auth.CertificateThumbprint } }
    # the file the values come from: the private local file when there is one (it is read after the shipped file), else the shipped file
    $e.ConfigPath = {
        $local = if ($null -ne $env:MAILBOXTRANSFER_LOCAL_CONFIG) { $env:MAILBOXTRANSFER_LOCAL_CONFIG } else { Join-Path $PackageRoot 'config\MailboxTransfer.config.local.psd1' }
        if ($local -and (Test-Path -LiteralPath $local)) { return $local }
        return (Join-Path $PackageRoot 'config\MailboxTransfer.config.psd1')
    }.GetNewClosure()

    # -TenantId / -ClientId: typed in the Sign-in card when the configuration has none
    # -App: @{ Tenant; ClientId; Thumbprint } signs in as the application with its certificate (no window, no user: $Mailbox is then the mailbox it works on)
    # -ParentWindow: the handle of the console window, which the Windows sign-in window opens over
    $e.WindowSignIn = { Get-MbtWindowsSignIn }
    # -LogFolder: where the log of the sign-in is written (each stage of it); -Cancel: a CancellationTokenSource that ends the wait for the window or the code
    $e.SignIn = { param($Mailbox, $UseCode, $CodeFile, $OnDone, $OnError, $Silent, $TenantId, $ClientId, $App, $ParentWindow, $LogFolder, $Cancel)
        $token = if ($Cancel) { $Cancel.Token } else { [Threading.CancellationToken]::None }
        Start-MbtGuiWork -Worker $worker -Arguments @($Mailbox, [bool]$UseCode, $CodeFile, [bool]$Silent, [string]$TenantId, [string]$ClientId, $App, [long]$ParentWindow, [string]$LogFolder, $token) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($upn, $useCode, $codeFile, $silent, $tenantId, $clientId, $app, $parent, $logFolder, $cancelToken)
            if ($logFolder) { try { $null = Start-MbtLog -Directory $logFolder } catch { Write-Verbose "no log: $_" } }
            $cfg = Import-MbtConfiguration
            if ($app) {
                $session = Connect-MbtGraph -TenantId $app.Tenant -ClientId $app.ClientId -UserPrincipalName $upn -CertificateThumbprint $app.Thumbprint -Configuration $cfg
                $t = $session.Token
                $roles = @($t.Roles)
                # no role at all: the permissions are granted only through Exchange RBAC for Applications, which the token does not show (nothing is reported missing)
                $viaRbac = -not $roles.Count
                $missing = if ($viaRbac) { @() } else { @(Get-MbtMissingAppPermission -Token $t -Mode Import) + @(if (-not ('Mail.Read' -in $roles -or 'Mail.ReadWrite' -in $roles)) { 'Mail.Read' }) }
                return [pscustomobject]@{ Account = $upn; TenantId = $t.TenantId; Scopes = @($t.Scopes); Missing = @($missing | Select-Object -Unique); CanReadMail = ($viaRbac -or 'Mail.Read' -in $roles -or 'Mail.ReadWrite' -in $roles); Access = $(if ($viaRbac) { 'Application (certificate, permissions from Exchange RBAC)' } else { 'Application (certificate, no user)' }) }
            }
            if (-not $tenantId) { $tenantId = [string]$cfg.Tenant.TenantId }
            if (-not $clientId) { $clientId = [string]$cfg.Tenant.ClientId }
            Assert-MbtSignInSettings -TenantId $tenantId -ClientId $clientId
            Write-MbtLog -Level INFO -Message ('console: sign-in asked for {0}, over the console window 0x{1:X}' -f $upn, $parent)
            try {
                $session = Connect-MbtGraph -TenantId $tenantId -ClientId $clientId -UserPrincipalName $upn -DeviceCode:$useCode -DeviceCodeFile $codeFile -ParentWindow $parent -CancellationToken $cancelToken -NoPrompt:$silent -Configuration $cfg
            } catch {
                Write-MbtLog -Level FAIL -Message ('sign-in failed: {0}: {1}' -f $_.Exception.GetType().Name, $_.Exception.Message)
                throw
            }
            $t = $session.Token
            $scopes = @($t.Scopes)
            $canMail = ('Mail.Read' -in $scopes) -or ('Mail.ReadWrite' -in $scopes)
            $missing = @()
            if (-not ('MailboxFolder.Read' -in $scopes -or 'MailboxFolder.ReadWrite' -in $scopes)) { $missing += 'MailboxFolder.Read' }
            if (-not ('MailboxItem.Read' -in $scopes -or 'MailboxItem.ReadWrite' -in $scopes)) { $missing += 'MailboxItem.Read' }
            if (-not ('MailboxItem.ImportExport' -in $scopes)) { $missing += 'MailboxItem.ImportExport (needed to import)' }
            [pscustomobject]@{ Account = $(if ($t.Account) { $t.Account } else { $upn }); TenantId = $t.TenantId; Scopes = $scopes; Missing = $missing; CanReadMail = $canMail; Access = 'Delegated (you, with your rights)' }
        }
    }.GetNewClosure()

    $e.SignOut = { Start-MbtGuiWork -Worker $worker -Script { Disconnect-MbtGraph } }.GetNewClosure()

    # -Shared: the address of a shared mailbox or of another user's mailbox (resolved to its physical id, one location: the primary mailbox of it);
    # -AuxIds: auxiliary archives already known (ids or guids), as the -AuxArchiveMailboxId of the entry script
    # -ArchiveId / -PrimaryId: the mailbox ids typed for this mailbox (Where to look, Setup): they replace the ones of the configuration
    # OnDone gets the locations and, second, what is known about the archive (State Known, None or Unknown; $null for another mailbox read with a delegated sign-in, which is read by its primary mailbox only)
    $e.Locations = { param($Mailbox, $LocationsFile, $OnDone, $OnError, $Shared, $AuxIds, $ArchiveId, $PrimaryId)
        Start-MbtGuiWork -Worker $worker -Arguments @($Mailbox, $LocationsFile, $Shared, $AuxIds, $ArchiveId, $PrimaryId) -OnError $OnError -Script {
            param($upn, $file, $shared, $auxIds, $archiveId, $primaryId)
            # a delegated sign-in reads the Primary of another mailbox only: the service lets it read its own archive and no other
            if ($shared -and -not (Test-MbtAppOnly)) {
                $id = Resolve-MbtMailboxAddress -Address $shared -TenantId (Get-MbtSession).TenantId
                return [pscustomobject]@{ Locations = @(New-MbtBrowseLocation -Kind Primary -MailboxId $id -Source "address $shared"); Archive = $null }
            }
            # the application looks up every place of the address, as for a mailbox of its own
            if ($shared) { $upn = $shared }
            $p = @{ UserPrincipalName = $upn }
            if ($file) { $p.LocationsFile = $file }
            if ($auxIds) { $p.AuxArchiveMailboxId = @($auxIds) }
            # the ids of the configuration (as the entry script uses them) when it is the user of the configuration
            $configured = Get-MbtConfiguredMailboxId -Configuration (Import-MbtConfiguration) -UserPrincipalName $upn
            if ($configured.Primary) { $p.PrimaryMailboxId = $configured.Primary }
            if ($configured.Archive) { $p.ArchiveMailboxId = $configured.Archive }
            if ($primaryId) { $p.PrimaryMailboxId = $primaryId }
            if ($archiveId) { $p.ArchiveMailboxId = $archiveId }
            $archive = $null
            $found = @(Get-MbtBrowseLocation @p -ArchiveStatus ([ref]$archive))
            # Graph gives no mailbox id without User.Read.All: the primary mailbox is then found through the import-export API (its folder listing names the mailbox)
            if (-not @($found | Where-Object Kind -EQ 'Primary')) {
                try { $found = @(New-MbtBrowseLocation -Kind Primary -MailboxId (Resolve-MbtMailboxAddress -Address $upn -TenantId (Get-MbtSession).TenantId) -Source 'address') + $found } catch { Write-Verbose "primary by address: $_" }
            }
            [pscustomobject]@{ Locations = $found; Archive = $archive }
        } -OnDone {
            param($result)
            $answer = @($result)[0]
            $locs = $answer.Locations
            $aux = 0
            $out = foreach ($l in @($locs)) {
                $label = switch ($l.Kind) { 'Primary' { $(if ($Shared) { "Shared mailbox $Shared" } else { 'Primary mailbox' }) } 'Archive' { $(if ($Shared) { "Archive of $Shared" } else { 'Archive' }) } default { $aux++; "Archive (more of it)" } }
                [pscustomobject]@{ Kind = [string]$l.Kind; Label = $label; Hint = $(if ($l.Kind -eq 'AuxArchive') { 'Counts appear as you open folders. Size not given by Microsoft.' } else { 'Counts appear as you open folders.' }); Root = [string]$l.MailboxId; MailboxId = [string]$l.MailboxId; Loc = $l; Filling = ($l.Kind -eq 'AuxArchive') }
            }
            & $OnDone @($out) $answer.Archive
        }.GetNewClosure()
    }.GetNewClosure()

    # The mailbox id typed by the operator (a bare guid or MBX:<guid>@<tenant>, in any case): @{ Ok; Id; Problem }
    $e.ParseMailboxId = { param($Text, $TenantId)
        try { [pscustomobject]@{ Ok = $true; Id = (ConvertTo-MbtMailboxId -Value ([string]$Text) -TenantId ([string]$TenantId)); Problem = '' } }
        catch { [pscustomobject]@{ Ok = $false; Id = ''; Problem = 'This is not a mailbox id. Type the guid, or MBX:<guid>@<tenant>.' } }
    }.GetNewClosure()

    # -IncludeRecoverable: the box "Include deleted items (Recoverable Items)" of the From page; the folders are read as the user opens them, so only Children needs it
    $e.Roots = { param($Locations, $OnDone, $OnError, $IncludeRecoverable)
        $roots = foreach ($l in @($Locations)) {
            $kind = switch ($l.Kind) { 'Primary' { 'primary' } 'Archive' { 'archive' } default { 'aux' } }
            $n = [MailboxTransferGui.FolderNode]::new([string]$l.MailboxId, $l.Label, 0, -1)
            $n.IsRoot = $true; $n.Kind = $kind; $n.Glyph = Get-MbtGlyph $(if ($kind -eq 'primary') { 'person' } else { 'archive' })
            $n.Sub = switch ($kind) { 'primary' { Get-MbtGuiSourceMailbox } 'archive' { 'In-Place Archive' } default { 'Being filled by Microsoft - headers only until exported' } }
            $n.HeadersOnly = ($kind -eq 'aux')
            $n.Tag = @{ Location = $l.Loc }
            $n.MarkNotRead()
            $n
        }
        & $OnDone @($roots)
    }

    $e.Children = { param($Node, $OnDone, $OnError)
        $root = Get-MbtGuiRootNode $Node
        $loc = $root.Tag.Location
        $parent = if ($Node.IsRoot) { $null } else { $Node.Tag }
        if ($root.Kind -in 'pst', 'store', 'eml') { & (Get-MbtGuiCurrent).Engine.SourceChildren $root $Node $OnDone $OnError; return }
        # "Include deleted items": Recoverable Items appear at the first level, with the folders of the default set (Deletions, Purges, Versions, DiscoveryHolds) below them
        $deleted = [bool](Get-MbtGuiCurrent).S.RecoverableItems
        Start-MbtGuiWork -Worker $worker -Arguments @($loc, $parent, $deleted) -OnError $OnError -Script {
            param($loc, $parent, $deleted)
            $p = @{ Location = $loc; Lazy = $true; RecoverableItems = $deleted; RecoverableItemsFolders = [MailboxTransfer.RecoverableItems]::DefaultFolders; Notes = [Collections.Generic.List[string]]::new() }
            if ($parent) { $p.Parent = $parent }
            $folders = @(Get-MbtBrowseFolder @p)
            [pscustomobject]@{ Folders = $folders; Notes = $p.Notes.ToArray() }
        } -OnDone {
            param($result)
            $answer = @($result)[0]
            # Recoverable Items first: a mailbox may have more folders than the tree shows at once
            $nodes = @(ConvertTo-MbtGuiFolderNode $answer.Folders | Sort-Object -Stable { -not $_.IsRecoverable })
            & $OnDone $nodes @($answer.Notes)
        }.GetNewClosure()
    }.GetNewClosure()

    $e.Items = { param($Node, $Token, $OnDone, $OnError)
        $root = Get-MbtGuiRootNode $Node
        if ($root.Kind -in 'pst', 'store', 'eml') { & (Get-MbtGuiCurrent).Engine.SourceItems $root $Node $Token $OnDone $OnError; return }
        $headersOnly = [bool]$root.HeadersOnly
        Start-MbtGuiWork -Worker $worker -Arguments @($root.Tag.Location, $Node.Tag, $Token) -OnError $OnError -Script {
            param($loc, $folder, $token)
            Get-MbtBrowseItem -Location $loc -Folder $folder -Page -PageSize 50 -Token $token
        } -OnDone {
            param($pages)
            $pg = @($pages)[0]
            $rows = @($pg.Items | ForEach-Object { ConvertTo-MbtGuiMessageRow $_ $headersOnly })
            $note = $null; $kind = 'info'
            if ($pg.State -eq 'ContentNotAvailable') { $note = "Not ready. $($pg.StateMessage) The folder is not empty or lost; ask again later."; $kind = 'warn' }
            elseif (@($pg.Notes).Count) { $note = @($pg.Notes) -join "`n" }
            & $OnDone ([pscustomobject]@{ Rows = $rows; Next = $pg.NextToken; Total = $Node.Count; Note = $note; NoteKind = $kind })
        }.GetNewClosure()
    }.GetNewClosure()

    $e.Preview = { param($Row, $Node, $OnDone, $OnError)
        $root = Get-MbtGuiRootNode $Node
        if ($root.Kind -in 'pst', 'store', 'eml') { & (Get-MbtGuiCurrent).Engine.SourcePreview $root $Node $Row $OnDone $OnError; return }
        $label = "$($root.Name) / $($Node.Name)"
        Start-MbtGuiWork -Worker $worker -Arguments @($root.Tag.Location, $Row.Tag) -OnError $OnError -Script {
            param($loc, $item)
            Get-MbtBrowsePreview -Location $loc -Item $item -BodyChars 2000
        } -OnDone {
            param($res)
            $p = @($res)[0]; $h = $p.Header
            $att = @($p.Attachments | ForEach-Object { "$($_.Name)   $(Format-MbtGuiBytes $_.Size)" }) -join "`n"
            & $OnDone ([pscustomobject]@{
                    Subject = [string]$h.Subject; From = [string]$h.FromName; Address = [string]$h.FromAddress; To = (@($p.To | ForEach-Object { $_.ToString() }) -join '; ')
                    Received = (Format-MbtGuiLocalTime $h.Received); Location = $label
                    Details = ('{0} - {1}' -f $h.ItemClass, (Format-MbtGuiBytes $h.Size)); Attachment = $att; Body = $(if ($p.BodyText) { [string]$p.BodyText } else { [string]$p.BodyPreview }); Available = $true })
        }.GetNewClosure()
    }.GetNewClosure()

    # An Exchange Server (on-premises) as the source: signs in as the account (the one running the console when $User is empty), opens the mailbox, and says whether it has an archive.
    # OnDone gets Account, Url, the locations (Primary, and Archive when the mailbox has one, as the browser takes them) and what is known of the archive (State Known or None).
    $e.ExchangeConnect = { param($Server, $Address, $Access, $User, $Password, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Server, $Address, $Access, $User, $Password) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script {
            param($server, $address, $access, $user, $password)
            $arguments = @{ Server = $server; Access = $access; Configuration = (Import-MbtConfiguration); Role = 'Source'; MailboxId = (ConvertTo-MbtExchangeMailboxId -Address $address -Mailbox Primary) }
            if ($user) { $arguments.Credential = [pscredential]::new($user, $password) }
            $x = Connect-MbtExchangeServer @arguments
            $found = [Collections.Generic.List[object]]::new()
            $primaryId = ConvertTo-MbtExchangeMailboxId -Address $address -Mailbox Primary
            $found.Add([pscustomobject]@{ Kind = 'Primary'; Label = 'Primary mailbox'; Hint = 'Counts appear as you open folders.'; Root = $primaryId; MailboxId = $primaryId; Loc = (New-MbtBrowseLocation -Kind Primary -MailboxId $primaryId -Source "Exchange Server $address"); Filling = $false })
            $archiveId = ConvertTo-MbtExchangeMailboxId -Address $address -Mailbox Archive
            $state = 'Known'; $detail = ''
            try { $null = $x.Ews.Check($archiveId) }
            catch {
                $inner = $_.Exception
                while ($inner.InnerException -and -not ($inner -is [MailboxTransfer.GraphException])) { $inner = $inner.InnerException }
                $state = 'None'; $detail = [string]$inner.Message
            }
            if ($state -eq 'Known') { $found.Add([pscustomobject]@{ Kind = 'Archive'; Label = 'Archive'; Hint = 'The In-Place archive. Counts appear as you open folders.'; Root = $archiveId; MailboxId = $archiveId; Loc = (New-MbtBrowseLocation -Kind Archive -MailboxId $archiveId -Source "Exchange Server $address"); Filling = $false }) }
            [pscustomobject]@{ Account = [string]$x.Account; Url = [string]$x.Url; Locations = $found.ToArray(); Archive = [pscustomobject]@{ State = $state; Detail = $detail } }
        }
    }.GetNewClosure()
    $e.ExchangeDisconnect = { Start-MbtGuiWork -Worker $worker -Script { Disconnect-MbtExchangeServer -Role Source } }.GetNewClosure()

    $e.SaveSelection = { param($Root, $Entries, $Path, $OnDone, $OnError)
        $loc = $Root.Tag.Location
        $plain = @($Entries | ForEach-Object { @{ Folder = $_.Node.Tag; Kind = $_.Kind; Items = @($_.Node.PickRows.Values) } })
        Start-MbtGuiWork -Worker $worker -Arguments @($loc, $plain, $Path) -OnDone $OnDone -OnError $OnError -Script {
            param($loc, $entries, $path)
            $sel = New-MbtBrowseSelection -Location $loc
            foreach ($en in $entries) {
                switch ($en.Kind) {
                    'tree' { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder -IncludeSubfolders }
                    'own' { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder }
                    default { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder -Item @($en.Items | ForEach-Object { $_ }) }
                }
            }
            Save-MbtBrowseSelection -Selection $sel -Path $path
        }
    }.GetNewClosure()

    # -Groups: one @{ Root; Entries } per location ticked; they are written as one selection file (one selection per mailbox)
    $e.SaveSelections = { param($Groups, $Path, $OnDone, $OnError)
        $plain = @($Groups | ForEach-Object {
                # the nodes and the rows of a store carry the folder and the item of the selection next to their store key
                $store = $_.Root.Kind -eq 'store'
                @{ Location = $_.Root.Tag.Location; Entries = @($_.Entries | ForEach-Object {
                            @{ Folder = $(if ($store) { $_.Node.Tag.Folder } else { $_.Node.Tag }); Kind = $_.Kind; Items = @($_.Node.PickRows.Values | ForEach-Object { if ($store) { $_.Item } else { $_ } }) }
                        }) }
            })
        Start-MbtGuiWork -Worker $worker -Arguments @($plain, $Path) -OnDone $OnDone -OnError $OnError -Script {
            param($groups, $path)
            $selections = foreach ($group in $groups) {
                $sel = New-MbtBrowseSelection -Location $group.Location
                foreach ($en in $group.Entries) {
                    switch ($en.Kind) {
                        'tree' { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder -IncludeSubfolders }
                        'own' { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder }
                        default { $null = Add-MbtBrowseSelection -Selection $sel -Folder $en.Folder -Item @($en.Items | ForEach-Object { $_ }) }
                    }
                }
                $sel
            }
            Save-MbtBrowseSelectionSet -Selection @($selections) -Path $path
        }
    }.GetNewClosure()

    $e.Plan = { param($Request, $OnDone, $OnError) & $OnDone ([pscustomobject]@{ Ok = $true; Message = '' }) }

    # ---- PST and store, read only -----------------------------------------------------------------------------------------------------------
    $e.OpenSource = { param($Kind, $Path, $OnDone, $OnError, $Split)
        switch ($Kind) { 'pst' { Open-MbtGuiPstSource $Path $OnDone $OnError ([bool]$Split) } 'eml' { Open-MbtGuiEmlSource $Path $OnDone $OnError } default { Open-MbtGuiStoreSource $Path $OnDone $OnError } }
    }
    $e.SourceChildren = { param($Root, $Node, $OnDone, $OnError) & $OnDone @() }
    $e.SourceItems = { param($Root, $Node, $Token, $OnDone, $OnError) Read-MbtGuiSourceItems $Root $Node $Token $OnDone $OnError }
    $e.SourcePreview = { param($Root, $Node, $Row, $OnDone, $OnError) Read-MbtGuiSourcePreview $Root $Node $Row $OnDone $OnError }

    $e.CheckPst = { param($Path, $OnDone, $OnError) Start-MbtGuiPstCheckJob $Path $OnDone $OnError }
    # how many PST files a folder holds, and their size
    $e.CountPst = { param($Path, $OnDone, $OnError)
        Start-MbtGuiWork -Worker $worker -Arguments @($Path) -OnDone { param($res) & $OnDone @($res)[0] }.GetNewClosure() -OnError $OnError -Script { param($path) Measure-MbtPstFolder -Path $path }
    }.GetNewClosure()
    return [pscustomobject]$e
}

#region Looking into a PST or a store ------------------------------------------------------------------------------------------------------------

function Open-MbtGuiPstSource {
    <#
        The folders of a PST, read only. -Split (an import): the first file of a split PST is read with its other parts, as the import takes them, and a folder that is in several parts is shown once.
        Without it, or for a later part, the file named is read alone, and the message says which part it is.
    #>
    param([string]$Path, [scriptblock]$OnDone, [scriptblock]$OnError, [bool]$Split)
    $g = $script:Gui
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { & $OnError 'The file was not found.'; return }
    Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Path, $Split) -OnError $OnError -Script {
        param($path, $split)
        $parts = @([MailboxTransfer.PstImportFiles]::PartsOf($path))
        $files = @([MailboxTransfer.PstImportFiles]::Resolve([string[]]@($path), $split))
        $bytes = 0L
        foreach ($file in $files) { $bytes += [IO.FileInfo]::new($file).Length }
        $answer = @{ Damaged = ''; File = ''; Files = $files.Count; Bytes = $bytes; Parts = $parts.Count; Part = 1 + [Array]::FindIndex([string[]]$parts, [Predicate[string]] { param($x) $x -ieq $files[0] }); First = [IO.Path]::GetFileName($parts[0]); Tree = $null; Items = 0L; Folders = 0 }
        # the tree below "Top of Personal Folders" (what the engine imports and copies); the path of a folder is the one the engine takes in -IncludeFolder
        $top = @{ Id = 'top'; Name = ''; Count = 0L; Path = ''; Kids = [Collections.Generic.List[object]]::new(); Where = [Collections.Generic.List[object]]::new() }
        $byPath = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
        $byPath[''] = $top
        $n = 0
        foreach ($file in $files) {
            $n++
            $why = $null
            if ([MailboxTransfer.PstFileAccess]::Probe($file, [ref]$why) -eq 'Damaged') { $answer.Damaged = $why; $answer.File = [IO.Path]::GetFileName($file); return [pscustomobject]$answer }
            $reader = [MailboxTransfer.PstReader]::Open($file)
            try {
                $topFolder = [MailboxTransfer.PstImportPlanner]::TopFolder($reader)
                if (-not $topFolder) { throw "$([IO.Path]::GetFileName($file)) has no folder tree (no ""Top of Personal Folders"")." }
                $stack = [Collections.Generic.Stack[object]]::new()
                $stack.Push(@{ Folder = $topFolder; Node = $top })
                while ($stack.Count) {
                    $x = $stack.Pop()
                    $x.Node.Count += [long]$x.Folder.ContentCount
                    $answer.Items += [long]$x.Folder.ContentCount
                    $x.Node.Where.Add(@{ Path = $file; Nid = [uint32]$x.Folder.Nid })
                    foreach ($child in $x.Folder.Children) {
                        $name = [MailboxTransfer.PstImportPlanner]::Clean($child.Name)
                        $at = if ($x.Node.Path) { $x.Node.Path + '/' + $name } else { $name }
                        if (-not $byPath.ContainsKey($at)) {
                            $byPath[$at] = @{ Id = "$n-$($child.Nid)"; Name = [string]$child.Name; Count = 0L; Path = $at; Kids = [Collections.Generic.List[object]]::new(); Where = [Collections.Generic.List[object]]::new() }
                            $x.Node.Kids.Add($byPath[$at])
                        }
                        $stack.Push(@{ Folder = $child; Node = $byPath[$at] })
                    }
                }
            } finally { $reader.Dispose() }
        }
        $answer.Tree = $top; $answer.Folders = $byPath.Count
        [pscustomobject]$answer
    } -OnDone {
        param($res)
        $r = @($res)[0]
        if ($r.Damaged) {
            $what = if ($r.Files -gt 1) { "**$($r.File) is damaged:** what the $($r.Files) parts hold cannot be shown." } else { '**This file is damaged:** what it holds cannot be shown.' }
            & $OnDone ([pscustomobject]@{ Ok = $false; Damaged = $true; Level = 'bad'; Message = $what; Tech = $r.Damaged; Items = 0; Bytes = $r.Bytes; Folders = 0; Parts = $r.Files; Roots = @() })
            return
        }
        $alone = $r.Parts -gt $r.Files
        $size = "$(Format-MbtGuiQuantity $r.Files 'part') - $(Format-MbtGuiBytes $r.Bytes)"
        $root = [MailboxTransferGui.FolderNode]::new('pst-root', [IO.Path]::GetFileName($Path), 0, -1)
        $root.IsRoot = $true; $root.Kind = 'pst'; $root.Glyph = Get-MbtGlyph pst
        $root.Sub = "$(if ($alone) { "part $($r.Part) of $($r.Parts) - $(Format-MbtGuiBytes $r.Bytes)" } else { $size }) - read only"
        $root.Tag = @{ Path = $Path; Kind = 'pst' }
        $mk = $null
        $mk = {
            param($d)
            $n = [MailboxTransferGui.FolderNode]::new([string]$d.Id, [string]$d.Name, [long]$d.Count, -1)
            $n.Tag = @{ Where = $d.Where.ToArray(); FolderPath = [string]$d.Path }
            $kids = @($d.Kids | ForEach-Object { & $mk $_ })
            if ($kids.Count) { $n.SetChildren([MailboxTransferGui.FolderNode[]]$kids) }
            $n
        }
        $kids = @($r.Tree.Kids | ForEach-Object { & $mk $_ })
        if ($kids.Count) { $root.SetChildren([MailboxTransferGui.FolderNode[]]$kids) }
        $verdict = if ($alone) {
            "**Part $($r.Part) of $($r.Parts) of a split PST** - $(Format-MbtGuiBytes $r.Bytes) - only this part is taken. " + $(if ($Split) { "To import all the parts, choose $($r.First)." } else { 'Open the other parts the same way.' })
        } else { "**$(Format-MbtGuiQuantity $r.Files 'part') found** - $(Format-MbtGuiBytes $r.Bytes) - the check of the file runs on the next page when you repair it. Reading it here only reads." }
        & $OnDone ([pscustomobject]@{ Ok = $true; Level = $(if ($alone -and $Split) { 'warn' } else { 'ok' }); Message = $verdict; Items = $r.Items; Bytes = $r.Bytes; Folders = $r.Folders; Parts = $r.Files; Roots = @($root) })
    }.GetNewClosure()
}

function Open-MbtGuiStoreSource {
    param([string]$Path, [scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui
    if (-not (Test-Path -LiteralPath (Join-Path $Path 'catalog.db'))) { & $OnError 'There is no export store in this folder (catalog.db is missing).'; return }
    Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Path) -OnError $OnError -Script {
        param($path)
        $store = Open-MbtExportStore -Path $path -ReadOnly
        try {
            $mailboxes = foreach ($m in $store.GetMailboxes()) {
                $folders = @($store.GetFolders($m.Id))
                @{ Id = $m.Id; Kind = [string]$m.Kind; Location = (New-MbtBrowseLocation -Kind ([string]$m.Kind) -MailboxId $m.Id -Source 'Store'); Folders = @($folders | ForEach-Object { @{ Folder = [MailboxTransfer.BrowseFolder]@{ Id = $_.FolderId; Path = $_.Path }; Key = $_.Key; Id = $_.FolderId; Parent = $_.ParentFolderId; Name = $_.DisplayName; Count = [long]$(if ($null -ne $_.SourceItemCount) { $_.SourceItemCount } else { 0 }); Size = [long]$(if ($null -ne $_.SourceSize) { $_.SourceSize } else { -1 }) } }) }
            }
            $status = Get-MbtStoreStatus -Store $store
            [pscustomobject]@{ Mailboxes = @($mailboxes); Status = $status }
        } finally { $store.Dispose() }
    } -OnDone {
        param($res)
        $r = @($res)[0]
        $roots = foreach ($m in $r.Mailboxes) {
            $root = [MailboxTransferGui.FolderNode]::new("store-$($m.Id)", $(if ($m.Kind -eq 'Archive') { 'Archive' } elseif ($m.Kind -eq 'Primary') { 'Primary mailbox' } else { 'Auxiliary archive' }), 0, -1)
            $root.IsRoot = $true; $root.Kind = 'store'; $root.Glyph = Get-MbtGlyph archive; $root.Sub = 'export store - read only'
            $root.Tag = @{ Path = $Path; Kind = 'store'; Location = $m.Location }
            $byParent = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
            $ids = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            foreach ($f in $m.Folders) { $null = $ids.Add([string]$f.Id); $k = [string]$f.Parent; if (-not $byParent.ContainsKey($k)) { $byParent[$k] = [Collections.Generic.List[object]]::new() }; $byParent[$k].Add($f) }
            $mk = $null
            $mk = { param($f) $n = [MailboxTransferGui.FolderNode]::new([string]$f.Id, [string]$f.Name, [long]$f.Count, [long]$f.Size); $n.Tag = @{ Key = [long]$f.Key; StorePath = $Path; Folder = $f.Folder }; $kids = @(); if ($byParent.ContainsKey([string]$f.Id)) { $kids = @($byParent[[string]$f.Id] | ForEach-Object { & $mk $_ }) }; if ($kids.Count) { $n.SetChildren([MailboxTransferGui.FolderNode[]]$kids) }; $n }
            $tops = @($m.Folders | Where-Object { -not $_.Parent -or -not $ids.Contains([string]$_.Parent) } | ForEach-Object { & $mk $_ })
            if ($tops.Count) { $root.SetChildren([MailboxTransferGui.FolderNode[]]$tops) }
            $root
        }
        $items = 0L; $bytes = 0L; $folders = 0
        foreach ($m in $r.Mailboxes) { foreach ($f in $m.Folders) { $items += $f.Count; if ($f.Size -gt 0) { $bytes += $f.Size }; $folders++ } }
        & $OnDone ([pscustomobject]@{ Ok = $true; Level = 'ok'; Message = "**Store opened:** $(Format-MbtGuiQuantity $items 'item') in $(Format-MbtGuiQuantity $folders 'folder'). $(if ($items -eq 1) { 'The item is checked against its fingerprint while it is imported.' } else { 'The items are checked against their fingerprints while they are imported.' })"; Items = $items; Bytes = $bytes; Folders = $folders; Parts = 0; Roots = @($roots) })
    }.GetNewClosure()
}

function Open-MbtGuiEmlSource {
    <# A folder of .eml files (or one file), read only: the folders below it with the number of messages. The messages are read when they are imported. #>
    param([string]$Path, [scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui
    if (-not (Test-Path -LiteralPath $Path)) { & $OnError 'The folder was not found.'; return }
    Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Path) -OnError $OnError -Script {
        param($path)
        $root = (Resolve-Path -LiteralPath $path).Path
        $isDir = (Get-Item -LiteralPath $root).PSIsContainer
        $files = @(if ($isDir) { Get-ChildItem -LiteralPath $root -Filter '*.eml' -File -Recurse } else { Get-Item -LiteralPath $root })
        $base = if ($isDir) { $root } else { Split-Path $root -Parent }
        $dirs = @{}
        foreach ($f in $files) {
            $rel = [IO.Path]::GetRelativePath($base, $f.DirectoryName).Replace([string][char]92, '/'); if ($rel -eq '.') { $rel = '' }
            if (-not $dirs.ContainsKey($rel)) { $dirs[$rel] = @{ Count = 0L; Bytes = 0L } }
            $dirs[$rel].Count++; $dirs[$rel].Bytes += $f.Length
        }
        $bytes = 0L
        foreach ($file in $files) { $bytes += $file.Length }
        [pscustomobject]@{ Files = $files.Count; Bytes = $bytes; Dirs = @($dirs.GetEnumerator() | ForEach-Object { @{ Path = [string]$_.Key; Count = [long]$_.Value.Count; Bytes = [long]$_.Value.Bytes } }); Name = (Split-Path $root -Leaf) }
    } -OnDone {
        param($res)
        $r = @($res)[0]
        if (-not $r.Files) { & $OnError 'There is no .eml file in this folder.'; return }
        $root = [MailboxTransferGui.FolderNode]::new('eml-root', [string]$r.Name, 0, -1)
        $root.IsRoot = $true; $root.Kind = 'eml'; $root.Glyph = Get-MbtGlyph folder
        $root.Sub = "$(Format-MbtGuiQuantity $r.Files 'message') - $(Format-MbtGuiBytes $r.Bytes) - read only"
        $root.Tag = @{ Path = $Path; Kind = 'eml' }
        # one node per folder that holds .eml files, below its parent folder
        $nodes = @{ '' = $root }
        $get = $null
        $get = { param($rel)
            if ($nodes.ContainsKey($rel)) { return $nodes[$rel] }
            $parentRel = if ($rel.Contains('/')) { $rel.Substring(0, $rel.LastIndexOf('/')) } else { '' }
            $parent = & $get $parentRel
            $leaf = $rel.Substring($rel.LastIndexOf('/') + 1)
            $d = @($r.Dirs | Where-Object { $_.Path -eq $rel })
            $n = [MailboxTransferGui.FolderNode]::new("eml:$rel", $leaf, $(if ($d.Count) { [long]$d[0].Count } else { 0 }), $(if ($d.Count) { [long]$d[0].Bytes } else { -1 }))
            $n.Tag = @{ Rel = $rel; EmlPath = $Path }
            $nodes[$rel] = $n
            $kids = [Collections.Generic.List[MailboxTransferGui.FolderNode]]::new()
            foreach ($c in @($parent.Children)) { if ($c) { $kids.Add($c) } }
            $kids.Add($n)
            $parent.SetChildren($kids.ToArray())
            return $n
        }
        foreach ($d in ($r.Dirs | Sort-Object { $_.Path })) { if ($d.Path) { $null = & $get $d.Path } }
        $verdict = '**{0} found** - {1} - read only. {2}; each folder below becomes a folder of the mailbox.' -f (Format-MbtGuiQuantity $r.Files 'message'), (Format-MbtGuiBytes $r.Bytes), $(if ($r.Files -eq 1) { 'The message is read when it is imported' } else { 'The messages are read when they are imported' })
        & $OnDone ([pscustomobject]@{ Ok = $true; Level = 'ok'; Message = $verdict; Items = [long]$r.Files; Bytes = [long]$r.Bytes; Folders = $nodes.Count; Parts = 0; Roots = @($root) })
    }.GetNewClosure()
}

function Read-MbtGuiSourceItems {
    param($Root, $Node, $Token, [scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui
    if ($Root.Kind -eq 'eml') { & $OnDone ([pscustomobject]@{ Rows = @(); Next = $null; Total = $Node.Count; Note = 'The messages of a folder of .eml files are read when they are imported.' }); return }
    $page = if ($Token) { [int]$Token } else { 0 }
    if ($Root.Kind -eq 'store') {
        Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Node.Tag.StorePath, [long]$Node.Tag.Key, $page) -OnError $OnError -Script {
            param($path, $key, $page)
            $store = Open-MbtExportStore -Path $path -ReadOnly
            try { $p = $store.GetItems($key, $page, 50, [MailboxTransfer.StoreItemSort]::ReceivedDate, $true); @{ Items = @($p.Items | ForEach-Object { @{ Key = $_.Key; Item = [MailboxTransfer.BrowseItem]@{ Id = $_.ItemId; Size = $_.Size }; Subject = $_.Subject; Size = $_.Size; Received = $_.ReceivedUtc } }); Total = $p.Total; PageCount = $p.PageCount } } finally { $store.Dispose() }
        } -OnDone {
            param($res)
            $r = @($res)[0]
            $rows = foreach ($i in $r.Items) {
                $row = [MailboxTransferGui.MessageRow]::new(); $row.Id = [string]$i.Key; $row.Subject = if ($i.Subject) { [string]$i.Subject } else { '(no subject)' }; $row.From = ''
                $row.SizeBytes = [long]$i.Size; $row.SizeText = Format-MbtGuiBytes $i.Size; $row.DateText = Format-MbtGuiLocalTime $i.Received
                $row.Tag = @{ Key = [long]$i.Key; StorePath = $Node.Tag.StorePath; Item = $i.Item }
                $row
            }
            $next = if (($page + 1) -lt $r.PageCount) { [string]($page + 1) } else { $null }
            & $OnDone ([pscustomobject]@{ Rows = @($rows); Next = $next; Total = $r.Total; Note = $null })
        }.GetNewClosure()
        return
    }
    Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Node.Tag.Where, $page) -OnError $OnError -Script {
        param($where, $page)
        # a folder of a split PST goes on from one part to the next: a page may take the end of one and the beginning of the other
        $skip = $page * 50; $left = 50; $total = 0L; $part = 0
        $rows = foreach ($w in $where) {
            $part++
            $reader = [MailboxTransfer.PstReader]::Open($w.Path)
            try {
                $folder = $reader.AllFolders() | Where-Object { $_.Nid -eq $w.Nid } | Select-Object -First 1
                $nids = @($reader.MessageNids($folder, $false))
                $total += $nids.Count
                $slice = @($nids | Select-Object -Skip $skip -First $left)
                $skip = [Math]::Max(0, $skip - $nids.Count); $left -= $slice.Count
                foreach ($n in $slice) {
                    try { $m = $reader.ReadMessage($n); @{ Id = "$part-$n"; Nid = $n; Path = $w.Path; Subject = $m.GetString(0x0037); From = $m.GetString(0x0C1A) } } catch { @{ Id = "$part-$n"; Nid = $n; Path = $w.Path; Subject = '(this message cannot be read)'; From = '' } }
                }
            } finally { $reader.Dispose() }
        }
        @{ Rows = @($rows); Total = $total }
    } -OnDone {
        param($res)
        $r = @($res)[0]
        $rows = foreach ($i in $r.Rows) {
            $row = [MailboxTransferGui.MessageRow]::new(); $row.Id = [string]$i.Id; $row.Subject = if ($i.Subject) { [string]$i.Subject } else { '(no subject)' }; $row.From = [string]$i.From
            $row.SizeText = ''; $row.DateText = ''; $row.Tag = @{ Nid = [uint32]$i.Nid; PstPath = [string]$i.Path }
            $row
        }
        $next = if ((($page + 1) * 50) -lt $r.Total) { [string]($page + 1) } else { $null }
        & $OnDone ([pscustomobject]@{ Rows = @($rows); Next = $next; Total = $r.Total; Note = $null })
    }.GetNewClosure()
}

function Read-MbtGuiSourcePreview {
    param($Root, $Node, $Row, [scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui
    $label = "$($Root.Name) / $($Node.Name)"
    if ($Root.Kind -eq 'store') {
        Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Row.Tag.StorePath, [long]$Row.Tag.Key) -OnError $OnError -Script {
            param($path, $key)
            $store = Open-MbtExportStore -Path $path -ReadOnly
            try { $p = $store.GetPreview($key); @{ Subject = $p.Subject; From = $p.From; To = $p.To; Body = $p.BodyPreview; Names = $p.AttachmentNames; Received = $p.ReceivedUtc; Class = $p.MessageClass } } finally { $store.Dispose() }
        } -OnDone {
            param($res)
            $p = @($res)[0]
            & $OnDone ([pscustomobject]@{ Subject = [string]$p.Subject; From = [string]$p.From; Address = ''; To = [string]$p.To; Received = (Format-MbtGuiLocalTime $p.Received); Location = $label; Details = [string]$p.Class; Attachment = [string]$p.Names; Body = [string]$p.Body; Available = $true })
        }.GetNewClosure()
        return
    }
    # a message of a PST: header, text and attachments read by the engine (read only; the message is imported with everything it holds, this is only what the pane shows)
    Start-MbtGuiWork -Worker $g.Engine.Worker -Arguments @($Row.Tag.PstPath, [uint32]$Row.Tag.Nid) -OnError $OnError -Script {
        param($path, $nid)
        $reader = [MailboxTransfer.PstReader]::Open($path)
        try { $reader.GetPreview($nid, 20000) } finally { $reader.Dispose() }
    } -OnDone {
        param($res)
        & $OnDone (ConvertTo-MbtGuiPstPreview @($res)[0] $label)
    }.GetNewClosure()
}

function ConvertTo-MbtGuiPstPreview {
    <# A PstMessagePreview of the engine as what the reading pane shows. #>
    param($Preview, [string]$Location)
    $p = $Preview
    $att = @($p.Attachments | ForEach-Object { $a = $_; if ($a.IsMessage) { "$($a.Name)   (attached message)" } else { "$($a.Name)   $(if ($a.Size -ge 0) { Format-MbtGuiBytes $a.Size } else { 'size unknown' })" } }) -join "`n"
    $body = [string]$p.BodyText
    if ($p.BodySource -eq 'html') { $body = "(the text of the HTML message)`n`n$body" } elseif ($p.BodySource -eq 'rtf') { $body = "(the text of the formatted message)`n`n$body" }
    if ($p.BodyTruncated) { $body += "`n`n(the message goes on: only the start is shown)" }
    foreach ($n in @($p.Notes)) { $body += "`n`n($n)" }
    if (-not $body.Trim()) { $body = '(this message has no text)' }
    $to = @(@($p.To) + @($p.Cc | ForEach-Object { "Cc: $_" })) -join '; '
    $when = Format-MbtGuiLocalTime $p.ReceivedUtc
    [pscustomobject]@{ Subject = $(if ($p.Subject) { [string]$p.Subject } else { '(no subject)' }); From = [string]$p.FromName; Address = [string]$p.FromAddress; To = $to; Received = $when; Location = $Location
        Details = ('{0}{1}' -f $p.MessageClass, $(if ($p.SizeBytes -ge 0) { ' - ' + (Format-MbtGuiBytes $p.SizeBytes) } else { '' })); Attachment = $att; Body = $body; Available = $true }
}

#endregion

#region Check of a PST (a child process, read only) ----------------------------------------------------------------------------------------------------

function Start-MbtGuiPstCheckJob {
    <# -Mode CheckPst in a child, its events read by the tick (the poller) until the result. #>
    param([string]$Path, [scriptblock]$OnDone, [scriptblock]$OnError)
    $g = $script:Gui; $s = $g.S
    $job = New-MbtGuiJob -WorkFolder $s.WorkFolder -Task 'check' -EntryScript $g.EntryScript
    $run = New-MbtGuiRun -Task 'check'
    $saved = $s.RpPath; $s.RpPath = $Path
    foreach ($c in (Get-MbtGuiCommand -Task check -S $s -Job $job)) { $job.Queue.Enqueue($c) }
    $s.RpPath = $saved
    $null = Start-MbtGuiProcess -Job $job
    $started = [datetime]::UtcNow
    $g.Pollers.Add({
            $null = Step-MbtGuiJob -Job $job -Run $run
            if (-not $run.Result) { return $false }
            $res = $run.Result; $c = $res.Counts
            if ($run.Error -and -not $run.Items.Count) { & $OnError ($run.Error.Msg + " " + $run.Error.Tech); return $true }
            $findings = foreach ($i in $run.Items) { @{ Severity = $(if ($i.State -eq 'error') { 'Error' } else { 'Warning' }); Text = $i.Msg; Code = $i.Key; Count = [int]$i.Total; Level = (Get-MbtGuiFindingLevel $i.Key) } }
            $levels = @($findings | ForEach-Object { $_.Level })
            $rec = if ('Salvage' -in $levels) { 'Salvage' } elseif ('Rebuild' -in $levels) { 'Rebuild' } else { 'Recompute' }
            try {
                & $OnDone ([pscustomobject]@{ Path = $Path; SizeBytes = [long](Get-MbtGuiProp $c 'fileBytes' 0); Elapsed = (Format-MbtGuiDuration (([datetime]::UtcNow - $started).TotalSeconds)); Errors = [int](Get-MbtGuiProp $c 'errors' 0); Warnings = [int](Get-MbtGuiProp $c 'warnings' 0); ExitCode = [int]$res.Exit; Recommended = $rec; Findings = @($findings) })
            } catch {
                Write-MbtGuiFault 'the result of the check of a PST' $_
                & $OnError $_.Exception.Message
            }
            return $true
        }.GetNewClosure())
}

function Get-MbtGuiFindingLevel {
    <# The lightest repair level that deals with a finding of the checker. The checker does not say it per finding: counters, sizes and
       list lines are rewritten at every level (Recompute); a missing link between nodes needs the nodes to be read again (Rebuild); the
       block and page level (BLOCK-, BBT-, NBT-, HDR-) needs the scan of the file (Salvage). One place, so the rule can be corrected. #>
    param([string]$Code)
    switch -Regex ($Code) {
        '^(BBT|NBT|BLOCK|PAGE|HDR|AMAP|PMAP|FMAP|FPMAP|CRC)' { return 'Salvage' }
        '(NOT-LISTED|PARENT|ORPHAN|MISSING|HIERARCHY)' { return 'Rebuild' }
        default { return 'Recompute' }
    }
}

#endregion

# SIG # Begin signature block
# MIImGAYJKoZIhvcNAQcCoIImCTCCJgUCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBdNCnj1XmKLcEI
# 2MbDjGcK5sK3qXMBkyZTgkAA6tSh7qCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCCGsevNvrBK
# uozC4OQDpX5i9VbATS//cbuBf2tOzMFrJzANBgkqhkiG9w0BAQEFAASCAgA6dBXv
# wOSIM/9rKl0PK8jtp9p4grJG7FBAO9QRQiZnI6ftNhGjYmE+s9B3V8tGeh1MMVMZ
# hgfhJFMijIkl8NX7NIuycGTvkR09lI94QRzapQKimePO2h0bJ2WIg/eT7Wn8Uxcy
# gg2ODLQMqnb2g/IBYmQkhn7AUW8xfK1K0APW/WKap4OFBqkf8e6OuQYtawpyX51G
# 9rfMqmk+TR7/u2z7Umi+6+CN8cBhzSwZTlT/3uVrlGMHgoRfPA1ELvLJhYLhx5wI
# F+wdsDrb3izO7kAEp4pRUY9SRTRXKeTi16ZQxo5QI1A4z/GpCgU2cPISNXudrw+w
# wR+cFYfYPSWZOg3M3zan8oUW87ROoXiyc1JrpmEJ9Vt7F2JJh4+I+MYDhCgP2BUo
# J3y9P0i3DL3N+KI3e1ZX/OpsyrodP8B/7PVrk8w7+X2c4bCCo+kqMe7sPNdIh+3z
# m9N1lH9J50wKAb2f/hjpneuMpq6/0lW1uF42XHkXcML4toBr4SS29zoRVpx2d6bW
# b4sER4WCFSEOW/kJlnccCmG+nKMI4BhRiltLZK2EXdKnxXBzmkehYPgQr5MjvzOB
# bPJHCVcrk6KoWxM2Ho+nkZHsWdS4Jrrj/YMBDzmDyzZ3vpo0XsWcaumc0IQvKfID
# 74nvNFODKuM4jjreaqgA3uMNm1AAY/j16dk1C6GCFLwwghS4BgorBgEEAYI3AwMB
# MYIUqDCCFKQGCSqGSIb3DQEHAqCCFJUwghSRAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgBWA3ORR7M5Aze+1CnCPmGqmf2ZZcYCNmE3/eDzLVEOYCCGsZgkSlj2IW
# GA8yMDI2MTIzMDE5NDczN1owAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjMwMTk0NzM3WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgftE1PVhdkyFAMuc0qpTdXTbSZyUk
# 71yixprQuK5tlpowgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRIMEYCIQDuoPSbVrfw
# iPG8YTsRHFz9FeP2SfwX4TTtJglCjAis/QIhAOwc9YqmAgcXmMgivThhoUIwhdf/
# 4yks3iLdE9N9Mksk
# SIG # End signature block
