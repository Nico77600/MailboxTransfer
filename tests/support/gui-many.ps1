#Requires -Version 7.6
<#
    The console on its real engine and its real worker, with real child processes: the list of the task Many mailboxes (made, read, checked, run, stopped, continued) and the check and the repair of a
    folder of PST files. The window is built and not shown; the clock of the console is pumped by hand. The command of a list is batch-entry.ps1 (the real batch of the module on stand-in jobs); the check
    and the repair of a folder are the real command line. Nothing contacts the cloud.
    Prints one JSON object: { Errors: [..], Checks: [ { Name; Ok; Detail } ] }. Run by tests\Gui.Many.Tests.ps1 in its own single-threaded pwsh (WPF needs STA).
#>
param([string]$Package, [string]$Work)
Set-StrictMode -Version Latest
[AppDomain]::CurrentDomain.SetData('MailboxTransfer.UnverifiedTreeWarned', $true)   # a source checkout has no PackageIntegrity.psd1: no warning in the output that the test reads
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Import-StoreEngine.ps1')
Import-StoreEngine -PackageRoot $Package -WithTestSupport
. (Join-Path $PSScriptRoot 'Import-TestFixtures.ps1')
Import-TestFixtures -TestsRoot (Split-Path $PSScriptRoot -Parent)
. (Join-Path $PSScriptRoot 'PstDamage.ps1')
. (Join-Path $PSScriptRoot 'PstImportSupport.ps1')
foreach ($f in 'Core', 'Run', 'Jobs', 'Browse', 'State', 'Pages', 'Pages.Export', 'Pages.Run', 'Pages.Source', 'Pages.Many', 'Fake', 'Engine', 'Scenarios') { . (Join-Path $Package "module\MailboxTransfer.Gui.$f.ps1") }
$script:GuiRoot = $Package
$script:GuiDevelopmentMode = $true
$script:Checks = [Collections.Generic.List[object]]::new()
$TestDrive = $Work   # the folder of the PST fixtures

function Check([string]$CheckName, [scriptblock]$CheckBlock) {
    try { & $CheckBlock; $script:Checks.Add([pscustomobject]@{ Name = $CheckName; Ok = $true; Detail = '' }) }
    catch { $script:Checks.Add([pscustomobject]@{ Name = $CheckName; Ok = $false; Detail = ('{0} | {1}' -f ($_.Exception.Message -replace '\s+', ' '), ((@($_.ScriptStackTrace -split "`n") | Select-Object -First 3) -join ' < ')) }) }
}
function Assert-Equal($Actual, $Expected, [string]$What) {
    $a = ConvertTo-Json -InputObject @($Actual) -Compress -Depth 4; $e = ConvertTo-Json -InputObject @($Expected) -Compress -Depth 4
    if ($a -cne $e) { throw "$What : expected $e, got $a" }
}
function Assert-That([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Wait-Dispatcher {
    $frame = [Windows.Threading.DispatcherFrame]::new()
    [void][Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ContextIdle, [Action] { $frame.Continue = $false })
    [Windows.Threading.Dispatcher]::PushFrame($frame)
}
function Wait-Console([scriptblock]$Until, [string]$What, [int]$Seconds = 180) {
    # the clock of the console, until what is waited for is there
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while (-not (& $Until)) {
        Step-MbtGuiTick; Wait-Dispatcher; Start-Sleep -Milliseconds 40
        if ($script:Gui.LastTickError) { throw "the console: $($script:Gui.LastTickError)" }
        if ($clock.Elapsed.TotalSeconds -gt $Seconds) { throw "$What : nothing after $Seconds seconds" }
    }
}
function Get-Answer([scriptblock]$Call) {
    # a member of the engine with its two answers; an error of the engine is an error here
    $box = @{ Done = $false; Result = $null; Error = $null }
    & $Call { param($r) $box.Result = $r; $box.Done = $true }.GetNewClosure() { param($m) $box.Error = [string]$m; $box.Done = $true }.GetNewClosure()
    Wait-Console { $box.Done } 'the answer of the engine'
    if ($box.Error) { throw $box.Error }
    return , $box.Result
}
function Get-PageText {
    $texts = [Collections.Generic.List[string]]::new()
    $walk = {
        param($o)
        if ($o -isnot [Windows.DependencyObject]) { return }
        if ($o -is [Windows.Controls.TextBlock]) { $texts.Add(([Windows.Documents.TextRange]::new($o.ContentStart, $o.ContentEnd)).Text) }
        foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c }
    }
    & $walk $script:Gui.C.Page.Content
    return ($texts -join "`n")
}
function Press([string]$Text) {
    # the button of the page, of the action bar or of the dialog that has this text
    $found = [Collections.Generic.List[object]]::new()
    $walk = {
        param($o)
        if ($o -isnot [Windows.DependencyObject]) { return }
        if ($o -is [Windows.Controls.Button]) {
            $words = [Collections.Generic.List[string]]::new()
            $read = { param($p) if ($p -is [string]) { $words.Add($p) } elseif ($p -is [Windows.Controls.TextBlock]) { $words.Add($p.Text) } elseif ($p -is [Windows.DependencyObject]) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($p)) { & $read $c } } }
            & $read $o.Content
            if ((($words -join '') -replace '[\uE000-\uF8FF]', '').Trim() -eq $Text) { $found.Add($o) }
        }
        foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c }
    }
    foreach ($root in $script:Gui.C.DialogButtons, $script:Gui.C.Page.Content, $script:Gui.C.Actions) { if (-not $found.Count) { & $walk $root } }
    if (-not $found.Count) { throw "no button '$Text' on the page: $(Get-PageText)" }
    if (-not $found[0].IsEnabled) { throw "the button '$Text' is grey" }
    $found[0].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $found[0])); Wait-Dispatcher
}
function Get-Lines { @($script:Gui.MnBook.Shown | ForEach-Object { "$($_.Name) $($_.State)" }) }
function Open-Many([string]$Csv, [string]$Name, [ValidateSet('import', 'export')][string]$What = 'import') {
    # the task with its choices made, connected as the application, on the page Verify
    $g = $script:Gui; $g.S = New-MbtGuiState -WorkFolder $Work; $s = $g.S; $g.Run = $null; $g.Job = $null
    $s.Task = 'many'; $s.Sel = 'many'; $s.AuthMode = 'app'; $s.Signed = $true; $s.Mailbox = 'adele.vance@contoso.com'; $s.Account = 'the application'
    $s.AppTenant = 'contoso.onmicrosoft.com'; $s.AppClient = '11111111-2222-3333-4444-555555555555'; $s.AppThumb = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678'
    $s.MnWhat = $What; $s.MnCsv = $Csv; $s.MnName = $Name; $s.MnParallel = 2; $s.MnLoc = 'Primary'; $s.MnOut = (Join-Path $Work 'out'); $s.MnDest = 'pst'
    $s.Step = $script:Flows.many.IndexOf('mnFrom')
    Read-MbtGuiManyList
    Show-MbtGuiPage
    Wait-Console { -not $script:Gui.S.MnReading } 'the list'
    Set-MbtGuiStep ($script:Flows.many.IndexOf('mnPlan'))
    Wait-Console { -not $script:Gui.S.MnReading } 'the checks of the list'
    if ($What -eq 'import') { Assert-That (-not $script:Gui.C.Primary.IsEnabled) 'Start is grey until the box is ticked'; $s.Confirmed = $true; Update-MbtGuiManyPlan }
}

$null = New-Item -ItemType Directory -Force -Path $Work
$entry = Join-Path $Package 'Invoke-MailboxTransfer.ps1'
$engine = New-MbtGuiRealEngine -PackageRoot $Package -EntryScript $entry -WorkFolder $Work
$window = New-MbtGuiWindow -Engine $engine -Theme Light -WorkFolder $Work -EntryScript $entry -Version '1.0.0'
$g = $script:Gui

#region The list ------------------------------------------------------------------------------------------------------
$pst = Join-Path $Work 'pst'
foreach ($d in 'alex.wilber@contoso.com', 'megan', 'two words') { $null = New-Item -ItemType Directory -Force -Path (Join-Path $pst $d); [IO.File]::WriteAllBytes((Join-Path $pst "$d\mail.pst"), [byte[]]::new(2048)) }
foreach ($n in 'lee.gu@contoso.com.pst', 'lee.gu@contoso.com-002.pst') { [IO.File]::WriteAllBytes((Join-Path $pst $n), [byte[]]::new(1024)) }

Check 'the PST files of a folder are counted with their size' {
    $n = Get-Answer { param($ok, $bad) & $engine.CountPst $pst $ok $bad }
    Assert-Equal @($n.Files, $n.Bytes, $n.LargestBytes, @($n.Unread).Count) @(5, 8192, 2048, 0) 'files, bytes, the largest, the folders not read'
}
Check 'an answer that comes with an error the engine handled is still the answer' {
    $box = @{ Got = $null; Error = '' }
    Start-MbtGuiWork -Worker $engine.Worker -OnDone { param($r) $box.Got = @($r)[0] }.GetNewClosure() -OnError { param($m) $box.Error = $m }.GetNewClosure() -Script { $null = Get-ChildItem -LiteralPath 'C:\no such folder' -ErrorAction SilentlyContinue; 'kept' }
    Wait-Console { $box.Got -or $box.Error } 'the answer'
    Assert-Equal @($box.Got, $box.Error) @('kept', '') 'the answer and the error'
}
Check 'a list is made from the folders of the PST files, and a line without an address is named when it is read' {
    $csv = Join-Path $Work 'from-folder.csv'
    $made = Get-Answer { param($ok, $bad) & $engine.MakeList @{ Kind = 'folder'; Folder = $pst; Path = $csv; Domain = 'contoso.com' } $ok $bad }
    Assert-Equal @($made.Path, $made.Lines, $made.Named) @($csv, 4, 3) 'the path, the lines, the lines with an address'
    $list = Get-Answer { param($ok, $bad) & $engine.ReadList @{ Path = $csv; Mode = 'ImportPst'; WorkFolder = $Work; Measure = $true; Location = 'Archive'; TargetRoot = 'Imported'; Merge = $false; OnPremises = $false; SignedInUser = ''; Output = '' } $ok $bad }
    Assert-Equal @($list.Lines, $list.Wrong, @($list.General).Count) @(3, 1, 0) 'good lines, lines to correct, problems of the whole list'
    Assert-Equal @($list.Rows | ForEach-Object { "$($_.Name) $($_.State) $($_.Place)" }) @('Line 4 problem ', 'alex.wilber@contoso.com ready Archive', 'megan@contoso.com ready Archive', 'lee.gu@contoso.com ready Archive') 'the lines'
    Assert-Equal @($list.Bytes, $list.Largest, $list.BytesKnown) @(6144, 2048, $true) 'the size of the good lines, the parts of a split PST together'
}
Check 'a list is made from addresses, for an export and for an import' {
    foreach ($mode in 'Export', 'ImportPst') {
        $csv = Join-Path $Work "typed-$mode.csv"
        $made = Get-Answer { param($ok, $bad) & $engine.MakeList @{ Kind = 'typed'; Address = @('alex@contoso.com', 'megan@contoso.com'); Path = $csv; Mode = $mode } $ok $bad }
        Assert-Equal @($made.Lines, @(Get-Content -LiteralPath $csv).Count) @(2, 3) "$mode : lines, lines of the file"
    }
}
Check 'a list that is not there is an error of the whole list, said on the page' {
    $g.S = New-MbtGuiState -WorkFolder $Work; $g.S.Task = 'many'; $g.S.MnCsv = Join-Path $Work 'not-there.csv'
    Read-MbtGuiManyList
    Wait-Console { -not $g.S.MnReading } 'the list'
    Assert-Equal @($g.S.MnList.Lines, @($g.S.MnList.General).Count) @(0, 1) 'lines, problems'
}
Check 'the name of a job: a character a folder cannot have, a name that is taken, a good one' {
    $null = New-Item -ItemType Directory -Force -Path (Join-Path $Work 'batches\Taken')
    Assert-That ([string](& $engine.ListNameProblem $Work 'a/b') -like 'The name of the job*') 'a character that is not allowed'
    Assert-That ([string](& $engine.ListNameProblem $Work 'taken') -like 'A job has this name already*') 'a name in another case is the same name'
    Assert-Equal (& $engine.ListNameProblem $Work 'Paris office') '' 'a good name'
}
Check 'the progress of a job that has not begun is nothing' {
    Assert-That ($null -eq (Get-Answer { param($ok, $bad) & $engine.ListProgress $Work 'Never' $false $ok $bad })) 'an answer was given'
}
#endregion

#region A list that runs ----------------------------------------------------------------------------------------------
function New-List([string]$Name, [string[]]$Mailbox) {
    $path = Join-Path $Work $Name
    # one file for each line: two lines that read the same file run one after the other
    $null = New-Item -ItemType Directory -Force -Path (Join-Path $Work 'sources')
    $rows = foreach ($m in $Mailbox) { $file = Join-Path $Work "sources\$m.pst"; [IO.File]::WriteAllBytes($file, [byte[]]::new(1024)); @{ Mailbox = $m; Source = $file } }
    $null = Save-MbtMailboxList -Path $path -Mode ImportPst -Row @($rows)
    return $path
}
$g.EntryScript = Join-Path $PSScriptRoot 'batch-entry.ps1'

Check 'an import of a list runs in the console: the lines move, the end says which ones to look at, with the reason and what to do' {
    Open-Many (New-List 'one.csv' @('ok-one@contoso.com', 'slow-quick@contoso.com', 'refused-one@contoso.com', 'partial-one@contoso.com')) 'First'
    Assert-Equal @($g.S.MnList.Lines, $g.S.MnList.Wrong) @(4, 0) 'the list'
    Press 'Start the imports'
    Assert-Equal (Get-MbtGuiScreen) 'mnRun' 'the page of the run'
    Wait-Console { (Get-MbtGuiScreen) -eq 'mnDone' } 'the end of the list'
    Assert-Equal @($g.MnBook.Count('complete'), $g.MnBook.Count('look'), $g.MnBook.Count('waiting')) @(2, 2, 0) 'complete, to look at, not started'
    Assert-Equal (Get-Lines) @('refused-one@contoso.com failed', 'partial-one@contoso.com partial') 'the lines to look at come first'
    $text = Get-PageText
    Assert-That ($text -like '*Finished. 2 imports to look at.*') "the title: $text"
    Assert-That (@($g.MnBook.Shown)[0].Message -like '*Microsoft refused some items for good*') "the reason: $(@($g.MnBook.Shown)[0].Message)"
    Assert-That (Test-Path -LiteralPath (Join-Path $Work 'batches\First\report.html')) 'the report'
}
Check 'Continue does only the lines that are not complete' {
    Press 'Continue'
    Wait-Console { (Get-MbtGuiScreen) -eq 'mnDone' -and $g.Run.Result } 'the end of the list'
    $again = @($g.MnBook.Count('complete'), $g.MnBook.Count('look'))
    Assert-Equal $again @(3, 1) 'complete, to look at'
    $text = Get-PageText
    Assert-That ($text -like '*Every mailbox is finished. Some messages were refused*' -and $text -notlike '*Continue*tries*') "nothing is left to continue: $text"
    $entry = @(& $engine.Jobs $Work | Where-Object { $_.Batch -eq 'First' -and $_.Kind -eq 'batch' })[0]
    Assert-Equal @([bool]$entry.Finished, [bool]$entry.CanContinue, $entry.State) @($true, $false, 'warn') 'the job in the list'
    $runs = @(Get-ChildItem -LiteralPath (Join-Path $Work 'jobs') -Directory | Where-Object { (Get-Content -LiteralPath (Join-Path $_.FullName 'status.json') -Raw | ConvertFrom-Json).source -like 'ok-one*' } | ForEach-Object { @(Get-ChildItem -LiteralPath $_.FullName -Filter 'run-*.txt').Count })
    Assert-Equal $runs @(1) 'the runs of a line that was complete'
}
Check 'Stop and keep progress: the lines that work stop, the others stay for later, and the list of jobs offers Continue' {
    Open-Many (New-List 'two.csv' @('slow-a@contoso.com', 'slow-b@contoso.com', 'ok-later@contoso.com')) 'Second'
    Press 'Start the imports'
    Wait-Console { $g.MnBook.Count('working') -eq 2 } 'two lines at work'
    Press 'Stop and keep progress'
    Assert-That $g.DialogOpen 'the question is asked first'
    Press 'Stop and keep progress'
    Wait-Console { (Get-MbtGuiScreen) -eq 'mnDone' } 'the end of the list'
    Assert-Equal @($g.MnBook.Count('complete'), $g.MnBook.Count('waiting')) @(0, 1) 'complete, not started'
    Assert-That ((Get-PageText) -like '*Stopped. Nothing is lost.*') 'the title'
    $entries = @(& $engine.Jobs $Work | Where-Object { $_.Batch -eq 'Second' -and $_.Kind -eq 'batch' })
    Assert-Equal @($entries.Count, [bool]$entries[0].Finished) @(1, $false) 'the job in the list'
    Open-MbtGuiManyResume $entries[0]
    Wait-Console { $g.S.Resume } 'the page of the job'
    $text = Get-PageText
    Assert-That ($text -like '*Resume this job*' -and $text -like '*0 of 3*') "the page: $text"
}
Check 'an export of a list runs with its own words' {
    $csv = Join-Path $Work 'export.csv'
    $null = Save-MbtMailboxList -Path $csv -Mode Export -Row @(@{ UserPrincipalName = 'ok-one@contoso.com' }, @{ UserPrincipalName = 'ok-two@contoso.com' })
    Open-Many $csv 'Third' export
    Press 'Start the exports'
    Wait-Console { (Get-MbtGuiScreen) -eq 'mnDone' } 'the end of the list'
    $text = Get-PageText
    Assert-That ($text -like '*Every mailbox is saved*' -and $text -like '*2 mailboxes complete*') "the page: $text"
}
Check 'a command that ends before the first mailbox says why, and the way back to the checks' {
    Open-Many (New-List 'refused.csv' @('ok-one@contoso.com')) 'Fourth'
    Press 'Start the imports'
    Wait-Console { (Get-MbtGuiScreen) -eq 'mnDone' } 'the end of the command'
    $text = Get-PageText
    Assert-That ($text -like '*Nothing was started.*' -and $text -like '*Back to the checks*' -and $text -like '*AADSTS700027*') "the page: $text"
}
#endregion

#region A folder of PST files -----------------------------------------------------------------------------------------
$g.EntryScript = $entry
$folder = Join-Path $Work 'folder'; $copies = Join-Path $Work 'copies'
$null = New-Item -ItemType Directory -Force -Path (Join-Path $folder 'user2')
Move-Item -LiteralPath (New-ImportPst 'good') -Destination (Join-Path $folder 'good.pst')
$null = New-TestPst (Join-Path $folder 'user2') 'damaged' -Faults @('dangling-nid')
[IO.File]::WriteAllText((Join-Path $folder 'text.pst'), ('not a PST ' * 200))
$before = @(Get-ChildItem -LiteralPath $folder -Recurse -File | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName).Hash })

Check 'a folder is checked in one run: the state of every file, and Repair the damaged files' {
    $g.S = New-MbtGuiState -WorkFolder $Work; $s = $g.S; $g.Run = $null; $g.Job = $null
    $s.Task = 'repair'; $s.Sel = 'repair'; $s.RpKind = 'folder'; $s.RpDo = 'check'; $s.RpPath = $folder; $s.RpDest = $copies
    Start-MbtGuiPstCount
    Wait-Console { Get-MbtGuiPstFolderCount $g.S } 'the number of files'
    $s.Step = $script:Flows.repair.IndexOf('rpPlan'); Show-MbtGuiPage
    Press 'Start the check'
    Wait-Console { (Get-MbtGuiScreen) -eq 'done' } 'the end of the check'
    Assert-Equal @((Get-MbtGuiCount $g.Run 'files' 0), (Get-MbtGuiCount $g.Run 'damaged' 0)) @(3, 2) 'files, damaged files'
    Assert-That (-not (Test-Path -LiteralPath $copies)) 'a check writes nothing beside the files'
    Press 'Repair the damaged files'
    Assert-Equal @((Get-MbtGuiScreen), $g.S.RpDo) @('rpTo', 'repair') 'the page of the copies'
}
Check 'the repair writes the copies with their subfolders and their report, does not read the clean files again, and leaves the files as they are' {
    $g.S.Step = $script:Flows.repair.IndexOf('rpPlan'); Show-MbtGuiPage
    Press 'Start the check and the repair'
    Wait-Console { (Get-MbtGuiScreen) -eq 'done' } 'the end of the repair'
    Assert-Equal (Get-MbtGuiCount $g.Run 'repaired' 0) 1 'repaired files'
    Assert-Equal @(Get-ChildItem -LiteralPath $copies -Recurse -File | ForEach-Object { [IO.Path]::GetRelativePath($copies, $_.FullName) } | Sort-Object) @('pst-repair.csv', 'user2\damaged.pst') 'the files written'
    Assert-Equal @(Get-ChildItem -LiteralPath $folder -Recurse -File | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName).Hash }) $before 'the files of the folder'
}
#endregion

$g.ForceClose = $true; $window.Close(); Stop-MbtGuiWorker $engine.Worker
[pscustomobject]@{ Errors = @(); Checks = @($script:Checks) } | ConvertTo-Json -Depth 4 -Compress
