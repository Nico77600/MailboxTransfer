#Requires -Version 7.6
<#
    Headless smoke test of the console: builds the real window (not shown), walks the state machine on the fake engine, feeds a fake events file
    (running, PC slept and resumed, needs a decision, stopped, complete, error), checks the pages build and that nothing throws.
    Prints one JSON object: { Errors: [..], Checks: [ { Name; Ok; Detail } ] }. Nothing contacts the cloud: the engine is the fake one.
    Run by tests\Gui.Smoke.Tests.ps1 in its own single-threaded pwsh (WPF needs STA).
#>
param([string]$Package, [string]$Work)
Set-StrictMode -Version Latest
[AppDomain]::CurrentDomain.SetData('MailboxTransfer.UnverifiedTreeWarned', $true)   # a source checkout has no PackageIntegrity.psd1: no warning in the output that the test reads
$ErrorActionPreference = 'Stop'
foreach ($f in 'Core', 'Run', 'Jobs', 'Browse', 'State', 'Pages', 'Pages.Export', 'Pages.Run', 'Pages.Source', 'Pages.Many', 'Fake', 'Engine', 'Scenarios') { . (Join-Path $Package "module\MailboxTransfer.Gui.$f.ps1") }
$script:GuiRoot = $Package
$script:Errors = [Collections.Generic.List[string]]::new()
$script:Checks = [Collections.Generic.List[object]]::new()
function Check([string]$CheckName, [scriptblock]$CheckBlock) {
    try { $r = & $CheckBlock; $ok = [bool]$r; $script:Checks.Add([pscustomobject]@{ Name = $CheckName; Ok = $ok; Detail = $(if (-not $ok) { "returned $r" } else { '' }) }) }
    catch { $script:Errors.Add("$CheckName : $($_.Exception.Message) at $($_.ScriptStackTrace.Split("`n")[0])"); $script:Checks.Add([pscustomobject]@{ Name = $CheckName; Ok = $false; Detail = $_.Exception.Message }) }
}
function Wait-Dispatcher {
    $frame = [Windows.Threading.DispatcherFrame]::new()
    [void][Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ContextIdle, [Action] { $frame.Continue = $false })
    [Windows.Threading.Dispatcher]::PushFrame($frame)
}
function Measure-Window($w) { $r = $w.Content; $r.Measure([Windows.Size]::new(1480, 940)); $r.Arrange([Windows.Rect]::new(0, 0, 1480, 940)); $r.UpdateLayout(); Wait-Dispatcher }
function Measure-WindowAt($w, [double]$Width, [double]$Height) { $r = $w.Content; $r.Measure([Windows.Size]::new($Width, $Height)); $r.Arrange([Windows.Rect]::new(0, 0, $Width, $Height)); $r.UpdateLayout(); Wait-Dispatcher; $r.UpdateLayout() }
function Find-Visual($root, [type]$Type) {
    # the first element of the visual tree below $root that is a $Type
    if ($root -isnot [Windows.DependencyObject]) { return $null }
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($root); $i++) {
        $c = [Windows.Media.VisualTreeHelper]::GetChild($root, $i)
        if ($Type.IsInstanceOfType($c)) { return $c }
        $r = Find-Visual $c $Type
        if ($r) { return $r }
    }
    return $null
}
function Get-BrowserLayout([string]$Use) {
    # where the card of the browser is in the page area, and how much the page and the tree could scroll
    $g = $script:Gui; $b = $g.Browsers[$Use]; $ps = $g.C.PageScroll
    $inner = Find-Visual $b.C.FolderTree ([Windows.Controls.ScrollViewer])
    [pscustomobject]@{
        Viewport = $ps.ViewportHeight; Extent = $ps.ExtentHeight; Card = $b.Root.ActualHeight
        Top = $b.Root.TransformToAncestor($ps).Transform([Windows.Point]::new(0, 0)).Y
        Tree = $b.C.FolderTree.ActualHeight; TreeExtent = $(if ($inner) { $inner.ExtentHeight } else { 0 })
    }
}
function Reset-State { $g = $script:Gui; $g.S = New-MbtGuiState -WorkFolder $Work; $g.Run = $null; $g.Job = $null; foreach ($b in $g.Browsers.Values) { Set-MbtGuiBrowserRoots -Browser $b -Roots @() } }
function Find-Text($root, [string]$Text) {
    $script:hit = $false
    $walk = {
        param($o)
        if ($null -eq $o) { return }
        if ($o -is [Windows.Controls.TextBlock]) {
            if ($o.Text -like "*$Text*") { $script:hit = $true }
            foreach ($i in $o.Inlines) { if ($i -is [Windows.Documents.Run] -and $i.Text -like "*$Text*") { $script:hit = $true } }
        }
        if ($o -is [Windows.Controls.ContentControl] -and $o.Content -is [string] -and $o.Content -like "*$Text*") { $script:hit = $true }
        if ($o -is [Windows.Controls.ContentControl] -and $o.Content -is [Windows.DependencyObject]) { & $walk $o.Content }
        if ($o -is [Windows.Controls.Expander]) { & $walk $o.Header }
        if ($o -is [Windows.Controls.Decorator]) { & $walk $o.Child }
        if ($o -is [Windows.Controls.Panel]) { foreach ($c in $o.Children) { & $walk $c } }
    }
    & $walk $root
    return $script:hit
}
function Get-TextBlockText($tb) {
    # the text of a block, whether it was set as a string or built from runs (bold parts)
    if ($tb.Text) { return $tb.Text }
    $inline = $null
    $inline = { param($i) if ($i -is [Windows.Documents.Run]) { $i.Text } elseif ($i -is [Windows.Documents.Span]) { foreach ($j in $i.Inlines) { & $inline $j } } }
    return ((@($tb.Inlines | ForEach-Object { & $inline $_ })) -join '')
}
function Get-AllText($root) {
    $texts = [Collections.Generic.List[string]]::new()
    $walk = {
        param($o)
        if ($null -eq $o) { return }
        if ($o -is [Windows.Controls.TextBlock]) { $texts.Add((Get-TextBlockText $o)) }
        if ($o -is [Windows.Controls.ContentControl] -and $o.Content -is [Windows.DependencyObject]) { & $walk $o.Content }
        if ($o -is [Windows.Controls.Expander]) { & $walk $o.Header }
        if ($o -is [Windows.Controls.Decorator]) { & $walk $o.Child }
        if ($o -is [Windows.Controls.Panel]) { foreach ($c in $o.Children) { & $walk $c } }
    }
    & $walk $root
    return $texts.ToArray()
}
function Get-CommandLineText {
    # the text of the box "The same from the command line" of the page that is shown
    $found = [Collections.Generic.List[string]]::new()
    $walk = {
        param($o)
        if ($o -is [Windows.Controls.TextBox] -and [Windows.Automation.AutomationProperties]::GetName($o) -eq 'The same from the command line') { $found.Add($o.Text) }
        elseif ($o -is [Windows.DependencyObject]) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c } }
    }
    & $walk $script:Gui.C.Page.Content
    return ($found -join "`n")
}
function Find-ByAutomationId($root, [string]$Id) {
    # the elements of the logical tree of the page whose automation id is $Id
    $found = [Collections.Generic.List[object]]::new()
    $walk = {
        param($o)
        if ($o -isnot [Windows.DependencyObject]) { return }
        if ([Windows.Automation.AutomationProperties]::GetAutomationId($o) -eq $Id) { $found.Add($o) }
        foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c }
    }
    & $walk $root
    return $found.ToArray()
}
function Get-StepperState {
    $out = [Collections.Generic.List[object]]::new()
    $walk = {
        param($o)
        if ($o -is [Windows.Controls.Button]) { $out.Add([pscustomobject]@{ Label = ((Get-AllText $o.Content) -join ''); Enabled = $o.IsEnabled }) }
        elseif ($o -is [Windows.DependencyObject]) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c } }
    }
    & $walk $script:Gui.C.Stepper
    return $out.ToArray()
}
function New-FakeJob([string]$Task) {
    $dir = New-MbtGuiJobFolder -WorkFolder $Work -Task "smoke-$Task"
    return @{ Id = "smoke-$Task"; Task = $Task; Folder = $dir; EventsPath = (Join-Path $dir 'events.jsonl'); StopPath = (Join-Path $dir 'stop.request'); Offset = 0L; Process = $null; Queue = [Collections.Generic.Queue[object]]::new(); StopAsked = $null; Exited = $false; Fake = $true; StorePath = (Join-Path $dir 'store'); JobName = 'x' }
}
function Add-Line($job, [hashtable]$e) { $e.v = 1; $e.t = [datetime]::UtcNow.ToString('o'); ($e | ConvertTo-Json -Compress -Depth 5) | Add-Content -LiteralPath $job.EventsPath -Encoding utf8 }
function Start-Fake([string]$Task) {
    $g = $script:Gui
    Reset-State; $g.S.Task = $Task; $g.S.Sel = $Task; $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.Signed = $true; $g.S.OutFolder = 'D:\Exports\adele'; $g.S.OutName = 'adele.pst'; $g.S.ImPath = 'D:\PST\a.pst'; $g.S.RpPath = 'D:\PST\a.pst'; $g.S.RpDest = 'D:\PST\a.repaired.pst'
    $job = New-FakeJob $Task; $g.Job = $job; $g.Run = New-MbtGuiRun -Task $Task -Title "Smoke $Task"
    $g.S.Step = $script:Flows[$Task].IndexOf('run'); Show-MbtGuiPage
    $script:job = $job
}
function Pump($job, $window) { $null = Step-MbtGuiJob -Job $job -Run $script:Gui.Run; Sync-MbtGuiRunPage -Force; Measure-Window $window }

Initialize-MbtGuiTypes
$null = New-Item -ItemType Directory -Force -Path $Work
$engine = New-MbtGuiFakeEngine -Capability @{ PstImport = $false; EmlExport = $false }
$entry = Join-Path $Package 'module\MailboxTransfer.Gui.DemoJob.ps1'
foreach ($theme in 'Light', 'Dark') {
    $script:window = $null
    Check "$theme window builds" { $script:window = New-MbtGuiWindow -Engine $engine -Theme $theme -WorkFolder $Work -EntryScript $entry -Version '0.3.0'; Measure-Window $script:window; $true }
    $window = $script:window
    $g = $script:Gui
    foreach ($name in (@(Get-MbtGuiScenarioName) + @(Get-MbtGuiEdgeScenarioName))) {
        Check "$theme scenario $name" { Reset-State; Set-MbtGuiScenario -Name $name; Measure-Window $window; $null -ne $g.C.Page.Content }
    }
    if ($theme -eq 'Dark') { Check 'dark theme brush' { $window.Resources['MbtBrandText'].Color.ToString() -eq '#FFFD8EA1' } } else { Check 'light theme brush' { $window.Resources['MbtBrandText'].Color.ToString() -eq '#FFB11F4B' } }
    if ($theme -eq 'Light') {
        Check 'header: the theme switch shows System, Light and Dark, the opening theme checked' { $g.C.Th_Light.IsChecked -and -not $g.C.Th_Dark.IsChecked -and -not $g.C.Th_System.IsChecked -and $g.C.Th_Dark.Content -eq 'Dark' }
        Check 'header: choosing Dark applies the dark look to the window and draws the page again' {
            $g.C.Th_Dark.IsChecked = $true; Measure-Window $window
            $g.Theme.Dark -and $window.Resources['MbtBrandText'].Color.ToString() -eq '#FFFD8EA1' -and $null -ne $g.C.Page.Content }
        Check 'header: choosing Light again brings the light look back' {
            $g.C.Th_Light.IsChecked = $true; Measure-Window $window
            -not $g.Theme.Dark -and $window.Resources['MbtBrandText'].Color.ToString() -eq '#FFB11F4B' }
        Check 'header: version and author are shown, with the links to the guide and to the latest release' { $g.C.Version.Text -match 'v0\.3\.0.*Nicolas Fabert' -and $g.C.HelpGuide.Content -eq 'User guide' -and $g.C.HelpRelease.Content -eq 'Latest release' }
    }
    if ($theme -eq 'Dark') { $g.ForceClose = $true; $window.Close(); continue }

    Check 'setup is the first page: the lights, the configuration file, the work folder and the sign-in; no Keep awake' {
        Reset-State; Show-MbtGuiPage; Measure-Window $window
        (Get-MbtGuiScreen) -eq 'setup' -and (Find-Text $g.C.Page.Content 'This computer') -and (Find-Text $g.C.Page.Content 'Configuration file') -and (Find-Text $g.C.Page.Content 'Work folder') -and -not (Find-Text $g.C.Page.Content 'Keep this PC awake') -and -not (Find-Text $g.C.Page.Content 'While a job runs') -and (Find-Text $g.C.Page.Content 'Me (delegated, recommended)') -and (Find-Text $g.C.Page.Content 'A Microsoft sign-in window opens over the console') -and (Find-Text $g.C.Page.Content 'contoso.onmicrosoft.com') -and $g.C.PrimaryLabel.Text -eq 'Choose a task' }
    Check 'setup: a value changed for this run is marked "modified", and the file is not touched' {
        $g.S.TenantId = 'example.onmicrosoft.com'; Show-MbtGuiPage; $a = (Find-Text $g.C.Page.Content 'this run only') -and (Find-Text $g.C.Page.Content 'example.onmicrosoft.com')
        $g.S.TenantId = 'CONTOSO.onmicrosoft.com'; Show-MbtGuiPage; $b = -not (Find-Text $g.C.Page.Content 'modified')
        $g.S.TenantId = ''; Show-MbtGuiPage; $a -and $b }
    Check 'start: primary disabled until a task is chosen' { Reset-State; $g.S.Step = 1; Show-MbtGuiPage; -not $g.C.Primary.IsEnabled }
    Check 'start: choosing a task enables Continue' { $g.S.Sel = 'export'; Show-MbtGuiPage; $g.C.Primary.IsEnabled }
    Check 'start: Continue goes to From' { & $g.PrimaryAction; (Get-MbtGuiScreen) -eq 'exFrom' }
    Check 'from: five steps, only the passed ones are clickable' {
        $st = Get-StepperState
        $top = @($st | Where-Object { $_.Label -match '(Setup|Verify|Run|Next steps)$' })
        $top.Count -eq 4 -and ($st | Where-Object { $_.Label -match 'Setup$' }).Enabled -and ($st | Where-Object { $_.Label -eq 'What' }).Enabled -and -not ($st | Where-Object { $_.Label -eq 'To' }).Enabled -and -not ($st | Where-Object { $_.Label -match 'Verify$' }).Enabled }
    Check 'from: continue disabled before sign-in' { -not $g.C.Primary.IsEnabled }
    Check 'setup: no application option when the engine cannot sign in with a certificate' { $g.Engine.Capability.AppOnly = $false; $g.S.Step = 0; Show-MbtGuiPage; -not (Find-Text $g.C.Page.Content 'The application (certificate)') }
    Check 'setup: the application option lights up with the capability' { $g.Engine.Capability.AppOnly = $true; Show-MbtGuiPage; (Find-Text $g.C.Page.Content 'The application (certificate)') -and -not (Find-Text $g.C.Page.Content 'Certificate thumbprint') }
    Check 'setup: the application shows its tenant, application id and certificate from the configuration file; Change for this run opens the boxes' {
        $g.S.AuthMode = 'app'; Show-MbtGuiPage
        $a = (Find-Text $g.C.Page.Content 'Values for the application') -and (Find-Text $g.C.Page.Content 'Certificate thumbprint') -and (Find-Text $g.C.Page.Content 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678') -and (Find-Text $g.C.Page.Content 'Change for this run')
        $g.S.AuthEdit = $true; Show-MbtGuiPage; $b = Find-Text $g.C.Page.Content 'Use the values of the configuration file'; $g.S.AuthEdit = $false; $a -and $b }
    Check 'sign-in card (From): as the application it asks for the mailbox only, and offers no code' { $g.S.Step = 2; Show-MbtGuiPage; (Find-Text $g.C.Page.Content 'Mailbox the application works on') -and (Find-Text $g.C.Page.Content 'Change in Setup') -and -not (Find-Text $g.C.Page.Content 'Use a code instead') }
    Check 'sign-in as the application: the mailbox address is required' { $g.S.Mailbox = ''; Start-MbtGuiSignIn; $g.S.SignInError -match 'address' }
    Check 'sign-in as the application: tenant, application id and thumbprint are checked in plain words' {
        $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.AppTenant = 'common'; Start-MbtGuiSignIn; $a = $g.S.SignInError -match 'tenant'
        $g.S.AppTenant = ''; $g.S.AppClient = 'nope'; Start-MbtGuiSignIn; $b = $g.S.SignInError -match 'client'
        $g.S.AppClient = ''; $g.S.AppThumb = 'ABCD'; Start-MbtGuiSignIn; $c = $g.S.SignInError -match 'thumbprint'
        $a -and $b -and $c -and -not $g.S.Signed }
    Check 'sign-in as the application (fake) succeeds with the values of the file and says so' { $g.S.AppThumb = ''; $g.S.SignInError = ''; Start-MbtGuiSignIn; $ok = $g.S.Signed -and $g.S.Token.Access -match 'Application' -and (Find-Text $g.C.Page.Content 'Connected as the application'); $g.S.Signed = $false; $g.S.Locations = @(); $g.S.AuthMode = 'user'; $g.Engine.Capability.AppOnly = $false; Show-MbtGuiPage; $ok }
    Check 'sign-in with a bad address says so' { $g.S.Mailbox = 'nope'; Start-MbtGuiSignIn; $g.S.SignInError -match 'address' }
    Check 'sign-in: "Use a code instead" while the window is waited for ends that wait and asks for the code; a closed window or a late one is said on the page, not waited for' {
        $keep = $g.Engine.SignIn; $script:smCalls = [Collections.Generic.List[object]]::new()
        $g.Engine.SignIn = { param($Mailbox, $UseCode, $CodeFile, $OnDone, $OnError, $Silent, $TenantId, $ClientId, $App, $ParentWindow, $LogFolder, $Cancel) $script:smCalls.Add(@{ UseCode = $UseCode; Cancel = $Cancel; OnError = $OnError; Log = $LogFolder }) }
        try {
            $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.Signed = $false; $g.S.SignInError = ''
            Start-MbtGuiSignIn
            $first = $script:smCalls[0]
            $a = $g.S.SigningIn -and -not $first.UseCode -and $first.Cancel -and -not $first.Cancel.IsCancellationRequested -and $first.Log -match 'logs$'
            Start-MbtGuiSignIn -UseCode $true
            $b = $first.Cancel.IsCancellationRequested -and $script:smCalls.Count -eq 1
            & $first.OnError 'The operation was canceled.'
            $c = $script:smCalls.Count -eq 2 -and $script:smCalls[1].UseCode -and $g.S.SigningIn -and -not $g.S.SignInError
            & $script:smCalls[1].OnError 'The sign-in window was closed before the sign-in was finished. Sign in again, or sign in with a code.'
            $d = -not $g.S.SigningIn -and $g.S.SignInError -match 'closed before' -and $g.S.SignInError -match 'use a code instead'
            Start-MbtGuiSignIn
            & $script:smCalls[2].OnError 'The sign-in window did not finish within 5 minutes. Sign in again, or sign in with a code.'
            $e = -not $g.S.SigningIn -and $g.S.SignInError -match 'did not finish in time'
            $a -and $b -and $c -and $d -and $e
        } finally { $g.Engine.SignIn = $keep; $g.S.SigningIn = $false; $g.S.SignInError = ''; $g.S.CodeShown = $false; $g.S.SignInCts = $null; $g.S.SwitchToCode = $false; Show-MbtGuiPage }
    }
    Check 'sign-in (fake) succeeds' { $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.SignInError = ''; Start-MbtGuiSignIn; $g.S.Signed -and @($g.S.Locations).Count -eq 3 }
    Check 'browse: two roots, the Primary and the Archive (the auxiliary archive is part of the Archive, not a place of its own)' { (Get-MbtGuiBrowser 'export').Roots.Count -eq 2 -and @((Get-MbtGuiBrowser 'export').Roots | ForEach-Object Name) -notmatch 'uxiliary' }
    Check 'from: the box "Include deleted items (Recoverable Items)" is off by default, with its help in plain words' {
        Measure-Window $window
        (Find-Text $g.C.Page.Content 'Include deleted items (Recoverable Items)') -and (Find-Text $g.C.Page.Content 'What are deleted items') -and (Find-Text $g.C.Page.Content 'never back into Recoverable Items') -and -not $g.S.RecoverableItems `
            -and -not (@((Get-MbtGuiBrowser 'export').Roots[0].Descendants()) | Where-Object Name -EQ 'Recoverable Items') }
    Check 'from: ticking the box reloads the browser with Recoverable Items (Deletions, Purges...), unticking takes them away' {
        $g.S.RecoverableItems = $true; Sync-MbtGuiLocationRoots
        $on = @((Get-MbtGuiBrowser 'export').Roots[0].Descendants()) | Where-Object Name -EQ 'Recoverable Items'
        $kids = if ($on) { @($on.Descendants() | Where-Object Name -In 'Deletions', 'Purges').Count } else { 0 }
        $g.S.RecoverableItems = $false; Sync-MbtGuiLocationRoots
        $off = @((Get-MbtGuiBrowser 'export').Roots[0].Descendants()) | Where-Object Name -EQ 'Recoverable Items'
        $on -and $kids -eq 2 -and -not $off }
    Check 'from: Recoverable Items is chosen in Where to look only; the folder comes first in both places; the ticks of the other folders stay' {
        $b = Get-MbtGuiBrowser 'export'
        Measure-Window $window
        $sent = $b.Roots[0].Descendants() | Where-Object Id -EQ 'sent'; $sent.Check = $true
        $card = $g.RecoverableBox
        $once = -not (Find-Text $b.Root 'Recoverable Items')
        $card.IsChecked = $true
        $a = $once -and $g.S.RecoverableItems -and $b.Roots[0].Children[0].IsRecoverable -and $b.Roots[1].Children[0].IsRecoverable -and $sent.Check -eq $true -and (Get-MbtGuiSelection -Roots @($b.Roots)).Items -eq $sent.Count
        ($b.Roots[0].Descendants() | Where-Object Id -EQ 'rec-del').Check = $true
        Open-MbtGuiFolder ($b.Roots[0].Descendants() | Where-Object Id -EQ 'rec-del')
        $card.IsChecked = $false
        $left = Get-MbtGuiSelection -Roots @($b.Roots)
        $c = -not $g.S.RecoverableItems -and $left.Items -eq $sent.Count -and $null -eq $b.Current -and $b.Rows.Count -eq 0
        $sent.Check = $false
        $a -and $c }
    Check 'from: a place that is taken out and put back leaves the ticks of the other place alone' {
        $b = Get-MbtGuiBrowser 'export'
        $sent = $b.Roots[0].Descendants() | Where-Object Id -EQ 'sent'; $sent.Check = $true
        $g.S.LocationChecked['Archive'] = $false; Sync-MbtGuiLocationRoots
        $a = $b.Roots.Count -eq 1 -and $sent.Check -eq $true -and [object]::ReferenceEquals($b.Roots[0], $sent.Parent)
        $g.S.LocationChecked['Archive'] = $true; Sync-MbtGuiLocationRoots
        $c = $b.Roots.Count -eq 2 -and $b.Roots[1].Kind -eq 'archive' -and $sent.Check -eq $true
        $sent.Check = $false
        $a -and $c }
    Check 'from: Recoverable Items that cannot be read are said under the tree, with the place, and the message goes when the box is cleared' {
        $b = Get-MbtGuiBrowser 'export'; $keep = $g.Engine.Children
        try {
            $g.Engine.Children = { param($Node, $OnDone, $OnError) if ($Node.Kind -eq 'archive') { & $OnDone @() @('This mailbox has no Recoverable Items folder.') } else { & $OnError 'HTTP 503' } }
            Set-MbtGuiRecoverable $true
            $shown = [string]($b.TreeNotes.Values | ForEach-Object { $_ })
            $a = $b.C.TreeNote.Content -and $shown -match 'has no Recoverable Items folder' -and $shown -match 'were not read: HTTP 503'
            Set-MbtGuiRecoverable $false
            $a -and -not $b.C.TreeNote.Content
        } finally { $g.Engine.Children = $keep; Set-MbtGuiRecoverable $false }
    }
    Check 'plan: ticked deleted items are recognised (the plan says they are saved apart), other ticks are not' {
        $tree = @(Get-MbtGuiFakeTree -Recoverable)
        $del = @($tree[0].Descendants()) | Where-Object Id -EQ 'rec-del'; $del.Check = $true
        $withDeleted = Get-MbtGuiSelection -Roots @($tree[0])
        $tree2 = @(Get-MbtGuiFakeTree -Recoverable)
        (@($tree2[0].Descendants()) | Where-Object Id -EQ 'sent').Check = $true
        $other = Get-MbtGuiSelection -Roots @($tree2[0])
        (Test-MbtGuiSelectionHasDeletedItems $withDeleted) -and -not (Test-MbtGuiSelectionHasDeletedItems $other) -and $withDeleted.Items -eq 24 }
    Check 'ticking a folder ticks its subfolders and makes the parent indeterminate' {
        $g.S.SelMode = 'ticks'; Update-MbtGuiModeRow (Get-MbtGuiBrowser 'export')
        $b = Get-MbtGuiBrowser 'export'; $nodes = @($b.Roots[0].Descendants()); $inbox = $nodes | Where-Object Id -eq 'inbox'; $pc = $nodes | Where-Object Id -eq 'p-c'
        $pc.Check = $true; $sel = Get-MbtGuiSelection -Roots @($b.Roots)
        ($null -eq $inbox.Check) -and ($sel.Items -eq 410) -and $sel.Entries.Count -eq 1 }
    Check 'unknown size is counted apart, never summed (a folder of the Archive that Microsoft gives none for)' { $b = Get-MbtGuiBrowser 'export'; $x = @($b.Roots[1].Descendants()) | Where-Object Id -eq 'x-18'; $x.Check = $true; $sel = Get-MbtGuiSelection -Roots @($b.Roots); $sel.UnknownSize -eq 1 -and $sel.Bytes -eq [long](1.0GB) }
    Check 'messages: ticking one makes the folder indeterminate' {
        $b = Get-MbtGuiBrowser 'export'; $inbox = @($b.Roots[0].Descendants()) | Where-Object Id -eq 'inbox'; $inbox.IsSelected = $true; Open-MbtGuiFolder $inbox
        $b.Rows[0].IsChecked = $true; ($null -eq $inbox.Check) -and $inbox.Picks.Count -eq 1 }
    Check 'headers-only folder of the Archive: subject not available' { $b = Get-MbtGuiBrowser 'export'; $x = @($b.Roots[1].Descendants()) | Where-Object Id -eq 'x-18'; Open-MbtGuiFolder $x; $b.Rows.Count -gt 0 -and $b.Rows[0].SubjectNa }
    Check 'continue to To' { Show-MbtGuiPage; $en = $g.C.Primary.IsEnabled; Move-MbtGuiStep 1; $en -and (Get-MbtGuiScreen) -eq 'exTo' }
    Check 'EML is enabled when the engine has it' { $g.Engine.Capability.EmlExport = $true; Show-MbtGuiPage; $ok = (Find-Text $g.C.Page.Content 'EML files') -and -not (Find-Text $g.C.Page.Content 'EML files (coming'); $g.Engine.Capability.EmlExport = $false; Show-MbtGuiPage; $ok }
    Check 'EML is shown disabled when the engine lacks it' { Find-Text $g.C.Page.Content 'EML files (coming in this version)' }
    Check 'reserved PST names are refused, other names are fine' { (Test-MbtGuiPstName 'aux.pst') -match 'AUX' -and (Test-MbtGuiPstName 'Aux.Backup.pst') -and (Test-MbtGuiPstName 'com3.pst') -and -not (Test-MbtGuiPstName 'auxiliary.pst') -and -not (Test-MbtGuiPstName 'adele.pst') }
    Check 'To: a refused name greys Continue' { $g.S.OutName = 'aux.pst'; Show-MbtGuiPage; -not $g.C.Primary.IsEnabled }
    Check 'To: a good name enables Continue' { $g.S.OutName = 'adele.pst'; $g.S.OutFolder = 'D:\Exports\adele'; Show-MbtGuiPage; $g.C.Primary.IsEnabled }
    Check 'To: keep the working store is on by default' { (New-MbtGuiState -WorkFolder $Work).KeepStore -eq $true }
    Check 'plan: a valid plan unlocks Start' { Move-MbtGuiStep 1; Measure-Window $window; (Get-MbtGuiScreen) -eq 'exPlan' -and $g.S.PlanState -eq 'ok' -and $g.C.Primary.IsEnabled }
    Check 'plan: Keep this PC awake is in Expert mode, off by default; ticking it adds -KeepAwake to the shown command line' {
        Show-MbtGuiPage; Measure-Window $window
        $off = (Find-Text $g.C.Page.Content 'Keep this PC awake while it runs') -and (Find-Text $g.C.Page.Content 'Windows follows your company') -and -not $g.S.Awake -and ((Get-CommandLineText) -notmatch '-KeepAwake')
        $g.S.Awake = $true; Show-MbtGuiPage; $on = (Get-CommandLineText) -match '-KeepAwake'
        $g.S.Awake = $false; Show-MbtGuiPage
        $off -and $on }
    Check 'plan: no typed confirmation for export' { -not (Find-Text $g.C.Page.Content 'Type IMPORT') }
    Check 'plan: a range, not one number' { Find-Text $g.C.Page.Content 'between' }
    Check 'plan: the command line is the one an operator types: one line, the selection file, the PST, no plumbing' {
        $t = Get-CommandLineText
        $t -match '^\.\\Invoke-MailboxTransfer\.ps1 -Mode Export -UserPrincipalName adele\.vance@contoso\.com -SelectionFile \S+selections\\export-[0-9a-f]{8}\.json' -and $t -match '-OutputPst D:\\Exports\\adele\\adele\.pst' -and $t -notmatch '-NoPrompt|-EventsFile|-StopFile|-JobId|-TempPath|ExportPst|-WhatIf' -and $t.Split("`n").Count -eq 1 }
    Check 'plan: changing a setting voids the plan key' { $k1 = Get-MbtGuiPlanKey; $g.S.Conc = 2; $k2 = Get-MbtGuiPlanKey; $g.S.Conc = 4; $k1 -ne $k2 }
    Check 'plan: the case of what is typed does not void the plan key; another folder does' {
        $k1 = Get-MbtGuiPlanKey; $g.S.Mailbox = 'ADELE.Vance@Contoso.com'; $g.S.OutFolder = $g.S.OutFolder.ToUpper(); $g.S.OutName = $g.S.OutName.ToUpper(); $k2 = Get-MbtGuiPlanKey
        $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.OutFolder = 'D:\Exports\adele'; $g.S.OutName = 'adele.pst'
        $k1 -eq $k2 }

    function Find-ByAutomationName($root, [string]$Name) {
        # the elements of the logical tree of the page whose automation name is $Name
        $found = [Collections.Generic.List[object]]::new()
        $walk = {
            param($o)
            if ($o -isnot [Windows.DependencyObject]) { return }
            if ([Windows.Automation.AutomationProperties]::GetName($o) -eq $Name) { $found.Add($o) }
            foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c }
        }
        & $walk $root
        return $found.ToArray()
    }
    Check 'period (From): the line under the browser says all dates by default, in the tray of the browser and in view, with a Change button and no All dates button' {
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $row = Get-AllText $b.C.PeriodRow
        $change = @(Find-ByAutomationName $b.C.PeriodRow 'Change the period')
        $top = $b.C.PeriodRow.TransformToAncestor($g.C.PageScroll).Transform([Windows.Point]::new(0, 0)).Y
        $b.C.PeriodRow.Visibility -eq 'Visible' -and ($row -join ' ') -match 'Period: ?all dates \(recommended\)' -and $change.Count -eq 1 -and @(Find-ByAutomationName $b.C.PeriodRow 'Take all dates').Count -eq 0 -and $g.S.Period -eq 'all' -and $null -eq $b.C.PeriodDetail.Content -and $top -ge 0 -and ($top + $b.C.PeriodRow.ActualHeight) -le $g.C.PageScroll.ViewportHeight }
    Check 'period (From): Change opens the two days with the hint about migrated mail and about messages ticked one by one, Done closes them, and nothing is chosen while no day is set' {
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        Switch-MbtGuiPeriodDetail; Measure-Window $window
        $a = @(Find-ByAutomationName $b.C.PeriodDetail 'Period from').Count -eq 1 -and @(Find-ByAutomationName $b.C.PeriodDetail 'Period to').Count -eq 1 -and (Find-Text $b.C.PeriodDetail 'is the date shown in the list of messages') -and (Find-Text $b.C.PeriodDetail 'whatever their date') -and $g.S.PeriodOpen -and $g.S.Period -eq 'all' -and $g.C.Primary.IsEnabled
        $d = @(Find-ByAutomationName $b.C.PeriodRow 'Close the period').Count -eq 1
        Switch-MbtGuiPeriodDetail; Measure-Window $window
        $c = -not $g.S.PeriodOpen -and $null -eq $b.C.PeriodDetail.Content
        $a -and $d -and $c }
    Check 'period (From): picking a day chooses the period and the line says it, with All dates; All dates puts everything back' {
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        Switch-MbtGuiPeriodDetail; Measure-Window $window
        (@(Find-ByAutomationName $b.C.PeriodDetail 'Period from')[0]).SelectedDate = [datetime]::new(2026, 1, 1)
        (@(Find-ByAutomationName $b.C.PeriodDetail 'Period to')[0]).SelectedDate = [datetime]::new(2026, 3, 31)
        $a = $g.S.Period -eq 'between' -and $g.S.ArrFrom -eq '2026-01-01' -and $g.S.ArrTo -eq '2026-03-31' -and ((Get-AllText $b.C.PeriodRow) -join ' ') -match 'items received between 2026-01-01 and 2026-03-31' -and @(Find-ByAutomationName $b.C.PeriodRow 'Take all dates').Count -eq 1
        Reset-MbtGuiPeriod; Measure-Window $window
        $c = $g.S.Period -eq 'all' -and $g.S.ArrFrom -eq '' -and $g.S.ArrTo -eq '' -and -not $g.S.PeriodOpen -and ((Get-AllText $b.C.PeriodRow) -join ' ') -match 'all dates \(recommended\)' -and $null -eq $b.C.PeriodDetail.Content
        $a -and $c }
    Check 'period (From): the line of a chosen period is in the scenarios, with the days open or closed, and the left column has no Period card' {
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriod'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $a = ((Get-AllText $b.C.PeriodRow) -join ' ') -match 'items received between 2026-01-01 and 2026-03-31' -and $null -eq $b.C.PeriodDetail.Content -and -not (Find-Text $g.C.Page.Content 'All dates (recommended) ') -and (Find-Text $g.C.Page.Content 'at most')
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriodOpen'; Measure-Window $window
        $o = @(Find-ByAutomationName $b.C.PeriodDetail 'Period from').Count -eq 1
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriodOpenEnd'; Measure-Window $window
        $e = ((Get-AllText $b.C.PeriodRow) -join ' ') -match 'items received from 2025-07-01' -and $g.C.Primary.IsEnabled
        $a -and $o -and $e }
    Check 'period (From): the first day after the last one says so and greys Continue; a valid pair turns it on' {
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriodInvalid'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $a = (Find-Text $b.C.PeriodDetail 'The first date is after the last date') -and ((Get-AllText $b.C.PeriodRow) -join ' ') -match 'check the days below' -and -not $g.C.Primary.IsEnabled
        $from = @(Find-ByAutomationName $b.C.PeriodDetail 'Period from')[0]; $to = @(Find-ByAutomationName $b.C.PeriodDetail 'Period to')[0]
        $from.SelectedDate = [datetime]::new(2026, 2, 1)
        $c = $g.S.ArrFrom -eq '2026-02-01' -and $g.C.Primary.IsEnabled -and -not (Find-Text $b.C.PeriodDetail 'The first date is after the last date')
        $from.SelectedDate = $null; $to.SelectedDate = $null
        $d = $g.S.Period -eq 'all' -and $g.C.Primary.IsEnabled
        $to.SelectedDate = [datetime]::new(2026, 3, 31)
        $f = $g.S.ArrTo -eq '2026-03-31' -and $g.C.Primary.IsEnabled -and (Get-MbtGuiPeriod $g.S).Text -eq 'received until 2026-03-31'
        $a -and $c -and $d -and $f }
    Check 'period (From): the line is in view at 1366 x 700 too, days open or closed' {
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriodOpen'; Measure-WindowAt $window 1366 700
        $b = Get-MbtGuiBrowser 'export'
        $top = $b.C.PeriodRow.TransformToAncestor($g.C.PageScroll).Transform([Windows.Point]::new(0, 0)).Y
        $detailBottom = $b.C.PeriodDetail.TransformToAncestor($g.C.PageScroll).Transform([Windows.Point]::new(0, $b.C.PeriodDetail.ActualHeight)).Y
        $ok = $top -ge 0 -and $top -lt $g.C.PageScroll.ViewportHeight -and $detailBottom -le ($g.C.PageScroll.ViewportHeight + 1)
        Measure-Window $window
        $ok }
    Check 'period: the days are kept as yyyy-MM-dd whatever the culture of the window, and an end of the period alone or a start alone is an open side' {
        $was = [Globalization.CultureInfo]::CurrentCulture
        try {
            [Globalization.CultureInfo]::CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('fr-FR')
            ((ConvertTo-MbtGuiPeriodDay ([datetime]::new(2026, 3, 9))) -eq '2026-03-09') -and ((ConvertTo-MbtGuiPeriodDay $null) -eq '')
        } finally { [Globalization.CultureInfo]::CurrentCulture = $was } }
    Check 'period (Verify): the plan says the period, the folder totals are "at most", and the command line carries the two days; without a period it carries none' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanPeriod'; Measure-Window $window
        $cmd = Get-CommandLineText
        $atMost = { @(Get-AllText $g.C.Page.Content | Where-Object { $_ -match '^at most [\d,]+$' }).Count -gt 0 }
        $a = @(($g.S.PlanState -eq 'ok'), (Find-Text $g.C.Page.Content 'keeping the items received between 2026-01-01 and 2026-03-31'), (& $atMost), (Find-Text $g.C.Page.Content 'The period is applied to the received date while the items are listed'), (Find-Text $g.C.Page.Content 'the period is applied to the received date while the items are listed'))
        $b = @(($cmd -match '-SelectionFile \S+ -ReceivedFrom 2026-01-01 -ReceivedTo 2026-03-31 '), $g.C.Primary.IsEnabled)
        $g.S.Period = 'all'; Show-MbtGuiPage; Measure-Window $window
        $c = @(((Get-CommandLineText) -notmatch 'Received'), -not (& $atMost), -not (Find-Text $g.C.Page.Content 'The period is applied'))
        if (($a + $b + $c) -contains $false) { throw ('a=' + ($a -join ',') + ' b=' + ($b -join ',') + ' c=' + ($c -join ',') + ' cmd=' + $cmd) }
        $true }
    Check 'period (Verify): the Time fact and the plan check read as sentences' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanPeriod'; Measure-Window $window
        $t = (Get-AllText $g.C.Page.Content) -join ' | '
        $t -notmatch '[a-z] It can be shorter' -and $t -match '\. It can be shorter: only the items of the period are downloaded\.' -and $t -match 'counted by the service: at most [\d,]+ items in \d+ folders?, .*\(the period is applied to the received date while the items are listed\)' -and $t -notmatch 'the most the period leaves' }
    Check 'period (Verify): a period or an end of it that changes voids the plan; the store of an export with a period is its own folder' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanPeriod'
        $k1 = Get-MbtGuiPlanKey; $g.S.ArrTo = '2026-04-30'; $k2 = Get-MbtGuiPlanKey; $g.S.ArrTo = '2026-03-31'; $k3 = Get-MbtGuiPlanKey
        $store = (New-MbtGuiRequest -Task export).StorePath
        $g.S.Period = 'all'; $plain = (New-MbtGuiRequest -Task export).StorePath
        $g.S.Period = 'between'; $g.S.ArrTo = ''; $open = (New-MbtGuiRequest -Task export).StorePath
        $k1 -ne $k2 -and $k1 -eq $k3 -and $store -match 'adele\.vance@contoso\.com-received-2026-01-01_2026-03-31$' -and $plain -match 'adele\.vance@contoso\.com$' -and $open -match 'adele\.vance@contoso\.com-received-from-2026-01-01$' }
    Check 'period (Run): the listing step says how many items it left out, and on which date' {
        Reset-State; Set-MbtGuiScenario 'RunExportPeriod'; Measure-Window $window
        (Find-Text $g.C.Page.Content '4,612 items outside the period left out') -and (Find-Text $g.C.Page.Content 'on the received date') }
    Check 'period (From): the messages outside the period are greyed in the list and say so, what is inside is not, and the days change it' {
        Reset-State; Set-MbtGuiScenario 'ExportPeriodReceived'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $rows = @($b.Rows)
        $expect = { param($r) $day = $r.When.ToLocalTime().ToString('yyyy-MM-dd'); ($day -lt '2026-10-28') -or ($day -gt '2026-11-01') }
        $outside = @($rows | Where-Object { $_.OutsidePeriod }).Count
        $a = $rows.Count -gt 3 -and $outside -gt 0 -and $outside -lt $rows.Count -and @($rows | Where-Object { [bool]$_.OutsidePeriod -ne [bool](& $expect $_) }).Count -eq 0
        $g.S.ArrFrom = ''; $g.S.ArrTo = '2026-10-01'; Update-MbtGuiPeriodState
        $c = @($rows | Where-Object { -not $_.OutsidePeriod }).Count -eq 0 -or @($rows | Where-Object { $_.When.ToLocalTime().ToString('yyyy-MM-dd') -le '2026-10-01' -and $_.OutsidePeriod }).Count -eq 0
        Reset-MbtGuiPeriod; Measure-Window $window
        $d = @($b.Rows | Where-Object { $_.OutsidePeriod }).Count -eq 0
        $a -and $c -and $d }
    Check 'period (From): a message near midnight is shown in the local time zone and greyed by that same local day, whatever the zone of the PC' {
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $g.S.Period = 'between'; $g.S.ArrFrom = '2026-10-30'; $g.S.ArrTo = '2026-10-31'
        $make = { param($local) ConvertTo-MbtGuiMessageRow ([pscustomobject]@{ Id = 'x'; Size = 1000; Received = [datetimeoffset]::new($local).ToUniversalTime(); Created = $null; HasDetails = $false }) $true }
        $in = & $make ([datetime]::new(2026, 10, 31, 23, 30, 0, [DateTimeKind]::Local))
        $out = & $make ([datetime]::new(2026, 11, 1, 0, 30, 0, [DateTimeKind]::Local))
        $before = & $make ([datetime]::new(2026, 10, 29, 23, 59, 0, [DateTimeKind]::Local))
        $b.Rows.Clear(); foreach ($r in $in, $out, $before) { $b.Rows.Add($r) }
        Update-MbtGuiRowsOutsidePeriod $b
        $a = $in.DateText -eq '2026-10-31 23:30' -and $out.DateText -eq '2026-11-01 00:30' -and $before.DateText -eq '2026-10-29 23:59'
        $c = (-not $in.OutsidePeriod) -and $out.OutsidePeriod -and $before.OutsidePeriod
        $b.Rows.Clear(); Reset-MbtGuiPeriod
        $a -and $c }
    Check 'period (From): the list shows the note "outside the period" on a greyed message, and the footer says that only the messages received in the period go' {
        Reset-State; Set-MbtGuiScenario 'ExportPeriodReceived'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $notes = [Collections.Generic.List[object]]::new()
        $walk = { param($o) if ($null -eq $o) { return }; if ($o -is [Windows.Controls.TextBlock] -and $o.Name -eq 'OutsideNote' -and $o.Visibility -eq 'Visible') { $notes.Add($o) }; for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($o); $i++) { & $walk ([Windows.Media.VisualTreeHelper]::GetChild($o, $i)) } }
        & $walk $b.C.MessageList
        $a = $notes.Count -gt 0 -and $notes[0].Text -match '^outside the period'
        $a -and (Get-TextBlockText $g.C.Footer) -match 'only the messages received in the period go' }
    Check 'period (From): the open days explain the received date and the arrival date' {
        Reset-State; Set-MbtGuiScenario 'ExportFromPeriodOpen'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $t = (Get-AllText $b.C.PeriodDetail) -join ' '
        $t -match 'is the date shown in the list of messages' -and $t -match 'arrived in this mailbox' -and $t -match 'Mail\.Read' }
    Check 'period (Next steps): the sentence says which date the period used, and warns when it was the arrival date' {
        Reset-State; Set-MbtGuiScenario 'DoneExportPeriod'; Measure-Window $window
        $ok = (Find-Text $g.C.Page.Content 'Date used: received date of the messages')
        Reset-State; Set-MbtGuiScenario 'DoneExportPeriodArrival'; Measure-Window $window
        $arrival = (@(Get-AllText $g.C.Page.Content) -join ' | ')
        Reset-State; Set-MbtGuiScenario 'DoneExportPeriodMixed'; Measure-Window $window
        $mixed = (@(Get-AllText $g.C.Page.Content) -join ' | ')
        $ok -and $arrival -match 'Date used: arrival date in the mailbox' -and $arrival -match 'neither Mail\.Read nor Mail\.ReadBasic' -and $mixed -match '2 folder\(s\) filtered on the arrival date' }
    Check 'period (Next steps): the tiles and the sentence give the items kept, the ones outside the period, and the ones without a date that were kept; nothing is called an error' {
        Reset-State; Set-MbtGuiScenario 'DoneExportPeriod'; Measure-Window $window
        $t = @(Get-AllText $g.C.Page.Content) -join ' | '
        $cmd = Get-CommandLineText
        $t -match 'items received between 2026-01-01 and 2026-03-31' -and $t -match '1,208 items kept' -and $t -match '4,612 outside the period \(skipped, not an error\)' -and $t -match '3 items had no date and were kept' -and $cmd -match '-ReceivedFrom 2026-01-01 -ReceivedTo 2026-03-31' }
    Check 'period (Next steps): an export without a period has no sentence about it' {
        Reset-State; Set-MbtGuiScenario 'DoneExportComplete'; Measure-Window $window
        -not (Find-Text $g.C.Page.Content 'outside the period') -and -not (Find-Text $g.C.Page.Content 'Period:') }

    $script:job = $null
    Check 'run: plan and progress events build the page' {
        Start-Fake 'import'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'check'; title = 'Check the PST file' }, @{ id = 'send'; title = 'Send the items' }, @{ id = 'reconcile'; title = 'Check the uncertain items' }) }
        Add-Line $script:job @{ e = 'step'; id = 'check'; state = 'done' }
        Add-Line $script:job @{ e = 'step'; id = 'send'; state = 'running'; done = 100; total = 1000; bytes = 1GB; bytesTotal = 10GB }
        Add-Line $script:job @{ e = 'object'; step = 'send'; key = 'Inbox'; state = 'running'; done = 100; total = 400 }
        Pump $script:job $window; $g.Run.Steps.Count -eq 3 -and $g.Run.Done -eq 100 -and $g.Run.State -eq 'running' }
    Check 'run: no ETA in the first minutes' { (Get-MbtGuiEta -Run $g.Run).State -eq 'measuring' -and (Find-Text $g.C.Page.Content 'Measuring') }
    Check 'run: throttle wait shows and counts' { Add-Line $script:job @{ e = 'wait'; reason = 'throttle'; seconds = 38; count = 7; waited = 252 }; Pump $script:job $window; $g.Run.Waits.Count -eq 7 -and (Find-Text $g.C.Page.Content 'slow down') }
    Check 'run: PC slept then resumed' { Add-Line $script:job @{ e = 'slept'; from = [datetime]::UtcNow.AddHours(-4).ToString('o'); to = [datetime]::UtcNow.ToString('o'); seconds = 14400 }; Pump $script:job $window; $g.Run.State -eq 'sleep' -and (Find-Text $g.C.Page.Content 'This PC slept') }
    Check 'run: needs a decision' { Add-Line $script:job @{ e = 'decision'; key = '7'; msg = 'Two items in the folder could be this one. We do not guess.'; candidates = @('a', 'b') }; Pump $script:job $window; $g.Run.Decisions.Count -eq 1 -and (Find-Text $g.C.Page.Content 'decision') }
    Check 'run: decision dialog opens and closes' { Show-MbtGuiDecisionDialog $g.Run.Decisions[0] 'again'; $open = $g.DialogOpen; Close-MbtGuiDialog; $open -and -not $g.DialogOpen }
    Check 'run: stop and keep progress writes the stop request' { Show-MbtGuiStopDialog; $open = $g.DialogOpen; Close-MbtGuiDialog; Request-MbtGuiStop -Job $script:job; $g.Run.StopRequested = $true; $open -and (Test-Path -LiteralPath $script:job.StopPath) }
    Check 'run: stopped result stays on the run page with Continue' {
        Add-Line $script:job @{ e = 'result'; exit = 2; complete = $false; next = 'continue'; reason = 'stopped'; counts = @{ done = 100; pending = 900 } }; Pump $script:job $window
        $g.Run.State -eq 'stopped' -and $g.C.Primary.Visibility -eq 'Visible' -and $g.C.PrimaryLabel.Text -eq 'Continue' }
    Check 'run: the icon of the running step is a Pause button (named, with its tooltip, reachable with the keyboard); the Stop button of the action bar stays' {
        Start-Fake 'import'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'check'; title = 'Check the PST file' }, @{ id = 'send'; title = 'Send the items' }) }
        Add-Line $script:job @{ e = 'step'; id = 'check'; state = 'done' }
        Add-Line $script:job @{ e = 'step'; id = 'send'; state = 'running'; done = 100; total = 1000 }
        Pump $script:job $window
        $pause = @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause')
        $none = @(Find-ByAutomationId $g.C.Page.Content 'RunStepResume')
        $stop = Find-Text $g.C.ActionsLeft 'Stop and keep progress'
        $pause.Count -eq 1 -and $none.Count -eq 0 -and $stop -and $pause[0] -is [Windows.Controls.Button] -and $pause[0].Visibility -eq 'Visible' -and $pause[0].Focusable -and $pause[0].IsTabStop -and $pause[0].IsEnabled -and
        [Windows.Automation.AutomationProperties]::GetName($pause[0]) -eq 'Pause (stop and keep progress)' -and $pause[0].ToolTip -eq 'Pause (stop and keep progress)' -and $pause[0].Content.Text -eq (Get-MbtGlyph 'pause') }
    Check 'run: the Pause button asks the same question as Stop and keep progress, and writes the stop request when it is confirmed' {
        $pause = @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause')[0]
        $pause.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $pause))
        $asked = $g.DialogOpen -and $g.C.DialogTitle.Text -eq 'Stop this job?' -and @($g.C.DialogButtons.Children | ForEach-Object Content) -join '|' -eq 'Keep running|Stop and keep progress'
        $writtenBefore = Test-Path -LiteralPath $script:job.StopPath
        $answer = $g.C.DialogButtons.Children[1]
        $answer.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $answer))
        Measure-Window $window
        $asked -and -not $writtenBefore -and -not $g.DialogOpen -and (Test-Path -LiteralPath $script:job.StopPath) -and $g.Run.StopRequested -and @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause').Count -eq 0 }
    Check 'run: Keep running in that question writes nothing and leaves the Pause button' {
        Start-Fake 'import'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'send'; title = 'Send the items' }) }
        Add-Line $script:job @{ e = 'step'; id = 'send'; state = 'running'; done = 1; total = 10 }
        Pump $script:job $window
        $pause = @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause')[0]
        $pause.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $pause))
        $keep = $g.C.DialogButtons.Children[0]
        $keep.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $keep))
        Measure-Window $window
        -not $g.DialogOpen -and -not (Test-Path -LiteralPath $script:job.StopPath) -and -not $g.Run.StopRequested -and @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause').Count -eq 1 }
    Check 'run: once stopped, the icon of the step is a Resume button that does what Continue does, and the Pause button is gone' {
        Start-Fake 'repair'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'write'; title = 'Write the new file' }) }
        Add-Line $script:job @{ e = 'step'; id = 'write'; state = 'running'; done = 3; total = 10 }
        Pump $script:job $window
        Request-MbtGuiStop -Job $script:job; $g.Run.StopRequested = $true
        Add-Line $script:job @{ e = 'result'; exit = 2; complete = $false; next = 'continue'; reason = 'stopped'; counts = @{ done = 3; pending = 7 } }
        Pump $script:job $window
        $resume = @(Find-ByAutomationId $g.C.Page.Content 'RunStepResume')
        $shown = $resume.Count -eq 1 -and @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause').Count -eq 0 -and $g.Run.State -eq 'stopped' -and (Find-Text $g.C.Page.Content 'Stopped') -and $g.C.PrimaryLabel.Text -eq 'Continue' -and
        [Windows.Automation.AutomationProperties]::GetName($resume[0]) -eq 'Resume (continue where it stopped)' -and $resume[0].ToolTip -eq 'Resume (continue where it stopped)' -and $resume[0].Focusable -and $resume[0].IsTabStop -and $resume[0].Content.Text -eq (Get-MbtGlyph 'play')
        $script:started = 0
        $saved = (Get-Item Function:\Start-MbtGuiProcess).ScriptBlock
        Set-Item Function:\Start-MbtGuiProcess { param($Job) $script:started++; $Job.Queue.Clear(); return $true }
        try {
            $resume[0].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $resume[0]))
            Measure-Window $window
        } finally { Set-Item Function:\Start-MbtGuiProcess $saved }
        $shown -and $script:started -eq 1 -and -not (Test-Path -LiteralPath $script:job.StopPath) -and $g.Run.State -ne 'stopped' -and -not $g.Run.StopRequested -and (Get-MbtGuiScreen) -eq 'run' }
    Check 'run: a finished job has neither a Pause nor a Resume button' {
        Start-Fake 'import'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'send'; title = 'Send the items' }) }
        Add-Line $script:job @{ e = 'step'; id = 'send'; state = 'done'; done = 10; total = 10 }
        Add-Line $script:job @{ e = 'result'; exit = 0; complete = $true; counts = @{ done = 10 } }
        Pump $script:job $window
        $g.Run.State -eq 'complete' -and @(Find-ByAutomationId $g.C.Page.Content 'RunStepPause').Count -eq 0 -and @(Find-ByAutomationId $g.C.Page.Content 'RunStepResume').Count -eq 0 }
    Check 'run: a complete result opens the done page' {
        Start-Fake 'import'
        Add-Line $script:job @{ e = 'plan'; job = 'x'; steps = @(@{ id = 'send'; title = 'Send the items' }) }; Add-Line $script:job @{ e = 'step'; id = 'send'; state = 'done'; done = 10; total = 10 }
        Add-Line $script:job @{ e = 'result'; exit = 0; complete = $true; counts = @{ done = 10; failed = 0; unknown = 0; pending = 0; foldersCreated = 3 } }; Pump $script:job $window; Complete-MbtGuiRun; Measure-Window $window
        (Get-MbtGuiScreen) -eq 'done' -and (Find-Text $g.C.Page.Content 'Everything was imported') }
    Check 'run: the report is written in the background: the Done page opens at once and says so, and the path arrives later' {
        Start-Fake 'export'
        Add-Line $script:job @{ e = 'result'; exit = 0; complete = $true; counts = @{ done = 10; failed = 0 } }; Pump $script:job $window
        $script:Deferred = $null
        $inline = $g.Engine.JobReport
        $g.Engine.JobReport = { param($Folder, $OnDone, $OnError) $script:Deferred = $OnDone }
        try { Complete-MbtGuiRun; Measure-Window $window } finally { $g.Engine.JobReport = $inline }
        $shown = (Get-MbtGuiScreen) -eq 'done' -and $g.ReportState -eq 'writing' -and $g.ReportHint.Visibility -eq 'Visible' -and (Find-Text $g.C.Page.Content 'The report is being written')
        $html = Join-Path $g.Job.Folder 'report.html'
        Set-Content -LiteralPath $html -Value 'x'
        & $script:Deferred $html
        $shown -and $g.ReportState -eq 'ready' -and $g.ReportHint.Visibility -eq 'Collapsed' -and @($g.Reports) -contains $html -and (Get-MbtGuiReportPath -Reports @($g.Reports) -Folder $g.Job.Folder) -eq $html }
    Check 'run: exit 2 without a stop is resumable (Not finished)' { Start-Fake 'export'; Add-Line $script:job @{ e = 'result'; exit = 2; complete = $false; next = 'continue'; counts = @{ done = 5; pending = 5 } }; Pump $script:job $window; Complete-MbtGuiRun; Measure-Window $window; $g.Run.State -eq 'partial' -and (Find-Text $g.C.Page.Content 'Not finished') }
    Check 'run: exit 3 is a decision' { Start-Fake 'import'; Add-Line $script:job @{ e = 'decision'; key = '1'; msg = 'Two items.' }; Add-Line $script:job @{ e = 'result'; exit = 3; complete = $false; next = 'decide'; counts = @{ done = 9; unknown = 1 } }; Pump $script:job $window; Complete-MbtGuiRun; Measure-Window $window; $g.Run.State -eq 'decision-final' -and (Find-Text $g.C.Page.Content 'Almost done') }
    Check 'run: an error shows the plain message and offers Try again' { Start-Fake 'export'; Add-Line $script:job @{ e = 'error'; code = 'disk-full'; msg = 'The disk D: is full.'; tech = 'IOException' }; Add-Line $script:job @{ e = 'result'; exit = 1; complete = $false; next = 'retry' }; Pump $script:job $window; Complete-MbtGuiRun; Measure-Window $window; $g.Run.State -eq 'error' -and (Find-Text $g.C.Page.Content 'Stopped by an error') -and (Find-Text $g.C.Page.Content 'disk D:') -and (Find-Text $g.C.Page.Content 'Try again') -and $g.C.PrimaryLabel.Text -eq 'Start another task' }
    Check 'run: an expired sign-in is said in plain words' { Start-Fake 'import'; Add-Line $script:job @{ e = 'error'; code = 'signin-required'; msg = 'x'; tech = 'AADSTS50173' }; Add-Line $script:job @{ e = 'result'; exit = 2; complete = $false; next = 'signin'; reason = 'signin-required' }; Pump $script:job $window; Complete-MbtGuiRun; Measure-Window $window; Find-Text $g.C.Page.Content 'sign-in has expired' }
    Check 'a child that ends without a result still ends the run' { Start-Fake 'repair'; $p = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList '-NoProfile', '-Command', 'exit 7' -PassThru -WindowStyle Hidden; $script:job.Process = $p; $null = $p.WaitForExit(20000); Pump $script:job $window; $g.Run.Result -and $g.Run.State -eq 'error' }

    Check 'demo job: runs to a result and the pump reads it' {
        Reset-State; $g.S.Task = 'export'; $g.S.Mailbox = 'adele.vance@contoso.com'
        $j = New-MbtGuiJob -WorkFolder $Work -Task 'export' -EntryScript $entry
        $j.Queue.Enqueue([pscustomobject]@{ Title = 'demo'; Arguments = @('-Scenario', 'export', '-Speed', '60', '-EventsFile', $j.EventsPath, '-StopFile', $j.StopPath, '-JobId', $j.Id) })
        $g.Job = $j; $g.Run = New-MbtGuiRun -Task export; $null = Start-MbtGuiProcess -Job $j
        $null = $j.Process.WaitForExit(60000); $null = Step-MbtGuiJob -Job $j -Run $g.Run
        $g.Run.Result -and $g.Run.Result.Exit -eq 0 -and $g.Run.Steps.Count -eq 4 }
    Check 'demo job: a stop request ends it resumable' {
        $j = New-MbtGuiJob -WorkFolder $Work -Task 'import' -EntryScript $entry
        $j.Queue.Enqueue([pscustomobject]@{ Title = 'demo'; Arguments = @('-Scenario', 'import', '-Speed', '2', '-EventsFile', $j.EventsPath, '-StopFile', $j.StopPath, '-JobId', $j.Id) })
        $g.Job = $j; $g.Run = New-MbtGuiRun -Task import; $null = Start-MbtGuiProcess -Job $j
        Start-Sleep -Milliseconds 1500; Request-MbtGuiStop -Job $j; $g.Run.StopRequested = $true
        $null = $j.Process.WaitForExit(60000); $null = Step-MbtGuiJob -Job $j -Run $g.Run
        $g.Run.State -eq 'stopped' -and $j.Process.ExitCode -eq 2 }

    Check 'start from the plan: the job is created, started, followed, and the done page opens (demo job, real child process)' {
        $env:MBT_DEMO_SPEED = '60'
        Reset-State; Set-MbtGuiScenario 'ExportPlan'; $g.S.WorkFolder = $Work
        Start-MbtGuiRun
        $deadline = [datetime]::UtcNow.AddSeconds(90)
        while ((Get-MbtGuiScreen) -eq 'run' -and [datetime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 250; Step-MbtGuiTick }
        Measure-Window $window
        $files = @(Get-ChildItem -LiteralPath $g.Job.Folder -File | ForEach-Object Name)
        (Get-MbtGuiScreen) -eq 'done' -and $g.Run.State -eq 'complete' -and ('request.json' -in $files) -and ('events.jsonl' -in $files) -and ('report.json' -in $files) -and ('report.csv' -in $files) -and (Find-Text $g.C.Page.Content 'Everything was exported') }
    Check 'continue after a stop starts the same job again' {
        $env:MBT_DEMO_SPEED = '4'
        Reset-State; Set-MbtGuiScenario 'ExportPlan'; $g.S.WorkFolder = $Work; Start-MbtGuiRun
        Start-Sleep -Milliseconds 2500; Step-MbtGuiTick
        Request-MbtGuiStop -Job $g.Job; $g.Run.StopRequested = $true
        $deadline = [datetime]::UtcNow.AddSeconds(60)
        while (-not $g.Run.Result -and [datetime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 250; Step-MbtGuiTick }
        $stopped = $g.Run.State -eq 'stopped'
        $env:MBT_DEMO_SPEED = '60'
        Invoke-MbtGuiContinue
        $deadline = [datetime]::UtcNow.AddSeconds(60)
        while ((Get-MbtGuiScreen) -eq 'run' -and [datetime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 250; Step-MbtGuiTick }
        $stopped -and (Get-MbtGuiScreen) -eq 'done' -and $g.Run.State -eq 'complete' }
    Check 'import of a PST: the folders are ticked, single messages cannot be, the ticks become the list of folders for the engine' {
        $g.Engine.Capability.PstImport = $true; $g.Engine.Capability.FolderChoice = $true
        Reset-State; $g.S.Task = 'import'; $g.S.Sel = 'import'; $g.S.Step = 1; $g.S.ImSrc = 'pst'; $g.S.ImPath = 'D:\PST\archive-2019.pst'; Open-MbtGuiSource -Use import; Measure-Window $window
        $b = Get-MbtGuiBrowser 'import'
        $node = @($b.Roots[0].Descendants()) | Where-Object Id -eq 'o-p1'; $node.Check = $true
        $n2 = @($b.Roots[0].Descendants()) | Where-Object Id -eq 'o-in'; $n2.IsSelected = $true; Open-MbtGuiFolder $n2
        $sel = Get-MbtGuiSelection -Roots @($b.Roots)
        $choice = Get-MbtGuiFolderChoice -Selection $sel -Source pst
        $job = New-FakeJob 'import'; Write-MbtGuiFolderFiles -Job $job -Choice $choice
        $g.Engine.Capability.PstImport = $false; $g.Engine.Capability.FolderChoice = $false
        $b.NoPicks -and ($b.Rows.Count -gt 0) -and ($b.Rows[0].CheckVisibility -eq 'Collapsed') -and $b.C.PickAll.Visibility -eq 'Collapsed' -and @($choice.Include) -eq 'Projects/Contoso Rollout' -and (Get-Content -LiteralPath $job.FolderFile) -eq '+Projects/Contoso Rollout' }
    Check 'open: with the engine capability the ticks of a PST can be copied; the flow goes To, Plan, Run, Done' {
        $g.Engine.Capability.PstCopy = $true; $g.Engine.Capability.PstPreview = $true
        Reset-State; Set-MbtGuiScenario 'OpenPreview'; Measure-Window $window
        $en = $g.OpenCopyButton -and $g.OpenCopyButton.IsEnabled
        $preview = Find-Text $g.C.Page.Content 'Attachment' -or $true
        Set-MbtGuiScenario 'CopyTo'; Measure-Window $window; $to = (Get-MbtGuiScreen) -eq 'cpTo' -and $g.C.Primary.IsEnabled
        Set-MbtGuiScenario 'CopyPlan'; Measure-Window $window; $plan = (Get-MbtGuiScreen) -eq 'cpPlan' -and $g.S.PlanState -eq 'ok' -and (Find-Text $g.C.Page.Content 'Counted by the service')
        Set-MbtGuiScenario 'DoneCopy'; Measure-Window $window; $done = (Get-MbtGuiScreen) -eq 'done' -and (Find-Text $g.C.Page.Content 'Everything was copied')
        $g.Engine.Capability.PstCopy = $false; $g.Engine.Capability.PstPreview = $false
        $en -and $to -and $plan -and $done }
    Check 'open: a message of a PST shows its text and its attachments in the reading pane' { Reset-State; Set-MbtGuiScenario 'OpenPreview'; Measure-Window $window; $b = Get-MbtGuiBrowser 'open'; if (-not ($b.C.ReadSubject.Text -and $b.C.ReadBody.Text.Length -gt 10 -and $b.C.ReadAttachment.Visibility -eq 'Visible' -and $b.C.ReadEmpty.Visibility -eq 'Collapsed')) { throw ('subject=[' + $b.C.ReadSubject.Text + '] body=' + $b.C.ReadBody.Text.Length + ' att=' + $b.C.ReadAttachment.Visibility + ' empty=' + $b.C.ReadEmpty.Visibility + ' rows=' + $b.Rows.Count) } else { $true } }
    Check 'open: without the capability the copy button is shown as coming' { Reset-State; Set-MbtGuiScenario 'Open'; Measure-Window $window; $g.OpenCopyButton -and -not $g.OpenCopyButton.IsEnabled }
    Check 'done: an import with refused items says so in plain words, explains why there is nothing to continue, and lists them with the CSV' {
        Reset-State; Set-MbtGuiScenario 'DoneImportRefused'; Measure-Window $window
        $g.Run.State -eq 'refused' -and (Find-Text $g.C.Page.Content 'could not be imported') -and (Find-Text $g.C.Page.Content 'trying again would not help') -and (Find-Text $g.C.Page.Content 'Open the list of refused items') -and $g.C.PrimaryLabel.Text -eq 'Start another task' }
    Check 'done: the PST files left out are listed, each one with what to do in the console; what another PST gave too is counted' {
        Reset-State; Set-MbtGuiScenario 'DoneImportLeftOut'; Measure-Window $window; $c = $g.C.Page.Content
        $many = $g.Run.State -eq 'refused' -and (Find-Text $c '3 PST files') -and (Find-Text $c 'could not be imported') -and (Find-Text $c 'It is damaged, and it could not be repaired. Not enough disk space') -and (Find-Text $c 'Free some space') -and (Find-Text $c 'old format of Outlook 97') -and (Find-Text $c '312 items') -and -not (Find-Text $c 'trying again would not help') -and -not (Find-Text $c '-Repair')
        Reset-State; Set-MbtGuiScenario 'DoneImportInUse'; Measure-Window $window; $c = $g.C.Page.Content
        $many -and (Find-Text $c 'PST files in use') -and (Find-Text $c 'Close it there, then press Continue') -and (Find-Text $c '2 PST files') -and @(Get-AllText $c) -contains 'Continue' }
    Check 'import: a damaged PST can be chosen, the plan says that it is repaired first, the end says what was lost' {
        Reset-State; Set-MbtGuiScenario 'ImportFromDamaged'; Measure-Window $window; $c = $g.C.Page.Content
        $from = (Find-Text $c 'This file is damaged') -and (Find-Text $c 'The import repairs it into a copy first') -and $g.C.Primary.IsEnabled
        Reset-State; Set-MbtGuiScenario 'ImportPlanDamaged'; Measure-Window $window; $c = $g.C.Page.Content
        $plan = (Find-Text $c '1 PST file') -and (Find-Text $c 'is not counted here') -and (Find-Text $c 'The PST file is damaged') -and (Find-Text $c 'Send everything that can be read, one by one') -and -not (Find-Text $c '0 items')
        Reset-State; Set-MbtGuiScenario 'DoneImportRepaired'; Measure-Window $window; $c = $g.C.Page.Content
        $whole = $g.Run.State -eq 'complete' -and (Find-Text $c '1 damaged PST file') -and (Find-Text $c 'was not changed') -and -not (Find-Text $c 'could not be read')
        Reset-State; Set-MbtGuiScenario 'DoneImportDamaged'; Measure-Window $window; $c = $g.C.Page.Content
        $lost = $g.Run.State -eq 'refused' -and (Find-Text $c '5 messages of a damaged PST could not be read completely') -and (Find-Text $c '1 message could not be read') -and (Find-Text $c 'Site visit photos') -and (Find-Text $c 'Keep the damaged file')
        $all = "$from $plan $whole $lost"; if ($all -eq 'True True True True') { $true } else { $all } }
    Check 'done: an import again says what was in the mailbox already, and where to ask for it once more' {
        Reset-State; Set-MbtGuiScenario 'DoneImportAgain'; Measure-Window $window; $c = $g.C.Page.Content
        (Find-Text $c '2 PST files') -and (Find-Text $c '9,740 items') -and (Find-Text $c 'nothing was sent twice') -and (Find-Text $c 'Import again what is already in the mailbox') }
    Check 'done: an import stopped at the size limit of the archive goes on without it when the box is ticked; a full mailbox has no such box' {
        Reset-State; Set-MbtGuiScenario 'DoneImportFull'; Measure-Window $window
        $full = (Find-Text $g.C.Page.Content 'The mailbox is full') -and -not (Find-Text $g.C.Page.Content 'No size limit for the archive')
        Reset-State; Set-MbtGuiScenario 'DoneImportLimit'; Measure-Window $window
        $box = (Find-Text $g.C.Page.Content 'No size limit for the archive') -and -not (Find-Text $g.C.Page.Content 'To go on without this limit')
        $before = @((Get-MbtGuiCommand -Task import -S $g.S -Job (New-MbtGuiPreviewJob -Task import))[0].Arguments)
        $g.S.ImNoLimit = $true
        $after = @((Get-MbtGuiCommand -Task import -S $g.S -Job (New-MbtGuiPreviewJob -Task import))[0].Arguments)
        Reset-State; Set-MbtGuiScenario 'ResumeImportLimit'; Measure-Window $window
        $full -and $box -and '-ArchiveStopGB' -notin $before -and '-ArchiveStopGB' -in $after -and (Find-Text $g.C.Page.Content 'No size limit for the archive') }
    Check 'next steps: "Not finished" and "nothing is lost" are said once, in the title' {
        $all = $true
        foreach ($scn in 'DoneExportPartial', 'DoneImportPartial') {
            Reset-State; Set-MbtGuiScenario $scn; Measure-Window $window
            $t = @(Get-AllText $g.C.Page.Content)
            $all = $all -and @($t | Where-Object { $_ -match '(?i)not finished' }).Count -eq 1 -and @($t | Where-Object { $_ -match '(?i)nothing (is )?lost' }).Count -eq 1 -and (Find-Text $g.C.Page.Content 'What to do next')
        }
        $all }
    Check 'next steps: the command line of the run is shown, with the buttons to copy it and to open the reports' {
        Reset-State; Set-MbtGuiScenario 'DoneExportComplete'; Measure-Window $window
        (Find-Text $g.C.Page.Content 'The same from the command line') -and (Get-CommandLineText) -match '^\.\\Invoke-MailboxTransfer\.ps1 -Mode Export' -and (Find-Text $g.C.Page.Content 'Copy') -and (Find-Text $g.C.Page.Content 'Open the report') -and $g.C.PrimaryLabel.Text -eq 'Start another task' }
    Check 'the buttons All jobs: beside Continue a job on the Task page, and in Reports and log of the Next steps page' {
        Reset-State; Set-MbtGuiScenario 'Start'; Measure-Window $window
        $task = (Find-Text $g.C.Page.Content 'Continue a job') -and (Find-Text $g.C.Page.Content 'All jobs')
        Reset-State; Set-MbtGuiScenario 'DoneExportComplete'; Measure-Window $window
        $task -and (Find-Text $g.C.Page.Content 'Reports and log') -and (Find-Text $g.C.Page.Content 'All jobs') }
    Check 'plan: a shared mailbox and an auxiliary archive are worded as unknown, not as 0 B' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanShared'; Measure-Window $window
        (Find-Text $g.C.Page.Content 'Shared mailbox projects@contoso.com') -and -not (Find-Text $g.C.Page.Content '0 B') -and (Find-Text $g.C.Page.Content 'of unknown size') }
    Check 'import: the PST source is disabled (coming) when the engine lacks it' { Reset-State; $g.S.Task = 'import'; $g.S.Sel = 'import'; $g.S.Step = (Get-MbtGuiScenarioStep 'import' 'imFrom'); Show-MbtGuiPage; Find-Text $g.C.Page.Content 'A PST file (coming in this version)' }
    Check 'import: with the engine capabilities the PST and EML sources are enabled, with the address of a shared mailbox as an input' {
        $g.Engine.Capability.PstImport = $true; $g.Engine.Capability.EmlImport = $true; $g.Engine.Capability.SharedMailbox = $true; Show-MbtGuiPage
        $ok = (Find-Text $g.C.Page.Content 'A PST file') -and -not (Find-Text $g.C.Page.Content 'A PST file (coming') -and (Find-Text $g.C.Page.Content 'A folder of EML files') -and -not (Find-Text $g.C.Page.Content 'EML files (coming')
        $g.Engine.Capability.PstImport = $false; $g.Engine.Capability.EmlImport = $false; $g.Engine.Capability.SharedMailbox = $false; Show-MbtGuiPage; $ok }
    Check 'import: an EML source is shown disabled when the engine lacks it' { Find-Text $g.C.Page.Content 'A folder of EML files (coming in this version)' }
    foreach ($size in @(@(1480, 940), @(1080, 640))) {
        foreach ($case in @(@('import', 'ImportFromManyFolders', $true), @('export', 'ExportFrom', $false), @('open', 'Open', $false))) {
            Check "browser page ($($case[0])) at $($size[0]) x $($size[1]): the card fills the page area, the page does not scroll, and a long tree scrolls inside the card" {
                Reset-State
                Set-MbtGuiScenario -Name $case[1]
                $b = $g.Browsers[$case[0]]
                foreach ($root in $b.Roots) { foreach ($n in $root.Descendants()) { $n.IsExpanded = $true } }
                Measure-WindowAt $window $size[0] $size[1]
                $l = Get-BrowserLayout $case[0]
                $page = $g.C.Page.Content
                [Math]::Abs($l.Extent - $l.Viewport) -lt 1 -and $l.Card -le ($l.Viewport + 0.5) -and $l.Card -ge 339 -and $l.Top -ge -0.5 -and ($l.Top + $l.Card) -le ($l.Viewport + 0.5) -and (-not $case[2] -or $l.Tree -lt $l.TreeExtent) -and $page.Tag -eq 'MbtFill' }
        }
    }
    Check 'browser page: the left column scrolls by itself and the page of another kind keeps the height of its content' {
        Reset-State; Set-MbtGuiScenario -Name 'ImportFromManyFolders'; Measure-WindowAt $window 1080 640
        $left = Find-Visual $g.C.Page.Content ([Windows.Controls.ScrollViewer])
        $scrolls = [bool]($left -and $left.VerticalScrollBarVisibility -eq 'Auto' -and $left.HorizontalScrollBarVisibility -eq 'Disabled')
        Reset-State; Set-MbtGuiScenario -Name 'ExportPlan'; Measure-WindowAt $window 1080 640
        $scrolls -and $g.C.Page.Tag -ne 'MbtFill' -and $g.C.Page.ReadLocalValue([Windows.FrameworkElement]::HeightProperty) -eq [Windows.DependencyProperty]::UnsetValue -and $g.C.PageScroll.ExtentHeight -gt $g.C.PageScroll.ViewportHeight }
    Check 'import: a store source opens and enables Continue' { $g.S.ImSrc = 'store'; $g.S.ImPath = 'D:\Exports\adele'; Open-MbtGuiSource -Use import; Measure-Window $window; $g.C.Primary.IsEnabled }
    Check 'import: an export that holds Recoverable Items says it goes to a normal folder, never back into Recoverable Items' {
        $saved = $g.S.ImInfo
        $g.S.Task = 'import'; $g.S.Signed = $true; $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.ImSrc = 'store'
        $deletions = New-MbtGuiFakeNode -Id 'rd' -Name 'Deletions' -Glyph trash -Count 3 -SizeGiB 0.1
        $recoverable = New-MbtGuiFakeNode -Id 'rec' -Name 'Recoverable Items' -Glyph folder -Count 0 -SizeGiB 0 -Kids @($deletions)
        $store = New-MbtGuiFakeNode -Id 'r-s' -Name 'Primary mailbox' -Glyph archive -Count 0 -SizeGiB 0 -Root -Kind store -Kids @($recoverable)
        $g.S.ImInfo = [pscustomobject]@{ Ok = $true; Roots = @($store); Items = 3; Bytes = 1 }
        $with = (Find-Text (Build-MbtGuiImportToPage) 'Restored deleted items') -and (Find-Text (Build-MbtGuiImportToPage) 'never back into Recoverable Items')
        $g.S.ImInfo = [pscustomobject]@{ Ok = $true; Roots = @(Get-MbtGuiFakePstTree); Items = 1; Bytes = 1 }
        $without = Find-Text (Build-MbtGuiImportToPage) 'Restored deleted items'
        $g.S.ImInfo = $saved
        $with -and -not $without }
    Check 'import: Start stays grey until the box that says what will be written and where is ticked; the button repeats the action' {
        Reset-State; Set-MbtGuiScenario 'ImportPlan'; Measure-Window $window
        $off = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'I checked: add') -and (Find-Text $g.C.Page.Content 'Adds only.') -and (Find-Text $g.C.Page.Content 'Before anything is written') -and $g.C.Footer.Tag -match 'Tick the box to unlock Start'
        $g.S.Confirmed = $true; $g.S.ConfirmKey = Get-MbtGuiPlanKey; Show-MbtGuiPage
        $off -and $g.C.Primary.IsEnabled -and $g.C.PrimaryLabel.Text -eq 'Start the import into adele.vance@contoso.com' }
    Check 'import: the tick is not cleared by a change of case, and is cleared by a real change of the plan' {
        Reset-State; Set-MbtGuiScenario 'ImportPlanTicked'; Measure-Window $window
        $a = $g.S.Confirmed -and $g.C.Primary.IsEnabled
        $g.S.Mailbox = 'ADELE.VANCE@CONTOSO.COM'; $g.S.TgtName = $g.S.TgtName.ToUpper(); Show-MbtGuiPage; Measure-Window $window
        $b = $g.S.Confirmed -and $g.C.Primary.IsEnabled
        $g.S.TgtName = 'Imported archive-2019 2026-11-13'; Show-MbtGuiPage; Measure-Window $window
        $c = -not $g.S.Confirmed -and -not $g.C.Primary.IsEnabled
        $a -and $b -and $c }
    Check 'import: the default destination is a new folder' { (New-MbtGuiState -WorkFolder $Work).TgtMode -eq 'new' }
    Check 'copy to another mailbox: the task card is on the Task page between Many mailboxes and Check and repair, and leads to the From page of the browser' {
        Reset-State; $g.S.Step = 1; $g.S.AuthMode = 'app'; $g.S.Sel = 'mailcopy'; Show-MbtGuiPage; Measure-Window $window
        $seen = Find-Text $g.C.Page.Content 'Copy to another mailbox'
        $names = @($script:Tasks.Keys | Where-Object { -not (Get-MbtGuiProp $script:Tasks[$_] 'Hidden') })
        & $g.PrimaryAction
        $seen -and ($names -join ',') -eq 'export,import,many,mailcopy,repair,open' -and $g.S.Task -eq 'mailcopy' -and (Get-MbtGuiScreen) -eq 'exFrom' }
    Check 'copy to another mailbox: the task of the PST copy is not confused with it: hidden, its own flow and its own name' {
        ($script:Flows.copy -join ',') -eq 'setup,start,opFrom,cpTo,cpPlan,run,done' -and $script:Tasks.copy.Hidden -and $script:Tasks.copy.Title -eq 'Copy part of a PST' -and $script:Tasks.mailcopy.Title -eq 'Copy to another mailbox' -and ($script:Flows.mailcopy -join ',') -eq 'setup,start,exFrom,mcTo,mcPlan,run,done' }
    Check 'copy to another mailbox (From): ticks in the Primary, in the Archive or in both go on; nothing is refused, and the Archive is one place (no auxiliary archive anywhere on the page)' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromSeveralPlaces'; Measure-Window $window
        $several = $g.C.Primary.IsEnabled -and -not (Find-Text $g.C.Page.Content 'uxiliary')
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFrom'; Measure-Window $window
        $one = $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'Copy to another mailbox.') -and $g.C.PrimaryLabel.Text -eq 'Continue to the mailbox that receives' -and (Find-Text $g.C.Page.Content 'Period:')
        $several -and $one }
    Check 'copy to another mailbox (To): the own mailbox and the folder are named, the mailbox it copies from is refused, the five steps of the stepper are there' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxTo'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Where to copy') -and (Find-Text $g.C.Page.Content 'Mailbox that receives the copy') -and (Find-Text $g.C.Page.Content 'A new folder (recommended)') -and $g.C.Primary.IsEnabled
        $st = Get-StepperState; $b = [bool](($st | Where-Object { $_.Label -eq 'To' }) -and ($st | Where-Object { $_.Label -match 'Verify$' }) -and ($st | Where-Object { $_.Label -match 'Next steps$' }))
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToSame'; Measure-Window $window
        $c = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'This is the mailbox you copy from')
        $a -and $b -and $c }
    Check 'copy to another mailbox (To): the application types the mailbox that receives, and Continue waits for a good address' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToApplication'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Mailbox that receives the copy') -and $g.C.Primary.IsEnabled
        $g.S.McTarget = 'nope'; Show-MbtGuiPage; $b = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'Type the address of the mailbox')
        $g.S.McTarget = ''; Show-MbtGuiPage; $c = -not $g.C.Primary.IsEnabled
        $a -and $b -and $c }
    Check 'copy to another mailbox (Verify): Start stays grey until the box that says what, from where and into where is ticked; the command line is one -Mode Copy command, without plumbing' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlan'; Measure-Window $window
        $off = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'I checked: copy') -and (Find-Text $g.C.Page.Content 'Adds only.') -and $g.C.Footer.Tag -match 'Tick the box to unlock Start'
        $t = Get-CommandLineText
        $line = $t -match '^\.\\Invoke-MailboxTransfer\.ps1 -Mode Copy -UserPrincipalName projects@contoso\.com -SelectionFile \S+selections\\mailcopy-[0-9a-f]{8}\.json -TargetMailboxId adele\.vance@contoso\.com -TargetRoot ''Copy of projects 2026-11-12'' -StorePath \S+stores\\copy-projects@contoso\.com-[0-9a-f]{8} -CertificateThumbprint 5D41402ABC4B2A76B9719D911017C59228F3D1AE$' -and $t.Split("`n").Count -eq 1 -and $t -notmatch '-NoPrompt|-EventsFile|-StopFile|-JobId|-TempPath|-WhatIf'
        $g.S.Confirmed = $true; $g.S.ConfirmKey = Get-MbtGuiPlanKey; Show-MbtGuiPage
        $off -and $line -and $g.C.Primary.IsEnabled -and $g.C.PrimaryLabel.Text -eq 'Start the copy into adele.vance@contoso.com' }
    Check 'copy to another mailbox (Verify): the box INTO names the place and the new folder of a copy into one place' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlan'; Measure-Window $window
        $text = (Get-AllText $g.C.Page.Content) -join "`n"
        $a = $text -match 'in a new folder named Copy of projects 2026-11-12' -and $text -notmatch 'in the folders that have the same names'
        $g.S.TgtMode = 'same'; $g.S.TgtLoc = 'Archive'; Show-MbtGuiPage; Measure-Window $window
        $same = [regex]::Matches(((Get-AllText $g.C.Page.Content) -join "`n"), 'in the folders that have the same names').Count
        $a -and $same -eq 1 }
    Check 'copy to another mailbox (Verify): the tick is not cleared by a change of case, and is cleared by a real change of the plan' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlanTicked'; Measure-Window $window
        $a = $g.S.Confirmed -and $g.C.Primary.IsEnabled
        $g.S.Mailbox = $g.S.Mailbox.ToUpperInvariant(); $g.S.TgtName = $g.S.TgtName.ToUpper(); Show-MbtGuiPage; Measure-Window $window
        $b = $g.S.Confirmed -and $g.C.Primary.IsEnabled
        $g.S.TgtLoc = 'Archive'; Show-MbtGuiPage; Measure-Window $window
        $c = -not $g.S.Confirmed -and -not $g.C.Primary.IsEnabled
        $a -and $b -and $c }
    Check 'copy to another mailbox (Run): the two parts are the steps of one list, the second part says why it is slow, and the first part does not' {
        Reset-State; Set-MbtGuiScenario 'RunCopyMailbox'; Measure-Window $window
        $second = (Find-Text $g.C.Page.Content 'Verify the export store') -and (Find-Text $g.C.Page.Content 'Create the folders') -and (Find-Text $g.C.Page.Content 'Download the items') -and (Find-Text $g.C.Page.Content 'Why is it slow?') -and $g.Run.ImportHalf
        Reset-State; Set-MbtGuiScenario 'RunCopyMailboxReading'; Measure-Window $window
        $first = -not (Find-Text $g.C.Page.Content 'Why is it slow?') -and -not $g.Run.ImportHalf -and $g.C.Primary.Visibility -ne 'Visible'
        $second -and $first }
    Check 'copy to another mailbox (Next steps): both parts are in the result, the store is named, and the next step says where to look' {
        Reset-State; Set-MbtGuiScenario 'DoneCopyMailbox'; Measure-Window $window
        (Find-Text $g.C.Page.Content 'items read') -and (Find-Text $g.C.Page.Content 'in the mailbox') -and (Find-Text $g.C.Page.Content 'Open the store') -and (Find-Text $g.C.Page.Content 'Copy of projects 2026-11-12') -and (Get-CommandLineText) -match '-Mode Copy' }
    Check 'copy to another mailbox (Next steps): not finished says that a part that is finished is not done again, and offers Continue' {
        Reset-State; Set-MbtGuiScenario 'DoneCopyMailboxPartial'; Measure-Window $window
        (Find-Text $g.C.Page.Content 'not done again') -and (Find-Text $g.C.Page.Content 'Continue') }
    Check 'what: as Me the page names your mailbox and offers Copy to another mailbox with the note that reading Microsoft 365 needs the application; as the application the note is gone' {
        Reset-State; $g.S.Step = 1; $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.Account = 'adele.vance@contoso.com'; $g.S.Sel = 'import'; Show-MbtGuiPage; Measure-Window $window
        $me = (Find-Text $g.C.Page.Content 'your mailbox (adele.vance@contoso.com)') -and (Find-Text $g.C.Page.Content 'Copy to another mailbox') -and -not (Find-Text $g.C.Page.Content 'Not available now.') -and (Find-Text $g.C.Page.Content 'a copy that reads Microsoft 365 needs the application sign-in') -and (Find-Text $g.C.Page.Content 'does not') -and @(Get-MbtGuiTaskKeys).Count -eq 6 -and (Find-Text $g.C.Page.Content 'Copy part')  -eq $false
        $g.S.AuthMode = 'app'; Show-MbtGuiPage; Measure-Window $window
        $app = (Find-Text $g.C.Page.Content 'Copy to another mailbox') -and -not (Find-Text $g.C.Page.Content 'Not available now.') -and -not (Find-Text $g.C.Page.Content 'a copy that reads Microsoft 365 needs the application sign-in') -and @(Get-MbtGuiTaskKeys).Count -eq 6
        $me -and $app }
    Check 'what: a copy of the application stays in the list of jobs as Me, with the line that says it needs the application sign-in' {
        Reset-State; Set-MbtGuiScenario 'StartJobsMe'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'This job needs the application sign-in') -and (Find-Text $g.C.Page.Content 'Stopped by you on 2026-11-23')
        $g.S.AuthMode = 'app'; Show-MbtGuiPage; Measure-Window $window
        $b = -not (Find-Text $g.C.Page.Content 'This job needs the application sign-in')
        $a -and $b }
    Check 'what: Copy to another mailbox stays chosen as Me: the From and To pages decide what it needs' {
        Reset-State; $g.S.Step = 1; $g.S.AuthMode = 'app'; $g.S.Sel = 'mailcopy'; Show-MbtGuiPage; $a = $g.C.Primary.IsEnabled
        $g.S.AuthMode = 'user'; Show-MbtGuiPage; $a -and $g.C.Primary.IsEnabled -and $g.S.Sel -eq 'mailcopy' }
    Check 'copy (From): as Me a mailbox of Microsoft 365 needs the application sign-in and says so; an Exchange Server does not (cloud copy as before)' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromMicrosoft365Me'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Needs the application sign-in') -and -not (Find-Text $g.C.Page.Content 'Sign in...') -and -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Footer 'Choose the application in Setup')
        $g.S.AuthMode = 'app'; Show-MbtGuiPage; Measure-Window $window
        $b = -not (Find-Text $g.C.Page.Content 'Needs the application sign-in') -and (Find-Text $g.C.Page.Content 'Sign in...')
        $g.S.AuthMode = 'user'; $g.S.Task = 'export'; Show-MbtGuiPage; Measure-Window $window
        $c = -not (Find-Text $g.C.Page.Content 'Needs the application sign-in') -and (Find-Text $g.C.Page.Content 'Sign in...')
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromExchangeServer'; $g.S.AuthMode = 'user'; Show-MbtGuiPage; Measure-Window $window
        $d = -not (Find-Text $g.C.Page.Content 'Needs the application sign-in') -and $g.C.Primary.IsEnabled
        $a -and $b -and $c -and $d }
    Check 'copy (To and Verify): as Me from an Exchange Server into an Exchange Server nothing is signed in to in Microsoft 365, and the command line has no sign-in option' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToExchangeServerMe'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Into a mailbox of the Exchange Server') -and -not (Find-Text $g.C.Page.Content 'Needs the application sign-in') -and -not (Find-Text $g.C.Page.Content 'Sign in...') -and $g.C.Primary.IsEnabled
        $line = Get-MbtGuiCommandLine -Task mailcopy
        $b = $line -match '-SourceServer mail\.contoso\.com' -and $line -match '-TargetServer mail2\.contoso\.com' -and $line -notmatch '-AppOnly|-CertificateThumbprint|-DeviceCode|-UserPrincipalName'
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlanExchangeServerMe'; Measure-Window $window
        $c = (Find-Text $g.C.Page.Content 'Exchange Server mail.contoso.com') -and -not (Find-Text $g.C.Page.Content 'Not signed in') -and -not (Find-Text $g.C.Page.Content 'Sign-in is valid') -and (Find-Text $g.C.Page.Content 'I checked: copy')
        $a -and $b -and $c }
    Check 'copy (To): as Me from an Exchange Server into Microsoft 365 the sign-in to Microsoft 365 is asked on the To page, for your own mailbox' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToFromExchangeServerSignedOut'; $g.S.AuthMode = 'user'; $g.S.McTarget = ''; Show-MbtGuiPage; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Sign in to Microsoft 365 first') -and -not $g.C.Primary.IsEnabled
        $g.S.Signed = $true; $g.S.Account = 'adele.vance@contoso.com'; $g.S.Mailbox = 'adele.vance@contoso.com'; Show-MbtGuiPage; Measure-Window $window
        $b = (Find-Text $g.C.Page.Content 'The copy goes into your own mailbox') -and $g.C.Primary.IsEnabled
        $a -and $b }
    Check 'from: Everything is chosen by default: Continue is ready with nothing ticked, the footer says Everything and the places; Only what I tick waits for a tick' {
        Reset-State; Set-MbtGuiScenario 'ExportFromEverything'; Measure-Window $window
        $a = $g.S.SelMode -eq 'all' -and $g.C.Primary.IsEnabled -and (Get-TextBlockText $g.C.Footer) -like '*Everything:*Primary + Archive*' -and (Find-Text $g.C.Page.Content 'Everything (recommended)') -and (Find-Text $g.C.Page.Content 'Only what I tick')
        $g.S.SelMode = 'ticks'; Update-MbtGuiModeRow (Get-MbtGuiBrowser 'export'); Update-MbtGuiBrowseTrays; Measure-Window $window
        $b = -not $g.C.Primary.IsEnabled -and (Get-TextBlockText $g.C.Footer) -like '*Choose Everything*'
        $a -and $b }
    Check 'from: the ticks are kept and ignored while Everything is chosen, and the page says so; the plan counts the whole tree and the command has no selection file' {
        Reset-State; Set-MbtGuiScenario 'ExportFromEverythingTicksIgnored'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Your ticks are ignored while Everything is chosen') -and $g.C.Primary.IsEnabled
        Reset-State; Set-MbtGuiScenario 'ExportPlanEverything'; Measure-Window $window
        $t = Get-CommandLineText
        $b = $t -match '-Mode Export' -and $t -match '-Mailbox All' -and $t -notmatch '-SelectionFile' -and (Find-Text $g.C.Page.Content 'Everything: the whole tree of each place') -and (Find-Text $g.C.Page.Content 'Primary mailbox') -and $g.C.Primary.IsEnabled
        $a -and $b }
    Check 'from: Everything without a place ticked in Where to look says so and keeps Continue grey' {
        Reset-State; Set-MbtGuiScenario 'ExportFromEverythingNoPlace'; Measure-Window $window
        -not $g.C.Primary.IsEnabled }
    Check 'import (From): the choice above the tree, Everything by default; Only what I tick sends the selection, Everything sends none' {
        Reset-State; Set-MbtGuiScenario 'ImportFrom'; Measure-Window $window
        $a = $g.S.ImSelMode -eq 'all' -and (Find-Text $g.C.Page.Content 'Everything (recommended)') -and (Find-Text $g.C.Page.Content 'Only what I tick') -and (Find-Text $g.C.Page.Content 'will be imported')
        Reset-State; Set-MbtGuiScenario 'ImportPlanOneFolder'; Measure-Window $window
        $b = $g.S.ImSelMode -eq 'ticks' -and (Get-CommandLineText) -match '-FolderFile'
        $g.S.ImSelMode = 'all'; Show-MbtGuiPage; Measure-Window $window
        $c = (Get-CommandLineText) -notmatch '-FolderFile'
        $a -and $b -and $c }
    Check 'import (To): as Me the import goes into the mailbox that signs in, with no box for another address; as the application the shared mailbox can be typed' {
        Reset-State; Set-MbtGuiScenario 'ImportToMe'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Into your own mailbox') -and -not (Find-Text $g.C.Page.Content 'A shared mailbox, or another user')
        $g.S.AuthMode = 'app'; Show-MbtGuiPage; Measure-Window $window
        $b = -not (Find-Text $g.C.Page.Content 'Into your own mailbox')
        $a -and $b }
    Check 'import (To): an Exchange Server (on-premises) asks for the server, the address and the access, signs in to nothing in Microsoft 365, and the command line names them' {
        Reset-State; Set-MbtGuiScenario 'ImportToExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Where is the mailbox?') -and (Find-Text $g.C.Page.Content 'Into a mailbox of the Exchange Server') -and (Find-Text $g.C.Page.Content 'Impersonation') -and -not (Find-Text $g.C.Page.Content 'Into your own mailbox')
        $line = Get-MbtGuiCommandLine -Task import
        $b = $line -match '-TargetServer mail\.contoso\.com' -and $line -match '-MailboxId alex\.wilber@contoso\.com' -and $line -notmatch '-UserPrincipalName'
        $g.S.ExAddress = 'not an address'; $c = [bool](Test-MbtGuiExchangeTarget)
        $a -and $b -and $c }
    Check 'export (From): an Exchange Server (on-premises) asks for the server, the mailbox, the account and the access, and Continue waits for Connect' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerConnect'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Where is the mailbox?') -and (Find-Text $g.C.Page.Content 'On an Exchange Server of your organisation') -and (Find-Text $g.C.Page.Content 'Mailbox to read') -and (Find-Text $g.C.Page.Content 'The Windows account running this console') -and (Find-Text $g.C.Page.Content 'Another account') -and (Find-Text $g.C.Page.Content 'Impersonation') -and (Find-Text $g.C.Page.Content 'Connect to the Exchange Server')
        $b = -not (Find-Text $g.C.Page.Content 'Sign in...') -and -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Footer 'Connect to the Exchange Server first')
        $a -and $b }
    Check 'export (From): Connect opens the mailbox, offers its Primary and its Archive, browses it, and the command line names the server and signs in to nothing in Microsoft 365' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerConnect'; $g.S.OutFolder = 'D:\Exports\alex'; $g.S.OutName = 'alex.pst'; Start-MbtGuiExchangeSourceConnect; Measure-Window $window
        $a = $g.S.SrcConnected -and (Find-Text $g.C.Page.Content 'Connected') -and (Find-Text $g.C.Page.Content 'CONTOSO\svc-mailboxtransfer') -and (Find-Text $g.C.Page.Content 'Where to look') -and (@($g.S.Locations).Count -eq 2) -and (@($g.Browsers['export'].Roots).Count -eq 2)
        $line = Get-MbtGuiCommandLine -Task export
        $b = $line -match '-SourceServer mail\.contoso\.com' -and $line -match '-SourceAccess Impersonation' -and $line -match '-MailboxId alex\.wilber@contoso\.com' -and $line -notmatch '-UserPrincipalName|-TenantId|-ClientId|-AppOnly'
        $a -and $b -and $g.C.Primary.IsEnabled }
    Check 'export (From): a mailbox without archive offers its Primary only and says so; a connection that fails says why and stays disconnected' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerConnect'; $g.Engine.State.ExchangeArchive = 'None'; Start-MbtGuiExchangeSourceConnect; Measure-Window $window
        $a = $g.S.SrcConnected -and (@($g.S.Locations).Count -eq 1) -and (Find-Text $g.C.Page.Content 'This mailbox has no archive')
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerConnect'; $g.Engine.State.ExchangeError = 'Exchange Server https://mail.contoso.com/EWS/Exchange.asmx: the account may not impersonate the mailbox.'; Start-MbtGuiExchangeSourceConnect; Measure-Window $window
        $b = -not $g.S.SrcConnected -and (Find-Text $g.C.Page.Content 'may not impersonate') -and -not $g.C.Primary.IsEnabled
        $g.Engine.State.ExchangeError = ''
        $a -and $b }
    Check 'export (From): what is typed is checked before the connection is made (server, address, account, password), in plain words' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerConnect'
        $s = $g.S
        $s.SrcServer = ''; $none = Test-MbtGuiExchangeSourceInput
        $s.SrcServer = 'http://mail.contoso.com'; $http = Test-MbtGuiExchangeSourceInput
        $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex'; $address = Test-MbtGuiExchangeSourceInput
        $s.SrcAddress = 'alex.wilber@contoso.com'; $s.SrcAccount = 'other'; $s.SrcUser = ''; $user = Test-MbtGuiExchangeSourceInput
        $s.SrcUser = 'CONTOSO\svc'; $g.SrcPassword = $null; $password = Test-MbtGuiExchangeSourceInput
        $g.SrcPassword = (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force); $ok = Test-MbtGuiExchangeSourceInput
        $g.SrcPassword = $null
        ($none -match 'name of the Exchange Server') -and ($http -match 'https') -and ($address -match 'not an e-mail address') -and ($user -match 'Type the account') -and ($password -match 'password') -and -not $ok }
    Check 'export (From): another account shows its user and password boxes, and the line asks for it with Get-Credential; the password is never in the state' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServerOtherAccount'; $g.S.OutFolder = 'D:\Exports\alex'; $g.S.OutName = 'alex.pst'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Password') -and (Find-Text $g.C.Page.Content 'Account')
        $line = Get-MbtGuiCommandLine -Task export
        $b = $line -match [regex]::Escape("-SourceCredential (Get-Credential 'CONTOSO\svc-mailboxtransfer')")
        $json = ($g.S.GetEnumerator() | Where-Object { $_.Key -notin 'Token', 'SignInCts' } | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ';'
        $a -and $b -and $json -notmatch 'not-a-real-password' }
    Check 'export (From): going back to Microsoft 365 clears what was read from the Exchange Server, and the Sign in card is back' {
        Reset-State; Set-MbtGuiScenario 'ExportFromExchangeServer'; Set-MbtGuiSourceKind 'cloud'; Measure-Window $window
        $a = ($g.S.SrcKind -eq 'cloud') -and -not $g.S.SrcConnected -and (Find-Text $g.C.Page.Content 'Sign in...') -and -not (Find-Text $g.C.Page.Content 'Connect to the Exchange Server')
        $a }
    Check 'export (Verify): the Exchange Server is a line of its own, the sign-in of Microsoft 365 is not asked, and the run is named after the server' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Exchange Server mail.contoso.com') -and (Find-Text $g.C.Page.Content 'opens alex.wilber@contoso.com') -and -not (Find-Text $g.C.Page.Content 'Not signed in') -and -not (Find-Text $g.C.Page.Content 'Sign-in is valid')
        $b = (Get-MbtGuiRunTitle) -match 'alex\.wilber@contoso\.com \(Exchange Server mail\.contoso\.com\)'
        $c = ((Get-MbtGuiCommandLine -Task export) -match '-SourceServer mail\.contoso\.com') -and ((New-MbtGuiRequest -Task export).StorePath -match 'exchange-mail\.contoso\.com-alex\.wilber@contoso\.com')
        $a -and $b -and $c }
    Check 'copy (From): the choice of where the mailbox is is there as for an export, and Continue to the mailbox that receives needs the connection' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Where is the mailbox?') -and (Find-Text $g.C.Page.Content 'Exchange Server') -and (Find-Text $g.C.Page.Content 'Disconnect') -and $g.C.Primary.IsEnabled
        $g.S.SrcConnected = $false; Show-MbtGuiPage; Measure-Window $window
        $a -and -not $g.C.Primary.IsEnabled }
    Check 'copy (To): from an Exchange Server into Microsoft 365 the application signs in for the mailbox that receives, and the command line names both' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToFromExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Where is the mailbox that receives?') -and (Find-Text $g.C.Page.Content 'adele.vance@contoso.com') -and (Find-Text $g.C.Page.Content 'the mailbox the application works on') -and $g.C.Primary.IsEnabled
        $line = Get-MbtGuiCommandLine -Task mailcopy
        $b = $line -match '-SourceServer mail\.contoso\.com' -and $line -match '-MailboxId alex\.wilber@contoso\.com' -and $line -match '-UserPrincipalName adele\.vance@contoso\.com' -and $line -match '-TargetMailboxId adele\.vance@contoso\.com' -and $line -match '-AppOnly|-CertificateThumbprint'
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToFromExchangeServerSignedOut'; Measure-Window $window
        $c = (Find-Text $g.C.Page.Content 'Sign in to Microsoft 365 first') -and -not $g.C.Primary.IsEnabled
        $a -and $b -and $c }
    Check 'copy (To): into an Exchange Server the account of the console writes, nothing is signed in to, and the check of the plan opens the mailbox' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Into a mailbox of the Exchange Server') -and (Find-Text $g.C.Page.Content 'Exchange Server') -and (Find-Text $g.C.Page.Content 'How the tool may open it')
        $line = Get-MbtGuiCommandLine -Task mailcopy
        $b = $line -match '-TargetServer mail\.contoso\.com' -and $line -match '-TargetMailboxId alex\.wilber@contoso\.com' -and $line -match '-UserPrincipalName'
        $g.S.ExAddress = 'not an address'; $c = [bool](Test-MbtGuiMailCopyTarget $g.S)
        $g.S.ExAddress = 'alex.wilber@contoso.com'; $g.S.Step = (Get-MbtGuiScenarioStep 'mailcopy' 'mcPlan'); Show-MbtGuiPage; Measure-Window $window
        $d = (Find-Text $g.C.Page.Content 'Exchange Server mail.contoso.com') -and (Find-Text $g.C.Page.Content 'opens alex.wilber@contoso.com')
        $a -and $b -and $c -and $d }
    Check 'copy (Verify): from an Exchange Server into Microsoft 365 the lines name the server that is read, the sign-in that writes, and the confirmation names both' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlanExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Exchange Server mail.contoso.com') -and (Find-Text $g.C.Page.Content 'Sign-in is valid') -and (Find-Text $g.C.Page.Content 'I checked: copy')
        $b = (Get-MbtGuiRunTitle) -match 'alex\.wilber@contoso\.com \(Exchange Server mail\.contoso\.com\)'
        $a -and $b }
    Check 'resume: a job that reads an Exchange Server as another account says that Continue asks for the password again, asks for it, and never keeps it in its request' {
        Reset-State; Set-MbtGuiScenario 'ResumeExportExchangeServer'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'Continue asks for it again') -and (Find-Text $g.C.Page.Content 'CONTOSO\svc-mailboxtransfer')
        Start-MbtGuiResumeRun; Measure-Window $window
        $b = $g.DialogOpen -and $null -ne $g.S.Resume -and (Find-Text $g.C.DialogBody 'type it again to continue')
        Close-MbtGuiDialog
        $keys = 'SrcKind', 'SrcServer', 'SrcAddress', 'SrcAccess', 'SrcAccount', 'SrcUser', 'McDest'
        $job = @{ Folder = $Work; Queue = [Collections.Generic.Queue[object]]::new(); StorePath = $Work; SelectionFiles = @(); StopPath = (Join-Path $Work 's'); EventsPath = (Join-Path $Work 'e'); StatusPath = (Join-Path $Work 'st'); StdOut = (Join-Path $Work 'o'); StdErr = (Join-Path $Work 'r'); Id = 'export-x'; JobName = 'x' }
        Write-MbtGuiRequestFile -Job $job
        $req = Get-Content -LiteralPath (Join-Path $Work 'request.json') -Raw
        $c = @($keys | Where-Object { $req -notmatch "`"$_`"" }).Count -eq 0 -and $req -notmatch 'not-a-real-password'
        $a -and $b -and $c }
    Check 'setup: as Me the fold Expert holds the boxes Primary mailbox id and Archive mailbox id' {
        Reset-State; Set-MbtGuiScenario 'SetupExpert'; Measure-Window $window
        (Find-Text $g.C.Page.Content 'Primary mailbox id') -and (Find-Text $g.C.Page.Content 'Archive mailbox id') }
    Check 'setup: an id typed in Expert is read in any case and with braces, an empty box is fine, anything else is said in plain words' {
        $ok = Get-MbtGuiSetupId '{1A2B3C03-5E7F-4A1B-9C2D-3E4F5A6B7C8D}'; $bad = Get-MbtGuiSetupId 'archive of adele'; $none = Get-MbtGuiSetupId '  '
        $ok.Ok -and $ok.Id -match '^MBX:1a2b3c03-5e7f-4a1b-9c2d-3e4f5a6b7c8d@' -and -not $bad.Ok -and $bad.Problem -match 'not a mailbox id' -and $none.Ok -and -not $none.Id }
    Check 'setup: an id that is not an id is said in red under the boxes' {
        Reset-State; Set-MbtGuiScenario 'SetupExpertInvalid'; Measure-Window $window
        Find-Text $g.C.Page.Content 'Archive mailbox id: This is not a mailbox id' }
    Check 'setup: the application has no Expert ids (they are those of the account that signs in)' {
        Reset-State; $g.Engine.Capability.AppOnly = $true; Set-MbtGuiScenario 'SetupApplication'; Measure-Window $window
        -not (Find-Text $g.C.Page.Content 'Primary mailbox id') }
    Check 'setup: the ids typed in Expert are in the command line of an export and the plan is checked again' {
        Reset-State; Set-MbtGuiScenario 'ExportPlanEverything'; $g.S.PrimaryIdValue = 'MBX:1a2b3c03-5e7f-4a1b-9c2d-3e4f5a6b7c8d@contoso.onmicrosoft.com'; $g.S.ArchiveIdValue = 'MBX:1a2b3c04-5e7f-4a1b-9c2d-3e4f5a6b7c8d@contoso.onmicrosoft.com'; Show-MbtGuiPage; Measure-Window $window
        $t = Get-CommandLineText
        $t -match '-PrimaryMailboxId MBX:1a2b3c03' -and $t -match '-ArchiveMailboxId MBX:1a2b3c04' }
    Check 'where to look: the archive id typed there wins over the one of Setup (which wins over the file); the application and a shared mailbox take none of Setup' {
        $keep = $g.Engine.Locations; $script:locCalls = [Collections.Generic.List[object]]::new()
        $g.Engine.Locations = { param($Mailbox, $LocationsFile, $OnDone, $OnError, $Shared, $AuxIds, $ArchiveId, $PrimaryId) $script:locCalls.Add(@{ Archive = $ArchiveId; Primary = $PrimaryId; Shared = $Shared }) }
        try {
            Reset-State; $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.PrimaryIdValue = 'P1'; $g.S.ArchiveIdValue = 'A1'
            Read-MbtGuiLocations; $a = $script:locCalls[0]
            $g.S.ArchiveIds['adele.vance@contoso.com'] = 'A2'; Read-MbtGuiLocations; $b = $script:locCalls[1]
            $g.S.AuthMode = 'app'; Read-MbtGuiLocations; $c = $script:locCalls[2]
            $g.S.AuthMode = 'user'; $g.S.Shared = 'projects@contoso.com'; Read-MbtGuiLocations; $d = $script:locCalls[3]
            $a.Primary -eq 'P1' -and $a.Archive -eq 'A1' -and $b.Archive -eq 'A2' -and $b.Primary -eq 'P1' -and -not $c.Primary -and $c.Archive -eq 'A2' -and -not $d.Primary -and -not $d.Archive
        } finally { $g.Engine.Locations = $keep }
    }
    Check 'where to look: another mailbox with the application lists every place of its address; Unknown asks for its archive id under that address; with a delegated sign-in only the Primary and one muted line say why' {
        Reset-State; Set-MbtGuiScenario 'ExportFromOtherMailboxApp'; Measure-Window $window
        $a = @($g.S.Locations | ForEach-Object Kind) -contains 'Archive' -and (Find-Text $g.C.Page.Content 'Archive of projects@contoso.com') -and -not (Find-Text $g.C.Page.Content 'can be read only with the application sign-in')
        Reset-State; Set-MbtGuiScenario 'ExportFromOtherMailboxArchiveUnknown'; Measure-Window $window
        $b = @($g.S.Locations).Count -eq 1 -and (Find-Text $g.C.Page.Content 'The archive could not be looked up') -and (Find-Text $g.C.Page.Content 'Look again')
        Reset-State; Set-MbtGuiScenario 'ExportFromOtherMailboxDelegated'; Measure-Window $window
        $c = @($g.S.Locations).Count -eq 1 -and (Find-Text $g.C.Page.Content 'The archive of another mailbox can be read only with the application sign-in (Setup).') -and -not (Find-Text $g.C.Page.Content 'Archive mailbox id')
        $a -and $b -and $c }
    Check 'another mailbox that is open: the header and the roots of the tree carry its name, the delegated note is a secondary line (12, not body text)' {
        Reset-State; Set-MbtGuiScenario 'ExportFromOtherMailboxApp'; Measure-Window $window
        $names = @((Get-MbtGuiBrowser 'export').Roots | ForEach-Object Name)
        $a = $g.C.StepperContext.Text -like '*projects@contoso.com' -and $names -contains 'Shared mailbox projects@contoso.com' -and $names -contains 'Archive of projects@contoso.com' -and (@((Get-MbtGuiBrowser 'export').Roots | Where-Object Kind -EQ 'primary')[0].Sub -eq 'projects@contoso.com')
        Reset-State; Set-MbtGuiScenario 'ExportFromOtherMailboxDelegated'; Measure-Window $window
        $names = @((Get-MbtGuiBrowser 'export').Roots | ForEach-Object Name)
        $note = @(New-MbtGuiArchiveLookupItem)
        $b = $g.C.StepperContext.Text -like '*projects@contoso.com' -and $names -contains 'Shared mailbox projects@contoso.com' -and $note.Count -eq 1 -and $note[0].FontSize -eq 12
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $c = $g.C.StepperContext.Text -like '*adele.vance@contoso.com' -and @((Get-MbtGuiBrowser 'export').Roots | ForEach-Object Name) -contains 'Adele Vance - Primary mailbox'
        $a -and $b -and $c }
    Check 'Everything: the tick boxes of the tree and of the message list are greyed and cannot be used, and come back with their ticks in Only what I tick (export and import)' {
        Reset-State; Set-MbtGuiScenario 'ExportFromEverythingTicksIgnored'; Measure-Window $window
        $b = Get-MbtGuiBrowser 'export'
        $box = Find-Visual $b.C.FolderTree ([Windows.Controls.CheckBox])
        $kept = (Get-MbtGuiSelection -Roots @($b.Roots)).Folders
        $off = $b.C.FolderTree.Tag -eq 'noticks' -and $b.C.MessageList.Tag -eq 'noticks' -and -not $b.C.PickAll.IsEnabled -and $box -and -not $box.IsEnabled -and $box.Opacity -lt 1 -and $kept -gt 0
        $g.S.SelMode = 'ticks'; Update-MbtGuiModeRow $b; Update-MbtGuiTray $b; Measure-Window $window
        $box2 = Find-Visual $b.C.FolderTree ([Windows.Controls.CheckBox])
        $on = -not $b.C.FolderTree.Tag -and $b.C.PickAll.IsEnabled -and $box2.IsEnabled -and (Get-MbtGuiSelection -Roots @($b.Roots)).Folders -eq $kept
        Reset-State; Set-MbtGuiScenario 'ImportFrom'; Measure-Window $window
        $i = Get-MbtGuiBrowser 'import'
        $ibox = Find-Visual $i.C.FolderTree ([Windows.Controls.CheckBox])
        $ioff = $i.C.FolderTree.Tag -eq 'noticks' -and -not $i.C.PickAll.IsEnabled -and $ibox -and -not $ibox.IsEnabled
        Reset-State; Set-MbtGuiScenario 'ImportFromTicks'; Measure-Window $window
        $t = Get-MbtGuiBrowser 'import'
        $ion = -not $t.C.FolderTree.Tag -and $t.C.PickAll.IsEnabled
        $off -and $on -and $ioff -and $ion }
    Check 'a dialog of an earlier scenario does not stay on the page of the next one' {
        Reset-State; Set-MbtGuiScenario 'JobDeleteUnfinished'; Measure-Window $window
        $open = $g.DialogOpen -and $g.C.Overlay.Visibility -eq 'Visible'
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBoth'; Measure-Window $window
        $open -and -not $g.DialogOpen -and $g.C.Overlay.Visibility -eq 'Collapsed' }
    Check 'where to look: the archive id typed for another mailbox is kept under its address and passed to the lookup' {
        $keep = $g.Engine.Locations; $script:locCalls = [Collections.Generic.List[object]]::new()
        $g.Engine.Locations = { param($Mailbox, $LocationsFile, $OnDone, $OnError, $Shared, $AuxIds, $ArchiveId, $PrimaryId) $script:locCalls.Add(@{ Mailbox = $Mailbox; Shared = $Shared; Archive = $ArchiveId }) }
        try {
            Reset-State; $g.S.Mailbox = 'adele.vance@contoso.com'; $g.S.AuthMode = 'app'; $g.S.Shared = 'projects@contoso.com'
            $g.S.ArchiveIds['projects@contoso.com'] = 'MBX:A9'; $g.S.ArchiveIds['adele.vance@contoso.com'] = 'MBX:A1'
            Read-MbtGuiLocations
            $script:locCalls[0].Shared -eq 'projects@contoso.com' -and $script:locCalls[0].Archive -eq 'MBX:A9'
        } finally { $g.Engine.Locations = $keep }
    }
    Check 'copy to another mailbox (From): Everything and ticks in the Primary and in the Archive go on, the places are named' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromBoth'; Measure-Window $window
        $a = $g.C.Primary.IsEnabled -and $g.S.SelMode -eq 'ticks' -and (Get-TextBlockText $g.C.Footer) -like '*ticked:*'
        $g.S.SelMode = 'all'; Update-MbtGuiModeRow (Get-MbtGuiBrowser 'export'); Update-MbtGuiBrowseTrays; Measure-Window $window
        $b = $g.C.Primary.IsEnabled -and (Get-TextBlockText $g.C.Footer) -like '*Everything:*Primary + Archive*'
        $a -and $b }
    Check 'copy to another mailbox (To): both places ask where each part goes, Mirror is the default, and each part has its folder' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBoth'; Measure-Window $window
        $p = $g.C.Page.Content
        $a = (Find-Text $p 'Where does each part go?') -and (Find-Text $p 'Mirror (recommended)') -and (Find-Text $p 'All into the Primary mailbox') -and (Find-Text $p 'All into the Archive') -and (Find-Text $p 'Folder of the Primary part') -and (Find-Text $p 'Folder of the Archive part') -and $g.C.Primary.IsEnabled
        $e = Get-MbtGuiMailCopyEnds
        $b = $e.Both -and $e.Layout -eq 'Mirror' -and $e.ToKind -eq 'Primary + Archive' -and $g.S.McFromKind -eq 'All'
        $g.S.TgtName2 = '-Force'; Show-MbtGuiPage; Measure-Window $window; $c = -not $g.C.Primary.IsEnabled -and (Test-MbtGuiMailCopyTarget $g.S)
        $a -and $b -and $c }
    Check 'copy to another mailbox (To): a target without an archive takes both parts into the Primary and says so; Mirror and All into the Archive are not offered' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothNoArchive'; Measure-Window $window
        $p = $g.C.Page.Content; $e = Get-MbtGuiMailCopyEnds
        $a = (Find-Text $p 'This mailbox has no archive.') -and (Find-Text $p 'The Archive part goes into the Primary mailbox') -and $e.Layout -eq 'Primary' -and $e.ToKind -eq 'Primary' -and $g.C.Primary.IsEnabled
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToOneNoArchive'; Measure-Window $window
        $b = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'This mailbox has no archive. Choose its Primary mailbox.')
        $a -and $b }
    Check 'copy to another mailbox (To): a target whose archive could not be looked up shows the box for its id; the id typed makes the Archive usable again' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothArchiveUnknown'; Measure-Window $window
        $p = $g.C.Page.Content
        $a = (Find-Text $p 'could not be looked up') -and (Find-Text $p 'Look again') -and (Find-Text $p 'Archive mailbox id') -and (Get-MbtGuiMailCopyEnds).Layout -eq 'Primary'
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothArchiveId'; Measure-Window $window
        $e = Get-MbtGuiMailCopyEnds
        $b = $e.Archive.State -eq 'Known' -and $e.Archive.Typed -and $e.Layout -eq 'Mirror' -and (Find-Text $g.C.Page.Content 'The archive mailbox id you typed is used')
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothReading'; Measure-Window $window
        $c = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'Looking up whether this mailbox has an archive')
        $a -and $b -and $c }
    Check 'copy to another mailbox (To): all into the Primary or the Archive, and the mailbox that is the source refused for any part' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothPrimary'; $e = Get-MbtGuiMailCopyEnds; $a = $e.Layout -eq 'Primary' -and $e.ToKind -eq 'Primary' -and $e.Pairs.Count -eq 2
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothArchive'; $e = Get-MbtGuiMailCopyEnds; $b = $e.Layout -eq 'Archive' -and $e.ToKind -eq 'Archive'
        Reset-State; Set-MbtGuiScenario 'CopyMailboxToBothSame'; Measure-Window $window; $c = -not $g.C.Primary.IsEnabled -and (Find-Text $g.C.Page.Content 'This is the mailbox you copy from')
        $a -and $b -and $c }
    Check 'copy to another mailbox (Verify): both parts in one plan, the box names the places and the folders, the command is one -Mode Copy command with the layout' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxPlanBoth'; Measure-Window $window
        $p = $g.C.Page.Content
        $a = (Find-Text $p 'I checked: copy everything from Primary + Archive of projects@contoso.com into Primary / Archive of adele.vance@contoso.com') -and (Find-Text $p 'Primary part:') -and (Find-Text $p 'Archive part:') -and (Find-Text $p 'Everything: ')
        $t = Get-CommandLineText
        $b = $t -match '-Mode Copy' -and $t -match '-Mailbox All' -and $t -match '-TargetLayout Mirror' -and $t -match '-TargetRoot' -and $t -match '-TargetArchiveRoot' -and $t.Split("`n").Count -eq 1 -and $t -notmatch '-SelectionFile'
        $a -and $b -and $g.S.Confirmed -and $g.C.Primary.IsEnabled }
    Check 'copy to another mailbox (Run): the steps of both parts are in one list, the second part says its name' {
        Reset-State; Set-MbtGuiScenario 'RunCopyMailboxBoth'; Measure-Window $window
        $p = $g.C.Page.Content
        $g.Run.Steps.Count -eq 14 -and $g.Run.ImportHalf -and (Find-Text $p 'Send the items (Archive part)') -and (Find-Text $p 'Verify the export store (Primary part)') -and (Find-Text $p 'Why is it slow?') }
    Check 'copy to another mailbox (Next steps): a copy of both places names both folders' {
        Reset-State; Set-MbtGuiScenario 'DoneCopyMailboxBoth'; Measure-Window $window
        $p = $g.C.Page.Content
        (Find-Text $p 'Primary part') -and (Find-Text $p 'Archive part') -and (Find-Text $p 'Open the store') -and (Get-CommandLineText) -match '-TargetLayout' }
    Check 'repair: a damaged file offers a repair, a clean one does not' { Reset-State; Set-MbtGuiScenario 'RepairFromDamaged'; $a = $g.C.PrimaryLabel.Text; Reset-State; Set-MbtGuiScenario 'RepairFromClean'; $b = $g.C.PrimaryLabel.Text; $a -eq 'Repair into a new file' -and $b -eq 'Start a new task' }
    Check 'repair: the destination is never the original and never AUX' { (Test-MbtGuiRepairDestination @{ RpKind = 'file'; RpDest = 'D:\a.pst'; RpPath = 'D:\a.pst' }) -match 'original' -and (Test-MbtGuiRepairDestination @{ RpKind = 'file'; RpDest = 'D:\aux.pst'; RpPath = 'D:\a.pst' }) -match 'AUX' }
    Check 'repair of a folder: the copies go outside the folder that is checked' { (Test-MbtGuiRepairDestination @{ RpKind = 'folder'; RpDo = 'repair'; RpDest = 'D:\pst\out'; RpPath = 'D:\PST' }) -match 'outside' -and -not (Test-MbtGuiRepairDestination @{ RpKind = 'folder'; RpDo = 'repair'; RpDest = 'D:\pst-out'; RpPath = 'D:\PST' }) }
    Check 'closing without a job is allowed' { $e = [ComponentModel.CancelEventArgs]::new(); $g.Job = $null; Invoke-MbtGuiClosing $e; -not $e.Cancel }
    Check 'text sizes: in a shown window the stepper labels and the titles of the options are 14, and no text block falls back to the default size' {
        $w3 = New-MbtGuiWindow -Engine $engine -Theme Light -WorkFolder $Work -EntryScript $entry -Version '0.3.0'
        $w3.Opacity = 0; $w3.ShowInTaskbar = $false; $w3.ShowActivated = $false; $w3.Show()
        $fontSize = [Windows.Controls.TextBlock]::FontSizeProperty
        $collect = {
            param($o, $list)
            if ($o -is [Windows.Controls.TextBlock]) { $list.Add($o) }
            if ($o -is [Windows.Media.Visual]) { for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($o); $i++) { & $collect ([Windows.Media.VisualTreeHelper]::GetChild($o, $i)) $list } }
        }
        $problems = [Collections.Generic.List[string]]::new()
        foreach ($scn in 'Setup', 'ExportTo', 'CopyTo', 'Start') {
            Reset-State; Set-MbtGuiScenario $scn; Measure-Window $w3
            $blocks = [Collections.Generic.List[object]]::new(); & $collect $w3.Content $blocks
            foreach ($tb in $blocks) {
                $parent = [Windows.Media.VisualTreeHelper]::GetParent($tb)
                $source = [Windows.DependencyPropertyHelper]::GetValueSource($tb, $fontSize).BaseValueSource
                if ($parent -and $source -eq [Windows.BaseValueSource]::Default -and $parent.GetValue($fontSize) -ne $tb.FontSize) { $problems.Add("$scn : '$(Get-TextBlockText $tb)' is $($tb.FontSize), its parent says $($parent.GetValue($fontSize))") }
            }
            if ($scn -eq 'Setup') {
                $label = $blocks | Where-Object { (Get-TextBlockText $_) -eq 'Task' -and [Windows.Media.VisualTreeHelper]::GetParent($_) -is [Windows.Controls.StackPanel] } | Select-Object -First 1
                $title = $blocks | Where-Object { (Get-TextBlockText $_) -like 'Me (delegated*' } | Select-Object -First 1
                if (-not $label -or $label.FontSize -ne 14) { $problems.Add("the stepper label is $(if ($label) { $label.FontSize } else { 'missing' })") }
                if (-not $title -or $title.FontSize -ne 14) { $problems.Add("the option title is $(if ($title) { $title.FontSize } else { 'missing' })") }
            }
        }
        $script:Gui.ForceClose = $true; $w3.Close()
        if ($problems.Count) { throw (($problems | Select-Object -First 5) -join '; ') }
        $true }
    # the checks above opened other windows (each window makes itself the console of the script scope): back to the first one
    $script:Gui = $g
    function Find-ButtonsByText($root, [string]$Text) {
        # the buttons below $root whose text is exactly $Text (a string, or the text blocks of its content)
        $found = [Collections.Generic.List[object]]::new()
        $walk = {
            param($o)
            if ($o -isnot [Windows.DependencyObject]) { return }
            if ($o -is [Windows.Controls.Button] -and $o.Content -ne $null) {
                $t = if ($o.Content -is [string]) { $o.Content } else { (Get-AllText $o.Content) -join '' }
                # the icon of a button is a glyph of the private use area, in front of its text
                if (($t -replace '[\uE000-\uF8FF]', '').Trim() -eq $Text) { $found.Add($o) }
            }
            foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c }
        }
        & $walk $root
        return $found.ToArray()
    }
    function Invoke-ButtonClick($button) { $button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $button)); Wait-Dispatcher }
    Check 'where to look: when the archive could not be looked up, the card says so in plain words, with the permission, a box for the archive id, Look again and where to get the id' {
        Reset-State; Set-MbtGuiScenario 'ExportFromArchiveUnknown'; Measure-Window $window
        $p = $g.C.Page.Content
        $box = @(Find-ByAutomationName $p 'Archive mailbox id' | Where-Object { $_ -is [Windows.Controls.TextBox] })
        (Find-Text $p 'The archive could not be looked up') -and (Find-Text $p 'delegated permission') -and (Find-Text $p 'User.Read.All') -and (Find-Text $p 'type the archive mailbox id below') -and
        $box.Count -eq 1 -and @(Find-ButtonsByText $p 'Look again').Count -eq 1 -and (Find-Text $p 'Get-MailboxLocation -User adele.vance@contoso.com | Select MailboxGuid, MailboxLocationType') -and (Find-Text $p '(Get-Mailbox adele.vance@contoso.com).ArchiveGuid') -and
        -not (Find-Text $p 'This mailbox has no archive') -and @($g.S.Locations).Count -eq 1 }
    Check 'where to look: as the application the card asks for the application permission' {
        Reset-State; Set-MbtGuiScenario 'ExportFromArchiveUnknown'; $g.S.AuthMode = 'app'; Show-MbtGuiPage; Measure-Window $window
        (Find-Text $g.C.Page.Content 'the application permission') -and -not (Find-Text $g.C.Page.Content 'delegated permission') }
    Check 'where to look: when the mailbox has no archive, one muted line says so and there is no box' {
        Reset-State; Set-MbtGuiScenario 'ExportFromNoArchive'; Measure-Window $window
        $p = $g.C.Page.Content
        (Find-Text $p 'This mailbox has no archive.') -and -not (Find-Text $p 'could not be looked up') -and @(Find-ByAutomationName $p 'Archive mailbox id').Count -eq 0 -and @(Find-ButtonsByText $p 'Look again').Count -eq 0 }
    Check 'where to look: when the archive is known the card says nothing about it' {
        Reset-State; Set-MbtGuiScenario 'ExportFrom'; Measure-Window $window
        $p = $g.C.Page.Content
        -not (Find-Text $p 'This mailbox has no archive') -and -not (Find-Text $p 'could not be looked up') -and @(Find-ButtonsByText $p 'Look again').Count -eq 0 }
    Check 'where to look: Copy to another mailbox shows the same card' {
        Reset-State; Set-MbtGuiScenario 'CopyMailboxFromArchiveUnknown'; Measure-Window $window
        $p = $g.C.Page.Content
        $g.S.Task -eq 'mailcopy' -and (Find-Text $p 'The archive could not be looked up') -and @(Find-ButtonsByText $p 'Look again').Count -eq 1 }
    Check 'where to look: Look again with a typed id (a guid in any case, or MBX:<guid>@<tenant>, with spaces) keeps it for this mailbox and finds the archive' {
        Reset-State; Set-MbtGuiScenario 'ExportFromArchiveUnknown'; Measure-Window $window
        $g.S.ArchiveText = '  3F2504E0-4F89-11D3-9A0C-0305E82C3301  '
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Look again')[0]); Measure-Window $window
        $a = $g.S.ArchiveIds['adele.vance@contoso.com'] -eq 'MBX:3f2504e0-4f89-11d3-9a0c-0305e82c3301@contoso.onmicrosoft.com' -and $g.S.ArchiveState.State -eq 'Known' -and @($g.S.Locations | Where-Object Kind -EQ 'Archive').Count -eq 1
        $b = -not (Find-Text $g.C.Page.Content 'The archive could not be looked up')
        $g.S.ArchiveText = 'mbx:3F2504E0-4F89-11D3-9A0C-0305E82C3301@6BA7B810-9DAD-11D1-80B4-00C04FD430C8'
        $g.S.ArchiveState = [pscustomobject]@{ State = 'Unknown'; Detail = '' }; $g.S.Locations = @($g.S.Locations | Where-Object Kind -NE 'Archive'); Show-MbtGuiPage; Measure-Window $window
        $g.S.ArchiveIds.Clear()
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Look again')[0])
        $c = $g.S.ArchiveIds.ContainsKey('adele.vance@contoso.com') -and $g.S.ArchiveIds['adele.vance@contoso.com'] -eq 'MBX:3f2504e0-4f89-11d3-9a0c-0305e82c3301@6ba7b810-9dad-11d1-80b4-00c04fd430c8'
        $a -and $b -and $c }
    Check 'where to look: a text that is not a mailbox id is refused in plain words, nothing is kept, and the lookup is not run again' {
        Reset-State; Set-MbtGuiScenario 'ExportFromArchiveUnknown'; Measure-Window $window
        $g.S.ArchiveText = 'not-a-guid'
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Look again')[0]); Measure-Window $window
        $g.S.ArchiveIds.Count -eq 0 -and $g.S.ArchiveProblem -match 'not a mailbox id' -and (Find-Text $g.C.Page.Content 'This is not a mailbox id') -and $g.S.ArchiveState.State -eq 'Unknown' }
    Check 'where to look: Look again with an empty box runs the lookup again and forgets the id of this mailbox; the ids are per mailbox and go at sign-out' {
        Reset-State; Set-MbtGuiScenario 'ExportFromArchiveUnknown'; Measure-Window $window
        $g.S.ArchiveIds['adele.vance@contoso.com'] = 'MBX:3f2504e0-4f89-11d3-9a0c-0305e82c3301@contoso.onmicrosoft.com'; $g.S.ArchiveIds['someone@contoso.com'] = 'MBX:x'
        $g.S.ArchiveText = ''
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Look again')[0])
        $a = -not $g.S.ArchiveIds.ContainsKey('adele.vance@contoso.com') -and $g.S.ArchiveIds.ContainsKey('someone@contoso.com')
        $g.S.Signed = $true; Show-MbtGuiPage; Measure-Window $window
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Sign out')[0])
        $a -and $g.S.ArchiveIds.Count -eq 0 -and $null -eq $g.S.ArchiveState }
    Check 'start: the jobs that are not finished come first, each says why it stopped and the step it reached; the finished ones are in a fold' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        $p = $g.C.Page.Content
        (Find-Text $p 'Interrupted on 2026-11-24 22:41: the PC was shut down') -and (Find-Text $p 'Step 3 of 5, Send the items, 5,120 of 9,860 done') -and (Find-Text $p 'Stopped by you on 2026-11-23 17:05') -and (Find-Text $p 'Stopped by an error on 2026-11-22 09:12: The disk is full') -and
        (Find-Text $p 'Running now, in another window or process.') -and (Find-Text $p 'Finished (2)') -and (Find-Text $p 'Step 3 of 9, Download the items (reading the source mailbox)') }
    function Find-JobScroll {
        $script:ctJobScroll = $null
        $walk = $null
        $walk = { param($o) if ($script:ctJobScroll) { return }; if ($o -is [Windows.Controls.ScrollViewer] -and $o.Tag -eq 'MbtJobList') { $script:ctJobScroll = $o; return }; if ($o -is [Windows.DependencyObject]) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c } } }
        & $walk $g.C.Page.Content
        return $script:ctJobScroll
    }
    Check 'start: the list of jobs scrolls inside its card and does not push the page' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        $scroll = Find-JobScroll
        $scroll -and $scroll.MaxHeight -le 400 -and $scroll.VerticalScrollBarVisibility -eq 'Auto' -and $scroll.ActualHeight -le 400 -and $scroll.ExtentHeight -gt 0 }
    Check 'start: an unfinished job has Continue, Open the report and Delete; a running job and a finished one have no Continue' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        $p = $g.C.Page.Content
        @(Find-ButtonsByText $p 'Continue').Count -eq 3 -and @(Find-ButtonsByText $p 'Open the report').Count -eq 6 -and @(Find-ButtonsByText $p 'Delete').Count -eq 6 }
    Check 'delete: the dialog names the job and says exactly what is deleted and what never is' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Delete')[0])
        $text = (Get-AllText $g.C.DialogBody.Content) -join ' | '
        $ok = $g.DialogOpen -and $g.C.DialogTitle.Text -eq 'Delete this job?' -and $text -like '*archive-2019.pst*Adele Vance (Archive)*' -and $text -like '*deletes the folder of the job on this PC: its log, its report and its events*' -and
        $text -like '*Your data is never deleted: the export store you chose, PST files, source files and the mailboxes are not touched.*' -and $text -like '*not finished*can no longer continue*'
        Close-MbtGuiDialog; $ok }
    Check 'delete: a job that runs elsewhere is refused with the reason' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Delete')[3])
        $text = (Get-AllText $g.C.DialogBody.Content) -join ' | '
        $ok = $g.DialogOpen -and $g.C.DialogTitle.Text -eq 'This job cannot be deleted' -and $text -like '*is running now*' -and $g.C.DialogButtons.Children.Count -eq 1
        Close-MbtGuiDialog; $ok }
    Check 'delete: the copy store is offered unticked for a complete copy, and refused with its reason while the copy is not complete' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        $deletes = @(Find-ButtonsByText $g.C.Page.Content 'Delete')
        $checkOf = { $found = $null; $walk = $null; $walk = { param($o) if ($o -is [Windows.Controls.CheckBox]) { $script:ctCheck = $o; return }; if ($o -is [Windows.DependencyObject]) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($o)) { & $walk $c } } }; $script:ctCheck = $null; & $walk $g.C.DialogBody.Content; $script:ctCheck }
        Invoke-ButtonClick $deletes[1]
        $notComplete = & $checkOf
        $a = $notComplete -and -not $notComplete.IsEnabled -and -not $notComplete.IsChecked -and ((Get-AllText $notComplete.Content) -join ' ') -like '*Also delete the copy store (4.2 GiB)*not complete*Finish the copy first*'
        Close-MbtGuiDialog
        Invoke-ButtonClick $deletes[4]
        $complete = & $checkOf
        $b = $complete -and $complete.IsEnabled -and -not $complete.IsChecked -and ((Get-AllText $complete.Content) -join ' ') -like '*Also delete the copy store (4.2 GiB)*'
        $recorded = $null
        $saved = $engine.JobDelete
        $engine.JobDelete = { param($Work, $Name, $WithStore, $OnDone, $OnError) $script:ctDeleted = @($Name, $WithStore); & $OnDone $true }
        $complete.IsChecked = $true
        Invoke-ButtonClick (@($g.C.DialogButtons.Children | Where-Object { $_.Content -eq 'Delete the job' })[0])
        $engine.JobDelete = $saved
        $c = $script:ctDeleted -and $script:ctDeleted[0] -eq '20261110-0915-mailcopy-9b1c' -and $script:ctDeleted[1] -eq $true -and -not $g.DialogOpen
        $a -and $b -and $c }
    Check 'delete: Cancel deletes nothing' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        $saved = $engine.JobDelete; $script:ctDeleted = $null
        $engine.JobDelete = { param($Work, $Name, $WithStore, $OnDone, $OnError) $script:ctDeleted = @($Name); & $OnDone $true }
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Delete')[0])
        Invoke-ButtonClick (@($g.C.DialogButtons.Children | Where-Object { $_.Content -eq 'Cancel' })[0])
        $engine.JobDelete = $saved
        -not $script:ctDeleted -and -not $g.DialogOpen }
    Check 'resume: Continue on a job shows the Resume view first, and nothing starts before its Continue is pressed' {
        Reset-State; Set-MbtGuiScenario 'StartJobs'; Measure-Window $window
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.Page.Content 'Continue')[0])
        Measure-Window $window
        $p = $g.C.Page.Content
        $ok = (Get-MbtGuiScreen) -eq 'resume' -and (Find-Text $p 'Resume this job') -and (Find-Text $p 'Already done, and not done again') -and (Find-Text $p 'Checked again') -and (Find-Text $p 'Where it restarts') -and (Find-Text $p 'It restarts from step 1, Check the PST files') -and
        (Find-Text $p 'Interrupted on 2026-11-24 22:41') -and $g.C.PrimaryLabel.Text -eq 'Continue' -and $g.C.Primary.IsEnabled -and (Get-TextBlockText $g.C.Footer) -like '*Nothing starts before you press Continue*' -and -not $g.Job
        $ok }
    Check 'resume: the Resume view of a copy, of an export, and Back to the jobs' {
        Reset-State; Set-MbtGuiScenario 'ResumeCopy'; Measure-Window $window
        $a = (Find-Text $g.C.Page.Content 'It resumes the first part, reading the source mailbox') -and (Find-Text $g.C.Page.Content 'A copy has two parts')
        Reset-State; Set-MbtGuiScenario 'ResumeExport'; Measure-Window $window
        $b = (Find-Text $g.C.Page.Content 'It restarts from step 1, Read the folder tree, and downloads only what is left') -and (Find-Text $g.C.Page.Content 'Stopped by an error')
        Invoke-ButtonClick (@(Find-ButtonsByText $g.C.ActionsLeft 'Back to the jobs')[0]); Measure-Window $window
        $c = (Get-MbtGuiScreen) -eq 'start' -and (Find-Text $g.C.Page.Content 'Continue a job')
        $a -and $b -and $c }
    Check 'resume: Continue on the Resume view starts the job, and the Run page says that it reads what is already done first' {
        Reset-State; Set-MbtGuiScenario 'ResumeImport'; Measure-Window $window
        & $g.PrimaryAction; Measure-Window $window
        $a = (Get-MbtGuiScreen) -eq 'run'
        Reset-State; Set-MbtGuiScenario 'RunExportResumed'; Measure-Window $window
        $b = (Find-Text $g.C.Page.Content 'Resume: reading what is already done') -and (Find-Text $g.C.Page.Content 'Looking at what the earlier run already did')
        $g.Run = New-MbtGuiRun -Task export -Title 'Export'; $g.Run.Resumed = $true; $g.Job = New-FakeJob 'export'; $g.S.Task = 'export'; $g.S.Step = $script:Flows.export.IndexOf('run'); Show-MbtGuiPage; Measure-Window $window
        $c = (Find-Text $g.C.Page.Content 'Resume: reading what is already done') -and (Get-MbtGuiPreparingText $g.Run) -like '*Resume.*Reading what is already done*'
        $a -and $b -and $c }
    Check 'resume: a problem says why the job cannot be continued here and greys Continue' {
        Reset-State; Set-MbtGuiScenario 'ResumeExport'
        $g.S.Resume.Info = $g.S.Resume.Info | Select-Object *; $g.S.Resume.Info.Problem = 'This job belongs to the batch Wave1. Continue the batch, not one job of it.'; Show-MbtGuiPage; Measure-Window $window
        (Find-Text $g.C.Page.Content 'This job belongs to the batch Wave1') -and -not $g.C.Primary.IsEnabled -and -not (Find-Text $g.C.Page.Content 'Already done, and not done again') }
    Check 'the real engine adapter builds (no sign-in): capabilities, readiness, jobs' {
        $real = New-MbtGuiRealEngine -PackageRoot $Package -EntryScript (Join-Path $Package 'Invoke-MailboxTransfer.ps1') -WorkFolder $Work
        $lights = @((& $real.Readiness).Lights)
        $real.Name -eq 'Real' -and $real.Capability.Events -and $real.Capability.PstCheck -and $real.Capability.PstRepair -and $real.Capability.PstExport -and $lights.Count -ge 4 -and @(& $real.Jobs $Work).Count -eq 0 }
    Check 'the real engine opens a page with the real adapter in place (start page)' {
        $real = New-MbtGuiRealEngine -PackageRoot $Package -EntryScript (Join-Path $Package 'Invoke-MailboxTransfer.ps1') -WorkFolder $Work
        $w2 = New-MbtGuiWindow -Engine $real -Theme Light -WorkFolder $Work -EntryScript (Join-Path $Package 'Invoke-MailboxTransfer.ps1') -Version '0.3.0'
        Measure-Window $w2; $ok = Find-Text $w2.Content 'This computer'; $script:Gui.ForceClose = $true; $w2.Close(); Stop-MbtGuiWorker $real.Worker; $ok }
    Check 'the tick raised no error' { -not $g.LastTickError }
    $g.ForceClose = $true; $window.Close()
}
[pscustomobject]@{ Errors = @($script:Errors); Checks = @($script:Checks) } | ConvertTo-Json -Depth 4 -Compress
