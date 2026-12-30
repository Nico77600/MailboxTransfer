#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - window, flow and state (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    The window of the console: header, the stepper (Setup > Task > Verify > Run > Next steps; Task has the pages What, From, To), the page, the action bar, the dialog layer.
    The state machine: a task chooses a flow; only the steps already passed are clickable; while a job runs nothing is.
    Pages are functions (MailboxTransfer.Gui.Pages.ps1) that return the element of the page and set the action bar; the page is built again
    when the state changes, except the browse cards, which live as long as the window.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

$script:Flows = @{
    export = @('setup', 'start', 'exFrom', 'exTo', 'exPlan', 'run', 'done')
    import = @('setup', 'start', 'imFrom', 'imTo', 'imPlan', 'run', 'done')
    mailcopy = @('setup', 'start', 'exFrom', 'mcTo', 'mcPlan', 'run', 'done')
    repair = @('setup', 'start', 'rpFrom', 'rpTo', 'rpPlan', 'run', 'done')
    open   = @('setup', 'start', 'opFrom')
    copy   = @('setup', 'start', 'opFrom', 'cpTo', 'cpPlan', 'run', 'done')
    many   = @('setup', 'start', 'mnFrom', 'mnTo', 'mnPlan', 'mnRun', 'mnDone')
}
# The five steps of the stepper, and the sub-steps shown under Task.
$script:StepGroups = @{ setup = 'Setup'; start = 'Task'; exFrom = 'Task'; imFrom = 'Task'; rpFrom = 'Task'; opFrom = 'Task'; exTo = 'Task'; imTo = 'Task'; rpTo = 'Task'; cpTo = 'Task'; mcTo = 'Task'; mnFrom = 'Task'; mnTo = 'Task'; exPlan = 'Verify'; imPlan = 'Verify'; rpPlan = 'Verify'; cpPlan = 'Verify'; mcPlan = 'Verify'; mnPlan = 'Verify'; run = 'Run'; mnRun = 'Run'; done = 'Next steps'; mnDone = 'Next steps' }
$script:SubStepLabels = @{ start = 'What'; exFrom = 'From'; imFrom = 'From'; rpFrom = 'From'; opFrom = 'From'; exTo = 'To'; imTo = 'To'; rpTo = 'To'; cpTo = 'To'; mcTo = 'To'; mnFrom = 'From'; mnTo = 'To' }
$script:Tasks = [ordered]@{
    export = @{ Title = 'Browse and export'; Eyebrow = 'BROWSE ' + [char]0x00B7 + ' EXPORT'; Icon = 'down'; Context = 'Browse and export'
        Text = 'Look inside a mailbox, tick what to keep, and save it on this computer as PST files or as an export store. Nothing is changed in the mailbox.'
        Will = @('Sign in and pick the mailbox.', 'Browse it like a mailbox and tick what to keep.', 'Choose where to save it.', 'Read the checks and the plan, then press Start.')
        Safe = 'Nothing is changed in the mailbox.' }
    import = @{ Title = 'Import'; Eyebrow = 'IMPORT'; Icon = 'up'; Context = 'Import'
        Text = 'Put a PST file or an export into a mailbox, in Microsoft 365 or on an Exchange Server of your organisation. Items are added. Nothing is deleted and nothing is overwritten.'
        Will = @('Pick the PST file or the export.', 'Say where the mailbox is (Microsoft 365 or an Exchange Server), pick it and where in it the items go.', 'Read the checks, tick the box that says what will be written, press Start.', 'Wait. A big import takes hours; you can stop and continue.')
        Safe = 'This task adds items to a mailbox. It never deletes or overwrites.' }
    many = @{ Title = 'Many mailboxes'; Eyebrow = 'IMPORT ' + [char]0x00B7 + ' EXPORT'; Icon = 'people'; Context = 'Many mailboxes'
        Text = 'Import into a whole list of mailboxes, or export it, in one go: a file says which ones, several work at the same time, and you follow each of them.'
        Will = @('Give the list, or let the console make it from a folder of PST files or from the addresses. Every line is checked.', 'Say where the mailboxes are and what is used for all of them.', 'Read the checks, then press Start.', 'Follow every mailbox on one page. You can stop and continue.')
        Safe = 'An import only adds items; it never deletes or overwrites. An export changes nothing in the mailboxes.' }
    mailcopy = @{ Title = 'Copy to another mailbox'; Eyebrow = 'COPY ' + [char]0x00B7 + ' MAILBOX'; Icon = 'send'; Context = 'Copy to another mailbox'
        Text = 'Read a mailbox, or part of it, into a store on this PC, then add it to another mailbox. One task, and you can stop and continue. Items are added, nothing is deleted.'
        Will = @('Sign in and pick the mailbox to copy from, then tick what to copy (and the days, if you want only some).', 'Pick the mailbox that receives the copy, and the folder.', 'Read the checks, tick the box that says what will be written, press Start.', 'Wait. The two parts run one after the other; the second is slow (Microsoft limits it). You can stop and continue.')
        Safe = 'The first mailbox is only read. The second one only gets new items. The store stays on this PC as proof.' }
    repair = @{ Title = 'Check and repair a PST'; Eyebrow = 'PST'; Icon = 'wrench'; Context = 'Check and repair a PST'
        Text = 'Test one PST file, or a whole folder of them, for damage. A damaged file gets a repaired copy. Your own files are never changed.'
        Will = @('Pick a PST file, or a folder of PST files. The check only reads.', 'Read the result in plain words.', 'If needed, choose where to write the repaired copies.', 'Compare before and after.')
        Safe = 'Your own files are never changed. A repaired copy is a new file.' }
    open   = @{ Title = 'Open an export or a PST'; Eyebrow = 'OPEN ' + [char]0x00B7 + ' READ ONLY'; Icon = 'open'; Context = 'Open an export or a PST'
        Text = 'Read a PST file or an export store like a mailbox: folders, messages, attachments. Read only.'
        Will = @('Pick the PST file or the export folder.', 'Browse it. Tick items if you want to move them later.')
        Safe = 'Nothing is written anywhere.' }
    copy   = @{ Title = 'Copy part of a PST'; Eyebrow = 'COPY ' + [char]0x00B7 + ' PST'; Icon = 'down'; Context = 'Copy part of a PST'; Hidden = $true
        Text = 'Write the folders and messages you ticked in an open PST into new PST files.'
        Will = @('Tick folders and messages in the open PST.', 'Choose where to save the new files.', 'Read the plan, then press Start.')
        Safe = 'Your original PST is only read.' }
}

function New-MbtGuiState {
    param([string]$WorkFolder)
    @{
        Task = $null; Sel = $null; Step = 0
        Mailbox = ''; AuthMode = 'user'; AppTenant = ''; AppClient = ''; AppThumb = ''; TenantId = ''; ClientId = ''; Shared = ''; ImShared = ''; Signed = $false; SigningIn = $false; CodeShown = $false; Code = $null; SignInCts = $null; SwitchToCode = $false; SignInError = ''; Account = ''; Token = $null
        Locations = @(); LocationChecked = @{}; Reading = $false; LocationsFile = ''; RecoverableItems = $false; ArchiveState = $null; ArchiveIds = @{}; ArchiveText = ''; ArchiveProblem = ''
        Period = 'all'; ArrFrom = ''; ArrTo = ''; PeriodOpen = $false
        Dest = 'pst'; KeepStore = $true; SplitGB = 50; CheckEach = $true; SepAux = $false; OutFolder = ''; OutName = ''
        Conc = 4; Retry = 2; Tries = 3; Reconcile = 5; Awake = $false; WorkFolder = $WorkFolder; Changed = @{}
        ImSrc = 'store'; ImPath = ''; ImInfo = $null; ImChecking = $false; ImAgain = $false; ImSkipTwins = $false; ImRepair = $true; ImNoLimit = $false; TgtLoc = 'Primary'; TgtMode = 'new'; TgtName = ''; Mapping = ''; McTarget = ''; McFromKind = ''; Confirmed = $false; ConfirmKey = ''
        SelMode = 'all'; ImSelMode = 'all'; EvPlaces = @(); McLayout = 'Mirror'; TgtMode2 = 'new'; TgtName2 = ''; McArchive = @{}; McArchiveText = ''; McArchiveProblem = ''
        PrimaryId = ''; ArchiveId = ''; PrimaryIdValue = ''; ArchiveIdValue = ''
        # an import into a mailbox of an Exchange Server (on-premises): ImDest onprem, the server, the address of the mailbox, the access of the Windows account
        ImDest = 'cloud'; ExServer = ''; ExAddress = ''; ExAccess = 'Impersonation'; ExProblem = ''; WinAccount = ''
        # the mailbox of an export or a copy read on an Exchange Server (on-premises): SrcKind onprem, the server, the address, the access, the account (windows: the one running the console; other: SrcUser and a password kept in memory only)
        SrcKind = 'cloud'; SrcServer = ''; SrcAddress = ''; SrcAccess = 'Impersonation'; SrcAccount = 'windows'; SrcUser = ''; SrcConnected = $false; SrcConnecting = $false; SrcProblem = ''; SrcTech = ''; SrcWho = ''
        # a copy that writes into an Exchange Server (McDest onprem: the server, the address and the access are ExServer, ExAddress and ExAccess)
        McDest = 'cloud'
        SetupReturn = -1; AuthEdit = $false; ConfigPath = ''
        RpKind = 'file'; RpDo = 'repair'; RpPath = ''; RpKnown = ''; RpCount = $null; RpCheck = $null; RpChecking = $false; RpLevel = 'Automatic'; RpDest = ''; RpKeep = $false
        OpSrc = 'pst'; OpPath = ''; OpInfo = $null
        # many mailboxes: what is done (import or export), the list and what was read in it, where the mailboxes are, what is used for the lines that do not say it, the name of the batch and its last progress
        MnWhat = 'import'; MnSrc = 'pst'; MnCsv = ''; MnList = $null; MnReading = $false; MnTicket = ''; MnKey = ''; MnFolder = ''; MnDomain = ''
        MnPlace = 'cloud'; MnServer = ''; MnAccess = 'Impersonation'; MnServerState = 'idle'; MnServerText = ''
        MnLoc = 'Primary'; MnTgtMode = 'new'; MnTgtName = 'Imported PST'; MnFromLoc = 'Primary'; MnDest = 'pst'; MnOut = ''; MnParallel = 4; MnName = ''
        MnCounts = $null; MnLast = $null; MnRan = $false; MnFrom = -1.0
        PlanState = 'idle'; PlanMsg = ''; PlanKey = ''; PlanTotals = $null; CpFor = ''
        RStep = $null; RObj = $null; Outcome = $null; LogOpen = $false; SignInTech = ''; JobName = ''; Resume = $null
    }
}

#region Window --------------------------------------------------------------------------------

function Open-MbtGuiHelp {
    <# Opens the user guide (HTML, in the package) or the page of the latest release in the default browser. A guide that is not there is said in a dialog. #>
    param([Parameter(Mandatory)][ValidateSet('Guide', 'Release')][string]$Target)
    $url = 'https://github.com/Nico77600/MailboxTransfer/releases/latest'
    if ($Target -eq 'Guide') {
        $guide = Join-Path $script:GuiRoot 'docs\MailboxTransfer-UserGuide.html'
        if (-not (Test-Path -LiteralPath $guide -PathType Leaf)) { $guide = Join-Path $script:GuiRoot 'docs\MailboxTransfer-UserGuide.md' }
        if (-not (Test-Path -LiteralPath $guide -PathType Leaf)) { $url = 'https://github.com/Nico77600/MailboxTransfer/blob/main/package/docs/MailboxTransfer-UserGuide.md' } else { $url = $guide }
    }
    try { Start-Process -FilePath $url } catch { Write-Verbose "Cannot open $url : $($_.Exception.Message)" }
}

function Set-MbtGuiThemeChoice {
    <# A button of the theme switch was checked: apply System, Light or Dark to the application and the window, then draw the page again. #>
    param([Parameter(Mandatory)][ValidateSet('System', 'Light', 'Dark')][string]$Name)
    $g = $script:Gui
    if (-not $g) { return }
    if ($g.ThemeName -eq $Name) { return }
    $g.ThemeName = $Name
    $look = Initialize-MbtGuiTheme -Theme $Name
    $g.Theme = $look
    Set-MbtGuiTheme -Window $g.Window -Theme $look
    Show-MbtGuiPage
}

function New-MbtGuiWindow {
    <#
        Builds the window (without showing it). Used by Show-MbtGuiConsole, the headless tests and the screenshots.
        -Engine: the adapter (real or fake). -Theme: System (like Windows), Light, Dark.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Engine, [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System', [string]$WorkFolder, [string]$EntryScript, [string]$Version = '1.7.0')

    $look = Initialize-MbtGuiTheme -Theme $Theme
    $xaml = Get-Content -LiteralPath (Join-Path $script:GuiRoot 'module\MailboxTransfer.Gui.xaml') -Raw
    $window = [Windows.Markup.XamlReader]::Parse($xaml)
    Set-MbtGuiTheme -Window $window -Theme $look
    $names = 'Root', 'Header', 'Version', 'Th_System', 'Th_Light', 'Th_Dark', 'HelpGuide', 'HelpRelease', 'StepperCard', 'Stepper', 'StepperContext', 'PageScroll', 'Page', 'Actions', 'BackButton', 'ActionsLeft', 'Footer', 'ActionsExtra', 'Primary', 'PrimaryIcon', 'PrimaryLabel',
        'Overlay', 'DialogCard', 'DialogTitle', 'DialogBody', 'DialogButtons'
    $c = @{}
    foreach ($n in $names) { $c[$n] = $window.FindName($n) }
    $c.Version.Text = "v$Version  " + [char]0x00B7 + '  Nicolas Fabert'
    foreach ($name in 'System', 'Light', 'Dark') { $c["Th_$name"].IsChecked = ($name -eq $Theme) }
    $c.Primary.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'AccentButtonStyle')
    $window.TaskbarItemInfo = [Windows.Shell.TaskbarItemInfo]::new()

    if (-not $WorkFolder) { $WorkFolder = Get-MbtGuiDefaultWorkFolder }
    $timer = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
    $timer.Interval = [TimeSpan]::FromMilliseconds(100)
    $script:Gui = @{
        Window = $window; C = $c; Theme = $look; ThemeName = $Theme; Engine = $Engine; S = (New-MbtGuiState -WorkFolder $WorkFolder); Version = $Version
        EntryScript = $EntryScript; Timer = $timer; Job = $null; Run = $null; Browsers = @{}; PrimaryAction = $null; BackAction = $null
        OnSelectionChanged = $null; Reports = @(); ReportState = ''; ReportHint = $null; ExportSelection = [pscustomobject]@{ Entries = @(); Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false }; ImportTotals = $null; PlanJob = $null; PlanRun = $null; PlanHolder = $null; AccessHolder = $null; PlanStarted = $null; PlanShown = ''
        ExportToHolder = $null; ExportDiskHolder = $null; ExportDiskBad = $false; RepairHolder = $null; CloseWhenStopped = $false; LastTickError = $null; PageName = ''
        RunHeadHolder = $null; RunDecisionHolder = $null; RunCols = $null; RunStepsHolder = $null; RunMidHolder = $null; RunDetailHolder = $null
        MnBook = [MailboxTransferGui.LineBook]::new(); MnFilters = @{}; MnHead = $null; MnAddressBox = $null; MnWatching = $false; MnAsking = $false; MnEnding = $false; MnNext = [datetime]::MinValue
        DialogOpen = $false; Pollers = [Collections.Generic.List[scriptblock]]::new(); Tick = 0; LastEtaPaint = [datetime]::MinValue; Closing = $false; ForceClose = $false
    }
    # The theme can be changed in the window (System follows Windows): the window takes the new look and the page is built again.
    foreach ($name in 'System', 'Light', 'Dark') {
        $c["Th_$name"].Tag = $name
        Add-MbtGuiHandler $c["Th_$name"] 'Checked' { param($sender, $e) Set-MbtGuiThemeChoice -Name ([string]$sender.Tag) }
    }
    # Help: the HTML user guide of the package, and the page of the latest release (the tool never checks for updates by itself; this opens the browser on a click).
    Add-MbtGuiHandler $c.HelpGuide 'Click' { Open-MbtGuiHelp -Target Guide }
    Add-MbtGuiHandler $c.HelpRelease 'Click' { Open-MbtGuiHelp -Target Release }
    Add-MbtGuiHandler $c.BackButton 'Click' { Invoke-MbtGuiBack }
    Add-MbtGuiHandler $c.Primary 'Click' { if ($script:Gui.PrimaryAction) { & $script:Gui.PrimaryAction } }
    Add-MbtGuiHandler $timer 'Tick' { Step-MbtGuiTick }
    Add-MbtGuiHandler $window 'PreviewKeyDown' {
        param($sender, $e)
        $gui = $script:Gui
        if ($e.Key -eq 'Escape' -and $gui.DialogOpen) { Close-MbtGuiDialog; $e.Handled = $true }
        elseif ($e.Key -eq 'Return' -and -not $gui.DialogOpen -and $e.OriginalSource -isnot [Windows.Controls.TextBox] -and $gui.C.Primary.IsEnabled -and $e.OriginalSource -isnot [Windows.Controls.Button] -and $gui.PrimaryAction) { & $gui.PrimaryAction; $e.Handled = $true }
    }
    Add-MbtGuiHandler $window 'Closing' { param($sender, $e) Invoke-MbtGuiClosing $e }
    # The window fits the screen where it opens (small laptop screen at 150 %).
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width = [Math]::Min($window.Width, $area.Width); $window.Height = [Math]::Min($window.Height, $area.Height)
    $window.MinWidth = [Math]::Min($window.MinWidth, $area.Width); $window.MinHeight = [Math]::Min($window.MinHeight, $area.Height)
    Show-MbtGuiPage
    return $window
}

#endregion

#region Pages, stepper, actions ------------------------------------------------------------------

function Get-MbtGuiScreen {
    $s = $script:Gui.S
    if ($s.Step -le 0) { return 'setup' }
    if (-not $s.Task) { return 'start' }
    if ($s.Resume) { return 'resume' }
    return $script:Flows[$s.Task][$s.Step]
}

function Show-MbtGuiPage {
    <# Builds the page of the current step again. #>
    $g = $script:Gui
    $screen = Get-MbtGuiScreen
    $fn = $script:PageBuilders[$screen]
    $g.PageName = $screen
    $page = & $fn
    $g.C.Page.Content = $page
    # a fill page is exactly as tall as the visible page area (and never shorter than its panes need); any other page takes the height of its content
    if ($page -is [Windows.FrameworkElement] -and $page.Tag -eq 'MbtFill') {
        $binding = [Windows.Data.Binding]::new('ViewportHeight'); $binding.Source = $g.C.PageScroll; $binding.Mode = 'OneWay'
        [void]$g.C.Page.SetBinding([Windows.FrameworkElement]::HeightProperty, $binding)
        $g.C.Page.MinHeight = 392
    } else { $g.C.Page.ClearValue([Windows.FrameworkElement]::HeightProperty); $g.C.Page.ClearValue([Windows.FrameworkElement]::MinHeightProperty) }
    Update-MbtGuiStepper
    $g.C.PageScroll.ScrollToTop()
    if ($g.Timer -and -not $g.Timer.IsEnabled) { $g.Timer.Start() }
}

function Update-MbtGuiStepper {
    <# Five steps (Setup, Task, Verify, Run, Next steps); the pages of the task (What, From, To) are shown under the Task step. #>
    $g = $script:Gui; $s = $g.S; $panel = $g.C.Stepper
    $panel.Children.Clear()
    $flow = if ($s.Task) { $script:Flows[$s.Task] } else { $script:Flows.export }
    $screen = Get-MbtGuiScreen
    $locked = ($screen -in 'run', 'mnRun' -and $g.Run -and -not $g.Run.Result)
    $groups = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $flow.Count; $i++) {
        $name = $script:StepGroups[$flow[$i]]
        $last = if ($groups.Count) { $groups[$groups.Count - 1] } else { $null }
        if ($last -and $last.Name -eq $name) { $last.Members.Add($i) } else { $groups.Add(@{ Name = $name; Members = [Collections.Generic.List[int]]::new([int[]]@($i)) }) }
    }
    $n = 0
    foreach ($grp in $groups) {
        $n++
        if ($n -gt 1) {
            $chev = New-GuiIcon 'chev' 10 'TextFillColorTertiaryBrush'
            $chev.Margin = [Windows.Thickness]::new(4, 11, 4, 0); $chev.VerticalAlignment = 'Top'
            $panel.Children.Add($chev) | Out-Null
        }
        $first = $grp.Members[0]; $lastIdx = $grp.Members[$grp.Members.Count - 1]
        $cur = ($s.Step -ge $first -and $s.Step -le $lastIdx); $done = $s.Step -gt $lastIdx
        $btn = [Windows.Controls.Button]::new()
        $btn.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtStepButton')
        $btn.VerticalAlignment = 'Top'
        $btn.IsEnabled = $done -and -not $locked
        $btn.Tag = $first
        $sp = [Windows.Controls.StackPanel]::new(); $sp.Orientation = 'Horizontal'
        $circle = [Windows.Controls.Border]::new(); $circle.Width = 24; $circle.Height = 24; $circle.CornerRadius = [Windows.CornerRadius]::new(12)
        $bgKey = if ($cur) { 'AccentFillColorDefaultBrush' } elseif ($done) { 'MbtSuccessBackground' } else { 'MbtInfoBackground' }
        Set-MbtGuiResource $circle ([Windows.Controls.Border]::BackgroundProperty) $bgKey
        if ($done) { $num = New-GuiIcon 'check' 12 'MbtSuccessInk'; $num.HorizontalAlignment = 'Center' }
        else {
            $num = New-GuiText ([string]$n) 'Small' -NoWrap; $num.FontWeight = [Windows.FontWeights]::SemiBold; $num.HorizontalAlignment = 'Center'; $num.VerticalAlignment = 'Center'
            Set-MbtGuiResource $num ([Windows.Controls.TextBlock]::ForegroundProperty) $(if ($cur) { 'TextOnAccentFillColorPrimaryBrush' } else { 'TextFillColorSecondaryBrush' })
        }
        $circle.Child = $num
        $lbl = New-GuiText $grp.Name 'Body' -NoWrap
        $lbl.Margin = [Windows.Thickness]::new(8, 0, 0, 0); $lbl.VerticalAlignment = 'Center'
        if ($cur) { $lbl.FontWeight = [Windows.FontWeights]::SemiBold } else { Set-MbtGuiResource $lbl ([Windows.Controls.TextBlock]::ForegroundProperty) 'TextFillColorSecondaryBrush' }
        $sp.Children.Add($circle) | Out-Null; $sp.Children.Add($lbl) | Out-Null
        $btn.Content = $sp
        if ($cur) { Set-MbtGuiResource $btn ([Windows.Controls.Control]::BackgroundProperty) 'MbtAccentSoft' }
        Add-MbtGuiHandler $btn 'Click' { param($sender, $e) Set-MbtGuiStep ([int]$sender.Tag) }
        $cell = [Windows.Controls.StackPanel]::new(); $cell.VerticalAlignment = 'Top'
        $cell.Children.Add($btn) | Out-Null
        if ($grp.Name -eq 'Task') { $cell.Children.Add((New-MbtGuiSubSteps -Members $grp.Members -Flow $flow -Locked $locked)) | Out-Null }
        $panel.Children.Add($cell) | Out-Null
    }
    $ctx = if ($s.Task) { $script:Tasks[$s.Task].Context } elseif ($screen -eq 'setup') { 'Setup' } else { 'Choose a task' }
    # the mailbox the task works on: the one that is open (a shared or another user's mailbox, or the target of an import), else the signed-in one
    $opened = switch ($s.Task) { 'export' { $s.Shared } 'import' { Get-MbtGuiImportTarget } default { '' } }
    if ($s.Task -eq 'import' -and $s.ImDest -eq 'onprem' -and $s.ExAddress) { $ctx += ' ' + [char]0x00B7 + ' ' + $s.ExAddress + ' (Exchange Server)' }
    elseif ($s.Task -in 'export', 'mailcopy' -and $s.SrcKind -eq 'onprem' -and $s.SrcConnected) { $ctx += ' ' + [char]0x00B7 + ' ' + $s.SrcAddress + ' (Exchange Server)' }
    elseif ($s.Task -in 'export', 'import', 'mailcopy' -and $s.Signed) { $ctx += ' ' + [char]0x00B7 + ' ' + $(if ($opened) { $opened } else { $s.Mailbox }) }
    $g.C.StepperContext.Text = $ctx
}

function New-MbtGuiSubSteps {
    <# What, From, To under the Task step: the pages already passed are clickable, the current one is in the accent colour. #>
    param([Parameter(Mandatory)]$Members, [Parameter(Mandatory)]$Flow, [bool]$Locked)
    $s = $script:Gui.S
    $row = [Windows.Controls.StackPanel]::new(); $row.Orientation = 'Horizontal'; $row.Margin = [Windows.Thickness]::new(32, 0, 0, 0)
    $k = 0
    foreach ($i in $Members) {
        if ($k -gt 0) { $dot = New-GuiIcon 'chev' 8 'TextFillColorTertiaryBrush'; $dot.Margin = [Windows.Thickness]::new(1, 0, 1, 0); $row.Children.Add($dot) | Out-Null }
        $k++
        $cur = ($i -eq $s.Step); $passed = ($i -lt $s.Step)
        $b = [Windows.Controls.Button]::new()
        $b.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtStepButton')
        $b.Padding = [Windows.Thickness]::new(6, 0, 6, 1)
        $b.IsEnabled = $passed -and -not $Locked
        $b.Tag = $i
        $t = New-GuiText $script:SubStepLabels[$Flow[$i]] 'Small' -NoWrap
        if ($cur) { $t.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtBrandText' }
        elseif (-not $passed) { Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) 'TextFillColorTertiaryBrush' }
        $b.Content = $t
        Add-MbtGuiHandler $b 'Click' { param($sender, $e) Set-MbtGuiStep ([int]$sender.Tag) }
        $row.Children.Add($b) | Out-Null
    }
    return $row
}

function Set-MbtGuiActions {
    <# The action bar: Back at the left, optional left and extra elements, the footer, the primary button (grey until the page can continue). #>
    param([bool]$Back = $true, [string]$Footer = '', $Left, $Extra, [string]$Label, [string]$Icon, [bool]$Enabled = $true, [scriptblock]$OnClick, [switch]$Secondary)
    $c = $script:Gui.C
    if ($Secondary) { $c.Primary.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'DefaultButtonStyle') } else { $c.Primary.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'AccentButtonStyle') }
    $c.BackButton.Visibility = $(if ($Back) { 'Visible' } else { 'Collapsed' })
    $c.ActionsLeft.Content = $Left
    $c.ActionsExtra.Content = $Extra
    ConvertTo-MbtGuiRuns $c.Footer $Footer
    $c.Footer.Tag = $Footer
    if ($Label) {
        $c.Primary.Visibility = 'Visible'
        $c.PrimaryLabel.Text = $Label
        if ($Icon) { $c.PrimaryIcon.Text = Get-MbtGlyph $Icon; $c.PrimaryIcon.Visibility = 'Visible' } else { $c.PrimaryIcon.Visibility = 'Collapsed' }
        $c.Primary.IsEnabled = $Enabled
        $script:Gui.PrimaryAction = ConvertTo-MbtGuiHandler -Block $OnClick -CallerScope 2
    } else { $c.Primary.Visibility = 'Collapsed'; $script:Gui.PrimaryAction = $null }
}

function Update-MbtGuiPrimary {
    <# Enables or disables the primary button and rewrites the footer without building the page again. #>
    param([bool]$Enabled, [string]$Footer)
    $c = $script:Gui.C
    $c.Primary.IsEnabled = $Enabled
    if ($PSBoundParameters.ContainsKey('Footer')) { ConvertTo-MbtGuiRuns $c.Footer $Footer }
}

function Set-MbtGuiStep {
    param([int]$Index)
    $s = $script:Gui.S
    if ($Index -lt 0) { $Index = 0 }
    $s.Resume = $null
    $s.Step = $Index
    if ($Index -le 1) { $s.Task = $null }
    Show-MbtGuiPage
}

function Move-MbtGuiStep {
    param([int]$Delta)
    $s = $script:Gui.S
    $max = $(if ($s.Task) { $script:Flows[$s.Task].Count } else { $script:Flows.export.Count }) - 1
    Set-MbtGuiStep ([math]::Max(0, [math]::Min($max, $s.Step + $Delta)))
}

function Invoke-MbtGuiBack {
    $g = $script:Gui
    if ($g.BackAction) { & $g.BackAction } else { Move-MbtGuiStep -1 }
}

#endregion

#region Dialogs ---------------------------------------------------------------------------------

function Show-MbtGuiDialog {
    <# The console's own dialog. Buttons: @{ Text; Accent; Danger; Action } (Action runs after the dialog closes). #>
    param([Parameter(Mandatory)][string]$Title, $Body, [object[]]$Buttons)
    $g = $script:Gui; $c = $g.C
    # the card of a dialog is opaque: the page under the scrim does not show through the text of the dialog
    $c.DialogCard.Background = New-MbtGuiBrush $(if ($g.Theme.Dark) { '#FF2B2B2B' } else { '#FFFFFFFF' })
    $c.DialogTitle.Text = $Title
    $c.DialogBody.Content = $(if ($Body -is [string]) { New-GuiText $Body 'Body' } else { $Body })
    $c.DialogButtons.Children.Clear()
    foreach ($b in $Buttons) {
        $btn = New-GuiButton -Text $b.Text -Accent:([bool](Get-MbtGuiProp $b 'Accent')) -Danger:([bool](Get-MbtGuiProp $b 'Danger'))
        $btn.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        $btn.Tag = (Get-MbtGuiProp $b 'Action')
        Add-MbtGuiHandler $btn 'Click' { param($sender, $e) $act = $sender.Tag; Close-MbtGuiDialog; if ($act) { & $act } }
        $c.DialogButtons.Children.Add($btn) | Out-Null
    }
    $c.Overlay.Visibility = 'Visible'
    $g.DialogOpen = $true
    if ($c.DialogButtons.Children.Count) { [void]$c.DialogButtons.Children[0].Focus() }
}

function Close-MbtGuiDialog {
    $g = $script:Gui
    $g.C.Overlay.Visibility = 'Collapsed'
    $g.DialogOpen = $false
}

function Invoke-MbtGuiClosing {
    <# Closing the window during a run: Stop and keep progress (default) or Keep running. #>
    param($EventArgs)
    $g = $script:Gui
    if ($g.ForceClose) { Stop-MbtGuiShutdown; return }
    $running = $g.Run -and -not $g.Run.Result -and $g.Job -and -not $g.Job.Fake -and $g.Job.Process -and -not $g.Job.Exited
    if (-not $running) { Stop-MbtGuiShutdown; return }
    $EventArgs.Cancel = $true
    Show-MbtGuiDialog -Title 'A job is running' -Body 'Stop it before closing? Everything done so far is kept; press Continue the next time you open the console and only what is left is done. The job does not go on in the background.' -Buttons @(
        @{ Text = 'Keep running'; Action = $null }
        @{ Text = 'Stop and keep progress'; Accent = $true; Action = { Request-MbtGuiStopAndClose } })
}

function Request-MbtGuiStopAndClose {
    $g = $script:Gui
    Request-MbtGuiStop -Job $g.Job
    $g.Run.StopRequested = $true
    $g.CloseWhenStopped = $true
    Show-MbtGuiPage
}

function Stop-MbtGuiShutdown {
    $g = $script:Gui
    if ($g.Timer) { $g.Timer.Stop() }
    Stop-MbtGuiWorker $g.Engine.Worker
    Release-MbtGuiAwake
}

function Release-MbtGuiAwake { }

#endregion

#region Tick ---------------------------------------------------------------------------------------

function Step-MbtGuiTick {
    <# Every 100 ms: the worker, the events of the job, the end of the child, the painting of the run page. #>
    $g = $script:Gui
    if (-not $g) { return }
    $g.Tick++
    try {
        Step-MbtGuiWork $g.Engine.Worker
        if ($g.Job -and $g.Run) {
            $n = Step-MbtGuiJob -Job $g.Job -Run $g.Run
            if ($n -gt 0 -or $g.Run.Dirty) { Sync-MbtGuiRunPage }
            if ($g.Run.Result -and (Get-MbtGuiScreen) -eq 'run') { Complete-MbtGuiRun }
            elseif ($g.Run.Result -and (Get-MbtGuiScreen) -eq 'mnRun') { Complete-MbtGuiManyRun }
            elseif ((Get-MbtGuiScreen) -eq 'run' -and $g.Tick % 10 -eq 0) { Update-MbtGuiRunClock }
        }
        if ($g.CloseWhenStopped -and $g.Job -and $g.Job.Exited) { $g.ForceClose = $true; $g.Window.Close() }
        Step-MbtGuiSignInCode
        Step-MbtGuiPlanJob
        # a poller that raises is written down and dropped: kept, it would raise again at every tick
        for ($i = $g.Pollers.Count - 1; $i -ge 0; $i--) {
            $finished = $true
            try { $finished = [bool](& $g.Pollers[$i]) } catch { Write-MbtGuiFault 'a step of the console that waits for a job' $_; $g.LastTickError = $_.Exception.Message }
            if ($finished) { $g.Pollers.RemoveAt($i) }
        }
    } catch {
        if ($g.LastTickError -ne $_.Exception.Message) { Write-MbtGuiFault 'the tick of the console' $_ }
        Write-Verbose "tick: $_"; $g.LastTickError = $_.Exception.Message
    }
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBFB+YdzpteuVln
# HfClbR4DvOavQYuWw8inIZrbp6TJxKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# wZislcdCZuS6MYIX/jCCF/oCAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAGm7dv9k7h
# XjgUlT887fuCaD9C2ZivlNhbJRbZ0KGE2DANBgkqhkiG9w0BAQEFAASCAgA2xvDY
# NuXABwp/ax1XiiOZWbgEc8LfMzMkWQiDqXjrvU6mPVvISFX0XrVw+JQIjt+Ylx1r
# +2VqTObBMaI40YH/Q3k/Bu03Bq9U1UcZrhna+pKcMuhlYnMXy9yw7/1kT5quCF9a
# lshq9Xyv+OThMOgv1W26Fo2fzj3IItBwWuzvimk0YZi5gtzEMLMBxUXfGI8FxuZc
# Coyo2zUecVcuGuVamcmfSzlzpU/M0SZZh/w48Qg6X+pDvRzW1WFpdMdgwPUEY/OX
# X6sQG+nQr18XsvHNNY+JnFtbj51brsvtWsVmkQOFnKKvkAcrf7ZI0B34HsBjTbwG
# iXl+sGHxJe3vWIrGsGUgwgVSvJUR6qztBOPR5QPdFZ3jIuuLxYqkhMjn9kFnfaa8
# Uoyfl3n0hhPTPvGTwFklzZA+6fGps9hS8xo9GRaOW8QhmhmKKk/FZLK2NXS56wbO
# iOteFmrF6osInzhX4K6AqlRTxBx3U8EFVcQ9bo6JmaoHQKz5K4J65vyDHzD0zqUi
# DXXZhg8BDiUgbC923l+JDZo3v08EiSiCq4HI8t/QxiUmXCLOZzHxpa/F7v+4q+7L
# 5fslpb6o4MoomUAk3ccvG0orpxvSFmlkf9OVAQL0LeeHBLm7ES+Ol+emr/HQi+X0
# RgmkI/PY/z3CSVt7PVVR/8DlJ01QjQ+RsHv3PKGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgdchjPUPoZs4WtRXZcDPKJBvOzUU1iJi4YSUxwhr31TsCCGTgh/bjFm5K
# GA8yMDI2MTIzMDE5NDc0MVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# RfHMxnPhRq3rGwB/NfT7+bwYQpbk6PD8dj6Qu9XDNI87MYICVjCCAlICAQEwgYYw
# cjELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9u
# MREwDwYDVQQKDAhTU0wgQ29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBp
# bmcgSXNzdWluZyBSU0EgQ0EgMgIQVEP4N71a7hgBhHK4XNqO4zALBglghkgBZQME
# AgGgggFgMBoGCSqGSIb3DQEJAzENBgsqhkiG9w0BCRABBDAcBgkqhkiG9w0BCQUx
# DxcNMjYxMjMwMTk0NzQxWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgxUIrYmkKdPEUINtwPzKKS4xe3Jlb
# TDiVJrF1i5J26C4wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQDD1MZfDzcK
# gYNHi9/zJt6Ou5FLY/GHzuSsyu4Kd4wdvwIgEPoFtIzztjxIcSaMBrZ6RsVHS0q2
# yF7se64oiRds2js=
# SIG # End signature block
