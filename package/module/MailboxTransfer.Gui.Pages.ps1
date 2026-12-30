#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the pages Setup, Task (What, From, To), Verify (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    One function per page: each returns the element of the page and sets the action bar. A page is built again when the state changes (the browse
    cards live on, see Gui.Browse.ps1).
    Features that depend on the engine (PST import, EML, shared mailboxes) read $script:Gui.Engine.Capability: a missing one is shown disabled with
    "Coming in this version", or left out, so the page lights up by itself after the merge of the engine work.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

$script:PageBuilders = @{
    setup = { Build-MbtGuiSetupPage }
    start = { Build-MbtGuiStartPage }
    exFrom = { Build-MbtGuiExportFromPage }
    exTo = { Build-MbtGuiExportToPage }
    exPlan = { Build-MbtGuiExportPlanPage }
    mcTo = { Build-MbtGuiMailCopyToPage }
    mcPlan = { Build-MbtGuiMailCopyPlanPage }
    imFrom = { Build-MbtGuiImportFromPage }
    imTo = { Build-MbtGuiImportToPage }
    imPlan = { Build-MbtGuiImportPlanPage }
    rpFrom = { Build-MbtGuiRepairFromPage }
    rpTo = { Build-MbtGuiRepairToPage }
    rpPlan = { Build-MbtGuiRepairPlanPage }
    opFrom = { Build-MbtGuiOpenPage }
    cpTo = { Build-MbtGuiCopyToPage }
    cpPlan = { Build-MbtGuiCopyPlanPage }
    mnFrom = { Build-MbtGuiManyFromPage }
    mnTo = { Build-MbtGuiManyToPage }
    mnPlan = { Build-MbtGuiManyPlanPage }
    mnRun = { Build-MbtGuiManyRunPage }
    mnDone = { Build-MbtGuiManyDonePage }
    resume = { Build-MbtGuiResumePage }
    run = { Build-MbtGuiRunPage }
    done = { Build-MbtGuiDonePage }
}

#region Shared pieces ------------------------------------------------------------------------------

function Get-MbtGuiCapability {
    param([string]$Name)
    $cap = $script:Gui.Engine.Capability
    return [bool]($cap.ContainsKey($Name) -and $cap[$Name])
}

function New-MbtGuiBrowseFolderRow {
    <# A text box with Browse...: a folder or a file; ReadOnly: no. #>
    param([string]$Value, [ValidateSet('Folder', 'File', 'SaveFile')][string]$Kind, [string]$Title, [string]$Filter, [scriptblock]$OnChange, [string]$Automation)
    $box = New-GuiTextBox -Text $Value -Automation $Automation
    $state = @{ Box = $box; OnChange = $OnChange }
    if ($OnChange) {
        $state.OnChange = ConvertTo-MbtGuiHandler -Block $OnChange -CallerScope 2
        Add-MbtGuiHandler $box 'LostFocus' { & $state.OnChange $state.Box.Text }.GetNewClosure()
        Add-MbtGuiHandler $box 'KeyDown' { param($sender, $e) if ($e.Key -eq 'Return') { & $state.OnChange $state.Box.Text; $e.Handled = $true } }.GetNewClosure()
    }
    $btn = New-GuiButton -Text 'Browse...' -OnClick {
        $picked = switch ($Kind) {
            'Folder' { Select-MbtGuiFolder -Title $Title -InitialPath $state.Box.Text }
            'SaveFile' { Select-MbtGuiFile -Title $Title -Filter $Filter -InitialPath $state.Box.Text -Save }
            default { Select-MbtGuiFile -Title $Title -Filter $Filter -InitialPath $state.Box.Text }
        }
        if ($picked) { $state.Box.Text = $picked; if ($state.OnChange) { & $state.OnChange $picked } }
    }.GetNewClosure()
    $btn.Margin = [Windows.Thickness]::new(0)
    return (New-GuiRow -Box $box -Button $btn)
}

function Get-MbtGuiBrowser {
    <# The browse card of a use (export, import, open), created once. #>
    param([ValidateSet('export', 'import', 'open')][string]$Use)
    $g = $script:Gui
    if ($g.Browsers.ContainsKey($Use)) { return $g.Browsers[$Use] }
    switch ($Use) {
        'export' { return (New-MbtGuiBrowser -Name 'export' -Title 'Browse' -Info 'Live view of the mailbox. Read only.' -TrayEmpty 'Nothing ticked yet.' -ModeKey SelMode) }
        'import' { return (New-MbtGuiBrowser -Name 'import' -Title 'What is inside' -Info 'Read only. The default is to import everything. Tick only if you want part of it.' -Badge 'Read only' -TrayEmpty 'Nothing ticked: **everything will be imported**.' -Kind source -ModeKey ImSelMode) }
        'open' { return (New-MbtGuiBrowser -Name 'open' -Title 'Browse' -Info 'Folders, messages and attachments, like a mailbox.' -Badge 'Read only' -TrayEmpty 'Nothing ticked yet.' -Kind source) }
    }
}

function Place-MbtGuiBrowser {
    <# Puts the card of a browser in a page (it may still belong to the page that was replaced). #>
    param($Browser, [Windows.Controls.Panel]$Into)
    $root = $Browser.Root
    $parent = $root.Parent
    if ($parent -is [Windows.Controls.Panel]) { $parent.Children.Remove($root) }
    elseif ($parent -is [Windows.Controls.Decorator]) { $parent.Child = $null }
    elseif ($parent -is [Windows.Controls.ContentControl]) { $parent.Content = $null }
    [void]$Into.Children.Add($root)
}

function Format-MbtGuiSelectionFooter {
    <# The line under the browser. -Period: the period of an export; the ticked messages that are outside it are not exported unless they are ticked one by one, and the footer says it. #>
    param($Selection, [bool]$Signed, $Period)
    if ($Selection.PSObject.Properties['Everything'] -and $Selection.Everything) { if ($Signed) { return (Format-MbtGuiEverythingText $Selection) } else { return 'Sign in first.' } }
    if ($Selection.Items -gt 0) {
        $line = '**{0} ticked:** {1}, {2}' -f (Format-MbtGuiQuantity $Selection.Folders 'folder'), (Format-MbtGuiSelectionItems $Selection -WithNoun), (Format-MbtGuiSelectionSize $Selection)
        if ($Period -and $Period.Active) { $line += ' - in a ticked folder only the messages received in the period go' }
        return $line
    }
    if ($Signed) { return 'Choose Everything, or tick what to keep, then continue.' }
    return 'Sign in first.'
}

function New-MbtGuiSelectionCard {
    param($Selection, $Period)
    if ($Selection.PSObject.Properties['Everything'] -and $Selection.Everything) {
        $places = if (@($Selection.Places).Count) { Get-MbtGuiPlacesText $Selection } else { 'no place is ticked in Where to look' }
        $rows = @(@('What', 'Everything'), @('Where', $places))
        if ($Selection.Items -gt 0) { $rows += , @('Counted so far', "$(Format-MbtGuiQuantity $Selection.Items 'item'), $(Format-MbtGuiSelectionSize $Selection)") }
        return (New-GuiCard -Title 'Your selection' -Content @((New-GuiFacts $rows), (New-GuiText 'The whole tree of each place. The numbers grow as folders are opened; the check on the Verify page counts them all.' 'Hint')))
    }
    if ($Selection.Items -gt 0) {
        $atMost = [bool]($Period -and $Period.Active)
        $body = New-GuiFacts @(@('Items', (Format-MbtGuiSelectionItems $Selection -AtMost:$atMost)), @('Size', ($(if ($atMost) { 'at most ' } else { '' }) + (Format-MbtGuiSelectionSize $Selection))), @('Folders', [string]$Selection.Folders))
    } else { $body = New-GuiText 'Tick a folder or some messages in the browser.' 'Hint' }
    return (New-GuiCard -Title 'Your selection' -Content @($body))
}

#endregion

#region Start ----------------------------------------------------------------------------------------

function Get-MbtGuiTaskKeys {
    <# The tasks the What page shows. "Copy to another mailbox" is shown with a delegated sign-in (Me) too: the From and To pages decide what it needs (Get-MbtGuiCopyCloudRequirement). #>
    return @($script:Tasks.Keys | Where-Object { -not (Get-MbtGuiProp $script:Tasks[$_] 'Hidden') })
}

function Get-MbtGuiTaskNote {
    <# What to know about a task with the sign-in chosen in Setup, in plain words; empty when there is nothing. A delegated sign-in (Me) writes only into its own mailbox: a copy that reads Microsoft 365 needs the application, a copy that reads an Exchange Server does not. #>
    param([Parameter(Mandatory)][string]$Key)
    $s = $script:Gui.S
    if ($Key -eq 'mailcopy' -and $s.AuthMode -ne 'app') { return 'Signed in as you, a copy that reads Microsoft 365 needs the application sign-in (Setup). A copy that reads an Exchange Server does not.' }
    return ''
}

function Get-MbtGuiCopyCloudRequirement {
    <# Why a copy cannot read a mailbox of Microsoft 365 with the sign-in chosen in Setup, in plain words; empty when it can, or when the mailbox is read on an Exchange Server (nothing is signed in to in Microsoft 365 for it). #>
    $s = $script:Gui.S
    if ($s.Task -ne 'mailcopy' -or $s.AuthMode -eq 'app' -or (Get-MbtGuiProp $s 'SrcKind' 'cloud') -eq 'onprem') { return '' }
    return '**Needs the application sign-in.** Signed in as you, the tool may write only into your own mailbox, so it cannot copy a mailbox of Microsoft 365 to another one. An administrator sets up the application once; then choose it on the Setup page. To copy from an Exchange Server, choose it above.'
}

function Get-MbtGuiTaskView {
    <# The texts of a task for the sign-in chosen in Setup: as Me they name the mailbox that is signed in, never "any mailbox"; as the application they are the general ones. #>
    param([Parameter(Mandatory)][string]$Key)
    $s = $script:Gui.S
    $t = $script:Tasks[$Key]
    $view = @{ Title = $t.Title; Eyebrow = $t.Eyebrow; Icon = $t.Icon; Text = $t.Text; Will = @($t.Will); Safe = $t.Safe }
    if ($s.AuthMode -eq 'app') { return $view }
    $who = if ($s.Account) { [string]$s.Account } elseif ([string]$s.Mailbox -match '@') { [string]$s.Mailbox.Trim() } else { '' }
    $mine = if ($who) { "your mailbox ($who)" } else { 'your mailbox' }
    switch ($Key) {
        'export' {
            $view.Text = "Look inside $mine, or a mailbox you have full access to, tick what to keep, and save it on this computer as PST files or as an export store. Nothing is changed in the mailbox."
            $view.Will = @('Sign in and pick the mailbox: your mailbox, or one you have full access to.', 'Browse it like a mailbox and tick what to keep, or take everything.', 'Choose where to save it.', 'Read the checks and the plan, then press Start.')
        }
        'import' {
            $view.Text = "Put a PST file or an export into $mine, in its Primary mailbox or its Archive. Items are added. Nothing is deleted and nothing is overwritten."
            $view.Will = @('Pick the PST file or the export.', "Choose where in $mine the items go: Primary or Archive.", 'Read the checks, tick the box that says what will be written, press Start.', 'Wait. A big import takes hours; you can stop and continue.')
            $view.Safe = "This task adds items to $mine. It never deletes or overwrites."
        }
    }
    return $view
}

function New-MbtGuiTaskCard {
    param([string]$Key, [bool]$Selected)
    $t = Get-MbtGuiTaskView -Key $Key
    $btn = [Windows.Controls.Primitives.ToggleButton]::new()
    $btn.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtTaskCard')
    $btn.IsChecked = $Selected
    $btn.Tag = $Key
    [Windows.Automation.AutomationProperties]::SetName($btn, $t.Title)
    $g = [Windows.Controls.Grid]::new()
    $head = [Windows.Controls.StackPanel]::new(); $head.Orientation = 'Horizontal'
    $tile = [Windows.Controls.Border]::new(); $tile.Width = 40; $tile.Height = 40; $tile.CornerRadius = [Windows.CornerRadius]::new(8)
    Set-MbtGuiResource $tile ([Windows.Controls.Border]::BackgroundProperty) 'MbtAccentSoft'
    $ic = New-GuiIcon $t.Icon 22; $ic.HorizontalAlignment = 'Center'; $tile.Child = $ic
    $titles = [Windows.Controls.StackPanel]::new(); $titles.Margin = [Windows.Thickness]::new(12, 0, 0, 0); $titles.VerticalAlignment = 'Center'
    $eb = New-GuiText $t.Eyebrow 'Small' -NoWrap; $eb.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $eb ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtBrandText'
    $ti = New-GuiText $t.Title 'Body' -NoWrap; $ti.FontSize = 15; $ti.FontWeight = [Windows.FontWeights]::SemiBold
    $titles.Children.Add($eb) | Out-Null; $titles.Children.Add($ti) | Out-Null
    $head.Children.Add($tile) | Out-Null; $head.Children.Add($titles) | Out-Null
    $desc = New-GuiText $t.Text 'Muted'; $desc.FontSize = 13; $desc.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $note = Get-MbtGuiTaskNote -Key $Key
    $col = if ($note) {
        $about = New-GuiText $note 'Small'; $about.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
        New-GuiStack @($head, $desc, $about)
    } else { New-GuiStack @($head, $desc) }
    $g.Children.Add($col) | Out-Null
    $tick = [Windows.Controls.Border]::new(); $tick.Width = 22; $tick.Height = 22; $tick.CornerRadius = [Windows.CornerRadius]::new(11); $tick.HorizontalAlignment = 'Right'; $tick.VerticalAlignment = 'Top'
    Set-MbtGuiResource $tick ([Windows.Controls.Border]::BackgroundProperty) 'AccentFillColorDefaultBrush'
    $ti2 = New-GuiIcon 'check' 12 'TextOnAccentFillColorPrimaryBrush'; $ti2.HorizontalAlignment = 'Center'; $tick.Child = $ti2
    $tick.Visibility = $(if ($Selected) { 'Visible' } else { 'Collapsed' })
    $g.Children.Add($tick) | Out-Null
    $btn.Content = $g
    return $btn
}

function New-MbtGuiJobRow {
    <# One job of the list: the icon of its state, its title, why it stopped and when, the step it reached, and its buttons (Continue for a job that is not finished, Open the report, Delete). A batch is continued and has a report, it is not deleted here. #>
    param([Parameter(Mandatory)]$Job, [bool]$First)
    $state = [string](Get-MbtGuiProp $Job 'State' 'run')
    $isBatch = ((Get-MbtGuiProp $Job 'Task' '') -eq 'batch')
    $glyphName = switch ($state) { 'ok' { 'check' } 'warn' { 'warn' } default { 'pause' } }
    $brush = switch ($state) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } default { 'MbtBrandText' } }
    if ([bool](Get-MbtGuiProp $Job 'Alive' $false)) { $glyphName = 'play'; $brush = 'MbtSuccess' }
    $row = [Windows.Controls.Grid]::new()
    foreach ($w in 'Auto', '*') { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }; $row.ColumnDefinitions.Add($cd) }
    $ic = New-GuiIcon $glyphName 14 $brush; $ic.Margin = [Windows.Thickness]::new(0, 2, 12, 0); $ic.VerticalAlignment = 'Top'
    $txt = [Windows.Controls.StackPanel]::new(); [Windows.Controls.Grid]::SetColumn($txt, 1)
    $t1 = New-GuiText ([string](Get-MbtGuiProp $Job 'Title' '')) 'Body'; $t1.FontSize = 13; $t1.FontWeight = [Windows.FontWeights]::SemiBold
    $txt.Children.Add($t1) | Out-Null
    $why = [string](Get-MbtGuiProp $Job 'Sub' '')
    if ($why) { $txt.Children.Add((New-GuiText $why 'Small')) | Out-Null }
    $progress = [string](Get-MbtGuiProp $Job 'Sub2' '')
    if ($progress) { $txt.Children.Add((New-GuiText $progress 'Small')) | Out-Null }
    if ((Get-MbtGuiProp $Job 'Task' '') -eq 'mailcopy' -and $script:Gui.S.AuthMode -ne 'app' -and [bool](Get-MbtGuiProp $Job 'NeedsApplication' $true)) {
        $needs = New-GuiText 'This job needs the application sign-in: copying to another mailbox is not offered to a delegated sign-in. Choose the application in Setup, then continue it.' 'Small'
        Set-MbtGuiResource $needs ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtCautionInk'
        $txt.Children.Add($needs) | Out-Null
    }
    $bar = [Windows.Controls.WrapPanel]::new(); $bar.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    if ($isBatch) {
        if ([bool](Get-MbtGuiProp $Job 'CanContinue' $false)) { $bar.Children.Add((New-GuiButton -Text 'Continue' -Small -Icon play -OnClick { Open-MbtGuiManyResume $Job }.GetNewClosure())) | Out-Null }
        $bar.Children.Add((New-GuiButton -Text ([string](Get-MbtGuiProp $Job 'Button' 'Open the report')) -Small -OnClick { Resume-MbtGuiJob $Job }.GetNewClosure())) | Out-Null
    } else {
        if ([bool](Get-MbtGuiProp $Job 'CanContinue' $false)) { $bar.Children.Add((New-GuiButton -Text 'Continue' -Small -Icon play -OnClick { Resume-MbtGuiJob $Job }.GetNewClosure())) | Out-Null }
        $bar.Children.Add((New-GuiButton -Text 'Open the report' -Small -Icon doc -OnClick { Open-MbtGuiJobReport $Job }.GetNewClosure())) | Out-Null
        $bar.Children.Add((New-GuiButton -Text 'Delete' -Small -Icon trash -OnClick { Show-MbtGuiJobDelete $Job }.GetNewClosure())) | Out-Null
    }
    $txt.Children.Add($bar) | Out-Null
    $row.Children.Add($ic) | Out-Null; $row.Children.Add($txt) | Out-Null
    $wrap = [Windows.Controls.Border]::new(); $wrap.Child = $row; $wrap.Padding = [Windows.Thickness]::new(0, 9, 0, 9)
    if (-not $First) { $wrap.BorderThickness = [Windows.Thickness]::new(0, 1, 0, 0); Set-MbtGuiResource $wrap ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush' }
    return $wrap
}

function New-MbtGuiJobList {
    <# The jobs of the work folder: the ones that are not finished first, every one of them, in a list that scrolls inside the card; the finished ones in a fold below. #>
    $g = $script:Gui
    $jobs = @()
    try { $jobs = @(& $g.Engine.Jobs $g.S.WorkFolder) } catch { Write-Verbose "jobs: $_" }
    if (-not $jobs.Count) { return (New-GuiText 'No job yet. A job you stop, or that is not finished, is listed here so you can continue it.' 'Hint') }
    $open = @($jobs | Where-Object { -not [bool](Get-MbtGuiProp $_ 'Finished' $false) })
    $done = @($jobs | Where-Object { [bool](Get-MbtGuiProp $_ 'Finished' $false) })
    $stack = [Windows.Controls.StackPanel]::new()
    $first = $true
    foreach ($j in $open) { $stack.Children.Add((New-MbtGuiJobRow -Job $j -First $first)) | Out-Null; $first = $false }
    if (-not $open.Count) { $stack.Children.Add((New-GuiText 'Nothing to continue: every job is finished.' 'Hint')) | Out-Null }
    if ($done.Count) {
        $rows = @(for ($i = 0; $i -lt $done.Count; $i++) { New-MbtGuiJobRow -Job $done[$i] -First ($i -eq 0) })
        $fold = New-GuiMore -Summary "Finished ($($done.Count))" -Content $rows
        $fold.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        $stack.Children.Add($fold) | Out-Null
    }
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.MaxHeight = 380; $scroll.Focusable = $false; $scroll.FontSize = 14
    $scroll.Content = $stack
    $scroll.Tag = 'MbtJobList'
    # the wheel scrolls the list, and the page when the list is at its end
    Add-MbtGuiHandler $scroll 'PreviewMouseWheel' {
        param($sender, $e)
        $atTop = ($e.Delta -gt 0 -and $sender.VerticalOffset -le 0)
        $atBottom = ($e.Delta -lt 0 -and $sender.VerticalOffset -ge $sender.ScrollableHeight)
        if (-not ($atTop -or $atBottom)) { return }
        $e.Handled = $true
        $parent = [Windows.Media.VisualTreeHelper]::GetParent($sender) -as [Windows.UIElement]
        if ($parent) {
            $forward = [Windows.Input.MouseWheelEventArgs]::new($e.MouseDevice, $e.Timestamp, $e.Delta)
            $forward.RoutedEvent = [Windows.UIElement]::MouseWheelEvent; $forward.Source = $sender
            $parent.RaiseEvent($forward)
        }
    }
    return $scroll
}

function New-MbtGuiCheckRow {
    <# One line of a list of lights or checks: a green dot (ok), a red one (bad) or a grey clock (wait), the check in bold and what was found after it. #>
    param([ValidateSet('ok', 'bad', 'wait')][string]$State, [Parameter(Mandatory)][string]$Text, [string]$Detail = '')
    $row = [Windows.Controls.Grid]::new(); $row.Margin = [Windows.Thickness]::new(0, 4, 0, 4)
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::Auto
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(1, 'Star')
    $row.ColumnDefinitions.Add($c1); $row.ColumnDefinitions.Add($c2)
    $dot = [Windows.Controls.Border]::new(); $dot.Width = 18; $dot.Height = 18; $dot.CornerRadius = [Windows.CornerRadius]::new(9); $dot.VerticalAlignment = 'Top'; $dot.Margin = [Windows.Thickness]::new(0, 1, 0, 0)
    Set-MbtGuiResource $dot ([Windows.Controls.Border]::BackgroundProperty) $(switch ($State) { 'ok' { 'MbtSuccessBackground' } 'bad' { 'MbtCriticalBackground' } default { 'MbtInfoBackground' } })
    $ic = New-GuiIcon $(switch ($State) { 'ok' { 'check' } 'bad' { 'x' } default { 'clock' } }) 10 $(switch ($State) { 'ok' { 'MbtSuccess' } 'bad' { 'MbtCritical' } default { 'TextFillColorSecondaryBrush' } })
    $ic.HorizontalAlignment = 'Center'; $dot.Child = $ic
    $tx = New-GuiText ("**$Text**" + $(if ($Detail) { '  ' + [char]0x00B7 + " $Detail" } else { '' })) 'Body'; $tx.FontSize = 13; $tx.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    [Windows.Controls.Grid]::SetColumn($tx, 1)
    $row.Children.Add($dot) | Out-Null; $row.Children.Add($tx) | Out-Null
    return $row
}

function New-MbtGuiReadinessCard {
    <# The lights of this computer, all shown: PowerShell, sign-in component, work folder and its room, network, unblocked files. #>
    $g = $script:Gui
    $lights = @()
    try { $lights = @((& $g.Engine.Readiness $g.S.WorkFolder).Lights) } catch { $lights = @(@{ Name = 'The engine could not be checked'; Detail = $_.Exception.Message; Ok = $false }) }
    $red = @($lights | Where-Object { -not $_.Ok })
    $list = [Windows.Controls.StackPanel]::new()
    foreach ($l in $lights) { $list.Children.Add((New-MbtGuiCheckRow -State $(if ($l.Ok) { 'ok' } else { 'bad' }) -Text $l.Name -Detail $l.Detail)) | Out-Null }
    $again = New-GuiButton -Text 'Check again' -Small -Icon refresh -OnClick { Show-MbtGuiPage }
    $again.Margin = [Windows.Thickness]::new(0, 10, 0, 0); $again.HorizontalAlignment = 'Left'
    $note = New-GuiText 'A red light says what to do. Check and repair, and Open, need no sign-in and no network.' 'Hint'
    $g.SetupRed = $red.Count
    return (New-GuiCard -Title 'This computer' -Right (New-GuiPill $(if ($red.Count) { 'Check' } else { 'Ready' }) $(if ($red.Count) { 'bad' } else { 'ok' })) -Content @($list, $note, $again))
}

function Open-MbtGuiSetup {
    <# From a page of the task: to Setup, and back to the same page. #>
    $s = $script:Gui.S
    $s.SetupReturn = $s.Step; $s.Step = 0
    Show-MbtGuiPage
}

function New-MbtGuiValueLine {
    <# A value read from the configuration file: its label, the value, and a pill when it was changed for this run. #>
    param([string]$Label, [string]$Value, [bool]$Changed)
    $line = [Windows.Controls.StackPanel]::new(); $line.Orientation = 'Horizontal'
    $t = New-GuiText $(if ($Value) { $Value } else { 'not set in the configuration file' }) 'Body'; $t.FontSize = 13
    if (-not $Value) { Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtCautionInk' }
    $line.Children.Add($t) | Out-Null
    if ($Changed) { $p = New-GuiPill ('modified ' + [char]0x00B7 + ' this run only') 'warn' -Light; $p.Margin = [Windows.Thickness]::new(10, 0, 0, 0); $line.Children.Add($p) | Out-Null }
    return (New-GuiStack @((New-GuiText $Label 'Label'), $line))
}

function Get-MbtGuiSetupId {
    <# A mailbox id typed in Setup (a bare guid, or MBX:<guid>@<tenant>, any case, spaces around): Ok, the id in its one form, and the sentence that says what is wrong. An empty box is fine (the id is then found by itself). #>
    param([string]$Text)
    $t = ([string]$Text).Trim()
    if (-not $t) { return [pscustomobject]@{ Ok = $true; Id = ''; Problem = '' } }
    $tenant = [string](Get-MbtGuiProp (Get-MbtGuiEffectiveSignIn -S $script:Gui.S) 'Tenant' '')
    $parsed = & $script:Gui.Engine.ParseMailboxId $t $tenant
    return [pscustomobject]@{ Ok = [bool]$parsed.Ok; Id = [string]$parsed.Id; Problem = [string]$parsed.Problem }
}

function New-MbtGuiSetupIdsFold {
    <# Expert: the Primary and the Archive mailbox id of the account that signs in, as the Tenant section of the configuration gives them (what is typed here wins over the file, for this run only). #>
    $g = $script:Gui; $s = $g.S
    $holder = [Windows.Controls.ContentControl]::new()
    $show = {
        $problems = @()
        foreach ($pair in @(@('Primary mailbox id', $s.PrimaryId), @('Archive mailbox id', $s.ArchiveId))) { $r = Get-MbtGuiSetupId $pair[1]; if (-not $r.Ok) { $problems += "$($pair[0]): $($r.Problem)" } }
        $holder.Content = $(if ($problems.Count) { New-GuiMessage -Kind bad -Icon warn -Text ($problems -join ' ') } else { $null })
    }.GetNewClosure()
    $primary = New-GuiTextBox -Text ([string]$s.PrimaryId) -Automation 'Primary mailbox id' -OnChange { param($x, $e) $s.PrimaryId = $x.Text; $r = Get-MbtGuiSetupId $x.Text; $s.PrimaryIdValue = $(if ($r.Ok) { $r.Id } else { '' }); $s.PlanState = 'idle'; & $show }.GetNewClosure()
    $archive = New-GuiTextBox -Text ([string]$s.ArchiveId) -Automation 'Archive mailbox id' -OnChange { param($x, $e) $s.ArchiveId = $x.Text; $r = Get-MbtGuiSetupId $x.Text; $s.ArchiveIdValue = $(if ($r.Ok) { $r.Id } else { '' }); $s.PlanState = 'idle'; & $show }.GetNewClosure()
    & $show
    $items = @(
        (New-GuiText 'Optional. The ids of the mailboxes of the account that signs in, when Microsoft cannot give them (the delegated permission **User.Read.All** is missing). A bare guid or **MBX:<guid>@<tenant>**, in any case. They are used like PrimaryMailboxId and ArchiveMailboxId of the Tenant section of the configuration file, and win over it. They apply to this run only; nothing is saved.' 'Hint'),
        (New-GuiText 'Primary mailbox id' 'Label'), $primary, (New-GuiText 'Archive mailbox id' 'Label'), $archive, $holder,
        (New-GuiText 'An administrator finds them in Exchange Online PowerShell with **Get-MailboxLocation -User <address> | Select MailboxGuid, MailboxLocationType**.' 'Hint'))
    return (New-GuiMore -Summary 'Expert' -Content $items -Open:([bool]($s.PrimaryId -or $s.ArchiveId)))
}

function New-MbtGuiSigninSetupCard {
    <# Sign in as Me or the application; the tenant, the application and the certificate come from the configuration file and can be changed for this run only. #>
    $g = $script:Gui; $s = $g.S
    $appOn = Get-MbtGuiCapability 'AppOnly'
    $app = ($s.AuthMode -eq 'app') -and $appOn
    $switchTo = { param($mode) if ($s.AuthMode -ne $mode) { $s.AuthMode = $mode; $s.AuthEdit = $false; if ($mode -ne 'app') { $s.ImShared = '' }; if ($s.Signed) { & $g.Engine.SignOut; $s.Signed = $false; $s.Locations = @(); $s.ArchiveState = $null; $s.ArchiveIds = @{}; $s.ArchiveText = ''; $s.ArchiveProblem = ''; $s.Code = $null; if ($g.Browsers.ContainsKey('export')) { Set-MbtGuiBrowserRoots -Browser $g.Browsers['export'] -Roots @() } }; $s.SignInError = ''; Show-MbtGuiPage } }.GetNewClosure()
    $content = [Collections.Generic.List[object]]::new()
    $content.Add((New-GuiText 'Sign in as' 'Label'))
    $content.Add((New-GuiOption -Type Radio -Group authmode -Title 'Me (delegated, recommended)' -Hint 'A Microsoft sign-in window opens over the console. You see the mailboxes you are allowed to open.' -Checked (-not $app) -Margin '0,4,0,0' -OnChange { & $switchTo 'user' }.GetNewClosure()))
    if ($appOn) { $content.Add((New-GuiOption -Type Radio -Group authmode -Title 'The application (certificate)' -Hint 'No window and no user: for scheduled or bulk jobs, and to write into a shared mailbox. Your administrator sets the application up first (see the app-only guide).' -Checked $app -Margin '0,4,0,0' -OnChange { & $switchTo 'app' }.GetNewClosure())) }
    $eff = Get-MbtGuiEffectiveSignIn -S $s
    $edit = $s.AuthEdit -or $eff.Missing.Count
    $box = [Windows.Controls.Border]::new(); $box.BorderThickness = [Windows.Thickness]::new(1); $box.CornerRadius = [Windows.CornerRadius]::new(8); $box.Padding = [Windows.Thickness]::new(12, 4, 12, 12); $box.Margin = [Windows.Thickness]::new(0, 14, 0, 0)
    Set-MbtGuiResource $box ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'; Set-MbtGuiResource $box ([Windows.Controls.Border]::BackgroundProperty) 'LayerFillColorDefaultBrush'
    $inner = [Collections.Generic.List[object]]::new()
    $head = New-GuiText $(if ($app) { 'Values for the application' } else { 'Values for the sign-in' }) 'Label'; $head.FontWeight = [Windows.FontWeights]::SemiBold
    $inner.Add($head)
    $fields = @(@('Tenant', 'Tenant', $(if ($app) { 'AppTenant' } else { 'TenantId' }), $eff.Tenant, $eff.TenantChanged), @('Application (client) id', 'Application id', $(if ($app) { 'AppClient' } else { 'ClientId' }), $eff.Client, $eff.ClientChanged))
    if ($app) { $fields += , @('Certificate thumbprint', 'Certificate thumbprint', 'AppThumb', $eff.Thumb, $eff.ThumbChanged) }
    foreach ($f in $fields) {
        $key = $f[2]
        if ($edit) {
            $inner.Add((New-GuiText $f[0] 'Label'))
            $inner.Add((New-GuiTextBox -Text $(if ($s[$key]) { $s[$key] } else { $f[3] }) -Automation $f[1] -OnChange { param($x, $e) $s[$key] = $x.Text }.GetNewClosure()))
        } else { $inner.Add((New-MbtGuiValueLine -Label $f[0] -Value $f[3] -Changed ([bool]$f[4]))) }
    }
    if ($edit) {
        $done = New-GuiButton -Text 'Done' -Small -OnClick { $s.AuthEdit = $false; Show-MbtGuiPage }
        $reset = New-GuiLink 'Use the values of the configuration file' { foreach ($k in 'TenantId', 'ClientId', 'AppTenant', 'AppClient', 'AppThumb') { $s[$k] = '' }; $s.AuthEdit = $false; Show-MbtGuiPage }; $reset.FontSize = 12; $reset.VerticalAlignment = 'Center'
        $bar = [Windows.Controls.StackPanel]::new(); $bar.Orientation = 'Horizontal'; $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
        $bar.Children.Add($done) | Out-Null; $bar.Children.Add($reset) | Out-Null
        $inner.Add($bar)
    } else {
        $chg = New-GuiButton -Text 'Change for this run' -Small -Icon pencil -OnClick { $s.AuthEdit = $true; Show-MbtGuiPage }
        $chg.Margin = [Windows.Thickness]::new(0, 12, 0, 0); $chg.HorizontalAlignment = 'Left'
        $inner.Add($chg)
    }
    $inner.Add((New-GuiText $(if ($app) { 'Read from the configuration file. The certificate is looked up on this PC (your certificates, then the computer ones). A value you change applies to this run only; nothing is saved.' } else { 'Read from the configuration file. A value you change applies to this run only; nothing is saved.' }) 'Hint'))
    $box.Child = (New-GuiStack $inner.ToArray())
    $content.Add($box)
    if (-not $app) { $content.Add((New-MbtGuiSetupIdsFold)) }
    $content.Add((New-GuiText 'A mailbox on an Exchange Server (on-premises) needs none of this: a Windows account signs in to the server, and nothing is signed in to in Microsoft 365 unless the mailbox that receives a copy is there.' 'Hint'))
    $content.Add((New-MbtGuiTerms -Terms 'Sign-in as you', 'Application sign-in', 'Exchange Server' -Summary 'Which one do I need?'))
    return (New-GuiCard -Title 'Sign-in' -Right (New-GuiPill $(if ($app) { 'Application' } else { 'You' }) '') -Content $content.ToArray())
}

function New-MbtGuiPlacesCard {
    <# The configuration file (Reload, Open) and the work folder (Choose a folder...). #>
    $g = $script:Gui; $s = $g.S
    $hasPath = if ($g.Engine -is [Collections.IDictionary]) { $g.Engine.Contains('ConfigPath') } else { [bool]$g.Engine.PSObject.Properties['ConfigPath'] }
    $cfgPath = if ($s.ConfigPath) { $s.ConfigPath } elseif ($hasPath) { [string](& $g.Engine.ConfigPath) } else { '' }
    $cfgBox = New-GuiTextBox -Text $cfgPath -ReadOnly -Automation 'Configuration file'
    $reload = New-GuiButton -Text 'Reload' -Small -Icon refresh -OnClick { Show-MbtGuiPage }
    $openCfg = New-GuiButton -Text 'Open' -Small -Icon open -OnClick { if ($cfgPath -and (Test-Path -LiteralPath $cfgPath)) { Start-Process -FilePath $cfgPath } }.GetNewClosure()
    $bar = [Windows.Controls.StackPanel]::new(); $bar.Orientation = 'Horizontal'; $bar.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $bar.Children.Add($reload) | Out-Null; $bar.Children.Add($openCfg) | Out-Null
    $free = $null; try { $free = [double](& $g.Engine.FreeSpace $s.WorkFolder) } catch { $free = $null }
    $wfLabel = [Windows.Controls.StackPanel]::new(); $wfLabel.Orientation = 'Horizontal'
    $wfLabel.Children.Add((New-GuiText 'Work folder' 'Label')) | Out-Null
    if ($s.Changed.ContainsKey('WorkFolder')) { $p = New-GuiPill ('modified ' + [char]0x00B7 + ' this run only') 'warn' -Light; $p.Margin = [Windows.Thickness]::new(8, 6, 0, 0); $wfLabel.Children.Add($p) | Out-Null }
    $wf = New-GuiTextBox -Text $s.WorkFolder -ReadOnly -Automation 'Work folder'
    $pick = New-GuiButton -Text 'Choose a folder...' -OnClick { $v = Select-MbtGuiFolder -Title 'Work folder' -InitialPath $s.WorkFolder; if ($v -and $v -ne $s.WorkFolder) { $s.WorkFolder = $v; $s.Changed['WorkFolder'] = $true; Show-MbtGuiPage } }.GetNewClosure()
    $hint = "Jobs, export stores and logs live here. $(if ($null -ne $free) { "$(Format-MbtGuiBytes $free) free. " })A folder you choose here applies to this run only."
    return (New-GuiCard -Title 'Files and folders' -Content @((New-GuiText 'Configuration file' 'Label'), $cfgBox, $bar, (New-GuiText 'Tenant, application and defaults are read from this file. Reload reads it again; Open shows it in your editor.' 'Hint'), $wfLabel, (New-GuiRow -Box $wf -Button $pick), (New-GuiText $hint 'Hint')))
}

function Build-MbtGuiSetupPage {
    $g = $script:Gui; $s = $g.S
    $left = New-GuiStack @((New-MbtGuiReadinessCard), (New-MbtGuiPlacesCard))
    $right = New-GuiStack @((New-MbtGuiSigninSetupCard))
    $red = [int]$g.SetupRed
    $footer = if ($red) { 'A light is red. Cloud tasks need every light green; Check and repair, and Open, do not.' } else { 'Everything needed is in place. Nothing here is saved: it applies to this run.' }
    $back = $s.SetupReturn -ge 2
    Set-MbtGuiActions -Back $false -Footer $footer -Label $(if ($back) { 'Back to the task' } else { 'Choose a task' }) -OnClick {
        $s = $script:Gui.S
        $to = if ($s.SetupReturn -ge 1) { $s.SetupReturn } else { 1 }
        $s.SetupReturn = -1
        Set-MbtGuiStep $to
    }
    return (New-GuiStack @((New-GuiText 'Is this computer ready?' 'H2'), (New-GuiTwoColumns -Left $left -Right $right -LeftWidth 560)))
}

function Build-MbtGuiStartPage {
    $g = $script:Gui; $s = $g.S
    $sel = $s.Sel
    $keys = @(Get-MbtGuiTaskKeys)
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 3
    foreach ($k in $keys) {
        $card = New-MbtGuiTaskCard -Key $k -Selected ($sel -eq $k)
        $card.Margin = [Windows.Thickness]::new(0, 0, $(if (($grid.Children.Count + 1) % $grid.Columns) { 12 } else { 0 }), 12)
        Add-MbtGuiHandler $card 'Click' { param($sender, $e) $script:Gui.S.Sel = [string]$sender.Tag; Show-MbtGuiPage }
        $grid.Children.Add($card) | Out-Null
    }
    $left = New-GuiCard -Title 'Continue a job' -Info ('Found in your work folder ' + $s.WorkFolder) -Right (New-GuiButton -Text 'All jobs' -Small -Icon doc -OnClick { Open-MbtGuiJobOverview }) -Content @((New-MbtGuiJobList))
    $right = if ($sel) {
        $t = Get-MbtGuiTaskView -Key $sel
        $ol = [Windows.Controls.StackPanel]::new()
        $i = 1
        foreach ($w in $t.Will) { $row = New-GuiText ("$i.  $w") 'Body'; $row.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($row) | Out-Null; $i++ }
        New-GuiCard -Title 'What will happen' -Content @($ol, (New-GuiText $t.Safe 'Hint'))
    } else { New-GuiCard -Title 'What will happen' -Content @((New-GuiText 'Pick a task above to see the steps.' 'Muted')) }
    $cols = New-GuiGrid -Children @($left, $right) -Widths @('1.4*', '1*')
    $stack = New-GuiStack @((New-GuiText 'What do you want to do?' 'H2'), $grid, $cols)
    $footer = if ($sel) { "You chose **$($script:Tasks[$sel].Title)**." } else { 'Pick what you want to do. The console guides you from there.' }
    if ($s.AuthMode -ne 'app') { $footer += ' Signed in as you (Me): copying a mailbox of Microsoft 365 to another mailbox needs the application sign-in (Setup); copying from an Exchange Server does not.' }
    Set-MbtGuiActions -Footer $footer -Label 'Continue' -Enabled ([bool]$sel) -OnClick {
        $s = $script:Gui.S
        $s.Task = $s.Sel
        $s.Step = $script:Flows[$s.Task].IndexOf($(switch ($s.Task) { 'export' { 'exFrom' } 'import' { 'imFrom' } 'repair' { 'rpFrom' } 'mailcopy' { 'exFrom' } 'many' { 'mnFrom' } default { 'opFrom' } }))
        Initialize-MbtGuiTask
        Show-MbtGuiPage
    }
    return $stack
}

function Initialize-MbtGuiTask {
    <# A task was chosen: what its pages start with. #>
    $g = $script:Gui; $s = $g.S
    $s.Outcome = $null; $s.PlanState = 'idle'; $s.PlanMsg = ''; $s.RStep = $null; $s.RObj = $null; $s.Confirmed = $false; $s.ConfirmKey = ''; $s.JobName = ''
    $g.Run = $null; $g.Job = $null
    switch ($s.Task) {
        'export' { if (-not $s.OutFolder) { $s.OutFolder = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'MailboxTransfer' } }
        'import' { $s.Confirmed = $false; $s.ConfirmKey = '' }
        'repair' { $s.RpCheck = $s.RpCheck }
    }
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDRRmwQq+DTZIlU
# 2uOVABEODPnekuYTzDaLZM6HOO6AWKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAzukOtpsot
# Bpup0Ud2owlemSfvluKf5Mg4aJ+aGxLK1TANBgkqhkiG9w0BAQEFAASCAgCleFma
# 4PzYDHss78yeVjUe5tQSnjDk/5LoGuVrcK6NbogIB/yQ3z97uW5Dx7DB4NX6qNze
# olNwROpxIGz8nSkHWczoSUalxR1nrAV2c5mS3FVGu7j5TbVrqmR9wDTprF+I6FwF
# KrJGmNbagyuR8c54yAehFo9p8jVSIJ1CepHOa51XDGZ/dswJYVjXO4IPrBBcGfpb
# 37Lozm6i67Rv/Kc8nn/k1F4r50kYO/peFsCfCkeCn0bCPTEey3SGYnbL5L9dOYJ2
# 3Ce3S6yuLJ/5B23qNsUhDyoOuFqZttBXKBu4ZhCKVYQPZTV66r+69NolSxtQmnYu
# 5cm04R1dZhvtsha5WRr/bqtP/nEF7xfyoOU0gIGVY3Za+2b+pAWmubKFR4jp/4cr
# /2dTErJ6LZR1gqfvkApbNa00akynoiWnCgCxAWQJ8+TBLECYiNAJcbflvZ81bBky
# FYe8h5GlzoilSVdaKebB6aq5jxRJ+ZGi4Ofb2I4jDVoIRgfdSvjH5Il+46yxmro1
# skISxRrVS4Y+xbUyXlV6ZsA7rjxor6n6YI9w2ycgeJqVsiDEt8PgtBfQeD1hxtOM
# HSiwvfHc3oRD5tCr4p96N4Abc/ZBNd4HqBt4SbGu1rebjLngmrfOwnLunSMqgXGU
# sCnY/JN642yQ+6mSMkcUVC8Hwc23s8OoYkn4PaGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgPN5MtghFFNigh4636ufqmAtAjJKLhlFIQL6L6/t8lh4CCF3PDDryxgGG
# GA8yMDI2MTIyOTA4MjkwM1owAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjI5MDgyOTAzWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgc3sQ/aLHxgxFNGFBBeILfyyYrgCB
# WRm9olhn53i3C+8wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQC8UtvPL6JM
# VMLRpI70g6/XYvMXLnsPfuKSbUeYfwhAuAIgQ/EQgQvGimoP4GswqA76dcteNHvz
# 7WlUyxhr6KQe/Mk=
# SIG # End signature block
