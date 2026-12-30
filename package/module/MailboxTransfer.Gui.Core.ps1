#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - WPF foundations (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Types (view models), theme, small element factories, text and number formats, the background worker. The look is the one of Mailbox Message
    Report 2.1: Fluent theme of WPF (.NET 9 and later) light or dark like Windows, the accent of the house (#B11F4B / #FD8EA1) instead of the
    Windows accent, cards on a flat page, 24 px margins, 12 px between cards.

    Nothing here knows the engine. Pages (MailboxTransfer.Gui.Pages.ps1) and the state machine (MailboxTransfer.Gui.State.ps1) are built from it.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

$script:GuiRoot = Split-Path $PSScriptRoot -Parent
$script:Gui = $null
# A console started from a source checkout (-DevelopmentMode) starts its jobs the same way.
$script:GuiDevelopmentMode = $false

function Get-MbtGuiCurrent {
    <# The state of the console. A block made with GetNewClosure() has its own script scope, where $script:Gui does not exist: such a block asks here. #>
    return $script:Gui
}

#region Types and theme ----------------------------------------------------------------------

function Initialize-MbtGuiTypes {
    <# Loads WPF and compiles the view models (src\Gui.ViewModels.cs) once per process. #>
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
    if (-not ('MailboxTransferGui.FolderNode' -as [type])) {
        $src = Join-Path $script:GuiRoot 'src\Gui.ViewModels.cs'
        Add-Type -TypeDefinition (Get-Content -LiteralPath $src -Raw) -Language CSharp
    }
}

function Test-MbtGuiDarkMode {
    <# Windows shows the applications in dark mode (AppsUseLightTheme = 0); light when the setting is missing. #>
    $personalize = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction SilentlyContinue
    if (-not $personalize) { return $false }
    return [string]$personalize.AppsUseLightTheme -eq '0'
}

function Initialize-MbtGuiTheme {
    <# Applies the Fluent theme to the application (one application per process). Returns Fluent and Dark. #>
    param([ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System')
    Initialize-MbtGuiTypes
    $dark = $Theme -eq 'Dark'
    if ($Theme -eq 'System') { $dark = Test-MbtGuiDarkMode }
    $app = [Windows.Application]::Current
    if (-not $app) {
        $app = [Windows.Application]::new()
        $app.ShutdownMode = [Windows.ShutdownMode]::OnExplicitShutdown
    }
    $fluent = $null -ne [Windows.Application].GetProperty('ThemeMode')
    if ($fluent) { $app.ThemeMode = [Windows.ThemeMode]::new($(if ($dark) { 'Dark' } else { 'Light' })) }
    [pscustomobject]@{ Fluent = $fluent; Dark = $dark; Application = $app }
}

function New-MbtGuiBrush {
    param([Parameter(Mandatory)][string]$Color)
    $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($Color))
    $brush.Freeze()
    return $brush
}

function Set-MbtGuiTheme {
    <# The accent of the house on the Fluent accent resources, the status colours, and (classic theme) the Fluent resources the window uses. #>
    param([Parameter(Mandatory)][Windows.Window]$Window, [Parameter(Mandatory)]$Theme)
    $dark = $Theme.Dark
    $r = $Window.Resources
    $set = { param([string[]]$Keys, [string]$LightColor, [string]$DarkColor) $b = New-MbtGuiBrush $(if ($dark) { $DarkColor } else { $LightColor }); foreach ($k in $Keys) { $r[$k] = $b } }
    if (-not $Theme.Fluent) {
        & $set 'ApplicationBackgroundBrush' '#F7F4EF' '#202020'
        & $set 'CardBackgroundFillColorDefaultBrush' '#FFFFFF' '#2B2B2B'
        & $set 'CardStrokeColorDefaultBrush', 'ControlStrokeColorDefaultBrush' '#DEDEDE' '#3D3D3D'
        & $set 'ControlFillColorDefaultBrush' '#FFFFFF' '#2D2D2D'
        & $set 'ControlFillColorSecondaryBrush' '#F5F5F5' '#323232'
        & $set 'DividerStrokeColorDefaultBrush' '#DEDEDE' '#3D3D3D'
        & $set 'LayerFillColorDefaultBrush' '#FCFBF8' '#262626'
        & $set 'TextFillColorPrimaryBrush' '#242424' '#FFFFFF'
        & $set 'TextFillColorSecondaryBrush' '#5C5C5C' '#C5C5C5'
        & $set 'TextFillColorTertiaryBrush' '#8A8A8A' '#9A9A9A'
    }
    & $set 'AccentFillColorDefaultBrush', 'AccentButtonBackground', 'AccentButtonBorderBrush' '#B11F4B' '#FD8EA1'
    & $set 'AccentFillColorSecondaryBrush', 'AccentButtonBackgroundPointerOver' '#E6B11F4B' '#E6FD8EA1'
    & $set 'AccentFillColorTertiaryBrush', 'AccentButtonBackgroundPressed' '#CCB11F4B' '#CCFD8EA1'
    & $set 'AccentTextFillColorPrimaryBrush' '#9A1A41' '#FD8EA1'
    & $set 'CheckBoxCheckBackgroundFillChecked', 'CheckBoxCheckBackgroundStrokeChecked', 'RadioButtonOuterEllipseCheckedFill', 'RadioButtonOuterEllipseCheckedStroke',
        'ProgressBarForeground', 'CalendarViewSelectedBackground', 'CalendarViewSelectedBorderBrush' '#B11F4B' '#FD8EA1'
    & $set 'CheckBoxCheckBackgroundFillCheckedPointerOver', 'CheckBoxCheckBackgroundStrokeCheckedPointerOver', 'RadioButtonOuterEllipseCheckedStrokePointerOver' '#E6B11F4B' '#E6FD8EA1'
    & $set 'CheckBoxCheckBackgroundFillIndeterminate', 'CheckBoxCheckBackgroundStrokeIndeterminate', 'TreeViewItemSelectionIndicatorForeground' '#B11F4B' '#FD8EA1'
    & $set 'CheckBoxCheckBackgroundFillIndeterminatePointerOver', 'CheckBoxCheckBackgroundStrokeIndeterminatePointerOver' '#E6B11F4B' '#E6FD8EA1'
    & $set 'CheckBoxCheckBackgroundFillIndeterminatePressed', 'CheckBoxCheckBackgroundStrokeIndeterminatePressed' '#CCB11F4B' '#CCFD8EA1'
    & $set 'CheckBoxCheckBackgroundFillCheckedPressed', 'CheckBoxCheckBackgroundStrokeCheckedPressed' '#CCB11F4B' '#CCFD8EA1'
    & $set 'DataGridRowSelectedBackgroundThemeBrush' '#1FB11F4B' '#40FD8EA1'
    & $set 'ListViewItemPillFillBrush' '#B11F4B' '#FD8EA1'
    & $set 'DataGridRowSelectedForegroundThemeBrush' '#242424' '#FFFFFF'
    $r[[Windows.SystemColors]::HighlightBrushKey] = $r['DataGridRowSelectedBackgroundThemeBrush']
    $r[[Windows.SystemColors]::InactiveSelectionHighlightBrushKey] = $r['DataGridRowSelectedBackgroundThemeBrush']
    $r[[Windows.SystemColors]::HighlightTextBrushKey] = $r['DataGridRowSelectedForegroundThemeBrush']
    $r[[Windows.SystemColors]::InactiveSelectionHighlightTextBrushKey] = $r['DataGridRowSelectedForegroundThemeBrush']
    & $set 'MbtBrand' '#B11F4B' '#B11F4B'
    & $set 'MbtBrandText' '#B11F4B' '#FD8EA1'
    & $set 'MbtAccentSoft' '#14B11F4B' '#33FD8EA1'
    & $set 'MbtSuccess' '#16A34A' '#4ADE80'
    & $set 'MbtSuccessInk' '#15803D' '#4ADE80'
    & $set 'MbtCaution' '#D97706' '#FBBF24'
    & $set 'MbtCautionInk' '#92400E' '#FBBF24'
    & $set 'MbtCritical' '#DC2626' '#F87171'
    & $set 'MbtCriticalInk' '#B91C1C' '#F87171'
    & $set 'MbtInfoBackground' '#F3F3F3' '#2E2E2E'
    & $set 'MbtCautionBackground' '#FFF7E8' '#33FBBF24'
    & $set 'MbtCriticalBackground' '#FDECEC' '#33F87171'
    & $set 'MbtSuccessBackground' '#EAF7EE' '#334ADE80'
    & $set 'MbtScrim' '#66000000' '#A3000000'
}

#endregion

#region Text and numbers --------------------------------------------------------------------

# Glyphs of Segoe Fluent Icons (Segoe MDL2 Assets as the fallback), by the names the pages use.
$script:Glyphs = @{
    mail = 0xE715; folder = 0xE8B7; archive = 0xE7B8; cal = 0xE787; people = 0xE716; trash = 0xE74D; send = 0xE724; pencil = 0xE70F; person = 0xE77B
    cloud = 0xE753; down = 0xE896; up = 0xE898; pst = 0xE8A5; wrench = 0xE90F; search = 0xE721; check = 0xE73E; warn = 0xE7BA; x = 0xE711; chev = 0xE76C
    clock = 0xE121; pause = 0xE769; play = 0xE768; stop = 0xE71A; info = 0xE946; key = 0xE8D7; open = 0xE838; refresh = 0xE72C; moon = 0xE708
    disk = 0xEDA2; doc = 0xE7C3; shield = 0xEA18; clip = 0xE723; dot = 0xEA3A; lock = 0xE72E
}

function ConvertTo-MbtGuiThickness {
    <# "0,10,0,0" or "8" to a Thickness. #>
    param([string]$Text)
    $p = @($Text -split '[,\s]+' | Where-Object { $_ } | ForEach-Object { [double]$_ })
    switch ($p.Count) { 1 { [Windows.Thickness]::new($p[0]) } 2 { [Windows.Thickness]::new($p[0], $p[1], $p[0], $p[1]) } default { [Windows.Thickness]::new($p[0], $p[1], $p[2], $p[3]) } }
}

function Get-MbtGlyph {
    param([string]$Name)
    if (-not $Name -or -not $script:Glyphs.ContainsKey($Name)) { return '' }
    return [string][char]$script:Glyphs[$Name]
}

# Figures of the Plan page and the ETA, in one place. They are shown as ranges.
$script:Throughput = @{
    ImportGiBPerHour = @(1.2, 3)      # Microsoft lets about 1.3 GiB per hour of ordinary mail into one mailbox, more when the items are very large
    ExportGiBPerHour = @(30, 150)     # depends on the load of the service
    ExportMinimumMinutes = @(2, 6)    # never show less than this range for a small export
    EtaWarmupMinutes = 10             # no ETA for the first minutes of a run
    EtaWindows = 6                    # windows of 5 minutes kept
    SleepGapSeconds = 120             # a gap longer than this between two events is a pause, not a rate
    ForceStopMinutes = 10             # "Force stop" is offered after this
}

function Format-MbtGuiLocalTime {
    <# A date of a message as the console shows it: the local time zone of this PC, yyyy-MM-dd HH:mm, the same whatever the language of Windows. A date with no zone (a store) is UTC. Empty for no date. #>
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return '' }
    $local = $null
    if ($Value -is [datetimeoffset]) { $local = $Value.LocalDateTime }
    elseif ($Value -is [datetime]) { $local = $(if ($Value.Kind -eq [DateTimeKind]::Unspecified) { [datetime]::SpecifyKind($Value, [DateTimeKind]::Utc).ToLocalTime() } else { $Value.ToLocalTime() }) }
    else {
        $parsed = [datetimeoffset]::MinValue
        if (-not [datetimeoffset]::TryParse([string]$Value, [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return '' }
        $local = $parsed.LocalDateTime
    }
    return $local.ToString('yyyy-MM-dd HH:mm', [cultureinfo]::InvariantCulture)
}

function Format-MbtGuiBytes {
    param([double]$Bytes)
    if ($Bytes -lt 0) { return 'unknown' }
    if ($Bytes -eq 0) { return '0 B' }
    $gb = 1GB; $mb = 1MB; $kb = 1KB
    if ($Bytes -ge 1TB) { $v = $Bytes / 1TB; return ('{0} TiB' -f [math]::Round($v, $(if ($v -ge 10) { 1 } else { 2 })).ToString([cultureinfo]::InvariantCulture)) }
    if ($Bytes -ge $gb) { $v = $Bytes / $gb; return ('{0} GiB' -f [math]::Round($v, $(if ($v -ge 10) { 1 } else { 2 })).ToString([cultureinfo]::InvariantCulture)) }
    if ($Bytes -ge $mb) { return ('{0} MiB' -f [math]::Round($Bytes / $mb)) }
    return ('{0} KiB' -f [math]::Max(1, [math]::Round($Bytes / $kb)))
}

function Format-MbtGuiCount { param([double]$N) return ([long]$N).ToString('N0', [cultureinfo]::InvariantCulture) }

function Get-MbtGuiPlural {
    <# The word that goes with a count: the singular for exactly one, the plural for any other number. The plural is the singular and an s unless it is given. Also for a verb: Get-MbtGuiPlural $n 'is' 'are'. #>
    param([double]$Count, [Parameter(Mandatory)][string]$Singular, [string]$Plural)
    if ([long]$Count -eq 1) { return $Singular }
    if ($Plural) { return $Plural }
    return ($Singular + 's')
}

function Format-MbtGuiQuantity {
    <# A count and its noun: "1 location", "0 locations", "1,284 items", "2 entries" (-Plural 'entries'). #>
    param([double]$Count, [Parameter(Mandatory)][string]$Singular, [string]$Plural)
    return ('{0} {1}' -f (Format-MbtGuiCount $Count), (Get-MbtGuiPlural $Count $Singular $Plural))
}

function Format-MbtGuiSelectionSize {
    <# The size of a selection in words: a folder whose size Microsoft does not give (an auxiliary archive, a PST folder) is never counted as 0 B. #>
    param([Parameter(Mandatory)]$Selection)
    $known = [double]$Selection.Bytes; $unknown = [int]$Selection.UnknownSize
    if ($unknown -le 0) { return (Format-MbtGuiBytes $known) }
    if ($known -le 0) { return 'size unknown' }
    return ('{0} + {1} of unknown size' -f (Format-MbtGuiBytes $known), (Format-MbtGuiQuantity $unknown 'folder'))
}

function Format-MbtGuiSelectionItems {
    <# The number of items of a selection: "at least" while a ticked folder has subfolders that are not read yet (they are counted when the plan is checked). -WithNoun: "1 item", "at least 1,500 items". -AtMost: an export with a period takes at most the items of the folders ticked ("at most 1,500 items"; with subfolders not read yet: no bound can be given). #>
    param([Parameter(Mandatory)]$Selection, [switch]$WithNoun, [switch]$AtMost)
    $n = if ($WithNoun) { Format-MbtGuiQuantity $Selection.Items 'item' } else { Format-MbtGuiCount $Selection.Items }
    if ($AtMost -and $Selection.SubtreeUnread) { return "$n or more before the period is applied" }
    if ($AtMost) { return "at most $n" }
    if ($Selection.SubtreeUnread) { return "at least $n" }
    return $n
}

function Format-MbtGuiDuration {
    <# "5 h 50 min", "20 min", "3 min": for elapsed times and ETA. #>
    param([double]$Seconds, [switch]$WithSeconds)
    $s = [math]::Max(0, [long]$Seconds)
    $h = [math]::Floor($s / 3600); $m = [math]::Floor(($s % 3600) / 60)
    if ($h -gt 0) { return $(if ($m -gt 0) { "$h h $m min" } else { "$h h" }) }
    if ($m -gt 0) { return $(if ($WithSeconds -and ($s % 60) -gt 0) { "$m min $($s % 60) s" } else { "$m min" }) }
    return "$s s"
}

function ConvertTo-MbtGuiRuns {
    <# Adds the text of a TextBlock with **bold** parts as runs. #>
    param([Parameter(Mandatory)][Windows.Controls.TextBlock]$Block, [AllowEmptyString()][string]$Text)
    $Block.Inlines.Clear()
    $bold = $false
    foreach ($part in ($Text -split '\*\*')) {
        if ($part.Length -gt 0) {
            $run = [Windows.Documents.Run]::new($part)
            if ($bold) { $run.FontWeight = [Windows.FontWeights]::SemiBold }
            $Block.Inlines.Add($run)
        }
        $bold = -not $bold
    }
}

function Set-MbtGuiResource {
    param([Parameter(Mandatory)][Windows.FrameworkElement]$Element, [Parameter(Mandatory)]$Property, [Parameter(Mandatory)][string]$Key)
    $Element.SetResourceReference($Property, $Key)
}

#endregion

#region Element factories -------------------------------------------------------------------

function New-GuiText {
    <# A TextBlock. Style: Body, Hint (12, secondary), Label (12, secondary, space above), Muted, Small, Title. **bold** is supported. #>
    param([AllowEmptyString()][string]$Text = '', [ValidateSet('Body', 'Hint', 'Label', 'Muted', 'Small', 'Title', 'H2', 'Big')][string]$Style = 'Body', [switch]$NoWrap, [string]$Margin)
    $t = [Windows.Controls.TextBlock]::new()
    ConvertTo-MbtGuiRuns $t $Text
    $t.TextWrapping = $(if ($NoWrap) { 'NoWrap' } else { 'Wrap' })
    $primary = 'TextFillColorPrimaryBrush'; $secondary = 'TextFillColorSecondaryBrush'
    # Body and Muted carry the size of the body text (14) themselves: it does not depend on inheritance through the content of a button or an option.
    switch ($Style) {
        'Body' { $t.FontSize = 14; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $primary }
        'Hint' { $t.FontSize = 12; $t.Margin = [Windows.Thickness]::new(0, 6, 0, 0); Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $secondary }
        'Label' { $t.FontSize = 12; $t.Margin = [Windows.Thickness]::new(0, 10, 0, 4); Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $secondary }
        'Muted' { $t.FontSize = 14; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $secondary }
        'Small' { $t.FontSize = 12; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $secondary }
        'Title' { $t.FontSize = 14; $t.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $primary }
        'H2' { $t.FontSize = 20; $t.FontWeight = [Windows.FontWeights]::SemiBold; $t.Margin = [Windows.Thickness]::new(0, 2, 0, 10); Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $primary }
        'Big' { $t.FontSize = 18; $t.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $primary }
    }
    if ($Margin) { $t.Margin = ConvertTo-MbtGuiThickness ($Margin) }
    return $t
}

function New-GuiIcon {
    param([Parameter(Mandatory)][string]$Name, [double]$Size = 14, [string]$Brush = 'MbtBrandText')
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = Get-MbtGlyph $Name
    $t.FontFamily = [Windows.Media.FontFamily]::new('Segoe Fluent Icons, Segoe MDL2 Assets')
    $t.FontSize = $Size
    $t.VerticalAlignment = 'Center'
    Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $Brush
    return $t
}

function New-GuiStack {
    param([object[]]$Children = @(), [ValidateSet('Vertical', 'Horizontal')][string]$Orientation = 'Vertical', [string]$Margin)
    $s = [Windows.Controls.StackPanel]::new()
    $s.Orientation = $Orientation
    foreach ($c in @($Children)) { if ($null -ne $c) { [void]$s.Children.Add($c) } }
    if ($Margin) { $s.Margin = ConvertTo-MbtGuiThickness ($Margin) }
    return $s
}

function New-GuiPill {
    <# Kind: '' (grey), ok, warn, bad, run. #>
    param([Parameter(Mandatory)][string]$Text, [ValidateSet('', 'ok', 'warn', 'bad', 'run')][string]$Kind = '', [switch]$Light)
    $bg = switch ($Kind) { 'ok' { 'MbtSuccessBackground' } 'warn' { 'MbtCautionBackground' } 'bad' { 'MbtCriticalBackground' } 'run' { 'MbtAccentSoft' } default { 'MbtInfoBackground' } }
    $fg = switch ($Kind) { 'ok' { 'MbtSuccessInk' } 'warn' { 'MbtCautionInk' } 'bad' { 'MbtCriticalInk' } 'run' { 'MbtBrandText' } default { 'TextFillColorSecondaryBrush' } }
    $b = [Windows.Controls.Border]::new()
    $b.CornerRadius = [Windows.CornerRadius]::new(10)
    $b.Padding = [Windows.Thickness]::new(10, 2, 10, 2)
    $b.VerticalAlignment = 'Center'
    $b.HorizontalAlignment = 'Left'
    Set-MbtGuiResource $b ([Windows.Controls.Border]::BackgroundProperty) $bg
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $Text; $t.FontSize = 12; $t.TextWrapping = 'NoWrap'
    if (-not $Light) { $t.FontWeight = [Windows.FontWeights]::SemiBold }
    Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $fg
    $b.Child = $t
    $b.Tag = $Text
    return $b
}

function New-GuiMessage {
    <# A coloured message: Kind info, ok, warn, bad; Icon is a glyph name. #>
    param([ValidateSet('info', 'ok', 'warn', 'bad')][string]$Kind = 'info', [string]$Icon = 'info', [Parameter(Mandatory)][string]$Text, [object[]]$After = @())
    $bg = switch ($Kind) { 'ok' { 'MbtSuccessBackground' } 'warn' { 'MbtCautionBackground' } 'bad' { 'MbtCriticalBackground' } default { 'MbtInfoBackground' } }
    $fg = switch ($Kind) { 'ok' { 'MbtSuccessInk' } 'warn' { 'MbtCautionInk' } 'bad' { 'MbtCriticalInk' } default { 'TextFillColorSecondaryBrush' } }
    $ic = switch ($Kind) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } 'bad' { 'MbtCritical' } default { 'TextFillColorSecondaryBrush' } }
    $b = [Windows.Controls.Border]::new()
    $b.CornerRadius = [Windows.CornerRadius]::new(4)
    $b.Padding = [Windows.Thickness]::new(10, 8, 10, 8)
    $b.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    Set-MbtGuiResource $b ([Windows.Controls.Border]::BackgroundProperty) $bg
    $g = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(24)
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(1, 'Star')
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2)
    $glyph = New-GuiIcon $Icon 13 $ic
    $glyph.VerticalAlignment = 'Top'; $glyph.Margin = [Windows.Thickness]::new(0, 2, 0, 0)
    $g.Children.Add($glyph) | Out-Null
    $inner = [Windows.Controls.StackPanel]::new()
    [Windows.Controls.Grid]::SetColumn($inner, 1)
    $t = [Windows.Controls.TextBlock]::new()
    ConvertTo-MbtGuiRuns $t $Text
    $t.FontSize = 12; $t.TextWrapping = 'Wrap'
    Set-MbtGuiResource $t ([Windows.Controls.TextBlock]::ForegroundProperty) $fg
    $inner.Children.Add($t) | Out-Null
    foreach ($a in $After) { if ($a) { [void]$inner.Children.Add($a) } }
    $g.Children.Add($inner) | Out-Null
    $b.Child = $g
    return $b
}

function ConvertTo-MbtGuiHandler {
    <#
        The handler of a control, written as a script block in the function that builds the page. The control raises its event after that function
        has returned, so the block gets a copy of the variables of that function (taken when the control is made, like a closure) and keeps its own
        scope, where the functions and the script variables of the console are. A block that is already a closure is left as it is.
        -CallerScope: how many scopes up from this function the function that wrote the block is (2 when a New-Gui... function of this file calls it, 1 when the builder calls it).
    #>
    param([Parameter(Mandatory)][scriptblock]$Block, [int]$CallerScope = 2)
    if ($Block.Module) { return $Block }
    $skip = @('args', 'input', 'this', 'PSCmdlet', 'MyInvocation', 'PSBoundParameters', 'PSCommandPath', 'PSScriptRoot', 'foreach', 'switch', 'Error', '_', 'ExecutionContext', 'Host', 'StackTrace', 'null', 'true', 'false', '?', '^', '$')
    $locked = [Management.Automation.ScopedItemOptions]::Constant -bor [Management.Automation.ScopedItemOptions]::ReadOnly -bor [Management.Automation.ScopedItemOptions]::AllScope
    $vars = [Collections.Generic.List[psvariable]]::new()
    foreach ($v in @(Get-Variable -Scope $CallerScope -ErrorAction SilentlyContinue)) {
        if ($v.Name -notin $skip -and -not ($v.Options -band $locked)) { $vars.Add([psvariable]::new($v.Name, $v.Value)) }
    }
    $inner = $Block
    return {
        param($sender, $e)
        try { $null = $inner.InvokeWithContext($null, $vars, @($sender, $e)) }
        catch {
            $record = if ($_.Exception.InnerException -is [Management.Automation.IContainsErrorRecord]) { $_.Exception.InnerException.ErrorRecord } else { $_ }
            Write-MbtGuiFault 'a control of the page' $record
            throw
        }
    }.GetNewClosure()
}

function Add-MbtGuiHandler {
    <# Subscribes a script block to an event of a control (Click, Checked, SelectionChanged...). Every handler of the console goes through here or through a New-Gui... function: see ConvertTo-MbtGuiHandler. #>
    param([Parameter(Mandatory)]$Control, [Parameter(Mandatory)][string]$Event, [Parameter(Mandatory)][scriptblock]$Block)
    $handler = ConvertTo-MbtGuiHandler -Block $Block -CallerScope 2
    $null = $Control.('Add_' + $Event).Invoke($handler)
}

function New-GuiButton {
    param(
        [Parameter(Mandatory)][string]$Text, [scriptblock]$OnClick, [switch]$Accent, [switch]$Small, [switch]$Danger, [string]$Icon, [switch]$Disabled, [string]$Name, [double]$MinWidth = 0
    )
    $b = [Windows.Controls.Button]::new()
    if ($Name) { $b.Name = $Name }
    if ($Icon) {
        $sp = [Windows.Controls.StackPanel]::new(); $sp.Orientation = 'Horizontal'
        $ic = New-GuiIcon $Icon 13 $(if ($Accent) { 'TextOnAccentFillColorPrimaryBrush' } else { 'MbtBrandText' })
        $ic.Margin = [Windows.Thickness]::new(0, 1, 7, 0)
        $sp.Children.Add($ic) | Out-Null
        $tx = [Windows.Controls.TextBlock]::new(); $tx.Text = $Text
        $sp.Children.Add($tx) | Out-Null
        $b.Content = $sp
    } else { $b.Content = $Text }
    if ($Small) { $b.Padding = [Windows.Thickness]::new(10, 2, 10, 3); $b.FontSize = 13 }
    if ($Accent) { $b.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'AccentButtonStyle') }
    if ($Danger) { Set-MbtGuiResource $b ([Windows.Controls.Control]::BorderBrushProperty) 'MbtCritical'; Set-MbtGuiResource $b ([Windows.Controls.Control]::ForegroundProperty) 'MbtCriticalInk' }
    if ($MinWidth) { $b.MinWidth = $MinWidth }
    $b.IsEnabled = -not $Disabled
    $b.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    if ($OnClick) { $b.Add_Click((ConvertTo-MbtGuiHandler $OnClick)) }
    return $b
}

function New-GuiLink {
    param([Parameter(Mandatory)][string]$Text, [scriptblock]$OnClick)
    $b = [Windows.Controls.Button]::new()
    $b.Content = $Text
    $b.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtLink')
    if ($OnClick) { $b.Add_Click((ConvertTo-MbtGuiHandler $OnClick)) }
    return $b
}

function New-GuiTextBox {
    param([string]$Text = '', [string]$Placeholder, [switch]$ReadOnly, [scriptblock]$OnChange, [string]$Name, [string]$Automation)
    $t = [Windows.Controls.TextBox]::new()
    $t.Text = $Text
    if ($ReadOnly) { $t.IsReadOnly = $true }
    if ($Name) { $t.Name = $Name }
    if ($Automation) { [Windows.Automation.AutomationProperties]::SetName($t, $Automation) }
    if ($Placeholder) { $t.Tag = $Placeholder; try { $t.SetValue([Windows.Controls.TextBox]::TextProperty, $Text) } catch { } }
    if ($OnChange) { $t.Add_TextChanged((ConvertTo-MbtGuiHandler $OnChange)) }
    return $t
}

function New-GuiPasswordBox {
    <# A box for a password. OnChange gets the box: the caller keeps its SecurePassword, never the text. #>
    param([string]$Automation, [scriptblock]$OnChange)
    $p = [Windows.Controls.PasswordBox]::new()
    if ($Automation) { [Windows.Automation.AutomationProperties]::SetName($p, $Automation) }
    if ($OnChange) { $p.Add_PasswordChanged((ConvertTo-MbtGuiHandler $OnChange)) }
    return $p
}

function New-GuiDatePicker {
    <# A day to pick (no time): Value is the day as yyyy-MM-dd text, empty for none. OnChange is called when the day changes, also when it is cleared. #>
    param([string]$Value = '', [string]$Automation, [scriptblock]$OnChange)
    $d = [Windows.Controls.DatePicker]::new()
    # the day is written in full ("1 April 2026"): a short date means two days in two languages
    $d.SelectedDateFormat = [Windows.Controls.DatePickerFormat]::Long
    # wide enough for the longest day, "Wednesday, September 30, 2026"
    $d.MinWidth = 260
    $parsed = [datetime]::MinValue
    if ($Value -and [datetime]::TryParseExact($Value, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) { $d.SelectedDate = $parsed }
    if ($Automation) { [Windows.Automation.AutomationProperties]::SetName($d, $Automation) }
    if ($OnChange) { $d.Add_SelectedDateChanged((ConvertTo-MbtGuiHandler $OnChange)) }
    return $d
}

function New-GuiRow {
    <# A text box and a button side by side (folder and Browse...). #>
    param([Parameter(Mandatory)][Windows.Controls.TextBox]$Box, [Parameter(Mandatory)][Windows.Controls.Button]$Button)
    $g = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(1, 'Star')
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::Auto
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2)
    $Button.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    [Windows.Controls.Grid]::SetColumn($Button, 1)
    [void]$g.Children.Add($Box); [void]$g.Children.Add($Button)
    return $g
}

function New-GuiOption {
    <# A radio button or a check box with a title and a hint under it. #>
    param([ValidateSet('Radio', 'Check')][string]$Type = 'Radio', [string]$Group, [Parameter(Mandatory)][string]$Title, [string]$Hint, [bool]$Checked = $false, [scriptblock]$OnChange, [switch]$Disabled, [string]$Margin = '0,10,0,0')
    $c = if ($Type -eq 'Radio') { $r = [Windows.Controls.RadioButton]::new(); if ($Group) { $r.GroupName = $Group }; $r } else { [Windows.Controls.CheckBox]::new() }
    $sp = [Windows.Controls.StackPanel]::new()
    $sp.Children.Add((New-GuiText $Title 'Body')) | Out-Null
    if ($Hint) { $h = New-GuiText $Hint 'Hint'; $h.Margin = [Windows.Thickness]::new(0, 1, 0, 0); $sp.Children.Add($h) | Out-Null }
    $c.Content = $sp
    $c.IsChecked = $Checked
    $c.IsEnabled = -not $Disabled
    $c.Margin = ConvertTo-MbtGuiThickness ($Margin)
    $c.VerticalContentAlignment = 'Top'
    $c.Padding = [Windows.Thickness]::new(8, 0, 0, 0)
    if ($OnChange) { $handler = ConvertTo-MbtGuiHandler $OnChange; $c.Add_Checked($handler); if ($Type -eq 'Check') { $c.Add_Unchecked($handler) } }
    return $c
}

function New-GuiMore {
    <# A collapsed "More options" section: a thin rule above, an accent header. #>
    param([Parameter(Mandatory)][string]$Summary, [Parameter(Mandatory)][object[]]$Content, [switch]$Open)
    $e = [Windows.Controls.Expander]::new()
    $e.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtMore')
    $h = [Windows.Controls.TextBlock]::new(); $h.Text = $Summary; $h.FontSize = 13
    Set-MbtGuiResource $h ([Windows.Controls.TextBlock]::ForegroundProperty) 'AccentTextFillColorPrimaryBrush'
    $e.Header = $h
    $e.Content = (New-GuiStack $Content -Margin '0,6,0,0')
    $e.IsExpanded = [bool]$Open
    return $e
}

function New-GuiCard {
    <# A card: title, an information text beside it, a control at the right (a pill), then the content. #>
    param([string]$Title, [string]$Info, $Right, [object[]]$Content = @(), [string]$Margin, [string]$BorderKey)
    $card = [Windows.Controls.Border]::new()
    $card.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtCard')
    if ($Margin) { $card.Margin = ConvertTo-MbtGuiThickness ($Margin) }
    if ($BorderKey) { Set-MbtGuiResource $card ([Windows.Controls.Border]::BorderBrushProperty) $BorderKey }
    $stack = [Windows.Controls.StackPanel]::new()
    if ($Title -or $Info -or $Right) {
        $head = [Windows.Controls.DockPanel]::new()
        $head.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
        if ($Right) { [Windows.Controls.DockPanel]::SetDock($Right, 'Right'); $Right.Margin = [Windows.Thickness]::new(12, 0, 0, 0); [void]$head.Children.Add($Right) }
        $t = New-GuiText $Title 'Title' -NoWrap
        [Windows.Controls.DockPanel]::SetDock($t, 'Left')
        [void]$head.Children.Add($t)
        if ($Info) {
            $i = New-GuiText $Info 'Small'
            $i.Margin = [Windows.Thickness]::new(12, 1, 0, 0); $i.TextTrimming = 'CharacterEllipsis'; $i.TextWrapping = 'NoWrap'
            [void]$head.Children.Add($i)
        }
        [void]$stack.Children.Add($head)
    }
    foreach ($c in @($Content)) { if ($null -ne $c) { [void]$stack.Children.Add($c) } }
    $card.Child = $stack
    return $card
}

function New-GuiFacts {
    <# Label / value pairs: small grey label, normal value. #>
    param([Parameter(Mandatory)][object[]]$Pairs)
    $g = [Windows.Controls.Grid]::new()
    $g.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::Auto
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(1, 'Star')
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2)
    $row = 0
    foreach ($p in $Pairs) {
        $g.RowDefinitions.Add([Windows.Controls.RowDefinition]::new())
        $k = New-GuiText ([string]$p[0]) 'Small'; $k.Margin = [Windows.Thickness]::new(0, 3, 14, 0); $k.VerticalAlignment = 'Top'
        [Windows.Controls.Grid]::SetRow($k, $row)
        $v = if ($p[1] -is [Windows.UIElement]) { $p[1] } else { New-GuiText ([string]$p[1]) 'Body' }
        $v.FontSize = 13
        $v.Margin = [Windows.Thickness]::new(0, 2, 0, 0)
        [Windows.Controls.Grid]::SetRow($v, $row); [Windows.Controls.Grid]::SetColumn($v, 1)
        [void]$g.Children.Add($k); [void]$g.Children.Add($v)
        $row++
    }
    return $g
}

function New-GuiTable {
    <# A table with a thin border: Headers, Rows (cells are strings or elements), Widths ('*' or pixels). Right = column indexes aligned right. #>
    param([Parameter(Mandatory)][string[]]$Headers, [object[]]$Rows = @(), [string[]]$Widths, [int[]]$Right = @())
    $outer = [Windows.Controls.Border]::new()
    $outer.BorderThickness = [Windows.Thickness]::new(1); $outer.CornerRadius = [Windows.CornerRadius]::new(4)
    $outer.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    Set-MbtGuiResource $outer ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'
    $g = [Windows.Controls.Grid]::new()
    for ($c = 0; $c -lt $Headers.Count; $c++) {
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $w = if ($Widths -and $c -lt $Widths.Count) { $Widths[$c] } else { '*' }
        $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } elseif ($w -eq 'Auto') { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new([double]$w) }
        $g.ColumnDefinitions.Add($cd)
    }
    $g.RowDefinitions.Add([Windows.Controls.RowDefinition]::new())
    for ($c = 0; $c -lt $Headers.Count; $c++) {
        $h = New-GuiText $Headers[$c] 'Small'; $h.Margin = [Windows.Thickness]::new(10, 6, 10, 6)
        if ($c -in $Right) { $h.TextAlignment = 'Right' }
        [Windows.Controls.Grid]::SetColumn($h, $c); [void]$g.Children.Add($h)
    }
    $r = 1
    foreach ($row in $Rows) {
        $g.RowDefinitions.Add([Windows.Controls.RowDefinition]::new())
        $rule = [Windows.Controls.Border]::new(); $rule.BorderThickness = [Windows.Thickness]::new(0, 1, 0, 0)
        Set-MbtGuiResource $rule ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'
        [Windows.Controls.Grid]::SetRow($rule, $r); [Windows.Controls.Grid]::SetColumnSpan($rule, $Headers.Count); [void]$g.Children.Add($rule)
        for ($c = 0; $c -lt $Headers.Count; $c++) {
            $cell = if ($c -lt $row.Count) { $row[$c] } else { '' }
            $el = if ($cell -is [Windows.UIElement]) { $cell } else { $x = New-GuiText ([string]$cell) 'Body'; $x.FontSize = 13; $x }
            if ($el -is [Windows.Controls.TextBlock] -and $c -in $Right) { $el.TextAlignment = 'Right' }
            $el.Margin = [Windows.Thickness]::new(10, 6, 10, 6)
            [Windows.Controls.Grid]::SetRow($el, $r); [Windows.Controls.Grid]::SetColumn($el, $c); [void]$g.Children.Add($el)
        }
        $r++
    }
    $outer.Child = $g
    return $outer
}

function New-GuiTile {
    <# A result tile: big number, small label, tone ok / warn / bad / ''. #>
    param([string]$Value, [string]$Label, [ValidateSet('', 'ok', 'warn', 'bad')][string]$Tone = '')
    $b = [Windows.Controls.Border]::new()
    $b.BorderThickness = [Windows.Thickness]::new(1); $b.CornerRadius = [Windows.CornerRadius]::new(8); $b.Padding = [Windows.Thickness]::new(12, 10, 12, 10)
    $b.Margin = [Windows.Thickness]::new(0, 0, 10, 0); $b.MinWidth = 150
    Set-MbtGuiResource $b ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'
    $v = New-GuiText $Value 'Body' -NoWrap; $v.FontSize = 22; $v.FontWeight = [Windows.FontWeights]::SemiBold
    $key = switch ($Tone) { 'ok' { 'MbtSuccessInk' } 'warn' { 'MbtCautionInk' } 'bad' { 'MbtCriticalInk' } default { $null } }
    if ($key) { Set-MbtGuiResource $v ([Windows.Controls.TextBlock]::ForegroundProperty) $key }
    $k = New-GuiText $Label 'Small'
    $b.Child = (New-GuiStack @($v, $k))
    return $b
}

function New-GuiTwoColumns {
    <# The house window: left column (410 px at most), right area. -Fill: the two columns take the height they are given (the page is a fill page, see New-GuiFillPage); the left column scrolls by itself when it is taller. #>
    param([Parameter(Mandatory)]$Left, [Parameter(Mandatory)]$Right, [double]$LeftWidth = 410, [switch]$Fill)
    $g = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new($LeftWidth)
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new(16)
    $c3 = [Windows.Controls.ColumnDefinition]::new(); $c3.Width = [Windows.GridLength]::new(1, 'Star')
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2); $g.ColumnDefinitions.Add($c3)
    if ($Fill) {
        $scroll = [Windows.Controls.ScrollViewer]::new()
        $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
        $scroll.Focusable = $false
        # the font size of the window, set on the scroll viewer so that the buttons and fields in it use it
        $scroll.FontSize = 14
        $scroll.Content = $Left
        $Left = $scroll
        if ($Right -is [Windows.Controls.Border]) { $Right.VerticalAlignment = 'Top' }
    }
    [Windows.Controls.Grid]::SetColumn($Right, 2)
    [void]$g.Children.Add($Left); [void]$g.Children.Add($Right)
    return $g
}

function New-GuiFillPage {
    <# A page that takes the height of the window (a title, then the columns): the console gives it at least the visible height of the page area, so the panes of its columns scroll by themselves and the page does not. #>
    param([string]$Title, [Parameter(Mandatory)]$Columns)
    $g = [Windows.Controls.Grid]::new()
    $g.Tag = 'MbtFill'
    $r1 = [Windows.Controls.RowDefinition]::new(); $r1.Height = [Windows.GridLength]::Auto
    $r2 = [Windows.Controls.RowDefinition]::new(); $r2.Height = [Windows.GridLength]::new(1, 'Star')
    $g.RowDefinitions.Add($r1); $g.RowDefinitions.Add($r2)
    if ($Title) { [void]$g.Children.Add((New-GuiText $Title 'H2')) }
    [Windows.Controls.Grid]::SetRow($Columns, 1)
    [void]$g.Children.Add($Columns)
    return $g
}

function New-GuiGrid {
    <# Equal columns (or the given widths) of elements, 12 px apart. #>
    param([Parameter(Mandatory)][object[]]$Children, [string[]]$Widths)
    $g = [Windows.Controls.Grid]::new()
    $n = $Children.Count
    for ($i = 0; $i -lt $n; $i++) {
        if ($i -gt 0) { $sp = [Windows.Controls.ColumnDefinition]::new(); $sp.Width = [Windows.GridLength]::new(12); $g.ColumnDefinitions.Add($sp) }
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $w = if ($Widths -and $i -lt $Widths.Count) { $Widths[$i] } else { '*' }
        $cd.Width = if ($w -match '^\d+(\.\d+)?\*$') { [Windows.GridLength]::new([double]$w.TrimEnd('*'), 'Star') } elseif ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new([double]$w) }
        $g.ColumnDefinitions.Add($cd)
        $el = $Children[$i]
        [Windows.Controls.Grid]::SetColumn($el, $i * 2)
        [void]$g.Children.Add($el)
    }
    return $g
}

function New-GuiProgressBar {
    <# A thin bar (4 px) or the big one (8 px). Tone: run (accent), ok, warn. Fraction 0..1. #>
    param([double]$Fraction = 0, [ValidateSet('run', 'ok', 'warn')][string]$Tone = 'run', [double]$Height = 4)
    $track = [Windows.Controls.Border]::new()
    $track.Height = $Height; $track.CornerRadius = [Windows.CornerRadius]::new($Height / 2)
    Set-MbtGuiResource $track ([Windows.Controls.Border]::BackgroundProperty) 'DividerStrokeColorDefaultBrush'
    $g = [Windows.Controls.Grid]::new()
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new([math]::Max(0.0001, [math]::Min(1.0, $Fraction)), 'Star')
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::new([math]::Max(0.0001, 1.0 - [math]::Min(1.0, $Fraction)), 'Star')
    $g.ColumnDefinitions.Add($c1); $g.ColumnDefinitions.Add($c2)
    $fill = [Windows.Controls.Border]::new(); $fill.CornerRadius = [Windows.CornerRadius]::new($Height / 2)
    $key = switch ($Tone) { 'ok' { 'MbtSuccess' } 'warn' { 'MbtCaution' } default { 'AccentFillColorDefaultBrush' } }
    Set-MbtGuiResource $fill ([Windows.Controls.Border]::BackgroundProperty) $key
    if ($Fraction -le 0) { $fill.Visibility = 'Hidden' }
    [void]$g.Children.Add($fill)
    $track.Child = $g
    return $track
}

#endregion

#region Pickers -----------------------------------------------------------------------------

function Set-MbtGuiClipboard {
    <# Puts a text on the clipboard. Another program may hold the clipboard for a moment: that is not an error of the console, the button then does not say "Copied". #>
    param([string]$Text)
    try { [Windows.Clipboard]::SetText($Text); return $true } catch { Write-Verbose "clipboard: $($_.Exception.Message)"; return $false }
}

function Select-MbtGuiFile {
    param([string]$Title, [string]$Filter = 'All files (*.*)|*.*', [string]$InitialPath, [switch]$Save)
    $d = if ($Save) { [Microsoft.Win32.SaveFileDialog]::new() } else { [Microsoft.Win32.OpenFileDialog]::new() }
    $d.Title = $Title; $d.Filter = $Filter
    if ($InitialPath -and (Test-Path -LiteralPath (Split-Path $InitialPath -Parent -ErrorAction SilentlyContinue) -ErrorAction SilentlyContinue)) { $d.InitialDirectory = Split-Path $InitialPath -Parent }
    if ($d.ShowDialog($script:Gui.Window)) { return $d.FileName }
    return $null
}

function Select-MbtGuiFolder {
    param([string]$Title, [string]$InitialPath)
    $d = [Microsoft.Win32.OpenFolderDialog]::new()
    $d.Title = $Title
    if ($InitialPath -and (Test-Path -LiteralPath $InitialPath)) { $d.InitialDirectory = $InitialPath }
    if ($d.ShowDialog($script:Gui.Window)) { return $d.FolderName }
    return $null
}

#endregion

#region Background worker --------------------------------------------------------------------

function New-MbtGuiWorker {
    <# One runspace that runs the engine calls one after the other (the sign-in session lives in it). #>
    param([string]$ModulePath)
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'MTA'
    $rs.Open()
    $w = [pscustomobject]@{ Runspace = $rs; Queue = [Collections.Generic.Queue[object]]::new(); Current = $null; ModulePath = $ModulePath; Ready = $false; Inline = $false }
    return $w
}

function Start-MbtGuiWork {
    <#
        Queues a script block on the worker. OnDone gets the result array, OnError the error text; both run on the UI thread (Step-MbtGuiWork, a
        100 ms timer). With a worker that is Inline (the fake engine of the tests and of the documentation scenarios) the script runs at once.
    #>
    param([Parameter(Mandatory)]$Worker, [Parameter(Mandatory)][scriptblock]$Script, [object[]]$Arguments = @(), [scriptblock]$OnDone, [scriptblock]$OnError)
    $job = [pscustomobject]@{ Script = $Script; Arguments = $Arguments; OnDone = $OnDone; OnError = $OnError; Shell = $null; Handle = $null }
    if ($Worker.Inline) {
        # as in the runspace of the worker: the text of the block is parsed again (it keeps none of the variables of the function that wrote it) and runs under StrictMode Latest
        $block = [scriptblock]::Create($Script.ToString())
        try { $result = @(& { Set-StrictMode -Version Latest; $ErrorActionPreference = 'Stop'; & $block @Arguments }) } catch { if ($OnError) { & $OnError $_.Exception.Message }; return }
        if ($OnDone) { & $OnDone $result }
        return
    }
    $Worker.Queue.Enqueue($job)
    Step-MbtGuiWork $Worker
}

function Write-MbtGuiFault {
    <# A step of the console that failed after an engine call: written to the log (with where it failed), so that a page that stops changing can be explained. #>
    param([string]$Where, $Record)
    Write-Verbose "${Where}: $Record"
    try {
        $work = if ($script:Gui -and $script:Gui.S -and $script:Gui.S.WorkFolder) { [string]$script:Gui.S.WorkFolder } else { $null }
        if (-not $work) { return }
        $dir = Join-Path $work 'logs'
        $null = [IO.Directory]::CreateDirectory($dir)
        $trace = (@([string]$Record.ScriptStackTrace -split "`r?`n" | Where-Object { $_ } | Select-Object -First 6) -join ' < ')
        $line = '{0} [{1,-6}] console: {2} failed: {3} | at {4}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), 'FAIL', $Where, ($Record -replace '[\r\n]+', ' '), $trace
        [IO.File]::AppendAllText((Join-Path $dir ('MailboxTransfer_{0}.log' -f (Get-Date).ToString('yyyyMMdd'))), $line + "`r`n", [Text.UTF8Encoding]::new($false))
    } catch { Write-Verbose "log: $_" }
}

function Step-MbtGuiWork {
    param([Parameter(Mandatory)]$Worker)
    if ($Worker.Inline) { return }
    $cur = $Worker.Current
    if ($cur -and $cur.Handle.IsCompleted) {
        $Worker.Current = $null
        $err = $null; $result = @()
        try {
            $result = @($cur.Shell.EndInvoke($cur.Handle))
            # HadErrors is also true for an error that the script handled: only an error that was written counts
            if ($cur.Shell.Streams.Error.Count) { $err = $cur.Shell.Streams.Error[0].ToString() }
        } catch { $err = $_.Exception.Message }
        $cur.Shell.Dispose()
        if ($err) { if ($cur.OnError) { try { & $cur.OnError $err } catch { Write-MbtGuiFault 'OnError' $_ } } }
        elseif ($cur.OnDone) { try { & $cur.OnDone $result } catch { Write-MbtGuiFault 'OnDone' $_ } }
    }
    if (-not $Worker.Current -and $Worker.Queue.Count -gt 0) {
        $job = $Worker.Queue.Dequeue()
        $ps = [powershell]::Create()
        $ps.Runspace = $Worker.Runspace
        $prefix = ''
        if (-not $Worker.Ready -and $Worker.ModulePath) {
            $prefix = "Set-StrictMode -Version Latest; `$ErrorActionPreference = 'Stop'; Import-Module -Name '$($Worker.ModulePath.Replace("'", "''"))' -Force; Initialize-MbtEngine`n"
            $Worker.Ready = $true
        }
        if ($prefix) { [void]$ps.AddScript($prefix, $true).AddStatement() }
        [void]$ps.AddScript($job.Script.ToString(), $true)
        foreach ($a in $job.Arguments) { [void]$ps.AddArgument($a) }
        $job.Shell = $ps
        $job.Handle = $ps.BeginInvoke()
        $Worker.Current = $job
    }
}

function Stop-MbtGuiWorker {
    param($Worker)
    if (-not $Worker -or $Worker.Inline) { return }
    try { if ($Worker.Current) { $Worker.Current.Shell.Stop() } } catch { Write-Verbose "stop: $_" }
    try { $Worker.Runspace.Dispose() } catch { Write-Verbose "dispose: $_" }
}

#endregion

# The words of the console, in plain language: a fold "What do these words mean?" on the pages where they first matter.
$script:MbtGuiTerms = [ordered]@{
    'Export store'       = 'A folder on this PC where the tool keeps what it read from a mailbox, item by item, with a check of each one. It lets a long job stop and continue, and it can be put into a mailbox later. Not a PST: the console opens it like one.'
    'PST file'           = 'The file Outlook uses for archives (Outlook data file, .pst). It holds folders and messages; it can be opened in Outlook or imported into a mailbox.'
    'EML file'           = 'One message saved as a file (.eml), as most mail programs can write it. A folder of .eml files becomes a folder of the mailbox.'
    'Primary mailbox'    = 'The mailbox itself: what the user sees in Outlook every day.'
    'Archive'            = 'A second mailbox of the same user, for old mail (In-Place archive, Online archive). Outlook shows it under the mailbox. It exists only when it was turned on.'
    'Exchange Online'    = 'The mailboxes of Microsoft 365, in the cloud.'
    'Exchange Server'    = 'Exchange installed in your own servers (on-premises). The tool reaches it through Exchange Web Services (EWS), with a Windows account.'
    'Sign-in as you'     = 'Delegated sign-in: the tool acts as you, with your Microsoft 365 account. It reads what you may read and writes only into the mailbox of the account that signs in.'
    'Application sign-in'= 'The tool acts as an application with a certificate, set up once by an administrator. It can work on the mailboxes the administrator allowed, without anyone signing in.'
    'Impersonation'      = 'An Exchange right (ApplicationImpersonation): a service account may act as the mailboxes of a scope an administrator chose. The usual way for a tool to fill mailboxes of an Exchange Server.'
    'Full Access'        = 'An Exchange right on one mailbox: the account may open it as if it were its own.'
    'Recoverable Items'  = 'The hidden folders where deleted mail waits before it is gone for good. Only read when you ask for it.'
}

function New-MbtGuiTerms {
    <# The fold that explains some words of the console. -Terms: the keys of $script:MbtGuiTerms to show, in that order. #>
    param([Parameter(Mandatory)][string[]]$Terms, [string]$Summary = 'What do these words mean?')
    $lines = foreach ($t in $Terms) { if ($script:MbtGuiTerms.Contains($t)) { $x = New-GuiText ("**$t.** " + $script:MbtGuiTerms[$t]) 'Hint'; $x.Margin = [Windows.Thickness]::new(0, 0, 0, 6); $x } }
    return (New-GuiMore -Summary $Summary -Content @($lines))
}

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA2ahN+G3rdHdZ5
# Mvxei43BE3YffF88+12sUJm1dWGNM6CCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCBd4qZqghxY
# DpUxnLW0c48H6EStZzj/H7TrkpRV4V7NsjANBgkqhkiG9w0BAQEFAASCAgA/58Dy
# Kn/3E+99ifn5hy/K3Tul/8z+NxV4Hspuexx8Cw2z5+HVGny1iCipqTnGBI2astNM
# FLEaoFcZrLhoxBgok3Kegxe4InpDKwEebApyxkhddxmPdZJrhtTUyAskgVhItkkp
# Y5EjJ07bS5Ib3kY6YiMtQeD85gEEZSyM7OvyXHBkaStpdJ7QH+N00r2PlDuESRCS
# li0r87OTTqTbFJPd3182ic1GIA5kDFWFLN4KqE8E88MTfs59IBOfcoTCOxpX/9k+
# CUyHkHlf2o4DM/sIc6AMTKOedW2K0IWdNfHE3TiNMAm6haF2P5p6bLtQLJr/zSOP
# B8BsA7jZ3Rsa29JGDX6sYjd9FflcQZK9+B+iWsM/E/Er/hKLnj7czm58fEfwtUnB
# DRX2fHpGvJ6QDuRJbd/CCakNd9J+RFBqONw7vEqa1+drfIvpWLNPjViLbnj+OPfz
# zcfDD2YccxqRgiL7IfCMdrqTJz7kiFVWmuWhDDBviUUVsEr6Fh/JauevOwSV9ZAS
# LJUEB21vdYHGXy3w+hDqDwkESdCM7GAeXXNqzB848lEfWEXPpjlo1yAH83batXjY
# VtrFhqROlZopvKrfqqyg49wtsiLnumeHHPOY445wr6YlH/yeUuJ3seuOIgro3ffh
# s77FqrzmH5QnIgTXWyAZ0qwF+pK1Fp5NNusWgaGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgUs6pIdg/EJ1qzMN8C4PjLhm9I0ADfWMQ1PdGD4ae2zMCCHos+HoQkNx7
# GA8yMDI2MTIzMDE5NDczNlowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjMwMTk0NzM2WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgdf9NaNmoubynMMyX9vMRbZ4UkgAR
# AbmTyNdvNoFTFT0wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQDQZkIaUazG
# xvhnM/EiYpwM7S1tiRX99aFU6mbX7fBLMAIgKGCkv3KHRsyf5eZvvNANilX1XsVK
# qRHVKdq++iXTvkw=
# SIG # End signature block
