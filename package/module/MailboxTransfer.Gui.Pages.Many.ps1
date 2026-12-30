#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - Many mailboxes (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    The export or the import of a list of mailboxes: the list (a CSV file, checked line by line as soon as it is given or saved), where the mailboxes are and where the items go, the checks, the run and
    its end. The console starts one command of Invoke-MailboxTransfer.ps1 (-MailboxCsv, or -ResumeBatch to continue), which runs each mailbox as a job of its own; the pages read the files of the batch
    and of its jobs (Get-MbtBatchProgress) and show each line. A batch started from the command line is continued and followed the same way.

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

#region What is asked ---------------------------------------------------------------------------------------------

function Get-MbtGuiManyMode {
    <# The mode of the command line for what the first page asks. #>
    $s = $script:Gui.S
    if ($s.MnWhat -eq 'export') { return 'Export' }
    switch ($s.MnSrc) { 'store' { return 'Import' } 'eml' { return 'ImportEml' } default { return 'ImportPst' } }
}

function Get-MbtGuiFileStamp {
    <# The time a file was last written, as a number; 0 when it is not there. #>
    param([string]$Path)
    try { if ([IO.File]::Exists($Path)) { return [IO.File]::GetLastWriteTimeUtc($Path).Ticks } } catch { Write-Verbose "stamp: $_" }
    return 0L
}

function Get-MbtGuiManyRequest {
    <# What the engine needs to read the list. Without -Full only the list itself is checked: the sign-in and the options come on the next pages. #>
    param([switch]$Full)
    $s = $script:Gui.S
    $export = $s.MnWhat -eq 'export'
    $merge = $Full -and $s.MnTgtMode -ne 'new'
    return @{
        Path = [string]$s.MnCsv; Mode = (Get-MbtGuiManyMode); WorkFolder = [string]$s.WorkFolder; Measure = [bool]$Full
        Location = $(if ($export) { $s.MnFromLoc } else { $s.MnLoc })
        TargetRoot = $(if ($merge) { '' } else { [string]$s.MnTgtName }); Merge = [bool]$merge
        OnPremises = ($s.MnPlace -eq 'onprem'); SignedInUser = $(if ($Full -and $s.MnPlace -ne 'onprem' -and $s.AuthMode -ne 'app') { [string]$s.Mailbox } else { '' })
        Output = $(if ($Full -and $export -and $s.MnDest -eq 'pst') { [string]$s.MnOut } else { '' })
    }
}

function Get-MbtGuiManyKey {
    <# What the checks of Verify were done for: a change of the list or of a choice does them again. #>
    $s = $script:Gui.S
    return (@($s.MnWhat, $s.MnSrc, $s.MnCsv, (Get-MbtGuiFileStamp $s.MnCsv), $s.MnFromLoc, $s.MnLoc, $s.MnTgtMode, $s.MnTgtName, $s.MnPlace, $s.MnServer, $s.MnAccess, $s.AuthMode, $s.Mailbox, $s.MnDest, $s.MnOut) -join '|')
}

function Read-MbtGuiManyList {
    <# Reads the list in the background and checks every line. An answer that comes after the list or a choice changed is left out. #>
    param([switch]$Full)
    $g = $script:Gui; $s = $g.S
    if (-not $s.MnCsv) { $s.MnList = $null; $s.MnReading = $false; return }
    $ticket = [guid]::NewGuid().ToString(); $s.MnTicket = $ticket; $s.MnReading = $true
    if ($Full) { $s.MnKey = Get-MbtGuiManyKey }
    $take = {
        param($list)
        if ($s.MnTicket -ne $ticket) { return }
        $s.MnReading = $false; $s.MnList = $list
        $g.MnBook.Load([MailboxTransferGui.LineRow[]]@($list.Rows))
        if ((Get-MbtGuiScreen) -in 'mnFrom', 'mnPlan') { Show-MbtGuiPage }
    }.GetNewClosure()
    $fail = {
        param($message)
        & $take ([pscustomobject]@{ Rows = @(); General = @([string]$message); Lines = 0; Wrong = 0; Mailboxes = 0; First = ''; Bytes = 0L; Largest = 0L; BytesKnown = $false; Stamp = (Get-MbtGuiFileStamp $s.MnCsv) })
    }.GetNewClosure()
    $null = & $g.Engine.ReadList (Get-MbtGuiManyRequest -Full:$Full) $take $fail
}

function Start-MbtGuiManyWatch {
    <# While the page of the list is open, a list saved again (in Excel) is read again. #>
    $g = $script:Gui
    if ($g.MnWatching) { return }
    $g.MnWatching = $true
    $g.Pollers.Add({
            $g = $script:Gui; $s = $g.S
            if ((Get-MbtGuiScreen) -ne 'mnFrom') { $g.MnWatching = $false; return $true }
            if ($g.Tick % 10 -or $s.MnReading -or -not $s.MnList) { return $false }
            $now = Get-MbtGuiFileStamp $s.MnCsv
            if ($now -and $now -ne $s.MnList.Stamp) { $null = Read-MbtGuiManyList }
            return $false
        })
}

function Set-MbtGuiManyList {
    <# Another list, or another meaning of the same list: it is read at once. #>
    param([string]$Path)
    $s = $script:Gui.S
    $s.MnCsv = $Path; $s.MnList = $null
    Read-MbtGuiManyList
    Show-MbtGuiPage
}

function Test-MbtGuiManyListReady {
    <# The list was read, holds something, and every line can be used. #>
    $s = $script:Gui.S; $list = $s.MnList
    return [bool]($list -and -not $s.MnReading -and $list.Lines -gt 0 -and $list.Wrong -eq 0 -and -not @($list.General).Count)
}

function Get-MbtGuiManyWord {
    <# So many mailboxes (an export), imports or copies, as the lines of the list are called. #>
    param([double]$Count)
    switch ($script:Gui.S.MnWhat) {
        'export' { return (Format-MbtGuiQuantity $Count 'mailbox' 'mailboxes') }
        'copy' { return (Format-MbtGuiQuantity $Count 'copy' 'copies') }
        default { return (Format-MbtGuiQuantity $Count 'import') }
    }
}

#endregion

#region Making a list ---------------------------------------------------------------------------------------------

function New-MbtGuiManyList {
    <# Kind empty: the names of the columns, to fill in with Excel, which opens it. Kind addresses: one line for each address typed. Kind folder: one line for each folder of PST files. #>
    param([Parameter(Mandatory)][ValidateSet('empty', 'addresses', 'folder')][string]$Kind, [string[]]$Address = @(), [string]$Folder, [string]$Domain)
    $g = $script:Gui; $s = $g.S
    $path = [IO.Path]::Combine($s.WorkFolder, 'lists', ('{0}-{1}.csv' -f $s.MnWhat, (Get-Date).ToString('yyyyMMdd-HHmmss')))
    $request = @{ Kind = $Kind; Mode = (Get-MbtGuiManyMode); Path = $path; Address = $Address; Folder = $Folder; Domain = $Domain }
    $done = {
        param($made)
        if ($Kind -eq 'empty' -and $g.Engine.Name -ne 'Fake') { Start-Process -FilePath $made.Path }
        Set-MbtGuiManyList $made.Path
        $unread = @($made.Unread)
        if ($unread.Count) { Show-MbtGuiDialog -Title 'Some folders could not be read' -Body ("Windows refused to open these folders, so their PST files are not in the list:`n" + (@($unread | Select-Object -First 8) -join "`n") + $(if ($unread.Count -gt 8) { "`nand $($unread.Count - 8) more" })) -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    }.GetNewClosure()
    $fail = { param($message) Show-MbtGuiDialog -Title 'The list could not be made' -Body ([string]$message) -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    & $g.Engine.MakeList $request $done $fail
}

function Show-MbtGuiManyAddresses {
    <# The addresses typed or pasted: the console writes the list. #>
    $box = [Windows.Controls.TextBox]::new()
    $box.AcceptsReturn = $true; $box.TextWrapping = 'NoWrap'; $box.Height = 220; $box.VerticalScrollBarVisibility = 'Auto'; $box.VerticalContentAlignment = 'Top'
    [Windows.Automation.AutomationProperties]::SetName($box, 'Addresses of the mailboxes')
    $script:Gui.MnAddressBox = $box
    $body = New-GuiStack @((New-GuiText 'One address on each line. You can also paste a column of Excel, or addresses separated by commas or semicolons.' 'Body'), (New-GuiStack @($box) -Margin '0,10,0,0'))
    Show-MbtGuiDialog -Title 'Type or paste the addresses' -Body $body -Buttons @(
        @{ Text = 'Cancel' }
        @{ Text = 'Make the list'; Accent = $true; Action = {
                $found = @(([string]$script:Gui.MnAddressBox.Text) -split '[\s,;<>"]+' | Where-Object { $_ -match '@' } | Select-Object -Unique)
                if ($found.Count) { New-MbtGuiManyList -Kind addresses -Address $found }
            } })
    [void]$box.Focus()
}

function Show-MbtGuiManyFolder {
    <# The folder that holds the PST files of everybody: the console writes the list from the names. #>
    $s = $script:Gui.S
    $row = New-MbtGuiBrowseFolderRow -Value $s.MnFolder -Kind Folder -Title 'Folder that holds the PST files' -Automation 'Folder that holds the PST files' -OnChange { param($v) $script:Gui.S.MnFolder = [string]$v }
    $domain = New-GuiTextBox -Text $s.MnDomain -Automation 'Domain' -OnChange { param($x, $e) $script:Gui.S.MnDomain = $x.Text.Trim() }
    $body = New-GuiStack @(
        (New-GuiText 'The folder holds **one subfolder for each person**, or one PST file for each person. The names say whose they are.' 'Body')
        (New-GuiText 'Folder' 'Label'), $row
        (New-GuiText 'Domain to add to the names (optional)' 'Label'), $domain
        (New-GuiText 'A name that is an address, alex@contoso.com, is used as it is. With contoso.com here, the name alex gives alex@contoso.com. You fill in the lines whose mailbox is not known.' 'Hint'))
    Show-MbtGuiDialog -Title 'Make the list from a folder' -Body $body -Buttons @(
        @{ Text = 'Cancel' }
        @{ Text = 'Make the list'; Accent = $true; Action = { $s = $script:Gui.S; if ($s.MnFolder) { New-MbtGuiManyList -Kind folder -Folder $s.MnFolder -Domain $s.MnDomain } } })
}

#endregion

#region The lines on screen ---------------------------------------------------------------------------------------

function New-MbtGuiLineCard {
    <# The lines of the list in a card that takes the height it is given: the title, what the caller puts above the lines, the filters, the lines (only the ones on screen are drawn) and the details of the one that is chosen. #>
    param([Parameter(Mandatory)][string]$Title, [string]$Info, $Right, [object[]]$Above = @(), [Parameter(Mandatory)]$Book, [string]$StateTitle = 'State', [switch]$Filters, [scriptblock]$OnSelect)
    $card = [Windows.Controls.Border]::new()
    $card.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtCard')
    $grid = [Windows.Controls.Grid]::new()
    foreach ($h in 'Auto', 'Auto', 'Auto', '*', 'Auto') { $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = if ($h -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }; $grid.RowDefinitions.Add($rd) }
    $head = [Windows.Controls.DockPanel]::new(); $head.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    if ($Right) { [Windows.Controls.DockPanel]::SetDock($Right, 'Right'); [void]$head.Children.Add($Right) }
    [void]$head.Children.Add((New-GuiText $Title 'Title' -NoWrap))
    $about = New-GuiText $Info 'Small' -NoWrap; $about.TextTrimming = 'CharacterEllipsis'; $about.Margin = [Windows.Thickness]::new(12, 1, 12, 0); [void]$head.Children.Add($about)
    $top = New-GuiStack $Above -Margin '0,0,0,8'
    if ($Filters) { [void]$top.Children.Add((New-MbtGuiLineFilters -Book $Book)) }
    $names = [Windows.Controls.Grid]::new(); $names.Margin = [Windows.Thickness]::new(14, 0, 13, 2)
    foreach ($w in 26, '*', 90, 190) { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new($w) }; $names.ColumnDefinitions.Add($cd) }
    $c = 1
    foreach ($t in 'Mailbox', 'Place', $StateTitle) { $n = New-GuiText $t 'Small' -NoWrap; if ($c -gt 1) { $n.Margin = [Windows.Thickness]::new(8, 0, 0, 0) }; [Windows.Controls.Grid]::SetColumn($n, $c); [void]$names.Children.Add($n); $c++ }
    $list = [Windows.Controls.ListBox]::new()
    $list.BorderThickness = [Windows.Thickness]::new(0); $list.FontSize = 13; $list.MinHeight = 120; $list.HorizontalContentAlignment = 'Stretch'
    $list.Background = [Windows.Media.Brushes]::Transparent
    [Windows.Controls.ScrollViewer]::SetHorizontalScrollBarVisibility($list, 'Disabled')
    [Windows.Controls.VirtualizingPanel]::SetIsVirtualizing($list, $true)
    [Windows.Controls.VirtualizingPanel]::SetVirtualizationMode($list, 'Recycling')
    $list.SetResourceReference([Windows.Controls.ItemsControl]::ItemTemplateProperty, 'MbtLineTemplate')
    [Windows.Automation.AutomationProperties]::SetName($list, 'Lines of the list')
    # thinner rows than the ones of the theme: a list is long
    $item = [Windows.Style]::new([Windows.Controls.ListBoxItem], $script:Gui.Window.TryFindResource([Windows.Controls.ListBoxItem]))
    $item.Setters.Add([Windows.Setter]::new([Windows.Controls.Control]::PaddingProperty, [Windows.Thickness]::new(12, 2, 12, 2)))
    $item.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::MarginProperty, [Windows.Thickness]::new(0, 0, 0, 2)))
    $list.ItemContainerStyle = $item
    $list.ItemsSource = $Book.Shown
    $row = 0
    foreach ($part in $head, $top, $names, $list) { [Windows.Controls.Grid]::SetRow($part, $row); [void]$grid.Children.Add($part); $row++ }
    if ($OnSelect) {
        $details = [Windows.Controls.ContentControl]::new(); $details.IsTabStop = $false
        [Windows.Controls.Grid]::SetRow($details, $row); [void]$grid.Children.Add($details)
        Add-MbtGuiHandler $list 'SelectionChanged' { param($sender, $e) $details.Content = $(if ($sender.SelectedItem) { & $OnSelect $sender.SelectedItem } else { $null }) }
    }
    $card.Child = $grid
    return $card
}

function New-MbtGuiLineFilters {
    <# All, Working, To look at, Complete, Waiting, each with its number: the numbers follow the jobs (Update-MbtGuiLineFilters). #>
    param([Parameter(Mandatory)]$Book)
    $g = $script:Gui
    $bar = [Windows.Controls.StackPanel]::new(); $bar.Orientation = 'Horizontal'
    $g.MnFilters = [ordered]@{}
    foreach ($pair in @(@('all', 'All'), @('working', 'Working'), @('look', 'To look at'), @('complete', 'Complete'), @('waiting', 'Waiting'))) {
        $b = [Windows.Controls.RadioButton]::new(); $b.GroupName = 'MnFilter'; $b.Tag = $pair[0]
        $b.SetResourceReference([Windows.FrameworkElement]::StyleProperty, 'MbtSeg')
        $b.IsChecked = ($Book.Filter -eq $pair[0])
        Add-MbtGuiHandler $b 'Checked' { param($sender, $e) $Book.Filter = [string]$sender.Tag }
        $g.MnFilters[$pair[0]] = @{ Button = $b; Text = $pair[1] }
        [void]$bar.Children.Add($b)
    }
    Update-MbtGuiLineFilters -Book $Book
    return $bar
}

function Update-MbtGuiLineFilters {
    <# The number of each filter. #>
    param([Parameter(Mandatory)]$Book)
    foreach ($f in $script:Gui.MnFilters.Values) { $f.Button.Content = "$($f.Text)  $(Format-MbtGuiCount $Book.Count([string]$f.Button.Tag))" }
}

function New-MbtGuiLineDetails {
    <# The line that is chosen, in full, with the report of its job. #>
    param([Parameter(Mandatory)]$Line)
    $s = $script:Gui.S
    $items = [Collections.Generic.List[object]]::new()
    $items.Add((New-GuiText "**$($Line.Name)** ($($Line.Place)) $([char]0x00B7) $($Line.Detail)" 'Small'))
    if ($Line.Message) { $m = New-GuiText $Line.Message 'Body' -Margin '0,4,0,0'; $m.FontSize = 13; $items.Add($m) }
    if ($Line.Job) {
        $entry = [pscustomobject]@{ Folder = [IO.Path]::Combine($s.WorkFolder, 'jobs', $Line.Job) }
        $b = New-GuiButton -Text 'Open the report of this mailbox' -Small -Icon doc -OnClick { Open-MbtGuiJobReport $entry }
        $b.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $b.HorizontalAlignment = 'Left'; $items.Add($b)
    }
    $frame = [Windows.Controls.Border]::new(); $frame.Padding = [Windows.Thickness]::new(0, 10, 0, 0); $frame.Margin = [Windows.Thickness]::new(0, 6, 0, 0); $frame.BorderThickness = [Windows.Thickness]::new(0, 1, 0, 0)
    Set-MbtGuiResource $frame ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'
    $frame.Child = New-GuiStack $items.ToArray()
    return $frame
}

#endregion

#region From: the list --------------------------------------------------------------------------------------------

function New-MbtGuiManyExample {
    <# What the file looks like, for somebody who never made one. #>
    $s = $script:Gui.S
    $names = 'Mailbox', 'Source', 'Location'
    $rows = if ($s.MnWhat -eq 'export') { $names = 'UserPrincipalName', 'Location'; @(@('alex@contoso.com', 'Primary'), @('megan@contoso.com', 'Both')) }
    else {
        switch ($s.MnSrc) {
            'store' { @(@('alex@contoso.com', 'D:\stores\alex', 'Primary'), @('megan@contoso.com', 'D:\stores\megan', 'Archive')) }
            'eml' { @(@('alex@contoso.com', 'D:\eml\alex', 'Primary'), @('megan@contoso.com', 'D:\eml\megan', 'Archive')) }
            default { @(@('alex@contoso.com', 'D:\pst\alex', 'Archive'), @('megan@contoso.com', 'D:\pst\megan.pst', 'Archive')) }
        }
    }
    $intro = New-GuiText 'Give the list, or make one with the buttons on the left. **It looks like this:** the first line names the columns, then one line for each mailbox.' 'Body'
    $more = if ($s.MnWhat -eq 'export') { 'Location is Primary, Archive or Both. It can stay empty: the next page says what is used then.' } else { 'Location is Primary or Archive. It can stay empty: the next page says what is used then. The same mailbox can be on several lines.' }
    return (New-GuiStack @($intro, (New-GuiTable -Headers $names -Rows $rows), (New-GuiText $more 'Hint')))
}

function New-MbtGuiManyListCard {
    <# The right side of the page: an example, or every line of the list with what must be corrected first. #>
    $g = $script:Gui; $s = $g.S; $list = $s.MnList
    $title = 'What the list holds'
    if ($s.MnReading) { return (New-GuiCard -Title $title -Content @((New-GuiMessage -Kind info -Icon clock -Text 'Reading the list and checking every line...'))) }
    if (-not $list) { return (New-GuiCard -Title $title -Content @((New-MbtGuiManyExample))) }
    $file = [IO.Path]::GetFileName($s.MnCsv)
    $above = @(foreach ($p in @($list.General)) { New-GuiMessage -Kind warn -Icon warn -Text ([string]$p) })
    if (-not $list.Lines -and -not $list.Wrong) { return (New-GuiCard -Title $title -Info $file -Content ($above + @((New-GuiStack @((New-MbtGuiManyExample)) -Margin '0,14,0,0')))) }
    $pills = [Windows.Controls.StackPanel]::new(); $pills.Orientation = 'Horizontal'
    if ($list.Lines) { $p = New-GuiPill "$(Format-MbtGuiQuantity $list.Lines 'line') ready" 'ok'; $p.Margin = [Windows.Thickness]::new(0, 0, 8, 0); [void]$pills.Children.Add($p) }
    if ($list.Wrong) {
        [void]$pills.Children.Add((New-GuiPill "$(Format-MbtGuiQuantity $list.Wrong 'line') to correct" 'bad'))
        $above += New-GuiMessage -Kind warn -Icon warn -Text '**The lines to correct are first.** Open the list, correct them, save it: this page follows. Nothing starts with a wrong line.'
    }
    return (New-MbtGuiLineCard -Title $title -Info $file -Right $pills -Above $above -Book $g.MnBook -StateTitle $(if ($s.MnWhat -eq 'export') { '' } else { 'Folder' }))
}

function Build-MbtGuiManyFromPage {
    $g = $script:Gui; $s = $g.S
    $export = $s.MnWhat -eq 'export'
    $choose = { param([string]$key, [string]$value) if ($s[$key] -ne $value) { $s[$key] = $value; Set-MbtGuiManyList $s.MnCsv } }.GetNewClosure()
    $what = [Collections.Generic.List[object]]::new()
    $what.Add((New-GuiOption -Type Radio -Group mnwhat -Title 'Import into these mailboxes' -Hint 'Each line says which mailbox receives what. Items are added, nothing is deleted.' -Checked (-not $export) -Margin '0' -OnChange { & $choose 'MnWhat' 'import' }))
    $what.Add((New-GuiOption -Type Radio -Group mnwhat -Title 'Export these mailboxes' -Hint 'Each mailbox is saved on this computer. Nothing is changed in the mailboxes.' -Checked $export -OnChange { & $choose 'MnWhat' 'export' }))
    if (-not $export) {
        $what.Add((New-GuiText 'What the lines import' 'Label'))
        $what.Add((New-GuiOption -Type Radio -Group mnsrc -Title 'PST files' -Hint 'A .pst file, or a folder that holds the .pst files of one person.' -Checked ($s.MnSrc -eq 'pst') -Margin '0' -OnChange { & $choose 'MnSrc' 'pst' }))
        $what.Add((New-GuiOption -Type Radio -Group mnsrc -Title 'Export stores' -Hint 'The folders made by an export of this tool.' -Checked ($s.MnSrc -eq 'store') -OnChange { & $choose 'MnSrc' 'store' }))
        $what.Add((New-GuiOption -Type Radio -Group mnsrc -Title 'EML files' -Hint 'Folders of .eml files.' -Checked ($s.MnSrc -eq 'eml') -OnChange { & $choose 'MnSrc' 'eml' }))
    }
    $bar = [Windows.Controls.WrapPanel]::new(); $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    if ($s.MnCsv) { [void]$bar.Children.Add((New-GuiButton -Text 'Open the list' -Small -Icon open -OnClick { if ((Test-Path -LiteralPath $s.MnCsv) -and $g.Engine.Name -ne 'Fake') { Start-Process -FilePath $s.MnCsv } })) }
    if ($export) { [void]$bar.Children.Add((New-GuiButton -Text 'Type the addresses...' -Small -Icon people -OnClick { Show-MbtGuiManyAddresses })) }
    elseif ($s.MnSrc -eq 'pst') { [void]$bar.Children.Add((New-GuiButton -Text 'Make it from a folder...' -Small -Icon folder -OnClick { Show-MbtGuiManyFolder })) }
    [void]$bar.Children.Add((New-GuiButton -Text 'New list to fill in' -Small -Icon doc -OnClick { New-MbtGuiManyList -Kind empty }))
    foreach ($b in $bar.Children) { $b.Margin = [Windows.Thickness]::new(0, 0, 8, 8) }
    $file = @(
        (New-MbtGuiBrowseFolderRow -Value $s.MnCsv -Kind File -Title 'List of mailboxes' -Filter 'CSV files (*.csv)|*.csv|All files (*.*)|*.*' -Automation 'List of mailboxes' -OnChange { param($v) if ($v -ne $s.MnCsv) { Set-MbtGuiManyList ([string]$v) } })
        (New-GuiText 'A CSV file, one line for each mailbox. Correct it in Excel and save it: the console reads it again by itself.' 'Hint')
        $bar)
    $left = New-GuiStack @((New-GuiCard -Title 'What to do' -Content $what.ToArray()), (New-GuiCard -Title 'The list' -Content $file))
    $right = New-MbtGuiManyListCard
    Start-MbtGuiManyWatch
    $ready = Test-MbtGuiManyListReady
    Set-MbtGuiActions -Footer $(if ($ready) { "$(Format-MbtGuiQuantity $s.MnList.Lines 'line'), $(Format-MbtGuiQuantity $s.MnList.Mailboxes 'mailbox' 'mailboxes'). Every line can be used." } elseif ($s.MnList -and $s.MnList.Wrong) { "$(Format-MbtGuiQuantity $s.MnList.Wrong 'line') to correct before you can continue." } else { 'Give the list. Every line is checked first.' }) -Label 'Continue' -Enabled $ready -OnClick { Move-MbtGuiStep 1 }
    $columns = New-GuiTwoColumns -Left $left -Right $right -Fill
    if ($right.Child -is [Windows.Controls.Grid]) { $right.VerticalAlignment = 'Stretch' }
    return (New-GuiFillPage -Title 'Which mailboxes?' -Columns $columns)
}

#endregion

#region To: where the mailboxes are, where the items go ------------------------------------------------------------

function New-MbtGuiManyServerCard {
    <# The Exchange Server and how the Windows account opens the mailboxes. #>
    $s = $script:Gui.S
    $what = if ($s.MnWhat -eq 'export') { 'to read' } else { 'to fill' }
    return (New-GuiCard -Title 'Exchange Server' -Info 'on-premises' -Content @(
            (New-GuiText 'Name of the server' 'Label')
            (New-GuiTextBox -Text $s.MnServer -Automation 'Exchange Server' -OnChange { param($x, $e) $s.MnServer = $x.Text.Trim(); Update-MbtGuiManyTo })
            (New-GuiText 'The name used for Outlook on the web, for instance mail.contoso.com.' 'Hint')
            (New-GuiText 'How the tool may open the mailboxes' 'Label')
            (New-GuiOption -Type Radio -Group mnacc -Title 'Impersonation (recommended)' -Hint "One right for all the mailboxes $what, given once by an Exchange administrator (Setup guide, chapter 12)." -Checked ($s.MnAccess -ne 'FullAccess') -Margin '0' -OnChange { $s.MnAccess = 'Impersonation' })
            (New-GuiOption -Type Radio -Group mnacc -Title 'Full Access on each mailbox' -Hint 'The account was given Full Access on every mailbox of the list.' -Checked ($s.MnAccess -eq 'FullAccess') -OnChange { $s.MnAccess = 'FullAccess' })
            (New-GuiMessage -Kind info -Icon shield -Text "**Signs in as $(Get-MbtGuiWindowsAccount).** To use another account, start the console as that account (Shift + right-click, Run as different user).")))
}

function Get-MbtGuiManyToProblem {
    <# What the page To still needs, in plain words; empty when Verify can open. #>
    $g = $script:Gui; $s = $g.S
    if ($s.MnPlace -eq 'onprem') {
        if (-not $s.MnServer) { return 'Type the name of the Exchange Server.' }
        if ($s.MnServer -match '^http://' -or $s.MnServer -match '\s') { return 'The name of the server is not right: type it like mail.contoso.com.' }
    }
    elseif (-not $s.Signed) { return $(if ($s.AuthMode -eq 'app') { 'Connect first.' } else { 'Sign in first.' }) }
    if ($s.MnWhat -eq 'export') { if ($s.MnDest -eq 'pst' -and [string]::IsNullOrWhiteSpace($s.MnOut)) { return 'Choose the folder of the PST files.' } }
    elseif ($s.MnTgtMode -eq 'new') { $why = Test-MbtGuiFolderName $s.MnTgtName; if ($why) { return $why } }
    return [string](& $g.Engine.ListNameProblem $s.WorkFolder $s.MnName)
}

function Update-MbtGuiManyTo {
    <# The footer and the button follow what is typed, without building the page again. #>
    $problem = Get-MbtGuiManyToProblem
    Update-MbtGuiPrimary -Enabled (-not $problem) -Footer $(if ($problem) { $problem } else { 'You can still change everything on the next page.' })
}

function New-MbtGuiManyImportCard {
    <# Where the items of a line go when the line does not say it. #>
    $s = $script:Gui.S
    $eml = $s.MnSrc -eq 'eml'
    if ($eml) { $s.MnTgtMode = 'new' }
    $items = [Collections.Generic.List[object]]::new()
    $items.Add((New-GuiText 'Used for the lines that leave the column empty in the list.' 'Hint' -Margin '0'))
    $items.Add((New-GuiText 'Location' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group mnloc -Title 'Primary mailbox' -Checked ($s.MnLoc -ne 'Archive') -Margin '0' -OnChange { $s.MnLoc = 'Primary' }))
    $items.Add((New-GuiOption -Type Radio -Group mnloc -Title 'Archive' -Checked ($s.MnLoc -eq 'Archive') -Margin '0,6,0,0' -OnChange { $s.MnLoc = 'Archive' }))
    $items.Add((New-GuiText 'Folder' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group mntgt -Title 'In a new folder' -Hint 'Recommended: what was imported stays together in each mailbox.' -Checked ($s.MnTgtMode -eq 'new') -Margin '0' -OnChange { $s.MnTgtMode = 'new'; Show-MbtGuiPage }))
    if ($s.MnTgtMode -eq 'new') {
        $name = New-GuiTextBox -Text $s.MnTgtName -Automation 'Folder name' -OnChange { param($x, $e) $s.MnTgtName = $x.Text; Update-MbtGuiManyTo }
        $name.Margin = [Windows.Thickness]::new(30, 6, 0, 0); $items.Add($name)
    }
    if (-not $eml) { $items.Add((New-GuiOption -Type Radio -Group mntgt -Title 'The same folder names' -Hint 'Items are added to the folders that have the same names.' -Checked ($s.MnTgtMode -ne 'new') -OnChange { $s.MnTgtMode = 'same'; Show-MbtGuiPage })) }
    $more = @()
    if ($s.MnSrc -eq 'pst') {
        $more += New-GuiOption -Type Check -Title 'Repair a damaged PST file' -Hint 'The repair writes a copy on this computer, and the copy is imported, then deleted. The file itself is never changed. Without this box, a damaged file is left out.' -Checked $s.ImRepair -OnChange { param($x, $e) $s.ImRepair = [bool]$x.IsChecked }
        $more += New-GuiOption -Type Check -Title 'Import again what is already in a mailbox' -Hint 'The tool remembers what it imported from each PST and does not send it twice. Tick this when it was deleted from the mailbox.' -Checked $s.ImAgain -OnChange { param($x, $e) $s.ImAgain = [bool]$x.IsChecked }
        $more += New-GuiOption -Type Check -Title 'Leave out the messages another PST has already given' -Hint 'Two PST files of the same person often hold the same messages. Without this box they are imported twice, and counted.' -Checked $s.ImSkipTwins -OnChange { param($x, $e) $s.ImSkipTwins = [bool]$x.IsChecked }
    }
    if (-not $eml -and $s.MnPlace -ne 'onprem') { $more += New-MbtGuiNoLimitOption }
    if ($more) { $items.Add((New-GuiMore -Summary 'More options' -Content $more -Open:($s.ImAgain -or $s.ImSkipTwins -or $s.ImNoLimit -or -not $s.ImRepair))) }
    return (New-GuiCard -Title 'Where the items go' -Content $items.ToArray())
}

function New-MbtGuiManyExportCard {
    <# What is read when the line does not say it, and what is written. #>
    $s = $script:Gui.S
    $items = [Collections.Generic.List[object]]::new()
    $items.Add((New-GuiText 'What to export' 'Label' -Margin '0,0,0,4'))
    $items.Add((New-GuiOption -Type Radio -Group mnfrom -Title 'Primary mailbox' -Checked ($s.MnFromLoc -eq 'Primary') -Margin '0' -OnChange { $s.MnFromLoc = 'Primary' }))
    $items.Add((New-GuiOption -Type Radio -Group mnfrom -Title 'Archive' -Checked ($s.MnFromLoc -eq 'Archive') -Margin '0,6,0,0' -OnChange { $s.MnFromLoc = 'Archive' }))
    $items.Add((New-GuiOption -Type Radio -Group mnfrom -Title 'Both' -Checked ($s.MnFromLoc -eq 'All') -Margin '0,6,0,0' -OnChange { $s.MnFromLoc = 'All' }))
    $items.Add((New-GuiText 'Used for the lines that leave the column Location empty in the list.' 'Hint'))
    $items.Add((New-GuiText 'Save as' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group mndest -Title 'PST files' -Hint 'One PST for each mailbox, named after its address. A big mailbox is split into several files.' -Checked ($s.MnDest -eq 'pst') -Margin '0' -OnChange { $s.MnDest = 'pst'; Show-MbtGuiPage }))
    $items.Add((New-GuiOption -Type Radio -Group mndest -Title 'Export stores only' -Hint 'Our own format: checked, resumable, quick to import into a mailbox later.' -Checked ($s.MnDest -ne 'pst') -OnChange { $s.MnDest = 'store'; Show-MbtGuiPage }))
    if ($s.MnDest -eq 'pst') {
        $items.Add((New-GuiText 'Folder on this computer' 'Label'))
        $items.Add((New-MbtGuiBrowseFolderRow -Value $s.MnOut -Kind Folder -Title 'Folder of the PST files' -Automation 'Folder of the PST files' -OnChange { param($v) $s.MnOut = [string]$v; Update-MbtGuiManyTo }))
        $split = [Windows.Controls.ComboBox]::new(); $split.HorizontalAlignment = 'Stretch'
        foreach ($t in '50 GB (Outlook''s default limit)', '20 GB', '10 GB', '5 GB') { [void]$split.Items.Add($t) }
        $split.SelectedIndex = switch ([int]$s.SplitGB) { 20 { 1 } 10 { 2 } 5 { 3 } default { 0 } }
        [Windows.Automation.AutomationProperties]::SetName($split, 'Largest PST file')
        Add-MbtGuiHandler $split 'SelectionChanged' { param($sender, $e) $s.SplitGB = @(50, 20, 10, 5)[$sender.SelectedIndex]; $s.Changed['SplitGB'] = $true }
        $items.Add((New-GuiMore -Summary 'More options' -Content @((New-GuiText 'Largest PST file' 'Label'), $split)))
    }
    return (New-GuiCard -Title 'What is saved, and where' -Content $items.ToArray())
}

function New-MbtGuiManyParallelBox {
    <# How many mailboxes work at the same time. #>
    $s = $script:Gui.S
    $box = [Windows.Controls.ComboBox]::new(); $box.HorizontalAlignment = 'Stretch'
    foreach ($t in '1', '2', '3', '4 (the fastest)') { [void]$box.Items.Add($t) }
    $box.SelectedIndex = [int]$s.MnParallel - 1
    [Windows.Automation.AutomationProperties]::SetName($box, 'Mailboxes at the same time')
    Add-MbtGuiHandler $box 'SelectionChanged' { param($sender, $e) $s.MnParallel = $sender.SelectedIndex + 1 }
    return $box
}

function Build-MbtGuiManyToPage {
    $g = $script:Gui; $s = $g.S
    $import = $s.MnWhat -ne 'export'
    if (-not $s.MnName -or $s.MnName -match '^(import|export)-\d{8}-\d{4}$') { $s.MnName = '{0}-{1}' -f $s.MnWhat, (Get-Date).ToString('yyyyMMdd-HHmm') }
    if (-not $s.MnOut) { $s.MnOut = Get-MbtGuiDefaultOutFolder $s.WorkFolder }
    # the application has no mailbox of its own: its sign-in is tried on the first mailbox of the list
    if ($s.AuthMode -eq 'app' -and -not $s.Signed -and $s.MnList) { $s.Mailbox = [string]$s.MnList.First }
    $place = { param([string]$to) if ($s.MnPlace -ne $to) { $s.MnPlace = $to; Show-MbtGuiPage } }.GetNewClosure()
    $where = New-GuiCard -Title 'Where are the mailboxes?' -Content @(
        (New-GuiOption -Type Radio -Group mnplace -Title 'In Microsoft 365 (Exchange Online)' -Checked ($s.MnPlace -ne 'onprem') -Margin '0' -OnChange { & $place 'cloud' })
        (New-GuiOption -Type Radio -Group mnplace -Title 'On an Exchange Server of your organisation (on-premises)' -Checked ($s.MnPlace -eq 'onprem') -OnChange { & $place 'onprem' }))
    $left = New-GuiStack @($where, $(if ($s.MnPlace -eq 'onprem') { New-MbtGuiManyServerCard } else { New-MbtGuiSignInCard -Use many }))
    if ($s.MnPlace -ne 'onprem' -and $s.AuthMode -ne 'app') {
        [void]$left.Children.Add((New-GuiMessage -Kind info -Icon info -Text $(if ($import) { '**Signed in as you, you import into your own mailbox only.** A list of other mailboxes needs the application sign-in: choose it in Setup.' } else { '**Signed in as you, you export the mailboxes you have full access to,** their primary mailbox only. A list of any mailboxes needs the application sign-in: choose it in Setup.' })))
    }
    $name = New-GuiTextBox -Text $s.MnName -Automation 'Name of the job' -OnChange { param($x, $e) $s.MnName = $x.Text.Trim(); Update-MbtGuiManyTo }
    $run = New-GuiCard -Title 'How it runs' -Content @(
        (New-GuiText 'Mailboxes at the same time' 'Label' -Margin '0,0,0,4'), (New-MbtGuiManyParallelBox)
        (New-GuiText $(if ($import -and $s.MnPlace -ne 'onprem') { 'Microsoft limits the speed of each mailbox, not of the whole: four at the same time go four times as fast as one.' } else { 'The lines of the same mailbox always run one after the other.' }) 'Hint')
        (New-GuiText 'Name of the job' 'Label'), $name
        (New-GuiText 'You find it again under this name in the list of jobs, to continue it or to read its report.' 'Hint'))
    $right = New-GuiStack @($(if ($import) { New-MbtGuiManyImportCard } else { New-MbtGuiManyExportCard }), $run)
    Set-MbtGuiActions -Label 'Continue to Verify' -OnClick { $s.MnTgtName = ([string]$s.MnTgtName).Trim(); Move-MbtGuiStep 1 }
    Update-MbtGuiManyTo
    return (New-GuiStack @((New-GuiText $(if ($import) { 'Into which mailboxes, and where?' } else { 'From where, and what to save?' }) 'H2'), (New-GuiTwoColumns -Left $left -Right $right)))
}

#endregion

#region Verify ------------------------------------------------------------------------------------------------------

function Start-MbtGuiManyServerCheck {
    <# Signs in to the Exchange Server and opens the first mailbox of the list; nothing is written. #>
    $g = $script:Gui; $s = $g.S
    $first = [string]$s.MnList.First
    $s.MnServerState = 'checking'; $s.MnServerText = ''
    $answer = { param([string]$state, [string]$text) $s.MnServerState = $state; $s.MnServerText = $text; if ((Get-MbtGuiScreen) -eq 'mnPlan') { Show-MbtGuiPage } }.GetNewClosure()
    $null = & $g.Engine.ExchangeConnect $s.MnServer $first $s.MnAccess '' $null {
        param($x)
        $null = & $g.Engine.ExchangeDisconnect
        & $answer 'ok' "$($x.Account) opens $first"
    }.GetNewClosure() { param($message) & $answer 'error' ((ConvertTo-MbtGuiMessage $message).Text) }.GetNewClosure()
}

function Get-MbtGuiManyEta {
    <# How long an import into Microsoft 365 takes: the speed of one mailbox is limited, so the time is the one of the whole over the mailboxes that work together, and never less than the one of the biggest. #>
    $s = $script:Gui.S; $list = $s.MnList
    if ($s.MnWhat -eq 'export' -or $s.MnPlace -eq 'onprem') { return 'measured once it runs' }
    $speed = $script:Throughput.ImportGiBPerHour
    if (-not $list.BytesKnown) { return "1 to $($speed[1]) GiB per hour for each mailbox (a limit of Microsoft)" }
    $together = [math]::Min([int]$s.MnParallel, [math]::Max(1, [int]$list.Mailboxes))
    $gib = [math]::Max([double]$list.Bytes / $together, [double]$list.Largest) / 1GB
    if ($gib -lt 0.5) { return 'a few minutes' }
    $say = { param([double]$hours) if ($hours -ge 72) { '{0} days' -f [math]::Round($hours / 24) } else { Format-MbtGuiSpan ($hours * 60) } }
    return 'between {0} and {1}' -f (& $say ($gib / $speed[1])), (& $say ($gib / $speed[0]))
}

function New-MbtGuiManyChecks {
    <# The list, the sign-in or the server, the disk. #>
    $g = $script:Gui; $s = $g.S; $list = $s.MnList
    $rows = [Collections.Generic.List[object]]::new()
    if ($s.MnReading) { $rows.Add((New-MbtGuiCheckRow -State wait -Text 'Checking the list' -Detail 'every line, with your choices')) }
    elseif (Test-MbtGuiManyListReady) { $rows.Add((New-MbtGuiCheckRow -State ok -Text 'The list is valid' -Detail "$(Format-MbtGuiQuantity $list.Lines 'line'), $(Format-MbtGuiQuantity $list.Mailboxes 'mailbox' 'mailboxes')")) }
    else {
        $wrong = @(@($list.General) + @($list.Rows | Where-Object State -EQ 'problem' | ForEach-Object { "$($_.Name): $($_.Message)" }))
        $rows.Add((New-MbtGuiCheckRow -State bad -Text 'The list cannot be used' -Detail (Format-MbtGuiQuantity $wrong.Count 'problem')))
        foreach ($w in ($wrong | Select-Object -First 5)) { $rows.Add((New-GuiText ([string]$w) 'Small' -Margin '26,0,0,4')) }
        if ($wrong.Count -gt 5) { $rows.Add((New-GuiText "and $($wrong.Count - 5) more" 'Small' -Margin '26,0,0,4')) }
    }
    if ($s.MnPlace -eq 'onprem') {
        $server = "Exchange Server $(Get-MbtGuiServerHost $s.MnServer)"
        switch ($s.MnServerState) {
            'ok' { $rows.Add((New-MbtGuiCheckRow -State ok -Text $server -Detail $s.MnServerText)) }
            'error' {
                $rows.Add((New-MbtGuiCheckRow -State bad -Text $server -Detail $s.MnServerText))
                $b = New-GuiButton -Text 'Check again' -Small -Icon refresh -OnClick { Start-MbtGuiManyServerCheck; Show-MbtGuiPage }
                $b.Margin = [Windows.Thickness]::new(26, 4, 0, 0); $b.HorizontalAlignment = 'Left'; $rows.Add($b)
            }
            default { $rows.Add((New-MbtGuiCheckRow -State wait -Text $server -Detail 'signing in and opening the first mailbox of the list')) }
        }
    } else { $rows.Add((New-MbtGuiCloudSignInCheckRow)) }
    $pstOut = $s.MnWhat -eq 'export' -and $s.MnDest -eq 'pst'
    $disk = if ($pstOut) { $s.MnOut } else { $s.WorkFolder }
    $need = if ($pstOut) { 'an export needs about twice the size of the mailboxes: the stores, then the PST files' }
    elseif ($s.MnWhat -eq 'export') { 'an export needs about the size of the mailboxes' }
    elseif ($s.MnSrc -eq 'pst') { 'a damaged PST needs its own size while its repaired copy is imported' }
    else { 'an import writes almost nothing here' }
    $free = $null; try { $free = & $g.Engine.FreeSpace $disk } catch { Write-Verbose "disk: $_" }
    $drive = if ($disk -match '^([A-Za-z]:)') { $Matches[1].ToUpperInvariant() } else { 'the disk' }
    if ($null -eq $free) { $rows.Add((New-MbtGuiCheckRow -State wait -Text "Free space on $drive not known" -Detail $need)) } else { $rows.Add((New-MbtGuiCheckRow -State ok -Text "$(Format-MbtGuiBytes $free) free on $drive" -Detail $need)) }
    return $rows.ToArray()
}

function Get-MbtGuiManyFacts {
    <# What will be done, as label and value pairs. #>
    $s = $script:Gui.S; $list = $s.MnList; $mid = [char]0x00B7
    $import = $s.MnWhat -ne 'export'
    $facts = [Collections.Generic.List[object]]::new()
    $facts.Add(@('List', "$([IO.Path]::GetFileName($s.MnCsv)) $mid $(Format-MbtGuiQuantity $list.Lines 'line')"))
    $facts.Add(@('Mailboxes', "$(Format-MbtGuiQuantity $list.Mailboxes 'mailbox' 'mailboxes') $(if ($s.MnPlace -eq 'onprem') { "on $(Get-MbtGuiServerHost $s.MnServer)" } else { 'in Microsoft 365' })"))
    $place = switch ($(if ($import) { $s.MnLoc } else { $s.MnFromLoc })) { 'Archive' { 'the archive' } 'All' { 'the primary mailbox and the archive' } default { 'the primary mailbox' } }
    if ($import) {
        $facts.Add(@('Data', $(if ($s.MnReading) { 'being measured' } elseif ($list.BytesKnown) { Format-MbtGuiBytes $list.Bytes } else { "more than $(Format-MbtGuiBytes $list.Bytes) (not everything was measured)" })))
        $facts.Add(@('Into', "$place, $(if ($s.MnTgtMode -eq 'new') { "in the folder $($s.MnTgtName)" } else { 'in the folders that have the same names' }), unless the line says otherwise"))
    } else {
        $facts.Add(@('What', "$place, unless the line says otherwise"))
        $facts.Add(@('Saved as', $(if ($s.MnDest -eq 'pst') { "one PST for each mailbox, in $($s.MnOut)" } else { "one export store for each mailbox, in $([IO.Path]::Combine($s.WorkFolder, 'stores', $s.MnName))" })))
    }
    $facts.Add(@('At the same time', (Format-MbtGuiQuantity $s.MnParallel 'mailbox' 'mailboxes')))
    $facts.Add(@('Time', $(if ($s.MnReading) { 'being measured' } else { Get-MbtGuiManyEta })))
    $facts.Add(@('Name of the job', $s.MnName))
    return $facts.ToArray()
}

function Build-MbtGuiManyPlanPage {
    $g = $script:Gui; $s = $g.S
    $import = $s.MnWhat -ne 'export'
    if ($s.MnKey -ne (Get-MbtGuiManyKey)) { $s.Confirmed = $false; $s.MnServerState = 'idle'; Read-MbtGuiManyList -Full }
    if ($s.MnPlace -eq 'onprem' -and $s.MnServerState -eq 'idle' -and $s.MnList.First) { Start-MbtGuiManyServerCheck }
    $left = @((New-GuiCard -Title 'What will be done' -Content @((New-GuiFacts (Get-MbtGuiManyFacts)))))
    if ($import) {
        $box = New-GuiOption -Type Check -Title "I checked the list: add these items to $(Format-MbtGuiQuantity $s.MnList.Mailboxes 'mailbox' 'mailboxes')" -Checked $s.Confirmed -Margin '0,12,0,0' -OnChange { param($x, $e) $s.Confirmed = [bool]$x.IsChecked; Update-MbtGuiManyPlan }
        $box.FontWeight = [Windows.FontWeights]::SemiBold
        $left += New-GuiCard -Title 'Before anything is written' -Content @((New-GuiMessage -Kind warn -Icon shield -Text '**Adds only.** Nothing is deleted or overwritten. This tool cannot undo an import: you would delete the items yourself. **First time?** Start with a list of two or three mailboxes.'), $box)
    }
    $columns = New-GuiTwoColumns -Left (New-GuiStack $left) -Right (New-GuiStack @((New-GuiCard -Title 'Checks' -Content (New-MbtGuiManyChecks)))) -LeftWidth 520
    Set-MbtGuiActions -Label $(if ($import) { 'Start the imports' } else { 'Start the exports' }) -Icon play -OnClick { Start-MbtGuiManyRun }
    Update-MbtGuiManyPlan
    return (New-GuiStack @((New-GuiText 'Check the plan' 'H2'), (New-MbtGuiVerifyBottom -Columns $columns -Task many -Include @('tries', 'awake'))))
}

function Update-MbtGuiManyPlan {
    <# Start is there when every check is green and, for an import, when the box is ticked. #>
    $s = $script:Gui.S
    $open = if ($s.MnPlace -eq 'onprem') { $s.MnServerState -eq 'ok' } else { [bool]$s.Signed }
    $ready = $open -and (Test-MbtGuiManyListReady)
    $sure = $s.MnWhat -eq 'export' -or $s.Confirmed
    $footer = if ($s.MnReading -or ($s.MnPlace -eq 'onprem' -and $s.MnServerState -eq 'checking')) { 'Start unlocks when the checks are done.' } elseif (-not $ready) { 'Something must be corrected first: see the checks.' } elseif (-not $sure) { 'Tick the box to unlock Start.' } else { 'Ready. Nothing starts before you press Start.' }
    Update-MbtGuiPrimary -Enabled ($ready -and $sure) -Footer $footer
}

#endregion

#region The command -------------------------------------------------------------------------------------------------

function New-MbtGuiManyJob {
    <# The job object of a batch: its folder is the one of the batch, which the command makes; its output and its stop request are in the logs folder of the work folder. #>
    param([Parameter(Mandatory)][string]$Name)
    $g = $script:Gui
    $logs = [IO.Path]::Combine($g.S.WorkFolder, 'logs'); $folder = [IO.Path]::Combine($g.S.WorkFolder, 'batches', $Name)
    return @{
        Id = $Name; Task = 'many'; Folder = $folder; EntryScript = $g.EntryScript; EventsPath = [IO.Path]::Combine($folder, 'events.jsonl'); StopPath = [IO.Path]::Combine($logs, "$Name.stop.request"); StatusPath = ''
        StdOut = [IO.Path]::Combine($logs, "$Name.output.txt"); StdErr = [IO.Path]::Combine($logs, "$Name.errors.txt"); SelectionBase = ''; StorePath = ''; SelectionFiles = @(); JobName = $Name; FolderFile = $null; ItemsFile = $null
        Offset = 0L; Process = $null; Queue = [Collections.Generic.Queue[object]]::new(); Started = [datetime]::UtcNow; StopAsked = $null; Exited = $false; ExitCode = $null; Fake = $false; ResumeMode = ''
    }
}

function Get-MbtGuiManyCommand {
    <# The one command of the task: a new batch, or -ResumeBatch for one that exists (it keeps its list, its options and its sign-in). #>
    param([Parameter(Mandatory)][hashtable]$S, [Parameter(Mandatory)][hashtable]$Job)
    $a = [Collections.Generic.List[string]]::new()
    if ($Job.ResumeMode) { $a.AddRange([string[]]@('-Mode', $Job.ResumeMode, '-ResumeBatch', $Job.Id)) }
    else {
        $mode = Get-MbtGuiManyMode
        $a.AddRange([string[]]@('-Mode', $mode, '-MailboxCsv', $S.MnCsv, '-BatchName', $Job.Id))
        $server = $S.MnPlace -eq 'onprem'
        $right = if ($S.MnAccess -eq 'FullAccess') { 'FullAccess' } else { 'Impersonation' }
        if ($mode -eq 'Export') {
            if ($server) { $a.AddRange([string[]]@('-SourceServer', $S.MnServer, '-SourceAccess', $right)) }
            $a.AddRange([string[]]@('-Mailbox', $S.MnFromLoc))
            if ($S.MnDest -eq 'pst') { $a.AddRange([string[]]@('-OutputPst', $S.MnOut, '-PstMaxSizeGB', [string][int]$S.SplitGB)) }
        } else {
            if ($server) { $a.AddRange([string[]]@('-TargetServer', $S.MnServer, '-TargetAccess', $right)) }
            $a.AddRange([string[]]@('-Mailbox', $S.MnLoc))
            if ($S.MnTgtMode -eq 'new') { $a.AddRange([string[]]@('-TargetRoot', $S.MnTgtName)) } elseif ($mode -eq 'ImportPst') { $a.Add('-MergeWellKnown') }
            if ($mode -eq 'ImportPst') {
                if ($S.ImAgain) { $a.Add('-ImportAgain') }
                if ($S.ImSkipTwins) { $a.Add('-SkipDuplicates') }
                if (-not $S.ImRepair) { $a.Add('-NoRepair') }
            }
            if ($mode -ne 'ImportEml' -and -not $server) { $a.AddRange([string[]]@(Get-MbtGuiLimitArguments -S $S)) }
        }
        if (-not $server) {
            if ($S.AuthMode -ne 'app') { $a.AddRange([string[]]@('-UserPrincipalName', $S.Mailbox)) }
            $a.AddRange([string[]]@(Get-MbtGuiAuthArguments -S $S))
        }
        if ($S.Changed.ContainsKey('Tries')) { $a.AddRange([string[]]@('-MaxAttempts', [string][int]$S.Tries)) }
    }
    $a.AddRange([string[]]@('-ParallelMailboxes', [string][int]$S.MnParallel, '-WorkFolder', $S.WorkFolder, '-NoPrompt', '-StopFile', $Job.StopPath))
    if ($S.Awake) { $a.Add('-KeepAwake') }
    return [pscustomobject]@{ Title = 'Many mailboxes'; Arguments = $a.ToArray() }
}

#endregion

#region Run -----------------------------------------------------------------------------------------------------------

function Start-MbtGuiManyRun {
    <# Starts the batch of the pages, or continues one (-Resume: what ListProgress gave). #>
    param($Resume)
    $g = $script:Gui; $s = $g.S
    Set-MbtGuiPrimaryBusy -Text 'Starting...' -Footer 'Starting. This takes a few seconds.'
    $job = New-MbtGuiManyJob -Name $(if ($Resume) { $Resume.Id } else { $s.MnName })
    if ($Resume) { $job.ResumeMode = [string]$Resume.Mode }
    else {
        foreach ($line in $s.MnList.Rows) { $line.State = 'waiting'; $line.StateText = 'waiting' }
        $g.MnBook.Load([MailboxTransferGui.LineRow[]]@($s.MnList.Rows))
    }
    $g.MnBook.Filter = 'all'
    $s.Resume = $null; $s.MnCounts = $null; $s.MnLast = $Resume; $s.MnRan = $false; $s.MnFrom = -1.0
    $word = switch ($s.MnWhat) { 'export' { 'Export' } 'copy' { 'Copy' } default { 'Import' } }
    $g.Job = $job; $g.Run = New-MbtGuiRun -Task many -Title "$word $([char]0x00B7) $($job.Id)"
    $g.Run.Started = [datetime]::UtcNow
    $g.MnNext = [datetime]::MinValue; $g.MnAsking = $false; $g.MnEnding = $false
    if ($g.Engine.Name -eq 'Fake') { $job.Fake = $true }
    else {
        $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($job.StopPath))
        if (Test-Path -LiteralPath $job.StopPath) { Remove-Item -LiteralPath $job.StopPath -Force }
        $job.Queue.Enqueue((Get-MbtGuiManyCommand -S $s -Job $job))
        $null = Start-MbtGuiProcess -Job $job
    }
    Set-MbtGuiStep ($script:Flows.many.IndexOf('mnRun'))
    # the progress is read again and again until the command ends; a big batch takes longer to read and is read less often
    $g.Pollers.Add({
            if ($g.Job -ne $job -or $g.Run.Result) { return $true }
            if (-not $g.MnAsking -and [datetime]::UtcNow -ge $g.MnNext) { $null = Read-MbtGuiManyProgress }
            return $false
        }.GetNewClosure())
}

function Read-MbtGuiManyProgress {
    <# One reading of the batch. -Ended: the command has ended, the page of the end opens with the answer. #>
    param([switch]$Ended)
    $g = $script:Gui; $s = $g.S; $job = $g.Job
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $g.MnAsking = $true
    $take = {
        param($now)
        $g.MnAsking = $false
        $g.MnNext = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 10 * $clock.ElapsedMilliseconds))
        if ($g.Job -ne $job) { return }
        if ($now) {
            $s.MnCounts = $now.Counts; $s.MnLast = $now
            # the folder of a batch that is continued is there before the command: its file is written again when the command works
            if ($now.Updated -gt $g.Run.Started.AddSeconds(-1)) { $s.MnRan = $true }
            $g.MnBook.Merge([MailboxTransferGui.LineRow[]]@($now.Lines))
            if ($s.MnRan -and $s.MnFrom -lt 0) { $s.MnFrom = $g.MnBook.Progress() }
            if ($job.Fake -and $now.Over) { $g.Run.Result = @{ Exit = 0; Complete = $true; Counts = $null; Next = ''; Reason = '' } }
        }
        if ($Ended) { Open-MbtGuiManyDone } else { Update-MbtGuiManyRun }
    }.GetNewClosure()
    & $g.Engine.ListProgress $s.WorkFolder $job.Id ([bool]$Ended) $take { param($message) Write-MbtGuiFault 'the progress of the list' $message; & $take $null }.GetNewClosure()
}

function Complete-MbtGuiManyRun {
    <# The command ended: the last state is read, then the page of the end opens. #>
    $g = $script:Gui
    if ($g.MnEnding) { return }
    $g.MnEnding = $true
    Read-MbtGuiManyProgress -Ended
}

function New-MbtGuiManyHead {
    <# The title, the state, the bar and the numbers of the run. #>
    $g = $script:Gui; $s = $g.S; $run = $g.Run; $book = $g.MnBook
    $total = $book.Total; $over = $book.Count('complete') + $book.Count('look'); $progress = $book.Progress(); $elapsed = ([datetime]::UtcNow - $run.Started).TotalMinutes
    $pill = if ($run.StopRequested) { New-GuiPill 'Stopping' 'warn' } elseif ($s.MnRan) { New-GuiPill 'Running' 'run' } else { New-GuiPill 'Starting' 'run' }
    $dock = [Windows.Controls.DockPanel]::new()
    [Windows.Controls.DockPanel]::SetDock($pill, 'Right'); [void]$dock.Children.Add($pill)
    $title = New-GuiText $run.Title 'Big' -NoWrap; $title.TextTrimming = 'CharacterEllipsis'; [void]$dock.Children.Add($title)
    $bar = New-GuiProgressBar -Fraction $progress -Tone $(if ($run.StopRequested) { 'warn' } else { 'run' }) -Height 8
    $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    $numbers = [Collections.Generic.List[string]]::new()
    $numbers.Add("**$(Format-MbtGuiCount $over)** of $(Get-MbtGuiManyWord $total) done")
    if ($s.MnCounts -and $s.MnCounts.Done) { $numbers.Add("**$(Format-MbtGuiCount $s.MnCounts.Done)** $(Get-MbtGuiPlural $s.MnCounts.Done 'item' 'items')") }
    if ($s.MnCounts -and $s.MnCounts.Bytes) { $numbers.Add("**$(Format-MbtGuiBytes $s.MnCounts.Bytes)**") }
    $numbers.Add("Elapsed **$(Format-MbtGuiDuration ($elapsed * 60))**")
    # what is left at the speed of this run, once enough of it is done to tell
    $gained = $progress - $s.MnFrom
    if (-not $run.StopRequested -and $s.MnFrom -ge 0 -and $gained -ge 0.02 -and $progress -lt 1 -and $elapsed -ge 2) { $numbers.Add("Left **about $(Format-MbtGuiSpan ($elapsed * (1 - $progress) / $gained))**") }
    $line = [Windows.Controls.WrapPanel]::new(); $line.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    foreach ($n in $numbers) { $t = New-GuiText $n 'Muted' -NoWrap; $t.FontSize = 13; $t.Margin = [Windows.Thickness]::new(0, 0, 22, 2); [void]$line.Children.Add($t) }
    return (New-GuiCard -Content @($dock, $bar, $line))
}

function Build-MbtGuiManyRunPage {
    $g = $script:Gui
    $g.MnHead = [Windows.Controls.ContentControl]::new(); $g.MnHead.IsTabStop = $false; $g.MnHead.Content = New-MbtGuiManyHead
    $lines = New-MbtGuiLineCard -Title 'The mailboxes' -Info 'Click a line for its details.' -Book $g.MnBook -Filters -OnSelect { param($line) New-MbtGuiLineDetails $line }
    $lines.Margin = [Windows.Thickness]::new(0)
    Update-MbtGuiManyActions
    $page = New-GuiFillPage -Columns $lines
    [void]$page.Children.Add($g.MnHead)
    return $page
}

function Update-MbtGuiManyActions {
    <# Stop and keep progress while it runs; once it was asked, what is waited for, and Force stop when that takes too long. #>
    $g = $script:Gui
    $left = if (-not $g.Run.StopRequested) { New-GuiButton -Text 'Stop and keep progress' -Danger -Icon stop -OnClick { Show-MbtGuiManyStopDialog } }
    elseif ((Get-MbtGuiStopWait $g.Job) -ge ($script:Throughput.ForceStopMinutes * 60)) { New-GuiButton -Text 'Force stop' -Danger -OnClick { Stop-MbtGuiProcessTree -Job $script:Gui.Job } }
    else { New-GuiText 'Stopping... the items in flight are finished first (up to a minute or two).' 'Small' }
    Set-MbtGuiActions -Back $false -Left $left -Footer $(if ($g.Run.StopRequested) { '' } else { 'Leave this window open. If it closes, nothing is lost: continue from the list of jobs.' })
}

function Update-MbtGuiManyRun {
    <# What changed since the last reading: the head, the numbers of the filters, the taskbar. The lines follow by themselves. #>
    $g = $script:Gui
    if ((Get-MbtGuiScreen) -ne 'mnRun') { return }
    $g.MnHead.Content = New-MbtGuiManyHead
    Update-MbtGuiLineFilters -Book $g.MnBook
    if ($g.Run.StopRequested) { Update-MbtGuiManyActions }
    $info = $g.Window.TaskbarItemInfo
    if ($info -and $g.MnBook.Total) { $info.ProgressState = $(if ($g.Run.StopRequested) { 'Paused' } else { 'Normal' }); $info.ProgressValue = $g.MnBook.Progress() }
}

function Show-MbtGuiManyStopDialog {
    Show-MbtGuiDialog -Title 'Stop this job?' -Body 'The mailboxes that are working finish the items being sent right now, and no other mailbox starts. Everything done so far is kept: **Continue** does only what is left.' -Buttons @(
        @{ Text = 'Keep running' }
        @{ Text = 'Stop and keep progress'; Danger = $true; Action = {
                $g = $script:Gui
                if ($g.Job.Fake) { & $g.Engine.ListStop } else { Request-MbtGuiStop -Job $g.Job }
                $g.Run.StopRequested = $true
                Update-MbtGuiManyActions; Update-MbtGuiManyRun
            } })
}

#endregion

#region The end -------------------------------------------------------------------------------------------------------

function Open-MbtGuiManyDone {
    $g = $script:Gui
    $info = $g.Window.TaskbarItemInfo; if ($info) { $info.ProgressState = 'None' }
    $g.MnBook.Filter = $(if ($g.MnBook.Count('look')) { 'look' } else { 'all' })
    Set-MbtGuiStep ($script:Flows.many.IndexOf('mnDone'))
}

function Get-MbtGuiManyFailure {
    <# Why the command ended before the first mailbox: the reason it printed, in plain words, with its text. #>
    $job = $script:Gui.Job
    $text = (@(foreach ($f in $job.StdErr, $job.StdOut) { if (Test-Path -LiteralPath $f) { Get-Content -LiteralPath $f -Raw } }) -join "`n") -replace '\x1b\[[0-9;]*m', ''
    $lines = @($text -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '\w' })
    $m = ConvertTo-MbtGuiMessage $text
    return [pscustomobject]@{ Text = $(if ($m.Known) { $m.Text } else { 'The command stopped before the first mailbox.' }); Tech = (@($lines | Select-Object -Last 14) -join "`n") }
}

function New-MbtGuiManyResult {
    <# How it ended: the sentence, the numbers, or why nothing was started. State: none, complete, stopped, look. #>
    param([Parameter(Mandatory)][string]$State)
    $g = $script:Gui; $s = $g.S; $book = $g.MnBook
    $complete = $book.Count('complete'); $look = $book.Count('look'); $waiting = $book.Count('waiting'); $total = $book.Total
    $head = switch ($State) {
        'none' { @{ Kind = 'bad'; Icon = 'x'; Brush = 'MbtCritical'; Text = 'Nothing was started.'; Pill = 'Not started' } }
        'complete' { @{ Kind = 'ok'; Icon = 'check'; Brush = 'MbtSuccess'; Text = "Done. $(Get-MbtGuiManyWord $total) complete."; Pill = 'Complete' } }
        'stopped' { @{ Kind = 'warn'; Icon = 'pause'; Brush = 'MbtCaution'; Text = 'Stopped. Nothing is lost.'; Pill = 'Not finished' } }
        default { @{ Kind = 'warn'; Icon = 'warn'; Brush = 'MbtCaution'; Text = "Finished. $(Get-MbtGuiManyWord $look) to look at."; Pill = 'To look at' } }
    }
    $icon = New-GuiIcon $head.Icon 18 $head.Brush; $icon.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    $dock = [Windows.Controls.DockPanel]::new(); $pill = New-GuiPill $head.Pill $head.Kind
    [Windows.Controls.DockPanel]::SetDock($pill, 'Right'); [void]$dock.Children.Add($pill)
    [void]$dock.Children.Add((New-GuiStack @($icon, (New-GuiText $head.Text 'Big' -NoWrap)) -Orientation Horizontal))
    if ($State -eq 'none') {
        $why = Get-MbtGuiManyFailure
        return (New-GuiCard -Content @($dock, (New-GuiMessage -Kind bad -Icon x -Text $why.Text -After @((New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $why.Tech 'Small')))))))
    }
    $tiles = @(, @((Format-MbtGuiCount $complete), 'complete', $(if ($complete) { 'ok' } else { '' })))
    if ($look) { $tiles += , @((Format-MbtGuiCount $look), 'to look at', 'warn') }
    if ($waiting) { $tiles += , @((Format-MbtGuiCount $waiting), 'not started', '') }
    $tiles += , @((Format-MbtGuiCount $s.MnCounts.Done), (Get-MbtGuiPlural $s.MnCounts.Done 'item' 'items'), '')
    if ($s.MnCounts.Bytes) { $tiles += , @((Format-MbtGuiBytes $s.MnCounts.Bytes), 'data', '') }
    return (New-GuiCard -Content @($dock, (New-MbtGuiTiles $tiles)))
}

function Build-MbtGuiManyDonePage {
    $g = $script:Gui; $s = $g.S; $book = $g.MnBook
    $state = if (-not $s.MnRan) { 'none' } elseif ($book.Count('complete') -eq $book.Total) { 'complete' } elseif ($book.Count('waiting') -or ($g.Run.StopRequested -and $s.MnCounts.Left)) { 'stopped' } else { 'look' }
    $text = switch ($state) {
        'none' { 'Correct what the message says, then try again. Your list and your choices are kept.' }
        'complete' { if ($s.MnWhat -eq 'export') { 'Every mailbox is saved. Keep the report: it says what each export holds.' } else { 'Everything is in the mailboxes. Look into one or two of them, then keep the report.' } }
        'stopped' { '**Continue** starts again where it stopped: the mailboxes that are complete are not done again.' }
        default {
            if (-not $s.MnCounts.Left) { 'Every mailbox is finished. Some messages were refused, or could not be read in a damaged PST: the report lists them. Trying again cannot change it, so there is nothing to continue.' }
            else { 'Read the reason on the lines below and correct it. **Continue** tries these lines again; the ones that are complete are not done again.' + $(if ($s.MnCounts.Left -lt $book.Count('look')) { ' A line that is finished except for messages that were refused or could not be read stays as it is.' }) }
        }
    }
    $more = $state -eq 'stopped' -or ($state -eq 'look' -and $s.MnCounts.Left) -or ($state -eq 'none' -and $g.Job.ResumeMode)
    $entry = [pscustomobject]@{ Batch = $g.Job.Id; Report = [IO.Path]::Combine($g.Job.Folder, 'report.html') }
    $bar = [Windows.Controls.WrapPanel]::new(); $bar.Margin = [Windows.Thickness]::new(0, 10, 0, 0)
    if ($more) { [void]$bar.Children.Add((New-GuiButton -Text $(if ($state -eq 'none') { 'Try again' } else { 'Continue' }) -Icon play -Accent -OnClick { if ($s.MnLast.SignInUser) { Open-MbtGuiManyResume ([pscustomobject]@{ Batch = $g.Job.Id }) } else { Start-MbtGuiManyRun -Resume $s.MnLast } })) }
    elseif ($state -eq 'none') { [void]$bar.Children.Add((New-GuiButton -Text 'Back to the checks' -Icon refresh -Accent -OnClick { $s.MnKey = ''; Set-MbtGuiStep ($script:Flows.many.IndexOf('mnPlan')) })) }
    if ($state -ne 'none') {
        [void]$bar.Children.Add((New-GuiButton -Text 'Open the report' -Icon doc -OnClick { Open-MbtGuiBatchReport $entry }))
        if ($s.MnWhat -eq 'export' -and $s.MnDest -eq 'pst' -and -not $g.Job.ResumeMode) { [void]$bar.Children.Add((New-GuiButton -Text 'Open the folder' -Icon open -OnClick { if (Test-Path -LiteralPath $s.MnOut) { Start-Process -FilePath $s.MnOut } })) }
    }
    foreach ($b in $bar.Children) { $b.Margin = [Windows.Thickness]::new(0, 0, 8, 0) }
    $parts = @((New-MbtGuiManyResult -State $state), (New-GuiCard -Title 'What to do next' -Content @((New-GuiText $text 'Body'), $bar)))
    if ($state -ne 'none') {
        $lines = New-MbtGuiLineCard -Title 'The mailboxes' -Info 'Click a line for its details.' -Book $book -Filters -OnSelect { param($line) New-MbtGuiLineDetails $line }
        $lines.Height = 420
        $parts += $lines
    }
    $parts += New-MbtGuiCommandLineCard -Task many -Job $g.Job
    Set-MbtGuiActions -Back $false -Label 'Start another task' -Secondary -OnClick { $g = $script:Gui; $g.S.Task = $null; $g.S.Sel = $null; $g.S.Step = 1; $g.Run = $null; $g.Job = $null; Show-MbtGuiPage }
    return (New-GuiStack $parts)
}

#endregion

#region Continue from the list of jobs --------------------------------------------------------------------------------

function Open-MbtGuiManyResume {
    <# Continue on a batch of the list of jobs: what is done and what is left first; the batch starts when Continue is pressed on that page. #>
    param([Parameter(Mandatory)]$Entry)
    $g = $script:Gui; $s = $g.S
    $plan = $script:Flows.many.IndexOf('mnPlan')
    $lost = { param($message) Show-MbtGuiDialog -Title 'This job cannot be read' -Body ([string]$message) -Buttons @(@{ Text = 'Close'; Accent = $true }) }
    & $g.Engine.ListProgress $s.WorkFolder ([string]$Entry.Batch) $true {
        param($now)
        if (-not $now) { & $lost 'Its folder or its file is not there any more.'; return }
        $s.Task = 'many'; $s.Sel = 'many'; $s.MnCsv = [string]$now.Csv; $s.MnParallel = [math]::Min(4, [math]::Max(1, [int]$now.Parallel))
        $s.MnWhat = $(if ($now.Mode -eq 'Export') { 'export' } elseif ($now.Mode -eq 'Copy') { 'copy' } else { 'import' })
        $g.MnBook.Load([MailboxTransferGui.LineRow[]]@($now.Lines))
        if ($now.SignInUser) { $s.AuthMode = 'user'; if (-not $s.Signed) { $s.Mailbox = [string]$now.SignInUser } }
        $s.Resume = @{ Entry = $Entry; Info = $null; Request = $null; Many = $now }
        $s.Step = $plan
        Show-MbtGuiPage
    }.GetNewClosure() $lost
}

function Build-MbtGuiManyResumePage {
    $g = $script:Gui; $s = $g.S; $now = $s.Resume.Many; $counts = $now.Counts
    $facts = @(@('List', [IO.Path]::GetFileName([string]$now.Csv)), @('Complete', "$(Format-MbtGuiCount $counts.Complete) of $(Format-MbtGuiCount $counts.Total)"))
    if ($counts.Partial + $counts.Running) { $facts += , @('Not finished', (Format-MbtGuiCount ($counts.Partial + $counts.Running))) }
    if ($counts.Failed) { $facts += , @('Failed', (Format-MbtGuiCount $counts.Failed)) }
    if ($counts.Pending) { $facts += , @('Not started', (Format-MbtGuiCount $counts.Pending)) }
    $left = New-GuiCard -Title 'The job' -Right (New-GuiPill 'Not finished' 'warn') -Content @((New-GuiText $now.Id 'Title'), (New-GuiFacts $facts), (New-GuiText 'Mailboxes at the same time' 'Label'), (New-MbtGuiManyParallelBox))
    $will = @()
    if ($counts.Complete) { $will += New-MbtGuiResumeList -Heading 'Already done, and not done again' -Icon check -Brush MbtSuccess -Lines @("$(Get-MbtGuiManyWord $counts.Complete) of the list") }
    $will += New-MbtGuiResumeList -Heading 'What is done now' -Icon play -Brush MbtBrandText -Lines @('The lines that were stopped go on where they were: only what is left.', 'The lines that failed are tried again.', 'Then come the lines that never started.')
    $needs = $now.SignInUser -and -not $s.Signed
    $right = @((New-GuiCard -Title 'When you press Continue' -Content $will))
    if ($now.SignInUser) { $right += New-MbtGuiSignInCard -Use many }
    $back = New-GuiButton -Text 'Back to the jobs' -Icon refresh -OnClick { $s = $script:Gui.S; $s.Resume = $null; $s.Task = $null; $s.Sel = $null; $s.Step = 1; Show-MbtGuiPage }
    Set-MbtGuiActions -Back $false -Left $back -Footer $(if ($needs) { "Sign in as $($now.SignInUser) first: the job was started with this account." } else { 'Nothing starts before you press Continue. Everything done so far is kept.' }) -Label 'Continue' -Icon play -Enabled (-not $needs) -OnClick { Start-MbtGuiManyRun -Resume $s.Resume.Many }
    return (New-GuiStack @((New-GuiText 'Resume this job' 'H2'), (New-GuiTwoColumns -Left $left -Right (New-GuiStack $right) -LeftWidth 380)))
}

#endregion
