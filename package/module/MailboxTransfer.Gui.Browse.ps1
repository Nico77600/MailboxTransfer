#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the browse card (dot-sourced by Start-MailboxTransferConsole.ps1).

.DESCRIPTION
    Folder tree with tri-state boxes, message list, reading pane, selection tray (MailboxTransfer.Gui.Browse.xaml). One instance per use (export,
    import source, open); it lives as long as the window, so a tick survives a trip to another page. The data comes from the engine adapter
    ($script:Gui.Engine: Roots, Children, Items, Preview), read asynchronously, a level or a page at a time, never a blocking spinner.

    A selection is exactly what the engine's selection file holds: a folder ticked as a whole (with the folders below it), a folder's own messages,
    or messages picked one by one. Get-MbtGuiSelection walks the tree and returns those entries and the totals (an unknown size is counted
    apart, never summed).

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

$script:BrowserOf = $null
$script:BrowseWired = $false

function Initialize-MbtGuiBrowseEvents {
    <# The two static events of the tree: a node is opened (read its children), a tick changed (tray and footer follow). #>
    if ($script:BrowseWired) { return }
    $script:BrowseWired = $true
    $script:BrowserOf = [Collections.Generic.Dictionary[MailboxTransferGui.FolderNode, hashtable]]::new()
    [MailboxTransferGui.FolderNode]::add_ExpandRequested([Action[MailboxTransferGui.FolderNode]] { param($node) Read-MbtGuiChildren $node })
    [MailboxTransferGui.FolderNode]::add_SelectionChanged([Action] { Update-MbtGuiBrowseTrays })
}

function Get-MbtGuiRootNode {
    param([MailboxTransferGui.FolderNode]$Node)
    while ($Node.Parent) { $Node = $Node.Parent }
    return $Node
}

function New-MbtGuiBrowser {
    <# Loads the card. Title, Info and Badge (a pill text) sit in its header; TrayEmpty is the text of an empty tray (Markup **bold**). #>
    param([Parameter(Mandatory)][string]$Name, [string]$Title = 'Browse', [string]$Info = 'Tick folders or messages. The reading pane shows what is inside.', [string]$Badge, [string]$TrayEmpty = 'Nothing ticked yet.', [string]$Kind = 'live', [string]$ModeKey)
    Initialize-MbtGuiBrowseEvents
    $xaml = Get-Content -LiteralPath (Join-Path $script:GuiRoot 'module\MailboxTransfer.Gui.Browse.xaml') -Raw
    $root = [Windows.Markup.XamlReader]::Parse($xaml)
    $c = @{}
    foreach ($n in 'BrowseTitle', 'BrowseInfo', 'BrowseBadge', 'FolderTree', 'ListTitle', 'ListNote', 'ListHeader', 'PickAll', 'MessageList', 'ListMore', 'ListEmpty', 'ReadingHeader', 'ReadSubject', 'ReadFrom', 'ReadDetails', 'ReadAttachment', 'ReadAttachmentText', 'ReadBody', 'ReadEmpty', 'TrayPanel', 'PeriodRow', 'PeriodDetail', 'ModeRow', 'ModeOptions', 'ModeNote', 'TreeNote') {
        $c[$n] = $root.FindName($n)
    }
    $c.BrowseTitle.Text = $Title
    $c.BrowseInfo.Text = $Info
    if ($Badge) { $c.BrowseBadge.Content = New-GuiPill $Badge '' }
    $roots = [Collections.ObjectModel.ObservableCollection[MailboxTransferGui.FolderNode]]::new()
    $rows = [Collections.ObjectModel.ObservableCollection[MailboxTransferGui.MessageRow]]::new()
    $c.FolderTree.ItemsSource = $roots
    $c.MessageList.ItemsSource = $rows
    $b = @{ Name = $Name; Root = $root; C = $c; Roots = $roots; Rows = $rows; Current = $null; Next = $null; TrayEmpty = $TrayEmpty; Kind = $Kind; Ready = $false; OnChange = $null; Loading = $false; Pending = 0; Reading = $null; NoPicks = $false; ModeKey = $ModeKey; TreeNotes = @{} }
    $script:Gui.Browsers[$Name] = $b

    Add-MbtGuiHandler $c.FolderTree 'SelectedItemChanged' { param($sender, $e) if ($e.NewValue) { Open-MbtGuiFolder $e.NewValue } }
    Add-MbtGuiHandler $c.MessageList 'SelectionChanged' { param($sender, $e) if ($sender.SelectedItem) { Show-MbtGuiMessage $b $sender.SelectedItem } }
    Add-MbtGuiHandler $c.PickAll 'Click' { param($sender, $e) if ($b.Current) { $b.Current.TickOwnOnly([bool]$sender.IsChecked); Sync-MbtGuiRows $b } }
    if ($ModeKey) { Update-MbtGuiModeRow $b }
    Update-MbtGuiTray $b
    return $b
}

function Get-MbtGuiSelectionMode {
    <# What the operator chose for a browser: all (everything, the default) or ticks (only what is ticked). A browser without the choice is always ticks. #>
    param([Parameter(Mandatory)]$Browser)
    $key = [string]$Browser.ModeKey
    if (-not $key) { return 'ticks' }
    $mode = [string]$script:Gui.S[$key]
    if ($mode -eq 'ticks') { return 'ticks' }
    return 'all'
}

function Set-MbtGuiTicksEnabled {
    <# With Everything chosen the tick boxes of the tree and of the message list are greyed and cannot be used (mouse or keyboard); the ticks themselves are kept for "Only what I tick". #>
    param([Parameter(Mandatory)]$Browser)
    $c = $Browser.C
    $off = [bool]($Browser.ModeKey -and (Get-MbtGuiSelectionMode $Browser) -eq 'all')
    $c.FolderTree.Tag = $(if ($off) { 'noticks' } else { $null })
    $c.MessageList.Tag = $(if ($off) { 'noticks' } else { $null })
    $c.PickAll.IsEnabled = -not $off
    $c.PickAll.Opacity = $(if ($off) { 0.35 } else { 1.0 })
}

function Update-MbtGuiModeRow {
    <# The two choices above the tree, "Everything (recommended)" and "Only what I tick", and the line that says what the ticks do now. #>
    param([Parameter(Mandatory)]$Browser)
    $c = $Browser.C
    if (-not $Browser.ModeKey) { $c.ModeRow.Visibility = 'Collapsed'; return }
    $c.ModeRow.Visibility = 'Visible'
    $mode = Get-MbtGuiSelectionMode $Browser
    $key = [string]$Browser.ModeKey
    $b = $Browser
    $state = $script:Gui.S
    $c.ModeOptions.Children.Clear()
    $all = New-GuiOption -Type Radio -Group ('mode-' + $Browser.Name) -Title 'Everything (recommended)' -Checked ($mode -eq 'all') -Margin '0,0,24,0' -OnChange { $state[$key] = 'all'; Update-MbtGuiModeRow $b; Update-MbtGuiBrowseTrays }.GetNewClosure()
    $some = New-GuiOption -Type Radio -Group ('mode-' + $Browser.Name) -Title 'Only what I tick' -Checked ($mode -eq 'ticks') -Margin '0' -OnChange { $state[$key] = 'ticks'; Update-MbtGuiModeRow $b; Update-MbtGuiBrowseTrays }.GetNewClosure()
    [Windows.Automation.AutomationProperties]::SetName($all, 'Everything')
    [Windows.Automation.AutomationProperties]::SetName($some, 'Only what I tick')
    $c.ModeOptions.Children.Add($all) | Out-Null; $c.ModeOptions.Children.Add($some) | Out-Null
    $c.ModeNote.Content = $null
    Set-MbtGuiTicksEnabled $Browser
}

function Set-MbtGuiBrowserRoots {
    <# Gives the browser its roots (one per location, or the PST / store). -Keep: a root that is already shown stays as it is, with its open folders, its ticks and the message being read. #>
    param([Parameter(Mandatory)]$Browser, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Roots, [switch]$Keep)
    $wanted = [Collections.Generic.List[object]]::new()
    foreach ($r in $Roots) {
        $same = if ($Keep) { $Browser.Roots | Where-Object { $_.Id -ceq $r.Id -and $_.Kind -eq $r.Kind -and $_.Name -ceq $r.Name } | Select-Object -First 1 } else { $null }
        $wanted.Add($(if ($same) { $same } else { $r }))
    }
    if ($Browser.Current -and -not $wanted.Contains((Get-MbtGuiRootNode $Browser.Current))) { Clear-MbtGuiBrowserList $Browser }
    if (-not $Keep) { $Browser.Roots.Clear() }
    foreach ($old in @($Browser.Roots)) { if (-not $wanted.Contains($old)) { [void]$Browser.Roots.Remove($old) } }
    for ($i = 0; $i -lt $wanted.Count; $i++) {
        $r = $wanted[$i]
        if ($i -lt $Browser.Roots.Count -and [object]::ReferenceEquals($Browser.Roots[$i], $r)) { continue }
        [void]$Browser.Roots.Remove($r)
        $script:BrowserOf[$r] = $Browser
        $Browser.Roots.Insert($i, $r)
        $r.IsExpanded = $true
    }
    foreach ($id in @($Browser.TreeNotes.Keys)) { if (-not @($wanted | Where-Object { $_.Id -ceq $id }).Count) { $Browser.TreeNotes.Remove($id) } }
    if (-not $Browser.Current) { Clear-MbtGuiBrowserList $Browser }
    Update-MbtGuiTreeNote $Browser
    Update-MbtGuiTray $Browser
}

function Clear-MbtGuiBrowserList {
    <# No folder is shown in the middle and no message at the right. #>
    param([Parameter(Mandatory)]$Browser)
    $c = $Browser.C
    $Browser.Current = $null; $Browser.Next = $null; $Browser.Reading = $null
    $Browser.Rows.Clear()
    $c.ListTitle.Text = ''; $c.ListHeader.Visibility = 'Collapsed'; $c.ListNote.Content = $null; $c.ListMore.Content = $null
    $c.ListEmpty.Visibility = 'Visible'; $c.ListEmpty.Text = 'Pick a folder on the left.'
    $c.ReadingHeader.Visibility = 'Collapsed'; $c.ReadBody.Text = ''; $c.ReadEmpty.Visibility = 'Visible'; $c.ReadEmpty.Text = 'Select a message to read it.'
}

function Update-MbtGuiTreeNote {
    <# Under the tree: what could not be listed, and why (Recoverable Items the service refuses, a mailbox without them). #>
    param([Parameter(Mandatory)]$Browser)
    $lines = foreach ($r in $Browser.Roots) { if ($Browser.TreeNotes.ContainsKey($r.Id)) { "**$($r.Name):** $($Browser.TreeNotes[$r.Id] -join ' ')" } }
    $Browser.C.TreeNote.Content = $(if (@($lines).Count) { New-GuiMessage -Kind warn -Icon warn -Text (@($lines) -join "`n") } else { $null })
}

function Set-MbtGuiTreeNote {
    param([Parameter(Mandatory)]$Browser, [Parameter(Mandatory)][MailboxTransferGui.FolderNode]$Root, [AllowEmptyCollection()][string[]]$Notes)
    if (@($Notes | Where-Object { $_ }).Count) { $Browser.TreeNotes[$Root.Id] = @($Notes) } else { $Browser.TreeNotes.Remove($Root.Id) }
    Update-MbtGuiTreeNote $Browser
}

function Sync-MbtGuiRecoverableNode {
    <# The folder Recoverable Items of an open root follows the option: added (read from the service) or taken out. The other folders, their ticks and the message being read are not touched. #>
    param([Parameter(Mandatory)]$Browser, [Parameter(Mandatory)][MailboxTransferGui.FolderNode]$Root)
    # a root that is not read yet gets the folder, or not, with its first level
    if ($Root.ChildrenNotRead) { return }
    $node = $Root.Children | Where-Object { $_.IsRecoverable } | Select-Object -First 1
    if (-not $script:Gui.S.RecoverableItems) {
        if ($node) {
            for ($n = $Browser.Current; $n; $n = $n.Parent) { if ([object]::ReferenceEquals($n, $node)) { Clear-MbtGuiBrowserList $Browser; break } }
            $Root.RemoveChild($node)
        }
        Set-MbtGuiTreeNote $Browser $Root @()
        return
    }
    if ($node) { return }
    $g = $script:Gui
    & $g.Engine.Children $Root {
        param($kids, $notes)
        # the option may have been changed again, or the root taken away, while the folder was read
        if (-not $g.S.RecoverableItems -or -not $Browser.Roots.Contains($Root) -or @($Root.Children | Where-Object { $_.IsRecoverable }).Count) { return }
        $found = $kids | Where-Object { $_.IsRecoverable } | Select-Object -First 1
        if ($found) { $Root.AddFirstChild($found); $found.IsExpanded = $true }
        Set-MbtGuiTreeNote $Browser $Root @($notes)
    }.GetNewClosure() {
        param($msg) Set-MbtGuiTreeNote $Browser $Root @("Recoverable Items were not read: $msg")
    }.GetNewClosure()
}

function Read-MbtGuiChildren {
    <# A node is opened and its children are not read yet: ask the engine for the level below. #>
    param([MailboxTransferGui.FolderNode]$Node)
    $b = $script:BrowserOf[(Get-MbtGuiRootNode $Node)]
    if (-not $b) { return }
    $g = $script:Gui
    $Node.Status = 'reading'
    $asked = [bool]$g.S.RecoverableItems
    & $g.Engine.Children $Node {
        param($kids, $notes)
        $Node.SetChildren([MailboxTransferGui.FolderNode[]]@($kids)); $Node.Status = $null
        if (-not $Node.IsRoot -or $b.Name -ne 'export') { return }
        Set-MbtGuiTreeNote $b $Node @($notes)
        if ([bool]$g.S.RecoverableItems -ne $asked) { Sync-MbtGuiRecoverableNode $b $Node }
    }.GetNewClosure() { param($msg) $Node.SetLoadFailed("Could not read the folders: $msg") }.GetNewClosure()
}

function Open-MbtGuiFolder {
    <# A folder is selected: read its first messages (a page at a time). #>
    param([MailboxTransferGui.FolderNode]$Node)
    $b = $script:BrowserOf[(Get-MbtGuiRootNode $Node)]
    if (-not $b) { return }
    $c = $b.C
    $b.Current = $Node; $b.Next = $null
    $b.Rows.Clear()
    $c.ReadingHeader.Visibility = 'Collapsed'; $c.ReadBody.Text = ''; $c.ReadEmpty.Visibility = 'Visible'; $c.ReadEmpty.Text = 'Select a message to read it.'
    if ($Node.IsRoot) {
        $c.ListTitle.Text = ''; $c.ListHeader.Visibility = 'Collapsed'; $c.ListNote.Content = $null
        $c.ListEmpty.Visibility = 'Visible'; $c.ListEmpty.Text = 'Pick a folder on the left.'
        return
    }
    $suffix = if ($Node.Count -gt 12) { ' ' + [char]0x00B7 + ' newest shown first' } else { '' }
    $c.ListTitle.Text = ('{0} {1} {2}{3}' -f $Node.Name, [char]0x00B7, (Format-MbtGuiQuantity $Node.Count 'item'), $suffix)
    $c.ListHeader.Visibility = 'Visible'
    $c.PickAll.Visibility = $(if ($b.NoPicks) { 'Collapsed' } else { 'Visible' })
    $c.ListEmpty.Visibility = 'Collapsed'
    $root = Get-MbtGuiRootNode $Node
    if ($root.HeadersOnly) {
        $c.ListNote.Content = New-GuiMessage -Kind warn -Icon warn -Text 'The subject, sender and text of these messages cannot be read before the export (Microsoft offers headers only for this archive). They show after the export.'
        $c.ListNote.Content.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    } else { $c.ListNote.Content = $null }
    Read-MbtGuiItems $b $Node
}

function Update-MbtGuiRowsOutsidePeriod {
    <# An export with a period: the messages listed whose date (the received date the list shows) is outside it are greyed and say so, so that what is seen is what goes. The days are whole days of the local time zone, both included. #>
    param($Browser)
    $g = $script:Gui
    $from = ''; $to = ''
    if ($Browser.Name -eq 'export' -and $g -and $g.ContainsKey('S') -and $g.S) {
        $p = Get-MbtGuiPeriod $g.S
        if ($p.Active) { $from = [string]$p.From; $to = [string]$p.To }
    }
    foreach ($r in $Browser.Rows) {
        $outside = $false
        if (($from -or $to) -and $null -ne $r.When) {
            $day = $r.When.ToLocalTime().ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
            $outside = ($from -and [string]::CompareOrdinal($day, $from) -lt 0) -or ($to -and [string]::CompareOrdinal($day, $to) -gt 0)
        }
        $r.OutsidePeriod = [bool]$outside
    }
}

function Read-MbtGuiItems {
    param($Browser, [MailboxTransferGui.FolderNode]$Node)
    $engine = $script:Gui.Engine
    $Browser.Loading = $true
    & $engine.Items $Node $Browser.Next {
        param($page)
        if ($Browser.Current -ne $Node) { return }
        $bw = $Browser; $nd = $Node
        foreach ($r in @($page.Rows)) {
            if ($Browser.NoPicks) { $r.CheckVisibility = 'Collapsed' }
            $r.SetCheckedQuietly((Test-MbtGuiRowTicked $nd $r))
            $r.Toggled = [Action[MailboxTransferGui.MessageRow]] { param($row) Set-MbtGuiRowTick $bw $row }.GetNewClosure()
            $Browser.Rows.Add($r)
        }
        $Browser.Next = $page.Next
        $Browser.Loading = $false
        Update-MbtGuiRowsOutsidePeriod $Browser
        $Browser.C.PickAll.IsChecked = $Node.OwnAll
        if ($page.Next) {
            $more = { Read-MbtGuiItems $bw $nd }.GetNewClosure()
            $Browser.C.ListMore.Content = New-GuiLink ("Load more ({0} left)" -f (Format-MbtGuiCount ([math]::Max(0, $Node.Count - $Browser.Rows.Count)))) $more
        } else { $Browser.C.ListMore.Content = $null }
        if ($Browser.Rows.Count -eq 0) { $Browser.C.ListEmpty.Visibility = 'Visible'; $Browser.C.ListEmpty.Text = 'No message in this folder.' }
        if ($page.Note) {
            $kind = [string](Get-MbtGuiProp $page 'NoteKind' 'warn')
            $Browser.C.ListNote.Content = New-GuiMessage -Kind $kind -Icon $kind -Text $page.Note
        }
    }.GetNewClosure() {
        param($msg)
        $Browser.Loading = $false
        $Browser.C.ListEmpty.Visibility = 'Visible'; $Browser.C.ListEmpty.Text = "The messages could not be read: $msg"
    }.GetNewClosure()
}

function Test-MbtGuiRowTicked {
    param([MailboxTransferGui.FolderNode]$Node, [MailboxTransferGui.MessageRow]$Row)
    return ($Node.OwnAll -or $Node.Picks.ContainsKey($Row.Id))
}

function Set-MbtGuiRowTick {
    <# A message box was (un)ticked in the list. #>
    param($Browser, [MailboxTransferGui.MessageRow]$Row)
    $node = $Browser.Current
    if (-not $node) { return }
    if ($node.OwnAll) {
        # the folder was ticked as a whole and one message is unticked: from now on the listed messages are the picks
        $node.TickOwnOnly($false)
        foreach ($r in $Browser.Rows) { if ($r.IsChecked -or $r -eq $Row) { } }
        foreach ($r in $Browser.Rows) { if ($r.Id -ne $Row.Id) { $node.Picks[$r.Id] = $r.SizeBytes; $node.PickRows[$r.Id] = $r.Tag } }
        $Browser.C.ListNote.Content = New-GuiMessage -Kind info -Icon info -Text 'Only the messages listed here stay ticked.'
        $Browser.C.ListNote.Content.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    } elseif ($Row.IsChecked) { $node.Picks[$Row.Id] = $Row.SizeBytes; $node.PickRows[$Row.Id] = $Row.Tag }
    else { [void]$node.Picks.Remove($Row.Id); [void]$node.PickRows.Remove($Row.Id) }
    $node.Refresh()
    Sync-MbtGuiRows $Browser
    [MailboxTransferGui.FolderNode]::Notify()
}

function Sync-MbtGuiRows {
    <# The boxes of the list follow the node (after a tick in the tree, or "select all"). #>
    param($Browser)
    $node = $Browser.Current
    if (-not $node) { return }
    foreach ($r in $Browser.Rows) { $r.SetCheckedQuietly((Test-MbtGuiRowTicked $node $r)) }
    $Browser.C.PickAll.IsChecked = $node.OwnAll
}

function Show-MbtGuiMessage {
    param($Browser, [MailboxTransferGui.MessageRow]$Row)
    $c = $Browser.C
    $node = $Browser.Current
    if ($Row.SubjectNa) {
        $c.ReadingHeader.Visibility = 'Collapsed'; $c.ReadBody.Text = ''
        $c.ReadEmpty.Visibility = 'Visible'; $c.ReadEmpty.Text = "Preview available after the export.`nMicrosoft gives only the size and the date of this item before the export."
        return
    }
    $c.ReadEmpty.Visibility = 'Collapsed'
    $c.ReadingHeader.Visibility = 'Visible'
    $c.ReadSubject.Text = $Row.Subject; $c.ReadFrom.Text = $Row.From
    $c.ReadDetails.Text = 'Reading the message...'; $c.ReadBody.Text = ''; $c.ReadAttachment.Visibility = 'Collapsed'
    $engine = $script:Gui.Engine
    $Browser.Reading = $Row
    & $engine.Preview $Row $node {
        param($p)
        # another message was picked while this one was read: its text is not shown
        if (-not [object]::ReferenceEquals($Browser.Reading, $Row)) { return }
        $c.ReadSubject.Text = $p.Subject
        $c.ReadFrom.Text = (@($(if ($p.From) { $p.From }), $(if ($p.Address -and $p.Address -ne $p.From) { "<$($p.Address)>" })) | Where-Object { $_ }) -join '  '
        $c.ReadDetails.Text = "To: $($p.To)`nReceived: $($p.Received)`nLocation: $($p.Location)`nDetails: $($p.Details)"
        $c.ReadBody.Text = $p.Body
        if ($p.Attachment) { $c.ReadAttachment.Visibility = 'Visible'; $c.ReadAttachmentText.Text = $p.Attachment } else { $c.ReadAttachment.Visibility = 'Collapsed' }
    }.GetNewClosure() { param($msg) if ([object]::ReferenceEquals($Browser.Reading, $Row)) { $c.ReadDetails.Text = "The message could not be read: $msg" } }.GetNewClosure()
}

#region Selection ---------------------------------------------------------------------------

function Get-MbtGuiSelection {
    <#
        What is ticked in a set of root nodes, as the engine's selection file holds it: Entries (a folder as a whole with the folders below it, a folder's
        own messages, or picked messages) and the totals. A folder of unknown size is counted apart (UnknownSize), never summed; a ticked folder whose
        subfolders are not read yet is flagged (SubtreeUnread), its totals are then a minimum.
    #>
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Roots)
    $entries = [Collections.Generic.List[object]]::new()
    $t = @{ Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false }
    $add = {
        param($node, $items, $bytes, $unknown)
        $t.Items += $items; $t.Folders++
        if ($unknown) { $t.UnknownSize++ } else { $t.Bytes += $bytes }
    }
    $walk = $null
    $walk = {
        param([MailboxTransferGui.FolderNode]$n)
        if ($n.IsRoot) { foreach ($k in $n.Children) { & $walk $k }; return }
        if ($n.Check -eq $true) {
            $items = 0L; $bytes = 0L; $unknown = $false
            foreach ($d in $n.Descendants()) {
                if ($d.Count -le 0) { continue }
                $items += $d.Count
                if ($d.SizeBytes -lt 0) { $unknown = $true } else { $bytes += $d.SizeBytes }
                if ($d.ChildrenNotRead) { $t.SubtreeUnread = $true }
            }
            if ($n.ChildrenNotRead) { $t.SubtreeUnread = $true }
            $entries.Add(@{ Node = $n; Kind = 'tree'; Items = $items }); & $add $n $items $bytes $unknown
            return
        }
        if ($n.Check -eq $null) {
            if ($n.OwnAll -and $n.Count -gt 0) { $entries.Add(@{ Node = $n; Kind = 'own'; Items = $n.Count }); & $add $n $n.Count $(if ($n.SizeBytes -ge 0) { $n.SizeBytes } else { 0 }) ($n.SizeBytes -lt 0) }
            elseif ($n.Picks.Count -gt 0) { $sum = 0L; foreach ($v in $n.Picks.Values) { $sum += $v }; $entries.Add(@{ Node = $n; Kind = 'picks'; Items = $n.Picks.Count }); & $add $n $n.Picks.Count $sum $false }
            foreach ($k in $n.Children) { if ($k.Id -ne "`0placeholder") { & $walk $k } }
        }
    }
    foreach ($r in $Roots) { & $walk $r }
    [pscustomobject]@{ Entries = $entries.ToArray(); Items = $t.Items; Bytes = $t.Bytes; Folders = $t.Folders; UnknownSize = $t.UnknownSize; SubtreeUnread = $t.SubtreeUnread }
}

function Get-MbtGuiBrowserEverything {
    <#
        Everything in the places a live browser shows (the locations ticked in "Where to look"): the places, and what is counted of their folders so far (a folder is counted when its level is read).
        Shaped like a selection (no entries: nothing is ticked), with Everything = $true.
    #>
    param([Parameter(Mandatory)]$Browser)
    $places = [Collections.Generic.List[object]]::new()
    $t = @{ Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; Unread = $false }
    foreach ($r in $Browser.Roots) {
        $kind = switch ([string]$r.Kind) { 'primary' { 'Primary' } 'archive' { 'Archive' } 'aux' { 'AuxArchive' } default { [string]$r.Kind } }
        $places.Add([pscustomobject]@{ Kind = $kind; Id = [string]$r.Id; Label = [string]$r.Name })
        foreach ($d in $r.Descendants()) {
            if ($d.ChildrenNotRead) { $t.Unread = $true }
            if ($d.IsRoot -or $d.Count -le 0) { continue }
            $t.Items += $d.Count; $t.Folders++
            if ($d.SizeBytes -lt 0) { $t.UnknownSize++ } else { $t.Bytes += $d.SizeBytes }
        }
    }
    [pscustomobject]@{ Everything = $true; Entries = @(); Places = $places.ToArray(); Items = $t.Items; Bytes = $t.Bytes; Folders = $t.Folders; UnknownSize = $t.UnknownSize; SubtreeUnread = $t.Unread }
}

function Get-MbtGuiPlacesText {
    <# "Primary + Archive": the places of an Everything selection, in words. #>
    param($Selection)
    # the auxiliary archives are part of the Archive
    $kinds = @(@($Selection.Places) | ForEach-Object { if ([string]$_.Kind -eq 'AuxArchive') { 'Archive' } else { [string]$_.Kind } } | Select-Object -Unique)
    return ($kinds -join ' + ')
}

function Format-MbtGuiEverythingText {
    <# What the tray and the footer say when Everything is chosen: the places, and the counts when known. #>
    param([Parameter(Mandatory)]$Selection)
    if (-not @($Selection.Places).Count) { return 'Everything is chosen, but no place is ticked in Where to look.' }
    $counts = if ($Selection.Items -gt 0) { " ($(Format-MbtGuiQuantity $Selection.Items 'item')$(if ($Selection.SubtreeUnread) { ' counted so far' }))" } else { '' }
    return ('**Everything:** {0}{1}' -f (Get-MbtGuiPlacesText $Selection), $counts)
}

function Test-MbtGuiSelectionEmpty {
    <# Nothing to go on with: no place for Everything (an auxiliary archive follows the Archive, it is no place of its own), no item for ticks. #>
    param($Selection)
    if ($Selection.PSObject.Properties['Everything'] -and $Selection.Everything) { return (@($Selection.Places | Where-Object { $_.Kind -ne 'AuxArchive' }).Count -eq 0) }
    return ($Selection.Items -le 0)
}

function Clear-MbtGuiSelection {
    param($Browser)
    foreach ($r in $Browser.Roots) { foreach ($k in @($r.Children)) { if ($k.Id -ne "`0placeholder") { $k.TickWholeFolder($false) } } }
    Sync-MbtGuiRows $Browser
}

function Update-MbtGuiTray {
    param($Browser)
    $p = $Browser.C.TrayPanel
    $p.Children.Clear()
    $sel = Get-MbtGuiSelection -Roots @($Browser.Roots)
    $ticked = [bool]($sel.Items -gt 0 -or $sel.Folders -gt 0)
    Set-MbtGuiTicksEnabled $Browser
    if ($Browser.ModeKey -and (Get-MbtGuiSelectionMode $Browser) -eq 'all') {
        # Everything: the ticks are kept but not used, and the tray says so
        $t = New-GuiText $(if ($Browser.Kind -eq 'live') { (Format-MbtGuiEverythingText (Get-MbtGuiBrowserEverything $Browser)) } elseif ($Browser.ContainsKey('EverythingText') -and $Browser.EverythingText) { $Browser.EverythingText } else { $Browser.TrayEmpty }) 'Body' -NoWrap; $t.FontSize = 13; $t.VerticalAlignment = 'Center'
        $p.Children.Add($t) | Out-Null
        $Browser.C.ModeNote.Content = $(if ($ticked) { New-GuiMessage -Kind info -Icon info -Text "**Your ticks are ignored while Everything is chosen** ($(Format-MbtGuiQuantity $sel.Folders 'folder') ticked, $(Format-MbtGuiQuantity $sel.Items 'item')). Choose **Only what I tick** to use them." } else { $null })
        if ($Browser.Name -eq 'export') { Update-MbtGuiPeriodRow $Browser }
        return
    }
    if ($Browser.ModeKey) { $Browser.C.ModeNote.Content = $null }
    if ($sel.Items -gt 0 -or $sel.Folders -gt 0) {
        $txt = '**{0}** in {1} {2} {3}' -f (Format-MbtGuiQuantity $sel.Items 'item'), (Format-MbtGuiQuantity $sel.Folders 'folder'), [char]0x00B7, (Format-MbtGuiSelectionSize $sel)
        if ($sel.SubtreeUnread) { $txt += ' (folders below are counted as you open them)' }
        $t = New-GuiText $txt 'Body' -NoWrap; $t.FontSize = 13; $t.VerticalAlignment = 'Center'
        $p.Children.Add($t) | Out-Null
        $clear = New-GuiButton -Text 'Clear' -Small -OnClick { Clear-MbtGuiSelection $Browser }.GetNewClosure()
        $clear.Margin = [Windows.Thickness]::new(14, 0, 0, 0)
        $p.Children.Add($clear) | Out-Null
    } else {
        $t = New-GuiText $Browser.TrayEmpty 'Muted' -NoWrap; $t.FontSize = 13
        $p.Children.Add($t) | Out-Null
    }
    # the browser of an export also says the period under the selection
    if ($Browser.Name -eq 'export') { Update-MbtGuiPeriodRow $Browser }
}

function Update-MbtGuiBrowseTrays {
    <# A tick changed anywhere: the trays, and the page's primary button and footer. #>
    $g = $script:Gui
    foreach ($b in $g.Browsers.Values) { Update-MbtGuiTray $b }
    if ($g.OnSelectionChanged) { & $g.OnSelectionChanged }
}

#endregion

# SIG # Begin signature block
# MIImFgYJKoZIhvcNAQcCoIImBzCCJgMCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCN4vkvCcUVGE3k
# +cHJ/wkYmhzOw0VfcawmoBhk2h0OxKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCDczJlez/sC
# s660tcIxjFJG9BMsBysxOdXrV8JEbsX8UTANBgkqhkiG9w0BAQEFAASCAgAcC2BY
# C0jTKrlnHrlVRrRQRhLDQumND9vT/TwOfEJcu/BdGdCwIDRbm92EyQtFw2nRRSHe
# fpii/TU36cU3+iaShpHUHChNvdU5+N2t7ArnaCISVt8qvbuZlaw7mc2JOk/0m6So
# HkrVP25a4kJiLfEmy74XHAXQYJ9cYfNlRkXSoTD4uPzsI+AWiCYoVK9/YDbJAsSG
# RCIwjnUDktABPjoOgUrvkQCo/AMdqX40Q5r6gHkPbpHe9Kq2Aw1ierdLekOUIb99
# rICljj5fjrBystHL9Qc5NYumt0zqJ1MIPSAAT2XgYt5trlbil5lk1tJ7IZbOGpE2
# iTSkZWX3fBQv0HEnto2vDwPWfFrvn91hKrvhEE/DxHl6NYzMUay+xplAyeJxPvk3
# ubgPSP4FlB9PVeDQ7YRCyYeArJJG8JP9+UwfekWPgjB+o3nVgt3rsrG/KTDFVyzz
# mOKwsKTFpgBGbTJD+AHIPxSe5TWqobjYfIzqpS0UPf60hd7JQcEz/+IR5A4lEWDI
# H0P84D3oQKh2UNamr4SukolzhnlAMFHQO5CKSaXU8rs7F0hTc2JHlBtK3mcG3l/y
# V+rAimzBcTf3M4mOXsmLIrDto3KqOeqtyeSPDNCzMsS4gb+Db71ovQixDbdW9qlg
# vefBFnABbC7ytSQzHKsJrFyJ2s13cDv8FOPowaGCFLowghS2BgorBgEEAYI3AwMB
# MYIUpjCCFKIGCSqGSIb3DQEHAqCCFJMwghSPAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQg5qnQcm+HwHOG/HV4kWMYLx/ZkjC0St5GtXkwCzV+VcUCCEeYSu77xLpB
# GA8yMDI2MTIwOTEyMzQxOVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjA5MTIzNDE5WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgOf6j4sk23ZcCu5zCpPVJjTOVjpuT
# AaSkzMSig9zeYHowgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRGMEQCIHxqgGcabWjE
# zXpoJpXm7cZxQCHoT5VWGL7pnQThNX4lAiB1ew+jheToUhBHcKQyONCBSFkvGBdh
# UJ+oEzVKTK6qtg==
# SIG # End signature block
