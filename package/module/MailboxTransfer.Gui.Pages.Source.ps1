#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - the pages Import, Check and repair a PST, Open (dot-sourced by Start-MailboxTransferConsole.ps1).

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

#region Source (PST or store) ---------------------------------------------------------------------------------

function Open-MbtGuiSource {
    <# Checks a PST or a store at once, read only, and gives its tree to the browser. Use: import or open. #>
    param([ValidateSet('import', 'open')][string]$Use)
    $g = $script:Gui; $s = $g.S
    $kind = if ($Use -eq 'import') { $s.ImSrc } else { $s.OpSrc }
    $path = if ($Use -eq 'import') { $s.ImPath } else { $s.OpPath }
    $browser = Get-MbtGuiBrowser $Use
    if ([string]::IsNullOrWhiteSpace($path)) { return }
    # a PST or .eml files to import: the folders are what is chosen, not single messages (the engine takes folders: -IncludeFolder)
    $browser.NoPicks = ($Use -eq 'import' -and $kind -in 'pst', 'eml')
    if ($Use -eq 'import') { $s.ImChecking = $true; $s.ImInfo = $null; $s.ImAgain = $false; $s.ImNoLimit = $false } else { $s.OpInfo = $null }
    Set-MbtGuiBrowserRoots -Browser $browser -Roots @()
    Show-MbtGuiPage
    & $g.Engine.OpenSource $kind $path {
        param($info)
        if ($Use -eq 'import') {
            if (Get-MbtGuiProp $info 'Damaged' $false) { $info.Ok = $true; $info.Level = 'warn'; $info.Message += ' The import repairs it into a copy first, and imports everything that can be read.' }
            $s.ImInfo = $info; $s.ImChecking = $false
        } else { $s.OpInfo = $info }
        if ($info.Ok -and @($info.Roots).Count) {
            Set-MbtGuiBrowserRoots -Browser $browser -Roots @($info.Roots)
            if ($Use -eq 'import') { $browser.TrayEmpty = "Nothing ticked: **everything will be imported** ($(Format-MbtGuiQuantity $info.Items 'item'), $(Format-MbtGuiBytes $info.Bytes))."; $browser.EverythingText = "**Everything** will be imported ($(Format-MbtGuiQuantity $info.Items 'item'), $(Format-MbtGuiBytes $info.Bytes))."; Update-MbtGuiTray $browser }
        }
        Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg)
        $m = ConvertTo-MbtGuiMessage $msg
        $bad = [pscustomobject]@{ Ok = $false; Level = 'bad'; Message = $m.Text; Items = 0; Bytes = 0; Roots = @(); Tech = $m.Tech }
        if ($Use -eq 'import') { $s.ImInfo = $bad; $s.ImChecking = $false } else { $s.OpInfo = $bad }
        Show-MbtGuiPage
    }.GetNewClosure() ($Use -eq 'import')
}

function New-MbtGuiSourceCheckMessage {
    param($Info, [bool]$Checking)
    if ($Checking) { return (New-GuiMessage -Kind info -Icon clock -Text 'Checking the file. This only reads.') }
    if (-not $Info) { return $null }
    $k = switch ($Info.Level) { 'ok' { 'ok' } 'warn' { 'warn' } 'bad' { 'bad' } default { 'info' } }
    $after = @()
    if ($Info.PSObject.Properties['Tech'] -and $Info.Tech) { $after = @(New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $Info.Tech 'Small'))) }
    return (New-GuiMessage -Kind $k -Icon $(switch ($k) { 'ok' { 'check' } 'bad' { 'x' } default { 'warn' } }) -Text $Info.Message -After $after)
}

function New-MbtGuiSourceCard {
    <# Radio PST / store, path, result of the check. Use: import or open. #>
    param([ValidateSet('import', 'open')][string]$Use)
    $g = $script:Gui; $s = $g.S
    $kindKey = if ($Use -eq 'import') { 'ImSrc' } else { 'OpSrc' }; $pathKey = if ($Use -eq 'import') { 'ImPath' } else { 'OpPath' }
    $pstOk = ($Use -eq 'open') -or (Get-MbtGuiCapability 'PstImport')
    $content = [Collections.Generic.List[object]]::new()
    $pstTitle = if ($pstOk) { 'A PST file' } else { 'A PST file (coming in this version)' }
    $content.Add((New-GuiOption -Type Radio -Group src -Title $pstTitle -Hint $(if ($Use -eq 'import') { 'One file, or the first of several parts (-002, -003 ... are found by themselves).' } else { 'One file. The parts of a split PST are opened one by one.' }) -Checked ($s[$kindKey] -eq 'pst') -Disabled:(-not $pstOk) -Margin '0' -OnChange { $s[$kindKey] = 'pst'; $s[$pathKey] = ''; Set-MbtGuiBrowserRoots -Browser (Get-MbtGuiBrowser $Use) -Roots @(); if ($Use -eq 'import') { $s.ImInfo = $null } else { $s.OpInfo = $null }; Show-MbtGuiPage }.GetNewClosure()))
    $content.Add((New-GuiOption -Type Radio -Group src -Title 'An export store' -Hint 'A folder made by Browse and export.' -Checked ($s[$kindKey] -eq 'store') -OnChange { $s[$kindKey] = 'store'; $s[$pathKey] = ''; Set-MbtGuiBrowserRoots -Browser (Get-MbtGuiBrowser $Use) -Roots @(); if ($Use -eq 'import') { $s.ImInfo = $null } else { $s.OpInfo = $null }; Show-MbtGuiPage }.GetNewClosure()))
    if ($Use -eq 'import') {
        $emlOk = Get-MbtGuiCapability 'EmlImport'
        $content.Add((New-GuiOption -Type Radio -Group src -Title $(if ($emlOk) { 'A folder of EML files' } else { 'A folder of EML files (coming in this version)' }) -Hint 'One .eml file per message. The folders below it become folders of the mailbox.' -Checked ($s[$kindKey] -eq 'eml') -Disabled:(-not $emlOk) -OnChange { $s[$kindKey] = 'eml'; $s[$pathKey] = ''; Set-MbtGuiBrowserRoots -Browser (Get-MbtGuiBrowser $Use) -Roots @(); $s.ImInfo = $null; $s.TgtMode = 'new'; Show-MbtGuiPage }.GetNewClosure()))
    }
    $isPst = $s[$kindKey] -eq 'pst'
    $isEml = $s[$kindKey] -eq 'eml'
    $srcLabel = if ($isPst) { 'PST file' } elseif ($isEml) { 'EML folder' } else { 'Store folder' }
    $content.Add((New-GuiText $srcLabel 'Label'))
    $content.Add((New-MbtGuiBrowseFolderRow -Value $s[$pathKey] -Kind $(if ($isPst) { 'File' } else { 'Folder' }) -Title $srcLabel -Filter 'PST files (*.pst)|*.pst|All files (*.*)|*.*' -Automation 'Source' -OnChange { param($v) if ($v -and $v -ne $s[$pathKey]) { $s[$pathKey] = $v; Open-MbtGuiSource -Use $Use } }.GetNewClosure()))
    $info = if ($Use -eq 'import') { $s.ImInfo } else { $s.OpInfo }
    $checking = ($Use -eq 'import') -and $s.ImChecking
    $m = New-MbtGuiSourceCheckMessage $info $checking
    if ($m) { $content.Add($m) }
    if ($isPst -and $Use -eq 'import') {
        $line = [Windows.Controls.WrapPanel]::new(); $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        $t = New-GuiText 'The import repairs a damaged PST into a copy. ' 'Small'; $t.Margin = [Windows.Thickness]::new(0, 0, 4, 0)
        $line.Children.Add($t) | Out-Null
        $lk = New-GuiLink 'Check and repair it yourself' { $s.Task = 'repair'; $s.Sel = 'repair'; $s.Step = $script:Flows.repair.IndexOf('rpFrom'); if ($s.ImPath) { $s.RpPath = $s.ImPath }; Show-MbtGuiPage }; $lk.FontSize = 12
        $line.Children.Add($lk) | Out-Null
        $content.Add($line)
    }
    $title = if ($Use -eq 'import') { 'Source' } else { 'File or store' }
    return (New-GuiCard -Title $title -Content $content.ToArray())
}

#endregion

#region Import ----------------------------------------------------------------------------------------------------

function Build-MbtGuiImportFromPage {
    $g = $script:Gui; $s = $g.S
    $browser = Get-MbtGuiBrowser 'import'
    $left = New-GuiStack @((New-MbtGuiSourceCard -Use import))
    # a first import: one folder first is the safest way to see the result before the whole file
    $left.Children.Add((New-GuiMessage -Kind info -Icon info -Text '**First time?** Try one small folder first (**Only what I tick**): look at the result in the mailbox, then import the rest. Nothing is ever imported twice.')) | Out-Null
    $left.Children.Add((New-MbtGuiTerms -Terms 'PST file', 'Export store', 'EML file')) | Out-Null
    if ($s.ImSrc -in 'pst', 'eml') {
        $what = if ($s.ImSrc -eq 'pst') { 'a PST' } else { 'a folder of EML files' }
        $left.Children.Add((New-GuiMessage -Kind info -Icon info -Text "**Everything imports the whole of $what.** Choose **Only what I tick** to import only the folders you tick: a ticked folder takes the folders below it. Single messages are not chosen here; the folders the tick leaves out are not created.")) | Out-Null
    }
    $right = [Windows.Controls.Grid]::new()
    Update-MbtGuiModeRow $browser
    Update-MbtGuiTray $browser
    if ($s.ImInfo -and $s.ImInfo.Ok -and @($s.ImInfo.Roots).Count) { Place-MbtGuiBrowser $browser $right }
    else {
        $ico = New-GuiIcon pst 22 'MbtBrandText'; $ico.HorizontalAlignment = 'Center'
        $t1 = New-GuiText $(if ($s.ImInfo -and $s.ImInfo.Ok) { 'What this file holds is known once it is repaired. Everything that can be read is imported.' } else { 'Pick the PST file or the export. It is checked at once, and you can look inside.' }) 'Muted'; $t1.TextAlignment = 'Center'; $t1.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
        $body = New-GuiStack @($ico, $t1); $body.Margin = [Windows.Thickness]::new(10, 60, 10, 60)
        $right = New-GuiCard -Title 'What is inside' -Content @($body)
    }
    $ok = [bool]($s.ImInfo -and $s.ImInfo.Ok)
    Set-MbtGuiActions -Footer 'Pick what to import. The file is checked first.' -Label 'Continue to the mailbox' -Enabled $ok -OnClick { Move-MbtGuiStep 1 }
    $stack = New-GuiFillPage -Title 'What do you want to import?' -Columns (New-GuiTwoColumns -Left $left -Right $right -Fill)
    return $stack
}

function Test-MbtGuiSourceHasDeletedItems {
    <# Does the export store or the PST being imported hold a top folder named Recoverable Items? (The import puts it in a normal folder.) #>
    $s = $script:Gui.S
    if ($s.Task -ne 'import' -or -not $s.ImInfo) { return $false }
    $info = $s.ImInfo
    $roots = if ($info -is [Collections.IDictionary]) { if ($info.Contains('Roots')) { $info['Roots'] } } elseif ($info.PSObject.Properties['Roots']) { $info.Roots }
    foreach ($r in @($roots)) {
        foreach ($n in @($r.Descendants())) { if ($n.Name -eq 'Recoverable Items') { return $true } }
    }
    return $false
}

function Get-MbtGuiImportTarget {
    <# The mailbox an import writes into, as shown everywhere: the address on the Exchange Server, the other mailbox opened by its address, or the signed-in one. #>
    $s = $script:Gui.S
    if ($s.ImDest -eq 'onprem') { return [string]$s.ExAddress }
    if ($s.ImShared) { return [string]$s.ImShared }
    return [string]$s.Mailbox
}

function Get-MbtGuiWindowsAccount {
    <# The Windows account that signs in to an Exchange Server: the one running the console (the fake engine of the pictures sets a contoso one in WinAccount). #>
    $s = $script:Gui.S
    $set = [string](Get-MbtGuiProp $s 'WinAccount' '')
    if ($set) { return $set }
    # as the command line names it: under runas /netonly the account that signs in to Exchange is the network one, not the one of the session
    if (-not (Get-MbtGuiProp $script:Gui 'RunningAccount' $null)) {
        $name = "$env:USERDOMAIN\$env:USERNAME"
        try {
            if (-not ('MailboxTransfer.WindowsLogon' -as [type]) -and (Get-Command Initialize-MbtEngine -ErrorAction SilentlyContinue)) { Initialize-MbtEngine }
            if ('MailboxTransfer.WindowsLogon' -as [type]) { $name = [MailboxTransfer.WindowsLogon]::RunningAccount($true) }
        } catch { Write-Verbose "running account: $_" }
        $script:Gui.RunningAccount = $name
    }
    return [string]$script:Gui.RunningAccount
}

function Test-MbtGuiExchangeTarget {
    <# What is wrong with the Exchange Server and the address typed, in plain words; empty when both look right (the connection itself is checked on Verify). #>
    $s = $script:Gui.S
    $server = ([string]$s.ExServer).Trim()
    if (-not $server) { return 'Type the name of the Exchange Server, for instance mail.contoso.com (the name used for Outlook on the web).' }
    if ($server -match '^http://') { return 'The server must be reached over https: type its name only (mail.contoso.com), or an address that starts with https://.' }
    if ($server -match '\s') { return 'The server name cannot contain a space.' }
    $address = ([string]$s.ExAddress).Trim()
    if (-not $address) { return 'Type the e-mail address of the mailbox to fill (its primary SMTP address).' }
    if ($address -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return "'$address' is not an e-mail address." }
    return ''
}

function New-MbtGuiImportDestinationCard {
    <# The first question of the To page: is the mailbox in Microsoft 365 or on an Exchange Server of the organisation? #>
    $s = $script:Gui.S
    $cloud = New-GuiOption -Type Radio -Group imdest -Title 'In Microsoft 365 (Exchange Online)' -Hint 'The usual case: the mailbox is in the cloud. You sign in with a Microsoft 365 account.' -Checked ($s.ImDest -ne 'onprem') -Margin '0' -OnChange { if ($s.ImDest -ne 'cloud') { $s.ImDest = 'cloud'; $s.ExProblem = ''; Show-MbtGuiPage } }.GetNewClosure()
    $onprem = New-GuiOption -Type Radio -Group imdest -Title 'On an Exchange Server of your organisation (on-premises)' -Hint 'Exchange 2016, 2019 or Subscription Edition, in your own servers. No Microsoft 365 sign-in: the Windows account running this console signs in to Exchange.' -Checked ($s.ImDest -eq 'onprem') -OnChange { if ($s.ImDest -ne 'onprem') { $s.ImDest = 'onprem'; Show-MbtGuiPage } }.GetNewClosure()
    $what = New-GuiMore -Summary 'Not sure?' -Content @((New-GuiText 'Open the mailbox in Outlook on the web. If the address in the browser starts with outlook.office.com or outlook.cloud.microsoft, the mailbox is in Microsoft 365. If it is a name of your company (mail.contoso.com/owa), it is on an Exchange Server: that name is the server to type below. Ask your Exchange administrator when in doubt.' 'Hint'))
    return (New-GuiCard -Title 'Where is the mailbox?' -Content @($cloud, $onprem, $what))
}

function New-MbtGuiExchangeServerCard {
    <# The Exchange Server, the address of the mailbox and how the Windows account reaches it. Plain words: what each choice means and who sets it up. #>
    $s = $script:Gui.S
    $account = Get-MbtGuiWindowsAccount
    $items = [Collections.Generic.List[object]]::new()
    $items.Add((New-GuiText 'Exchange Server' 'Label'))
    $items.Add((New-GuiTextBox -Text $s.ExServer -Automation 'Exchange Server' -OnChange { param($x, $e) $s.ExServer = $x.Text.Trim() }.GetNewClosure()))
    $items.Add((New-GuiText 'The name used for Outlook on the web, for instance mail.contoso.com. The tool adds /EWS/Exchange.asmx (Exchange Web Services).' 'Hint'))
    $items.Add((New-GuiText 'Mailbox to fill' 'Label'))
    $items.Add((New-GuiTextBox -Text $s.ExAddress -Automation 'Mailbox address' -OnChange { param($x, $e) $s.ExAddress = $x.Text.Trim() }.GetNewClosure()))
    $items.Add((New-GuiText 'Its e-mail address (primary SMTP address), for instance alex@contoso.com.' 'Hint'))
    $items.Add((New-GuiText 'How the tool may open it' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group exacc -Title 'Impersonation (recommended)' -Hint 'A service account given the ApplicationImpersonation role by an Exchange administrator, limited to the mailboxes to fill. One right for all of them; set up once (Setup guide, chapter 12).' -Checked ($s.ExAccess -ne 'FullAccess') -OnChange { $s.ExAccess = 'Impersonation' }.GetNewClosure()))
    $items.Add((New-GuiOption -Type Radio -Group exacc -Title 'Full Access on this mailbox' -Hint 'The account was given Full Access on this mailbox (Add-MailboxPermission). Simple for one or two mailboxes. A right just given can take some time to apply.' -Checked ($s.ExAccess -eq 'FullAccess') -OnChange { $s.ExAccess = 'FullAccess' }.GetNewClosure()))
    $items.Add((New-GuiMessage -Kind info -Icon shield -Text "**Signs in as $account** (Kerberos, else NTLM). To use another account, close the console and start it again as that account (Shift + right-click, Run as different user). No password is typed or kept here."))
    if ($s.ExProblem) { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text $s.ExProblem)) }
    $items.Add((New-GuiText 'The connection and the right to open the mailbox are checked on the next page, before anything is written.' 'Hint'))
    return (New-GuiCard -Title 'Exchange Server' -Info 'on-premises' -Content $items.ToArray())
}

function New-MbtGuiExchangeCheckRow {
    <# The line of the Exchange Server on Verify: grey while the check runs, green once it signed in and opened the mailbox, red when it could not. #>
    $s = $script:Gui.S
    $who = Get-MbtGuiWindowsAccount
    $how = if ($s.ExAccess -eq 'FullAccess') { 'Full Access' } else { 'impersonation' }
    switch ($s.PlanState) {
        'ok' { return (New-MbtGuiCheckRow -State ok -Text "Exchange Server $($s.ExServer)" -Detail "$who opens $($s.ExAddress) ($how)") }
        'error' { return (New-MbtGuiCheckRow -State bad -Text "Exchange Server $($s.ExServer)" -Detail 'see the message above: the server, the address or the right of the account') }
        default { return (New-MbtGuiCheckRow -State wait -Text "Exchange Server $($s.ExServer)" -Detail "the check signs in as $who and opens $($s.ExAddress)") }
    }
}

function Build-MbtGuiImportToPage {
    $g = $script:Gui; $s = $g.S
    $onprem = $s.ImDest -eq 'onprem'
    $left = if ($onprem) { New-GuiStack @((New-MbtGuiExchangeServerCard)) } else { New-GuiStack @((New-MbtGuiSignInCard 'import')) }
    $right = if ($s.Signed -or $onprem) {
        $items = [Collections.Generic.List[object]]::new()
        if ($onprem) { $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**Into a mailbox of the Exchange Server.** Its Primary mailbox, or its Archive (In-Place archive) when it has one.')) }
        elseif ($s.AuthMode -eq 'app') { $items.Add((New-MbtGuiSharedMailboxSection -Use import)) }
        else { $items.Add((New-GuiMessage -Kind info -Icon shield -Text "**Into your own mailbox, $($s.Mailbox).** A sign-in as you writes only into your mailbox: its Primary mailbox or its Archive. To write into another mailbox, sign in as the application (Setup).")) }
        $items.Add((New-GuiText 'Part of the mailbox' 'Label'))
        $locs = @($s.Locations | Where-Object { $_.Kind -in 'Primary', 'Archive' })
        if ($onprem) { $locs = @([pscustomobject]@{ Kind = 'Primary'; Label = 'Primary mailbox'; Hint = 'The mailbox itself: what the user sees in Outlook.' }, [pscustomobject]@{ Kind = 'Archive'; Label = 'Archive'; Hint = 'The In-Place archive of the mailbox. It must be enabled first (Enable-Mailbox -Archive).' }) }
        elseif ($s.ImShared) { $locs = @([pscustomobject]@{ Kind = 'Primary'; Label = "Primary mailbox of $($s.ImShared)"; Hint = 'The primary mailbox. Its archive is not reached by its address.' }) }
        if (-not $locs.Count) { $locs = @([pscustomobject]@{ Kind = 'Primary'; Label = 'Primary mailbox'; Hint = '' }, [pscustomobject]@{ Kind = 'Archive'; Label = 'Archive'; Hint = '' }) }
        $over = $false
        foreach ($l in $locs) {
            $kind = $l.Kind; $hint = [string]$l.Hint
            if ($l.PSObject.Properties['Quota'] -and $l.Quota -and $s.ImInfo -and $kind -eq $s.TgtLoc) {
                $free = [double]$l.Quota - [double]$l.Used
                if ($s.ImInfo.Bytes -gt $free) { $hint = "$(Format-MbtGuiBytes $l.Used) of $(Format-MbtGuiBytes $l.Quota) used. Importing $(Format-MbtGuiBytes $s.ImInfo.Bytes) would exceed the quota."; $over = $true }
            }
            $items.Add((New-GuiOption -Type Radio -Group loc -Title $l.Label -Hint $hint -Checked ($s.TgtLoc -eq $kind) -OnChange { $s.TgtLoc = $kind; Show-MbtGuiPage }.GetNewClosure()))
        }
        if ($over) { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text '**This will probably not fit.** Microsoft refuses items once a mailbox is full; the import then waits for room. Choose another place, or free some room first.')) }
        $items.Add((New-GuiText 'Folder' 'Label'))
        if (-not $s.TgtName) { $stem = if ($s.ImPath) { [IO.Path]::GetFileNameWithoutExtension($s.ImPath) } else { 'export' }; $s.TgtName = "Imported $stem $((Get-Date).ToString('yyyy-MM-dd'))" }
        $newOpt = New-GuiOption -Type Radio -Group tm -Title 'A new folder (recommended)' -Hint 'Everything goes under one new folder. Easy to find, easy to move or delete later.' -Checked ($s.TgtMode -eq 'new') -Margin '0' -OnChange { $s.TgtMode = 'new'; Show-MbtGuiPage }
        $items.Add($newOpt)
        if ($s.TgtMode -eq 'new') {
            $name = New-GuiTextBox -Text $s.TgtName -Automation 'Folder name' -OnChange { param($x, $e) $s.TgtName = $x.Text }
            $name.Margin = [Windows.Thickness]::new(30, 6, 0, 0)
            $items.Add($name)
            $nameProblem = Test-MbtGuiFolderName $s.TgtName
            if ($nameProblem) { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text $nameProblem)) }
        }
        $items.Add((New-GuiOption -Type Radio -Group tm -Title 'The same folder names' -Hint $(if ($s.ImSrc -eq 'eml') { 'Not for EML files: they always go under one folder.' } else { 'Items are added to folders with the same names. Existing items are left alone. Duplicates are possible.' }) -Checked ($s.TgtMode -eq 'same') -Disabled:($s.ImSrc -eq 'eml') -OnChange { $s.TgtMode = 'same'; Show-MbtGuiPage }))
        $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**Nothing is deleted. Nothing is overwritten.** The import only adds items. A folder is never renamed.'))
        if (Test-MbtGuiSourceHasDeletedItems) {
            $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**This source holds deleted items (Recoverable Items).** They are put in a normal folder named **Restored deleted items** (inside your new folder if you chose one), never back into Recoverable Items. They come back as ordinary items of that folder.'))
        }
        $mapBtn = New-GuiButton -Text 'Use a mapping file...' -Small -Icon open -OnClick { $f = Select-MbtGuiFile -Title 'Mapping file' -Filter 'Mapping (*.psd1;*.json)|*.psd1;*.json'; if ($f) { $s.Mapping = $f; Show-MbtGuiPage } }
        $mapLine = if ($s.Mapping) { New-GuiText "Mapping file: $($s.Mapping)" 'Small' } else { New-GuiText 'For renaming folders while importing (source path to target path). Optional.' 'Hint' }
        $more = @($mapBtn, $mapLine)
        if ($s.ImSrc -eq 'pst') {
            $more += New-GuiOption -Type Check -Title 'Repair a damaged PST file' -Hint 'The repair writes a copy on this computer, and the copy is imported, then deleted. It needs as much disk space as the file. Your file is never changed. Without this box, a damaged file is left out.' -Checked $s.ImRepair -OnChange { param($x, $e) $s.ImRepair = [bool]$x.IsChecked }.GetNewClosure()
            $more += New-GuiOption -Type Check -Title 'Import again what is already in the mailbox' -Hint 'The tool remembers what it imported from each PST and does not send it twice. Tick this when it was deleted from the mailbox.' -Checked $s.ImAgain -OnChange { param($x, $e) $s.ImAgain = [bool]$x.IsChecked }.GetNewClosure()
            $more += New-GuiOption -Type Check -Title 'Leave out the messages another PST has already given' -Hint 'Two PST files of the same person often hold the same messages. Without this box they are imported twice, and counted.' -Checked $s.ImSkipTwins -OnChange { param($x, $e) $s.ImSkipTwins = [bool]$x.IsChecked }.GetNewClosure()
        }
        if ($s.ImSrc -ne 'eml' -and $s.TgtLoc -eq 'Archive' -and $s.ImDest -ne 'onprem') { $more += New-MbtGuiNoLimitOption }
        $items.Add((New-GuiMore -Summary 'More options' -Content $more -Open:($s.ImAgain -or $s.ImSkipTwins -or $s.ImNoLimit -or -not $s.ImRepair)))
        New-GuiCard -Title 'Where to import' -Info (Get-MbtGuiImportTarget) -Content $items.ToArray()
    } else {
        $t = New-GuiText 'Sign in to choose the mailbox.' 'Muted'; $t.TextAlignment = 'Center'; $t.Margin = [Windows.Thickness]::new(10, 40, 10, 40)
        New-GuiCard -Title 'Where to import' -Content @($t)
    }
    $footer = if ($onprem) { 'Type the server and the mailbox, then choose where in it the items go.' } elseif ($s.Signed) { 'Choose the mailbox and where in it the items go.' } else { 'Sign in first.' }
    Set-MbtGuiActions -Footer $footer -Label 'Continue to Verify' -Enabled ($s.Signed -or $onprem) -OnClick {
        if ($s.ImDest -eq 'onprem') {
            $s.ExProblem = Test-MbtGuiExchangeTarget
            if ($s.ExProblem) { Show-MbtGuiPage; return }
            $s.ExServer = ([string]$s.ExServer).Trim(); $s.ExAddress = ([string]$s.ExAddress).Trim()
        }
        if ($s.TgtMode -eq 'new' -and (Test-MbtGuiFolderName $s.TgtName)) { Show-MbtGuiPage } else { Move-MbtGuiStep 1 }
    }
    $left.Children.Add((New-MbtGuiTerms -Terms $(if ($onprem) { @('Exchange Server', 'Primary mailbox', 'Archive', 'Impersonation', 'Full Access') } else { @('Exchange Online', 'Primary mailbox', 'Archive', 'Sign-in as you', 'Application sign-in') }))) | Out-Null
    return (New-GuiStack @((New-GuiText 'Into which mailbox?' 'H2'), (New-MbtGuiImportDestinationCard), (New-GuiTwoColumns -Left $left -Right $right)))
}

function New-MbtGuiImportConfirmCard {
    <# "Before anything is written": the target, the volume, what the import does, and ONE box that says exactly what and where. Start stays grey until it is ticked. #>
    param([long]$Bytes, [string]$ItemsQuantity, [bool]$SizeUnknown)
    $g = $script:Gui; $s = $g.S
    $mid = [char]0x00B7
    $mailbox = Get-MbtGuiImportTarget
    $where = if ($s.TgtLoc -eq 'Archive' -and -not ($s.ImShared -and $s.ImDest -ne 'onprem')) { 'Archive' } else { 'Primary' }
    $folderText = if ($s.TgtMode -eq 'new') { "new folder $($s.TgtName)" } else { 'folders with the same names' }
    $target = [Windows.Controls.Border]::new(); $target.CornerRadius = [Windows.CornerRadius]::new(8); $target.Padding = [Windows.Thickness]::new(14, 10, 14, 12); $target.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    Set-MbtGuiResource $target ([Windows.Controls.Border]::BackgroundProperty) 'MbtAccentSoft'
    $eyebrow = New-GuiText 'INTO' 'Small' -NoWrap; $eyebrow.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $eyebrow ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtBrandText'
    $big = New-GuiText $mailbox 'Big' -NoWrap; $big.FontSize = 22
    $line = [Windows.Controls.StackPanel]::new(); $line.Orientation = 'Horizontal'; $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $pill = New-GuiPill $where 'run'; $pill.Margin = [Windows.Thickness]::new(0, 0, 10, 0)
    $fi = New-GuiIcon folder 14; $fi.Margin = [Windows.Thickness]::new(0, 0, 6, 0)
    $ft = New-GuiText $(if ($s.TgtMode -eq 'new') { "in a new folder named **$($s.TgtName)**" } else { 'in the folders that have the same names' }) 'Body'; $ft.VerticalAlignment = 'Center'
    $line.Children.Add($pill) | Out-Null; $line.Children.Add($fi) | Out-Null; $line.Children.Add($ft) | Out-Null
    $target.Child = (New-GuiStack @($eyebrow, $big, $line))
    $volume = if ($SizeUnknown) { "$ItemsQuantity" } else { "$ItemsQuantity $mid $(Format-MbtGuiBytes $Bytes)" }
    $vol = New-GuiText $volume 'Big'; $vol.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
    $sub = New-GuiText 'will be added to this mailbox.' 'Hint'; $sub.Margin = [Windows.Thickness]::new(0)
    $warn = New-GuiMessage -Kind warn -Icon shield -Text '**Adds only.** Nothing is deleted or overwritten. This tool cannot undo an import: you would delete the items yourself.'
    $claim = "I checked: add $ItemsQuantity to $mailbox $mid $where $mid $folderText"
    $box = New-GuiOption -Type Check -Title $claim -Checked $s.Confirmed -Margin '0,12,0,0' -OnChange {
        param($x, $e)
        $s.Confirmed = [bool]$x.IsChecked
        $s.ConfirmKey = $(if ($s.Confirmed) { Get-MbtGuiPlanKey } else { '' })
        Update-MbtGuiPrimary -Enabled ($s.Confirmed -and $s.PlanState -eq 'ok') -Footer (Get-MbtGuiPlanFooter)
    }.GetNewClosure()
    $box.FontWeight = [Windows.FontWeights]::SemiBold
    $frame = [Windows.Controls.Border]::new(); $frame.BorderThickness = [Windows.Thickness]::new(1); $frame.CornerRadius = [Windows.CornerRadius]::new(8); $frame.Padding = [Windows.Thickness]::new(12, 0, 12, 12); $frame.Margin = [Windows.Thickness]::new(0, 14, 0, 0)
    Set-MbtGuiResource $frame ([Windows.Controls.Border]::BorderBrushProperty) 'AccentFillColorDefaultBrush'
    $frame.Child = $box
    return (New-GuiCard -Title 'Before anything is written' -Content @($target, $vol, $sub, $warn, $frame))
}

function Build-MbtGuiImportPlanPage {
    $g = $script:Gui; $s = $g.S
    $info = $s.ImInfo
    [void](Get-MbtGuiBrowser 'import')
    $sel = Get-MbtGuiTaskSelection
    $items = if ($sel.Items -gt 0) { $sel.Items } else { [long]$info.Items }
    $bytes = if ($sel.Items -gt 0) { $sel.Bytes } else { [long]$info.Bytes }
    $sizeUnknown = ($sel.Items -gt 0 -and $sel.UnknownSize -gt 0 -and $bytes -le 0)
    $damaged = $s.ImSrc -eq 'pst' -and (Get-MbtGuiProp $info 'Damaged' $false)
    $itemsQuantity = if ($damaged) { 'everything that can be read' } elseif ($sel.Items -gt 0) { Format-MbtGuiSelectionItems $sel -WithNoun } else { Format-MbtGuiQuantity $items 'item' }
    $g.ImportTotals = @{ Items = $items; Bytes = $bytes }
    $target = if ($s.TgtMode -eq 'new') { $s.TgtName } else { 'the same folder names' }
    $steps = @('Check the PST files again.', "Create the folders under **$target**.", "Send $itemsQuantity, one by one, into the mailbox.", 'For any item Microsoft does not answer for, look in the folder and decide by itself.', 'Final check of the whole job.')
    if ($damaged) { $steps[0] = 'Repair the PST file into a copy.' }
    elseif ($s.ImSrc -eq 'store') { $steps[0] = 'Check the export store again.' }
    elseif ($s.ImSrc -eq 'eml') { $steps[0] = 'Read the .eml files.' }
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $eta = Get-MbtGuiPlanEta -Task import -Bytes $bytes
    $sizeText = if ($sizeUnknown) { 'size unknown before the check' } elseif ($sel.Items -gt 0) { Format-MbtGuiSelectionSize $sel } else { Format-MbtGuiBytes $bytes }
    $srcText = "$([IO.Path]::GetFileName($s.ImPath)) ($(if ($sel.Items -gt 0) { "$itemsQuantity chosen, " })$sizeText$(if ($info -and $info.PSObject.Properties['Parts'] -and $info.Parts) { ", $(Format-MbtGuiQuantity $info.Parts 'part')" }))"
    $etaText = if ($sizeUnknown) { 'depends on the size of the folders chosen; the check below counts it' } else { "**$($eta.Text)**" }
    $facts = New-GuiFacts @(@('From', $srcText), @('Into', "$(Get-MbtGuiImportTarget) $([char]0x00B7) $($s.TgtLoc) mailbox$(if ($s.ImDest -eq 'onprem') { " $([char]0x00B7) Exchange Server $($s.ExServer)" })"), @('Time', (New-GuiText $etaText 'Body')))
    $warn = New-GuiMessage -Kind warn -Icon clock -Text $(if ($s.ImDest -eq 'onprem') { '**This can be a long job.** The speed depends on the Exchange Server and its load. You can stop and continue as often as you like; items already done are skipped.' } else { '**This is a long job.** Microsoft accepts only 1 to 3 GiB per hour into one mailbox, whatever the speed of your PC or network. You can stop and continue as often as you like; items already done are skipped.' })
    $g.PlanHolder = [Windows.Controls.ContentControl]::new(); $g.PlanHolder.Content = New-MbtGuiPlanStateMessage
    $sourceRow = if ($damaged) { New-MbtGuiCheckRow -State wait -Text 'The PST file is damaged' -Detail "$(Format-MbtGuiBytes $info.Bytes); what it holds is known after the repair" } elseif ($info -and $info.Ok) { New-MbtGuiCheckRow -State ok -Text $(if ($s.ImSrc -eq 'pst') { 'The PST file opens' } else { 'The source is clean' }) -Detail $(if ($info.PSObject.Properties['Parts'] -and $info.Parts) { "$(Format-MbtGuiQuantity $info.Parts 'part'), $(Format-MbtGuiBytes $info.Bytes)" } else { Format-MbtGuiBytes $info.Bytes }) } else { New-MbtGuiCheckRow -State bad -Text 'The source is not checked' -Detail 'go back to From' }
    $roomRow = $null
    $loc = @($s.Locations | Where-Object { $_.Kind -eq $s.TgtLoc -and $_.PSObject.Properties['Quota'] -and $_.Quota })
    if ($loc.Count -and -not $s.ImShared -and $s.ImDest -ne 'onprem') {
        $fits = ($bytes -le ([double]$loc[0].Quota - [double]$loc[0].Used))
        $roomRow = New-MbtGuiCheckRow -State $(if ($fits) { 'ok' } else { 'bad' }) -Text $(if ($fits) { 'The mailbox has room' } else { 'The mailbox is probably too small' }) -Detail "$($s.TgtLoc): $(Format-MbtGuiBytes $loc[0].Used) of $(Format-MbtGuiBytes $loc[0].Quota) used"
    }
    $accessRow = if ($s.ImDest -eq 'onprem') { $g.AccessHolder = [Windows.Controls.ContentControl]::new(); $g.AccessHolder.Content = New-MbtGuiExchangeCheckRow; $g.AccessHolder } else { New-MbtGuiSignInCheckRow }
    $checks = New-GuiCard -Title 'Checks' -Content @($g.PlanHolder, $accessRow, $sourceRow, $roomRow)
    $left = New-GuiStack @($checks, (New-GuiCard -Title 'What will be done' -Content @($ol, $facts, $warn)))
    $before = New-GuiCard -Title 'Before you start' -Content @((New-GuiText ([char]0x2022 + '  Keep the PC plugged in and awake (the console does this for you).') 'Body'), (New-GuiText ([char]0x2022 + '  The source files must stay where they are until the end.') 'Body'), (New-MbtGuiSleepInfo))
    $right = New-GuiStack @((New-MbtGuiImportConfirmCard -Bytes $bytes -ItemsQuantity $itemsQuantity -SizeUnknown $sizeUnknown), $before)
    $key = Get-MbtGuiPlanKey
    if ($s.PlanKey -ne $key) { $s.PlanState = 'idle'; $s.PlanKey = $key; Start-MbtGuiPlanCheck }
    if ($s.ConfirmKey -ne $key) { $s.Confirmed = $false; $s.ConfirmKey = '' }
    $mailbox = Get-MbtGuiImportTarget
    Set-MbtGuiActions -Footer (Get-MbtGuiPlanFooter) -Label "Start the import into $mailbox" -Icon play -Enabled ($s.Confirmed -and $s.PlanState -eq 'ok') -OnClick { Start-MbtGuiRun }
    return (New-GuiStack @((New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right $right -LeftWidth 520) -Task import -Include @('conc', 'retry', 'reconcile', 'tries', 'awake'))))
}

#endregion

#region An Exchange Server (on-premises) as the source of an export or a copy ---------------------------------------------------

function Get-MbtGuiSourceReady {
    <# The mailbox that is read can be looked into: the sign-in to Microsoft 365 is made, or the Exchange Server is connected. #>
    $s = $script:Gui.S
    if (Get-MbtGuiSourceOnPrem) { return [bool]$s.SrcConnected }
    if (Get-MbtGuiCopyCloudRequirement) { return $false }
    return [bool]$s.Signed
}

function Get-MbtGuiSourceAccount {
    <# The Windows account that signs in to the Exchange Server that is read: the one typed, or the one running the console. #>
    $s = $script:Gui.S
    if ($s.SrcAccount -eq 'other' -and ([string]$s.SrcUser).Trim()) { return ([string]$s.SrcUser).Trim() }
    return (Get-MbtGuiWindowsAccount)
}

function Test-MbtGuiExchangeSourceInput {
    <# What is wrong with what was typed for the Exchange Server that is read, in plain words; empty when it looks right (the connection itself is made by Connect). #>
    $g = $script:Gui; $s = $g.S
    $server = ([string]$s.SrcServer).Trim()
    if (-not $server) { return 'Type the name of the Exchange Server, for instance mail.contoso.com (the name used for Outlook on the web).' }
    if ($server -match '^http://') { return 'The server must be reached over https: type its name only (mail.contoso.com), or an address that starts with https://.' }
    if ($server -match '\s') { return 'The server name cannot contain a space.' }
    $address = ([string]$s.SrcAddress).Trim()
    if (-not $address) { return 'Type the e-mail address of the mailbox to read (its primary SMTP address).' }
    if ($address -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return "'$address' is not an e-mail address." }
    if ($s.SrcAccount -eq 'other') {
        $user = ([string]$s.SrcUser).Trim()
        if (-not $user) { return 'Type the account, like CONTOSO\svc-mailboxtransfer or svc-mailboxtransfer@contoso.com.' }
        if ($user.StartsWith('-')) { return 'The account cannot start with a dash.' }
        $secure = Get-MbtGuiProp $g 'SrcPassword' $null
        if ($secure -isnot [securestring] -or $secure.Length -eq 0) { return 'Type the password of the account. It stays in the memory of this console and is never saved.' }
    }
    return ''
}

function Clear-MbtGuiSourceBrowse {
    <# Nothing of the mailbox that was looked at stays: no selection, no folders, no locations. #>
    $g = $script:Gui; $s = $g.S
    $g.ExportSelection = [pscustomobject]@{ Entries = @(); Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false }
    if ($g.Browsers.ContainsKey('export')) { Set-MbtGuiBrowserRoots -Browser $g.Browsers['export'] -Roots @() }
    $s.Locations = @(); $s.LocationChecked = @{}; $s.ArchiveState = $null; $s.PlanState = 'idle'; $s.Confirmed = $false
}

function Set-MbtGuiSourceKind {
    <# The first question of the From page: the mailbox is in Microsoft 365, or on an Exchange Server of the organisation. #>
    param([Parameter(Mandatory)][ValidateSet('cloud', 'onprem')][string]$Kind)
    $g = $script:Gui; $s = $g.S
    if ($s.SrcKind -eq $Kind) { return }
    $s.SrcKind = $Kind
    $s.SrcProblem = ''; $s.SrcTech = ''; $s.SrcConnecting = $false
    if ($s.SrcConnected) { $s.SrcConnected = $false; try { & $g.Engine.ExchangeDisconnect } catch { Write-Verbose "disconnect: $_" } }
    Clear-MbtGuiSourceBrowse
    if ($Kind -eq 'cloud' -and $s.Signed) { Read-MbtGuiLocations }
    Show-MbtGuiPage
}

function Start-MbtGuiExchangeSourceConnect {
    <# Connect: signs in to the Exchange Server as the account, opens the mailbox, and looks up whether it has an archive. Nothing is changed in the mailbox. #>
    $g = $script:Gui; $s = $g.S
    $s.SrcServer = ([string]$s.SrcServer).Trim(); $s.SrcAddress = ([string]$s.SrcAddress).Trim()
    $problem = Test-MbtGuiExchangeSourceInput
    if ($problem) { $s.SrcProblem = $problem; $s.SrcTech = ''; Show-MbtGuiPage; return }
    $s.SrcProblem = ''; $s.SrcTech = ''; $s.SrcConnecting = $true; $s.SrcConnected = $false
    Clear-MbtGuiSourceBrowse
    $user = if ($s.SrcAccount -eq 'other') { ([string]$s.SrcUser).Trim() } else { '' }
    $password = $null
    if ($user) { $password = $g.SrcPassword; $g.SrcPasswordFor = "$user|" + (Get-MbtGuiServerHost $s.SrcServer).ToLowerInvariant() }
    Show-MbtGuiPage
    & $g.Engine.ExchangeConnect $s.SrcServer $s.SrcAddress $s.SrcAccess $user $password {
        param($info)
        $s.SrcConnecting = $false; $s.SrcConnected = $true; $s.SrcWho = [string]$info.Account
        $s.Locations = @($info.Locations); $s.ArchiveState = $info.Archive; $s.LocationChecked = @{}
        foreach ($l in $s.Locations) { $s.LocationChecked[$l.Kind] = $true }
        Sync-MbtGuiLocationRoots
        Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg)
        $s.SrcConnecting = $false; $s.SrcConnected = $false
        $s.SrcProblem = [string]$msg; $s.SrcTech = ''
        Show-MbtGuiPage
    }.GetNewClosure()
}

function New-MbtGuiSourceKindCard {
    <# The first question of the From page of an export and of a copy: is the mailbox in Microsoft 365 or on an Exchange Server of the organisation? #>
    $s = $script:Gui.S
    $cloud = New-GuiOption -Type Radio -Group srckind -Title 'In Microsoft 365 (Exchange Online)' -Hint 'The usual case: the mailbox is in the cloud. You sign in with a Microsoft 365 account.' -Checked ($s.SrcKind -ne 'onprem') -Margin '0' -OnChange { Set-MbtGuiSourceKind 'cloud' }.GetNewClosure()
    $onprem = New-GuiOption -Type Radio -Group srckind -Title 'On an Exchange Server of your organisation (on-premises)' -Hint 'Exchange 2016, 2019 or Subscription Edition, in your own servers. No Microsoft 365 sign-in: a Windows account signs in to Exchange.' -Checked ($s.SrcKind -eq 'onprem') -OnChange { Set-MbtGuiSourceKind 'onprem' }.GetNewClosure()
    $what = New-GuiMore -Summary 'Not sure?' -Content @((New-GuiText 'Open the mailbox in Outlook on the web. If the address in the browser starts with outlook.office.com or outlook.cloud.microsoft, the mailbox is in Microsoft 365. If it is a name of your company (mail.contoso.com/owa), it is on an Exchange Server: that name is the server to type below. Ask your Exchange administrator when in doubt.' 'Hint'))
    return (New-GuiCard -Title 'Where is the mailbox?' -Content @($cloud, $onprem, $what))
}

function New-MbtGuiExchangeSourceCard {
    <# The Exchange Server that is read: connected (what it is connected as, Disconnect), or the fields and Connect. Plain words: what each choice means and who sets it up. #>
    $g = $script:Gui; $s = $g.S
    $items = [Collections.Generic.List[object]]::new()
    $hostName = Get-MbtGuiServerHost $s.SrcServer
    $how = if ($s.SrcAccess -eq 'FullAccess') { 'Full Access' } else { 'impersonation' }
    if ($s.SrcConnected) {
        $items.Add((New-GuiFacts @(@('Server', $hostName), @('Mailbox', [string]$s.SrcAddress), @('Signed in as', [string]$s.SrcWho), @('Access', $how))))
        $items.Add((New-GuiMessage -Kind ok -Icon check -Text "Connected. **$($s.SrcWho)** opens **$($s.SrcAddress)** on $hostName ($how). Nothing is changed in the mailbox."))
        $out = New-GuiButton -Text 'Disconnect' -Small -Icon x -OnClick {
            try { & $g.Engine.ExchangeDisconnect } catch { Write-Verbose "disconnect: $_" }
            $s.SrcConnected = $false; $s.SrcWho = ''; Clear-MbtGuiSourceBrowse; Show-MbtGuiPage
        }.GetNewClosure()
        $out.Margin = [Windows.Thickness]::new(0, 10, 0, 0); $out.HorizontalAlignment = 'Left'
        $items.Add($out)
        return (New-GuiCard -Title 'Exchange Server' -Right (New-GuiPill 'Connected' 'ok') -Content $items.ToArray())
    }
    $account = Get-MbtGuiWindowsAccount
    $items.Add((New-GuiText 'Exchange Server' 'Label'))
    $items.Add((New-GuiTextBox -Text $s.SrcServer -Automation 'Exchange Server' -OnChange { param($x, $e) $s.SrcServer = $x.Text.Trim() }.GetNewClosure()))
    $items.Add((New-GuiText 'The name used for Outlook on the web, for instance mail.contoso.com. The tool adds /EWS/Exchange.asmx (Exchange Web Services).' 'Hint'))
    $items.Add((New-GuiText 'Mailbox to read' 'Label'))
    $items.Add((New-GuiTextBox -Text $s.SrcAddress -Automation 'Mailbox address' -OnChange { param($x, $e) $s.SrcAddress = $x.Text.Trim() }.GetNewClosure()))
    $items.Add((New-GuiText 'Its e-mail address (primary SMTP address), for instance alex@contoso.com.' 'Hint'))
    $items.Add((New-GuiText 'Sign in as' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group srcacc -Title 'The Windows account running this console' -Hint "$account (Kerberos, else NTLM). No password is typed or kept here." -Checked ($s.SrcAccount -ne 'other') -OnChange { $s.SrcAccount = 'windows'; Show-MbtGuiPage }.GetNewClosure()))
    $items.Add((New-GuiOption -Type Radio -Group srcacc -Title 'Another account' -Hint 'A service account of the Exchange administrator. Its password stays in the memory of this console and is never saved: the console asks for it again when you continue such a job.' -Checked ($s.SrcAccount -eq 'other') -OnChange { $s.SrcAccount = 'other'; Show-MbtGuiPage }.GetNewClosure()))
    if ($s.SrcAccount -eq 'other') {
        $items.Add((New-GuiText 'Account' 'Label'))
        $items.Add((New-GuiTextBox -Text $s.SrcUser -Automation 'Account' -OnChange { param($x, $e) $s.SrcUser = $x.Text.Trim() }.GetNewClosure()))
        $items.Add((New-GuiText 'Password' 'Label'))
        $items.Add((New-GuiPasswordBox -Automation 'Password' -OnChange { param($x, $e) $g.SrcPassword = $x.SecurePassword }.GetNewClosure()))
        $typed = Get-MbtGuiProp $g 'SrcPassword' $null
        if ($typed -is [securestring] -and $typed.Length -gt 0) { $items.Add((New-GuiText 'A password is typed. Type it again to change it.' 'Hint')) }
    }
    $items.Add((New-GuiText 'How the tool may open it' 'Label'))
    $items.Add((New-GuiOption -Type Radio -Group srcaccess -Title 'Impersonation (recommended)' -Hint 'A service account given the ApplicationImpersonation role by an Exchange administrator, limited to the mailboxes to read. One right for all of them; set up once (Setup guide, chapter 12).' -Checked ($s.SrcAccess -ne 'FullAccess') -OnChange { $s.SrcAccess = 'Impersonation' }.GetNewClosure()))
    $items.Add((New-GuiOption -Type Radio -Group srcaccess -Title 'Full Access on this mailbox' -Hint 'The account was given Full Access on this mailbox (Add-MailboxPermission). Reading needs no write right. A right just given can take some time to apply.' -Checked ($s.SrcAccess -eq 'FullAccess') -OnChange { $s.SrcAccess = 'FullAccess' }.GetNewClosure()))
    if ($s.SrcProblem) { $items.Add((New-GuiMessage -Kind bad -Icon x -Text ([string]$s.SrcProblem))) }
    $connect = New-GuiButton -Text $(if ($s.SrcConnecting) { 'Connecting...' } else { 'Connect to the Exchange Server' }) -Accent -Icon key -Disabled:([bool]$s.SrcConnecting) -OnClick { Start-MbtGuiExchangeSourceConnect }
    $connect.Margin = [Windows.Thickness]::new(0, 12, 8, 0); $connect.HorizontalAlignment = 'Left'
    $items.Add($connect)
    $items.Add((New-GuiText 'The tool signs in to Exchange Web Services and opens the mailbox. Nothing is changed in it.' 'Hint'))
    return (New-GuiCard -Title 'Exchange Server' -Info 'on-premises' -Content $items.ToArray())
}

function New-MbtGuiExchangeSourceCheckRow {
    <# The line of the Exchange Server that is read, on Verify: grey while the check runs, green once the plan is valid, red when it could not be. #>
    $s = $script:Gui.S
    $server = Get-MbtGuiServerHost $s.SrcServer
    $who = Get-MbtGuiSourceAccount
    $how = if ($s.SrcAccess -eq 'FullAccess') { 'Full Access' } else { 'impersonation' }
    switch ($s.PlanState) {
        'ok' { return (New-MbtGuiCheckRow -State ok -Text "Exchange Server $server" -Detail "$who opens $($s.SrcAddress) ($how)") }
        'error' { return (New-MbtGuiCheckRow -State bad -Text "Exchange Server $server" -Detail 'see the message above: the server, the address or the right of the account') }
        default { return (New-MbtGuiCheckRow -State wait -Text "Exchange Server $server" -Detail "the check signs in as $who and opens $($s.SrcAddress)") }
    }
}

function Show-MbtGuiSourcePasswordDialog {
    <# The console asks again for the password of the account that reads the Exchange Server of a job that is continued: it is never saved. OnSecret runs once the password is typed. #>
    param([Parameter(Mandatory)][string]$User, [Parameter(Mandatory)][string]$Server, [Parameter(Mandatory)][scriptblock]$OnSecret, [string]$Problem = '')
    $g = $script:Gui
    $g.SrcPasswordTyped = $null
    $box = New-GuiPasswordBox -Automation 'Password' -OnChange { param($x, $e) $g.SrcPasswordTyped = $x.SecurePassword }.GetNewClosure()
    $parts = @((New-GuiText "This job reads the Exchange Server **$(Get-MbtGuiServerHost $Server)** as **$User**. Its password is never saved: type it again to continue." 'Body'), $box)
    if ($Problem) { $parts += New-GuiMessage -Kind warn -Icon warn -Text $Problem }
    $body = New-GuiStack $parts
    $ask = {
        $typed = Get-MbtGuiProp $g 'SrcPasswordTyped' $null
        if ($typed -isnot [securestring] -or $typed.Length -eq 0) { Show-MbtGuiSourcePasswordDialog -User $User -Server $Server -OnSecret $OnSecret -Problem 'Type the password to continue.'; return }
        $g.SrcPassword = $typed; $g.SrcPasswordFor = "$User|" + (Get-MbtGuiServerHost $Server).ToLowerInvariant(); $g.SrcPasswordTyped = $null
        & $OnSecret
    }.GetNewClosure()
    Show-MbtGuiDialog -Title 'Password of the account' -Body $body -Buttons @(@{ Text = 'Cancel' }, @{ Text = 'Continue'; Accent = $true; Action = $ask })
}

#endregion

#region Check and repair a PST ---------------------------------------------------------------------------------------

function Start-MbtGuiPstCheck {
    <# As soon as a file is chosen: the check runs, read only; its result shows on this page. #>
    $g = $script:Gui; $s = $g.S
    if ([string]::IsNullOrWhiteSpace($s.RpPath)) { return }
    $s.RpChecking = $true; $s.RpCheck = $null
    if (-not $s.RpDest) {
        $dir = Split-Path $s.RpPath -Parent; $stem = [IO.Path]::GetFileNameWithoutExtension($s.RpPath)
        $s.RpDest = [IO.Path]::Combine($dir, "$stem.repaired.pst")
    }
    Show-MbtGuiPage
    $asked = $s.RpPath
    & $g.Engine.CheckPst $asked {
        param($r) if ($s.RpPath -ne $asked) { return }; $s.RpCheck = $r; $s.RpChecking = $false; Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg) if ($s.RpPath -ne $asked) { return }; $m = ConvertTo-MbtGuiMessage $msg; $s.RpCheck = [pscustomobject]@{ Failed = $true; Message = $m.Text; Tech = $m.Tech }; $s.RpChecking = $false; Show-MbtGuiPage
    }.GetNewClosure()
}

function Set-MbtGuiRepairKind {
    <# One file, or a folder of files: what was picked for the other one is forgotten. #>
    param([Parameter(Mandatory)][ValidateSet('file', 'folder')][string]$Kind)
    $s = $script:Gui.S
    if ($s.RpKind -eq $Kind) { return }
    $s.RpKind = $Kind; $s.RpPath = ''; $s.RpDest = ''; $s.RpCheck = $null; $s.RpCount = $null; $s.RpChecking = $false
    Show-MbtGuiPage
}

function Start-MbtGuiPstCount {
    <# A folder was chosen: its PST files are counted, none is opened. #>
    $g = $script:Gui; $s = $g.S
    if ([string]::IsNullOrWhiteSpace($s.RpPath)) { return }
    $s.RpChecking = $true; $s.RpCount = $null
    # the copies go beside the folder; the root of a disk has nothing beside it: the folder is asked for
    $folder = [IO.Path]::TrimEndingDirectorySeparator($s.RpPath)
    if (-not $s.RpDest -and (Split-Path $folder -Parent)) { $s.RpDest = "$folder-repaired" }
    Show-MbtGuiPage
    $asked = $s.RpPath
    & $g.Engine.CountPst $asked {
        param($r) if ($s.RpPath -ne $asked) { return }; $s.RpCount = $r; $s.RpChecking = $false; Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg) if ($s.RpPath -ne $asked) { return }; $m = ConvertTo-MbtGuiMessage $msg; $s.RpCount = [pscustomobject]@{ Failed = $true; Message = $m.Text; Tech = $m.Tech }; $s.RpChecking = $false; Show-MbtGuiPage
    }.GetNewClosure()
}

function Get-MbtGuiPstFolderCount {
    <# The number and the size of the PST files of the folder, or nothing while they are not known. #>
    param([hashtable]$S)
    if ($S.RpCount -and -not $S.RpCount.PSObject.Properties['Failed']) { return $S.RpCount }
}

function New-MbtGuiRepairKindCard {
    $s = $script:Gui.S
    return (New-GuiCard -Title 'What to check' -Content @(
            (New-GuiOption -Type Radio -Group rpkind -Title 'One PST file' -Hint 'The result shows here, problem by problem.' -Checked ($s.RpKind -eq 'file') -OnChange { Set-MbtGuiRepairKind 'file' }),
            (New-GuiOption -Type Radio -Group rpkind -Title 'A folder of PST files' -Hint 'All the files of the folder and of its subfolders, in one job. One report says what each file needs.' -Checked ($s.RpKind -eq 'folder') -OnChange { Set-MbtGuiRepairKind 'folder' })))
}

function New-MbtGuiBulletList {
    param([string[]]$Lines)
    foreach ($line in $Lines) { $t = New-GuiText ([char]0x2022 + '  ' + $line) 'Body'; $t.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $t }
}

function Build-MbtGuiRepairFolderPage {
    <# From, for a folder: the folder, and what it holds. #>
    $s = $script:Gui.S
    $count = Get-MbtGuiPstFolderCount $s
    $row = New-MbtGuiBrowseFolderRow -Value $s.RpPath -Kind Folder -Title 'Folder of the PST files' -Automation 'Folder of the PST files' -OnChange { param($v) if ($v -and $v -ne $s.RpPath) { $s.RpPath = $v; $s.RpDest = ''; Start-MbtGuiPstCount } }
    $content = @((New-GuiText 'Where the PST files are' 'Label'), $row, (New-GuiText 'The files are only counted now. The check begins when you press Start, on the page Verify.' 'Hint'))
    if ($s.RpPath) { $again = New-GuiButton -Text 'Count again' -Small -Icon refresh -Disabled:$s.RpChecking -OnClick { Start-MbtGuiPstCount }; $again.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $again.HorizontalAlignment = 'Left'; $content += $again }
    $left = New-GuiStack @((New-MbtGuiRepairKindCard), (New-GuiCard -Title 'Folder' -Content $content))
    $body = [Collections.Generic.List[object]]::new()
    $files = 0
    if ($s.RpChecking) { $body.Add((New-GuiMessage -Kind info -Icon clock -Text 'Counting the files. No file is opened.')) }
    elseif ($s.RpCount -and -not $count) { $body.Add((New-GuiMessage -Kind bad -Icon x -Text $s.RpCount.Message -After @((New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $s.RpCount.Tech 'Small')))))) }
    elseif ($count) {
        $files = [int]$count.Files
        if ($files) { $body.Add((New-MbtGuiTiles @(@((Format-MbtGuiCount $files), (Get-MbtGuiPlural $files 'PST file'), ''), @((Format-MbtGuiBytes $count.Bytes), 'in all', ''), @((Format-MbtGuiBytes $count.LargestBytes), 'the largest file', '')))) }
        else { $body.Add((New-GuiMessage -Kind bad -Icon x -Text '**No PST file in this folder, nor in its subfolders.** Choose another folder.')) }
        $unread = @($count.Unread)
        if ($unread.Count) {
            $body.Add((New-GuiMessage -Kind warn -Icon warn -Text "**$(Format-MbtGuiQuantity $unread.Count 'subfolder') cannot be read.** The files in there are not counted and will not be checked. Ask for the right to read, then press Count again."))
            $body.Add((New-GuiMore -Summary 'Which ones' -Content @($unread | Select-Object -First 25 | ForEach-Object { New-GuiText $_ 'Small' })))
        }
    }
    else { $body.Add((New-GuiText 'Pick a folder to see what it holds.' 'Muted')) }
    $how = New-GuiCard -Title 'How it goes' -Content (@(New-MbtGuiBulletList @('The files are read one after the other, each from its beginning to its end.', 'You can stop at any time and continue later: a file already checked is not read again.', 'You choose on the next page: only check, or also write a repaired copy of the damaged files.')) + @((New-GuiText 'Before an import you do not need this: the import checks each file and repairs a damaged one by itself.' 'Hint')))
    Set-MbtGuiActions -Footer $(if ($files) { "$(Format-MbtGuiQuantity $files 'PST file'), $(Format-MbtGuiBytes $count.Bytes)." } else { 'Pick the folder of the PST files.' }) -Label 'Continue' -Enabled ($files -gt 0) -OnClick { Move-MbtGuiStep 1 }
    return (New-GuiStack @((New-GuiText 'Which PST files?' 'H2'), (New-GuiTwoColumns -Left $left -Right (New-GuiStack @((New-GuiCard -Title 'What the folder holds' -Content $body.ToArray()), $how)))))
}

function Build-MbtGuiRepairFromPage {
    $g = $script:Gui; $s = $g.S
    if ($s.RpKind -eq 'folder') { return (Build-MbtGuiRepairFolderPage) }
    $chk = $s.RpCheck
    $fileRow = New-MbtGuiBrowseFolderRow -Value $s.RpPath -Kind File -Title 'PST file' -Filter 'PST files (*.pst)|*.pst|All files (*.*)|*.*' -Automation 'PST file' -OnChange { param($v) if ($v -and $v -ne $s.RpPath) { $s.RpPath = $v; $s.RpDest = ''; Start-MbtGuiPstCheck } }
    $content = @((New-GuiText 'PST file' 'Label'), $fileRow)
    if ($chk -and -not $chk.PSObject.Properties['Failed']) {
        $content += New-GuiFacts @(@('Size', (Format-MbtGuiBytes $chk.SizeBytes)), @('Format', 'Unicode PST'), @('Checked', (New-GuiText "just now, in $($chk.Elapsed) (read only)" 'Body')))
    }
    $content += New-GuiText 'The check starts as soon as you pick a file. It never changes the file.' 'Hint'
    if ($s.RpPath) { $again = New-GuiButton -Text 'Check again' -Small -Icon refresh -Disabled:$s.RpChecking -OnClick { Start-MbtGuiPstCheck }; $again.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $again.HorizontalAlignment = 'Left'; $content += $again }
    $left = New-GuiCard -Title 'File' -Content $content
    $bad = $false
    $resBody = [Collections.Generic.List[object]]::new()
    if ($s.RpChecking) {
        $resBody.Add((New-GuiMessage -Kind info -Icon clock -Text 'Checking the file. This only reads. A big file takes a few minutes.'))
        $info = ''
    } elseif ($chk -and $chk.PSObject.Properties['Failed']) {
        $resBody.Add((New-GuiMessage -Kind bad -Icon x -Text $chk.Message -After @((New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $chk.Tech 'Small'))))))
        $info = ''
    } elseif ($chk) {
        $bad = ($chk.Errors -gt 0 -or $chk.Warnings -gt 0)
        if ($bad) {
            $pills = New-GuiStack @($(if ($chk.Errors) { $p = New-GuiPill (Format-MbtGuiQuantity $chk.Errors 'error') 'bad'; $p.Margin = [Windows.Thickness]::new(0, 0, 8, 0); $p }), $(if ($chk.Warnings) { New-GuiPill (Format-MbtGuiQuantity $chk.Warnings 'warning') 'warn' })) -Orientation Horizontal
            $resBody.Add($pills)
            $resBody.Add((New-GuiMessage -Kind warn -Icon warn -Text $(if ($chk.Errors) { '**The file has damage, but it can probably be repaired.** Outlook may refuse to open it, or show folders that are empty or missing items.' } else { '**The file has small problems.** Outlook can probably open it. A repaired copy puts the counters right.' })))
            $rows = @(foreach ($f in @($chk.Findings)) {
                $label = New-GuiStack @((New-GuiStack @((New-GuiPill $(if ($f.Severity -eq 'Error') { 'Error' } else { 'Warning' }) $(if ($f.Severity -eq 'Error') { 'bad' } else { 'warn' }) -Light), (New-GuiText $f.Text 'Body')) -Orientation Horizontal), (New-GuiText $f.Code 'Small'))
                $label.Children[0].Children[1].Margin = [Windows.Thickness]::new(8, 0, 0, 0)
                , @($label, [string]$f.Count, $f.Level)
            })
            $resBody.Add((New-GuiTable -Headers @('What was found', 'Count', 'Repaired by level') -Rows @($rows) -Widths @('*', '70', '130') -Right @(1)))
            $resBody.Add((New-GuiText "Recommended: **$($chk.Recommended)**. It also does everything Recompute does." 'Hint'))
        } else {
            $resBody.Add((New-GuiPill 'Clean' 'ok'))
            $resBody.Add((New-GuiMessage -Kind ok -Icon check -Text '**No error and no warning.** The file is healthy. There is nothing to repair.'))
        }
        $info = "Exit code $($chk.ExitCode) ($(if ($chk.ExitCode -eq 0) { 'clean' } elseif ($chk.ExitCode -eq 2) { 'warnings' } else { 'errors' }))"
    } else {
        $resBody.Add((New-GuiText 'Pick a PST file to check it.' 'Muted')); $info = ''
    }
    $right = New-GuiCard -Title 'Result of the check' -Info $info -Content $resBody.ToArray()
    $rightStack = @($right)
    if ($bad) { $rightStack += New-GuiCard -Title 'What to do next' -Content @((New-GuiText 'The file is damaged but can probably be repaired. A repaired copy is a new file; the original is never changed.' 'Body'), (New-GuiButton -Text 'Repair into a new file' -Icon wrench -Accent -OnClick { Move-MbtGuiStep 1 }.GetNewClosure() | ForEach-Object { $_.Margin = [Windows.Thickness]::new(0, 10, 0, 0); $_.HorizontalAlignment = 'Left'; $_ })) }
    if ($bad) { Set-MbtGuiActions -Footer 'The file has problems. You can write a repaired copy.' -Label 'Repair into a new file' -Icon wrench -OnClick { Move-MbtGuiStep 1 } }
    elseif ($chk -and -not $chk.PSObject.Properties['Failed']) { Set-MbtGuiActions -Footer 'The file is clean. Nothing to repair.' -Label 'Start a new task' -OnClick { $s.Task = $null; $s.Sel = $null; $s.Step = 1; Show-MbtGuiPage } }
    else { Set-MbtGuiActions -Footer 'Pick the PST file.' -Label 'Repair into a new file' -Icon wrench -Enabled $false -OnClick { } }
    return (New-GuiStack @((New-GuiText 'Which PST files?' 'H2'), (New-GuiTwoColumns -Left (New-GuiStack @((New-MbtGuiRepairKindCard), $left)) -Right (New-GuiStack $rightStack))))
}

function Test-MbtGuiRepairDestination {
    param([hashtable]$S)
    if ($S.RpKind -eq 'folder') {
        if ($S.RpDo -eq 'check') { return $null }
        if ([string]::IsNullOrWhiteSpace($S.RpDest)) { return 'Choose the folder for the repaired copies.' }
        if (-not [IO.Path]::IsPathFullyQualified($S.RpDest)) { return 'Write the whole path of the folder, for instance D:\Repaired.' }
        $to = [IO.Path]::GetFullPath($S.RpDest).TrimEnd('\'); $from = [IO.Path]::GetFullPath($S.RpPath).TrimEnd('\')
        if ("$to\".StartsWith("$from\", [StringComparison]::OrdinalIgnoreCase)) { return 'Choose a folder outside the one of the PST files: the copies would be checked too.' }
        return $null
    }
    if ([string]::IsNullOrWhiteSpace($S.RpDest)) { return 'Choose a name for the new file.' }
    $bad = Test-MbtGuiPstName ([IO.Path]::GetFileName($S.RpDest))
    if ($bad) { return $bad }
    if ($S.RpDest -ieq $S.RpPath) { return 'This is the original file. The repair never touches it. Choose another name.' }
    if (Test-Path -LiteralPath $S.RpDest) { return 'This file already exists. The tool never overwrites a file. Choose another name.' }
    return $null
}

function New-MbtGuiRepairLevelCard {
    <# The level of the repair and its option. -Expected: the level the check recommends for this file. #>
    param([string]$Expected)
    $s = $script:Gui.S
    $levelRows = @(
        @('Automatic', 'Automatic', "The tool picks the lightest level that fixes what it found$(if ($Expected) { " (here: $Expected)" }) and goes up by itself if needed.", $true),
        @('Recompute', 'Recompute only', 'The structure is trusted. Fixes counters, sizes and indexes.', $false),
        @('Rebuild', 'Rebuild', 'Finds folders and messages again from the file''s nodes. Needed when messages are not listed.', $false),
        @('Salvage', 'Salvage', 'Scans the whole file for readable blocks. For files that do not open at all, or are cut short. Slowest.', $false))
    $levels = foreach ($row in $levelRows) {
        $key = $row[0]
        New-GuiOption -Type Radio -Group lvl -Title $(if ($row[3]) { "$($row[1]) (recommended)" } else { $row[1] }) -Hint $row[2] -Checked ($s.RpLevel -eq $key) -OnChange { $s.RpLevel = $key }.GetNewClosure()
    }
    $keep = New-GuiMore -Summary 'More options' -Content @((New-GuiOption -Type Check -Title 'Keep damaged attachments' -Hint 'An attachment with unreadable blocks is kept at its full size, with zeros in place of what could not be read, and renamed **name (damaged).ext**. Off by default: such a file is damaged, so it says so.' -Checked $s.RpKeep -OnChange { param($x, $e) $s.RpKeep = [bool]$x.IsChecked }))
    return (New-GuiCard -Title 'Repair level' -Content (@($levels) + @($keep)))
}

function Build-MbtGuiRepairFolderToPage {
    <# To, for a folder: only the report, or the repaired copies too, and where they go. #>
    $g = $script:Gui; $s = $g.S
    $repair = $s.RpDo -eq 'repair'
    $holder = [Windows.Controls.ContentControl]::new(); $g.RepairHolder = $holder
    $update = {
        $p = Test-MbtGuiRepairDestination $s
        $g.RepairHolder.Content = if ($p) { New-GuiMessage -Kind bad -Icon x -Text $p } else { $null }
        $g.C.Primary.IsEnabled = -not $p
    }.GetNewClosure()
    $choice = New-GuiCard -Title 'What to do' -Content @(
        (New-GuiOption -Type Radio -Group rpdo -Title 'Check, and repair the damaged files' -Hint 'Each damaged file gets a repaired copy in another folder.' -Checked $repair -OnChange { if ($s.RpDo -ne 'repair') { $s.RpDo = 'repair'; Show-MbtGuiPage } }),
        (New-GuiOption -Type Radio -Group rpdo -Title 'Only check' -Hint 'Writes the report and nothing else. You can repair afterwards: the files are not read a second time.' -Checked (-not $repair) -OnChange { if ($s.RpDo -ne 'check') { $s.RpDo = 'check'; Show-MbtGuiPage } }))
    $left = @($choice)
    if ($repair) {
        $free = $null; try { if ($s.RpDest) { $free = [double](& $g.Engine.FreeSpace $s.RpDest) } } catch { Write-Verbose "free space: $_" }
        $row = New-MbtGuiBrowseFolderRow -Value $s.RpDest -Kind Folder -Title 'Folder for the repaired copies' -Automation 'Folder for the repaired copies' -OnChange { param($v) $s.RpDest = $v; & $update }.GetNewClosure()
        $left += New-GuiCard -Title 'Repaired copies' -Content @((New-GuiText 'Folder' 'Label'), $row, $holder, (New-GuiText "The same names and the same subfolders. Each copy needs about the room of its file$(if ($null -ne $free) { "; $(Format-MbtGuiBytes $free) free" })." 'Hint'))
        $left += New-MbtGuiRepairLevelCard
        $what = New-GuiCard -Title 'What a repair does' -Content @(New-MbtGuiBulletList @('Reads the damaged file as far as it can be read.', 'Writes a **new, clean PST** with everything it found, then checks it.', 'A clean file is not copied: it stays where it is.', 'A file that is already in the folder of the copies is never replaced.'))
    }
    else { $what = New-GuiCard -Title 'What the report says' -Content @(New-MbtGuiBulletList @('**Clean:** ready to use, nothing to do.', '**Damaged:** to repair.', '**Open in another program:** close it there, then check again.', '**Old format:** written by Outlook 97 to 2002. Outlook can move its content into a new PST.', '**Not readable:** not a PST file, or no right to read it.')) }
    Set-MbtGuiActions -Footer 'Your files are never changed.' -Label 'Continue to Verify' -Enabled (-not (Test-MbtGuiRepairDestination $s)) -OnClick { Move-MbtGuiStep 1 }
    & $update
    return (New-GuiStack @((New-GuiText 'What to do with these files?' 'H2'), (New-GuiTwoColumns -Left (New-GuiStack $left) -Right (New-GuiStack @($what)))))
}

function Build-MbtGuiRepairToPage {
    $g = $script:Gui; $s = $g.S
    if ($s.RpKind -eq 'folder') { return (Build-MbtGuiRepairFolderToPage) }
    $size = if ($s.RpCheck -and $s.RpCheck.PSObject.Properties['SizeBytes']) { [double]$s.RpCheck.SizeBytes } else { 0 }
    $free = $null; try { $free = [double](& $g.Engine.FreeSpace (Split-Path $s.RpDest -Parent)) } catch { }
    $holder = [Windows.Controls.ContentControl]::new(); $g.RepairHolder = $holder
    $update = {
        $p = Test-MbtGuiRepairDestination $s
        $g.RepairHolder.Content = if ($p) { New-GuiMessage -Kind bad -Icon x -Text $p } else { $null }
        $g.C.Primary.IsEnabled = -not $p
    }.GetNewClosure()
    $row = New-MbtGuiBrowseFolderRow -Value $s.RpDest -Kind SaveFile -Title 'New PST file' -Filter 'PST files (*.pst)|*.pst' -Automation 'New file' -OnChange { param($v) $s.RpDest = $v; & $update }.GetNewClosure()
    $hint = "A new file. The tool never overwrites a file and never touches the original. You need about as much free disk space as the PST ($(Format-MbtGuiBytes $size)$(if ($null -ne $free) { "; $(Format-MbtGuiBytes $free) free" }))."
    $newFile = New-GuiCard -Title 'New file' -Content @((New-GuiText 'Write the repaired copy as' 'Label'), $row, $holder, (New-GuiText $hint 'Hint'))
    $rec = [string]$(if ($s.RpCheck -and $s.RpCheck.PSObject.Properties['Recommended']) { $s.RpCheck.Recommended } else { 'Rebuild' })
    $levelCard = New-MbtGuiRepairLevelCard -Expected $rec
    $what = New-GuiCard -Title 'What a repair does' -Content @((@('Reads the damaged file as far as it can be read.', 'Writes a **new, clean PST** with everything it found.', 'Checks both files and shows a before and after.', 'Messages it could not read are listed with the reason. Nothing is guessed.') | ForEach-Object { $t = New-GuiText ([char]0x2022 + '  ' + $_) 'Body'; $t.Margin = [Windows.Thickness]::new(0, 0, 0, 6); $t }))
    Set-MbtGuiActions -Footer 'The original file is never changed.' -Label 'Continue to Verify' -Enabled (-not (Test-MbtGuiRepairDestination $s)) -OnClick { Move-MbtGuiStep 1 }
    & $update
    return (New-GuiStack @((New-GuiText 'How to repair it?' 'H2'), (New-GuiTwoColumns -Left (New-GuiStack @($newFile, $levelCard)) -Right (New-GuiStack @($what)))))
}

function Build-MbtGuiRepairFolderPlanPage {
    <# Verify, for a folder. #>
    $s = $script:Gui.S
    $repair = $s.RpDo -eq 'repair'; $count = Get-MbtGuiPstFolderCount $s
    $files = if ($count) { [int]$count.Files } else { 0 }; $bytes = if ($count) { [double]$count.Bytes } else { 0 }
    $steps = @("Check the $(Format-MbtGuiQuantity $files 'PST file') of the folder, one after the other (read only).")
    if ($repair) { $steps += "Write a repaired copy of each damaged file, at the level **$($s.RpLevel)**, and check the copy." }
    $steps += 'Write the report: one line for each file.'
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $facts = @(@('Folder', (New-GuiText "$($s.RpPath) $([char]0x00B7) **not changed**" 'Body')), @('Files', "$(Format-MbtGuiCount $files), $(Format-MbtGuiBytes $bytes)"))
    if ($repair) { $facts += , @('Repaired copies', $s.RpDest); $facts += , @('Keep damaged attachments', $(if ($s.RpKeep) { 'yes' } else { 'no' })) }
    # the speed is the one of the disk or of the network: an example here, the run measures the real one
    $time = if ($s.RpKnown -and $s.RpKnown -ieq $s.RpPath) { 'The files are already checked: only the damaged ones are read again.' } elseif ($bytes) { "about $(Format-MbtGuiSpan ($bytes / 100MB / 60)) to check them if the disk gives 100 MiB per second. The time left is measured once it runs." } else { 'measured once it runs' }
    $facts += , @('Time', (New-GuiText $time 'Body'))
    $left = New-GuiStack @((New-GuiCard -Title 'What will be done' -Content @($ol, (New-GuiFacts $facts))))
    $safe = New-GuiCard -Title 'Safe by design' -Content @(New-MbtGuiBulletList @(@('Your PST files are only read.', $(if ($repair) { 'A copy appears only when it is complete: no half-written file is left.' }), 'Stop when you want: Continue goes on with the files that are left.') | Where-Object { $_ }))
    Set-MbtGuiActions -Footer 'Nothing starts before you press Start.' -Label $(if ($repair) { 'Start the check and the repair' } else { 'Start the check' }) -Icon play -OnClick { Start-MbtGuiRun }
    return (New-GuiStack @((New-GuiText 'Check the plan' 'H2'), (New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right (New-GuiStack @($safe)) -LeftWidth 520) -Task repair -Include @('awake'))))
}

function Build-MbtGuiRepairPlanPage {
    $g = $script:Gui; $s = $g.S
    if ($s.RpKind -eq 'folder') { return (Build-MbtGuiRepairFolderPlanPage) }
    $size = if ($s.RpCheck -and $s.RpCheck.PSObject.Properties['SizeBytes']) { [double]$s.RpCheck.SizeBytes } else { 0 }
    $rec = [string]$(if ($s.RpCheck -and $s.RpCheck.PSObject.Properties['Recommended']) { $s.RpCheck.Recommended } else { 'Rebuild' })
    $lvl = if ($s.RpLevel -eq 'Automatic') { "Automatic ($rec expected)" } else { $s.RpLevel }
    $steps = @('Check the original once more (read only).', "Read what can be read at level **$lvl**.", "Write **$([IO.Path]::GetFileName($s.RpDest))**.", 'Check the new file and compare.')
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $facts = New-GuiFacts @(@('Original', (New-GuiText "$([IO.Path]::GetFileName($s.RpPath)) ($(Format-MbtGuiBytes $size)) $([char]0x00B7) **not changed**" 'Body')), @('New file', $s.RpDest), @('Time', (New-GuiText "measured once it runs (it depends on your disk)" 'Body')), @('Keep damaged attachments', $(if ($s.RpKeep) { 'yes' } else { 'no' })))
    $left = New-GuiStack @((New-GuiCard -Title 'What will be done' -Content @($ol, $facts)))
    $safe = New-GuiCard -Title 'Safe by design' -Content @((New-GuiText 'A cancelled or failed repair leaves no half-written file: the new file appears only when it is complete.' 'Body'))
    Set-MbtGuiActions -Footer 'Nothing starts before you press Start.' -Label 'Start the repair' -Icon play -OnClick { Start-MbtGuiRun }
    return (New-GuiStack @((New-GuiText 'Check the plan' 'H2'), (New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right (New-GuiStack @($safe)) -LeftWidth 520) -Task repair -Include @('awake'))))
}

#endregion

#region Open ----------------------------------------------------------------------------------------------------------

function Build-MbtGuiOpenPage {
    $g = $script:Gui; $s = $g.S
    $browser = Get-MbtGuiBrowser 'open'
    $info = $s.OpInfo
    $left = New-GuiStack @((New-MbtGuiSourceCard -Use open))
    if ($info -and $info.Ok) {
        $facts = New-GuiFacts @(@('Size', (Format-MbtGuiBytes $info.Bytes)), @('Items', "$(Format-MbtGuiCount $info.Items) in $(Format-MbtGuiQuantity $info.Folders 'folder')"))
        $left.Children[0].Child.Children.Add($facts) | Out-Null
    }
    $sel = Get-MbtGuiSelection -Roots @($browser.Roots)
    $left.Children.Add((New-MbtGuiSelectionCard $sel)) | Out-Null
    $right = [Windows.Controls.Grid]::new()
    if ($info -and $info.Ok) { Place-MbtGuiBrowser $browser $right }
    else {
        $ico = New-GuiIcon open 22 'MbtBrandText'; $ico.HorizontalAlignment = 'Center'
        $t1 = New-GuiText 'Pick a PST file or an export folder to look inside it.' 'Muted'; $t1.TextAlignment = 'Center'; $t1.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
        $body = New-GuiStack @($ico, $t1); $body.Margin = [Windows.Thickness]::new(10, 60, 10, 60)
        $right = New-GuiCard -Title 'Browse' -Content @($body)
    }
    $canImport = [bool]($info -and $info.Ok -and ($s.OpSrc -eq 'store' -or (Get-MbtGuiCapability 'PstImport')))
    # the ticks of an open PST can be written into new PST files (PST to PST, our own writer)
    $copyOn = Get-MbtGuiCapability 'PstCopy'
    $copyReady = { $x = Get-MbtGuiSelection -Roots @((Get-MbtGuiBrowser 'open').Roots); [bool]($script:Gui.S.OpInfo -and $script:Gui.S.OpInfo.Ok -and $script:Gui.S.OpSrc -eq 'pst' -and $x.Items -gt 0) }
    $export = New-GuiButton -Text $(if ($copyOn) { 'Export my ticks to a PST...' } else { 'Export my ticks to a PST... (coming in this version)' }) -Icon down -Disabled:(-not ($copyOn -and (& $copyReady))) -OnClick {
        $s.Task = 'copy'; $s.Sel = 'copy'; $s.Step = $script:Flows.copy.IndexOf('cpTo')
        Initialize-MbtGuiCopy
        Show-MbtGuiPage
    }
    $g.OpenCopyButton = $export
    $g.OnSelectionChanged = { if ($g.OpenCopyButton) { $g.OpenCopyButton.IsEnabled = [bool]((Get-MbtGuiCapability 'PstCopy') -and (& $copyReady)) } }.GetNewClosure()
    $footerText = if ($copyOn -and $s.OpSrc -eq 'pst') { 'Read only. Tick folders or messages to write them into a new PST.' } else { 'Read only. Nothing is written.' }
    Set-MbtGuiActions -Footer $footerText -Extra $export -Label 'Import into a mailbox...' -Enabled $canImport -OnClick {
        $s.ImSrc = $s.OpSrc; $s.ImPath = $s.OpPath; $s.ImInfo = $s.OpInfo
        $s.Task = 'import'; $s.Sel = 'import'; $s.Step = $script:Flows.import.IndexOf('imFrom')
        Show-MbtGuiPage
    }
    return (New-GuiFillPage -Columns (New-GuiTwoColumns -Left $left -Right $right -Fill))
}

#endregion

#region Copy part of a PST (the ticks of an open PST, written into new PST files) ------------------------------------------

function Initialize-MbtGuiCopy {
    <# The task starts from the Open page: the new files go next to the original by default, under another name. #>
    $s = $script:Gui.S
    $s.Outcome = $null; $s.PlanState = 'idle'; $s.PlanMsg = ''; $s.PlanTotals = $null; $s.RStep = $null; $s.RObj = $null
    $script:Gui.Run = $null; $script:Gui.Job = $null
    if ($s.CpFor -ne $s.OpPath) {
        $s.CpFor = $s.OpPath
        $s.OutFolder = Split-Path $s.OpPath -Parent
        $s.OutName = [IO.Path]::GetFileNameWithoutExtension($s.OpPath) -replace '-\d{3}$', ''
        $s.OutName += '-copy.pst'
    }
}

function Test-MbtGuiCopyDestination {
    <# The problem in plain words, or $null. #>
    param([hashtable]$S)
    if ([string]::IsNullOrWhiteSpace($S.OutFolder)) { return 'Choose a folder on this computer.' }
    $bad = Test-MbtGuiPstName $S.OutName
    if ($bad) { return $bad }
    $full = [IO.Path]::Combine($S.OutFolder, $S.OutName)
    if ($full -ieq $S.OpPath) { return 'This is the original file. The copy never touches it. Choose another name.' }
    if (Test-Path -LiteralPath $full) { return 'This file already exists. The tool never overwrites a file. Choose another name.' }
    return $null
}

function Build-MbtGuiCopyToPage {
    $g = $script:Gui; $s = $g.S
    $holder = [Windows.Controls.ContentControl]::new()
    $update = {
        $p = Test-MbtGuiCopyDestination $s
        $holder.Content = if ($p) { New-GuiMessage -Kind bad -Icon x -Text $p } else { $null }
        $g.C.Primary.IsEnabled = -not $p
    }.GetNewClosure()
    $folder = New-MbtGuiBrowseFolderRow -Value $s.OutFolder -Kind Folder -Title 'Folder for the new PST' -Automation 'Folder' -OnChange { param($v) $s.OutFolder = $v; & $update }.GetNewClosure()
    $name = New-GuiTextBox -Text $s.OutName -Automation 'File name' -OnChange { param($x, $e) $s.OutName = $x.Text; & $update }.GetNewClosure()
    $stem = [IO.Path]::GetFileNameWithoutExtension($s.OutName)
    $split = [Windows.Controls.ComboBox]::new(); $split.HorizontalAlignment = 'Stretch'
    foreach ($t in '50 GB (Outlook''s default limit)', '20 GB', '10 GB', '5 GB') { [void]$split.Items.Add($t) }
    $split.SelectedIndex = switch ([int]$s.SplitGB) { 50 { 0 } 20 { 1 } 10 { 2 } 5 { 3 } default { 0 } }
    Add-MbtGuiHandler $split 'SelectionChanged' { param($sender, $e) $s.SplitGB = @(50, 20, 10, 5)[$sender.SelectedIndex] }
    $more = New-GuiMore -Summary 'More options' -Content @(
        (New-GuiText 'Largest PST file' 'Label'), $split,
        (New-GuiText 'A message is never cut in two. The files are named after the first one, then -002, -003 and so on.' 'Hint'),
        (New-GuiOption -Type Check -Title 'Check every PST file when it is written' -Hint 'Recommended.' -Checked $s.CheckEach -OnChange { param($x, $e) $s.CheckEach = [bool]$x.IsChecked }))
    $content = @((New-GuiText 'Folder on this computer' 'Label'), $folder, (New-GuiText 'File name' 'Label'), $name,
        (New-GuiText "Parts are named $stem.pst, $stem-002.pst, ... Names such as AUX, CON or NUL are refused (Windows reserves them)." 'Hint'), $more, $holder)
    $left = New-GuiCard -Title 'Save as' -Content $content
    $sel = Get-MbtGuiSelection -Roots @((Get-MbtGuiBrowser 'open').Roots)
    $right = New-GuiStack @((New-MbtGuiSelectionCard $sel), (New-GuiCard -Title 'Good to know' -Content @((New-GuiText 'The original PST is only read. The new files hold the folders and messages you ticked, with the same folder names. A copy that is stopped leaves no file: start it again.' 'Body'))))
    Set-MbtGuiActions -Footer 'Choose where to save the new PST. You can still change everything on the next page.' -Label 'Continue to Verify' -Enabled (-not (Test-MbtGuiCopyDestination $s)) -OnClick { Move-MbtGuiStep 1 }
    & $update
    return (New-GuiStack @((New-GuiText 'Where to save the new PST?' 'H2'), (New-GuiTwoColumns -Left (New-GuiStack @($left)) -Right $right)))
}

function Build-MbtGuiCopyPlanPage {
    $g = $script:Gui; $s = $g.S
    $sel = Get-MbtGuiTaskSelection
    $steps = @('Read the folders and messages you ticked in the PST (it is only read).', "Write the new PST files ($($s.SplitGB) GB at most each) with the same folder tree.", $(if ($s.CheckEach) { 'Check every new PST file.' } else { 'Skip the check of the new files (you turned it off).' }))
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $facts = New-GuiFacts @(@('From', "$([IO.Path]::GetFileName($s.OpPath)) $([char]0x00B7) **not changed**"), @('Saved to', [IO.Path]::Combine($s.OutFolder, $s.OutName)),
        @('Ticked', "$(Format-MbtGuiSelectionItems $sel -WithNoun) $([char]0x00B7) $(Format-MbtGuiSelectionSize $sel)"), @('Time', (New-GuiText 'measured once it runs (it depends on your disk)' 'Body')))
    $g.PlanHolder = [Windows.Controls.ContentControl]::new(); $g.PlanHolder.Content = New-MbtGuiPlanStateMessage
    $left = New-GuiStack @((New-GuiCard -Title 'Checks' -Content @($g.PlanHolder)), (New-GuiCard -Title 'What will be done' -Content @($ol, $facts)))
    $right = New-GuiStack @((New-GuiCard -Title 'What is in it' -Content @((New-MbtGuiPlanTable $sel))), (New-GuiCard -Title 'Safe by design' -Content @((New-GuiText 'The original is only read. The new file appears only when it is complete: a copy that is stopped or fails leaves no file behind.' 'Body'))))
    $key = Get-MbtGuiPlanKey
    if ($s.PlanKey -ne $key) { $s.PlanState = 'idle'; $s.PlanKey = $key; Start-MbtGuiPlanCheck }
    Set-MbtGuiActions -Footer (Get-MbtGuiPlanFooter) -Label 'Start the copy' -Icon play -Enabled ($s.PlanState -eq 'ok') -OnClick { Start-MbtGuiRun }
    return (New-GuiStack @((New-GuiText 'Check the plan' 'H2'), (New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right $right -LeftWidth 520) -Task copy -Include @('awake'))))
}

#endregion

#region Copy to another mailbox (a mailbox read into a store, then added to another mailbox) -----------------------------------

function Get-MbtGuiTargetArchive {
    <# What is known of the archive of the mailbox that receives the copy: State Known, None (the mailbox has none), Unknown (the lookup could not tell), Reading, or Unasked (no address yet). Id: the one typed or found. #>
    param([string]$Address, [bool]$App)
    $g = $script:Gui; $s = $g.S
    $key = ([string]$Address).Trim().ToLowerInvariant()
    if ($App) {
        $typed = if ($s.McArchive -is [Collections.IDictionary] -and $key -and $s.McArchive.Contains($key)) { [string]$s.McArchive[$key] } else { '' }
        if ($typed) { return [pscustomobject]@{ State = 'Known'; Id = $typed; Typed = $true; Detail = '' } }
        $st = Get-MbtGuiProp $g 'McTargetArchive' $null
        if ($st -and $key -and [string](Get-MbtGuiProp $st 'Key' '') -eq $key) { return [pscustomobject]@{ State = [string]$st.State; Id = [string](Get-MbtGuiProp $st 'Id' ''); Typed = $false; Detail = [string](Get-MbtGuiProp $st 'Detail' '') } }
        return [pscustomobject]@{ State = 'Unasked'; Id = ''; Typed = $false; Detail = '' }
    }
    # a delegated sign-in writes into its own mailbox: what Where to look found of it
    $has = @($s.Locations | Where-Object { $_.Kind -eq 'Archive' }).Count -gt 0
    $state = [string](Get-MbtGuiProp $s.ArchiveState 'State' '')
    return [pscustomobject]@{ State = $(if ($has) { 'Known' } elseif ($state -in 'None', 'Unknown') { $state } else { 'Known' }); Id = ''; Typed = $false; Detail = '' }
}

function Start-MbtGuiTargetArchiveLookup {
    <# The application is going to write into a mailbox that is typed: look up whether it has an archive (Microsoft Graph, User.Read.All), once for each address. #>
    $g = $script:Gui; $s = $g.S
    if ($s.AuthMode -ne 'app' -or ([string](Get-MbtGuiProp $s 'McDest' 'cloud') -eq 'onprem')) { return }
    if ((Get-MbtGuiSourceOnPrem) -and -not $s.Signed) { return }
    $address = ([string]$s.McTarget).Trim()
    if ($address -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return }
    $key = $address.ToLowerInvariant()
    $current = Get-MbtGuiProp $g 'McTargetArchive' $null
    if ($current -and [string](Get-MbtGuiProp $current 'Key' '') -eq $key) { return }
    $g.McTargetArchive = @{ Key = $key; State = 'Reading'; Id = ''; Detail = '' }
    $typed = if ($s.McArchive.Contains($key)) { [string]$s.McArchive[$key] } else { '' }
    $refresh = { if ((Get-MbtGuiScreen) -eq 'mcTo') { Show-MbtGuiPage } }
    & $g.Engine.Locations $address '' {
        param($locs, $archive)
        $found = @($locs | Where-Object { $_.Kind -eq 'Archive' })
        $state = if ($found.Count) { 'Known' } elseif ($archive -and [string]$archive.State -eq 'None') { 'None' } else { 'Unknown' }
        $g.McTargetArchive = @{ Key = $key; State = $state; Id = $(if ($found.Count) { [string]$found[0].MailboxId } else { '' }); Detail = [string](Get-MbtGuiProp $archive 'Detail' '') }
        & $refresh
    }.GetNewClosure() {
        param($msg)
        $g.McTargetArchive = @{ Key = $key; State = 'Unknown'; Id = ''; Detail = [string]$msg }
        & $refresh
    }.GetNewClosure() $null $null $typed $null
}

function Get-MbtGuiMailCopyLayout {
    <# Where the two parts of a copy of both places go: the choice of the page, except that a target without an archive (or whose archive is not known yet) takes both into the Primary. #>
    param($Archive)
    $want = [string]$script:Gui.S.McLayout
    if ($want -notin 'Mirror', 'Primary', 'Archive') { $want = 'Mirror' }
    if ($Archive.State -notin 'Known', 'Unasked', 'Reading' -and $want -ne 'Primary') { return 'Primary' }
    return $want
}

function Get-MbtGuiMailCopyEnds {
    <# The two ends of a copy to another mailbox as the pages say them: the mailbox that is read and its places (from what is ticked, or Everything), the mailbox that receives and where each part goes. Same: a part would write into the place it reads. #>
    $g = $script:Gui; $s = $g.S
    $found = [Collections.Generic.List[string]]::new()
    $sel = if ($g.ContainsKey('ExportSelection')) { $g.ExportSelection } else { $null }
    if ($sel -and $sel.PSObject.Properties['Everything'] -and $sel.Everything) {
        foreach ($p in @($sel.Places)) { if ([string]$p.Kind -in 'Primary', 'Archive' -and -not $found.Contains([string]$p.Kind)) { $found.Add([string]$p.Kind) } }
    }
    elseif ($sel -and @($sel.Entries).Count) {
        foreach ($e in @($sel.Entries)) {
            $k = switch (([string](Get-MbtGuiRootNode $e.Node).Kind).ToLowerInvariant()) { 'archive' { 'Archive' } 'primary' { 'Primary' } default { '' } }
            if ($k -and -not $found.Contains($k)) { $found.Add($k) }
        }
    }
    if (-not $found.Count) { $found.Add($(if ($s.McFromKind -in 'Primary', 'Archive') { [string]$s.McFromKind } else { 'Primary' })) }
    $fromKinds = @('Primary', 'Archive' | Where-Object { $found.Contains($_) })
    $both = ($fromKinds.Count -eq 2)
    $from = Get-MbtGuiSourceMailbox
    $fromServer = $(if (Get-MbtGuiSourceOnPrem) { Get-MbtGuiServerHost $s.SrcServer } else { '' })
    $toOnPrem = ([string](Get-MbtGuiProp $s 'McDest' 'cloud') -eq 'onprem')
    $app = ($s.AuthMode -eq 'app') -and -not $toOnPrem
    $to = if ($toOnPrem) { ([string]$s.ExAddress).Trim() } elseif ($app) { ([string]$s.McTarget).Trim() } elseif ($s.Account) { [string]$s.Account } else { [string]$s.Mailbox }
    $toServer = $(if ($toOnPrem) { Get-MbtGuiServerHost $s.ExServer } else { '' })
    $archive = if ($toOnPrem) { [pscustomobject]@{ State = 'Unasked'; Id = ''; Typed = $false; Detail = '' } } else { Get-MbtGuiTargetArchive -Address $to -App $app }
    $layout = if ($both) { Get-MbtGuiMailCopyLayout $archive } else { '' }
    # the parts: each reads one place of the source and writes into one place of the target
    $pairs = [Collections.Generic.List[object]]::new()
    if ($both) {
        $pairs.Add(@('Primary', $(if ($layout -eq 'Archive') { 'Archive' } else { 'Primary' })))
        $pairs.Add(@('Archive', $(if ($layout -eq 'Primary') { 'Primary' } else { 'Archive' })))
    } else { $pairs.Add(@($fromKinds[0], [string]$s.TgtLoc)) }
    $toKinds = @($pairs | ForEach-Object { $_[1] } | Select-Object -Unique)
    # the same address in Exchange Online and on an Exchange Server are two mailboxes; on two Exchange Servers it is the same mailbox only on the same server
    $sameSystem = if ($fromServer -and $toOnPrem) { $fromServer -ieq $toServer } elseif ($fromServer -or $toOnPrem) { $false } else { $true }
    $sameMailbox = [bool]($from -and $to -and $from -ieq $to -and $sameSystem)
    [pscustomobject]@{
        From = $from; FromKinds = $fromKinds; FromKind = ($fromKinds -join ' + '); Both = $both; To = $to; ToKinds = $toKinds; ToKind = ($toKinds -join ' + '); ToPlaces = ($toKinds -join ' / ')
        FromServer = $fromServer; ToServer = $toServer; ToOnPrem = $toOnPrem
        FromLabel = "$from$(if ($fromServer) { " (Exchange Server $fromServer)" })"; ToLabel = "$to$(if ($toServer) { " (Exchange Server $toServer)" })"
        Layout = $layout; Pairs = $pairs.ToArray(); App = $app; Archive = $archive; Same = [bool]($sameMailbox -and @($pairs | Where-Object { $_[0] -eq $_[1] }).Count)
    }
}

function Get-MbtGuiMailCopyFolderText {
    <# Where the items of a copy are created, in words: the folder of each part. #>
    param($Ends)
    $s = $script:Gui.S
    $one = { param($mode, $name) if ($mode -eq 'new') { "new folder $name" } else { 'folders with the same names' } }
    if ($Ends.Both) { return ('Primary part: {0}; Archive part: {1}' -f (& $one $s.TgtMode $s.TgtName), (& $one $s.TgtMode2 $s.TgtName2)) }
    return (& $one $s.TgtMode $s.TgtName)
}

function Test-MbtGuiMailCopyTarget {
    <# What stops the copy from going on, in plain words, or $null. #>
    param([hashtable]$S)
    $ends = Get-MbtGuiMailCopyEnds
    if ($ends.ToOnPrem) { $bad = Test-MbtGuiExchangeTarget; if ($bad) { return $bad } }
    if ((Get-MbtGuiSourceOnPrem) -and -not $ends.ToOnPrem -and -not $S.Signed) { return 'Sign in to Microsoft 365 first: the card at the left signs the application in for the mailbox that receives the copy.' }
    if ($ends.App) {
        if (-not $ends.To) { return 'Type the address of the mailbox that receives the copy.' }
        if ($ends.To -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return 'Type the address of the mailbox like adele.vance@contoso.com.' }
        if ($ends.Archive.State -eq 'Reading') { return 'Looking up whether this mailbox has an archive...' }
    }
    if ($ends.Same) { return 'This is the mailbox you copy from. Choose the other part of the mailbox, or another mailbox: a copy writes into a different place.' }
    if (-not $ends.Both -and $S.TgtLoc -eq 'Archive' -and $ends.Archive.State -eq 'None') { return 'This mailbox has no archive. Choose its Primary mailbox.' }
    if (-not $ends.Both -and $S.TgtLoc -eq 'Archive' -and $ends.Archive.State -eq 'Unknown') { return 'The archive of this mailbox could not be looked up. Type its archive mailbox id, or choose the Primary mailbox.' }
    if ($S.TgtMode -eq 'new') { $p = Test-MbtGuiFolderName $S.TgtName; if ($p) { return $p } }
    if ($ends.Both -and $S.TgtMode2 -eq 'new') { $p = Test-MbtGuiFolderName $S.TgtName2; if ($p) { return $p } }
    return $null
}

function Update-MbtGuiMailCopyTo {
    <# The address of the target or the folder name changed: the button and the footer follow, without building the page again. #>
    if ((Get-MbtGuiScreen) -ne 'mcTo') { return }
    $problem = Test-MbtGuiMailCopyTarget $script:Gui.S
    Update-MbtGuiPrimary -Enabled (-not $problem) -Footer $(if ($problem) { $problem } else { 'Choose the mailbox and where in it the items go.' })
}

function New-MbtGuiMailCopyFolderOptions {
    <# The folder choice of one part: a new folder (named), or the same folder names. Which: 1 (the only part, or the Primary part) or 2 (the Archive part). #>
    param([ValidateSet(1, 2)][int]$Which, [string]$Title)
    $s = $script:Gui.S
    $modeKey = if ($Which -eq 1) { 'TgtMode' } else { 'TgtMode2' }; $nameKey = if ($Which -eq 1) { 'TgtName' } else { 'TgtName2' }; $group = if ($Which -eq 1) { 'tm' } else { 'tm2' }
    $out = [Collections.Generic.List[object]]::new()
    $out.Add((New-GuiText $Title 'Label'))
    $out.Add((New-GuiOption -Type Radio -Group $group -Title 'A new folder (recommended)' -Hint 'Everything goes under one folder of this name. If a folder of this name already exists, it is used as it is. Easy to find, easy to move or delete later.' -Checked ($s[$modeKey] -eq 'new') -Margin '0' -OnChange { $s[$modeKey] = 'new'; Show-MbtGuiPage }.GetNewClosure()))
    if ($s[$modeKey] -eq 'new') {
        $name = New-GuiTextBox -Text $s[$nameKey] -Automation $(if ($Which -eq 1) { 'Folder name' } else { 'Archive folder name' }) -OnChange { param($x, $e) $s[$nameKey] = $x.Text; Update-MbtGuiMailCopyTo }.GetNewClosure()
        $name.Margin = [Windows.Thickness]::new(30, 6, 0, 0)
        $out.Add($name)
    }
    $out.Add((New-GuiOption -Type Radio -Group $group -Title 'The same folder names' -Hint 'Items are added to folders with the same names. Existing items are left alone. Duplicates are possible.' -Checked ($s[$modeKey] -eq 'same') -OnChange { $s[$modeKey] = 'same'; Show-MbtGuiPage }.GetNewClosure()))
    return $out.ToArray()
}

function New-MbtGuiCopyDestinationCard {
    <# The first question of the To page of a copy: is the mailbox that receives in Microsoft 365 or on an Exchange Server of the organisation? #>
    $g = $script:Gui; $s = $g.S
    $setKind = {
        param($kind)
        if ([string](Get-MbtGuiProp $s 'McDest' 'cloud') -eq $kind) { return }
        $s.McDest = $kind; $s.ExProblem = ''; $s.PlanState = 'idle'; $s.Confirmed = $false; $g.McTargetArchive = $null
        Show-MbtGuiPage
    }.GetNewClosure()
    $cloud = New-GuiOption -Type Radio -Group mcdest -Title 'In Microsoft 365 (Exchange Online)' -Hint 'The usual case: the mailbox is in the cloud.' -Checked ([string](Get-MbtGuiProp $s 'McDest' 'cloud') -ne 'onprem') -Margin '0' -OnChange { & $setKind 'cloud' }.GetNewClosure()
    $onprem = New-GuiOption -Type Radio -Group mcdest -Title 'On an Exchange Server of your organisation (on-premises)' -Hint 'Exchange 2016, 2019 or Subscription Edition. The Windows account running this console signs in to Exchange.' -Checked ([string](Get-MbtGuiProp $s 'McDest' 'cloud') -eq 'onprem') -OnChange { & $setKind 'onprem' }.GetNewClosure()
    return (New-GuiCard -Title 'Where is the mailbox that receives?' -Content @($cloud, $onprem))
}

function Build-MbtGuiMailCopyToPage {
    $g = $script:Gui; $s = $g.S
    if ($s.AuthMode -eq 'app') { Start-MbtGuiTargetArchiveLookup }
    $ends = Get-MbtGuiMailCopyEnds
    $onSrc = Get-MbtGuiSourceOnPrem
    $s.McFromKind = if ($ends.Both) { 'All' } else { [string]$ends.FromKinds[0] }
    $sel = $g.ExportSelection
    $how = New-GuiCard -Title 'How the copy works' -Content @(
        (New-GuiText 'It has two parts, one after the other. First what you chose is read from the mailbox and saved in a store on this PC. Then the store is added to the mailbox that receives the copy.' 'Body'),
        (New-GuiText 'The mailbox you copy from is only read. When the copy is over, the store stays on this PC: it is the proof of what was read, and the point where a stopped copy continues.' 'Body'))
    $leftParts = [Collections.Generic.List[object]]::new()
    $leftParts.Add((New-MbtGuiCopyDestinationCard))
    if ($ends.ToOnPrem) { $leftParts.Add((New-MbtGuiExchangeServerCard)) }
    elseif ($onSrc) { $leftParts.Add((New-MbtGuiSignInCard 'copyto')) }
    $leftParts.Add((New-MbtGuiSelectionCard $sel -Period (Get-MbtGuiPeriod $s))); $leftParts.Add($how)
    $left = New-GuiStack $leftParts.ToArray()
    $items = [Collections.Generic.List[object]]::new()
    if ($ends.ToOnPrem) {
        $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**Into a mailbox of the Exchange Server.** Its Primary mailbox, or its Archive (In-Place archive) when it has one. The connection and the right to open the mailbox are checked on the next page, before anything is written.'))
    }
    elseif ($ends.App -and $onSrc) {
        $items.Add((New-GuiMessage -Kind info -Icon shield -Text "**The copy goes into $($ends.To), the mailbox the application works on** (the card at the left). The mailbox must be in the scope of the application."))
        foreach ($i in @(New-MbtGuiTargetArchiveItem $ends)) { $items.Add($i) }
    }
    elseif ($ends.App) {
        $items.Add((New-GuiText 'Mailbox that receives the copy' 'Label'))
        $box = New-GuiTextBox -Text $s.McTarget -Automation 'Target mailbox address' -OnChange { param($x, $e) $s.McTarget = $x.Text; Update-MbtGuiMailCopyTo }
        Add-MbtGuiHandler $box 'LostFocus' { param($sender, $e) if ((Get-MbtGuiScreen) -eq 'mcTo') { $before = $g.McTargetArchive; Start-MbtGuiTargetArchiveLookup; if ($g.McTargetArchive -ne $before) { Show-MbtGuiPage } } }.GetNewClosure()
        $items.Add($box)
        $items.Add((New-GuiText 'Required: the application has no mailbox of its own. The mailbox must be in the scope of the application.' 'Hint'))
        foreach ($i in @(New-MbtGuiTargetArchiveItem $ends)) { $items.Add($i) }
    } else {
        $items.Add((New-GuiMessage -Kind info -Icon shield -Text "**The copy goes into your own mailbox, $($ends.To).** A delegated sign-in can write only into the mailbox of the account that signs in: Microsoft refuses a write into another person's or a shared mailbox. To write into another mailbox, sign in as the application (Setup)."))
    }
    $archiveOk = $ends.Archive.State -in 'Known', 'Unasked', 'Reading'
    if ($ends.Both) {
        $items.Add((New-GuiText 'Where does each part go?' 'Label'))
        $target = if ($ends.To) { $ends.To } else { 'the mailbox' }
        $choices = @(
            @('Mirror', 'Mirror (recommended)', "The Primary part goes into a folder of the Primary mailbox of $target, the Archive part into a folder of its Archive.", $archiveOk),
            @('Primary', 'All into the Primary mailbox', "Both parts go into folders of the Primary mailbox of $target.", $true),
            @('Archive', 'All into the Archive', "Both parts go into folders of the Archive of $target.", $archiveOk))
        foreach ($c in $choices) {
            $layout = $c[0]
            $items.Add((New-GuiOption -Type Radio -Group layout -Title $c[1] -Hint $(if ($c[3]) { $c[2] } else { 'This mailbox has no archive that can be used.' }) -Checked ($ends.Layout -eq $layout) -Disabled:(-not $c[3]) -OnChange { $s.McLayout = $layout; Show-MbtGuiPage }.GetNewClosure()))
        }
        if (-not $archiveOk) { $items.Add((New-GuiMessage -Kind info -Icon info -Text '**The Archive part goes into the Primary mailbox.** This mailbox has no archive that can be used, so the two parts go into folders of its Primary mailbox.')) }
        if (-not $s.TgtName) { $s.TgtName = "Copy of $(($ends.From -split '@')[0]) $((Get-Date).ToString('yyyy-MM-dd'))" }
        if (-not $s.TgtName2) { $s.TgtName2 = "$($s.TgtName) (Archive)" }
        foreach ($i in @(New-MbtGuiMailCopyFolderOptions -Which 1 -Title 'Folder of the Primary part')) { $items.Add($i) }
        foreach ($i in @(New-MbtGuiMailCopyFolderOptions -Which 2 -Title 'Folder of the Archive part')) { $items.Add($i) }
    } else {
        $items.Add((New-GuiText 'Part of the mailbox' 'Label'))
        foreach ($place in @(@('Primary', 'Primary mailbox', ''), @('Archive', 'Archive', $(switch ($ends.Archive.State) { 'None' { 'This mailbox has no archive.' } 'Unknown' { 'The archive could not be looked up: type its archive mailbox id.' } default { '' } })))) {
            $kind = $place[0]
            $disabled = ($kind -eq 'Archive' -and -not $archiveOk)
            $items.Add((New-GuiOption -Type Radio -Group loc -Title $place[1] -Hint $place[2] -Checked ($s.TgtLoc -eq $kind) -Disabled:$disabled -OnChange { $s.TgtLoc = $kind; Show-MbtGuiPage }.GetNewClosure()))
        }
        if (-not $s.TgtName) { $s.TgtName = "Copy of $(($ends.From -split '@')[0]) $((Get-Date).ToString('yyyy-MM-dd'))" }
        foreach ($i in @(New-MbtGuiMailCopyFolderOptions -Which 1 -Title 'Folder')) { $items.Add($i) }
    }
    $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**Nothing is deleted. Nothing is overwritten.** The copy only adds items. A folder is never renamed.'))
    if (Test-MbtGuiSelectionHasDeletedItems $sel) {
        $items.Add((New-GuiMessage -Kind info -Icon shield -Text '**Your selection holds deleted items (Recoverable Items).** They are put in a normal folder named **Restored deleted items** (inside your new folder if you chose one), never back into Recoverable Items.'))
    }
    $mapBtn = New-GuiButton -Text 'Use a mapping file...' -Small -Icon open -OnClick { $f = Select-MbtGuiFile -Title 'Mapping file' -Filter 'Mapping (*.psd1;*.json)|*.psd1;*.json'; if ($f) { $s.Mapping = $f; Show-MbtGuiPage } }
    $mapLine = if ($s.Mapping) { New-GuiText "Mapping file: $($s.Mapping)" 'Small' } else { New-GuiText 'For renaming folders while copying (source path to target path). Optional.' 'Hint' }
    $items.Add((New-GuiMore -Summary 'More options' -Content @($mapBtn, $mapLine)))
    $problem = Test-MbtGuiMailCopyTarget $s
    if ($problem) { $items.Add((New-GuiMessage -Kind warn -Icon warn -Text $problem)) }
    $right = New-GuiCard -Title 'Where to copy' -Info "$($ends.FromLabel) ($($ends.FromKind)) $([char]0x2192)" -Content $items.ToArray()
    Set-MbtGuiActions -Footer $(if ($problem) { $problem } else { 'Choose the mailbox and where in it the items go.' }) -Label 'Continue to Verify' -Enabled (-not $problem) -OnClick { Move-MbtGuiStep 1 }
    return (New-GuiStack @((New-GuiText 'Into which mailbox?' 'H2'), (New-GuiTwoColumns -Left $left -Right $right)))
}

function New-MbtGuiMailCopyConfirmCard {
    <# "Before anything is written": the target, the volume, what the copy does, and ONE box that says exactly what, from where and into where. Start stays grey until it is ticked. #>
    param([string]$ItemsQuantity, [long]$Bytes, [bool]$SizeUnknown, [bool]$AtMost, [bool]$Everything)
    $g = $script:Gui; $s = $g.S
    $mid = [char]0x00B7
    $ends = Get-MbtGuiMailCopyEnds
    $folderText = Get-MbtGuiMailCopyFolderText $ends
    $target = [Windows.Controls.Border]::new(); $target.CornerRadius = [Windows.CornerRadius]::new(8); $target.Padding = [Windows.Thickness]::new(14, 10, 14, 12); $target.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    Set-MbtGuiResource $target ([Windows.Controls.Border]::BackgroundProperty) 'MbtAccentSoft'
    $eyebrow = New-GuiText 'INTO' 'Small' -NoWrap; $eyebrow.FontWeight = [Windows.FontWeights]::SemiBold; Set-MbtGuiResource $eyebrow ([Windows.Controls.TextBlock]::ForegroundProperty) 'MbtBrandText'
    $big = New-GuiText $ends.To 'Big' -NoWrap; $big.FontSize = 22
    $lines = [Collections.Generic.List[object]]::new()
    $parts = @(if ($ends.Both) { @(@('Primary', $s.TgtMode, $s.TgtName), @('Archive', $s.TgtMode2, $s.TgtName2)) } else { , @([string]$s.TgtLoc, $s.TgtMode, $s.TgtName) })
    $index = 0
    foreach ($part in $parts) {
        $place = if ($ends.Both) { [string]$ends.Pairs[$index][1] } else { [string]$part[0] }
        $line = [Windows.Controls.StackPanel]::new(); $line.Orientation = 'Horizontal'; $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        $pill = New-GuiPill $place 'run'; $pill.Margin = [Windows.Thickness]::new(0, 0, 10, 0)
        $fi = New-GuiIcon folder 14; $fi.Margin = [Windows.Thickness]::new(0, 0, 6, 0)
        $prefix = if ($ends.Both) { "$($part[0]) part " + [char]0x2192 + ' ' } else { '' }
        $ft = New-GuiText $(if ($part[1] -eq 'new') { "$prefix" + "in a new folder named **$($part[2])**" } else { "$prefix" + 'in the folders that have the same names' }) 'Body'; $ft.VerticalAlignment = 'Center'
        $line.Children.Add($pill) | Out-Null; $line.Children.Add($fi) | Out-Null; $line.Children.Add($ft) | Out-Null
        $lines.Add($line); $index++
    }
    $from = New-GuiText "copied from **$($ends.FromLabel)** $mid $($ends.FromKind)" 'Body'; $from.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $target.Child = (New-GuiStack (@($eyebrow, $big) + $lines.ToArray() + @($from)))
    $volume = if ($SizeUnknown) { "$ItemsQuantity" } else { "$ItemsQuantity $mid $(if ($AtMost) { 'at most ' })$(Format-MbtGuiBytes $Bytes)" }
    $vol = New-GuiText $volume 'Big'; $vol.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
    $sub = New-GuiText 'will be added to this mailbox.' 'Hint'; $sub.Margin = [Windows.Thickness]::new(0)
    $warn = New-GuiMessage -Kind warn -Icon shield -Text '**Adds only.** Nothing is deleted or overwritten. This tool cannot undo a copy: you would delete the items yourself.'
    $what = if ($Everything) { 'everything' } else { $ItemsQuantity }
    $claim = "I checked: copy $what from $($ends.FromKind) of $($ends.FromLabel) into $($ends.ToPlaces) of $($ends.ToLabel) $mid $folderText"
    $box = New-GuiOption -Type Check -Title $claim -Checked $s.Confirmed -Margin '0,12,0,0' -OnChange {
        param($x, $e)
        $s.Confirmed = [bool]$x.IsChecked
        $s.ConfirmKey = $(if ($s.Confirmed) { Get-MbtGuiPlanKey } else { '' })
        Update-MbtGuiPrimary -Enabled ($s.Confirmed -and $s.PlanState -eq 'ok') -Footer (Get-MbtGuiPlanFooter)
    }.GetNewClosure()
    $box.FontWeight = [Windows.FontWeights]::SemiBold
    $frame = [Windows.Controls.Border]::new(); $frame.BorderThickness = [Windows.Thickness]::new(1); $frame.CornerRadius = [Windows.CornerRadius]::new(8); $frame.Padding = [Windows.Thickness]::new(12, 0, 12, 12); $frame.Margin = [Windows.Thickness]::new(0, 14, 0, 0)
    Set-MbtGuiResource $frame ([Windows.Controls.Border]::BorderBrushProperty) 'AccentFillColorDefaultBrush'
    $frame.Child = $box
    return (New-GuiCard -Title 'Before anything is written' -Content @($target, $vol, $sub, $warn, $frame))
}

function Build-MbtGuiMailCopyPlanPage {
    $g = $script:Gui; $s = $g.S
    $sel = Get-MbtGuiPlanSelection
    $ends = Get-MbtGuiMailCopyEnds
    $period = Get-MbtGuiPeriod $s
    $mid = [char]0x00B7
    $everything = [bool]($sel.PSObject.Properties['Everything'] -and $sel.Everything)
    $bytes = [long]$sel.Bytes
    $sizeUnknown = ($sel.UnknownSize -gt 0 -and $bytes -le 0)
    $itemsQuantity = Format-MbtGuiSelectionItems $sel -WithNoun -AtMost:($period.Active)
    $store = (New-MbtGuiRequest -Task mailcopy).StorePath
    $target = if ($s.TgtMode -eq 'new') { $s.TgtName } else { 'the same folder names' }
    $targetArchive = if ($s.TgtMode2 -eq 'new') { $s.TgtName2 } else { 'the same folder names' }
    $readText = if ($everything) { "Read the folder tree of $($ends.FromKind) and list everything in it." } else { 'Read the folder tree and list the items you ticked.' }
    $steps = [Collections.Generic.List[string]]::new()
    $steps.Add($(if ($period.Active) { "Read the folder tree and list $(if ($everything) { 'everything' } else { 'the items you ticked' }), keeping the items $($period.Text)." } else { $readText }))
    $steps.Add('Download them into the store on this PC, checking each one.')
    $steps.Add('Open the store again and check it. Here the second part begins.')
    if ($ends.Both) {
        $steps.Add("Primary part: create the folders under **$target** in the $($ends.Pairs[0][1]) mailbox of $($ends.To), then send the items, one by one.")
        $steps.Add("Archive part: create the folders under **$targetArchive** in the $($ends.Pairs[1][1]) mailbox of $($ends.To), then send the items, one by one.")
    } else {
        $steps.Add("Create the folders under **$target** in the mailbox that receives the copy.")
        $steps.Add("Send $itemsQuantity, one by one, into that mailbox.")
    }
    $steps.Add('For any item Microsoft does not answer for, look in the folder and decide by itself. Then a final check of the whole job.')
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $eta = Get-MbtGuiPlanEta -Task import -Bytes $bytes
    $etaText = if ($sizeUnknown) { 'cannot be estimated yet: Microsoft does not give the size of every folder in advance. It shows once the copy runs.' } else { "**$($eta.Text)**, mostly the second part: Microsoft accepts only 1 to 3 GiB per hour into one mailbox" }
    $sizeText = if ($sizeUnknown) { 'size unknown before the check' } else { "$(if ($period.Active) { 'at most ' })$(Format-MbtGuiSelectionSize $sel)" }
    $intoText = if ($ends.Both) { "$($ends.ToLabel) $mid Primary part into the $($ends.Pairs[0][1]), Archive part into the $($ends.Pairs[1][1])" } else { "$($ends.ToLabel) $mid $($ends.ToKind) mailbox" }
    $factRows = @(@('From', "$($ends.FromLabel) $mid $($ends.FromKind) $mid **only read**"), @('Into', $intoText), @('Store', "$store (stays on this PC)"),
        @('Size', "$(if ($everything) { 'Everything: ' })$itemsQuantity $mid $sizeText"), @('Time', (New-GuiText $etaText 'Body')))
    $facts = New-GuiFacts $factRows
    $warn = New-GuiMessage -Kind warn -Icon clock -Text '**This is a long job.** The first part is quick, the second is not: Microsoft accepts only 1 to 3 GiB per hour into one mailbox, whatever the speed of your PC or network. You can stop and continue as often as you like: the part that is finished is not done again, and no item is added twice.'
    $g.PlanHolder = [Windows.Controls.ContentControl]::new(); $g.PlanHolder.Content = New-MbtGuiPlanStateMessage
    $free = $null; try { $free = [double](& $g.Engine.FreeSpace $s.WorkFolder) } catch { $free = $null }
    $need = [double]$bytes * 1.1
    $drive = if ($s.WorkFolder -match '^([A-Za-z]:)') { $Matches[1].ToUpperInvariant() } else { 'the disk' }
    $enough = ($null -eq $free) -or ($need -le $free)
    $diskRow = New-MbtGuiCheckRow -State $(if ($enough) { 'ok' } else { 'bad' }) -Text $(if ($enough) { 'Enough disk space for the store' } else { 'Not enough disk space for the store' }) -Detail $(if ($bytes -le 0) { "$(if ($null -ne $free) { Format-MbtGuiBytes $free } else { 'unknown' }) free on $drive" } else { "about $(Format-MbtGuiBytes $need) needed, $(if ($null -ne $free) { Format-MbtGuiBytes $free } else { 'unknown' }) free on $drive" })
    $placeRow = New-MbtGuiCheckRow -State $(if ($ends.Same) { 'bad' } else { 'ok' }) -Text $(if ($ends.Same) { 'The mailbox you copy from is the target' } else { 'A different place' }) -Detail "from $($ends.FromLabel) ($($ends.FromKind)) into $($ends.ToLabel) ($($ends.ToKind))"
    $ruleRow = if ($ends.ToOnPrem) { New-MbtGuiCheckRow -State ok -Text 'The account writes into the Exchange Server' -Detail "the account running this console writes into $($ends.To); the check below opens the mailbox" }
        else { New-MbtGuiCheckRow -State ok -Text $(if ($ends.App) { 'The application writes into the target' } else { 'You write into your own mailbox' }) -Detail $(if ($ends.App) { 'the target must be in the scope of the application; the check above looks at it' } else { "$($ends.To), the account that is signed in (a delegated sign-in cannot write into another mailbox)" }) }
    # the Exchange Server that receives is checked with the plan; the sign-in to Microsoft 365 is a line of its own when an Exchange Server is read and Microsoft 365 receives
    $targetRow = $null
    if ($ends.ToOnPrem) { $g.AccessHolder = [Windows.Controls.ContentControl]::new(); $g.AccessHolder.Content = New-MbtGuiExchangeCheckRow; $targetRow = $g.AccessHolder }
    elseif (Get-MbtGuiSourceOnPrem) { $targetRow = New-MbtGuiCloudSignInCheckRow }
    $sourceRow = if (Get-MbtGuiSourceOnPrem) { $g.SourceHolder = [Windows.Controls.ContentControl]::new(); $g.SourceHolder.Content = New-MbtGuiExchangeSourceCheckRow; $g.SourceHolder } elseif ($ends.ToOnPrem) { New-MbtGuiCloudSignInCheckRow } else { New-MbtGuiSignInCheckRow }
    $checkRows = @($g.PlanHolder, $sourceRow, $targetRow, $placeRow, $ruleRow, $diskRow)
    $checks = New-GuiCard -Title 'Checks' -Content $checkRows
    $left = New-GuiStack @($checks, (New-GuiCard -Title 'What will be done' -Content @($ol, $facts, $warn)))
    $before = New-GuiCard -Title 'Before you start' -Content @((New-GuiText ([char]0x2022 + '  Keep the PC plugged in and awake (the console does this for you).') 'Body'), (New-GuiText ([char]0x2022 + '  The mailbox you copy from is only read. The store stays on this PC after the copy: it is the proof of what was read.') 'Body'), (New-MbtGuiSleepInfo))
    $right = New-GuiStack @((New-MbtGuiMailCopyConfirmCard -ItemsQuantity $itemsQuantity -Bytes $bytes -SizeUnknown $sizeUnknown -AtMost $period.Active -Everything $everything), $before)
    $key = Get-MbtGuiPlanKey
    if ($s.PlanKey -ne $key) { $s.PlanState = 'idle'; $s.PlanKey = $key; Start-MbtGuiPlanCheck }
    if ($s.ConfirmKey -ne $key) { $s.Confirmed = $false; $s.ConfirmKey = '' }
    Set-MbtGuiActions -Footer (Get-MbtGuiPlanFooter) -Label "Start the copy into $($ends.To)" -Icon play -Enabled ($s.Confirmed -and $s.PlanState -eq 'ok' -and -not $ends.Same) -OnClick { Start-MbtGuiRun }
    return (New-GuiStack @((New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right $right -LeftWidth 520) -Task mailcopy -Include @('conc', 'retry', 'reconcile', 'tries', 'awake'))))
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB+do4+TBfIq+eI
# NxDYUyBG1Mf1oih66YqRmhJVQPnzJKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCC8khGyehtk
# G4GCi1rky9Zos41rDywFBjTdOl8/CLoHtTANBgkqhkiG9w0BAQEFAASCAgBkkNMY
# gA+IC967qDv8K13YDboU1HuJ+PW4Do6QIDLwY0mA0X4MSCgrvGwHRz8dQ28iniFy
# +fvPxdfUgQi6rilcn3NK+vCoG3RKSpOmjWqnessUuei958iULabV+trzumYOdsAr
# 0bkR5TQM14u3/3S0tnUn2FnHJKqDTa0OOTnPhdteSsGf97rPLMcF8w5aEgbZfJrr
# vy5gMPmoAYFISxa6KVgGJd+P+N/wb8aheLueA0ZFSXEsmSQBw1H/6AiY0HOmJXkr
# GyhtThjmlXpDyY9qTZ7wyeg4AYelsGvqteJ1BFJ095JpbtN8vH4PuDMnJy0aMtW+
# /HCF9iXRn/yy+c324lLNlCRzOZDTnNJ3blImL/ihLih8IxqEL3x9bVQ+gP5voJB8
# MKsU1+fBLFVMZ/CRYqk9TXxGEv9AWG8RZWte+TXLLW7evbSQdiednDDWVipE4KfY
# Nd12fJk7PeHRQA0NJAQyWKqKvddoYu06yhVF5c5yQD5JNxQwbann1TCvZR/O36Ff
# HybdPQD176NS/8cbzgGurVr8ca/mjyM9AQH3v1tToEOkEZuLo/IC3qBA7zlb/Wgo
# Tv+h/6a6PL8QpoQIDrvck3CZAIE/h2NxcaDuiMm6jMDl6WxuODoCA5dDP/NcAYNU
# KztACDpKIfln07sag2bOuMZC+HzMC107xis4uaGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgyT2PmC9/TUY4CuzfvwDs2CiDCe8cN9I/bNAUPUBhleICCFtC/u32AIvz
# GA8yMDI2MTIyOTA4MjkwNFowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjI5MDgyOTA0WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgyP9FNHyZf1/neI6ZsTePEomIBHLH
# 7h7MV4qXW0CB43AwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIHAMUdaHyFSU
# BDiY2VlPuXwRmZhw92I88wZA1pMLTQwNAiEA6uEHWQ+dpkXFad9fD+3tRtUWDkUp
# mogCWkbRN4MkH5s=
# SIG # End signature block
