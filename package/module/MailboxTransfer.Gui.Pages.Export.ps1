#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - sign-in card and the pages of Browse and export (dot-sourced by Start-MailboxTransferConsole.ps1).

.NOTES
    Author  : Nicolas Fabert
#>
Set-StrictMode -Version Latest

#region Plain-words errors ---------------------------------------------------------

function ConvertTo-MbtGuiMessage {
    <# What happened, in one sentence, from a raw engine message. Returns Text and Tech (the raw message, for the collapsed technical line). #>
    param([string]$Raw)
    $r = [string]$Raw
    $text = switch -Regex ($r) {
        'AADSTS50011|AADSTS500113|does not accept the Windows sign-in window' {
            $u = [regex]::Match($r, 'ms-appx-web://microsoft\.aad\.brokerplugin/[0-9A-Za-z-]+').Value
            if (-not $u) { $u = 'ms-appx-web://microsoft.aad.brokerplugin/<application id>' }
            "Microsoft does not accept the sign-in window for this application yet. Ask your administrator to add this redirect URI to the app registration (Authentication, Mobile and desktop applications): $u. Until then, use a code instead."; break
        }
        'is damaged .*without -NoRepair' { 'This PST file is damaged, and its repair is turned off. Go back to Into, open More options and tick Repair a damaged PST file.'; break }
        'could not be repaired: (?<why>.+)$' { "This PST file is damaged, and it could not be repaired. $($Matches.why.Substring(0, 1).ToUpperInvariant() + $Matches.why.Substring(1))"; break }
        'sign-in window was closed before' { 'The sign-in window was closed before the sign-in was finished. Press Sign in to try again, or use a code instead.'; break }
        'sign-in window did not finish within' { 'The sign-in window did not finish in time. Press Sign in to try again, or use a code instead.'; break }
        'AADSTS50173|AADSTS700082|grant has expired|signin-required' { 'Your sign-in has expired. Sign in again to continue. Nothing is lost.'; break }
        'device.?code.*expired|AADSTS70019|code has expired' { 'The code has expired. Get a new code.'; break }
        'No certificate with the thumbprint|has no private key|certificate .* expired|is not valid before|Cannot open the certificate' { 'The certificate cannot be used. Check the thumbprint, that the certificate is installed on this PC with its private key, and that it has not expired.'; break }
        'AADSTS700027|certificate was refused|AADSTS700016|AADSTS90002|not found in the tenant' { 'Microsoft does not accept this application or this certificate. Check the tenant and the application id, and that the certificate was added to the application.'; break }
        'Cannot find the mailbox id|FullAccess|Full Access' { 'We cannot open this mailbox. Check the address, and that you have the Full Access right on it (a new right can take up to an hour to apply).'; break }
        'MailboxNotFound|mailbox.*not found|ResourceNotFound|ErrorNonExistentMailbox' { 'We cannot find this mailbox. Check the address. Mailboxes that are not in Exchange Online cannot be used.'; break }
        '->\s*(500|502|503|504)\b|\b(BadGateway|ServiceUnavailable|GatewayTimeout)\b|HttpClient\.Timeout|timed out' { 'Microsoft did not answer correctly (a temporary problem). Try again in a moment.'; break }
        '403|ErrorAccessDenied|Access is denied|Forbidden' {
            if ([string](Get-MbtGuiProp (Get-MbtGuiProp $script:Gui 'S') 'AuthMode' '') -eq 'app') { 'The application is not allowed to do this. Ask your administrator to check two things: this mailbox is in the scope of the application, and the application has the APPLICATION permissions (MailboxFolder.Read.All and MailboxItem.Read.All to browse, MailboxItem.Export.All to export, MailboxFolder.ReadWrite.All and MailboxItem.ImportExport.All to import).' }
            else { 'Your account is not allowed to do this. Ask your administrator to check two things: you have the Full Access right on this mailbox, and the application has the DELEGATED permissions (MailboxFolder.Read and MailboxItem.Read to browse, MailboxItem.Export to export, MailboxFolder.ReadWrite and MailboxItem.ImportExport to import).' }
            break
        }
        'not enough space|disk.*full|IOException.*space' { 'The disk is full. Free some space and press Try again. What was downloaded is kept.'; break }
        'already exists' { 'This file already exists. The tool never overwrites a file. Choose another name.'; break }
        'cannot reach|NameResolution|No such host|network|SocketException' { 'We cannot reach Microsoft. Trying again every 30 seconds. Check your internet connection.'; break }
        default { 'Something went wrong. The technical message below says what.' }
    }
    $temporary = if ($r -match '->\s*(500|502|503|504)\b|\b(BadGateway|ServiceUnavailable|GatewayTimeout)\b|HttpClient\.Timeout|timed out') { 'service' }
    elseif ($r -match 'cannot reach|NameResolution|No such host|network|SocketException') { 'network' }
    else { '' }
    [pscustomobject]@{ Text = $text; Tech = $r; Known = ($text -notlike 'Something went wrong*'); Temporary = $temporary }
}

#endregion

#region Sign-in -----------------------------------------------------------------------------------------

function Get-MbtGuiDeviceCodeFile {
    $g = $script:Gui
    $root = if ($g.S.WorkFolder) { $g.S.WorkFolder } else { $env:TEMP }
    return (Join-Path $root 'device-code.txt')
}

function Get-MbtGuiSignInSettings {
    <# The tenant and the application for a sign-in as the user: the configuration, or what was typed on the Setup page. Asks = something is missing. #>
    $e = Get-MbtGuiEffectiveSignIn -S $script:Gui.S
    [pscustomobject]@{ TenantId = $e.Tenant; ClientId = $e.Client; Asks = [bool]($e.Missing.Count -or $e.TenantChanged -or $e.ClientChanged) }
}

function Test-MbtGuiAppSignIn {
    <# The three values of "the application" (tenant, application id, certificate thumbprint): the message in plain words, or $null when they can be used. #>
    param([hashtable]$S)
    $e = Get-MbtGuiEffectiveSignIn -S $S
    if (-not $e.Tenant) { return 'The tenant is missing. Open Setup and type it: its id (a guid) or its domain, like contoso.onmicrosoft.com.' }
    if ($e.Tenant -in 'common', 'organizations', 'consumers') { return 'Type the id or the domain of your tenant, not a general name (Setup).' }
    if ($e.Client -notmatch '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { return 'The application (client) id is missing or is not a guid. Open Setup and type it, like 00000000-0000-0000-0000-000000000000.' }
    if (($e.Thumb -replace '[^0-9A-Fa-f]', '').Length -ne 40) { return 'The thumbprint of the certificate is missing or is not 40 characters (letters a-f and digits). Open Setup and type it; it is shown in the certificate details.' }
    return $null
}

function Get-MbtGuiWindowHandle {
    <# The handle of the console window: the Windows sign-in window opens over it. 0 when the window has none yet (the engine then uses the console window of the process). #>
    $w = Get-MbtGuiProp $script:Gui 'Window'
    if (-not $w) { return [long]0 }
    try { return [long]([Windows.Interop.WindowInteropHelper]::new($w).Handle) } catch { return [long]0 }
}

function Start-MbtGuiSignIn {
    param([bool]$UseCode = $false)
    $g = $script:Gui; $s = $g.S
    if ($UseCode -and $s.SigningIn -and $s.SignInCts) {
        # the sign-in window is still waited for: it is ended, and the code is asked for as soon as the worker is free
        $s.SwitchToCode = $true
        try { $s.SignInCts.Cancel() } catch { Write-Verbose "cancel: $_" }
        $s.CodeShown = $true; $s.Code = $null
        Show-MbtGuiPage
        return
    }
    $addr = $s.Mailbox.Trim()
    if ($addr -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $s.SignInError = 'Type the address of the mailbox, like adele.vance@contoso.com.'
        Show-MbtGuiPage; return
    }
    # "the application": tenant, application (client) id and the thumbprint of its certificate, from the configuration or typed on the Setup page for this run only (nothing is saved)
    $appArg = $null
    $settings = $null
    if ($s.AuthMode -eq 'app' -and (Get-MbtGuiCapability 'AppOnly')) {
        $UseCode = $false
        $bad = Test-MbtGuiAppSignIn -S $s
        if ($bad) { $s.SignInError = $bad; Show-MbtGuiPage; return }
        $eff = Get-MbtGuiEffectiveSignIn -S $s
        $appArg = @{ Tenant = $eff.Tenant; ClientId = $eff.Client; Thumbprint = ($eff.Thumb -replace '[^0-9A-Fa-f]', '') }
    } else {
        $settings = Get-MbtGuiSignInSettings
        if ($settings.Asks) {
            $guid = '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'
            if ($settings.TenantId -notmatch $guid -and $settings.TenantId -notmatch '^[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$') { $s.SignInError = 'The tenant is missing. Open Setup and type it: its directory id (a GUID) or its domain name, like contoso.onmicrosoft.com.'; $s.SignInTech = ''; Show-MbtGuiPage; return }
            if ($settings.ClientId -notmatch $guid) { $s.SignInError = 'The application (client) id is missing. Open Setup and type the id of the app registration: a GUID.'; $s.SignInTech = ''; Show-MbtGuiPage; return }
        }
    }
    # the Windows sign-in window needs a component of Microsoft.Graph.Authentication: without it the sign-in uses a code, and says so
    $s.SignInNote = ''
    if (-not $appArg -and -not $UseCode) {
        $probe = Get-MbtGuiProp $g.Engine 'WindowSignIn'
        $win = $null; if ($probe) { try { $win = & $probe } catch { $win = $null } }
        if ($win -and -not $win.Available) { $UseCode = $true; $s.SignInNote = "The Windows sign-in window cannot be used on this PC ($($win.Reason)). A code is used instead." }
    }
    if ((Get-MbtGuiArchiveKey $s.Mailbox) -ne (Get-MbtGuiArchiveKey $addr)) { $s.ArchiveIds = @{}; $s.ArchiveState = $null; $s.ArchiveText = ''; $s.ArchiveProblem = '' }
    if (Get-MbtGuiSourceOnPrem) { $s.McTarget = $addr }
    $s.Mailbox = $addr; $s.SigningIn = $true; $s.SignInError = ''; $s.CodeShown = $UseCode; $s.Code = $null; $s.SwitchToCode = $false
    $s.SignInCts = [Threading.CancellationTokenSource]::new()
    $codeFile = Get-MbtGuiDeviceCodeFile
    if (Test-Path -LiteralPath $codeFile) { Remove-Item -LiteralPath $codeFile -Force -ErrorAction SilentlyContinue }
    Show-MbtGuiPage
    & $g.Engine.SignIn $addr $UseCode $codeFile {
        param($info)
        $s.SigningIn = $false; $s.Signed = $true; $s.Token = $info; $s.Account = $info.Account; $s.CodeShown = $false; $s.SignInCts = $null
        # a copy that reads an Exchange Server signs in to Microsoft 365 for the mailbox that receives it: the folders on screen are the ones of the Exchange Server
        if (Get-MbtGuiSourceOnPrem) { $g.McTargetArchive = $null; $s.PlanState = 'idle'; if ($s.Task -eq 'mailcopy' -and $s.AuthMode -eq 'app') { Start-MbtGuiTargetArchiveLookup } }
        elseif ($s.Task -ne 'many') { Read-MbtGuiLocations }
        Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg)
        $s.SigningIn = $false; $s.Signed = $false; $s.CodeShown = $false; $s.Code = $null; $s.SignInCts = $null
        if ($s.SwitchToCode) { $s.SwitchToCode = $false; Start-MbtGuiSignIn -UseCode $true; return }
        $m = ConvertTo-MbtGuiMessage $msg
        $s.SignInError = $m.Text; $s.SignInTech = $m.Tech
        Show-MbtGuiPage
    }.GetNewClosure() $false $(if ($settings) { $settings.TenantId } else { '' }) $(if ($settings) { $settings.ClientId } else { '' }) $appArg (Get-MbtGuiWindowHandle) $(if ($s.WorkFolder) { Join-Path $s.WorkFolder 'logs' } else { '' }) $s.SignInCts
}

function Step-MbtGuiSignInCode {
    <# While a device-code sign-in waits, the engine writes "DEVICE CODE: <code> URL: <url>" to a file: show it in the card. #>
    $g = $script:Gui
    if (-not $g -or -not $g.S.SigningIn -or $g.S.Code) { return }
    $f = Get-MbtGuiDeviceCodeFile
    if (-not (Test-Path -LiteralPath $f)) { return }
    $line = (Get-Content -LiteralPath $f -ErrorAction SilentlyContinue | Select-Object -First 1)
    if ($line -match 'DEVICE CODE:\s*(\S+)\s+URL:\s*(\S+)') {
        $g.S.CodeShown = $true
        $g.S.Code = @{ Code = $Matches[1]; Url = $Matches[2]; Until = (Get-Date).AddMinutes(15) }
        Show-MbtGuiPage
    }
}

function Get-MbtGuiArchiveKey {
    <# The archive mailbox id typed for a mailbox is kept under its address, in lower case. #>
    param([string]$Address)
    return $Address.Trim().ToLowerInvariant()
}

function Read-MbtGuiLocations {
    $g = $script:Gui; $s = $g.S
    $s.Reading = $true
    # the archive id typed for this mailbox (or for the other mailbox that is open, under its address) wins, then the ones of Setup (Expert), then the configuration file
    $archiveKey = Get-MbtGuiArchiveKey $(if ($s.Shared) { $s.Shared } else { $s.Mailbox })
    $ownIds = (-not $s.Shared -and $s.AuthMode -ne 'app')
    $archiveId = if ($s.ArchiveIds.ContainsKey($archiveKey)) { [string]$s.ArchiveIds[$archiveKey] } elseif ($ownIds) { [string]$s.ArchiveIdValue } else { '' }
    $primaryId = if ($ownIds) { [string]$s.PrimaryIdValue } else { '' }
    & $g.Engine.Locations $s.Mailbox $s.LocationsFile {
        param($locs, $archive)
        $s.Locations = @($locs); $s.ArchiveState = $archive; $s.Reading = $false
        foreach ($l in $s.Locations) { if (-not $s.LocationChecked.ContainsKey($l.Kind)) { $s.LocationChecked[$l.Kind] = $true } }
        Sync-MbtGuiLocationRoots
        Show-MbtGuiPage
    }.GetNewClosure() {
        param($msg) $s.Reading = $false; $s.Locations = @(); $s.ArchiveState = $null; $m = ConvertTo-MbtGuiMessage $msg; $s.SignInError = $m.Text; $s.SignInTech = $m.Tech; $s.Shared = ''; Show-MbtGuiPage
    }.GetNewClosure() $s.Shared $null $archiveId $primaryId
}

function Set-MbtGuiRecoverable {
    <# "Include deleted items (Recoverable Items)" is changed: the box follows, and the folder comes into the tree or leaves it. Every other tick stays. #>
    param([Parameter(Mandatory)][bool]$On)
    $g = $script:Gui
    if ([bool]$g.S.RecoverableItems -eq $On) { return }
    $g.S.RecoverableItems = $On
    $box = Get-MbtGuiProp $g 'RecoverableBox'
    if ($box -and [bool]$box.IsChecked -ne $On) { $box.IsChecked = $On }
    Sync-MbtGuiLocationRoots
}

function Sync-MbtGuiLocationRoots {
    <# The browser shows the locations that are ticked in "Where to look", with or without Recoverable Items. A location that stays keeps its open folders and its ticks. #>
    $g = $script:Gui; $s = $g.S
    $browser = Get-MbtGuiBrowser 'export'
    $want = @($s.Locations | Where-Object { $_.Kind -ne 'AuxArchive' -and $s.LocationChecked[$_.Kind] })
    & $g.Engine.Roots $want {
        param($roots)
        Set-MbtGuiBrowserRoots -Browser $browser -Roots @($roots) -Keep
        foreach ($r in @($browser.Roots)) { Sync-MbtGuiRecoverableNode $browser $r }
        if ((Get-MbtGuiScreen) -eq 'exFrom') { Update-MbtGuiExportFromFooter }
    }.GetNewClosure() { param($msg) $browser.C.ListEmpty.Text = "The folders could not be read: $msg" }.GetNewClosure() ([bool]$s.RecoverableItems)
}

function New-MbtGuiSignInCard {
    <# Sign in (not yet), or Mailbox (signed in). Wording is generic on purpose: who may sign in for another mailbox depends on the rights the account has. #>
    param([ValidateSet('export', 'import', 'copyto', 'many')][string]$Use = 'export')
    $g = $script:Gui; $s = $g.S
    if ($s.Signed) {
        $box = New-GuiTextBox -Text $s.Mailbox -ReadOnly -Automation 'Mailbox address'
        $out = New-GuiButton -Text 'Sign out' -OnClick { if ($Use -eq 'copyto') { & $g.Engine.SignOut; $s.Signed = $false; $g.McTargetArchive = $null; $s.PlanState = 'idle'; Show-MbtGuiPage; return }; & $g.Engine.SignOut; $s.Signed = $false; $s.Shared = ''; $s.ImShared = ''; $s.Locations = @(); $s.ArchiveState = $null; $s.ArchiveIds = @{}; $s.ArchiveText = ''; $s.ArchiveProblem = ''; $s.Code = $null; if ($g.Browsers.ContainsKey('export')) { Set-MbtGuiBrowserRoots -Browser $g.Browsers['export'] -Roots @() }; Show-MbtGuiPage }
        $out.Margin = [Windows.Thickness]::new(0)
        $row = New-GuiRow -Box $box -Button $out
        $tok = $s.Token
        $gaps = @(Get-MbtGuiProp $tok 'Missing' @())
        $missing = if ($gaps.Count) { "$($gaps -join ', ') ($(if ($s.AuthMode -eq 'app') { 'application' } else { 'delegated' }) permissions)" } else { 'Nothing' }
        $facts = New-GuiFacts @(@('Access', $(if ($tok) { [string](Get-MbtGuiProp $tok 'Access' 'Delegated (you, with your rights)') } else { 'Delegated (you, with your rights)' })), @('Can read', $(if ($tok -and (Get-MbtGuiProp $tok 'CanReadMail' $false)) { 'Mail, folders, items (live view)' } else { 'Folders and items (listing without subjects)' })), @('Missing', $(if ($missing -eq 'Nothing') { New-GuiText 'Nothing' 'Muted' } else { $missing })))
        $more = New-GuiMore -Summary 'Sign-in details' -Content @($facts)
        $msgs = @((New-GuiMessage -Kind ok -Icon check -Text $(if ($s.AuthMode -eq 'app' -and $Use -eq 'many') { "Connected as the application (chosen in Setup). It opened **$($s.Account)**; the other mailboxes of the list must be in its scope too. Nothing is kept on this PC." } elseif ($s.AuthMode -eq 'app') { "Connected as the application (chosen in Setup), working on **$($s.Account)**. Nothing is kept on this PC." } else { "Signed in as **$($s.Account)** (delegated, chosen in Setup). The sign-in is kept on this PC, encrypted for your Windows account." })))
        if ($tok -and -not $tok.CanReadMail) { $msgs += New-GuiMessage -Kind warn -Icon warn -Text "Subjects need the $(if ($s.AuthMode -eq 'app') { 'application' } else { 'delegated' }) permission **Mail.Read**. You can still export." }
        return (New-GuiCard -Title $(if ($Use -eq 'many') { 'Sign-in' } else { 'Mailbox' }) -Right (New-GuiPill $(if ($s.AuthMode -eq 'app') { 'Connected' } else { 'Signed in' }) 'ok') -Content (@((New-GuiText 'Mailbox address' 'Label'), $row) + $msgs + @($more)))
    }
    $app = ($s.AuthMode -eq 'app') -and (Get-MbtGuiCapability 'AppOnly')
    $box = New-GuiTextBox -Text $s.Mailbox -Automation 'Mailbox address' -OnChange { param($x, $e) $s.Mailbox = $x.Text; if ($Use -eq 'copyto') { $s.McTarget = $x.Text.Trim() } }
    $eff = Get-MbtGuiEffectiveSignIn -S $s
    $content = @()
    $content += New-GuiText $(if ($Use -eq 'copyto') { 'Mailbox that receives the copy' } elseif ($app -and $Use -eq 'many') { 'Mailbox used to try the sign-in' } elseif ($app) { 'Mailbox the application works on' } elseif ($Use -eq 'many') { 'Your address' } else { 'Mailbox to look at' }) 'Label'
    $content += $box
    $content += New-GuiText $(if ($Use -eq 'copyto' -and $app) { 'Required: the application has no mailbox of its own. It signs in for the mailbox that receives the copy, which must be in the scope of the application.' } elseif ($app -and $Use -eq 'many') { 'The first one of the list is proposed. The application must have every mailbox of the list in its scope.' } elseif ($app) { 'Required: the application has no mailbox of its own to fall back on.' } else { 'Use an account that is allowed to read this mailbox. A Microsoft sign-in window opens over the console. Type the account that may open the mailbox.' }) 'Hint'
    $change = New-GuiLink 'Change in Setup' { Open-MbtGuiSetup }; $change.FontSize = 12; $change.HorizontalAlignment = 'Left'; $change.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $facts = New-GuiFacts @(@('Sign in as', $(if ($app) { 'The application (certificate)' } else { 'Me (delegated)' })), @('Tenant', $(if ($eff.Tenant) { $eff.Tenant } else { 'not set (open Setup)' })))
    $content += $facts
    $content += $change
    if ($eff.Missing.Count) { $content += New-GuiMessage -Kind warn -Icon warn -Text ("**Not set: " + ($eff.Missing -join ', ') + '.** Open Setup and type the missing value for this run, or put it in the configuration file.') }
    $btnText = if ($s.SigningIn -and -not $s.CodeShown) { if ($app) { 'Connecting...' } else { 'Waiting for the sign-in window...' } } else { if ($app) { 'Connect' } else { 'Sign in...' } }
    $signin = New-GuiButton -Text $btnText -Accent -Icon key -Disabled:($s.SigningIn) -OnClick { Start-MbtGuiSignIn -UseCode $false }
    $signin.Margin = [Windows.Thickness]::new(0, 12, 8, 0); $signin.HorizontalAlignment = 'Left'
    $content += $signin
    if (-not $app) {
        $first = New-GuiText 'First sign-in of an account Windows does not know? If Windows asks to stay signed in to all apps, choose "No, sign in to this app only".' 'Hint'
        $first.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        $content += $first
    }
    if ($s.ContainsKey('SignInNote') -and $s.SignInNote -and -not $app) { $content += New-GuiMessage -Kind info -Icon info -Text $s.SignInNote }
    if ($s.SignInError) {
        $tech = if ($s.ContainsKey('SignInTech') -and $s.SignInTech) { New-GuiMore -Summary 'Technical message' -Content @((New-GuiText $s.SignInTech 'Small')) } else { $null }
        $content += New-GuiMessage -Kind bad -Icon x -Text $s.SignInError -After @($tech)
    }
    if ($s.CodeShown) {
        $rec = [Windows.Controls.Border]::new(); $rec.BorderThickness = [Windows.Thickness]::new(1); $rec.CornerRadius = [Windows.CornerRadius]::new(8); $rec.Padding = [Windows.Thickness]::new(12, 10, 12, 10); $rec.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
        Set-MbtGuiResource $rec ([Windows.Controls.Border]::BorderBrushProperty) 'DividerStrokeColorDefaultBrush'; Set-MbtGuiResource $rec ([Windows.Controls.Border]::BackgroundProperty) 'LayerFillColorDefaultBrush'
        $head = New-GuiText 'Sign in with a code' 'Body'; $head.FontWeight = [Windows.FontWeights]::SemiBold
        $inner = @($head)
        if ($s.Code) {
            $inner += New-GuiText ("Open **$($s.Code.Url)** on any device and enter the code:") 'Body'
            $code = New-GuiText $s.Code.Code 'Body' -NoWrap; $code.FontSize = 22; $code.FontWeight = [Windows.FontWeights]::SemiBold; $code.Margin = [Windows.Thickness]::new(0, 4, 0, 4)
            $inner += $code
            $inner += New-GuiText ("This code is valid until " + $s.Code.Until.ToString('HH:mm') + '.') 'Small'
            $btns = [Windows.Controls.StackPanel]::new(); $btns.Orientation = 'Horizontal'; $btns.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
            $btns.Children.Add((New-GuiButton -Text 'Copy the code' -Small -OnClick { $null = Set-MbtGuiClipboard $s.Code.Code })) | Out-Null
            $btns.Children.Add((New-GuiButton -Text 'Open the page' -Small -OnClick { Start-Process $s.Code.Url })) | Out-Null
            $inner += $btns
        } else { $inner += New-GuiText 'Getting a code...' 'Hint' }
        $inner += New-GuiText 'Waiting for you to finish... the console continues by itself.' 'Hint'
        $rec.Child = (New-GuiStack $inner)
        $content += $rec
    } elseif (-not $app) {
        $line = [Windows.Controls.WrapPanel]::new(); $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        $line.Children.Add((New-GuiText 'The window does not appear (look behind the console)? ' 'Small')) | Out-Null
        $line.Children[0].Margin = [Windows.Thickness]::new(0, 0, 4, 0)
        $lk = New-GuiLink 'Use a code instead' { Start-MbtGuiSignIn -UseCode $true }; $lk.FontSize = 12
        $line.Children.Add($lk) | Out-Null
        $content += $line
    }
    return (New-GuiCard -Title 'Sign in' -Content $content)
}

function New-MbtGuiSharedMailboxSection {
    <#
        A shared mailbox, or the mailbox of another user, given by its address. Use export: the browse looks into it (Read-MbtGuiLocations);
        Use import: the items go into it (-MailboxId of the engine). Without the capability: shown as coming.
    #>
    param([ValidateSet('export', 'import')][string]$Use)
    $g = $script:Gui; $s = $g.S
    $key = if ($Use -eq 'export') { 'Shared' } else { 'ImShared' }
    $on = Get-MbtGuiCapability 'SharedMailbox'
    $title = if ($on) { 'A shared mailbox, or another user''s mailbox' } else { 'A shared mailbox (coming in this version)' }
    if (-not $on) { return (New-GuiMore -Summary $title -Content @((New-GuiText 'This version of the engine cannot open a mailbox by its address.' 'Hint'))) }
    $hold = @{ Text = [string]$s[$key] }
    $box = New-GuiTextBox -Text $hold.Text -Automation 'Shared mailbox address' -OnChange { param($x, $e) $hold.Text = $x.Text }.GetNewClosure()
    $open = New-GuiButton -Text $(if ($Use -eq 'export') { 'Open it' } else { 'Use it' }) -Small -Icon key -OnClick {
        $addr = $hold.Text.Trim()
        if ($addr -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $s.SignInError = 'Type the address of the mailbox, like projects@contoso.com.'; $s.SignInTech = ''; Show-MbtGuiPage; return }
        $s.SignInError = ''
        $s[$key] = $addr
        if ($Use -eq 'export') {
            $g.ExportSelection = [pscustomobject]@{ Entries = @(); Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false }
            if ($g.Browsers.ContainsKey('export')) { Set-MbtGuiBrowserRoots -Browser $g.Browsers['export'] -Roots @() }
            $s.Locations = @(); $s.LocationChecked = @{}
            Read-MbtGuiLocations
        } else { $s.TgtLoc = 'Primary'; $s.PlanState = 'idle' }
        Show-MbtGuiPage
    }.GetNewClosure()
    $open.Margin = [Windows.Thickness]::new(0, 6, 8, 0); $open.HorizontalAlignment = 'Left'
    $content = [Collections.Generic.List[object]]::new()
    $content.Add((New-GuiText 'Mailbox address' 'Label')); $content.Add($box); $content.Add($open)
    $content.Add((New-GuiText 'You need the **Full Access** right on that mailbox (a new right can take up to an hour to apply). The mailbox is only read unless you import into it.' 'Hint'))
    if ($s[$key]) {
        $back = New-GuiLink 'Back to my own mailbox' {
            $s[$key] = ''
            if ($Use -eq 'export') {
                $g.ExportSelection = [pscustomobject]@{ Entries = @(); Items = 0L; Bytes = 0L; Folders = 0; UnknownSize = 0; SubtreeUnread = $false }
                if ($g.Browsers.ContainsKey('export')) { Set-MbtGuiBrowserRoots -Browser $g.Browsers['export'] -Roots @() }
                $s.Locations = @(); $s.LocationChecked = @{}
                Read-MbtGuiLocations
            } else { $s.PlanState = 'idle' }
            Show-MbtGuiPage
        }.GetNewClosure()
        $content.Add((New-GuiMessage -Kind info -Icon info -Text "**Looking at $($s[$key]).** Signed in as $($s.Account)."))
        $content.Add($back)
    }
    return (New-GuiMore -Summary $title -Content $content.ToArray() -Open:([bool]$s[$key]))
}

function New-MbtGuiArchiveIdInput {
    <# The box "Archive mailbox id", Look again, a problem line and the way to find the id: for a mailbox whose archive could not be looked up. OnText gets the box (a closure), OnLook is the click of Look again (a closure that reads the typed text from the state). #>
    param([string]$Text, [string]$Problem, [string]$Mailbox, [Parameter(Mandatory)][scriptblock]$OnText, [Parameter(Mandatory)][scriptblock]$OnLook)
    $out = [Collections.Generic.List[object]]::new()
    $out.Add((New-GuiText 'Archive mailbox id' 'Label'))
    $box = New-GuiTextBox -Text $Text -Automation 'Archive mailbox id' -OnChange $OnText
    $look = New-GuiButton -Text 'Look again' -Small -Icon refresh -OnClick $OnLook
    $look.Margin = [Windows.Thickness]::new(0, 6, 0, 0); $look.HorizontalAlignment = 'Left'
    $out.Add($box); $out.Add($look)
    if ($Problem) { $out.Add((New-GuiMessage -Kind bad -Icon warn -Text $Problem)) }
    $out.Add((New-GuiText "Type the guid, or **MBX:<guid>@<tenant>**. An administrator finds it in Exchange Online PowerShell with **Get-MailboxLocation -User $Mailbox | Select MailboxGuid, MailboxLocationType** (the line MainArchive), or with **(Get-Mailbox $Mailbox).ArchiveGuid**." 'Hint'))
    return $out.ToArray()
}

function New-MbtGuiArchiveLookupItem {
    <# What "Where to look" says about the archive when it is not in the list: the mailbox has none, or it could not be looked up (why, and how to type its id). Nothing for a shared mailbox. #>
    $g = $script:Gui; $s = $g.S
    $state = [string](Get-MbtGuiProp $s.ArchiveState 'State' '')
    if (-not $s.Signed -or @($s.Locations | Where-Object { $_.Kind -eq 'Archive' }).Count) { return @() }
    if ($s.Shared -and $s.AuthMode -ne 'app') { return @(New-GuiText 'The archive of another mailbox can be read only with the application sign-in (Setup).' 'Hint') }
    if ($state -eq 'None') { return @(New-GuiText 'This mailbox has no archive.' 'Muted' -Margin '0,8,0,0') }
    if ($state -ne 'Unknown') { return @() }
    $permission = if ($s.AuthMode -eq 'app') { 'the application permission' } else { 'the delegated permission' }
    $out = [Collections.Generic.List[object]]::new()
    $out.Add((New-GuiMessage -Kind warn -Icon warn -Text "**The archive could not be looked up.** If this mailbox has an archive, it is not in the list. Ask an administrator to grant the application $permission **User.Read.All**, or type the archive mailbox id below."))
    $onText = { param($x, $e) $s.ArchiveText = $x.Text }.GetNewClosure()
    $onLook = {
        $text = ([string]$s.ArchiveText).Trim()
        $key = Get-MbtGuiArchiveKey $(if ($s.Shared) { $s.Shared } else { $s.Mailbox })
        $s.ArchiveProblem = ''
        if ($text) {
            $parsed = & $g.Engine.ParseMailboxId $text ([string](Get-MbtGuiProp $s.Token 'TenantId' ''))
            if (-not $parsed.Ok) { $s.ArchiveProblem = [string]$parsed.Problem; Show-MbtGuiPage; return }
            $s.ArchiveIds[$key] = [string]$parsed.Id
        } else { $s.ArchiveIds.Remove($key) }
        Read-MbtGuiLocations
        Show-MbtGuiPage
    }.GetNewClosure()
    foreach ($c in @(New-MbtGuiArchiveIdInput -Text ([string]$s.ArchiveText) -Problem ([string]$s.ArchiveProblem) -Mailbox $s.Mailbox -OnText $onText -OnLook $onLook)) { $out.Add($c) }
    return $out.ToArray()
}

function New-MbtGuiTargetArchiveItem {
    <# What the page of the mailbox that receives a copy says about its archive: being looked up, none, found, or not known (with the box for its id). #>
    param([Parameter(Mandatory)]$Ends)
    $g = $script:Gui; $s = $g.S
    $archive = $Ends.Archive
    switch ($archive.State) {
        'Reading' { return @(New-GuiText 'Looking up whether this mailbox has an archive...' 'Hint') }
        'None' { return @(New-GuiText 'This mailbox has no archive.' 'Muted' -Margin '0,8,0,0') }
        'Known' { if ($archive.Typed) { return @(New-GuiText 'The archive mailbox id you typed is used.' 'Hint') } else { return @() } }
        'Unknown' {
            $out = [Collections.Generic.List[object]]::new()
            $out.Add((New-GuiMessage -Kind warn -Icon warn -Text "**The archive of this mailbox could not be looked up.** If it has an archive, only its Primary mailbox is offered. Ask an administrator to grant the application $(if ($s.AuthMode -eq 'app') { 'the application permission' } else { 'the delegated permission' }) **User.Read.All**, or type the archive mailbox id below."))
            $key = ([string]$Ends.To).Trim().ToLowerInvariant()
            $onText = { param($x, $e) $s.McArchiveText = $x.Text }.GetNewClosure()
            $onLook = {
                $text = ([string]$s.McArchiveText).Trim()
                $s.McArchiveProblem = ''
                if ($text) {
                    $parsed = & $g.Engine.ParseMailboxId $text ([string](Get-MbtGuiProp (Get-MbtGuiEffectiveSignIn -S $s) 'Tenant' ''))
                    if (-not $parsed.Ok) { $s.McArchiveProblem = [string]$parsed.Problem; Show-MbtGuiPage; return }
                    $s.McArchive[$key] = [string]$parsed.Id
                } else { $s.McArchive.Remove($key) }
                $g.McTargetArchive = $null
                Start-MbtGuiTargetArchiveLookup
                Show-MbtGuiPage
            }.GetNewClosure()
            foreach ($c in @(New-MbtGuiArchiveIdInput -Text ([string]$s.McArchiveText) -Problem ([string]$s.McArchiveProblem) -Mailbox $Ends.To -OnText $onText -OnLook $onLook)) { $out.Add($c) }
            return $out.ToArray()
        }
        default { return @() }
    }
}
function New-MbtGuiLocationsCard {
    $g = $script:Gui; $s = $g.S
    $items = @()
    foreach ($l in @($s.Locations | Where-Object { $_.Kind -ne 'AuxArchive' })) {
        $kind = $l.Kind
        $opt = New-GuiOption -Type Check -Title $l.Label -Hint $l.Hint -Checked ([bool]$s.LocationChecked[$kind]) -OnChange { param($x, $e) $s.LocationChecked[$kind] = [bool]$x.IsChecked; Sync-MbtGuiLocationRoots }.GetNewClosure()
        $items += $opt
    }
    $onprem = Get-MbtGuiSourceOnPrem
    if (@($s.Locations).Count) {
        $box = New-GuiOption -Type Check -Title 'Include deleted items (Recoverable Items)' -Margin '0,10,0,0' -Checked ([bool]$s.RecoverableItems) `
            -Hint 'The hidden folder where Exchange keeps deleted mail. It comes first in the tree, under each place above. Off: only the folders you see in Outlook. Your ticks stay when you change this.' `
            -OnChange { param($x, $e) Set-MbtGuiRecoverable ([bool]$x.IsChecked) }
        $g.RecoverableBox = $box
        $items += $box
    }
    if (-not $s.Reading -and -not $onprem) { $items += @(New-MbtGuiArchiveLookupItem) }
    if ($onprem -and -not @($s.Locations | Where-Object { $_.Kind -eq 'Archive' }).Count) { $items += New-GuiText 'This mailbox has no archive (In-Place archive).' 'Muted' -Margin '0,8,0,0' }
    if (-not @($s.Locations).Count) { $items += New-GuiText $(if ($s.Reading) { 'Reading the locations...' } else { 'No location found.' }) 'Hint' }
    else {
        $what = [Collections.Generic.List[object]]::new()
        foreach ($t in @(
                'When you empty **Deleted Items** in Outlook, the messages are not gone at once: Exchange keeps them for a while in a hidden folder (Outlook''s "Recover deleted items" looks there).'
                'The same hidden area holds items purged for good, older versions of items that were changed, and items kept by a hold.'
                'They are exported with their full content and attachments, and saved apart, under a folder named **Recoverable Items**, in the export and in the PST. They are never mixed with your normal folders.'
                'Calendar Logging and SubstrateHolds, which are Microsoft''s own copies, are not shown here.'
                'When you import them later they go into a normal folder named **Restored deleted items**, never back into Recoverable Items.')) {
            $r = New-GuiText ([char]0x2022 + '  ' + ($t -replace '\*\*', '')) 'Body'; $r.FontSize = 13; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $what.Add($r)
        }
        $items += New-GuiMore -Summary 'What are deleted items (Recoverable Items)?' -Content $what.ToArray()
    }
    if (@($s.Locations | Where-Object { $_.PSObject.Properties['Filling'] -and $_.Filling }).Count) {
        $items += New-GuiText 'Some folders of the archive may not be ready yet: Microsoft is still moving them. The tool tries them again later and lists them; nothing is exported as empty.' 'Hint'
    }
    if ($onprem) { return (New-GuiCard -Title 'Where to look' -Info "$(Format-MbtGuiQuantity @($s.Locations | Where-Object { $_.Kind -ne 'AuxArchive' }).Count 'location') found" -Content $items) }
    $pick = New-GuiButton -Text 'Load a locations file...' -Small -Icon open -OnClick {
        $f = Select-MbtGuiFile -Title 'Locations file (Get-MailboxLocation output)' -Filter 'Locations (*.csv;*.json;*.txt)|*.csv;*.json;*.txt|All files (*.*)|*.*'
        if ($f) { $s.LocationsFile = $f; Read-MbtGuiLocations; Show-MbtGuiPage }
    }
    $pick.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $items += New-GuiMore -Summary 'The archive is missing from this list' -Content @((New-GuiText 'Microsoft does not tell us every archive. Ask your administrator to run **Get-MailboxLocation** for this user and save the result, then load it here.' 'Hint'), $pick)
    $items += New-MbtGuiSharedMailboxSection -Use export
    return (New-GuiCard -Title 'Where to look' -Info "$(Format-MbtGuiQuantity @($s.Locations | Where-Object { $_.Kind -ne 'AuxArchive' }).Count 'location') found" -Content $items)
}

#endregion

#region Export: Period ---------------------------------------------------------------------------------------

function ConvertTo-MbtGuiPeriodDay {
    <# The day a date picker holds as yyyy-MM-dd text (the same whatever the language of Windows), '' when it holds none. #>
    param($Date)
    if ($null -eq $Date) { return '' }
    return ([datetime]$Date).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
}

function Update-MbtGuiPeriodState {
    <# A day or the choice changed: the period of the state follows the days, the line under the browser, the problem line and the button of the From page, without building the page again. #>
    $g = $script:Gui; $s = $g.S
    $p = Get-MbtGuiPeriod $s
    if ($g.ContainsKey('PeriodHolder') -and $g.PeriodHolder) { $g.PeriodHolder.Content = $(if ($p.Problem) { New-GuiMessage -Kind bad -Icon x -Text $p.Problem } else { $null }) }
    if ($g.Browsers.ContainsKey('export')) { Update-MbtGuiPeriodRow $g.Browsers['export']; Update-MbtGuiRowsOutsidePeriod $g.Browsers['export'] }
    if ((Get-MbtGuiScreen) -eq 'exFrom') { Update-MbtGuiExportFromFooter }
}

function Update-MbtGuiPeriodRow {
    <# The line "Period: ..." under the selection of the browser of an export, with its buttons: Change (opens the days, Done closes them) and, once a period is chosen, All dates. #>
    param($Browser)
    $g = $script:Gui
    if (-not $g -or -not $g.ContainsKey('S') -or -not $g.S) { return }
    $s = $g.S
    $row = $Browser.C.PeriodRow
    $row.Children.Clear()
    if ($s.Task -notin 'export', 'mailcopy') { $row.Visibility = 'Collapsed'; return }
    $row.Visibility = 'Visible'
    $p = Get-MbtGuiPeriod $s
    $text = if ($p.Problem -and $s.PeriodOpen) { '**Period:** check the days below' } elseif ($p.Problem) { "**Period:** $($p.Problem)" } elseif ($p.Active) { "**Period:** items $($p.Text)" } else { '**Period:** all dates (recommended)' }
    $t = New-GuiText $text 'Body' -NoWrap; $t.FontSize = 13; $t.VerticalAlignment = 'Center'
    $row.Children.Add($t) | Out-Null
    $change = New-GuiButton -Text $(if ($s.PeriodOpen) { 'Done' } else { 'Change' }) -Small -Name 'PeriodChange' -OnClick { Switch-MbtGuiPeriodDetail }
    [Windows.Automation.AutomationProperties]::SetName($change, $(if ($s.PeriodOpen) { 'Close the period' } else { 'Change the period' }))
    $change.Margin = [Windows.Thickness]::new(14, 0, 0, 0)
    $row.Children.Add($change) | Out-Null
    if ($p.Chosen) {
        $all = New-GuiButton -Text 'All dates' -Small -Name 'PeriodAll' -OnClick { Reset-MbtGuiPeriod }
        [Windows.Automation.AutomationProperties]::SetName($all, 'Take all dates')
        $all.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        $row.Children.Add($all) | Out-Null
    }
}

function Update-MbtGuiPeriodDetail {
    <# The two days, the problem line and the hint, under the line of the period, while it is open. #>
    $g = $script:Gui; $s = $g.S
    if (-not $g.Browsers.ContainsKey('export')) { return }
    $detailHost = $g.Browsers['export'].C.PeriodDetail
    $g.PeriodHolder = $null
    if (-not $s.PeriodOpen) { $detailHost.Content = $null; return }
    $first = New-GuiDatePicker -Value ([string]$s.ArrFrom) -Automation 'Period from' -OnChange { param($x, $e) $s.ArrFrom = ConvertTo-MbtGuiPeriodDay $x.SelectedDate; Set-MbtGuiPeriodChoice }
    $last = New-GuiDatePicker -Value ([string]$s.ArrTo) -Automation 'Period to' -OnChange { param($x, $e) $s.ArrTo = ConvertTo-MbtGuiPeriodDay $x.SelectedDate; Set-MbtGuiPeriodChoice }
    $days = [Windows.Controls.Grid]::new()
    foreach ($i in 0, 1, 2) { $col = [Windows.Controls.ColumnDefinition]::new(); $col.Width = $(if ($i -eq 2) { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }); $days.ColumnDefinitions.Add($col) }
    $fromLabel = New-GuiText 'From' 'Small' -NoWrap; $fromLabel.VerticalAlignment = 'Center'; $fromLabel.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    $toLabel = New-GuiText 'To' 'Small' -NoWrap; $toLabel.VerticalAlignment = 'Center'; $toLabel.Margin = [Windows.Thickness]::new(18, 0, 8, 0)
    $left = New-GuiStack @($fromLabel, $first) -Orientation Horizontal
    $right = New-GuiStack @($toLabel, $last) -Orientation Horizontal
    [Windows.Controls.Grid]::SetColumn($right, 1)
    [void]$days.Children.Add($left); [void]$days.Children.Add($right)
    $holder = [Windows.Controls.ContentControl]::new(); $holder.Name = 'PeriodProblem'; $holder.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $g.PeriodHolder = $holder
    $problem = (Get-MbtGuiPeriod $s).Problem
    if ($problem) { $holder.Content = New-GuiMessage -Kind bad -Icon x -Text $problem }
    $hint = New-GuiText '**Received** is the date shown in the list of messages. Items that have no received date (calendar items, contacts, tasks, notes) use the date they arrived in this mailbox; so does a folder that Microsoft does not let us read the received date of (and so does every folder when the sign-in has no Mail.Read permission). The end of the export says which. Both days are included, in your time zone; leave one empty for no limit on that side. Messages outside the period are greyed in the list. Messages you tick one by one are always exported, whatever their date.' 'Hint'
    $detailHost.Content = (New-GuiStack @($days, $holder, $hint))
}

function Set-MbtGuiPeriodChoice {
    <# A day was picked or cleared: a period is chosen as soon as a day is set, and all dates when both are empty. #>
    $s = $script:Gui.S
    $s.Period = $(if ($s.ArrFrom -or $s.ArrTo) { 'between' } else { 'all' })
    Update-MbtGuiPeriodState
}

function Switch-MbtGuiPeriodDetail {
    <# Change opens the days, Done closes them. #>
    $s = $script:Gui.S
    $s.PeriodOpen = -not $s.PeriodOpen
    Update-MbtGuiPeriodDetail
    Update-MbtGuiPeriodState
}

function Reset-MbtGuiPeriod {
    <# All dates: no period, no day. #>
    $s = $script:Gui.S
    $s.Period = 'all'; $s.ArrFrom = ''; $s.ArrTo = ''; $s.PeriodOpen = $false
    Update-MbtGuiPeriodDetail
    Update-MbtGuiPeriodState
}

#endregion

#region Export: From -------------------------------------------------------------------------------------

function Get-MbtGuiExportSelection {
    <# What the export or the copy takes, from the choice above the tree: everything in the places ticked in Where to look, or what is ticked in the tree. Keeps the places for the command line (EvPlaces). #>
    $g = $script:Gui; $s = $g.S
    $browser = Get-MbtGuiBrowser 'export'
    if ((Get-MbtGuiSelectionMode $browser) -eq 'all') {
        $everything = Get-MbtGuiBrowserEverything $browser
        $s.EvPlaces = @($everything.Places | Where-Object { $_.Kind -ne 'AuxArchive' } | ForEach-Object { @{ Kind = [string]$_.Kind; Id = [string]$_.Id } })
        return $everything
    }
    $s.EvPlaces = @()
    return (Get-MbtGuiSelection -Roots @($browser.Roots))
}

function Update-MbtGuiExportFromFooter {
    $g = $script:Gui
    if ((Get-MbtGuiScreen) -ne 'exFrom') { return }
    $sel = Get-MbtGuiExportSelection
    $period = Get-MbtGuiPeriod $g.S
    $problem = $period.Problem
    $empty = Test-MbtGuiSelectionEmpty $sel
    $ready = Get-MbtGuiSourceReady
    Update-MbtGuiPrimary -Enabled ($ready -and -not $empty -and -not $problem) -Footer $(if ($problem -and -not $empty) { $problem } elseif (Get-MbtGuiCopyCloudRequirement) { 'Choose the application in Setup, or an Exchange Server above.' } elseif (-not $ready -and (Get-MbtGuiSourceOnPrem)) { 'Connect to the Exchange Server first.' } else { Format-MbtGuiSelectionFooter $sel $ready -Period $period })
    $g.ExportSelection = $sel
}

function Build-MbtGuiExportFromPage {
    $g = $script:Gui; $s = $g.S
    $browser = Get-MbtGuiBrowser 'export'
    Update-MbtGuiModeRow $browser
    $sel = Get-MbtGuiExportSelection
    $g.ExportSelection = $sel
    $ready = Get-MbtGuiSourceReady
    $onprem = Get-MbtGuiSourceOnPrem
    $requirement = Get-MbtGuiCopyCloudRequirement
    $second = if ($onprem) { New-MbtGuiExchangeSourceCard } elseif ($requirement) { New-GuiCard -Title 'Sign in' -Content @((New-GuiMessage -Kind warn -Icon shield -Text $requirement)) } else { New-MbtGuiSignInCard 'export' }
    $left = New-GuiStack @((New-MbtGuiSourceKindCard), $second)
    if ($s.Task -eq 'mailcopy') { $left.Children.Add((New-GuiMessage -Kind info -Icon send -Text '**Copy to another mailbox.** Choose Everything, or tick what to copy: in the Primary mailbox, in the Archive, or in both. This mailbox is only read. The next page asks which mailbox receives the copy and where each part goes.')) | Out-Null }
    if ($ready) { $left.Children.Add((New-MbtGuiLocationsCard)) | Out-Null; $left.Children.Add((New-MbtGuiSelectionCard $sel -Period (Get-MbtGuiPeriod $s))) | Out-Null }
    else { $left.Children.Add((New-MbtGuiSelectionCard $sel)) | Out-Null }
    if ($ready) {
        $right = [Windows.Controls.Grid]::new()
        Place-MbtGuiBrowser $browser $right
        Update-MbtGuiPeriodRow $browser
        Update-MbtGuiPeriodDetail
    } else {
        $ico = New-GuiIcon mail 22 'MbtBrandText'; $ico.HorizontalAlignment = 'Center'
        $t1 = New-GuiText $(if ($onprem) { 'Connect to the Exchange Server to look inside the mailbox.' } elseif ($requirement) { 'Choose the application in Setup, or read from an Exchange Server.' } else { 'Sign in to look inside the mailbox.' }) 'Muted'; $t1.TextAlignment = 'Center'; $t1.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
        $t2 = New-GuiText $(if ($onprem) { 'Nothing is read before you connect.' } else { 'Nothing is read before you sign in.' }) 'Hint'; $t2.TextAlignment = 'Center'
        $body = New-GuiStack @($ico, $t1, $t2); $body.Margin = [Windows.Thickness]::new(10, 60, 10, 60)
        $right = New-GuiCard -Title 'Browse' -Content @($body)
    }
    $g.OnSelectionChanged = { Update-MbtGuiExportFromFooter }
    $periodProblem = (Get-MbtGuiPeriod $s).Problem
    $copy = ($s.Task -eq 'mailcopy')
    $problem = $periodProblem
    $empty = Test-MbtGuiSelectionEmpty $sel
    Set-MbtGuiActions -Footer $(if ($problem -and -not $empty) { $problem } elseif ($requirement) { 'Choose the application in Setup, or an Exchange Server above.' } elseif (-not $ready -and $onprem) { 'Connect to the Exchange Server first.' } else { Format-MbtGuiSelectionFooter $sel $ready -Period (Get-MbtGuiPeriod $s) }) -Label $(if ($copy) { 'Continue to the mailbox that receives' } else { 'Continue to destination' }) -Enabled ($ready -and -not $empty -and -not $problem) -OnClick { Move-MbtGuiStep 1 }
    return (New-GuiFillPage -Columns (New-GuiTwoColumns -Left $left -Right $right -Fill))
}

#endregion

#region Export: To -----------------------------------------------------------------------------------------

function Get-MbtGuiDiskNeed {
    param($Selection, [hashtable]$S)
    $size = [double]$Selection.Bytes
    # EML files: the working store stays, and a .eml is base64 inside (a third larger)
    $need = if ($S.Dest -eq 'store') { $size } elseif ($S.Dest -eq 'eml') { $size * 2.5 } elseif ($S.KeepStore) { $size * 2 } else { $size * 1.1 }
    return [pscustomobject]@{ Size = $size; Need = $need; Unknown = ($Selection.UnknownSize -gt 0) }
}

function Test-MbtGuiExportDestination {
    <# Returns the problem in plain words, or $null. #>
    param([hashtable]$S)
    if ([string]::IsNullOrWhiteSpace($S.OutFolder)) { return 'Choose a folder on this computer.' }
    if ($S.Dest -eq 'pst') {
        $bad = Test-MbtGuiPstName $S.OutName
        if ($bad) { return $bad }
        $full = [IO.Path]::Combine($S.OutFolder, $S.OutName)
        if (Test-Path -LiteralPath $full) { return 'This file already exists. The tool never overwrites a file. Choose another name.' }
    }
    return $null
}

function Build-MbtGuiExportToPage {
    $g = $script:Gui; $s = $g.S
    if (-not $s.OutName) { $stem = ((Get-MbtGuiSourceMailbox) -split '@')[0] -replace '[^\w\.\-]', '-'; $s.OutName = "$stem.pst" }
    $emlOn = Get-MbtGuiCapability 'EmlExport'
    $options = @(
        (New-GuiOption -Type Radio -Group dest -Title 'PST files' -Hint 'Open them in Outlook. Big mailboxes are split into several files.' -Checked ($s.Dest -eq 'pst') -OnChange { $s.Dest = 'pst'; Show-MbtGuiPage })
        (New-GuiOption -Type Radio -Group dest -Title 'Export store only' -Hint 'Our own format: checked, resumable, quick to import into a mailbox later.' -Checked ($s.Dest -eq 'store') -OnChange { $s.Dest = 'store'; Show-MbtGuiPage })
        (New-GuiOption -Type Radio -Group dest -Title $(if ($emlOn) { 'EML files' } else { 'EML files (coming in this version)' }) -Hint 'One .eml file per message, in the real folder tree.' -Checked ($s.Dest -eq 'eml') -Disabled:(-not $emlOn) -OnChange { $s.Dest = 'eml'; Show-MbtGuiPage }))
    $problem = Test-MbtGuiExportDestination $s
    $content = [Collections.Generic.List[object]]::new()
    foreach ($o in $options) { $content.Add($o) }
    $content.Add((New-GuiText 'Folder on this computer' 'Label'))
    $content.Add((New-MbtGuiBrowseFolderRow -Value $s.OutFolder -Kind Folder -Title 'Folder for the export' -Automation 'Folder' -OnChange { param($v) $s.OutFolder = $v; Refresh-MbtGuiExportTo }))
    if ($s.Dest -eq 'pst') {
        $content.Add((New-GuiText 'File name' 'Label'))
        $name = New-GuiTextBox -Text $s.OutName -Automation 'File name' -OnChange { param($x, $e) $s.OutName = $x.Text; Refresh-MbtGuiExportTo }
        $content.Add($name)
        $stem = [IO.Path]::GetFileNameWithoutExtension($s.OutName)
        $content.Add((New-GuiText "Parts are named $stem.pst, $stem-002.pst, ... Names such as AUX, CON or NUL are refused (Windows reserves them)." 'Hint'))
        $split = [Windows.Controls.ComboBox]::new(); $split.HorizontalAlignment = 'Stretch'
        foreach ($t in '50 GB (Outlook''s default limit)', '20 GB', '10 GB', '5 GB') { [void]$split.Items.Add($t) }
        $split.SelectedIndex = switch ([int]$s.SplitGB) { 50 { 0 } 20 { 1 } 10 { 2 } 5 { 3 } default { 0 } }
        Add-MbtGuiHandler $split 'SelectionChanged' { param($sender, $e) $s.SplitGB = @(50, 20, 10, 5)[$sender.SelectedIndex]; $s.Changed['SplitGB'] = $true }
        $more = New-GuiMore -Summary 'More options' -Content @(
            (New-GuiText 'Largest PST file' 'Label'), $split,
            (New-GuiText 'A message is never cut in two. A file may be a little larger than the limit if one message does not fit. This choice applies to this run only.' 'Hint'),
            (New-GuiOption -Type Check -Title 'Keep the working store' -Hint 'Recommended. You can write the PST again, or import into a mailbox, without downloading again. Uses more disk space.' -Checked $s.KeepStore -OnChange { param($x, $e) $s.KeepStore = [bool]$x.IsChecked; Refresh-MbtGuiExportTo }),
            (New-GuiOption -Type Check -Title 'Check every PST file when it is written' -Hint 'Recommended.' -Checked $s.CheckEach -OnChange { param($x, $e) $s.CheckEach = [bool]$x.IsChecked }))
        $content.Add($more)
    }
    $holder = [Windows.Controls.ContentControl]::new(); $holder.Name = 'ProblemHolder'
    $content.Add($holder)
    $g.ExportToHolder = $holder
    $left = New-GuiCard -Title 'Save as' -Content $content
    $diskHolder = [Windows.Controls.ContentControl]::new()
    $g.ExportDiskHolder = $diskHolder
    $good = New-GuiCard -Title 'Good to know' -Content @((New-GuiText 'Exporting is read only: the mailbox is not changed. If the PC sleeps or the window closes, nothing is lost: **Continue** does only what is left.' 'Body'))
    Refresh-MbtGuiExportTo
    Set-MbtGuiActions -Footer 'Choose where to save it. You can still change everything on the next page.' -Label 'Continue to Verify' -Enabled (-not $problem -and -not $g.ExportDiskBad) -OnClick { Move-MbtGuiStep 1 }
    Refresh-MbtGuiExportTo
    return (New-GuiTwoColumns -Left (New-GuiStack @($left)) -Right (New-GuiStack @($diskHolder, $good)))
}

function Refresh-MbtGuiExportTo {
    <# The problem line, the disk card and the primary button, without building the page again. #>
    $g = $script:Gui; $s = $g.S
    if (-not $g.ContainsKey('ExportToHolder') -or -not $g.ExportToHolder) { return }
    $problem = Test-MbtGuiExportDestination $s
    $g.ExportToHolder.Content = $(if ($problem -and ($s.OutName -or $s.Dest -ne 'pst')) { New-GuiMessage -Kind bad -Icon x -Text $problem } else { $null })
    $need = Get-MbtGuiDiskNeed $g.ExportSelection $s
    $free = $null
    try { $free = [double](& $g.Engine.FreeSpace $s.OutFolder) } catch { $free = $null }
    $enough = ($null -eq $free) -or ($need.Need -le $free)
    $g.ExportDiskBad = -not $enough
    $drive = if ($s.OutFolder -match '^([A-Za-z]:)') { $Matches[1].ToUpperInvariant() } else { 'the disk' }
    $needText = if ($need.Size -le 0 -and $need.Unknown) { 'unknown' } else { "$(if ((Get-MbtGuiPeriod $s).Active) { 'up to ' })about **$(Format-MbtGuiBytes $need.Need)**" + $(if ($s.Dest -eq 'pst' -and $s.KeepStore) { ' (store + PST)' } else { '' }) }
    $facts = New-GuiFacts @(@('Selection', $(if ($need.Size -le 0 -and $need.Unknown) { 'unknown' } else { Format-MbtGuiBytes $need.Size })), @('Needed on disk', (New-GuiText $needText 'Body')), @("Free on $drive", $(if ($null -ne $free) { Format-MbtGuiBytes $free } else { 'unknown' })))
    $facts.Margin = [Windows.Thickness]::new(0)
    $msg = if ($enough) { New-GuiMessage -Kind ok -Icon check -Text 'There is enough disk space.' } else { New-GuiMessage -Kind bad -Icon x -Text "**Not enough disk space on $drive.** Free about $(Format-MbtGuiBytes ($need.Need - $free)) or choose another folder." }
    $g.ExportDiskHolder.Content = New-GuiCard -Title 'Disk space' -Content @($facts, $msg, (New-GuiText 'If the disk fills up, the run stops by itself and can be continued once you free some space.' 'Hint'))
    if ((Get-MbtGuiScreen) -eq 'exTo') { $g.C.Primary.IsEnabled = (-not $problem) -and $enough }
}

#endregion

#region Plan (shared pieces) -------------------------------------------------------------------------------------

function Get-MbtGuiNodePath {
    param([MailboxTransferGui.FolderNode]$Node)
    $names = [Collections.Generic.List[string]]::new()
    $n = $Node
    while ($n) {
        $label = if ($n.IsRoot) { switch ($n.Kind) { 'primary' { $(if ($script:Gui.S.Shared) { "Shared mailbox $($script:Gui.S.Shared)" } else { 'Primary' }) } 'archive' { 'Archive' } 'aux' { $n.Name } default { $n.Name } } } else { $n.Name }
        $names.Insert(0, $label); $n = $n.Parent
    }
    return ($names -join ' / ')
}

function Test-MbtGuiSelectionHasDeletedItems {
    <# Is something below the folder Recoverable Items ticked? (The plan page says where those items are saved and where an import puts them.) Everything has them when the box "Include deleted items" is ticked. #>
    param($Selection)
    if ($Selection.PSObject.Properties['Everything'] -and $Selection.Everything) { return [bool]$script:Gui.S.RecoverableItems }
    return [bool]@($Selection.Entries | Where-Object { (Get-MbtGuiNodePath $_.Node) -match ' / Recoverable Items( / |$)' }).Count
}

function Get-MbtGuiPlanSelection {
    <# The selection as the plan page shows it: once the service has counted the plan and every size is known, that size replaces the unknown ones of the browse view. #>
    $g = $script:Gui; $s = $g.S; $sel = $g.ExportSelection
    $t = $s.PlanTotals
    # Everything: once the service has counted the plan, its numbers replace the ones of the folders opened so far
    if ($sel.PSObject.Properties['Everything'] -and $sel.Everything -and $s.PlanState -eq 'ok' -and $t) {
        return [pscustomobject]@{ Everything = $true; Entries = @(); Places = $sel.Places; Items = [long]$t.Items; Bytes = [long]$t.Bytes; Folders = [int]$t.Folders; UnknownSize = [int]$t.UnknownSize; SubtreeUnread = $false }
    }
    if ($s.PlanState -ne 'ok' -or -not $t -or $sel.UnknownSize -le 0 -or $t.UnknownSize -gt 0) { return $sel }
    return [pscustomobject]@{ Entries = $sel.Entries; Items = $sel.Items; Bytes = [long]$t.Bytes; Folders = $sel.Folders; UnknownSize = 0; SubtreeUnread = $sel.SubtreeUnread }
}

function Get-MbtGuiCountedSizes {
    <# The size the service counted for each folder of the plan (by the path of the folder in its mailbox); a folder counted twice under one path, or counted without a complete size, is left out. #>
    $g = $script:Gui
    $sizes = @{}
    if ($g.S.Task -notin 'export', 'mailcopy' -or $g.S.PlanState -ne 'ok' -or -not $g.ContainsKey('PlanRun') -or -not $g.PlanRun) { return $sizes }
    $planned = @($g.PlanRun.Objects | Where-Object { $_.Step -eq 'plan' -and $_.State -ne 'refused' -and $_.Key -ne '(folders)' })
    foreach ($group in ($planned | Group-Object { $_.Key })) {
        if (@($group.Group).Count -eq 1 -and $group.Group[0].Bytes -ge 0) { $sizes[$group.Name] = [long]$group.Group[0].Bytes }
    }
    return $sizes
}

function Get-MbtGuiNodeMailboxPath {
    <# The path of a folder in its mailbox ("Inbox/Projects"), as the engine names it. #>
    param([MailboxTransferGui.FolderNode]$Node)
    $names = [Collections.Generic.List[string]]::new()
    $n = $Node
    while ($n -and -not $n.IsRoot) { $names.Insert(0, $n.Name); $n = $n.Parent }
    return ($names -join '/')
}

function New-MbtGuiEverythingTable {
    <# The plan table of Everything: one row for each place, with what the service counted for it, else what the folders opened so far give. #>
    param($Selection)
    $g = $script:Gui; $s = $g.S
    $planned = @()
    if ($s.PlanState -eq 'ok' -and $g.ContainsKey('PlanRun') -and $g.PlanRun) { $planned = @($g.PlanRun.Objects | Where-Object { $_.Step -eq 'plan' -and $_.State -ne 'refused' -and $_.Key -ne '(folders)' }) }
    $browser = Get-MbtGuiBrowser 'export'
    $rows = @(foreach ($place in @($Selection.Places)) {
        $mine = @($planned | Where-Object { ([string]$_.Key).StartsWith("$($place.Kind)/", [StringComparison]::OrdinalIgnoreCase) })
        $items = 0L; $bytes = 0L; $unknown = $false
        if ($mine.Count) { foreach ($o in $mine) { if ($o.Total -gt 0) { $items += $o.Total }; if ($o.Bytes -ge 0) { $bytes += $o.Bytes } elseif ($o.Total -ne 0) { $unknown = $true } } }
        else {
            $root = @($browser.Roots | Where-Object { [string]$_.Id -eq [string]$place.Id })[0]
            if ($root) { foreach ($d in $root.Descendants()) { if ($d.IsRoot -or $d.Count -le 0) { continue }; $items += $d.Count; if ($d.SizeBytes -lt 0) { $unknown = $true } else { $bytes += $d.SizeBytes } } }
        }
        $label = switch ([string]$place.Kind) { 'Primary' { $(if ($s.Shared) { "Shared mailbox $($s.Shared)" } else { 'Primary mailbox' }) } 'Archive' { 'Archive' } default { [string]$place.Label } }
        $cell = [Windows.Controls.StackPanel]::new()
        $cell.Children.Add((New-GuiText $label 'Body')) | Out-Null
        $sm = New-GuiText $(if ($mine.Count) { 'everything in it, as the service counted it' } else { 'everything in it; the check counts it all' }) 'Small'; $sm.Margin = [Windows.Thickness]::new(0); $cell.Children.Add($sm) | Out-Null
        , @($cell, $(if ($items -gt 0) { Format-MbtGuiCount $items } else { 'counted by the check' }), $(if ($unknown -and $bytes -le 0) { 'size unknown' } elseif ($unknown) { (Format-MbtGuiBytes $bytes) + ' + unknown' } elseif ($bytes -gt 0) { Format-MbtGuiBytes $bytes } else { '' }))
    })
    $parts = @()
    if (@($rows).Count) { $parts += New-GuiTable -Headers @('Where', 'Items', 'Size') -Rows @($rows) -Widths @('*', '120', '110') -Right @(1, 2) } else { $parts += New-GuiText 'No place is ticked in Where to look.' 'Muted' }
    $parts += New-GuiText $(if ($s.RecoverableItems) { 'Everything: the whole tree of each place, with the deleted items (Recoverable Items), as you ticked in Where to look.' } else { 'Everything: the whole tree of each place, without the deleted items (Recoverable Items), as chosen in Where to look.' }) 'Hint'
    $period = Get-MbtGuiPeriod $s
    if ($period.Active) { $parts += New-GuiText "**Period: items $($period.Text).** The numbers above are the totals of the folders, the most the export can take. The period is applied to the received date while the items are listed." 'Hint' }
    return (New-GuiStack $parts)
}

function New-MbtGuiPlanTable {
    param($Selection)
    if ($Selection.PSObject.Properties['Everything'] -and $Selection.Everything) { return (New-MbtGuiEverythingTable $Selection) }
    $counted = Get-MbtGuiCountedSizes
    $period = Get-MbtGuiPeriod $script:Gui.S
    $anyUnknown = $false
    $rows = @(foreach ($e in $Selection.Entries) {
        $n = $e.Node; $root = Get-MbtGuiRootNode $n
        $note = switch ($e.Kind) {
            'tree' { $below = @($n.Descendants() | Where-Object { $_ -ne $n -and $_.Count -gt 0 }).Count; $(if ($below) { "and $(Format-MbtGuiQuantity $below 'folder') below it" } else { '' }) }
            'own' { 'this folder only' }
            default { "$(Format-MbtGuiQuantity $n.Picks.Count 'message') ticked" }
        }
        if ($root.HeadersOnly) { $note = ($note + $(if ($note) { "`n" } else { '' }) + 'may be "not ready"; tried again later') }
        $bytes = 0L; $unknown = $false
        switch ($e.Kind) {
            'tree' { foreach ($d in $n.Descendants()) { if ($d.Count -gt 0) { if ($d.SizeBytes -lt 0) { $unknown = $true } else { $bytes += $d.SizeBytes } } } }
            'own' { if ($n.SizeBytes -lt 0) { $unknown = $true } else { $bytes = $n.SizeBytes } }
            default { foreach ($v in $n.Picks.Values) { $bytes += $v } }
        }
        if ($unknown -and $e.Kind -in 'tree', 'own') {
            $key = Get-MbtGuiNodeMailboxPath $n
            if ($counted.ContainsKey($key)) { $bytes = $counted[$key]; $unknown = $false }
        }
        if ($unknown) { $anyUnknown = $true }
        $cell = [Windows.Controls.StackPanel]::new()
        $cell.Children.Add((New-GuiText (Get-MbtGuiNodePath $n) 'Body')) | Out-Null
        if ($note) { $sm = New-GuiText $note 'Small'; $sm.Margin = [Windows.Thickness]::new(0); $cell.Children.Add($sm) | Out-Null }
        , @($cell, $(if ($period.Active -and $e.Kind -in 'tree', 'own') { 'at most ' + (Format-MbtGuiCount $e.Items) } else { Format-MbtGuiCount $e.Items }), $(if ($unknown -and $bytes -le 0) { 'size unknown' } elseif ($unknown) { (Format-MbtGuiBytes $bytes) + ' + unknown' } else { Format-MbtGuiBytes $bytes }))
    })
    $tbl = New-GuiTable -Headers @('Where', 'Items', 'Size') -Rows @($rows) -Widths @('*', $(if ($period.Active) { '120' } else { '90' }), '110') -Right @(1, 2)
    if (-not @($rows).Count) { $tbl = New-GuiText 'Nothing ticked.' 'Muted' }
    $parts = @($tbl, (New-GuiText 'Every folder is checked against the export service just before the start. A folder that cannot be matched stops the plan; nothing is guessed.' 'Hint'))
    if ($period.Active) { $parts += New-GuiText "**Period: items $($period.Text).** The numbers above are the totals of the folders, the most the export can take. The period is applied to the received date while the items are listed: the end of the export gives the exact numbers (kept, outside the period) and says if a folder or an item used the arrival date instead. Messages ticked one by one are always exported." 'Hint' }
    if ($anyUnknown) { $parts += New-GuiText 'Microsoft does not give the size of calendar, contact and task folders in advance. The check reads the items of a small one to find it; the size of a larger one is known once the export runs.' 'Hint' }
    return (New-GuiStack $parts)
}

function New-MbtGuiSleepInfo {
    $items = @(
        '**The PC goes to sleep:** the job pauses and goes on when the PC wakes up. The console says how long it was asleep and re-computes the time left.'
        '**You close the window:** the console asks. *Stop and keep progress* finishes the items in flight, then stops. Reopen the console and press **Continue**.'
        '**The PC restarts or loses power:** nothing is lost. Items that were being sent are checked first when you continue.'
        '**The internet drops:** the tool waits and tries again by itself.')
    $stack = [Windows.Controls.StackPanel]::new()
    foreach ($t in $items) { $row = New-GuiText ([char]0x2022 + '  ' + ($t -replace '\*', '')) 'Body'; $row.FontSize = 13; $row.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $stack.Children.Add($row) | Out-Null }
    return (New-GuiMore -Summary 'What if this PC sleeps, or I close the window?' -Content @($stack))
}

function New-MbtGuiSettingsSection {
    <# Expert mode: the run settings, for this run only, never written to the configuration file. #>
    param([string[]]$Include = @('conc'))
    $g = $script:Gui; $s = $g.S
    $rows = [Collections.Generic.List[object]]::new()
    $rows.Add((New-GuiText '**What you change here applies to this run only and is never saved.** The defaults come from the configuration file; they suit almost every job.' 'Hint'))
    $label = { param($text, $key) $st = $s; $p = [Windows.Controls.StackPanel]::new(); $p.Orientation = 'Horizontal'; $p.Children.Add((New-GuiText $text 'Label')) | Out-Null; if ($s.Changed.ContainsKey($key)) { $pill = New-GuiPill 'modified' 'warn' -Light; $pill.Margin = [Windows.Thickness]::new(8, 6, 8, 0); $p.Children.Add($pill) | Out-Null; $p.Children.Add((New-GuiLink 'Reset' { $st.Changed.Remove($key); $defaults = @{ Conc = 4; Retry = 2; Tries = 3; Reconcile = 5; Awake = $false }; if ($defaults.ContainsKey($key)) { $st[$key] = $defaults[$key] }; $st.PlanState = 'idle'; Show-MbtGuiPage }.GetNewClosure())) | Out-Null }; $p }
    if ('conc' -in $Include) {
        $rows.Add((& $label 'Requests in parallel' 'Conc'))
        $cb = [Windows.Controls.ComboBox]::new(); $cb.HorizontalAlignment = 'Stretch'
        foreach ($t in '4 (default, the Microsoft limit)', '2', '1') { [void]$cb.Items.Add($t) }
        $cb.SelectedIndex = switch ([int]$s.Conc) { 4 { 0 } 2 { 1 } 1 { 2 } default { 0 } }
        Add-MbtGuiHandler $cb 'SelectionChanged' { param($sender, $e) $new = @(4, 2, 1)[$sender.SelectedIndex]; if ($new -ne $s.Conc) { $s.Conc = $new; $s.Changed['Conc'] = $true; Show-MbtGuiPage } }
        $rows.Add($cb); $rows.Add((New-GuiText 'The tool lowers this by itself when Microsoft slows it down.' 'Hint'))
    }
    if ('retry' -in $Include) {
        $rows.Add((& $label 'Wait before a failed item is tried again (seconds)' 'Retry'))
        $tb = New-GuiTextBox -Text ([string]$s.Retry) -Automation 'Seconds before a retry' -OnChange { param($x, $e) $v = 0; if ([int]::TryParse($x.Text, [ref]$v) -and $v -ge 1 -and $v -le 60 -and $v -ne $s.Retry) { $s.Retry = $v; $s.Changed['Retry'] = $true } }.GetNewClosure()
        $rows.Add($tb); $rows.Add((New-GuiText 'It doubles each time, up to 60 seconds. Microsoft''s own waiting requests are always obeyed.' 'Hint'))
    }
    if ('reconcile' -in $Include) {
        $rows.Add((& $label 'Wait before checking an uncertain item (minutes)' 'Reconcile'))
        $tb = New-GuiTextBox -Text ([string]$s.Reconcile) -Automation 'Minutes before a check' -OnChange { param($x, $e) $v = 0; if ([int]::TryParse($x.Text, [ref]$v) -and $v -ge 1 -and $v -le 60 -and $v -ne $s.Reconcile) { $s.Reconcile = $v; $s.Changed['Reconcile'] = $true } }.GetNewClosure()
        $rows.Add($tb); $rows.Add((New-GuiText 'Microsoft may still be creating the item. Default 5.' 'Hint'))
    }
    if ('tries' -in $Include) {
        $rows.Add((& $label 'Tries per item' 'Tries'))
        $tb = New-GuiTextBox -Text ([string]$s.Tries) -Automation 'Tries per item' -OnChange { param($x, $e) $v = 0; if ([int]::TryParse($x.Text, [ref]$v) -and $v -ge 1 -and $v -le 20 -and $v -ne $s.Tries) { $s.Tries = $v; $s.Changed['Tries'] = $true } }.GetNewClosure()
        $rows.Add($tb); $rows.Add((New-GuiText 'How many times an item is tried before it is marked failed. Default 3.' 'Hint'))
    }
    if ('awake' -in $Include) {
        $rows.Add((& $label 'While the job runs' 'Awake'))
        $rows.Add((New-GuiOption -Type Check -Title 'Keep this PC awake while it runs' -Hint 'Windows follows your company''s power settings unless you tick this. If the PC sleeps, the job stops and Continue does what is left.' -Checked ([bool]$s.Awake) -Margin '0' -OnChange { param($x, $e) $on = [bool]$x.IsChecked; if ($on -ne [bool]$s.Awake) { $s.Awake = $on; if ($on) { $s.Changed['Awake'] = $true } else { $s.Changed.Remove('Awake') }; Show-MbtGuiPage } }.GetNewClosure()))
    }
    $modified = @($s.Changed.Keys | Where-Object { $_ -in 'Conc', 'Retry', 'Tries', 'Reconcile', 'Awake' })
    return (New-GuiMore -Summary $(if ($modified.Count) { 'Expert mode (modified for this run)' } else { 'Expert mode' }) -Content $rows.ToArray() -Open:($modified.Count -gt 0))
}

function New-MbtGuiSettingsCard {
    <# The Expert mode fold at the bottom of a Verify page; nothing for a task that has no run settings. #>
    param([string[]]$Include)
    if (-not @($Include).Count) { return $null }
    return (New-GuiCard -Content @((New-MbtGuiSettingsSection -Include $Include)))
}

#endregion

#region The same from the command line --------------------------------------------------------------------------

function Get-MbtGuiCommandLine {
    <#
        The command line(s) of the task as an operator would type them (ConvertTo-MbtGuiCommandLine): the parameters that are a choice, no plumbing of the
        console, no value that is the default. With -Job: the job that ran; without: the one the Start button would begin.
    #>
    param([Parameter(Mandatory)][ValidateSet('export', 'import', 'repair', 'copy', 'mailcopy', 'many')][string]$Task, $Job)
    $s = $script:Gui.S
    if ($Task -eq 'many') {
        # the Exchange Server of a list is opened by the Windows account of the console, whatever was chosen for another task
        $own = $s.Clone(); $own.SrcAccount = 'windows'
        return (ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiManyCommand -S $own -Job $(if ($Job) { $Job } else { New-MbtGuiManyJob -Name $s.MnName })) -S $own)
    }
    $stub = if ($Job) { $Job } else { New-MbtGuiPreviewJob -Task $Task }
    try { $commands = @(Get-MbtGuiCommand -Task $Task -S $s -Job $stub) } catch { return '' }
    return (ConvertTo-MbtGuiCommandLine -Command $commands -S $s)
}

function New-MbtGuiCommandLineCard {
    <# "The same from the command line": the exact line, read only, with Copy. #>
    param([Parameter(Mandatory)][string]$Task, $Job)
    $text = Get-MbtGuiCommandLine -Task $Task -Job $Job
    $box = [Windows.Controls.TextBox]::new()
    $box.Text = $text; $box.IsReadOnly = $true; $box.TextWrapping = 'Wrap'; $box.FontFamily = [Windows.Media.FontFamily]::new('Cascadia Mono, Consolas'); $box.FontSize = 12
    $box.Padding = [Windows.Thickness]::new(8, 6, 8, 6); $box.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    [Windows.Automation.AutomationProperties]::SetName($box, 'The same from the command line')
    $state = @{ Text = $text }
    $copy = New-GuiButton -Text 'Copy' -Small -Icon clip -OnClick { param($b, $e) if ($state.Text -and (Set-MbtGuiClipboard $state.Text)) { $b.Content = 'Copied' } }.GetNewClosure()
    $copy.Margin = [Windows.Thickness]::new(0)
    $hint = $(if ($Task -in 'export', 'copy', 'mailcopy' -or ($Task -eq 'import' -and $script:Gui.S.ImSrc -ne 'store')) { 'Run it in PowerShell 7 from the tool folder. The files it names are saved when the job starts.' } else { 'Run it in PowerShell 7 from the tool folder.' })
    return (New-GuiCard -Title 'The same from the command line' -Info $hint -Right $copy -Content @($box))
}

function New-MbtGuiVerifyBottom {
    <# Under the two columns of a Verify page: the command line and the Expert mode fold. #>
    param([Parameter(Mandatory)]$Columns, [Parameter(Mandatory)][string]$Task, [string[]]$Include)
    return (New-GuiStack @($Columns, (New-MbtGuiCommandLineCard -Task $Task), (New-MbtGuiSettingsCard -Include $Include)))
}

function New-MbtGuiDiskCheckRow {
    $g = $script:Gui; $s = $g.S
    $need = Get-MbtGuiDiskNeed (Get-MbtGuiPlanSelection) $s
    $free = $null; try { $free = [double](& $g.Engine.FreeSpace $s.OutFolder) } catch { $free = $null }
    $drive = if ($s.OutFolder -match '^([A-Za-z]:)') { $Matches[1].ToUpperInvariant() } else { 'the disk' }
    $enough = ($null -eq $free) -or ($need.Need -le $free)
    $detail = if ($need.Size -le 0 -and $need.Unknown) { "$(if ($null -ne $free) { Format-MbtGuiBytes $free } else { 'unknown' }) free on $drive" } else { "about $(Format-MbtGuiBytes $need.Need) needed, $(if ($null -ne $free) { Format-MbtGuiBytes $free } else { 'unknown' }) free on $drive" }
    return (New-MbtGuiCheckRow -State $(if ($enough) { 'ok' } else { 'bad' }) -Text $(if ($enough) { 'Enough disk space' } else { 'Not enough disk space' }) -Detail $detail)
}

function New-MbtGuiSignInCheckRow {
    <# The line of the source on Verify: the Exchange Server that is read (checked with the plan), or the sign-in to Microsoft 365. #>
    if (Get-MbtGuiSourceOnPrem) { return (New-MbtGuiExchangeSourceCheckRow) }
    return (New-MbtGuiCloudSignInCheckRow)
}

function New-MbtGuiCloudSignInCheckRow {
    $s = $script:Gui.S
    if ($s.Signed) { return (New-MbtGuiCheckRow -State ok -Text 'Sign-in is valid' -Detail $(if ($s.AuthMode -eq 'app') { "the application, $(if ($s.Task -eq 'many') { 'tried on' } else { 'working on' }) $($s.Account)" } else { "$($s.Account), delegated" })) }
    return (New-MbtGuiCheckRow -State bad -Text 'Not signed in' -Detail 'go back to From and sign in')
}

#endregion

#region Export: Plan -----------------------------------------------------------------------------------------

function New-MbtGuiExportPlanWhat {
    <# The card "What will be done": the steps, where it is saved, the size and the time, from the selection as the plan page shows it. #>
    $g = $script:Gui; $s = $g.S
    $sel = Get-MbtGuiPlanSelection
    $pst = $s.Dest -eq 'pst'
    $period = Get-MbtGuiPeriod $s
    $everything = [bool]($sel.PSObject.Properties['Everything'] -and $sel.Everything)
    $chosen = if ($everything) { 'everything in the places you ticked' } else { 'the items you chose' }
    $steps = @($(if ($period.Active) { "Read the folder tree and list $chosen, keeping the items $($period.Text)." } else { "Read the folder tree and list $chosen." }), 'Download them into the export store, checking each one.')
    if ($pst) { $steps += "Write the PST files ($($s.SplitGB) GB at most each) with the real folder tree."; $steps += 'Check every PST file.' }
    elseif ($s.Dest -eq 'eml') { $steps += 'Write one .eml file per message, in the real folder tree.' }
    else { $steps += 'Check the store.' }
    $ol = [Windows.Controls.StackPanel]::new(); $i = 1
    foreach ($t in $steps) { $r = New-GuiText ("$i.  $t") 'Body'; $r.Margin = [Windows.Thickness]::new(0, 0, 0, 4); $ol.Children.Add($r) | Out-Null; $i++ }
    $eta = Get-MbtGuiPlanEta -Task export -Bytes $sel.Bytes
    $etaText = if ($sel.Bytes -le 0 -and $sel.UnknownSize) { 'cannot be estimated yet: Microsoft does not give the size of calendar, contact and task folders in advance. It shows once the export runs.' } elseif ($sel.UnknownSize) { "**$($eta.Text)** for the folders whose size is known; the others add to it" } else { "**$($eta.Text)** (Microsoft may slow it; we refine as it runs)" }
    $shared = @(); if ($s.Shared) { $shared = @(, @('Mailbox', "$($s.Shared) (shared, opened as $($s.Mailbox))")) }
    if (Get-MbtGuiSourceOnPrem) { $shared = @(, @('Mailbox', "$(Get-MbtGuiSourceTitle) $([char]0x00B7) only read")) }
    $periodFact = @(); if ($period.Active) { $periodFact = @(, @('Period', "items $($period.Text) $([char]0x00B7) the exact numbers come when the items are listed")) }
    $facts = New-GuiFacts ($shared + $periodFact + @(@('Saved to', "$($s.OutFolder) ($(if ($pst) { 'PST files + working store' } elseif ($s.Dest -eq 'eml') { 'EML files + working store' } else { 'export store' }))"),
        @('Size', "$(if ($sel.PSObject.Properties['Everything'] -and $sel.Everything) { 'Everything: ' })$(Format-MbtGuiSelectionItems $sel -WithNoun -AtMost:($period.Active)) $([char]0x00B7) $(if ($period.Active) { 'at most ' })$(Format-MbtGuiSelectionSize $sel)"), @('Time', (New-GuiText $(if ($period.Active) { $etaText.TrimEnd('.', ' ') + '. It can be shorter: only the items of the period are downloaded.' } else { $etaText }) 'Body'))))
    return (New-GuiCard -Title 'What will be done' -Content @($ol, $facts))
}

function Update-MbtGuiExportPlanSizes {
    <# The service has counted the plan: the parts of the plan page that show a size are drawn again with it (the rest of the page, and what was typed in it, stays). #>
    $g = $script:Gui
    if ((Get-MbtGuiScreen) -ne 'exPlan') { return }
    if ($g.ContainsKey('PlanWhatHolder') -and $g.PlanWhatHolder) { $g.PlanWhatHolder.Content = New-MbtGuiExportPlanWhat }
    if ($g.ContainsKey('PlanDiskHolder') -and $g.PlanDiskHolder) { $g.PlanDiskHolder.Content = New-MbtGuiDiskCheckRow }
    if ($g.ContainsKey('PlanTableHolder') -and $g.PlanTableHolder) { $g.PlanTableHolder.Content = New-MbtGuiPlanTable (Get-MbtGuiPlanSelection) }
}

function Build-MbtGuiExportPlanPage {
    $g = $script:Gui; $s = $g.S
    $pst = $s.Dest -eq 'pst'
    $g.PlanWhatHolder = [Windows.Controls.ContentControl]::new(); $g.PlanWhatHolder.Content = New-MbtGuiExportPlanWhat
    $g.PlanDiskHolder = [Windows.Controls.ContentControl]::new(); $g.PlanDiskHolder.Content = New-MbtGuiDiskCheckRow
    $g.PlanTableHolder = [Windows.Controls.ContentControl]::new(); $g.PlanTableHolder.Content = New-MbtGuiPlanTable (Get-MbtGuiPlanSelection)
    $g.PlanHolder = [Windows.Controls.ContentControl]::new(); $g.PlanHolder.Content = New-MbtGuiPlanStateMessage
    $destRow = New-MbtGuiCheckRow -State $(if (Test-MbtGuiExportDestination $s) { 'bad' } else { 'ok' }) -Text 'Nothing is overwritten' -Detail $(if ($pst) { "$($s.OutName) does not exist yet" } else { 'the destination is free' })
    $sourceRow = if (Get-MbtGuiSourceOnPrem) { $g.SourceHolder = [Windows.Controls.ContentControl]::new(); $g.SourceHolder.Content = New-MbtGuiExchangeSourceCheckRow; $g.SourceHolder } else { New-MbtGuiSignInCheckRow }
    $checks = New-GuiCard -Title 'Checks' -Content @($g.PlanHolder, $sourceRow, $g.PlanDiskHolder, $destRow)
    $left = New-GuiStack @($checks, $g.PlanWhatHolder)
    $inItContent = [Collections.Generic.List[object]]::new()
    $inItContent.Add($g.PlanTableHolder)
    if (Test-MbtGuiSelectionHasDeletedItems $g.ExportSelection) {
        $inItContent.Add((New-GuiMessage -Kind info -Icon shield -Text '**Deleted items (Recoverable Items) are in this plan.** They are saved apart, under a folder named Recoverable Items, in the export and in the PST. If you import them later, they go into a normal folder named Restored deleted items, never back into Recoverable Items.'))
    }
    $inIt = New-GuiCard -Title 'What is in it' -Content $inItContent.ToArray()
    $before = New-GuiCard -Title 'Before you start' -Content @((New-GuiText 'The export only reads the mailbox. You can stop at any time and continue later.' 'Body'), (New-MbtGuiSleepInfo))
    $right = New-GuiStack @($inIt, $before)
    $key = Get-MbtGuiPlanKey
    if ($s.PlanKey -ne $key) { $s.PlanState = 'idle'; $s.PlanKey = $key; Start-MbtGuiPlanCheck }
    Set-MbtGuiActions -Footer (Get-MbtGuiPlanFooter) -Label 'Start the export' -Icon play -Enabled ($s.PlanState -eq 'ok') -OnClick { Start-MbtGuiRun }
    return (New-MbtGuiVerifyBottom -Columns (New-GuiTwoColumns -Left $left -Right $right -LeftWidth 520) -Task export -Include @('conc', 'retry', 'tries', 'awake'))
}

#endregion

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDi4uFHiMc8arBn
# Lt7voi8BSULzBv4qCaS8O2nfuH/4NqCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAzRYLcfn7f
# 5Ru4ZjO8Yg76BCZgUtpvGjvLUt6mvmps2zANBgkqhkiG9w0BAQEFAASCAgA5c0KG
# VxzH81va3nl1wttdTbvhQEA0670fObiPIVfiBpRgzpM0lfLKSoxBJM34WNMXQW3n
# 8VijZ9Dm2BroO5gUFM04aAASu7YHlJCsp3jR7DbubpOzLdfSEJk3YOzxGo52Q4b0
# QMHnryAiosGpafk1JQlU+al0RrQSmfj5kDHQ+iZb5aeH7abC+BE3F3mOSevxbn2j
# OiZxtautWr0FR6uad9pi2x1L/ibIIsgFeZIjOlryKgP2XmCBdOEs6gv/4CLeUb4j
# A/d/jppR1BIkoNVLIbFLyWHkXEfHbAE/TuZjg/1Vltbbcn3XbIni5F3KUxq052I5
# cDLpNSrNAjN7kZCPV/ZmciMmS/l9vXQKzMuKvl65E7EWVFaebj1TWH9KykzFRhy8
# y8hVHnUiPOG0OEmOwlQVBrdUvkK6zWzn58l/yyOXzRkIaJoxvq9Z7SoLpHYr/JAy
# kQvsZrvQqNdxiXXev8FuyP0RoJpn2bEe/pQBgmSwPKF7kbff7+hjNtyOCsrDyh6z
# WuIc+r0hT879EbJpYMthrskF7V5r9yWLV1SMCpwBdGieV2rPd74BUtJj6GvgcjWk
# RBG3sw8J4iX0v0vzNgC5zjiMwvELmOtFU2Wwp8KlpZkbxULmJcD/FWd8SYfO5msi
# U1MVWzl0eV2Mj1A1q6aLKAcujallLdEKjAKHBKGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQglK1D0zTm08p0NdhA5lzJuSnPuTPgZwL2uKdilHvGlMQCCF3alxknAgQ/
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
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgir/OPftPozvsxVECgRn6PJ7VEaxl
# /BhGoGreqGi/39cwgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQDxw/AF4/D3
# Izo4J9WH1mKzPV8s9NPn2D56l+jO3iwEWQIgDD/F8oqwZQT2NhTLMIXTDhg9CSiX
# UodM1F2hshtipgg=
# SIG # End signature block
