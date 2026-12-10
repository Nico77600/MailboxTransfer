#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of an Exchange Server (on-premises) as the SOURCE of an export, a browse, an EML export and a copy (-SourceServer, EWS): what the command line refuses before any
    sign-in, the export of a fake mailbox into a store and into PST files (the period on the received date, Recoverable Items, the archive), the folder sizes, the browse (tree, rows, preview),
    the recorded source and the resume, the copy into another Exchange Server and into Exchange Online, the import of such a store, the batches and the messages of the errors.
    The Exchange Server is a fake in memory (FakeEwsService); Microsoft Graph is a fake or not reached at all. Nothing here reaches the network.

    Run:  Invoke-Pester -Path .\tests\ExchangeServerSource.Tests.ps1 -Output Detailed
#>

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:Root = Join-Path $script:RepoRoot 'package'
    $script:Entry = Join-Path $script:Root 'Invoke-MailboxTransfer.ps1'
    $script:SavedLocal = $env:MAILBOXTRANSFER_LOCAL_CONFIG
    $env:MAILBOXTRANSFER_LOCAL_CONFIG = Join-Path $TestDrive 'no-local-config.psd1'
    . (Join-Path $PSScriptRoot 'support\Import-StoreEngine.ps1')
    Import-StoreEngine -PackageRoot $script:Root -WithTestSupport
    . (Join-Path $PSScriptRoot 'support\Import-TestFixtures.ps1')
    Import-TestFixtures -TestsRoot $PSScriptRoot
    $script:Tmp = Join-Path ([IO.Path]::GetTempPath()) ('mbt-exsource-tests-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -ItemType Directory -Path $script:Tmp
    $script:Work = Join-Path $script:Tmp 'work'
    $script:Alex = 'alex@contoso.com'
    $script:AlexId = 'EWS:alex@contoso.com'
    $script:Tenant = '1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d'
    $script:Dst = "MBX:99999999-8888-7777-6666-555555555555@$($script:Tenant)"
    $script:Me = 'adele.vance@contoso.com'
    $script:Utc = [DateTimeKind]::Utc

    # A message as an Exchange Server exports it: a FastTransfer payload the PST writer and the import understand.
    function New-MsgBytes {
        param([string]$Subject, [string]$Class = 'IPM.Note')
        $P = [MailboxTransfer.FxProperty]
        $m = [MailboxTransfer.FxMessage]::new()
        $m.Properties.Add($P::FromString(0x001A, $Class))
        $m.Properties.Add($P::FromString(0x0037, $Subject))
        $m.Properties.Add($P::FromString(0x1000, "Body of $Subject"))
        $m.Properties.Add($P::FromInt32(0x0E07, 1))
        return , [MailboxTransfer.FxCodec]::EncodePayload($m)
    }
    function Get-Day([int]$Month, [int]$Day) { [datetime]::new(2026, $Month, $Day, 8, 0, 0, [DateTimeKind]::Utc) }

    # The mailbox of alex on an Exchange Server: Inbox (3 messages received in February, March and April, 1 with no received date), Inbox/Projects (2), Calendar (1 appointment),
    # Recoverable Items/Deletions (2) and Purges (1); its archive: Old mail (2).
    function New-ExchangeService {
        param([string]$Name = 'mail.contoso.com', [string]$Address = 'alex@contoso.com', [switch]$NoArchive)
        $svc = [MailboxTransfer.Tests.FakeEwsService]::new()
        $svc.Name = $Name
        $k = $Address
        $null = $svc.AddMailbox($k)
        $null = $svc.AddFolder($k, "F-INBOX-$Name", 'Inbox', $null, 'IPF.Note', 'inbox')
        $null = $svc.AddFolder($k, "F-PROJ-$Name", 'Projects', "F-INBOX-$Name")
        $null = $svc.AddFolder($k, "F-CAL-$Name", 'Calendar', $null, 'IPF.Appointment', 'calendar')
        $null = $svc.AddItem($k, "F-INBOX-$Name", "I1-$Name", (New-MsgBytes 'February'), 'February', (Get-Day 2 10))
        $null = $svc.AddItem($k, "F-INBOX-$Name", "I2-$Name", (New-MsgBytes 'March'), 'March', (Get-Day 3 10))
        $null = $svc.AddItem($k, "F-INBOX-$Name", "I3-$Name", (New-MsgBytes 'April'), 'April', (Get-Day 4 10))
        $null = $svc.AddItem($k, "F-INBOX-$Name", "I4-$Name", (New-MsgBytes 'Draft'), 'Draft', $null, 'IPM.Note', (Get-Day 3 1))
        $null = $svc.AddItem($k, "F-PROJ-$Name", "P1-$Name", (New-MsgBytes 'Project one'), 'Project one', (Get-Day 3 5))
        $null = $svc.AddItem($k, "F-PROJ-$Name", "P2-$Name", (New-MsgBytes 'Project two'), 'Project two', (Get-Day 6 5))
        $null = $svc.AddItem($k, "F-CAL-$Name", "C1-$Name", (New-MsgBytes 'Meeting' 'IPM.Appointment'), 'Meeting', $null, 'IPM.Appointment', (Get-Day 3 3))
        $null = $svc.AddRecoverable($k, "R-DEL-$Name", 'Deletions')
        $null = $svc.AddRecoverable($k, "R-PUR-$Name", 'Purges')
        $null = $svc.AddItem($k, "R-DEL-$Name", "D1-$Name", (New-MsgBytes 'Deleted one'), 'Deleted one', (Get-Day 3 7))
        $null = $svc.AddItem($k, "R-DEL-$Name", "D2-$Name", (New-MsgBytes 'Deleted two'), 'Deleted two', (Get-Day 5 7))
        $null = $svc.AddItem($k, "R-PUR-$Name", "X1-$Name", (New-MsgBytes 'Purged one'), 'Purged one', (Get-Day 3 8))
        if (-not $NoArchive) {
            $a = "$k#archive"
            $null = $svc.AddMailbox($a)
            $null = $svc.AddFolder($a, "A-OLD-$Name", 'Old mail')
            $null = $svc.AddItem($a, "A-OLD-$Name", "A1-$Name", (New-MsgBytes 'Archived one'), 'Archived one', (Get-Day 1 5))
            $null = $svc.AddItem($a, "A-OLD-$Name", "A2-$Name", (New-MsgBytes 'Archived two'), 'Archived two', (Get-Day 2 5))
        }
        $svc.ItemsOf($k, "F-INBOX-$Name")[0].Body = 'Hello Alex, this is the body of the February message.'
        $svc.ItemsOf($k, "F-INBOX-$Name")[0].FromName = 'Adele Vance'
        $svc.ItemsOf($k, "F-INBOX-$Name")[0].FromAddress = 'adele.vance@contoso.com'
        $svc.ItemsOf($k, "F-INBOX-$Name")[0].To.Add('Alex Wilber <alex@contoso.com>')
        $svc.ItemsOf($k, "F-INBOX-$Name")[0].Attachments.Add([Tuple[string, long]]::new('plan.xlsx', 4096))
        return $svc
    }

    # The Exchange Servers of a test, by host: the factory the module asks for the HTTP handler of an EWS client.
    function Use-ExchangeServers {
        param([hashtable]$Servers)
        $global:MbtTestServers = $Servers
        [AppDomain]::CurrentDomain.SetData('MailboxTransfer.EwsHandlerFactory', { param($url, $role) $global:MbtTestServers[([uri]$url).Host] })
    }

    # The entry script in this process: its output as text, its exit code in $global:MbtEntryExit.
    function Invoke-Entry {
        param([hashtable]$Parameters = @{})
        $global:MbtEntryExit = $null
        $p = @{ NoPrompt = $true; WorkFolder = $script:Work; IntervalSeconds = 1; ReconcileDelaySeconds = 0 } + $Parameters
        $global:LASTEXITCODE = $null
        $text = & $script:Entry @p *>&1 | Out-String
        $global:MbtEntryExit = $LASTEXITCODE
        return ($text -replace '\x1b\[[0-9;]*m', '')
    }
    function New-Paths([string]$Name) {
        return @{ StorePath = (Join-Path $script:Tmp "store-$Name"); TempPath = (Join-Path $script:Tmp "tmp-$Name") }
    }
    function Get-StoreFolders([string]$StorePath, [string]$MailboxId) {
        $store = Open-MbtExportStore -Path $StorePath -ReadOnly
        try { @($store.GetFolders($MailboxId)) } finally { $store.Dispose() }
    }
    function Get-StoreItemCount([string]$StorePath, [string]$MailboxId, [string]$State = 'Exported') {
        $store = Open-MbtExportStore -Path $StorePath -ReadOnly
        try { [long](@($store.GetItemStats($MailboxId) | Where-Object { [string]$_.State -eq $State } | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum) } finally { $store.Dispose() }
    }
}
AfterAll {
    [AppDomain]::CurrentDomain.SetData('MailboxTransfer.EwsHandlerFactory', $null)
    Remove-Variable -Name MbtTestServers, MbtEntryExit, MbtEntryFactory -Scope Global -ErrorAction SilentlyContinue
    $env:MAILBOXTRANSFER_LOCAL_CONFIG = $script:SavedLocal
    if ($script:Tmp -and (Test-Path -LiteralPath $script:Tmp)) { Remove-Item -LiteralPath $script:Tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Describe 'Exchange Server source: the command line refuses before any sign-in' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It '<Name>' -ForEach @(
        @{ Name = '-SourceAccess without -SourceServer'; Parameters = @{ Mode = 'Export'; SourceAccess = 'FullAccess' }; Expected = '*-SourceAccess goes with -SourceServer*' }
        @{ Name = '-SourceCredential without -SourceServer'; Parameters = @{ Mode = 'Export'; SourceCredential = [pscredential]::new('CONTOSO\svc-mbt', (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force)) }; Expected = '*-SourceCredential goes with -SourceServer*' }
        @{ Name = 'a mode that does not read a mailbox'; Parameters = @{ Mode = 'Import'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com' }; Expected = '*belongs to -Mode Export, ExportEml (the live mailbox), Browse and Copy*' }
        @{ Name = 'the conversion of a store to PST'; Parameters = @{ Mode = 'ExportPst'; SourceServer = 'mail.contoso.com'; OutputPst = 'x.pst' }; Expected = '*only converts what a store or a PST already holds*' }
        @{ Name = 'the status of a store'; Parameters = @{ Mode = 'Status'; SourceServer = 'mail.contoso.com' }; Expected = '*shows it: leave -SourceServer out*' }
        @{ Name = 'an EML export from a store'; Parameters = @{ Mode = 'ExportEml'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; EmlPath = 'out'; EmlSource = 'Store' }; Expected = '*goes with -EmlSource Live*' }
        @{ Name = 'an auxiliary archive'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; Mailbox = 'AuxArchive' }; Expected = '*auxiliary archive of Exchange Online*Primary, Archive or All*' }
        @{ Name = 'an Exchange Online mailbox id of the Primary'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; PrimaryMailboxId = 'MBX:99999999-8888-7777-6666-555555555555@1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d' }; Expected = '*-PrimaryMailboxId is an Exchange Online id or file*' }
        @{ Name = 'an Exchange Online mailbox id of the Archive'; Parameters = @{ Mode = 'Browse'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; ArchiveMailboxId = 'MBX:99999999-8888-7777-6666-555555555555@1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d' }; Expected = '*-ArchiveMailboxId is an Exchange Online id or file*' }
        @{ Name = 'a locations file'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; LocationsFile = 'locations.json' }; Expected = '*-LocationsFile is an Exchange Online id or file*' }
        @{ Name = 'the application sign-in of Microsoft 365'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; AppOnly = $true; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567'; TenantId = 'contoso.onmicrosoft.com'; ClientId = '11111111-2222-3333-4444-555555555555' }; Expected = '*-AppOnly is a Microsoft 365 sign-in option*' }
        @{ Name = 'a tenant of Microsoft 365'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; TenantId = 'contoso.onmicrosoft.com' }; Expected = '*-TenantId is a Microsoft 365 sign-in option*' }
        @{ Name = 'the sign-in of Microsoft 365 for a copy into an Exchange Server'; Parameters = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; TargetServer = 'mail2.contoso.com'; TargetMailboxId = 'alex@contoso.com'; DeviceCode = $true }; Expected = '*-DeviceCode is a Microsoft 365 sign-in option*nothing is signed in to*' }
        @{ Name = 'an export without the address of the mailbox'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com' }; Expected = '*name the mailbox to read by its SMTP address: -MailboxId alex@contoso.com*' }
        @{ Name = 'a copy without the address of the mailbox'; Parameters = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; UserPrincipalName = 'alex@contoso.com' }; Expected = '*name the mailbox to read by its SMTP address: -MailboxId alex@contoso.com*' }
        @{ Name = 'a mailbox given by an Exchange Online id'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'MBX:99999999-8888-7777-6666-555555555555@1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d' }; Expected = '*is not the SMTP address of a mailbox*not by an Exchange Online id*' }
        @{ Name = 'a mailbox that is not an address'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex' }; Expected = '*is not the SMTP address of a mailbox*' }
        @{ Name = 'an http address'; Parameters = @{ Mode = 'Export'; SourceServer = 'http://mail.contoso.com'; MailboxId = 'alex@contoso.com' }; Expected = '*https only*' }
        @{ Name = 'a password in a batch'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxCsv = 'mailboxes.csv'; SourceCredential = [pscredential]::new('CONTOSO\svc-mbt', (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force)) }; Expected = '*cannot hand a password*without -SourceCredential*' }
        @{ Name = 'the archive of the address with another -Mailbox'; Parameters = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'EWS:alex@contoso.com#archive'; Mailbox = 'Primary' }; Expected = '*is the archive of the mailbox*' }
    ) {
        { Invoke-Entry (@{ StorePath = (Join-Path $TestDrive 's'); TempPath = (Join-Path $TestDrive 't') } + $Parameters) } | Should -Throw $Expected
        $script:Svc.Requests.Count | Should -Be 0
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
}

Describe 'Exchange Server source: allowed spellings' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'takes the server, the access, the mailbox and the address whatever the case, and plans without writing' {
        $p = New-Paths 'case'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'MAIL.Contoso.COM'; SourceAccess = 'fullaccess'; MailboxId = 'ALEX@Contoso.com'; Mailbox = 'ALL'; WhatIf = $true } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text | Should -Match 'Exchange Server https://mail\.contoso\.com/EWS/Exchange\.asmx \(FullAccess'
        $text | Should -Match 'plan: 2 location\(s\)'
        $text | Should -Match 'source: alex@contoso\.com \(archive\) on the Exchange Server mail\.contoso\.com can be opened'
        Test-Path -LiteralPath (Join-Path $p.StorePath 'catalog.db') | Should -BeFalse
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
        # FullAccess names the mailbox in each distinguished folder and never impersonates
        @($script:Svc.Requests | Where-Object { $_.Impersonated }).Count | Should -Be 0
    }
    It 'the archive is named by its EWS id, and the Primary is the default' {
        $p = New-Paths 'archiveid'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'EWS:alex@contoso.com#archive'; WhatIf = $true } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text | Should -Match 'plan: 1 location\(s\)'
        $text | Should -Match 'Archive EWS:alex@contoso\.com#archive'
    }
}

Describe 'Exchange Server source: the export' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'reads the Primary and the Archive into a store and into PST files, with no sign-in to Microsoft 365, and records the server' {
        $p = New-Paths 'full'
        $pst = Join-Path $script:Tmp 'alex.pst'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Mailbox = 'All'; OutputPst = $pst } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'Exchange Server https://mail\.contoso\.com/EWS/Exchange\.asmx \(Impersonation'
        $text | Should -Match 'exporting the Primary mailbox EWS:alex@contoso\.com'
        $text | Should -Match 'exporting the Archive mailbox EWS:alex@contoso\.com#archive'
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
        # the Primary: Inbox 4, Projects 2, Calendar 1; the Archive: Old mail 2
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 7
        Get-StoreItemCount $p.StorePath "$($script:AlexId)#archive" | Should -Be 2
        Test-Path -LiteralPath $pst | Should -BeTrue
        $manifest = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($pst, '.manifest.json')) -Raw | ConvertFrom-Json
        $manifest.Complete | Should -BeTrue
        $manifest.PlannedItems | Should -Be 9
        @($manifest.Locations).Count | Should -Be 2
        # everything went through impersonation of the mailbox, nothing else
        @($script:Svc.Requests | Where-Object { $_.Impersonated -ne $script:Alex }).Count | Should -Be 0
        $store = Open-MbtExportStore -Path $p.StorePath -ReadOnly
        try {
            $store.GetExportOption('source.server') | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx|Impersonation'
            (Get-MbtStoreSourceServer -Store $store).Server | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
            $store.Source | Should -BeLike 'alex@contoso.com (Exchange Server mail.contoso.com)'
            # the size of the folders comes with the tree
            $inbox = @($store.GetFolders($script:AlexId) | Where-Object { $_.DisplayName -eq 'Inbox' })[0]
            $inbox.SourceItemCount | Should -Be 4
            $inbox.SourceSize | Should -BeGreaterThan 0
        } finally { $store.Dispose() }
    }
    It 'continues a store: the same command again lists everything and exports nothing more; another source is refused' {
        $p = New-Paths 'again'
        $args1 = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p
        $null = Invoke-Entry $args1
        $global:MbtEntryExit | Should -Be 0
        $text = Invoke-Entry $args1
        $global:MbtEntryExit | Should -Be 0
        $text | Should -Match 'export: 0 items to export'
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 7
        # another server for the same store
        $other = New-ExchangeService -Name 'mail2.contoso.com'
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc; 'mail2.contoso.com' = $other }
        $moved = $args1.Clone(); $moved.SourceServer = 'mail2.contoso.com'
        $failed = try { Invoke-Entry $moved; '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*filled from the Exchange Server https://mail.contoso.com/EWS/Exchange.asmx*mix two sources*'
    }
    It 'a store that holds Exchange Online mailboxes is not continued from an Exchange Server, and the other way round' {
        $tenant = $script:Tenant
        $svc = [MailboxTransfer.Tests.FakeMailboxService]::new()
        $mailbox = "MBX:11111111-2222-3333-4444-555555555555@$tenant"
        $null = $svc.AddMailbox($mailbox)
        $null = $svc.AddFolder($mailbox, 'F-INBOX', 'Inbox')
        $null = $svc.AddItem($mailbox, 'F-INBOX', 'I1', (New-MsgBytes 'Graph one'), 'ck1')
        $o = [MailboxTransfer.GraphOptions]::new(); $o.DelayScale = 0; $o.UseJitter = $false
        $graphApi = [MailboxTransfer.MailboxApi]::new([MailboxTransfer.GraphClient]::new([MailboxTransfer.Tests.FixedToken]::Provider, $o, $svc))
        $p = New-Paths 'mixed'
        $options = { param($id) $x = [MailboxTransfer.ExportOptions]::new(); $x.MailboxId = $id; $x.TempPath = $p.TempPath; $x }
        # an export from Exchange Online, then from an Exchange Server
        $store = Open-MbtExportStore -Path $p.StorePath -Name 'export' -Source 'x'
        try {
            $job = [MailboxTransfer.ExportJob]::Start($graphApi, $store, (& $options $mailbox))
            $null = $job.Wait(60000)
            $x = Connect-MbtExchangeServer -Server mail.contoso.com -Role Source
            { [MailboxTransfer.ExportJob]::Start($x.Api, $store, (& $options $script:AlexId)) } | Should -Throw '*holds mailboxes read from Exchange Online*mix two sources*'
            Disconnect-MbtExchangeServer
        } finally { $store.Dispose() }
        # a store filled from an Exchange Server, then an export from Exchange Online
        $p2 = New-Paths 'mixed2'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p2)
        $store2 = Open-MbtExportStore -Path $p2.StorePath -Name 'export' -Source 'x'
        try {
            { [MailboxTransfer.ExportJob]::Start($graphApi, $store2, (& $options $mailbox)) } | Should -Throw '*continue it with -SourceServer https://mail.contoso.com/EWS/Exchange.asmx*different source*'
        } finally { $store2.Dispose() }
    }
    It 'keeps only the messages received inside the period; what has no received date has its arrival date' {
        $p = New-Paths 'period'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; ReceivedFrom = '2026-02-01'; ReceivedTo = '2026-03-31' } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $text
        # Inbox: February and March (April is out); the draft has no received date, its arrival date (1 March) is inside; Projects: the one of 5 March (June is out); the appointment: arrival 3 March
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 5
        $text | Should -Match '5 kept, 2 outside the period'
        $text | Should -Match 'received date of the messages'
        $text | Should -Not -Match 'Mail API'
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'reads Recoverable Items by their distinguished folder, under the same folder names as the Graph path' {
        $p = New-Paths 'recoverable'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; IncludeRecoverableItems = $true } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $paths = @(Get-StoreFolders $p.StorePath $script:AlexId | ForEach-Object { $_.DisplayName })
        $paths | Should -Contain 'Recoverable Items'
        $paths | Should -Contain 'Deletions'
        $paths | Should -Contain 'Purges'
        # the default set is Deletions, Purges, Versions and DiscoveryHolds: 7 normal items + 3 deleted ones
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 10
        $text | Should -Match 'Recoverable Items: 3 folder\(s\) read through Exchange Web Services'
        @($script:Svc.Requests | Where-Object { $_.Operation -eq 'GetFolder' -and $_.Folder -eq 'recoverableitemsroot' }).Count | Should -BeGreaterThan 0
    }
    It 'takes the folders of Recoverable Items that are named, and one folder by its path' {
        $p = New-Paths 'recoverable2'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Folder = 'Recoverable Items/Deletions' } + $p)
        $global:MbtEntryExit | Should -Be 0
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 2
        $p3 = New-Paths 'recoverable3'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; IncludeRecoverableItems = $true; RecoverableItemsFolders = 'purges'; Folder = $null } + $p3)
        $global:MbtEntryExit | Should -Be 0
        Get-StoreItemCount $p3.StorePath $script:AlexId | Should -Be 8
    }
    It 'pages the folders and the items of the server' {
        $script:Svc.PageSize = 2
        $p = New-Paths 'paged'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p)
        $global:MbtEntryExit | Should -Be 0
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 7
        @($script:Svc.Requests | Where-Object { $_.Operation -eq 'FindItem' }).Count | Should -BeGreaterThan 3
    }
    It 'an item the server cannot export is a failed item of the run, the others are kept' {
        $null = $script:Svc.FailExport.Add('I2-mail.contoso.com')
        $p = New-Paths 'failed'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; MaxAttempts = 1 } + $p)
        $global:MbtEntryExit | Should -Be 2
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 6
        Get-StoreItemCount $p.StorePath $script:AlexId 'Failed' | Should -Be 1
        $text | Should -Match 'ErrorItemNotFound'
    }
}
