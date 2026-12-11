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
    It 'a second run exports only what changed: the key of the listing stays, whatever key the export answers' {
        $p = New-Paths 'changekey'
        $run = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p
        $text = Invoke-Entry $run
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'export: 7 items to export'
        $store = Open-MbtExportStore -Path $p.StorePath -ReadOnly
        try { $store.GetItem($script:AlexId, 'I1-mail.contoso.com').ChangeKey | Should -Be 'ck1' } finally { $store.Dispose() }
        $text = Invoke-Entry $run
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'export: 0 items to export'
        $script:Svc.ItemsOf($script:Alex, 'F-INBOX-mail.contoso.com')[1].ChangeKey = 'ck2'
        $text = Invoke-Entry $run
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'export: 1 items? to export'
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 7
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

Describe 'Exchange Server source: the errors name the parameters of the source' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'an account that may not impersonate is told to give the access it has, with the right parameter' {
        $script:Svc.DenyImpersonation = $true
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + (New-Paths 'deny1')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*may not impersonate alex@contoso.com*use -SourceAccess FullAccess with FullAccess on the mailbox*'
        $failed | Should -Not -BeLike '*-TargetAccess*'
    }
    It 'the account is the Windows account running the tool, named with its local name, when no credential is given' {
        $script:Svc.DenyImpersonation = $true
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + (New-Paths 'deny3')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike "*the Windows account running the tool ($([Environment]::UserDomainName)\$([Environment]::UserName)) may not impersonate alex@contoso.com*"
    }
    It 'an account without FullAccess is told which right it needs' {
        $script:Svc.DenyFullAccess = $true
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; SourceAccess = 'FullAccess'; MailboxId = $script:Alex } + (New-Paths 'deny2')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*with -SourceAccess FullAccess it needs FullAccess on the mailbox (Add-MailboxPermission*'
        $failed | Should -Not -BeLike '*-TargetAccess*'
    }
    It 'a mailbox without an archive is said to have none' {
        $svc = New-ExchangeService -NoArchive
        Use-ExchangeServers @{ 'mail.contoso.com' = $svc }
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Mailbox = 'Archive' } + (New-Paths 'noarchive')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*The archive of alex@contoso.com cannot be found*Enable-Mailbox*'
    }
    It 'a front end that finds no server for the mailbox is told as such' {
        $script:Svc.ServerLocatorError = $true
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; RetryWaitSeconds = 0.1 } + (New-Paths 'locator')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*cannot reach the server of alex@contoso.com (ServerLocatorError)*Get-MailboxDatabase*'
    }
    It 'an unknown mailbox is told to give the primary SMTP address' {
        $failed = try { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'nobody@contoso.com' } + (New-Paths 'nobody')); '' } catch { $_.Exception.Message }
        $failed | Should -BeLike '*Exchange has no mailbox nobody@contoso.com*PrimarySmtpAddress*'
    }
}

Describe 'The account named in the messages under runas /netonly' {
    It 'a process started with runas /netonly is detected, and its messages do not name the local account as the one Exchange sees' {
        if (-not $IsWindows) { Set-ItResult -Skipped -Because 'Windows only'; return }
        $probe = Join-Path $script:Tmp 'netonly-probe.ps1'
        $out = Join-Path $script:Tmp 'netonly-probe.txt'
        Set-Content -LiteralPath $probe -Encoding UTF8 -Value @'
param([string]$Repo, [string]$Out)
. (Join-Path $Repo 'tests\support\Import-StoreEngine.ps1')
Import-StoreEngine -PackageRoot (Join-Path $Repo 'package')
Set-Content -LiteralPath $Out -Value ((@([MailboxTransfer.WindowsLogon]::IsNetworkOnly, [MailboxTransfer.WindowsLogon]::RunningAccount($true), [MailboxTransfer.WindowsLogon]::RunningAccount($false))) -join '|')
'@
        # CreateProcessWithLogonW with LOGON_NETCREDENTIALS_ONLY takes made-up credentials without checking them: nothing leaves the machine
        Add-Type -Namespace MbtTest -Name NetOnly -MemberDefinition @'
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public struct StartupInfo { public int cb; public string r, d, t; public int x, y, xs, ys, xc, yc, fa, fl; public short sw, cb2; public System.IntPtr r2, i, o, e; }
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
public struct ProcessInfo { public System.IntPtr hp, ht; public int pid, tid; }
[System.Runtime.InteropServices.DllImport("advapi32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
static extern bool CreateProcessWithLogonW(string user, string domain, string password, int logonFlags, string app, string cmd, int flags, System.IntPtr env, string dir, ref StartupInfo si, out ProcessInfo pi);
[System.Runtime.InteropServices.DllImport("kernel32.dll")] static extern uint WaitForSingleObject(System.IntPtr h, uint ms);
[System.Runtime.InteropServices.DllImport("kernel32.dll")] static extern bool CloseHandle(System.IntPtr h);
public static int Run(string cmd)
{
    var si = new StartupInfo(); si.cb = System.Runtime.InteropServices.Marshal.SizeOf(si);
    ProcessInfo pi;
    if (!CreateProcessWithLogonW("svc-account", "CONTOSO", "not-a-password", 2, null, cmd, 0x08000000, System.IntPtr.Zero, null, ref si, out pi)) return System.Runtime.InteropServices.Marshal.GetLastWin32Error();
    WaitForSingleObject(pi.hp, 300000); CloseHandle(pi.hp); CloseHandle(pi.ht);
    return 0;
}
'@
        $pwsh = (Get-Process -Id $PID).Path
        $code = [MbtTest.NetOnly]::Run('"' + $pwsh + '" -NoProfile -File "' + $probe + '" -Repo "' + $script:RepoRoot + '" -Out "' + $out + '"')
        if ($code -ne 0) { Set-ItResult -Skipped -Because "this machine does not start a process with runas /netonly (error $code)"; return }
        $parts = (Get-Content -LiteralPath $out -Raw).Trim() -split '\|'
        $parts[0] | Should -Be 'True'
        $parts[1] | Should -BeLike 'the network account of this process (runas /netonly; local session *\*)'
        $parts[2] | Should -Be 'the network account of this process (runas /netonly)'
        $parts[1] | Should -Not -BeLike '*Windows account running the tool*'
    }
    It 'an ordinary process is not taken for one' {
        [MailboxTransfer.WindowsLogon]::IsNetworkOnly | Should -BeFalse
        [MailboxTransfer.WindowsLogon]::RunningAccount($false) | Should -Be 'the account running the tool'
    }
}

Describe 'Exchange Server source: the job and its resume' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'the job continued by -ResumeJob reconnects to the same server and never to Microsoft Graph' {
        $p = New-Paths 'resume'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; SourceAccess = 'FullAccess'; MailboxId = $script:Alex } + $p)
        $global:MbtEntryExit | Should -Be 0
        $job = [regex]::Match($text, '(?m)^\s*\S\s+Job\s+(\S+)').Groups[1].Value
        $job | Should -Not -BeNullOrEmpty
        $request = Get-Content -LiteralPath (Join-Path $script:Work "jobs\$job\request.json") -Raw | ConvertFrom-Json
        $request.CommandLine | Should -BeLike '*-SourceServer mail.contoso.com*'
        $request.CommandLine | Should -BeLike '*-SourceAccess FullAccess*'
        $before = $script:Svc.Requests.Count
        $resumed = Invoke-Entry @{ ResumeJob = $job }
        $global:MbtEntryExit | Should -Be 0 -Because $resumed
        $resumed | Should -Match 'Exchange Server https://mail\.contoso\.com/EWS/Exchange\.asmx \(FullAccess'
        $script:Svc.Requests.Count | Should -BeGreaterThan $before
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'a job started with a password is not resumed by -ResumeJob: the message names -SourceCredential' {
        $p = New-Paths 'secret'
        $credential = [pscredential]::new('CONTOSO\svc-mbt', (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force))
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; SourceCredential = $credential } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text | Should -Match 'as CONTOSO\\svc-mbt'
        $text | Should -Not -Match 'not-a-real-password'
        $job = [regex]::Match($text, '(?m)^\s*\S\s+Job\s+(\S+)').Groups[1].Value
        $recorded = Get-Content -LiteralPath (Join-Path $script:Work "jobs\$job\request.json") -Raw
        $recorded | Should -Not -Match 'not-a-real-password'
        { Invoke-Entry @{ ResumeJob = $job } } | Should -Throw '*-CertificatePassword, -TargetCredential or -SourceCredential*never saved*'
    }
    It 'the console hands another account on standard input (-CredentialFromInput): read once, never written, and the old environment variables are no way to sign in' {
        $driver = Join-Path $script:Tmp 'driver.ps1'
        Set-Content -LiteralPath $driver -Encoding UTF8 -Value @'
param([string]$Root, [string]$Tests, [string]$Work, [string]$Events, [string]$Store, [string]$TempFolder, [switch]$FromInput, [switch]$NoPassword)
$ErrorActionPreference = 'Stop'
. (Join-Path $Tests 'support\Import-StoreEngine.ps1')
Import-StoreEngine -PackageRoot $Root -WithTestSupport
. (Join-Path $Tests 'support\Import-TestFixtures.ps1')
Import-TestFixtures -TestsRoot $Tests
$P = [MailboxTransfer.FxProperty]
$m = [MailboxTransfer.FxMessage]::new()
$m.Properties.Add($P::FromString(0x001A, 'IPM.Note')); $m.Properties.Add($P::FromString(0x0037, 'February')); $m.Properties.Add($P::FromInt32(0x0E07, 1))
$svc = [MailboxTransfer.Tests.FakeEwsService]::new()
$svc.Name = 'mail.contoso.com'
$null = $svc.AddMailbox('alex@contoso.com')
$null = $svc.AddFolder('alex@contoso.com', 'F-INBOX', 'Inbox', $null, 'IPF.Note', 'inbox')
$null = $svc.AddItem('alex@contoso.com', 'F-INBOX', 'I1', ([MailboxTransfer.FxCodec]::EncodePayload($m)), 'February', [datetime]::new(2026, 2, 10, 8, 0, 0, [DateTimeKind]::Utc))
$global:MbtDriverSvc = $svc
[AppDomain]::CurrentDomain.SetData('MailboxTransfer.EwsHandlerFactory', { param($url, $role) $global:MbtDriverSvc })
$entry = @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; NoPrompt = $true; WorkFolder = $Work; IntervalSeconds = 1; ReconcileDelaySeconds = 0; EventsFile = $Events; JobId = 'console-job'; StorePath = $Store; TempPath = $TempFolder }
if ($FromInput) { $entry['CredentialFromInput'] = $true }
& (Join-Path $Root 'Invoke-MailboxTransfer.ps1') @entry *>&1 | Out-String -Width 300
exit $LASTEXITCODE
'@
        $run = {
            param([string]$Name, [string]$Line, [switch]$FromInput, [hashtable]$Environment = @{})
            $psi = [Diagnostics.ProcessStartInfo]::new((Get-Process -Id $PID).Path)
            foreach ($a in '-NoProfile', '-NonInteractive', '-File', $driver, '-Root', $script:Root, '-Tests', $PSScriptRoot, '-Work', $script:Work, '-Events', (Join-Path $script:Tmp "$Name-events.jsonl"), '-Store', (Join-Path $script:Tmp "store-$Name"), '-TempFolder', (Join-Path $script:Tmp "tmp-$Name")) { $psi.ArgumentList.Add($a) }
            if ($FromInput) { $psi.ArgumentList.Add('-FromInput') }
            foreach ($kv in $Environment.GetEnumerator()) { $psi.Environment[$kv.Key] = $kv.Value }
            $psi.UseShellExecute = $false; $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
            $psi.StandardInputEncoding = [Text.UTF8Encoding]::new($false)
            $process = [Diagnostics.Process]::Start($psi)
            $errTask = $process.StandardError.ReadToEndAsync()
            if ($null -ne $Line) { $process.StandardInput.WriteLine($Line) }
            $process.StandardInput.Close()
            $out = $process.StandardOutput.ReadToEnd()
            $null = $process.WaitForExit(240000)
            [pscustomobject]@{ Text = ($out -replace '\x1b\[[0-9;]*m', ''); Error = $errTask.Result; Exit = $process.ExitCode }
        }
        $line = (@{ source = @{ user = 'CONTOSO\svc-console'; password = 'not-a-real-password' } } | ConvertTo-Json -Compress)
        $ok = & $run 'handoff' $line -FromInput
        $ok.Exit | Should -Be 0 -Because ($ok.Text + $ok.Error)
        $ok.Text | Should -Match 'as CONTOSO\\svc-console'
        foreach ($file in Get-ChildItem -LiteralPath $script:Tmp -Recurse -File -ErrorAction SilentlyContinue) {
            if ($file.Name -eq 'driver.ps1' -or $file.Extension -in '.sqlite', '.db', '.fxs') { continue }
            (Get-Content -LiteralPath $file.FullName -Raw -ErrorAction SilentlyContinue) | Should -Not -Match 'not-a-real-password' -Because $file.FullName
        }
        $ok.Text + $ok.Error | Should -Not -Match 'not-a-real-password'
        (Get-ChildItem -LiteralPath $script:Work -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -ErrorAction SilentlyContinue }) -join '' | Should -Not -Match 'not-a-real-password'
        # without the switch the same environment variables of the old hand-over sign in to nothing
        $env = @{ MBT_SOURCE_USER = 'CONTOSO\svc-env'; MBT_SOURCE_PASSWORD = 'not-a-real-password' }
        $plain = & $run 'env' $null -Environment $env
        $plain.Exit | Should -Be 0 -Because ($plain.Text + $plain.Error)
        $plain.Text | Should -Not -Match 'svc-env'
        # an input that is no account refuses before anything is read from the server, and says nothing of what was typed
        $bad = & $run 'bad' 'not-a-real-password {' -FromInput
        $bad.Exit | Should -Not -Be 0
        $bad.Text + $bad.Error | Should -Match '-CredentialFromInput: standard input does not hold the account'
        $bad.Text + $bad.Error | Should -Not -Match 'not-a-real-password'
        $empty = & $run 'empty' $null -FromInput
        $empty.Exit | Should -Not -Be 0
        $nouser = & $run 'nouser' (@{ source = @{ user = ''; password = 'not-a-real-password' } } | ConvertTo-Json -Compress) -FromInput
        $nouser.Exit | Should -Not -Be 0
        $nouser.Text + $nouser.Error | Should -Match 'needs a user and a password'
        $nouser.Text + $nouser.Error | Should -Not -Match 'not-a-real-password'
    }
    It 'the status of the store says which Exchange Server it was filled from, and how to continue it' {
        $p = New-Paths 'status'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p)
        $text = Invoke-Entry @{ Mode = 'Status'; StorePath = $p.StorePath }
        $text | Should -Match 'read from the Exchange Server https://mail\.contoso\.com/EWS/Exchange\.asmx \(Impersonation\): continue it with -SourceServer'
        $text | Should -Match 'Primary mailbox EWS:alex@contoso\.com'
    }
}

Describe 'The live check of the console against an Exchange Server (lab tool)' {
    BeforeAll { $script:Live = Join-Path $script:RepoRoot 'tools\Test-ConsoleExchangeServerLive.ps1' }
    It 'parses, asks for the server and the mailbox (no default with a real name), supports -WhatIf and lists what it would do offline' {
        $errors = $null; $null = [Management.Automation.Language.Parser]::ParseFile($script:Live, [ref]$null, [ref]$errors)
        $errors | Should -BeNullOrEmpty
        $cmd = Get-Command $script:Live
        foreach ($name in 'Server', 'Mailbox', 'TargetMailbox', 'Access', 'WorkFolder', 'Credential') { $cmd.Parameters.ContainsKey($name) | Should -BeTrue -Because $name }
        $cmd.Parameters['WhatIf'] | Should -Not -BeNullOrEmpty
        $cmd.Parameters['Server'].Attributes.Where({ $_ -is [Parameter] }).Mandatory | Should -BeTrue
        $cmd.Parameters['Mailbox'].Attributes.Where({ $_ -is [Parameter] }).Mandatory | Should -BeTrue
        $text = & $script:Live -Server mail.contoso.com -Mailbox alex@contoso.com -TargetMailbox copy@contoso.com -WhatIf *>&1 | Out-String
        $text | Should -Match 'nothing is connected, read or written'
        $text | Should -Match 'MBT-ConsoleLive-'
    }
}

Describe 'The live check of the console: how it is started' {
    BeforeAll {
        $script:Live = Join-Path $script:RepoRoot 'tools\Test-ConsoleExchangeServerLive.ps1'
        $script:Refused = 'https://127.0.0.1:9/EWS/Exchange.asmx'
        $script:RunLive = {
            param([string]$Style, [string]$Name, [switch]$WithCredential)
            $dir = Join-Path $script:Tmp "live-$Name"; $null = New-Item -ItemType Directory -Force -Path $dir
            $extra = if ($WithCredential) { '-Credential ([pscredential]::new(''CONTOSO\svc-live'', (ConvertTo-SecureString ''not-a-real-password'' -AsPlainText -Force)))' } else { '' }
            $call = "-Server '$($script:Refused)' -Mailbox alex@contoso.com -WorkFolder '$dir' $extra"
            $pwsh = (Get-Process -Id $PID).Path
            $env:MAILBOXTRANSFER_LOG_FOLDER = Join-Path $dir 'logs'
            if ($Style -eq 'file') { $text = & $pwsh -NoProfile -STA -Command "& '$($script:Live)' $call" 2>&1 | Out-String }
            elseif ($Style -eq 'mta') { $text = & $pwsh -NoProfile -MTA -Command "& '$($script:Live)' $call" 2>&1 | Out-String }
            else { $text = & $pwsh -NoProfile -STA -File $script:Live -Server $script:Refused -Mailbox alex@contoso.com -WorkFolder $dir 2>&1 | Out-String }
            [pscustomobject]@{ Text = $text; Exit = $LASTEXITCODE; Dir = $dir }
        }
    }
    It 'started at the top level of a process, called with & from another script, or in a thread that is not single-threaded, it reaches the connection (here refused on the local computer) and never loses a function of the console' -ForEach @(@{ Style = 'top' }, @{ Style = 'file' }, @{ Style = 'mta' }) {
        $r = & $script:RunLive $Style "style-$Style"
        $r.Text | Should -Not -Match 'Start-MbtGuiWork|n.est pas reconnu|is not recognized'
        $r.Text | Should -Match 'FAIL'
        $r.Exit | Should -Be 1 -Because $r.Text
        Test-Path -LiteralPath (Join-Path $r.Dir 'live-report.json') | Should -BeTrue
    }
    It 'a credential given to a script that starts itself again goes through a protected file that is deleted, and the password is never printed' {
        $before = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'mbt-live-*.clixml' -ErrorAction SilentlyContinue).Count
        $r = & $script:RunLive 'file' 'credential' -WithCredential
        $r.Text | Should -Not -Match 'Start-MbtGuiWork|not-a-real-password'
        $r.Exit | Should -Be 1 -Because $r.Text
        @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'mbt-live-*.clixml' -ErrorAction SilentlyContinue).Count | Should -Be $before
    }
}

Describe 'Exchange Server source: the browse' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
        $script:Browse = @{ Mode = 'Browse'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; StorePath = (Join-Path $script:Tmp 'no-store') }
    }
    It 'shows the tree with the count and the size of each folder' {
        $text = Invoke-Entry $script:Browse
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'browsing the Primary mailbox EWS:alex@contoso\.com \(Exchange Web Services of the Exchange Server mail\.contoso\.com\)'
        $text | Should -Match 'source: Exchange Web Services'
        $text | Should -Match 'Inbox\s+4 item\(s\)\s+\d+(\.\d+)? (B|KiB)'
        $text | Should -Match 'Projects\s+2 item\(s\)'
        $text | Should -Not -Match 'unknown'
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'lists the rows of a folder in the order asked, with subject, sender and date' {
        $text = Invoke-Entry ($script:Browse + @{ Folder = 'inbox'; Top = 10; Sort = 'SubjectAscending' })
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'folder Inbox: 4 item\(s\)'
        $order = [regex]::Matches($text, '(?m)^\s+\d+\s+\S+.*?(April|Draft|February|March)') | ForEach-Object { $_.Groups[1].Value }
        ($order -join ',') | Should -Be 'April,Draft,February,March'
        $text | Should -Match 'Adele Vance'
        $newest = Invoke-Entry ($script:Browse + @{ Folder = 'Inbox'; Top = 1; Sort = 'ReceivedDescending' })
        $newest | Should -Match 'April'
        $newest | Should -Not -Match 'February'
        $newest | Should -Match '1 of 4 item\(s\) shown'
    }
    It 'previews an item: the header, the text of the body, the attachments' {
        $text = Invoke-Entry ($script:Browse + @{ Folder = 'Inbox'; Top = 10; Sort = 'ReceivedAscending'; ItemId = '1' })
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'Subject\s+: February'
        $text | Should -Match 'From\s+: Adele Vance <adele\.vance@contoso\.com>'
        $text | Should -Match 'To\s+: Alex Wilber <alex@contoso\.com>'
        $text | Should -Match 'Body\s+: Hello Alex, this is the body of the February message\.'
        $text | Should -Match 'Attachment : plan\.xlsx \(file, 4\.0 KiB\)'
    }
    It 'browses Recoverable Items by their path, and the archive with -Mailbox' {
        $text = Invoke-Entry ($script:Browse + @{ Folder = 'Recoverable Items/Deletions'; Top = 10 })
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'Deleted one'
        $text | Should -Match 'Deleted two'
        $archive = Invoke-Entry ($script:Browse + @{ Mailbox = 'archive' })
        $archive | Should -Match 'browsing the Archive mailbox EWS:alex@contoso\.com#archive'
        $archive | Should -Match 'Old mail\s+2 item\(s\)'
    }
    It 'a selection made on the server is exported from the server, and only with -SourceServer' {
        $file = Join-Path $script:Tmp 'selection-inbox.json'
        $text = Invoke-Entry ($script:Browse + @{ Folder = 'Inbox'; IncludeSubfolders = $true; SaveSelection = $file })
        $global:MbtEntryExit | Should -Be 0 -Because $text
        (Get-Content -LiteralPath $file -Raw | ConvertFrom-Json).MailboxId | Should -Be 'EWS:alex@contoso.com'
        $p = New-Paths 'selected'
        $export = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; SelectionFile = $file } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $export
        Get-StoreItemCount $p.StorePath $script:AlexId | Should -Be 6
        $export | Should -Match 'selection .*: 1 entry for the Primary mailbox EWS:alex@contoso\.com'
        # another mailbox than the selection's, no server, an Exchange Online mailbox
        { Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = 'adele@contoso.com'; SelectionFile = $file } + (New-Paths 'selected2')) } | Should -Throw '*is not the mailbox of the selection*'
        { Invoke-Entry (@{ Mode = 'Export'; SelectionFile = $file; UserPrincipalName = $script:Me; TenantId = $script:Tenant; ClientId = '11111111-2222-3333-4444-555555555555' } + (New-Paths 'selected3')) } | Should -Throw '*names a mailbox of an Exchange Server*give -SourceServer*'
    }
}

Describe 'Exchange Server source: the EML files of the live mailbox' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'writes the messages as .eml files from the MIME content of the server, with the period of the received date' {
        $out = Join-Path $script:Tmp 'eml'
        $text = Invoke-Entry @{ Mode = 'ExportEml'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; EmlPath = $out; EmlSource = 'live'; ReceivedFrom = '2026-02-01'; ReceivedTo = '2026-03-31'; StorePath = (Join-Path $script:Tmp 'eml-store') }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $files = @(Get-ChildItem -LiteralPath $out -Recurse -Filter *.eml)
        # Inbox: February, March; the draft has no received date and is kept; Projects: the one of March
        $files.Count | Should -Be 4
        (Get-Content -LiteralPath $files[0].FullName -Raw) | Should -Match 'Subject:'
        $text | Should -Match 'Exchange Web Services, MIME content'
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
}

Describe 'Exchange Server source: the copy' {
    BeforeAll {
        # an empty mailbox of an Exchange Server: its Inbox only
        function New-EmptyExchangeService([string]$Name, [string]$Address = 'alex@contoso.com') {
            $svc = [MailboxTransfer.Tests.FakeEwsService]::new()
            $svc.Name = $Name
            $null = $svc.AddMailbox($Address)
            $null = $svc.AddFolder($Address, "T-INBOX-$Name", 'Inbox', $null, 'IPF.Note', 'inbox')
            $null = $svc.AddMailbox("$Address#archive")
            return $svc
        }
        function Get-ServicePaths($svc, [string]$Key) { @($svc.FoldersOf($Key) | Where-Object { -not $_.Hidden } | ForEach-Object { $svc.PathOf($Key, $_.Id) } | Sort-Object) }
    }
    BeforeEach {
        $script:Svc = New-ExchangeService
        $script:Target = New-EmptyExchangeService 'mail2.contoso.com'
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc; 'mail2.contoso.com' = $script:Target }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'the title of a job names the Exchange Server of each side that is on one, in the status of the job and in the list of jobs that Continue reads' {
        $findJob = { param($text) $name = [regex]::Match($text, '(?m)^\s*\S\s+Job\s+(\S+)').Groups[1].Value; @(Get-MbtJobListing -WorkFolder $script:Work -FinishedLimit 400 | ForEach-Object { @($_.Unfinished) + @($_.Finished) } | Where-Object { $_.Name -eq $name -or $_.JobId -eq $name })[0] }
        $export = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + (New-Paths 'title-export'))
        $global:MbtEntryExit | Should -Be 0 -Because $export
        $job = & $findJob $export
        $job | Should -Not -BeNullOrEmpty -Because $export
        $job.Title | Should -Be 'Export - alex@contoso.com (Exchange Server mail.contoso.com)'
        $job.Source | Should -Match 'Exchange Server mail\.contoso\.com'
        $copy = Invoke-Entry (@{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; TargetServer = 'mail2.contoso.com'; TargetMailboxId = $script:Alex; TargetRoot = 'Title check' } + (New-Paths 'title-copy'))
        $global:MbtEntryExit | Should -Be 0 -Because $copy
        $job = & $findJob $copy
        $job | Should -Not -BeNullOrEmpty -Because $copy
        $job.Title | Should -Be 'Copy - alex@contoso.com (Exchange Server mail.contoso.com) to alex@contoso.com (Exchange Server mail2.contoso.com)'
    }
    It 'copies an Exchange Server mailbox into a mailbox of another Exchange Server, and never creates an item twice' {
        $args2 = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; TargetServer = 'mail2.contoso.com'; TargetMailboxId = $script:Alex; TargetRoot = 'From the old server' } + (New-Paths 'copy-ews')
        $text = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'Server from\s+Exchange Server https://mail\.contoso\.com'
        $text | Should -Match 'Server to\s+Exchange Server https://mail2\.contoso\.com'
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
        $script:Target.ItemsOf('alex@contoso.com').Count | Should -Be 7
        $paths = Get-ServicePaths $script:Target 'alex@contoso.com'
        $paths | Should -Contain 'From the old server/Inbox'
        $paths | Should -Contain 'From the old server/Inbox/Projects'
        $paths | Should -Contain 'From the old server/Calendar'
        # the source is only read: every request to it is a read
        @($script:Svc.Requests | Where-Object { $_.Operation -in 'UploadItems', 'CreateFolder' }).Count | Should -Be 0
        $again = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $again
        $again | Should -Match 'the export half is already complete'
        $script:Target.ItemsOf('alex@contoso.com').Count | Should -Be 7
        $script:Svc.ItemsOf('alex@contoso.com').Count | Should -Be 10
    }
    It 'copies the Primary and the Archive together, with the layout' {
        $args2 = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Mailbox = 'All'; TargetServer = 'mail2.contoso.com'; TargetMailboxId = $script:Alex; TargetLayout = 'Mirror'; TargetRoot = 'Primary of Alex'; TargetArchiveRoot = 'Archive of Alex' } + (New-Paths 'copy-all')
        $text = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $script:Target.ItemsOf('alex@contoso.com').Count | Should -Be 7
        $script:Target.ItemsOf('alex@contoso.com#archive').Count | Should -Be 2
        Get-ServicePaths $script:Target 'alex@contoso.com#archive' | Should -Contain 'Archive of Alex/Old mail'
    }
    It 'plans a copy without reading or writing, and names both servers and both accounts' {
        $args2 = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; TargetServer = 'mail2.contoso.com'; TargetMailboxId = $script:Alex; TargetRoot = 'From the old server'; WhatIf = $true } + (New-Paths 'copy-plan')
        $text = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'reads the Exchange Server mail\.contoso\.com as the account running the tool, by Impersonation; writes into the Exchange Server mail2\.contoso\.com'
        $text | Should -Match 'read:  the Primary mailbox alex@contoso\.com'
        $script:Target.ItemsOf('alex@contoso.com').Count | Should -Be 0
        @($script:Target.Requests | Where-Object { $_.Operation -in 'UploadItems', 'CreateFolder' }).Count | Should -Be 0
    }
    It 'refuses the same mailbox of the same server, allows the same address on another server' {
        $same = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; TargetServer = 'MAIL.contoso.com'; TargetMailboxId = 'ALEX@contoso.com' } + (New-Paths 'copy-same')
        { Invoke-Entry $same } | Should -Throw '*same mailbox location*'
        $script:Svc.Requests.Count | Should -Be 0
    }
    It 'imports a store read from an Exchange Server into another Exchange Server, Recoverable Items into the folder of the restored items' {
        $p = New-Paths 'import-ews'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; IncludeRecoverableItems = $true } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text = Invoke-Entry @{ Mode = 'Import'; StorePath = $p.StorePath; TempPath = $p.TempPath; TargetServer = 'mail2.contoso.com'; MailboxId = $script:Alex; TargetRoot = 'Imported' }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $script:Target.ItemsOf('alex@contoso.com').Count | Should -Be 10
        $paths = Get-ServicePaths $script:Target 'alex@contoso.com'
        $paths | Should -Contain 'Imported/Inbox/Projects'
        @($paths | Where-Object { $_ -like 'Imported/Restored deleted items*' }).Count | Should -BeGreaterThan 0
        @($paths | Where-Object { $_ -like '*Recoverable Items*' }).Count | Should -Be 0
    }
}

Describe 'Exchange Server source: a copy into Exchange Online' {
    BeforeAll {
        function New-OnlineService {
            $svc = [MailboxTransfer.Tests.FakeMailboxService]::new()
            $null = $svc.AddMailbox($script:Dst)
            $null = $svc.AddFolder($script:Dst, 'D-INBOX', 'Inbox')
            return $svc
        }
        function Get-GraphPaths($svc, $mailbox) {
            $folders = $svc.FoldersOf($mailbox)
            $byId = @{}; foreach ($f in $folders) { $byId[$f.Id] = $f }
            @($folders | ForEach-Object { $p = $_.Name; $c = $_; while ($byId.ContainsKey($c.ParentId)) { $c = $byId[$c.ParentId]; $p = "$($c.Name)/$p" }; $p } | Sort-Object)
        }
    }
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        $script:Online = New-OnlineService
        $global:MbtOnline = $script:Online
        $global:MbtEntryFactory = {
            $o = [MailboxTransfer.GraphOptions]::new(); $o.DelayScale = 0; $o.UseJitter = $false
            [MailboxTransfer.GraphClient]::new([MailboxTransfer.Tests.FixedToken]::Provider, $o, $global:MbtOnline)
        }
        Mock Connect-MbtGraph {
            $session = Set-MbtSession -Graph (& $global:MbtEntryFactory)
            $session.Token = [pscustomobject]@{
                Account = 'adele.vance@contoso.com'; Name = 'Adele Vance'; TenantId = '1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d'; AppId = '1a2b3c02-5e7f-4a1b-9c2d-3e4f5a6b7c8d'
                Audience = 'https://graph.microsoft.com'; Scopes = @('MailboxFolder.ReadWrite', 'MailboxItem.Read', 'MailboxItem.ImportExport'); ExpiresOn = [DateTimeOffset]::UtcNow.AddHours(1)
            }
            return $session
        }
    }
    AfterAll { Remove-Variable -Name MbtOnline -Scope Global -ErrorAction SilentlyContinue }
    It 'reads the Exchange Server with EWS and writes Exchange Online with Microsoft Graph, signed in as the target account only' {
        $args2 = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; UserPrincipalName = $script:Me; PrimaryMailboxId = $script:Dst; TargetRoot = 'From Exchange Server' } + (New-Paths 'copy-online')
        $text = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $text
        # the same address in Exchange Online and on the Exchange Server are two mailboxes: no refusal
        $text | Should -Not -Match 'same mailbox location'
        $text | Should -Match 'signing in as adele\.vance@contoso\.com'
        $text | Should -Match 'Exchange\s+Exchange Server https://mail\.contoso\.com'
        Should -Invoke Connect-MbtGraph -Times 1 -Exactly
        $script:Online.ItemsOf($script:Dst).Count | Should -Be 7
        $paths = Get-GraphPaths $script:Online $script:Dst
        $paths | Should -Contain 'From Exchange Server/Inbox/Projects'
        $paths | Should -Contain 'From Exchange Server/Calendar'
        # the server is read only, the cloud is written by Graph only
        @($script:Svc.Requests | Where-Object { $_.Operation -in 'UploadItems', 'CreateFolder' }).Count | Should -Be 0
        $again = Invoke-Entry $args2
        $global:MbtEntryExit | Should -Be 0 -Because $again
        $script:Online.ItemsOf($script:Dst).Count | Should -Be 7
    }
    It 'a delegated sign-in still writes into its own mailbox only' {
        $args2 = @{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; UserPrincipalName = $script:Me; TargetMailboxId = 'someone.else@contoso.com' } + (New-Paths 'copy-other')
        { Invoke-Entry $args2 } | Should -Throw '*writes into the mailbox of the signed-in account only*'
    }
    It 'imports a store read from an Exchange Server into Exchange Online, the folders by their names' {
        $p = New-Paths 'import-online'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text = Invoke-Entry @{ Mode = 'Import'; StorePath = $p.StorePath; TempPath = $p.TempPath; UserPrincipalName = $script:Me; PrimaryMailboxId = $script:Dst; TargetRoot = 'Restored' }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $script:Online.ItemsOf($script:Dst).Count | Should -Be 7
        Get-GraphPaths $script:Online $script:Dst | Should -Contain 'Restored/Inbox/Projects'
    }
}

Describe 'Exchange Server source: the batches' {
    BeforeEach {
        $script:Svc = New-ExchangeService
        Use-ExchangeServers @{ 'mail.contoso.com' = $script:Svc }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It 'checks the CSV file of an export batch of Exchange Server mailboxes, whatever the Location, and signs in to nothing' {
        $csv = Join-Path $script:Tmp 'mailboxes.csv'
        Set-Content -LiteralPath $csv -Value "UserPrincipalName,Location`nalex@contoso.com,Both`nadele.vance@contoso.com,Archive" -Encoding utf8
        $text = Invoke-Entry @{ Mode = 'Export'; MailboxCsv = $csv; SourceServer = 'mail.contoso.com'; StorePath = (Join-Path $script:Tmp 'batch-stores'); BatchName = 'ExchangeWave1'; WhatIf = $true }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'the file is valid'
        $text | Should -Match 'alex@contoso\.com'
        $script:Svc.Requests.Count | Should -Be 0
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'checks the CSV file of a batch of copies from an Exchange Server into Exchange Online: the same address is two mailboxes, the target is the signed-in account' {
        $csv = Join-Path $script:Tmp 'copies.csv'
        Set-Content -LiteralPath $csv -Value "SourceAddress,SourceLocation,TargetAddress`nalex@contoso.com,All,adele.vance@contoso.com" -Encoding utf8
        $text = Invoke-Entry @{ Mode = 'Copy'; MailboxCsv = $csv; SourceServer = 'mail.contoso.com'; UserPrincipalName = $script:Me; TargetRoot = 'Copied'; StorePath = (Join-Path $script:Tmp 'batch-copy-stores'); BatchName = 'ExchangeCopy1'; WhatIf = $true }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'the file is valid'
        $text | Should -Match 'alex@contoso\.com \(All\)'
        $other = Join-Path $script:Tmp 'copies2.csv'
        Set-Content -LiteralPath $other -Value "SourceAddress,TargetAddress`nalex@contoso.com,someone.else@contoso.com" -Encoding utf8
        $refused = Invoke-Entry @{ Mode = 'Copy'; MailboxCsv = $other; SourceServer = 'mail.contoso.com'; UserPrincipalName = $script:Me; StorePath = (Join-Path $script:Tmp 'batch-copy-stores2'); BatchName = 'ExchangeCopy2'; WhatIf = $true }
        $global:MbtEntryExit | Should -Be 1
        $refused | Should -Match 'someone\.else@contoso\.com is not the signed-in account'
        $script:Svc.Requests.Count | Should -Be 0
    }
    It 'a batch of copies between two Exchange Servers needs no sign-in at all' {
        $csv = Join-Path $script:Tmp 'copies3.csv'
        Set-Content -LiteralPath $csv -Value "SourceAddress,TargetAddress`nalex@contoso.com,alex@contoso.com" -Encoding utf8
        $text = Invoke-Entry @{ Mode = 'Copy'; MailboxCsv = $csv; SourceServer = 'mail.contoso.com'; TargetServer = 'mail2.contoso.com'; StorePath = (Join-Path $script:Tmp 'batch-copy-stores3'); BatchName = 'ExchangeCopy3'; WhatIf = $true }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'each line of a batch is an ordinary job that names the server and its access, never a password' {
        $option = @{ AppOnly = $false; SignInUser = ''; OnPremisesSource = $true; OnPremises = $false; Pass = @{ SourceServer = 'https://mail.contoso.com/EWS/Exchange.asmx'; SourceAccess = 'FullAccess' } }
        $job = [pscustomobject]@{ Folder = (Join-Path $script:Tmp 'job'); EventsPath = (Join-Path $script:Tmp 'job\events.jsonl'); StopPath = (Join-Path $script:Tmp 'job\stop.request'); Id = 'export-ab12' }
        $row = [pscustomobject]@{ upn = 'alex@contoso.com'; location = 'Both'; selection = ''; store = (Join-Path $script:Tmp 'store-row'); output = '' }
        $a = @(Get-MbtBatchChildArgument -Row $row -Option $option -Job $job -BatchId 'wave1')
        $a[($a.IndexOf('-UserPrincipalName') + 1)] | Should -Be 'alex@contoso.com'
        $a[($a.IndexOf('-Mailbox') + 1)] | Should -Be 'All'
        $a[($a.IndexOf('-SourceServer') + 1)] | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
        $a[($a.IndexOf('-SourceAccess') + 1)] | Should -Be 'FullAccess'
        $a | Should -Not -Contain '-SourceCredential'
        $a | Should -Not -Contain '-MailboxId'
        $copy = @{ upn = 'adele.vance@contoso.com'; sourceUpn = 'alex@contoso.com'; location = 'Primary'; sourceLocation = 'All'; layout = 'Mirror'; targetRoot = 'Copied'; selection = ''; store = (Join-Path $script:Tmp 'store-copy') }
        $option2 = @{ AppOnly = $false; SignInUser = 'adele.vance@contoso.com'; OnPremisesSource = $true; OnPremises = $false; Pass = @{ SourceServer = 'https://mail.contoso.com/EWS/Exchange.asmx' } }
        $c = @(Get-MbtBatchChildArgument -Row $copy -Option $option2 -Job $job -BatchId 'wave2' -Mode Copy)
        $c[($c.IndexOf('-MailboxId') + 1)] | Should -Be 'alex@contoso.com'
        $c[($c.IndexOf('-UserPrincipalName') + 1)] | Should -Be 'adele.vance@contoso.com'
        $c[($c.IndexOf('-SourceServer') + 1)] | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
        $c | Should -Not -Contain '-TargetMailboxId'
    }
}
