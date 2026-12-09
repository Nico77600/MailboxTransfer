#Requires -Version 7.6
# An Exchange Server (on-premises) as the target of an import or a copy (-TargetServer, EWS). Nothing here contacts a server: the address
# rules, the mailbox ids, the meaning of the EWS response codes for the jobs, the refusals of the command line before any sign-in, and the
# command the console builds for it.
BeforeAll {
    $script:Root = Join-Path (Split-Path $PSScriptRoot -Parent) 'package'
    $script:Entry = Join-Path $script:Root 'Invoke-MailboxTransfer.ps1'
    . (Join-Path $PSScriptRoot 'support\Import-StoreEngine.ps1')
    Import-StoreEngine -PackageRoot $script:Root -WithTestSupport

    # the entry script in a child process, as an operator runs it: the message it stops with (the first error), never a sign-in
    function Invoke-Entry([string[]]$Arguments) {
        $work = Join-Path ([IO.Path]::GetTempPath()) ('mbt-exchange-tests-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $work
        try {
            $out = & pwsh -NoProfile -NonInteractive -Command "try { & '$($script:Entry)' $($Arguments -join ' ') -DevelopmentMode -NoPrompt -WorkFolder '$work' *>`$null } catch { 'STOPPED: ' + `$_.Exception.Message }" 2>&1 | Out-String -Width 400
            return ($out -replace '\x1b\[[0-9;]*m', '' -replace '\s+', ' ')
        }
        finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

Describe 'Exchange Server target: addresses and mailbox ids' {
    It 'takes a server name or an EWS URL, and refuses http' {
        [MailboxTransfer.EwsOptions]::NormalizeUrl('mail.contoso.com') | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
        [MailboxTransfer.EwsOptions]::NormalizeUrl('https://mail.contoso.com/EWS/Exchange.asmx') | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
        { [MailboxTransfer.EwsOptions]::NormalizeUrl('http://mail.contoso.com') } | Should -Throw '*https only*'
    }
    It 'names a mailbox by its address, its archive with #archive' {
        $primary = ConvertTo-MbtExchangeMailboxId -Address 'Alex.Wilber@contoso.com'
        $archive = ConvertTo-MbtExchangeMailboxId -Address 'alex.wilber@contoso.com' -Mailbox Archive
        $primary | Should -BeLike 'EWS:*@contoso.com'
        $archive | Should -BeLike 'EWS:*#archive'
        Test-MbtExchangeMailboxId $primary | Should -BeTrue
        Test-MbtExchangeMailboxId 'MBX:99999999-8888-7777-6666-555555555555@1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d' | Should -BeFalse
        [MailboxTransfer.EwsMailbox]::IsArchive($archive) | Should -BeTrue
        [MailboxTransfer.EwsMailbox]::Address($archive) | Should -Be 'alex.wilber@contoso.com'
    }
}

Describe 'Exchange Server target: what an EWS response code means for a job' {
    It 'a refused item was not created, a right missing stops the job, an internal error may have created it' {
        [MailboxTransfer.EwsClient]::StatusFor('ErrorImpersonateUserDenied') | Should -Be 403
        [MailboxTransfer.EwsClient]::StatusFor('ErrorQuotaExceeded') | Should -Be 403
        [MailboxTransfer.EwsClient]::StatusFor('ErrorNonExistentMailbox') | Should -Be 404
        [MailboxTransfer.EwsClient]::StatusFor('ErrorFolderExists') | Should -Be 409
        [MailboxTransfer.EwsClient]::StatusFor('ErrorMessageSizeExceeded') | Should -Be 413
        [MailboxTransfer.EwsClient]::StatusFor('ErrorServerBusy') | Should -Be 503
        [MailboxTransfer.EwsClient]::StatusFor('ErrorInvalidPropertyValue') | Should -Be 400
        [MailboxTransfer.EwsClient]::StatusFor('ErrorInternalServerError') | Should -Be 500
        [MailboxTransfer.EwsClient]::StatusFor('') | Should -Be 500
    }
}

Describe 'Exchange Server target: the command line refuses before any sign-in' {
    It '<Name>' -ForEach @(
        @{ Name = '-TargetAccess without -TargetServer'; Arguments = @('-Mode', 'Import', '-TargetAccess', 'FullAccess'); Expected = '*-TargetAccess goes with -TargetServer*' }
        @{ Name = 'a mode that cannot write into an Exchange Server'; Arguments = @('-Mode', 'Export', '-TargetServer', 'mail.contoso.com'); Expected = '*belongs to -Mode Import, ImportPst, ImportEml and Copy*' }
        @{ Name = 'an import without the address of the mailbox'; Arguments = @('-Mode', 'Import', '-TargetServer', 'mail.contoso.com'); Expected = '*name the mailbox to write into by its SMTP address*' }
        @{ Name = 'a copy without the address of the target'; Arguments = @('-Mode', 'Copy', '-TargetServer', 'mail.contoso.com', '-UserPrincipalName', 'adele.vance@contoso.com'); Expected = '*-TargetMailboxId alex@contoso.com*' }
        @{ Name = 'an auxiliary archive'; Arguments = @('-Mode', 'Import', '-TargetServer', 'mail.contoso.com', '-MailboxId', 'alex@contoso.com', '-Mailbox', 'AuxArchive'); Expected = '*has a Primary and an Archive*' }
        @{ Name = 'an Exchange Online mailbox id'; Arguments = @('-Mode', 'ImportPst', '-TargetServer', 'mail.contoso.com', '-MailboxId', 'alex@contoso.com', '-PrimaryMailboxId', 'MBX:99999999-8888-7777-6666-555555555555@1a2b3c01-5e7f-4a1b-9c2d-3e4f5a6b7c8d'); Expected = '*-PrimaryMailboxId is an Exchange Online id*' }
        @{ Name = 'the Exchange Online conversion of .eml files'; Arguments = @('-Mode', 'ImportEml', '-TargetServer', 'mail.contoso.com', '-MailboxId', 'alex@contoso.com', '-MimeConversion', 'Exchange'); Expected = '*not available for an Exchange Server target*' }
        @{ Name = 'an http address'; Arguments = @('-Mode', 'Import', '-TargetServer', 'http://mail.contoso.com', '-MailboxId', 'alex@contoso.com'); Expected = '*https only*' }
    ) {
        Invoke-Entry $Arguments | Should -BeLike $Expected
    }
}

Describe 'Exchange Server target: the command the console builds' {
    BeforeAll {
        foreach ($f in 'Core', 'Run', 'Jobs') { . (Join-Path $script:Root "module\MailboxTransfer.Gui.$f.ps1") }
        $script:Gui = @{ Engine = [pscustomobject]@{ SignInSettings = { [pscustomobject]@{ TenantId = 'contoso.onmicrosoft.com'; ClientId = '11111111-2222-3333-4444-555555555555'; AppTenantId = ''; AppClientId = ''; CertificateThumbprint = '' } } } }
        $script:State = @{ Task = 'import'; Mailbox = 'adele.vance@contoso.com'; Shared = ''; ImShared = ''; ImDest = 'onprem'; ExServer = 'mail.contoso.com'; ExAddress = 'alex.wilber@contoso.com'; ExAccess = 'FullAccess'
            ImSrc = 'pst'; ImPath = 'D:\PST\archive-2019.pst'; TgtLoc = 'Archive'; TgtMode = 'new'; TgtName = 'Imported archive'; Mapping = ''; Conc = 4; Tries = 3; Retry = 2; Reconcile = 5; Awake = $false
            AuthMode = 'user'; TenantId = ''; ClientId = ''; AppTenant = ''; AppClient = ''; AppThumb = ''; PrimaryIdValue = ''; ArchiveIdValue = ''; Changed = @{} }
        $script:Job = @{ Id = 'job-1'; Folder = 'D:\MailboxTransfer\jobs\j1'; EventsPath = 'D:\MailboxTransfer\jobs\j1\events.jsonl'; StopPath = 'D:\MailboxTransfer\jobs\j1\stop.request'
            StorePath = ''; SelectionFiles = @(); JobName = 'import-ab12'; FolderFile = $null; ItemsFile = $null }
    }
    It 'names the server, the access and the address, and no Microsoft 365 sign-in' {
        $a = @(@(Get-MbtGuiCommand -Task import -S $script:State -Job $script:Job)[0].Arguments)
        $a[[array]::IndexOf($a, '-TargetServer') + 1] | Should -Be 'mail.contoso.com'
        $a[[array]::IndexOf($a, '-TargetAccess') + 1] | Should -Be 'FullAccess'
        $a[[array]::IndexOf($a, '-MailboxId') + 1] | Should -Be 'alex.wilber@contoso.com'
        $a[[array]::IndexOf($a, '-Mailbox') + 1] | Should -Be 'Archive'
        foreach ($cloud in '-UserPrincipalName', '-TenantId', '-ClientId', '-AppOnly', '-PrimaryMailboxId', '-ArchiveMailboxId') { $a | Should -Not -Contain $cloud }
    }
    It 'every parameter of that command is a parameter of the entry script' {
        $known = (Get-Command $script:Entry).Parameters.Keys
        foreach ($p in @(@(Get-MbtGuiCommand -Task import -S $script:State -Job $script:Job)[0].Arguments | Where-Object { $_ -like '-*' })) { $known | Should -Contain $p.TrimStart('-') }
    }
    It 'an import into Exchange Online is built as before' {
        $s = $script:State.Clone(); $s.ImDest = 'cloud'
        $a = @(@(Get-MbtGuiCommand -Task import -S $s -Job $script:Job)[0].Arguments)
        $a | Should -Contain '-UserPrincipalName'
        $a | Should -Not -Contain '-TargetServer'
    }
}

Describe 'Exchange Server target: the password of -TargetCredential is never written' {
    It 'a credential is left out of a recorded value, like a secure string' {
        . (Join-Path $script:Root 'module\MailboxTransfer.JobFolders.ps1')
        $credential = [pscredential]::new('CONTOSO\svc-mailboxtransfer', (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force))
        ConvertTo-MbtCliValue $credential | Should -BeNullOrEmpty
    }
}
