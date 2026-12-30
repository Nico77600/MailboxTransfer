#Requires -Version 7.6
# Console: the command line shown on the Verify and Next steps pages. Only what is a choice of the operator, nothing of the plumbing of the console, no value that is
# the default, runnable as it is, and the same result as the run. No window, nothing contacts the cloud.
BeforeAll {
    $script:Package = Join-Path (Split-Path $PSScriptRoot -Parent) 'package'
    $script:Entry = Join-Path $script:Package 'Invoke-MailboxTransfer.ps1'
    foreach ($f in 'Core', 'Run', 'Jobs', 'Pages.Many') { . (Join-Path $script:Package "module\MailboxTransfer.Gui.$f.ps1") }
    # the configuration file of this machine, as the engine reads it: the tenant and the application, and the application that signs in with a certificate
    $script:FileTenant = 'contoso.onmicrosoft.com'; $script:FileClient = '11111111-2222-3333-4444-555555555555'
    $script:FileAppTenant = 'example.onmicrosoft.com'; $script:FileAppClient = '22222222-2222-3333-4444-555555555555'; $script:FileThumb = 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678'
    $script:Gui = @{ Engine = [pscustomobject]@{ SignInSettings = { [pscustomobject]@{ TenantId = $script:FileTenant; ClientId = $script:FileClient; AppTenantId = $script:FileAppTenant; AppClientId = $script:FileAppClient; CertificateThumbprint = $script:FileThumb } } } }

    function New-TestState {
        @{ Task = 'export'; Mailbox = 'adele.vance@contoso.com'; Shared = ''; ImShared = ''; Dest = 'pst'; OutFolder = 'D:\Exports\adele'; OutName = 'adele.pst'; SplitGB = 50; CheckEach = $true; SepAux = $false; Conc = 4; Tries = 3; Retry = 2; Reconcile = 5; Awake = $false
            ImSrc = 'pst'; ImPath = 'D:\PST\archive-2019.pst'; TgtLoc = 'Primary'; TgtMode = 'new'; TgtName = 'Imported archive'; Mapping = ''; RpPath = 'D:\PST\a.pst'; RpDest = 'D:\PST\a.repaired.pst'; RpLevel = 'Automatic'; RpKeep = $false
            OpPath = 'D:\PST\archive-2019.pst'; AuthMode = 'user'; TenantId = ''; ClientId = ''; AppTenant = ''; AppClient = ''; AppThumb = ''; Changed = @{} }
    }
    function New-TestJob {
        @{ Id = 'job-1'; Folder = 'D:\MailboxTransfer\jobs\20261112-1030-export-ab12'; EventsPath = 'D:\MailboxTransfer\jobs\20261112-1030-export-ab12\events.jsonl'; StopPath = 'D:\MailboxTransfer\jobs\20261112-1030-export-ab12\stop.request'
            StorePath = 'D:\MailboxTransfer\stores\adele.vance@contoso.com'; SelectionFiles = @('D:\MailboxTransfer\selections\export-7b843299.json'); JobName = 'import-ab12'; FolderFile = $null; ItemsFile = $null }
    }
    # a command line as the PowerShell parser reads it: the script, then the parameters with their values
    function ConvertTo-ParameterMap([string]$Line) {
        $errors = $null; $tokens = $null
        $ast = [Management.Automation.Language.Parser]::ParseInput($Line, [ref]$tokens, [ref]$errors)
        $errors | Should -BeNullOrEmpty -Because "the line parses: $Line"
        $command = $ast.Find({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true)
        $map = [ordered]@{}
        $elements = @($command.CommandElements)
        $elements[0].Extent.Text | Should -Be '.\Invoke-MailboxTransfer.ps1'
        for ($i = 1; $i -lt $elements.Count; $i++) {
            $e = $elements[$i]
            if ($e -isnot [Management.Automation.Language.CommandParameterAst]) { continue }
            $value = $null
            if (($i + 1) -lt $elements.Count -and $elements[$i + 1] -isnot [Management.Automation.Language.CommandParameterAst]) { $value = [string]$elements[$i + 1].Value; $i++ }
            $map[$e.ParameterName] = $value
        }
        return $map
    }
    function Get-RunMap($Command) {
        $map = [ordered]@{}
        foreach ($p in (Split-MbtGuiArgument -Argument @($Command.Arguments))) { $map[$p.Name] = $p.Value }
        return $map
    }
}

Describe 'The command line of a task' {
    It 'shows nothing of the plumbing of the console: no silent sign-in, events, stop file, job id, temporary folder, and no path inside the folder of the job' {
        foreach ($task in 'export', 'import', 'repair', 'copy', 'mailcopy') {
            $s = New-TestState; $s.Task = $task
            $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task $task -S $s -Job (New-TestJob)) -S $s
            foreach ($internal in '-NoPrompt', '-EventsFile', '-StopFile', '-JobId', '-TempPath', '-ConfigPath', '-LogFolder', '-DevelopmentMode', '-WhatIf') { $line | Should -Not -Match ([regex]::Escape($internal) + '(\s|$)') -Because "${task}: $internal is the console's own" }
            $line | Should -Not -Match '\\jobs\\' -Because "${task}: the folder of the job is the console's own"
        }
    }
    It 'leaves out every value that is what the script does without it, and keeps the others' {
        $s = New-TestState; $s.Tries = 3; $s.SplitGB = 50
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s
        $line | Should -Not -Match '-Concurrency'; $line | Should -Not -Match '-MaxAttempts'; $line | Should -Not -Match '-PstMaxSizeGB'; $line | Should -Not -Match '-KeepAwake'
        $s.Conc = 2; $s.Tries = 6; $s.SplitGB = 20; $s.Awake = $true
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s
        $line | Should -Match '-Concurrency 2'; $line | Should -Match '-MaxAttempts 6'; $line | Should -Match '-PstMaxSizeGB 20'; $line | Should -Match '-KeepAwake'
        $s = New-TestState; $s.Task = 'import'; $s.TgtLoc = 'Primary'; $s.Reconcile = 5
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task import -S $s -Job (New-TestJob)) -S $s
        $line | Should -Not -Match '-Mailbox '; $line | Should -Not -Match '-ReconcileDelaySeconds'
        $s.TgtLoc = 'Archive'; $s.Reconcile = 10
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task import -S $s -Job (New-TestJob)) -S $s
        $line | Should -Match '-Mailbox Archive'; $line | Should -Match '-ReconcileDelaySeconds 600'
    }
    It 'compares the values without regard to case or to the way a number is written' {
        foreach ($case in @{ Name = 'Mailbox'; Value = 'primary' }, @{ Name = 'Level'; Value = 'AUTOMATIC' }, @{ Name = 'PstMaxSizeGB'; Value = '50.0' }, @{ Name = 'ReconcileDelaySeconds'; Value = '300.00' }) {
            (ConvertTo-MbtGuiShownArgument -Argument @("-$($case.Name)", $case.Value)) | Should -BeNullOrEmpty -Because "$($case.Name) $($case.Value) is the default"
        }
        (ConvertTo-MbtGuiShownArgument -Argument @('-MAILBOX', 'archive')).Value | Should -Be 'archive'
        (ConvertTo-MbtGuiShownArgument -Argument @('-NOPROMPT', '-EVENTSFILE', 'x')) | Should -BeNullOrEmpty
    }
    It 'an export of several locations is one command: one selection file, the PST written by the same command, and nothing to chain' {
        $s = New-TestState
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s
        $line.Split("`n").Count | Should -Be 1
        $line | Should -Be '.\Invoke-MailboxTransfer.ps1 -Mode Export -UserPrincipalName adele.vance@contoso.com -SelectionFile D:\MailboxTransfer\selections\export-7b843299.json -StorePath D:\MailboxTransfer\stores\adele.vance@contoso.com -OutputPst D:\Exports\adele\adele.pst'
        $line | Should -Not -Match 'ExportPst'
    }
    It 'EML files are two lines (the export, then the files written from the store), a store alone is one' {
        $s = New-TestState; $s.Dest = 'eml'
        (ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s).Split("`n").Count | Should -Be 2
        $s.Dest = 'store'
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s
        $line.Split("`n").Count | Should -Be 1
        $line | Should -Not -Match '-OutputPst'
    }
    It 'imports a PST into the archive and repairs a PST as one short line each' {
        $s = New-TestState; $s.Task = 'import'; $s.TgtLoc = 'Archive'; $s.Awake = $true
        (ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task import -S $s -Job (New-TestJob)) -S $s) |
            Should -Be ".\Invoke-MailboxTransfer.ps1 -Mode ImportPst -UserPrincipalName adele.vance@contoso.com -JobName import-ab12 -PstPath D:\PST\archive-2019.pst -Mailbox Archive -TargetRoot 'Imported archive' -KeepAwake"
        $s = New-TestState; $s.Task = 'repair'
        (ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task repair -S $s -Job (New-TestJob)) -S $s) |
            Should -Be '.\Invoke-MailboxTransfer.ps1 -Mode RepairPst -Path D:\PST\a.pst -Destination D:\PST\a.repaired.pst'
    }
    It 'the folders ticked in a PST are named by a file that stays after the job, never one inside the folder of the job' {
        $s = New-TestState; $s.Task = 'import'
        $j = New-TestJob; $j.FolderFile = 'D:\MailboxTransfer\selections\import-1a2b3c4d.folders.txt'
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task import -S $s -Job $j) -S $s
        $line | Should -Match '-FolderFile D:\\MailboxTransfer\\selections\\import-1a2b3c4d\.folders\.txt'
        $base = Get-MbtGuiSelectionBase -WorkFolder 'D:\MailboxTransfer' -Task export -Key 'ABCDEF0123456789'
        $base | Should -Be 'D:\MailboxTransfer\selections\export-abcdef01'
        $folder = Join-Path $TestDrive 'work'
        $job = @{ Folder = (Join-Path $TestDrive 'job'); SelectionBase = (Join-Path $folder 'selections\import-1a2b3c4d') }
        Write-MbtGuiFolderFiles -Job $job -Choice ([pscustomobject]@{ Include = @('Inbox'); Exclude = @('Inbox/*'); Nids = @([uint32]5) })
        $job.FolderFile | Should -Be "$($job.SelectionBase).folders.txt"
        $job.ItemsFile | Should -Be "$($job.SelectionBase).items.txt"
        Get-Content -LiteralPath $job.FolderFile | Should -Be @('+Inbox', '-Inbox/*')
    }
    It 'a value with a space or a quote is quoted so that it is read back as it was' {
        $s = New-TestState; $s.Task = 'import'; $s.TgtName = "Imported Adele's mail 2026-11-12"
        $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task import -S $s -Job (New-TestJob)) -S $s
        (ConvertTo-ParameterMap $line)['TargetRoot'] | Should -Be "Imported Adele's mail 2026-11-12"
    }
    Context 'signing in' {
        It 'as me: the tenant and the application only when they were changed for this run' {
            $s = New-TestState
            $run = (Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]
            ConvertTo-MbtGuiCommandLine -Command @($run) -S $s | Should -Not -Match '-TenantId|-ClientId|-AppOnly|-CertificateThumbprint'
            $s.TenantId = 'CONTOSO.onmicrosoft.com'
            ConvertTo-MbtGuiCommandLine -Command @((Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]) -S $s | Should -Not -Match '-TenantId' -Because 'the case of a tenant is not a change'
            $s.TenantId = 'yourtenant.onmicrosoft.com'; $s.ClientId = '33333333-2222-3333-4444-555555555555'
            $line = ConvertTo-MbtGuiCommandLine -Command @((Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]) -S $s
            $line | Should -Match '-TenantId yourtenant\.onmicrosoft\.com'; $line | Should -Match '-ClientId 33333333-2222-3333-4444-555555555555'
        }
        It 'as the application with the values of the configuration file: -AppOnly, the file gives the rest' {
            $s = New-TestState; $s.AuthMode = 'app'; $s.AppTenant = $script:FileAppTenant.ToUpper(); $s.AppClient = $script:FileAppClient.ToUpper(); $s.AppThumb = ($script:FileThumb.ToLower() -replace '(..)', '$1 ').Trim()
            $run = (Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]
            (Get-RunMap $run).Keys | Should -Contain 'CertificateThumbprint' -Because 'the run gives the values it uses'
            $line = ConvertTo-MbtGuiCommandLine -Command @($run) -S $s
            $line | Should -Match '-AppOnly'
            $line | Should -Not -Match '-CertificateThumbprint|-TenantId|-ClientId'
        }
        It 'as the application with a value changed for this run: that value is on the line, the others still come from the file' {
            $s = New-TestState; $s.AuthMode = 'app'; $s.AppThumb = ('AB' * 20)
            $line = ConvertTo-MbtGuiCommandLine -Command @((Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]) -S $s
            $line | Should -Match "-CertificateThumbprint $('AB' * 20)"
            $line | Should -Not -Match '-AppOnly|-TenantId|-ClientId'
            $s = New-TestState; $s.AuthMode = 'app'; $s.AppClient = '33333333-2222-3333-4444-555555555555'
            $line = ConvertTo-MbtGuiCommandLine -Command @((Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]) -S $s
            $line | Should -Match '-AppOnly'; $line | Should -Match '-ClientId 33333333-2222-3333-4444-555555555555'; $line | Should -Not -Match '-TenantId'
        }
    }
    Context 'the shown line and the run' {
        BeforeAll {
            $script:Cases = foreach ($name in 'export-pst', 'export-store', 'export-eml', 'import-pst', 'import-store', 'import-eml-archive', 'repair', 'copy', 'mailcopy', 'mailcopy-app', 'app', 'export-exchange', 'export-exchange-fullaccess', 'mailcopy-exchange-online', 'mailcopy-exchange-exchange', 'mailcopy-online-exchange') {
                $s = New-TestState; $j = New-TestJob
                switch ($name) {
                    'export-pst' { $s.Conc = 2; $s.Tries = 6; $s.SplitGB = 10; $s.CheckEach = $false; $s.SepAux = $true; $s.Awake = $true; $s.Changed['Retry'] = $true; $s.Retry = 7 }
                    'export-store' { $s.Dest = 'store' }
                    'export-eml' { $s.Dest = 'eml' }
                    'import-pst' { $s.Task = 'import'; $s.TgtLoc = 'Archive'; $s.Reconcile = 10; $j.FolderFile = 'D:\MailboxTransfer\selections\import-1a2b3c4d.folders.txt' }
                    'import-store' { $s.Task = 'import'; $s.ImSrc = 'store'; $s.ImPath = 'D:\Store'; $s.ImShared = 'projects@contoso.com'; $s.TgtMode = 'same' }
                    'import-eml-archive' { $s.Task = 'import'; $s.ImSrc = 'eml'; $s.ImPath = 'D:\eml'; $s.TgtLoc = 'Archive' }
                    'repair' { $s.Task = 'repair'; $s.RpLevel = 'Salvage'; $s.RpKeep = $true }
                    'copy' { $s.Task = 'copy'; $s.CheckEach = $false; $s.SplitGB = 5; $j.FolderFile = 'D:\MailboxTransfer\selections\copy-1a2b3c4d.folders.txt'; $j.ItemsFile = 'D:\MailboxTransfer\selections\copy-1a2b3c4d.items.txt' }
                    'mailcopy' { $s.Task = 'mailcopy'; $s.TgtLoc = 'Archive'; $s.TgtName = 'Copy of projects'; $s.Period = 'between'; $s.ArrFrom = '2026-01-01'; $s.ArrTo = '2026-03-31'; $s.Mapping = 'D:\map.psd1'; $s.Reconcile = 10 }
                    'mailcopy-app' { $s.Task = 'mailcopy'; $s.AuthMode = 'app'; $s.AppThumb = ('EF' * 20); $s.AppClient = '44444444-2222-3333-4444-555555555555'; $s.McTarget = 'adele.vance@contoso.com'; $s.Mailbox = 'projects@contoso.com'; $s.TgtMode = 'same' }
                    'app' { $s.AuthMode = 'app'; $s.AppThumb = ('CD' * 20); $s.AppClient = '33333333-2222-3333-4444-555555555555' }
                    'export-exchange' { $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.Dest = 'pst' }
                    'export-exchange-fullaccess' { $s.SrcKind = 'onprem'; $s.SrcServer = 'https://mail.contoso.com/EWS/Exchange.asmx'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.SrcAccess = 'FullAccess'; $s.Dest = 'store' }
                    'mailcopy-exchange-online' { $s.Task = 'mailcopy'; $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.AuthMode = 'app'; $s.AppThumb = ('EF' * 20); $s.AppClient = '44444444-2222-3333-4444-555555555555'; $s.McTarget = 'adele.vance@contoso.com'; $s.TgtName = 'From the old server' }
                    'mailcopy-exchange-exchange' { $s.Task = 'mailcopy'; $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.McDest = 'onprem'; $s.ExServer = 'mail2.contoso.com'; $s.ExAddress = 'alex.wilber@contoso.com'; $s.ExAccess = 'FullAccess'; $s.TgtName = 'From the old server' }
                    'mailcopy-online-exchange' { $s.Task = 'mailcopy'; $s.McDest = 'onprem'; $s.ExServer = 'mail.contoso.com'; $s.ExAddress = 'adele.vance@contoso.com'; $s.ExAccess = 'Impersonation'; $s.TgtName = 'Copy of projects' }
                }
                @{ Name = $name; S = $s; Job = $j; Task = $s.Task }
            }
            $script:Parameters = (Get-Command $script:Entry).Parameters
        }
        It 'every parameter of the line is a parameter of the script: <Name>' -ForEach @(@{ Name = 'export-pst' }, @{ Name = 'export-store' }, @{ Name = 'export-eml' }, @{ Name = 'import-pst' }, @{ Name = 'import-store' }, @{ Name = 'import-eml-archive' }, @{ Name = 'repair' }, @{ Name = 'copy' }, @{ Name = 'mailcopy' }, @{ Name = 'mailcopy-app' }, @{ Name = 'app' }, @{ Name = 'export-exchange' }, @{ Name = 'export-exchange-fullaccess' }, @{ Name = 'mailcopy-exchange-online' }, @{ Name = 'mailcopy-exchange-exchange' }, @{ Name = 'mailcopy-online-exchange' }) {
            $case = $script:Cases | Where-Object Name -EQ $Name
            $commands = @(Get-MbtGuiCommand -Task $case.Task -S $case.S -Job $case.Job)
            foreach ($line in (ConvertTo-MbtGuiCommandLine -Command $commands -S $case.S).Split("`n")) {
                foreach ($parameter in (ConvertTo-ParameterMap $line).Keys) { $script:Parameters.ContainsKey($parameter) | Should -BeTrue -Because "-$parameter is a parameter of Invoke-MailboxTransfer.ps1" }
            }
        }
        It 'the line read back gives the same parameters and values as the run, minus the plumbing and what is the default: <Name>' -ForEach @(@{ Name = 'export-pst' }, @{ Name = 'export-store' }, @{ Name = 'export-eml' }, @{ Name = 'import-pst' }, @{ Name = 'import-store' }, @{ Name = 'import-eml-archive' }, @{ Name = 'repair' }, @{ Name = 'copy' }, @{ Name = 'mailcopy' }, @{ Name = 'mailcopy-app' }, @{ Name = 'app' }, @{ Name = 'export-exchange' }, @{ Name = 'export-exchange-fullaccess' }, @{ Name = 'mailcopy-exchange-online' }, @{ Name = 'mailcopy-exchange-exchange' }, @{ Name = 'mailcopy-online-exchange' }) {
            $case = $script:Cases | Where-Object Name -EQ $Name
            $commands = @(Get-MbtGuiCommand -Task $case.Task -S $case.S -Job $case.Job)
            $lines = @((ConvertTo-MbtGuiCommandLine -Command $commands -S $case.S).Split("`n"))
            $lines.Count | Should -Be $commands.Count
            for ($i = 0; $i -lt $commands.Count; $i++) {
                $shown = ConvertTo-ParameterMap $lines[$i]
                $expected = [ordered]@{}
                foreach ($p in (Get-RunMap $commands[$i]).GetEnumerator()) {
                    if ($p.Key -in $script:MbtGuiInternalParameter) { continue }
                    if ($null -ne $p.Value -and (Test-MbtGuiDefaultValue $p.Key $p.Value)) { continue }
                    $expected[$p.Key] = $p.Value
                }
                if ($case.Name -in 'app', 'mailcopy-app', 'mailcopy-exchange-online') {
                    # the application of the file: the tenant and the thumbprint come from the configuration, the changed values are on the line
                    $expected.Remove('TenantId'); $expected['CertificateThumbprint'] | Should -Be $(if ($case.Name -eq 'app') { 'CD' * 20 } else { 'EF' * 20 })
                }
                if ($case.Name -in 'app', 'mailcopy-app', 'mailcopy-exchange-online') { $expected.Keys | Should -Contain 'ClientId' }
                @($shown.Keys | Sort-Object) | Should -Be @($expected.Keys | Sort-Object) -Because "$($case.Name): $($lines[$i])"
                foreach ($key in $expected.Keys) { $shown[$key] | Should -Be $expected[$key] -Because "-$key of $($case.Name)" }
            }
        }
        It 'the table of defaults is the one of the parameter block of the script' {
            $errors = $null; $tokens = $null
            $ast = [Management.Automation.Language.Parser]::ParseFile($script:Entry, [ref]$tokens, [ref]$errors)
            foreach ($name in $script:MbtGuiCliDefault.Keys) {
                $parameter = $ast.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq $name }
                $parameter | Should -Not -BeNullOrEmpty -Because "-$name is a parameter"
                $parameter.DefaultValue | Should -Not -BeNullOrEmpty -Because "-$name has a default in the script"
                $text = $parameter.DefaultValue.Extent.Text.Trim("'")
                Test-MbtGuiDefaultValue $name $text | Should -BeTrue -Because "-$name is $text in the script and $($script:MbtGuiCliDefault[$name]) in the table"
            }
        }
        It 'the parameters the console keeps to itself are the ones that only make sense inside the console' {
            $script:MbtGuiInternalParameter | Should -Be @('NoPrompt', 'EventsFile', 'StopFile', 'JobId', 'TempPath', 'ConfigPath', 'LogFolder', 'DevelopmentMode', 'CredentialFromInput')
        }
    }
}

Describe 'The command line of a folder of PST files' {
    It 'a check and a repair name the folder; the results of the check are kept in the work folder, so the repair does not read the files again' {
        $s = New-TestState; $s.Task = 'repair'; $s.RpKind = 'folder'; $s.RpDo = 'check'; $s.RpPath = 'D:\PST'; $s.RpDest = 'E:\PST-repaired'; $s.WorkFolder = 'D:\MailboxTransfer'
        $check = @(Get-MbtGuiCommand -Task repair -S $s -Job (New-TestJob))
        ConvertTo-MbtGuiCommandLine -Command $check -S $s | Should -Be '.\Invoke-MailboxTransfer.ps1 -Mode CheckPst -Path D:\PST'
        $s.RpDo = 'repair'; $s.RpLevel = 'Salvage'; $s.RpKeep = $true
        $repair = @(Get-MbtGuiCommand -Task repair -S $s -Job (New-TestJob))
        ConvertTo-MbtGuiCommandLine -Command $repair -S $s | Should -Be '.\Invoke-MailboxTransfer.ps1 -Mode RepairPst -Path D:\PST -Destination E:\PST-repaired -Level Salvage -KeepDamagedAttachments'
        (Get-RunMap $check[0])['TempPath'] | Should -BeLike 'D:\MailboxTransfer\checks\PST-*'
        (Get-RunMap $repair[0])['TempPath'] | Should -Be (Get-RunMap $check[0])['TempPath']
        $s.RpPath = 'd:\pst'
        (Get-RunMap @(Get-MbtGuiCommand -Task repair -S $s -Job (New-TestJob))[0])['TempPath'] | Should -Be (Get-RunMap $check[0])['TempPath'] -Because 'the case of a path is not another folder'
    }
}

Describe 'The command line of a list of mailboxes' {
    BeforeAll {
        $script:Parameters = (Get-Command $script:Entry).Parameters
        function New-ManyState([string]$What = 'import') {
            $s = New-TestState; $s.Task = 'many'; $s.WorkFolder = 'D:\MailboxTransfer'; $s.MnWhat = $What; $s.MnSrc = 'pst'; $s.MnCsv = 'D:\Lists\wave 1.csv'; $s.MnPlace = 'cloud'; $s.MnServer = ''; $s.MnAccess = 'Impersonation'
            $s.MnLoc = 'Archive'; $s.MnFromLoc = 'Primary'; $s.MnTgtMode = 'new'; $s.MnTgtName = 'Imported PST'; $s.MnDest = 'pst'; $s.MnOut = 'E:\Exports'; $s.MnParallel = 4; $s.MnName = 'Paris office'
            $s.ImAgain = $false; $s.ImSkipTwins = $false; $s.ImRepair = $true; $s.ImNoLimit = $false
            $script:Gui.S = $s; $script:Gui.EntryScript = $script:Entry
            return $s
        }
        function Get-ManyCommand([hashtable]$S, [string]$Resume) { $job = New-MbtGuiManyJob -Name $S.MnName; $job.ResumeMode = $Resume; Get-MbtGuiManyCommand -S $S -Job $job }
    }
    It 'an import names the list, the job, the archive, the folder and how many mailboxes at a time; the stop file and the silence stay in the console' {
        $s = New-ManyState
        $command = Get-ManyCommand $s
        ConvertTo-MbtGuiCommandLine -Command @($command) -S $s |
            Should -Be ".\Invoke-MailboxTransfer.ps1 -Mode ImportPst -MailboxCsv 'D:\Lists\wave 1.csv' -BatchName 'Paris office' -Mailbox Archive -TargetRoot 'Imported PST' -UserPrincipalName adele.vance@contoso.com -ParallelMailboxes 4 -WorkFolder D:\MailboxTransfer"
        $run = Get-RunMap $command
        $run['StopFile'] | Should -Be 'D:\MailboxTransfer\logs\Paris office.stop.request'
        $run.Keys | Should -Contain 'NoPrompt'
    }
    It 'the choices of an import are on the line: imported again, copies skipped, no repair, the same folders, no limit of the archive' {
        $s = New-ManyState; $s.ImAgain = $true; $s.ImSkipTwins = $true; $s.ImRepair = $false; $s.MnTgtMode = 'same'; $s.ImNoLimit = $true
        $map = Get-RunMap (Get-ManyCommand $s)
        foreach ($name in 'ImportAgain', 'SkipDuplicates', 'NoRepair', 'MergeWellKnown') { $map.Keys | Should -Contain $name }
        $map['ArchiveStopGB'] | Should -Be '0'
        $map.Keys | Should -Not -Contain 'TargetRoot'
    }
    It 'an export says where the PST files go and their size; to a store, neither' {
        $s = New-ManyState export; $s.SplitGB = 20
        $map = Get-RunMap (Get-ManyCommand $s)
        @($map['Mode'], $map['Mailbox'], $map['OutputPst'], $map['PstMaxSizeGB']) | Should -Be @('Export', 'Primary', 'E:\Exports', '20')
        $s.MnDest = 'store'
        $map = Get-RunMap (Get-ManyCommand $s)
        $map.Keys | Should -Not -Contain 'OutputPst'; $map.Keys | Should -Not -Contain 'PstMaxSizeGB'
    }
    It 'on an Exchange Server the line names the server and the access, and signs in to nothing in Microsoft 365' {
        foreach ($case in @{ What = 'import'; Server = 'TargetServer'; Access = 'TargetAccess' }, @{ What = 'export'; Server = 'SourceServer'; Access = 'SourceAccess' }) {
            $s = New-ManyState $case.What; $s.MnPlace = 'onprem'; $s.MnServer = 'mail.contoso.com'; $s.MnAccess = 'FullAccess'
            $map = Get-RunMap (Get-ManyCommand $s)
            @($map[$case.Server], $map[$case.Access]) | Should -Be @('mail.contoso.com', 'FullAccess')
            foreach ($name in 'UserPrincipalName', 'CertificateThumbprint', 'TenantId', 'ClientId', 'ArchiveStopGB') { $map.Keys | Should -Not -Contain $name }
        }
    }
    It 'Continue names the job only: it keeps its list, its options and its sign-in' {
        $s = New-ManyState
        ConvertTo-MbtGuiCommandLine -Command @(Get-ManyCommand $s 'ImportPst') -S $s | Should -Be ".\Invoke-MailboxTransfer.ps1 -Mode ImportPst -ResumeBatch 'Paris office' -ParallelMailboxes 4 -WorkFolder D:\MailboxTransfer"
    }
    It 'every parameter of the lines is a parameter of the script' {
        foreach ($what in 'import', 'export') {
            foreach ($source in 'pst', 'store', 'eml') {
                foreach ($place in 'cloud', 'onprem') {
                    foreach ($auth in 'user', 'app') {
                        $s = New-ManyState $what; $s.MnSrc = $source; $s.MnPlace = $place; $s.MnServer = 'mail.contoso.com'; $s.ImAgain = $true; $s.ImSkipTwins = $true; $s.ImRepair = $false; $s.Awake = $true; $s.Tries = 7; $s.Changed['Tries'] = $true; $s.AuthMode = $auth
                        foreach ($name in (Get-RunMap (Get-ManyCommand $s)).Keys) { $script:Parameters.ContainsKey($name) | Should -BeTrue -Because "-$name ($what, $source, $place, $auth) is a parameter of Invoke-MailboxTransfer.ps1" }
                    }
                }
            }
        }
    }
}

Describe 'An Exchange Server (on-premises) as the source of an export or a copy' {
    BeforeAll {
        function New-ExchangeState([string]$Task = 'export') {
            $s = New-TestState; $s.Task = $Task
            $s.SrcKind = 'onprem'; $s.SrcServer = 'mail.contoso.com'; $s.SrcAddress = 'alex.wilber@contoso.com'; $s.SrcAccess = 'Impersonation'; $s.SrcAccount = 'windows'; $s.SrcUser = ''
            $s.McDest = 'cloud'; $s.ExServer = ''; $s.ExAddress = ''; $s.ExAccess = 'Impersonation'; $s.McTarget = ''
            return $s
        }
    }
    It 'an export names the server, the access and the mailbox by its address, and signs in to nothing in Microsoft 365, whatever the sign-in chosen in Setup' {
        $s = New-ExchangeState; $s.AuthMode = 'app'; $s.AppThumb = ('CD' * 20); $s.AppClient = '33333333-2222-3333-4444-555555555555'
        $map = Get-RunMap (Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]
        $map['SourceServer'] | Should -Be 'mail.contoso.com'
        $map['SourceAccess'] | Should -Be 'Impersonation'
        $map['MailboxId'] | Should -Be 'alex.wilber@contoso.com'
        foreach ($name in 'UserPrincipalName', 'CertificateThumbprint', 'TenantId', 'ClientId', 'PrimaryMailboxId', 'ArchiveMailboxId') { $map.Keys | Should -Not -Contain $name }
    }
    It 'the same server is read with Full Access when that is the way chosen, and its https address is kept as typed' {
        $s = New-ExchangeState; $s.SrcAccess = 'FullAccess'; $s.SrcServer = 'https://mail.contoso.com/EWS/Exchange.asmx'
        $map = Get-RunMap (Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]
        $map['SourceAccess'] | Should -Be 'FullAccess'
        $map['SourceServer'] | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
    }
    It 'another account is asked for by the line (Get-Credential) and its password is nowhere in what the console runs' {
        $s = New-ExchangeState; $s.SrcAccount = 'other'; $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'
        $run = (Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob))[0]
        (@($run.Arguments) -join ' ') | Should -Not -Match '(?i)credential|password'
        $line = ConvertTo-MbtGuiCommandLine -Command @($run) -S $s
        $line | Should -Match ([regex]::Escape("-SourceCredential (Get-Credential 'CONTOSO\svc-mailboxtransfer')"))
        $line | Should -Match '-SourceServer mail\.contoso\.com'
        $errors = $null; $tokens = $null
        $null = [Management.Automation.Language.Parser]::ParseInput($line, [ref]$tokens, [ref]$errors)
        $errors | Should -BeNullOrEmpty -Because 'the line parses'
    }
    It 'a copy from an Exchange Server into Microsoft 365 is written by the application for the mailbox that receives; between two Exchange Servers nothing is signed in to' {
        $s = New-ExchangeState 'mailcopy'; $s.AuthMode = 'app'; $s.AppThumb = ('EF' * 20); $s.AppClient = '44444444-2222-3333-4444-555555555555'; $s.McTarget = 'adele.vance@contoso.com'
        $map = Get-RunMap (Get-MbtGuiCommand -Task mailcopy -S $s -Job (New-TestJob))[0]
        $map['SourceServer'] | Should -Be 'mail.contoso.com'; $map['MailboxId'] | Should -Be 'alex.wilber@contoso.com'
        $map['UserPrincipalName'] | Should -Be 'adele.vance@contoso.com'; $map['TargetMailboxId'] | Should -Be 'adele.vance@contoso.com'
        $map['CertificateThumbprint'] | Should -Be ('EF' * 20)
        $s = New-ExchangeState 'mailcopy'; $s.McDest = 'onprem'; $s.ExServer = 'mail2.contoso.com'; $s.ExAddress = 'alex.wilber@contoso.com'; $s.ExAccess = 'FullAccess'
        $map = Get-RunMap (Get-MbtGuiCommand -Task mailcopy -S $s -Job (New-TestJob))[0]
        $map['SourceServer'] | Should -Be 'mail.contoso.com'; $map['TargetServer'] | Should -Be 'mail2.contoso.com'; $map['TargetAccess'] | Should -Be 'FullAccess'; $map['TargetMailboxId'] | Should -Be 'alex.wilber@contoso.com'
        foreach ($name in 'UserPrincipalName', 'CertificateThumbprint', 'TenantId', 'ClientId') { $map.Keys | Should -Not -Contain $name }
    }
    It 'a copy from Exchange Online into an Exchange Server keeps the sign-in of Exchange Online for what is read' {
        $s = New-TestState; $s.Task = 'mailcopy'; $s.McDest = 'onprem'; $s.ExServer = 'mail.contoso.com'; $s.ExAddress = 'adele.vance@contoso.com'; $s.ExAccess = 'Impersonation'; $s.AuthMode = 'app'; $s.AppThumb = ('EF' * 20)
        $map = Get-RunMap (Get-MbtGuiCommand -Task mailcopy -S $s -Job (New-TestJob))[0]
        $map['UserPrincipalName'] | Should -Be 'adele.vance@contoso.com'; $map['TargetServer'] | Should -Be 'mail.contoso.com'; $map['CertificateThumbprint'] | Should -Be ('EF' * 20)
        $map.Keys | Should -Not -Contain 'SourceServer'
    }
    It 'the host of a server is its name, whether it was typed as a name or as the address of Exchange Web Services' {
        Get-MbtGuiServerHost 'mail.contoso.com' | Should -Be 'mail.contoso.com'
        Get-MbtGuiServerHost ' https://Mail.Contoso.com/EWS/Exchange.asmx ' | Should -Be 'Mail.Contoso.com'
        Get-MbtGuiServerHost '' | Should -Be ''
    }
    It 'the password of another account goes to the child only for the account and the server it was typed for' {
        $saved = $script:Gui
        try {
            $script:Gui = @{ SrcPassword = (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force); SrcPasswordFor = 'CONTOSO\svc-mailboxtransfer|mail.contoso.com' }
            $s = New-ExchangeState; $s.SrcAccount = 'other'; $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'
            $secret = Get-MbtGuiSourceSecret -S $s
            $secret.User | Should -Be 'CONTOSO\svc-mailboxtransfer'; $secret.Password | Should -Be 'not-a-real-password'
            $s.SrcServer = 'https://MAIL.contoso.com/EWS/Exchange.asmx'
            Get-MbtGuiSourceSecret -S $s | Should -Not -BeNullOrEmpty -Because 'the same host'
            $s.SrcServer = 'mail2.contoso.com'
            Get-MbtGuiSourceSecret -S $s | Should -BeNullOrEmpty -Because 'another server is another password'
            $s.SrcServer = 'mail.contoso.com'; $s.SrcUser = 'CONTOSO\other'
            Get-MbtGuiSourceSecret -S $s | Should -BeNullOrEmpty -Because 'another account is another password'
            $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'; $s.SrcAccount = 'windows'
            Get-MbtGuiSourceSecret -S $s | Should -BeNullOrEmpty -Because 'the account running the console needs none'
            $s.SrcAccount = 'other'; $s.SrcKind = 'cloud'
            Get-MbtGuiSourceSecret -S $s | Should -BeNullOrEmpty -Because 'Exchange Online needs none'
        } finally { $script:Gui = $saved }
    }
    It 'the child gets the account on its standard input: one JSON line, no password in its arguments, its environment, the request or its files' {
        $saved = $script:Gui
        $work = Join-Path $TestDrive 'handoff'; $null = New-Item -ItemType Directory -Path $work
        $stub = Join-Path $work 'stub-entry.ps1'
        Set-Content -LiteralPath $stub -Value @'
param([Parameter(ValueFromRemainingArguments)]$a)
$line = [Console]::In.ReadLine()
[ordered]@{ Args = @($a); Input = $line; Env = @(Get-ChildItem Env: | ForEach-Object { "$($_.Name)=$($_.Value)" }) } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'seen.json') -Encoding utf8
'@
        try {
            $script:Gui = @{ SrcPassword = (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force); SrcPasswordFor = 'CONTOSO\svc-mailboxtransfer|mail.contoso.com' }
            $s = New-ExchangeState; $s.SrcAccount = 'other'; $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'
            $script:Gui.S = $s
            $job = New-MbtGuiJob -WorkFolder $work -Task export -EntryScript $stub
            foreach ($c in (Get-MbtGuiCommand -Task export -S $s -Job $job)) { $job.Queue.Enqueue($c) }
            $null = Start-MbtGuiProcess -Job $job
            $job.Process.WaitForExit(60000) | Should -BeTrue
            Close-MbtGuiProcessPipes -Job $job
            $seen = Get-Content -LiteralPath (Join-Path $work 'seen.json') -Raw | ConvertFrom-Json
            $seen.Args | Should -Contain '-CredentialFromInput'
            $seen.Args | Should -Contain '-SourceServer'
            ($seen.Args -join ' ') | Should -Not -Match 'not-a-real-password'
            $typed = $seen.Input | ConvertFrom-Json
            $typed.source.user | Should -Be 'CONTOSO\svc-mailboxtransfer'
            $typed.source.password | Should -Be 'not-a-real-password'
            $typed.PSObject.Properties.Name | Should -Not -Contain 'target'
            ($seen.Env -join "`n") | Should -Not -Match 'not-a-real-password|MBT_SOURCE'
            . (Join-Path $script:Package 'module\MailboxTransfer.Gui.Pages.Run.ps1')
            Write-MbtGuiRequestFile -Job $job
            foreach ($file in Get-ChildItem -LiteralPath $job.Folder -File -Recurse) { (Get-Content -LiteralPath $file.FullName -Raw) | Should -Not -Match 'not-a-real-password' -Because $file.Name }
            # a task that reads nothing from another account is started with a closed input and without the switch
            Remove-Item -LiteralPath (Join-Path $work 'seen.json')
            $s.SrcAccount = 'windows'
            $job2 = New-MbtGuiJob -WorkFolder $work -Task export -EntryScript $stub
            foreach ($c in (Get-MbtGuiCommand -Task export -S $s -Job $job2)) { $job2.Queue.Enqueue($c) }
            $null = Start-MbtGuiProcess -Job $job2
            $job2.Process.WaitForExit(60000) | Should -BeTrue
            Close-MbtGuiProcessPipes -Job $job2
            $seen2 = Get-Content -LiteralPath (Join-Path $work 'seen.json') -Raw | ConvertFrom-Json
            $seen2.Args | Should -Not -Contain '-CredentialFromInput'
            [string]$seen2.Input | Should -BeNullOrEmpty
        } finally { $script:Gui = $saved }
    }
    It 'the command line shown to the operator never has the switch or the password' {
        $saved = $script:Gui
        try {
            $script:Gui = @{ Engine = $saved.Engine; SrcPassword = (ConvertTo-SecureString 'not-a-real-password' -AsPlainText -Force); SrcPasswordFor = 'CONTOSO\svc-mailboxtransfer|mail.contoso.com' }
            $s = New-ExchangeState; $s.SrcAccount = 'other'; $s.SrcUser = 'CONTOSO\svc-mailboxtransfer'
            $line = ConvertTo-MbtGuiCommandLine -Command @(Get-MbtGuiCommand -Task export -S $s -Job (New-TestJob)) -S $s
            $line | Should -Not -Match 'CredentialFromInput|not-a-real-password'
            $line | Should -Match ([regex]::Escape("-SourceCredential (Get-Credential 'CONTOSO\svc-mailboxtransfer')"))
        } finally { $script:Gui = $saved }
    }
    It 'nothing of the console or of the entry script reads or writes the password through the environment' {
        foreach ($file in (Get-ChildItem -LiteralPath $script:Package -Recurse -File -Include *.ps1, *.psm1, *.cs, *.md)) { (Get-Content -LiteralPath $file.FullName -Raw) | Should -Not -Match 'MBT_SOURCE_(USER|PASSWORD)|MBT_TARGET_(USER|PASSWORD)' -Because $file.Name }
    }
}
