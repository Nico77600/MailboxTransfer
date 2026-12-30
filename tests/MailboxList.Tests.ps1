#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of the CSV file of a list of mailboxes before and while it runs (module\MailboxTransfer.Batch.ps1): the ways Excel saves it, a list made from addresses or from the folders of
    the PST files, how far each line is and what is said of a line that is not complete. Nothing here reaches the network.

    Run:  Invoke-Pester -Path .\tests\MailboxList.Tests.ps1 -Output Detailed
#>

BeforeAll {
    $script:Root = Join-Path (Split-Path $PSScriptRoot -Parent) 'package'
    Import-Module (Join-Path $script:Root 'MailboxTransfer.psd1') -Force
    function New-File([string]$Path, [int]$Size = 512) { $null = New-Item -ItemType Directory -Force -Path (Split-Path $Path -Parent); [IO.File]::WriteAllBytes($Path, [byte[]]::new($Size)); return $Path }
}

Describe 'The CSV file as Excel saves it' {
    It 'is read in UTF-8, in UTF-16 and in the code page of Windows: the accents of a path are kept' {
        $text = "Mailbox;Source`r`nalex@contoso.com;D:\pst\Été.pst`r`n"
        $ansi = [Text.Encoding]::GetEncoding([cultureinfo]::CurrentCulture.TextInfo.ANSICodePage)
        foreach ($case in @(@('utf8', [Text.UTF8Encoding]::new($false)), @('utf8-bom', [Text.UTF8Encoding]::new($true)), @('utf16', [Text.UnicodeEncoding]::new()), @('windows', $ansi))) {
            $path = Join-Path $TestDrive "$($case[0]).csv"
            [IO.File]::WriteAllText($path, $text, $case[1])
            InModuleScope MailboxTransfer -Parameters @{ Path = $path } { param($Path) Read-MbtBatchText -Path $Path } | Should -Be $text -Because $case[0]
        }
    }
    It 'is read while another program has it open for writing' {
        $path = Join-Path $TestDrive 'open.csv'
        [IO.File]::WriteAllText($path, "UserPrincipalName`r`nalex@contoso.com`r`n")
        $held = [IO.File]::Open($path, 'Open', 'ReadWrite', 'Read')
        try { $read = Read-MbtBatchCsv -Path $path -StoreBase (Join-Path $TestDrive 'stores') -AppOnly } finally { $held.Dispose() }
        $read.Problems | Should -BeNullOrEmpty
        $read.Rows.Count | Should -Be 1
    }
}

Describe 'A new list' {
    It 'holds the names of the columns, one line for each address, and is read back without a problem' {
        $path = Join-Path $TestDrive 'made\export.csv'
        Save-MbtMailboxList -Path $path -Mode Export -Row @(@{ UserPrincipalName = 'alex@contoso.com' }, @{ UserPrincipalName = 'megan@contoso.com' }) | Should -Be $path
        [IO.File]::ReadAllBytes($path)[0..2] | Should -Be @(0xEF, 0xBB, 0xBF) -Because 'Excel reads the accents of a UTF-8 file only with the mark at its start'
        $read = Read-MbtBatchCsv -Path $path -StoreBase (Join-Path $TestDrive 'stores') -AppOnly
        $read.Problems | Should -BeNullOrEmpty
        @($read.Rows.UserPrincipalName) | Should -Be @('alex@contoso.com', 'megan@contoso.com')
    }
    It 'quotes a value that holds the separator or a quote, with a comma and with a semicolon' {
        $source = New-File (Join-Path $TestDrive 'odd\Mail, 2019; old.pst')
        foreach ($sign in ',', ';') {
            $path = Join-Path $TestDrive "quoted-$([int][char]$sign).csv"
            $null = Save-MbtMailboxList -Path $path -Mode ImportPst -Separator $sign -Row @(@{ Mailbox = 'alex@contoso.com'; Source = $source; TargetRoot = 'The "old" mail' })
            $read = Read-MbtImportBatchCsv -Path $path -Mode ImportPst -AppOnly -WorkFolder $TestDrive
            $read.Problems | Should -BeNullOrEmpty
            $read.Rows[0].Source | Should -Be $source
            $read.Rows[0].TargetRoot | Should -Be 'The "old" mail'
        }
    }
    It 'never replaces a file that is there' {
        $path = Join-Path $TestDrive 'mine.csv'
        [IO.File]::WriteAllText($path, 'mine')
        { Save-MbtMailboxList -Path $path -Mode Export } | Should -Throw
        [IO.File]::ReadAllText($path) | Should -Be 'mine'
    }
}

Describe 'A list made from the folder of the PST files' {
    BeforeAll {
        $script:Pst = Join-Path $TestDrive 'pst'
        foreach ($f in 'alex@contoso.com\2018.pst', 'alex@contoso.com\2019.pst', 'alex@contoso.com\old\2010.pst', 'megan\mail.pst', 'Lee Gu\mail.pst', 'nobody\readme.txt') { $null = New-File (Join-Path $script:Pst $f) }
        foreach ($f in 'joni@contoso.com.pst', 'joni@contoso.com-002.pst', 'patti@contoso.com-2019.pst', 'diego@contoso.com (old).pst') { $null = New-File (Join-Path $script:Pst $f) }
        $script:Made = New-MbtImportList -Path $script:Pst -Destination (Join-Path $TestDrive 'from-folder.csv') -Domain 'contoso.com'
        $script:Lines = @(Import-Csv -LiteralPath $script:Made.Path -Delimiter $(if ((Get-Content -LiteralPath $script:Made.Path -TotalCount 1) -match ';') { ';' } else { ',' }))
    }
    It 'every folder that holds PST files is one line, for the person its first subfolder is named after' {
        @($script:Lines | Where-Object { $_.Source -like '*alex@*' } | ForEach-Object { "$($_.Mailbox) $([IO.Path]::GetRelativePath($script:Pst, $_.Source))" }) | Should -Be @('alex@contoso.com alex@contoso.com', 'alex@contoso.com alex@contoso.com\old')
        ($script:Lines | Where-Object { $_.Source -like '*\megan' }).Mailbox | Should -Be 'megan@contoso.com' -Because 'the domain completes a name'
    }
    It 'every file of the folder itself is one line, a split PST only once, and what follows the address is left out' {
        ($script:Lines | Where-Object { $_.Source -like '*\joni@*' }).Mailbox | Should -Be 'joni@contoso.com'
        ($script:Lines | Where-Object { $_.Source -like '*\patti@*' }).Mailbox | Should -Be 'patti@contoso.com'
        ($script:Lines | Where-Object { $_.Source -like '*\diego@*' }).Mailbox | Should -Be 'diego@contoso.com'
    }
    It 'a name that is not an address is left empty, to be filled in, and counted' {
        ($script:Lines | Where-Object { $_.Source -like '*\Lee Gu' }).Mailbox | Should -BeNullOrEmpty
        @($script:Made.Lines, $script:Made.Named, $script:Made.Unread.Count) | Should -Be @(7, 6, 0)
        $script:Lines.Count | Should -Be 7
    }
    It 'without -Domain only the names that are an address are used; a folder without a PST file is refused in words' {
        $made = New-MbtImportList -Path $script:Pst -Destination (Join-Path $TestDrive 'no-domain.csv')
        $made.Named | Should -Be 5
        { New-MbtImportList -Path (Join-Path $script:Pst 'nobody') -Destination (Join-Path $TestDrive 'none.csv') } | Should -Throw 'No .pst file in the folder*'
        Join-Path $TestDrive 'none.csv' | Should -Not -Exist
    }
}

Describe 'How far a list is' {
    BeforeAll {
        $script:Work = Join-Path $TestDrive 'work'
        $rows = @(
            @{ state = 'complete'; exit = 0; done = 1200; bytes = 5000000 }, @{ state = 'failed'; exit = 1; reason = 'refused-items'; done = 4; bytes = 0 }, @{ state = 'failed'; exit = 1; message = 'the mailbox was not found' },
            @{ state = 'partial'; exit = 2; reason = 'mailbox-full'; done = 6; bytes = 0 }, @{ state = 'partial'; exit = 2; reason = 'signin-required' }, @{ state = 'partial'; exit = 3 }, @{ state = 'partial'; exit = 2; reason = 'stopped' },
            @{ state = 'running'; job = 'job-1' }, @{ state = 'running'; job = 'job-2' }, @{ state = 'pending' })
        $line = 1
        $batch = [ordered]@{ v = 1; id = 'Wave1'; name = 'Wave1'; created = '2026-11-10T09:00:00.000Z'; updated = '2026-11-10T09:30:00.000Z'; state = ''; mode = 'ImportPst'; csv = 'D:\list.csv'; parallel = 2; options = @{ AppOnly = $true; SignInUser = '' }; counts = $null; rows = @(foreach ($r in $rows) {
                    $line++
                    $row = [ordered]@{ line = $line; upn = "user$line@contoso.com"; location = 'Archive'; source = "D:\pst\user$line"; targetRoot = 'Imported'; key = "k$line"; state = 'pending'; job = ''; exit = $null; reason = ''; message = ''; done = $null; bytes = $null }
                    foreach ($k in $r.Keys) { $row[$k] = $r[$k] }
                    $row }) }
        Save-MbtBatch -Batch $batch -Folder (Join-Path $script:Work 'batches\Wave1')
        $null = New-Item -ItemType Directory -Force -Path (Join-Path $script:Work 'jobs\job-1')
        [IO.File]::WriteAllText((Join-Path $script:Work 'jobs\job-1\status.json'), '{"v":1,"state":"running","step":{"id":"send","title":"Send the items","index":3,"of":5,"done":250,"total":1000}}')
        $script:Now = Get-MbtBatchProgress -WorkFolder $script:Work -Name 'wave1'
        function Get-Line([int]$Line, $From = $script:Now) { @($From.Rows | Where-Object Line -EQ $Line)[0] }
    }
    It 'is nothing while the job has not begun' { Get-MbtBatchProgress -WorkFolder $script:Work -Name 'Other' | Should -BeNullOrEmpty }
    It 'gives the job and its lines in the order of the list; the name is found in any case' {
        @($script:Now.Id, $script:Now.Mode, $script:Now.Csv, $script:Now.Parallel, $script:Now.SignInUser) | Should -Be @('Wave1', 'ImportPst', 'D:\list.csv', 2, '')
        @($script:Now.Rows.Line) | Should -Be @(2..11)
        $script:Now.Updated.Kind | Should -Be 'Utc'
        (Get-Line 2).Detail | Should -Be 'D:\pst\user2'
    }
    It 'a line at work says its step and how far it is; one that has not said anything yet is starting' {
        @((Get-Line 9).State, (Get-Line 9).Text, (Get-Line 9).Percent) | Should -Be @('running', 'Send the items 25%', 25)
        @((Get-Line 10).State, (Get-Line 10).Text, (Get-Line 10).Percent) | Should -Be @('running', 'starting', -1)
        (Get-Line 11).State | Should -Be 'waiting'
    }
    It 'once no command runs it any more, a line left at work was interrupted' {
        $ended = Get-MbtBatchProgress -WorkFolder $script:Work -Name 'Wave1' -Ended
        @((Get-Line 9 $ended).State, (Get-Line 9 $ended).Text) | Should -Be @('partial', 'interrupted')
        (Get-Line 9 $ended).Message | Should -BeLike '*Continue does only what is left.'
    }
    It 'a line that is not complete says why and what to do, in words that name no parameter of the command line' {
        (Get-Line 2).Message | Should -BeNullOrEmpty
        (Get-Line 3).Message | Should -BeLike '*refused some items for good. The report lists them.'
        (Get-Line 4).Message | Should -Be 'The mailbox was not found'
        (Get-Line 5).Message | Should -BeLike 'Waiting for room*'
        (Get-Line 6).Message | Should -BeLike '*sign in again.'
        (Get-Line 7).Message | Should -BeLike '*they may be in the mailbox*'
        (Get-Line 8).Message | Should -BeLike 'It was stopped before the end.*'
        foreach ($r in $script:Now.Rows) { $r.Message | Should -Not -Match '(^|\s)-[A-Z][A-Za-z]+' }
    }
}
