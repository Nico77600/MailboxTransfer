#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Mailbox Transfer - tests of the throughput and the robustness of the Exchange Server (EWS) path: the transport asks for no compression, the base64 of an exported item is decoded in pieces
    (any size, line breaks, errors), -Concurrency goes up to 16 with an Exchange Server only, a sign-in refused now and then is asked again once it has worked, and a Negotiate sign-in that
    the server refuses falls back to NTLM. The Exchange Server is a fake in memory (FakeEwsService); nothing here reaches the network.

    Run:  Invoke-Pester -Path .\tests\ExchangeServerThroughput.Tests.ps1 -Output Detailed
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
    $script:Tmp = Join-Path ([IO.Path]::GetTempPath()) ('mbt-throughput-tests-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -ItemType Directory -Path $script:Tmp
    $script:Work = Join-Path $script:Tmp 'work'
    $script:Alex = 'alex@contoso.com'
    $script:AlexId = 'EWS:alex@contoso.com'
    $script:Me = 'adele.vance@contoso.com'
    $script:None = [Threading.CancellationToken]::None

    function New-RandomBytes([int]$Length) {
        $b = [byte[]]::new($Length)
        [Random]::new(7 + $Length).NextBytes($b)
        return , $b
    }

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

    # A mailbox of an Exchange Server with an Inbox of <Items> messages, and an empty one when -Empty.
    function New-Service {
        param([string]$Name = 'mail.contoso.com', [int]$Items = 12, [switch]$Empty)
        $svc = [MailboxTransfer.Tests.FakeEwsService]::new()
        $svc.Name = $Name
        $null = $svc.AddMailbox($script:Alex)
        $null = $svc.AddFolder($script:Alex, "F-INBOX-$Name", 'Inbox', $null, 'IPF.Note', 'inbox')
        if (-not $Empty) {
            foreach ($i in 1..$Items) {
                $null = $svc.AddItem($script:Alex, "F-INBOX-$Name", "I$i-$Name", (New-MsgBytes "Message $i"), "Message $i", [datetime]::new(2026, 3, 1 + $i, 8, 0, 0, [DateTimeKind]::Utc))
            }
        }
        $null = $svc.AddMailbox("$($script:Alex)#archive")
        return $svc
    }

    function Use-Servers([hashtable]$Servers) {
        $global:MbtTestServers = $Servers
        [AppDomain]::CurrentDomain.SetData('MailboxTransfer.EwsHandlerFactory', { param($url, $role) $global:MbtTestServers[([uri]$url).Host] })
    }

    function Invoke-Entry([hashtable]$Parameters = @{}) {
        $global:MbtEntryExit = $null
        $p = @{ NoPrompt = $true; WorkFolder = $script:Work; IntervalSeconds = 1; ReconcileDelaySeconds = 0 } + $Parameters
        $global:LASTEXITCODE = $null
        $text = & $script:Entry @p *>&1 | Out-String
        $global:MbtEntryExit = $LASTEXITCODE
        return ($text -replace '\x1b\[[0-9;]*m', '')
    }
    function New-Paths([string]$Name) { @{ StorePath = (Join-Path $script:Tmp "store-$Name"); TempPath = (Join-Path $script:Tmp "tmp-$Name") } }

    # An EWS client on a fake service, with no waiting between the attempts.
    function New-Ews($Service, [double]$DelayScale = 0) {
        $o = [MailboxTransfer.EwsOptions]::new()
        $o.Url = 'https://mail.contoso.com/EWS/Exchange.asmx'
        $g = [MailboxTransfer.GraphOptions]::new()
        $g.DelayScale = $DelayScale
        return [MailboxTransfer.EwsClient]::new($o, $g, $Service)
    }
    function Get-Failure([scriptblock]$Action) {
        try { & $Action; return $null } catch { $e = $_.Exception; while ($e.InnerException -and -not ($e -is [MailboxTransfer.GraphException])) { $e = $e.InnerException }; return $e }
    }
}
AfterAll {
    [AppDomain]::CurrentDomain.SetData('MailboxTransfer.EwsHandlerFactory', $null)
    Remove-Variable -Name MbtTestServers, MbtEntryExit -Scope Global -ErrorAction SilentlyContinue
    $env:MAILBOXTRANSFER_LOCAL_CONFIG = $script:SavedLocal
    if ($script:Tmp -and (Test-Path -LiteralPath $script:Tmp)) { Remove-Item -LiteralPath $script:Tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

Describe 'Exchange Server transport: no compression' {
    BeforeAll {
        $script:Options = [MailboxTransfer.EwsOptions]::new()
        $script:Options.Url = 'https://mail.contoso.com/EWS/Exchange.asmx'
    }
    It 'asks for no compressed answer, with Negotiate and with NTLM only' {
        [MailboxTransfer.EwsClient]::CreateHandler($script:Options, $false).AutomaticDecompression | Should -Be ([Net.DecompressionMethods]::None)
        [MailboxTransfer.EwsClient]::CreateHandler($script:Options, $true).AutomaticDecompression | Should -Be ([Net.DecompressionMethods]::None)
    }
    It 'the NTLM handler offers NTLM only, with the given account or the one of the process' {
        $uri = [uri]'https://mail.contoso.com/EWS/Exchange.asmx'
        $given = [MailboxTransfer.EwsOptions]::new()
        $given.Url = $script:Options.Url
        $given.Credential = [Net.NetworkCredential]::new('svc-mbt', 'not-a-real-password', 'CONTOSO')
        $credentials = [MailboxTransfer.EwsClient]::CreateHandler($given, $true).Credentials
        $credentials.GetCredential($uri, 'NTLM').UserName | Should -Be 'svc-mbt'
        $credentials.GetCredential($uri, 'Negotiate') | Should -BeNullOrEmpty
        $process = [MailboxTransfer.EwsClient]::CreateHandler($script:Options, $true).Credentials
        $process.GetCredential($uri, 'NTLM') | Should -Not -BeNullOrEmpty
        $process.GetCredential($uri, 'Kerberos') | Should -BeNullOrEmpty
    }
    It 'the Negotiate handler keeps the credential the way it was' {
        $given = [MailboxTransfer.EwsOptions]::new()
        $given.Url = $script:Options.Url
        $given.Credential = [Net.NetworkCredential]::new('svc-mbt', 'not-a-real-password', 'CONTOSO')
        [MailboxTransfer.EwsClient]::CreateHandler($given, $false).Credentials.UserName | Should -Be 'svc-mbt'
    }
}

Describe 'Base64TextWriter: the base64 of an element, in pieces' {
    BeforeAll {
        function Write-Pieces([string]$Text, [int]$Piece) {
            $out = [IO.MemoryStream]::new()
            $w = [MailboxTransfer.Base64TextWriter]::new($out)
            $chars = $Text.ToCharArray()
            for ($i = 0; $i -lt $chars.Length; $i += $Piece) { $w.Write($chars, $i, [Math]::Min($Piece, $chars.Length - $i)) }
            $w.Finish()
            return , $out.ToArray()
        }
        function Get-Text([byte[]]$Bytes, [bool]$Lines) {
            [Convert]::ToBase64String($Bytes, $(if ($Lines) { [Base64FormattingOptions]::InsertLineBreaks } else { [Base64FormattingOptions]::None }))
        }
        function Read-Element([string]$Inner, [int]$Chunk) {
            $xml = "<Root><Data>$Inner</Data><After>next</After></Root>"
            $r = [Xml.XmlReader]::Create([IO.StringReader]::new($xml), [Xml.XmlReaderSettings]@{ IgnoreWhitespace = $true })
            while ($r.Read() -and $r.LocalName -ne 'Data') { }
            $out = [IO.MemoryStream]::new()
            $w = [MailboxTransfer.Base64TextWriter]::new($out)
            [MailboxTransfer.Base64TextWriter]::ReadElement($r, $w, [char[]]::new($Chunk))
            return @{ Bytes = $out.ToArray(); Reader = $r }
        }
    }
    It 'gives the same bytes for <Length> bytes, with and without line breaks, whatever the pieces' -ForEach @(
        @{ Length = 0 }, @{ Length = 1 }, @{ Length = 2 }, @{ Length = 3 }, @{ Length = 4 }, @{ Length = 5 }, @{ Length = 57 }, @{ Length = 76 }, @{ Length = 4095 }, @{ Length = 4096 }, @{ Length = 4097 }
    ) {
        $bytes = New-RandomBytes $Length
        foreach ($lines in $false, $true) {
            $text = Get-Text $bytes $lines
            foreach ($piece in 1, 2, 3, 5, 76, 77, 4096, 100000) {
                $got = Write-Pieces $text $piece
                [Convert]::ToHexString($got) | Should -Be ([Convert]::ToHexString($bytes)) -Because "pieces of $piece, line breaks $lines"
            }
        }
    }
    It 'gives the same bytes and the same SHA-256 for 1 MiB and 3 bytes' {
        $bytes = New-RandomBytes (1MB + 3)
        foreach ($lines in $false, $true) {
            $text = Get-Text $bytes $lines
            $out = [IO.MemoryStream]::new()
            $hash = [Security.Cryptography.IncrementalHash]::CreateHash([Security.Cryptography.HashAlgorithmName]::SHA256)
            $w = [MailboxTransfer.Base64TextWriter]::new($out, $hash)
            $chars = $text.ToCharArray()
            for ($i = 0; $i -lt $chars.Length; $i += 4093) { $w.Write($chars, $i, [Math]::Min(4093, $chars.Length - $i)) }
            $w.Finish()
            $w.Bytes | Should -Be ($bytes.Length)
            [Convert]::ToHexString($out.ToArray()) | Should -Be ([Convert]::ToHexString($bytes))
            [Convert]::ToHexString($hash.GetHashAndReset()) | Should -Be ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))
        }
    }
    It 'ignores blanks anywhere, a blank inside a group of 4 included' {
        $bytes = New-RandomBytes 30
        $text = (Get-Text $bytes $false)
        $spaced = ($text.ToCharArray() | ForEach-Object { "$_ " }) -join ''
        $tabbed = ($text.ToCharArray() | ForEach-Object { "$_`t`r`n" }) -join ''
        foreach ($variant in $spaced, $tabbed) {
            foreach ($piece in 1, 3, 7, 1000) { [Convert]::ToHexString((Write-Pieces $variant $piece)) | Should -Be ([Convert]::ToHexString($bytes)) }
        }
    }
    It 'refuses a character that is not base64' {
        foreach ($text in 'AAAA*AAA', 'AA!A', ('AAAA' + [char]0xE9 + 'AAA')) { { Write-Pieces $text 3 } | Should -Throw '*not base64*' }
    }
    It 'refuses a group that is cut short' {
        foreach ($text in 'A', 'AA', 'AAA', 'AAAAAA', 'QUJDRA') { { Write-Pieces $text 2 } | Should -Throw '*middle of a group*' }
    }
    It 'refuses data after the padding, in the same piece or in the next one' {
        foreach ($piece in 1, 2, 3, 5, 100) {
            { Write-Pieces 'QQ==QUJD' $piece } | Should -Throw '*after the padding*'
            { Write-Pieces "QUI=`r`nQUJD" $piece } | Should -Throw '*after the padding*'
        }
    }
    It 'accepts the padding in the last group, in the last piece' {
        [Text.Encoding]::ASCII.GetString((Write-Pieces 'QUJDRA==' 1)) | Should -Be 'ABCD'
        [Text.Encoding]::ASCII.GetString((Write-Pieces "QUJDREU=`r`n" 3)) | Should -Be 'ABCDE'
    }
    It 'reads the content of an element with chunks that split the groups, and leaves the reader after its end tag' {
        $bytes = New-RandomBytes 5000
        foreach ($inner in (Get-Text $bytes $false), (Get-Text $bytes $true), "<![CDATA[$(Get-Text $bytes $true)]]>") {
            foreach ($chunk in 1, 3, 7, 1000, 32768) {
                $read = Read-Element $inner $chunk
                [Convert]::ToHexString($read.Bytes) | Should -Be ([Convert]::ToHexString($bytes)) -Because "chunk $chunk"
                $read.Reader.LocalName | Should -Be 'After'
            }
        }
    }
    It 'an element inside the data, or text that is not base64, is a FormatException; an empty element holds nothing' {
        { Read-Element 'QUJD<x/>' 100 } | Should -Throw '*holds the element x*'
        { Read-Element 'QU*D' 100 } | Should -Throw '*not base64*'
        $empty = Read-Element '' 100
        $empty.Bytes.Length | Should -Be 0
        $empty.Reader.LocalName | Should -Be 'After'
    }
    It 'SkipElement leaves the reader after the end tag, wherever it stopped in the data' {
        $xml = '<Root><Data>QUJD*REVG</Data><After>next</After></Root>'
        $r = [Xml.XmlReader]::Create([IO.StringReader]::new($xml), [Xml.XmlReaderSettings]@{ IgnoreWhitespace = $true })
        while ($r.Read() -and $r.LocalName -ne 'Data') { }
        $depth = $r.Depth
        $w = [MailboxTransfer.Base64TextWriter]::new([IO.MemoryStream]::new())
        { [MailboxTransfer.Base64TextWriter]::ReadElement($r, $w, [char[]]::new(100)) } | Should -Throw
        [MailboxTransfer.Base64TextWriter]::SkipElement($r, $depth)
        $r.LocalName | Should -Be 'After'
    }
}

Describe 'Exchange Server export: the data of the items' {
    BeforeEach {
        $script:Svc = [MailboxTransfer.Tests.FakeEwsService]::new()
        $null = $script:Svc.AddMailbox($script:Alex)
        $null = $script:Svc.AddFolder($script:Alex, 'F1', 'Inbox', $null, 'IPF.Note', 'inbox')
        $script:Sizes = 0, 1, 2, 3, 57, 76, 4096, 70000, (3MB + 5)
        $script:Payloads = @{}
        foreach ($n in $script:Sizes) {
            $script:Payloads["S$n"] = New-RandomBytes $n
            $null = $script:Svc.AddItem($script:Alex, 'F1', "S$n", $script:Payloads["S$n"], "Size $n")
        }
        $script:Ews = New-Ews $script:Svc
        $script:Dir = Join-Path $script:Tmp ('export-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:Dir
    }
    AfterEach { $script:Ews.Dispose() }
    It 'writes the same bytes, the same SHA-256 and the same length, with the base64 on one line or in lines of 76 characters' -ForEach @(@{ Lines = $false }, @{ Lines = $true }) {
        $script:Svc.LineBreaks = $Lines
        $ids = [string[]]($script:Sizes | ForEach-Object { "S$_" })
        $entries = $script:Ews.ExportItems($script:AlexId, $ids, $script:Dir, 0, $script:None)
        @($entries).Count | Should -Be $ids.Count
        foreach ($e in $entries) {
            $e.HasError | Should -BeFalse
            $expected = $script:Payloads[$e.ItemId]
            $e.Bytes | Should -Be $expected.Length
            $e.Sha256 | Should -Be ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($expected)).ToLowerInvariant())
            [Convert]::ToHexString([IO.File]::ReadAllBytes($e.FilePath)) | Should -Be ([Convert]::ToHexString($expected))
        }
    }
    It 'an item whose data is not base64 fails alone: no file, the error says why, the items around it are read on' {
        $script:Svc.CorruptExport.Add('S57') | Out-Null
        $ids = [string[]]('S3', 'S57', 'S4096')
        $entries = @($script:Ews.ExportItems($script:AlexId, $ids, $script:Dir, 0, $script:None))
        $entries.Count | Should -Be 3
        $bad = $entries | Where-Object ItemId -EQ 'S57'
        $bad.HasError | Should -BeTrue
        $bad.ErrorCode | Should -Be 'EwsDataInvalid'
        $bad.ErrorMessage | Should -BeLike '*not valid base64*not written*'
        $bad.FilePath | Should -BeNullOrEmpty
        @(Get-ChildItem -LiteralPath $script:Dir).Count | Should -Be 2
        foreach ($id in 'S3', 'S4096') {
            $e = $entries | Where-Object ItemId -EQ $id
            $e.HasError | Should -BeFalse
            [Convert]::ToHexString([IO.File]::ReadAllBytes($e.FilePath)) | Should -Be ([Convert]::ToHexString($script:Payloads[$id]))
        }
    }
    It 'an item that is not found is an error of its own entry, as before' {
        $entries = @($script:Ews.ExportItems($script:AlexId, [string[]]('S3', 'MISSING'), $script:Dir, 0, $script:None))
        ($entries | Where-Object ItemId -EQ 'MISSING').ErrorCode | Should -Be 'ErrorItemNotFound'
        ($entries | Where-Object ItemId -EQ 'S3').HasError | Should -BeFalse
    }
}

Describe 'Exchange Server sign-in: a refusal after a success is asked again' {
    BeforeEach {
        $script:Svc = New-Service -Items 3
        $script:Ews = New-Ews $script:Svc
        $script:Dir = Join-Path $script:Tmp ('signin-' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:Dir
    }
    AfterEach { $script:Ews.Dispose() }
    It 'a 401 that comes now and then is invisible: the item is exported, the retries are counted' {
        $null = $script:Ews.Check($script:AlexId)
        $before = $script:Ews.Transport.RetryCount
        $script:Svc.RefuseNext = 3
        $entries = @($script:Ews.ExportItems($script:AlexId, [string[]]('I1-mail.contoso.com'), $script:Dir, 0, $script:None))
        $entries.Count | Should -Be 1
        $entries[0].HasError | Should -BeFalse
        $script:Svc.Unauthorized | Should -Be 3
        $script:Ews.Transport.RetryCount - $before | Should -Be 3
        $script:Ews.Transport.Delays.Count | Should -BeGreaterOrEqual 3
        $script:Ews.NtlmFallbackWarning | Should -BeNullOrEmpty
    }
    It 'the waits grow, about 0.5, 1, 2 and 4 seconds, each one spread by the jitter' {
        $null = $script:Ews.Check($script:AlexId)
        $script:Svc.RefuseNext = 4
        $null = $script:Ews.ExportItems($script:AlexId, [string[]]('I1-mail.contoso.com'), $script:Dir, 0, $script:None)
        $waits = @($script:Ews.Transport.Delays | ForEach-Object TotalSeconds | Select-Object -Last 4)
        $waits.Count | Should -Be 4
        foreach ($i in 0..3) {
            $nominal = 0.5 * [Math]::Pow(2, $i)
            $waits[$i] | Should -BeGreaterOrEqual ($nominal * 0.75)
            $waits[$i] | Should -BeLessOrEqual ($nominal * 1.25)
        }
    }
    It 'a 401 that does not stop fails after four more tries, with the usual message' {
        $null = $script:Ews.Check($script:AlexId)
        $script:Svc.RefuseNext = [int]::MaxValue
        $failure = Get-Failure { $script:Ews.ExportItems($script:AlexId, [string[]]('I1-mail.contoso.com'), $script:Dir, 0, $script:None) }
        $failure | Should -BeOfType ([MailboxTransfer.GraphException])
        $failure.StatusCode | Should -Be 401
        $failure.ErrorCode | Should -Be 'EwsUnauthorized'
        $failure.Message | Should -BeLike 'Exchange refused the sign-in of * at https://mail.contoso.com/EWS/Exchange.asmx (mailbox alex@contoso.com): the account, its password or the authentication of the EWS virtual directory*'
        $script:Svc.Unauthorized | Should -Be 5
    }
    It 'a wrong account fails fast: no more than one more try before any success, and the usual message' -ForEach @(@{ Offered = @('Negotiate', 'NTLM') }, @{ Offered = @('Negotiate') }, @{ Offered = @('Basic') }) {
        $script:Svc.Challenge = $Offered
        $script:Svc.RefuseNext = [int]::MaxValue
        $failure = Get-Failure { $script:Ews.Check($script:AlexId) }
        $failure.StatusCode | Should -Be 401
        $failure.Message | Should -BeLike 'Exchange refused the sign-in of *'
        $script:Svc.Unauthorized | Should -Be 2
        $script:Ews.Transport.RetryCount | Should -Be 0
    }
    It 'stops waiting as soon as the caller cancels' {
        $slow = New-Ews $script:Svc 1
        try {
            $null = $slow.Check($script:AlexId)
            $script:Svc.RefuseNext = [int]::MaxValue
            $cts = [Threading.CancellationTokenSource]::new()
            $cts.CancelAfter(150)
            $watch = [Diagnostics.Stopwatch]::StartNew()
            { $slow.ExportItems($script:AlexId, [string[]]('I1-mail.contoso.com'), $script:Dir, 0, $cts.Token) } | Should -Throw '*stopped before the request was sent*'
            $watch.Elapsed.TotalSeconds | Should -BeLessThan 2
            $script:Svc.Unauthorized | Should -BeLessOrEqual 2
        } finally { $slow.Dispose() }
    }
}

Describe 'Exchange Server sign-in: Negotiate refused, NTLM' {
    BeforeEach {
        $script:Svc = New-Service -Items 3
        $script:Ews = New-Ews $script:Svc
        $script:Notices = [Collections.Generic.List[string]]::new()
    }
    AfterEach { $script:Ews.Dispose() }
    It 'falls back to NTLM when the server offered both, keeps NTLM for the session and warns once' {
        $script:Svc.RefuseNegotiate = $true
        $script:Ews.Transport.Notice = [Action[string]] { param($m) $script:Notices.Add($m) }
        $folder = $script:Ews.Check($script:AlexId)
        $folder | Should -Not -BeNullOrEmpty
        $script:Svc.NegotiateRequests | Should -Be 1
        $script:Svc.NtlmRequests | Should -Be 1
        $null = $script:Ews.GetFolder($script:AlexId, $null, $script:None)
        $null = @($script:Ews.EnumerateItems($script:AlexId, 'F-INBOX-mail.contoso.com', 0, $script:None))
        $script:Svc.NegotiateRequests | Should -Be 1
        $script:Svc.NtlmRequests | Should -BeGreaterThan 2
        $script:Ews.NtlmFallbackWarning | Should -Be 'Exchange Server mail.contoso.com: Kerberos sign-in refused, Windows authentication continues with NTLM. Check the Kerberos setup of the name (alternate service account of the load-balanced name).'
        $script:Notices.Count | Should -Be 1
        $script:Notices[0] | Should -Be $script:Ews.NtlmFallbackWarning
    }
    It 'a Negotiate that works never changes to NTLM and says nothing' {
        $null = $script:Ews.Check($script:AlexId)
        $script:Svc.NtlmRequests | Should -Be 0
        $script:Ews.NtlmFallbackWarning | Should -BeNullOrEmpty
    }
    It 'shows the usual error when NTLM is refused too, and no warning' {
        $script:Svc.RefuseNext = [int]::MaxValue
        $failure = Get-Failure { $script:Ews.Check($script:AlexId) }
        $failure.StatusCode | Should -Be 401
        $failure.ErrorCode | Should -Be 'EwsUnauthorized'
        $failure.Message | Should -BeLike 'Exchange refused the sign-in of * at https://mail.contoso.com/EWS/Exchange.asmx (mailbox alex@contoso.com): the account, its password or the authentication of the EWS virtual directory (Windows authentication, Negotiate or NTLM) is not right (-TargetCredential gives another account).*'
        $script:Svc.NtlmRequests | Should -Be 1
        $script:Ews.NtlmFallbackWarning | Should -BeNullOrEmpty
    }
    It 'does not try NTLM when the server did not offer it' {
        $script:Svc.RefuseNegotiate = $true
        $script:Svc.Challenge = @('Negotiate')
        $failure = Get-Failure { $script:Ews.Check($script:AlexId) }
        $failure.StatusCode | Should -Be 401
        $script:Svc.NtlmRequests | Should -Be 0
        $script:Svc.NegotiateRequests | Should -Be 2
    }
    It 'Connect-MbtExchangeServer prints the warning in the house style' {
        $svc = New-Service -Items 1
        $svc.RefuseNegotiate = $true
        Use-Servers @{ 'mail.contoso.com' = $svc }
        try {
            $text = (Connect-MbtExchangeServer -Server 'mail.contoso.com' -MailboxId $script:AlexId -Role Source *>&1 | Out-String) -replace '\x1b\[[0-9;]*m', ''
            $text | Should -Match 'Exchange Server mail\.contoso\.com: Kerberos sign-in refused, Windows authentication continues with NTLM\.'
            $svc.NtlmRequests | Should -BeGreaterThan 0
        } finally { Disconnect-MbtExchangeServer }
    }
}

Describe 'Concurrency: the limits' {
    It 'the engine allows 16 workers for an Exchange Server only' {
        [MailboxTransfer.TransferLimits]::Max($true) | Should -Be 16
        [MailboxTransfer.TransferLimits]::Max($false) | Should -Be 4
        [MailboxTransfer.TransferLimits]::CheckConcurrency(4, $false) | Should -Be 4
        [MailboxTransfer.TransferLimits]::CheckConcurrency(16, $true) | Should -Be 16
        { [MailboxTransfer.TransferLimits]::CheckConcurrency(5, $false) } | Should -Throw '*Exchange Online allows 4 concurrent requests per mailbox*'
        { [MailboxTransfer.TransferLimits]::CheckConcurrency(17, $true) } | Should -Throw '*between 1 and 16*'
        { [MailboxTransfer.TransferLimits]::CheckConcurrency(0, $true) } | Should -Throw '*between 1 and 16*'
    }
    It 'the folder tree keeps its own limit of 4' {
        $ews = New-Ews (New-Service -Items 1)
        try { [MailboxTransfer.MailboxApi]::new($ews).TreeConcurrency | Should -Be 4 } finally { $ews.Dispose() }
    }
}

Describe 'Concurrency: the command line' {
    BeforeEach {
        $script:Svc = New-Service
        $script:Target = New-Service -Name 'mail2.contoso.com' -Empty
        Use-Servers @{ 'mail.contoso.com' = $script:Svc; 'mail2.contoso.com' = $script:Target }
        Mock Connect-MbtGraph { throw 'Microsoft Graph must not be reached' }
    }
    It '<Name>: refused before any sign-in' -ForEach @(
        @{ Name = 'an export of Exchange Online'; Parameters = @{ Mode = 'Export'; Concurrency = 8 } }
        @{ Name = 'an import into Exchange Online'; Parameters = @{ Mode = 'Import'; Concurrency = 5 } }
        @{ Name = 'an import of PST files into Exchange Online'; Parameters = @{ Mode = 'ImportPst'; Concurrency = 16 } }
        @{ Name = 'an EML export from a store'; Parameters = @{ Mode = 'ExportEml'; Concurrency = 6; EmlSource = 'Store' } }
        @{ Name = 'a copy from an Exchange Server into Exchange Online'; Parameters = @{ Mode = 'Copy'; Concurrency = 8; SourceServer = 'mail.contoso.com'; MailboxId = 'alex@contoso.com'; UserPrincipalName = 'adele.vance@contoso.com' } }
        @{ Name = 'a copy from Exchange Online into an Exchange Server'; Parameters = @{ Mode = 'Copy'; Concurrency = 8; TargetServer = 'mail.contoso.com'; TargetMailboxId = 'alex@contoso.com'; UserPrincipalName = 'adele.vance@contoso.com' } }
        @{ Name = 'an export with the mode written in any case'; Parameters = @{ Mode = 'ExPort'; Concurrency = 8 } }
    ) {
        { Invoke-Entry $Parameters } | Should -Throw '*Concurrency*'
        $script:Svc.Requests.Count | Should -Be 0
        Should -Invoke Connect-MbtGraph -Times 0 -Exactly
    }
    It 'names the rule in the words of the house' {
        { Invoke-Entry @{ Mode = 'Export'; Concurrency = 8 } } | Should -Throw -ExpectedMessage '-Concurrency 8: Exchange Online allows 4 concurrent requests per mailbox; above 4 is accepted only with an Exchange Server (-SourceServer / -TargetServer).'
        { Invoke-Entry @{ Mode = 'Copy'; Concurrency = 8; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; UserPrincipalName = $script:Me } } | Should -Throw '*A copy may use more than 4 only when both its source and its target are an Exchange Server.'
    }
    It 'refuses more than 16 workers whatever the server' {
        { Invoke-Entry @{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Concurrency = 17 } } | Should -Throw '*17*'
    }
    It 'exports from an Exchange Server with 16 workers, and every item arrives once' {
        $p = New-Paths 'export16'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'MAIL.contoso.com'; MailboxId = $script:Alex; Concurrency = 16 } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $store = Open-MbtExportStore -Path $p.StorePath -ReadOnly
        try { [long](@($store.GetItemStats($script:AlexId) | Where-Object { [string]$_.State -eq 'Exported' } | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum) | Should -Be 12 }
        finally { $store.Dispose() }
    }
    It 'imports into an Exchange Server with 8 workers' {
        $p = New-Paths 'import8'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p)
        $global:MbtEntryExit | Should -Be 0
        $text = Invoke-Entry @{ Mode = 'Import'; StorePath = $p.StorePath; TempPath = $p.TempPath; TargetServer = 'mail2.contoso.com'; MailboxId = $script:Alex; TargetRoot = 'Imported'; Concurrency = 8 }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $script:Target.ItemsOf($script:Alex).Count | Should -Be 12
    }
    It 'an answer that the front end lost (503) is looked up, not sent again: every item arrives once' {
        $p = New-Paths 'lost-answers'
        $null = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex } + $p)
        $script:Target.LoseAnswers = 1
        $text = Invoke-Entry @{ Mode = 'Import'; StorePath = $p.StorePath; TempPath = $p.TempPath; TargetServer = 'mail2.contoso.com'; MailboxId = $script:Alex; TargetRoot = 'Imported' }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match '503: Exchange lost the answer of the mailbox server'
        $script:Target.LoseAnswers | Should -Be 0
        $script:Target.Count('UploadItems') | Should -Be 12
        $script:Target.ItemsOf($script:Alex).Count | Should -Be 12
    }
    It 'copies between two Exchange Servers with 12 workers' {
        $text = Invoke-Entry (@{ Mode = 'Copy'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; TargetServer = 'mail2.contoso.com'; TargetMailboxId = $script:Alex; TargetRoot = 'From the old server'; Concurrency = 12 } + (New-Paths 'copy12'))
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $script:Target.ItemsOf($script:Alex).Count | Should -Be 12
    }
    It 'an export goes on with NTLM when the server refuses Negotiate, and tells it in the output' {
        $script:Svc.RefuseNegotiate = $true
        $p = New-Paths 'ntlm8'
        $text = Invoke-Entry (@{ Mode = 'Export'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; Concurrency = 8 } + $p)
        $global:MbtEntryExit | Should -Be 0 -Because $text
        $text | Should -Match 'Exchange Server mail\.contoso\.com: Kerberos sign-in refused, Windows authentication continues with NTLM\.'
        $script:Svc.NegotiateRequests | Should -Be 1
        $script:Svc.NtlmRequests | Should -BeGreaterThan 3
        $store = Open-MbtExportStore -Path $p.StorePath -ReadOnly
        try { [long](@($store.GetItemStats($script:AlexId) | Where-Object { [string]$_.State -eq 'Exported' } | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum) | Should -Be 12 }
        finally { $store.Dispose() }
    }
    It 'writes the EML files of an Exchange Server mailbox with 8 workers' {
        $out = Join-Path $script:Tmp 'eml8'
        $text = Invoke-Entry @{ Mode = 'ExportEml'; SourceServer = 'mail.contoso.com'; MailboxId = $script:Alex; EmlPath = $out; EmlSource = 'live'; StorePath = (Join-Path $script:Tmp 'eml8-store'); Concurrency = 8 }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        @(Get-ChildItem -LiteralPath $out -Recurse -Filter *.eml).Count | Should -Be 12
    }
    It 'a batch of an Exchange Server takes the workers, and one that is not on a server refuses them' {
        $csv = Join-Path $script:Tmp 'mailboxes16.csv'
        Set-Content -LiteralPath $csv -Value "UserPrincipalName,Location`nalex@contoso.com,Primary" -Encoding utf8
        $text = Invoke-Entry @{ Mode = 'Export'; MailboxCsv = $csv; SourceServer = 'mail.contoso.com'; StorePath = (Join-Path $script:Tmp 'batch16-stores'); BatchName = 'Wave16'; Concurrency = 8; WhatIf = $true }
        $global:MbtEntryExit | Should -Be 0 -Because $text
        { Invoke-Entry @{ Mode = 'Export'; MailboxCsv = $csv; StorePath = (Join-Path $script:Tmp 'batch16-stores2'); BatchName = 'Wave16b'; Concurrency = 8; WhatIf = $true } } | Should -Throw '*Concurrency*'
    }
    It 'a batch passes the workers to every line, with the server' {
        $option = @{ AppOnly = $false; SignInUser = ''; OnPremisesSource = $true; OnPremises = $false; Pass = @{ SourceServer = 'https://mail.contoso.com/EWS/Exchange.asmx'; Concurrency = 8 } }
        $job = [pscustomobject]@{ Folder = (Join-Path $script:Tmp 'job'); EventsPath = (Join-Path $script:Tmp 'job\events.jsonl'); StopPath = (Join-Path $script:Tmp 'job\stop.request'); Id = 'export-ab12' }
        $row = [pscustomobject]@{ upn = 'alex@contoso.com'; location = 'Primary'; selection = ''; store = (Join-Path $script:Tmp 'store-row'); output = '' }
        $a = @(Get-MbtBatchChildArgument -Row $row -Option $option -Job $job -BatchId 'wave16')
        $a[($a.IndexOf('-Concurrency') + 1)] | Should -Be '8'
        $a[($a.IndexOf('-SourceServer') + 1)] | Should -Be 'https://mail.contoso.com/EWS/Exchange.asmx'
    }
}
