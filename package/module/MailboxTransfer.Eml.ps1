#Requires -Version 7.6
<#
    Mailbox Transfer - EML export and import (functions of the module, dot-sourced by MailboxTransfer.psm1).

        Export-MbtEml    a mailbox (Mail API $value), an export store or a PST  ->  a directory tree of .eml files + manifest.jsonl
        Import-MbtEml    a directory tree of .eml files  ->  folders of a mailbox (own MIME conversion + FastTransfer + importItem,
                         or -MimeConversion Exchange: Exchange converts through a draft)
        Compare-MbtEml   two .eml files: headers, structure, text bodies and attachment hashes

    The engine is in src\Engine.Mime.cs (parser, writer), Engine.EmlMapi.cs (MIME <-> MAPI), Engine.Eml.cs (export, comparison),
    Engine.EmlImport.cs (import).
#>

function Export-MbtEml {
    <#
    .SYNOPSIS
        Exports messages as .eml files: the folder tree becomes a directory tree, one .eml per message, manifest.jsonl (id, folder, file,
        subject, size, SHA-256, dates, state). Resumable (run it again: what is in the manifest with its file in place is not read again).
    .DESCRIPTION
        -Location (Live): a browse location of Primary or Archive; the messages are read with the Mail API (GET .../messages/{id}/$value,
        delegated Mail.Read), so the .eml is Exchange's own MIME. An auxiliary archive is not reachable: export it to a store or a PST first.
        -Store: an export store (FastTransfer streams), -PstPath: a PST (any location): the MIME is built from the MAPI properties.
        Items that are not messages (appointments, contacts, tasks...) and non-mail folders are reported in the result and the manifest, not exported.
        -WhatIf lists what would be written and writes nothing.
    #>
    [CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Live')]
    param(
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory, ParameterSetName = 'Live')]$Location,
        [Parameter(Mandatory, ParameterSetName = 'Store')]$Store,
        [Parameter(ParameterSetName = 'Store')][string]$MailboxId,
        [Parameter(Mandatory, ParameterSetName = 'Pst')][string]$PstPath,
        [string]$Folder,
        [ValidateRange(1, 16)][int]$Concurrency = 4,
        [switch]$NoResume,
        [switch]$NoTransportHeaders,
        # Live only: the messages that arrived in the mailbox inside this period (a [MailboxTransfer.ArrivalPeriod]); the others are left out and counted
        [Parameter(ParameterSetName = 'Live')]$Period,
        [int]$ProgressSeconds = 5,
        [Threading.CancellationToken]$CancellationToken = [Threading.CancellationToken]::None
    )
    Initialize-MbtEngine
    $reader = $null
    try {
        $source = switch ($PSCmdlet.ParameterSetName) {
            'Live' { [MailboxTransfer.LiveEmlSource]::new((Get-MbtBrowser -Location $Location -NoNonMailFolders), $Location) }
            'Store' { [MailboxTransfer.StoreEmlSource]::new($Store, $(if ($MailboxId) { $MailboxId } else { $null })) }
            'Pst' { $reader = [MailboxTransfer.PstReader]::Open($PstPath); [MailboxTransfer.PstEmlSource]::new($reader, [IO.Path]::GetFileNameWithoutExtension($PstPath)) }
        }
        if ($Concurrency -gt $source.MaxConcurrency) { throw [MailboxTransfer.TransferLimits]::Refusal($Concurrency) }
        if ($source -is [MailboxTransfer.MapiEmlSource]) { $source.Mime.UseTransportHeaders = -not $NoTransportHeaders }
        if ($Period -and $source -is [MailboxTransfer.LiveEmlSource]) { $source.Period = $Period }
        $o = [MailboxTransfer.EmlExportOptions]::new()
        $o.OutputDirectory = if ([IO.Path]::IsPathRooted($OutputPath)) { $OutputPath } else { Join-Path (Get-Location).Path $OutputPath }
        $o.WhatIf = -not $PSCmdlet.ShouldProcess($o.OutputDirectory, "Write .eml files from $($source.Description)")
        $o.Resume = -not $NoResume
        $o.Concurrency = $Concurrency
        $o.Cancellation = $CancellationToken
        $o.Progress = [MailboxTransfer.ConsoleProgress]::new($ProgressSeconds)
        if ($Folder) {
            $prefix = $Folder.Trim('/', '\').Replace('\', '/')
            $o.FolderFilter = [Func[string, bool]]{ param($p) $p -ieq $prefix -or $p.StartsWith($prefix + '/', [StringComparison]::OrdinalIgnoreCase) }.GetNewClosure()
        }
        Write-MbtItem INFO ("exporting {0} to {1}{2}" -f $source.Description, $o.OutputDirectory, $(if ($o.WhatIf) { ' (WhatIf: nothing is written)' }))
        # with an event log open (a job of the console) the folders are followed: the Run page lists them
        $follow = Start-MbtFolderEvents -Step export -StepEvents
        if ($follow) { $o.Folders = $follow.Tracker }
        try { return [MailboxTransfer.EmlExporter]::Run($source, $o) }
        finally { Stop-MbtFolderEvents $follow }
    } finally { if ($reader) { $reader.Dispose() } }
}

function Import-MbtEml {
    <#
    .SYNOPSIS
        Creates messages in a mailbox from .eml files (a directory tree, or one file), below the top-level folder -TargetRoot. Create only.
    .DESCRIPTION
        -MimeConversion Own (default): this tool's MIME parser builds the MAPI message, sent as a FastTransfer stream to importItem. No extra
        permission; works for every location, auxiliary archives included. The received time comes from the manifest of an export, else the
        X-MailboxTransfer-Received header, else the first Received header, else Date.
        -MimeConversion Exchange: Exchange converts the MIME: a draft is created with the Mail API (needs the delegated permission Mail.ReadWrite),
        exported, patched (not a draft, read state, received time), imported, and the draft is deleted.
        -IncludeFolder / -ExcludeFolder: only some folders (paths below the import folder, wildcards * and ?; a path chooses the folder and what is below it,
        an exclusion wins). The files of the other folders are left out and counted (Filtered).
        Resumable: import-state.jsonl (in the import folder, or -StatePath). -WhatIf lists the files and creates nothing.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$MailboxId,
        [Parameter(Mandatory)][string]$TargetRoot,
        [ValidateSet('Own', 'Exchange')][string]$MimeConversion = 'Own',
        [switch]$Unread,
        [switch]$NoResume,
        [string[]]$IncludeFolder,
        [string[]]$ExcludeFolder,
        [string]$StatePath,
        [int]$ProgressSeconds = 5,
        [Threading.CancellationToken]$CancellationToken = [Threading.CancellationToken]::None
    )
    Initialize-MbtEngine
    $onPremises = Test-MbtExchangeMailboxId $MailboxId
    if ($onPremises -and $MimeConversion -eq 'Exchange') { throw '-MimeConversion Exchange asks Exchange Online (the Mail API of Microsoft Graph) to convert each message: it is not available for a mailbox of an Exchange Server. Use -MimeConversion Own (the default).' }
    $s = if ($onPremises) { $null } else { Get-MbtSession }
    $run = [MailboxTransfer.EmlImportRun]::new()
    $run.Path = (Resolve-Path -LiteralPath $Path).Path
    $run.Api = Get-MbtMailboxApi -MailboxId $MailboxId
    $run.MailboxId = $MailboxId
    $run.TargetRoot = $TargetRoot
    $run.WhatIf = -not $PSCmdlet.ShouldProcess("$MailboxId folder $TargetRoot", "Create messages from $($run.Path)")
    $run.Resume = -not $NoResume
    $run.Unread = [bool]$Unread
    foreach ($f in @($IncludeFolder | Where-Object { $_ })) { $run.IncludeFolders.Add($f) }
    foreach ($f in @($ExcludeFolder | Where-Object { $_ })) { $run.ExcludeFolders.Add($f) }
    if ($StatePath) { $run.StatePath = $StatePath }
    $run.Cancellation = $CancellationToken
    $run.Progress = [MailboxTransfer.ConsoleProgress]::new($ProgressSeconds)
    if ($MimeConversion -eq 'Exchange') {
        $run.Conversion = [MailboxTransfer.EmlConversion]::Exchange
        if ($s.Token -and -not ('Mail.ReadWrite' -in $s.Token.Scopes)) {
            throw "-MimeConversion Exchange creates a draft with the Mail API and needs the $(if (Test-MbtAppOnly $s) { 'application' } else { 'delegated' }) permission Mail.ReadWrite, which is not in the token (permissions: $($s.Token.Scopes -join ' ')). Grant it to the application (not done by this tool) or use -MimeConversion Own."
        }
        $run.Exchange = [MailboxTransfer.EmlExchangeConverter]::new($s.Api, $MailboxId, $MailboxId)
    }
    Write-MbtItem INFO ("importing {0} into {1} below '{2}' ({3} conversion){4}" -f $run.Path, $MailboxId, $TargetRoot, $MimeConversion, $(if ($run.WhatIf) { ' (WhatIf: nothing is created)' }))
    $follow = Start-MbtFolderEvents -Step send -StepEvents
    if ($follow) { $run.Folders = $follow.Tracker }
    try { return [MailboxTransfer.EmlImporter]::Run($run) }
    finally { Stop-MbtFolderEvents $follow }
}

function Resolve-MbtEmlUnknown {
    <#
    .SYNOPSIS
        Settles the .eml files an import left Unknown (the request may have created the item: a timeout, a 5xx, an answer that could not be read, a run stopped or killed inside the request).
    .DESCRIPTION
        An Unknown file is never imported again by itself. After looking in the mailbox: -As Imported (the item is there: the file becomes Done) or -As NotImported (it is not: the file becomes
        Failed and the next run imports it). -File: the files as the state lists them (relative paths); without it every Unknown file of the state. Appends to import-state.jsonl; returns the files settled.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][ValidateSet('Imported', 'NotImported')][string]$As,
        [string[]]$File,
        [string]$StatePath
    )
    Initialize-MbtEngine
    if (-not $StatePath) {
        $item = Get-Item -LiteralPath $Path
        $StatePath = Join-Path $(if ($item.PSIsContainer) { $item.FullName } else { $item.DirectoryName }) ([MailboxTransfer.EmlImporter]::StateName)
    }
    if (-not (Test-Path -LiteralPath $StatePath)) { throw "No import state at ${StatePath}: nothing to settle." }
    if (-not $PSCmdlet.ShouldProcess($StatePath, "Settle the Unknown files as $As")) { return @() }
    return @([MailboxTransfer.EmlImporter]::Resolve($StatePath, ($As -eq 'Imported'), $(if ($File) { [string[]]$File })))
}

function Compare-MbtEml {
    <# Compares two .eml files (or byte arrays): headers, structure, text bodies, attachment hashes. Returns the comparison (.Items, .Differences, .ContentEqual, .Identical). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Left, [Parameter(Mandatory)]$Right)
    Initialize-MbtEngine
    $l = if ($Left -is [byte[]]) { $Left } else { [IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Left).Path) }
    $r = if ($Right -is [byte[]]) { $Right } else { [IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Right).Path) }
    return [MailboxTransfer.EmlCompare]::Compare($l, $r)
}

# SIG # Begin signature block
# MIImFwYJKoZIhvcNAQcCoIImCDCCJgQCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB5Kh73G/RXwnmO
# dlZjJfSiO4J1d8wtYqG7U0oIe000lKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCA7A6PdjSxL
# eqLsAYa9LQRDvj0nGMVs9EnnEH2x3XQ8NTANBgkqhkiG9w0BAQEFAASCAgCZ6D7C
# ISdbH35prigEj62eeQhwjI4Ta4iKnZS9NF4wW20Z/NZUF2n3TTyo8UYsMYB4jVY/
# 0ZFFw+SWYA/a0Vn/gXFku2Sz0/YTNRpk/vLjHQxL19hYx5SsjpqfqJPYihbMh/cV
# kc/IDwPJGOT8e3L08zatp7NRyLwvbjhk4RBwbgmxwFEd4EJCqtbGgEaXI82aVKjt
# +lSmd/WmmtERmdQRgiuIXOK7N1AYQAIOAHK/QM5FEBU8aEv7HVZk3NA+Fnb2jgDG
# Xvp9iXKka5SdIXYarZXLfGL3XJgi4oW/I7LymtYLxR8aSefIS2srBVXR8avutG2N
# WdT34PSNrdtwXgx9vsX2a+r3o6XjocVxwIFs1GF+Qhx69Rk/v+NaOzKtOXEgIPUN
# 6LP4EpJ5JBCsmdzwtapCahw99DcZ5PUFyhb890cm0APnRgHvbyIW3d98jdYhBeSZ
# f2hEbp5yaLY5Q7DDjdQS6o6TrlWw58ooe4AFXkQ0zPyr/Gc21VoWIB0MdaK4ASOn
# 81BtXVAl37m+UydwjnIs7xGuKZxD7iRQc7pn5rkD7k2G9rrRBahWReTtRDEEmBEk
# KB4tP4TTNRrHddZZ56i0vGk8UFaHoxanpG+wiBGqXoZOUcxE/mOo46ai9U9WtzWC
# mOi456EprUSc2Cwe/SJzDUJfb0PpDw6x55Mu4KGCFLswghS3BgorBgEEAYI3AwMB
# MYIUpzCCFKMGCSqGSIb3DQEHAqCCFJQwghSQAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgXYYlO+fvm+JPsyupFynjP0rtAIrW3i2IlIwUn7rEGuoCCAZwrAYf3bbe
# GA8yMDI2MTIxMTA3MjQxOFowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjExMDcyNDE4WjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgZEc0lZxsxhxL+Z4xkBqo1hZ7MSzN
# Fci8xo//0u68g24wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRHMEUCIQD9VgUYuzT/
# ylOsXwVuFHlB1vloDnLxlPpSVE+Z/Lr6YwIgcirdYpXia+OqmY59baxgPgQFIwsy
# Rnoc915lg3eIf7o=
# SIG # End signature block
