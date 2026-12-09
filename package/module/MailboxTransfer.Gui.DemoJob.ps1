#Requires -Version 7.6
<#
.SYNOPSIS
    Mailbox Transfer console - a job that only writes events (demonstration and tests).

.DESCRIPTION
    Takes the place of Invoke-MailboxTransfer.ps1 for `Start-MailboxTransferConsole.ps1 -Demo` and for the tests of the console: it writes the
    events of a task (package\docs\MailboxTransfer-Events.md) at a pace of its own, obeys the stop file, and ends with a result. It touches no
    mailbox, no file other than the events file, and needs no network. Every other argument of the real script is accepted and ignored.
#>
param(
    [string]$EventsFile, [string]$StopFile, [string]$JobId = 'demo',
    [ValidateSet('export', 'import', 'repair', 'check')][string]$Scenario = 'export',
    [double]$Speed = 1,
    [ValidateSet('complete', 'decision', 'error')][string]$Ending = 'complete',
    [Parameter(ValueFromRemainingArguments)]$Rest
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('Speed') -and $env:MBT_DEMO_SPEED) { $Speed = [double]$env:MBT_DEMO_SPEED }
if ($PSBoundParameters.ContainsKey('Rest') -and $Rest) {
    # the real script takes -Mode, the console passes it: the scenario follows the mode when it is known
    $i = [array]::IndexOf($Rest, '-Mode')
    if ($i -ge 0 -and ($i + 1) -lt $Rest.Count -and -not $PSBoundParameters.ContainsKey('Scenario')) {
        $Scenario = switch -Regex ($Rest[$i + 1]) { 'Import' { 'import' } 'RepairPst' { 'repair' } 'CheckPst' { 'check' } default { 'export' } }
    }
}

# the period of an export (-ReceivedFrom / -ReceivedTo), as the console gives it: yyyy-MM-dd
$periodFrom = ''; $periodTo = ''
if ($PSBoundParameters.ContainsKey('Rest') -and $Rest) {
    for ($i = 0; $i -lt $Rest.Count - 1; $i++) {
        if ([string]$Rest[$i] -in '-ReceivedFrom', '-ArrivedFrom') { $periodFrom = [string]$Rest[$i + 1] }
        if ([string]$Rest[$i] -in '-ReceivedTo', '-ArrivedTo') { $periodTo = [string]$Rest[$i + 1] }
    }
}
$period = $null
if ($Scenario -eq 'export' -and ($periodFrom -or $periodTo)) {
    $period = [ordered]@{ text = $(if ($periodFrom -and $periodTo) { "received between $periodFrom and $periodTo" } elseif ($periodFrom) { "received from $periodFrom" } else { "received until $periodTo" }) }
    if ($periodFrom) { $period.from = $periodFrom }
    if ($periodTo) { $period.to = $periodTo }
}

function Write-Evt([hashtable]$e) {
    $e.v = 1; $e.t = [datetime]::UtcNow.ToString('o')
    ($e | ConvertTo-Json -Compress -Depth 6) | Add-Content -LiteralPath $EventsFile -Encoding utf8
}
function Test-Stop { return ($StopFile -and (Test-Path -LiteralPath $StopFile)) }
function Pause-Demo([double]$Seconds) { Start-Sleep -Milliseconds ([int]($Seconds * 1000 / [math]::Max(0.01, $Speed))) }

$steps = switch ($Scenario) {
    'export' { @(@{ id = 'tree'; title = 'Read the folder tree' }, @{ id = 'list'; title = 'List the items you chose' }, @{ id = 'download'; title = 'Download the items' }, @{ id = 'verify'; title = 'Check the downloads' }) }
    'import' { @(@{ id = 'check'; title = 'Verify the export store' }, @{ id = 'folders'; title = 'Create the folders' }, @{ id = 'send'; title = 'Send the items' }, @{ id = 'reconcile'; title = 'Check the uncertain items' }, @{ id = 'final'; title = 'Final check' }) }
    'repair' { @(@{ id = 'before'; title = 'Check the file (before)' }, @{ id = 'scan'; title = 'Scan and read what can be read' }, @{ id = 'write'; title = 'Write the new file' }, @{ id = 'after'; title = 'Check the new file (after)' }) }
    default { @(@{ id = 'check'; title = 'Check the file' }) }
}
$planEvent = @{ e = 'plan'; job = $JobId; task = $Scenario; steps = $steps }
if ($period) { $planEvent.period = $period }
Write-Evt $planEvent
$work = switch ($Scenario) { 'import' { 'send' } 'repair' { 'write' } 'check' { 'check' } default { 'download' } }
$total = 40; $bytesTotal = 4GB
foreach ($s in $steps) {
    Write-Evt @{ e = 'step'; id = $s.id; state = 'running'; done = 0; total = $(if ($s.id -eq $work) { $total } else { 0 }) }
    if ($s.id -eq $work) {
        for ($i = 1; $i -le $total; $i++) {
            if (Test-Stop) {
                Write-Evt @{ e = 'info'; msg = 'Stop requested: the items in flight are finished.' }
                Write-Evt @{ e = 'result'; exit = 2; complete = $false; next = 'continue'; reason = 'stopped'; counts = @{ done = $i; pending = $total - $i } }
                exit 2
            }
            Write-Evt @{ e = 'step'; id = $s.id; state = 'running'; done = $i; total = $total; bytes = [long]($bytesTotal * $i / $total); bytesTotal = [long]$bytesTotal }
            if ($i % 10 -eq 0) { Write-Evt @{ e = 'rate'; window = '5m'; gibPerHour = 3.9 } }
            if ($i -eq 15) { Write-Evt @{ e = 'wait'; reason = 'throttle'; seconds = 3; count = 1; waited = 3 } }
            Pause-Demo 0.4
        }
    } else { Pause-Demo 0.5 }
    if ($period -and $s.id -eq 'list') { Write-Evt @{ e = 'step'; id = 'list'; state = 'done'; msg = '14 items outside the period left out; 1 without a date kept' } }
    else { Write-Evt @{ e = 'step'; id = $s.id; state = 'done' } }
}
switch ($Ending) {
    'decision' { Write-Evt @{ e = 'decision'; key = '42'; msg = 'Two items in the folder could be this one. We do not guess.'; candidates = @('A', 'B') }; Write-Evt @{ e = 'result'; exit = 3; complete = $false; next = 'decide'; counts = @{ done = $total - 1; unknown = 1 } }; exit 3 }
    'error' { Write-Evt @{ e = 'error'; code = 'disk-full'; msg = 'The disk is full.'; tech = 'IOException: There is not enough space on the disk.' }; Write-Evt @{ e = 'result'; exit = 1; complete = $false; next = 'retry' }; exit 1 }
    default {
        $counts = @{ done = $total; failed = 0; bytes = [long]$bytesTotal; recovered = $total; partial = 0; lost = 0; before = @{ errors = 6; warnings = 5 }; after = @{ errors = 0; warnings = 0 } }
        if ($period) { $counts.kept = $total + 1; $counts.outsidePeriod = 14; $counts.withoutDate = 1; $counts.periodDate = 'received'; $counts.periodNote = 'received date of the messages' }
        Write-Evt @{ e = 'result'; exit = 0; complete = $true; next = 'done'; counts = $counts }
        exit 0
    }
}

# SIG # Begin signature block
# MIImFgYJKoZIhvcNAQcCoIImBzCCJgMCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBLYP8S7vv+JMIG
# R81gDe6a3BLGIqYVao7ME6D5vhojVKCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCCm4ZCZ+8Nq
# mr+ZdnStFVzgBbQKyIkr9ifHMFS4neMEEzANBgkqhkiG9w0BAQEFAASCAgAeyJYe
# DSv/tW/cgzVEAElymSnD03DxGvkeLwAI88FyKgIq1z/GZ2iGEQDPxs11zlao34LZ
# Ov90pGH2runkaTxDIBoJBSV8P69IUhu4bNWFE7GEEP1Huai8cDytlrZnuId87k7h
# EV1GFYqFvVcTAtN7fbxhvQwqJ8px5FvMsAdAYo/3pWfPNKkj+k/PKez2JsPlSFfg
# 3FnqePtI9JQiFtFr/OS5gINa7FFSq5xjSxhdmrjAwaqDoFSuZfVfrsFeh847txJJ
# PA9qO5+6IM8fhdRC8W5ed8pqy6JDkSnAJnJ4pXKsbnjfuKgPIlICgFQfGYMfADJI
# 3ot8kzMedgxryonTSZwTCOlmozaxFQNtvob4IacoI0pAWFbUOhRIDQV9T9bmF83x
# 17hJTNBsCeYuZm9FQ9ltgBbkroi+B2Awhn+2YYOxqhJY6+i5p8ctxLiYcU8+/xlL
# lZEfF24GOoXaf8e8jQt0pMEcMfEbTev18FB1PjBaCjDdDlQZaHEeTdS8yNj8R8Ua
# +LEitbQSrlg2g+Za8F4zpxtQswuzUlhQA9NaUvNFdM96GfzlIKbnJdTv3DcMSsHT
# fCDtzXtV70dJN4KUNSq/btSup1gGqtxdItRHutRjbfbFrQ2ZMR0xBNiTnwBMUSqQ
# kwK46N8sQFOaT7dJctKpqQ/I91KQ8ho4/6OERqGCFLowghS2BgorBgEEAYI3AwMB
# MYIUpjCCFKIGCSqGSIb3DQEHAqCCFJMwghSPAgEDMQ0wCwYJYIZIAWUDBAIBMHcG
# CyqGSIb3DQEJEAEEoGgEZjBkAgEBBgwrBgEEAYKpMAEDBgEwMTANBglghkgBZQME
# AgEFAAQgM6sb4r8C5YF5xDk2dfEK89MEHHvZo8owCVOqh3CJIRoCCHygpgMDWK1W
# GA8yMDI2MTIwOTEyMzQyMVowAwIBAaCCEacwggTzMIIC26ADAgECAhBUQ/g3vVru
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
# DxcNMjYxMjA5MTIzNDIxWjAoBgkqhkiG9w0BCTQxGzAZMAsGCWCGSAFlAwQCAaEK
# BggqhkjOPQQDAjAvBgkqhkiG9w0BCQQxIgQgThdFk2VjCd132htX7qbeGehd2zrS
# xpIE+E94szbyHo0wgcgGCyqGSIb3DQEJEAIvMYG4MIG1MIGyMIGvBCBXT+oXqvpe
# fGormwjJmLFzXkULOHPKROaiTKCTDmPzsDCBijB2pHQwcjELMAkGA1UEBhMCVVMx
# DjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wg
# Q29ycDEuMCwGA1UEAwwlU1NMLmNvbSBUaW1lc3RhbXBpbmcgSXNzdWluZyBSU0Eg
# Q0EgMgIQVEP4N71a7hgBhHK4XNqO4zAKBggqhkjOPQQDAgRGMEQCIG4oJvF2RSbC
# o5VQdejJd5GZiai9unOxv2pLBH2PFwovAiAkFo+5TmstfOksCI02KSJ7qrm6mvZm
# yJm4yjx+sUCm3w==
# SIG # End signature block
