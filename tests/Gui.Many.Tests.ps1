#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Console: the work on many mailboxes and on a folder of PST files, on the real engine, the real worker and real child processes (support\gui-many.ps1): a list is made, read, run, stopped and
# continued, a folder of PST files is checked then repaired. The jobs of a list are stand-ins (support\batch-child.ps1). Each check is one test. Nothing here reaches the network.
BeforeDiscovery {
    $package = Join-Path (Split-Path $PSScriptRoot -Parent) 'package'
    $script = Join-Path $PSScriptRoot 'support\gui-many.ps1'
    $base = Join-Path ([IO.Path]::GetTempPath()) ('mbt-gui-many-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    # Start-Process does not quote the elements of -ArgumentList: each path is quoted (a path may contain a space)
    $process = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList @('-NoProfile', '-STA', '-File', "`"$script`"", '-Package', "`"$package`"", '-Work', "`"$base`"") -RedirectStandardOutput "$base.json" -RedirectStandardError "$base.err" -WindowStyle Hidden -PassThru
    $null = $process.WaitForExit(900000)
    $raw = if (Test-Path -LiteralPath "$base.json") { ([string](Get-Content -LiteralPath "$base.json" -Raw)).Trim() } else { '' }
    $err = if (Test-Path -LiteralPath "$base.err") { [string](Get-Content -LiteralPath "$base.err" -Raw) } else { '' }
    $result = $null
    try { $result = $raw | ConvertFrom-Json } catch { }
    $checks = @()
    if ($result) { $checks = @($result.Checks | ForEach-Object { @{ Name = [string]$_.Name; Ok = [bool]$_.Ok; Detail = [string]$_.Detail } }) }
    $checks += @{ Name = 'the console ran and reported (more than 12 checks)'; Ok = ($checks.Count -gt 12); Detail = "$($checks.Count) checks. $raw $err" }
    $script:ManyChecks = $checks
    Remove-Item -LiteralPath "$base.json", "$base.err", $base -Recurse -Force -ErrorAction SilentlyContinue
}

Describe 'Console: many mailboxes and folders of PST files, with real child processes' {
    It '<Name>' -ForEach $script:ManyChecks {
        $Ok | Should -BeTrue -Because $Detail
    }
}
