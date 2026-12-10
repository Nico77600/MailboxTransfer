#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# The app registration script ships in the release (setup\) and the Setup guide describes it: both must agree.
# No network: the script is only parsed, never run.

BeforeAll {
    $script:Repo = Split-Path $PSScriptRoot -Parent
    $script:Script = Join-Path $script:Repo 'package\setup\New-MbtAppRegistration.ps1'
    $script:Guide = Join-Path $script:Repo 'package\docs\MailboxTransfer-Setup.md'
}

Describe 'The app registration script' {
    It 'is in the package, under setup\' {
        $script:Script | Should -Exist
    }

    It 'parses without error and supports -WhatIf' {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Script, [ref]$tokens, [ref]$errors)
        $errors | Should -BeNullOrEmpty
        $binding = $ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq 'CmdletBinding' }
        $binding | Should -Not -BeNullOrEmpty
        ($binding.NamedArguments | Where-Object ArgumentName -EQ 'SupportsShouldProcess') | Should -Not -BeNullOrEmpty
    }

    It 'shows its help with Get-Help' {
        (Get-Help $script:Script).Synopsis | Should -Match 'Creates the Entra ID app registration'
    }

    It 'is no longer marked as a draft' {
        Get-Content -LiteralPath $script:Script -Raw | Should -Not -Match 'DRAFT'
    }

    It 'has every option the Setup guide lists' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Script, [ref]$null, [ref]$null)
        $parameters = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $guide = Get-Content -LiteralPath $script:Guide -Raw
        $chapter = [regex]::Match($guide, '(?s)## 4\. Register the app with the script(.*?)\n## 5\.').Groups[1].Value
        $chapter | Should -Not -BeNullOrEmpty
        $options = @([regex]::Matches($chapter, '`-([A-Za-z]+)') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
        $options.Count | Should -BeGreaterThan 5
        foreach ($o in $options) { $parameters | Should -Contain $o -Because "the Setup guide documents -$o" }
    }

    It 'is called from the setup folder in the Setup guide, never from tools' {
        $guide = Get-Content -LiteralPath $script:Guide -Raw
        $guide | Should -Match ([regex]::Escape('.\setup\New-MbtAppRegistration.ps1'))
        $guide | Should -Not -Match ([regex]::Escape('tools\New-MbtAppRegistration.ps1'))
    }
}
