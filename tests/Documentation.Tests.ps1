#Requires -Version 7.6
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# The guides as they are read: the HTML in the release ZIP (no Markdown guide next to it) and the README on GitHub.
# No network: only the files of the repository are read.

BeforeAll {
    $script:Repo = Split-Path $PSScriptRoot -Parent
    $script:Docs = Join-Path $script:Repo 'package\docs'
    # what the release ships next to the HTML guides (tools\New-MailboxTransferPackage.ps1 leaves the Markdown guides out)
    $script:Shipped = @('MailboxTransfer-Guide.html', 'MailboxTransfer-UserGuide.html', 'MailboxTransfer-Setup.html', 'MailboxTransfer-Events.md')
    $script:Ids = @{}
    function Get-HtmlIds([string]$Name) {
        if (-not $script:Ids.ContainsKey($Name)) {
            $text = [IO.File]::ReadAllText((Join-Path $script:Docs $Name))
            $script:Ids[$Name] = [Collections.Generic.HashSet[string]]::new([string[]]@([regex]::Matches($text, '\sid="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }))
        }
        $script:Ids[$Name]
    }
}

Describe 'The HTML guides of the release' {
    It '<Name> links only to files of the release, and every anchor lands on a heading' -ForEach @(
        @{ Name = 'MailboxTransfer-Guide.html' }, @{ Name = 'MailboxTransfer-UserGuide.html' }, @{ Name = 'MailboxTransfer-Setup.html' }) {
        $text = [IO.File]::ReadAllText((Join-Path $script:Docs $Name))
        $problems = foreach ($href in @([regex]::Matches($text, '<a href="([^"]*)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)) {
            if ($href -match '^(https?:|mailto:|data:)') { continue }
            $target, $frag = $href -split '#', 2
            if ($target -and $target -notin $script:Shipped) { "not in the release: $href"; continue }
            $file = if ($target) { $target } else { $Name }
            if ($frag -and $file -like '*.html' -and -not (Get-HtmlIds $file).Contains($frag)) { "no such heading: $href" }
        }
        $problems | Should -BeNullOrEmpty
    }

    It '<Name> names its own source in the footer' -ForEach @(
        @{ Name = 'MailboxTransfer-Guide.html' }, @{ Name = 'MailboxTransfer-UserGuide.html' }, @{ Name = 'MailboxTransfer-Setup.html' }) {
        $text = [IO.File]::ReadAllText((Join-Path $script:Docs $Name))
        $text | Should -Match ('from ' + [regex]::Escape([IO.Path]::ChangeExtension($Name, '.md')) + '</footer>')
    }
}

Describe 'The README of the repository' {
    It 'links only to files that exist, from the repository root' {
        $text = [IO.File]::ReadAllText((Join-Path $script:Repo 'README.md'))
        $text = [regex]::Replace($text, '(?s)```.*?```', '')
        $links = @([regex]::Matches($text, '\]\(([^)\s]+)\)') | ForEach-Object { $_.Groups[1].Value }) +
                 @([regex]::Matches($text, '(?:href|src|srcset)="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        $missing = foreach ($link in ($links | Sort-Object -Unique)) {
            if ($link -match '^(https?:|mailto:|#)') { continue }
            $path = Join-Path $script:Repo (($link -split '#', 2)[0])
            if (-not (Test-Path -LiteralPath $path)) { $link }
        }
        $missing | Should -BeNullOrEmpty
    }

    It 'shows the banner and the pictures of the documentation' {
        $text = [IO.File]::ReadAllText((Join-Path $script:Repo 'README.md'))
        $text | Should -Match 'readme-banner-light\.svg'
        ([regex]::Matches($text, '<picture>')).Count | Should -BeGreaterThan 5
    }
}
