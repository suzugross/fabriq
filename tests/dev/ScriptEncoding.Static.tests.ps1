# ========================================
# Pester v5 test: scripts without a BOM must parse on every Windows language
# ========================================
# Targets  : every .ps1 of the repository
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Windows PowerShell 5.1 reads a script without a BOM in the ANSI code page of
# the system. On an English system (1252) the last byte of a UTF-8 em dash
# becomes a curly double quote, which ends the string and breaks the script,
# while the same file parses on a Japanese system (932). A Japanese machine
# therefore never shows the problem. This test decodes the bytes itself, so
# the result does not depend on the machine it runs on.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = (Get-FabriqRepoRoot).TrimEnd('\')
    $script:Folders = 'kernel', 'modules', 'apps', 'commands', 'profiles', 'dev', 'tests'

    # Returns "<code page>: line N: message" for the first error, or $null
    function Get-AnsiParseError {
        param([byte[]]$Bytes, [int]$CodePage)
        $text = [System.Text.Encoding]::GetEncoding($CodePage).GetString($Bytes)
        $errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$errors)
        if ($errors.Count -eq 0) { return $null }
        return "${CodePage}: line $($errors[0].Extent.StartLineNumber): $($errors[0].Message)"
    }

    function Test-NeedsAnsiCheck {
        param([byte[]]$Bytes)
        if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return $false }
        # Latin-1 maps every byte to the same code point
        return [System.Text.Encoding]::GetEncoding(28591).GetString($Bytes) -match '[\x80-\xFF]'
    }
}

Describe 'Scripts without a BOM' {

    It 'parse in the English (1252) and the Japanese (932) code page' {
        $scripts = @($script:Folders | ForEach-Object {
            Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot $_) -Filter '*.ps1' -Recurse -File })
        $scripts.Count | Should -BeGreaterThan 100

        $broken = foreach ($file in $scripts) {
            $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
            if (-not (Test-NeedsAnsiCheck $bytes)) { continue }
            foreach ($codePage in 1252, 932) {
                $found = Get-AnsiParseError -Bytes $bytes -CodePage $codePage
                if ($found) { "$($file.FullName.Substring($script:RepoRoot.Length + 1)) [$found]" }
            }
        }
        $broken | Should -BeNullOrEmpty -Because 'these files need a UTF-8 BOM or ASCII only'
    }

    It 'are really checked: an em dash in a string breaks in 1252 and passes with a BOM' {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes('Write-Host "a ' + [char]0x2014 + ' b"')
        Test-NeedsAnsiCheck $bytes | Should -BeTrue
        Get-AnsiParseError -Bytes $bytes -CodePage 1252 | Should -Match '^1252: line 1'
        Test-NeedsAnsiCheck ([byte[]](0xEF, 0xBB, 0xBF) + $bytes) | Should -BeFalse
    }
}
