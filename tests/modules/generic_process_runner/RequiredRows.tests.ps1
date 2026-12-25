# ========================================
# Pester v5 tests: rows whose executable is missing, with and without Required
# ========================================
# Target   : modules/standard/generic_process_runner/process_runner.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The module script is copied to TestDrive and run in a child powershell.exe
# with kernel stubs. All cases run together in one child: every case has its
# own rows, and its output starts with a CASE line. The only program that is
# started is cmd.exe /c exit 0.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $repoRoot = Get-FabriqRepoRoot
    $work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $harness = "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1"
    $module = Join-Path $work 'process_runner.ps1'
    Copy-Item -LiteralPath (Join-Path $repoRoot 'modules\standard\generic_process_runner\process_runner.ps1') -Destination $module

    $cmd = "$env:SystemRoot\System32\cmd.exe"
    $gone = Join-Path $work 'no_such.exe'
    # No "Required" key = the CSV has no such column.
    function New-Row {
        param($Description, $Path, $Required, $WorkingDirectory = '')
        $row = [ordered]@{
            Enabled = 1; Description = $Description; ExecutablePath = $Path; Arguments = '/c exit 0'
            WorkingDirectory = $WorkingDirectory; TimeoutSec = '30'; SuccessCodes = '0'; NoNewWindow = '1'
            Segment = ''; WaitProcessName = ''
        }
        if ($PSBoundParameters.ContainsKey('Required')) { $row.Required = $Required }
        return [PSCustomObject]$row
    }

    $cases = [ordered]@{
        nocolumn   = @(New-Row 'a' $gone)
        blank      = @(New-Row 'a' $gone '')
        zero       = @(New-Row 'a' $gone '0')
        one        = @(New-Row 'a' $gone '1')
        padded     = @(New-Row 'a' $gone ' 1 ')
        typo       = @(New-Row 'a' $gone 'yes')
        emptypath  = @(New-Row 'a' '' '1')
        folder     = @(New-Row 'a' $work '1')
        nodrive    = @(New-Row 'a' 'tool.exe' '1' '?:\none')
        found      = @(New-Row 'a' $cmd '1')
        mixed      = @((New-Row 'first' $cmd '0'), (New-Row 'lost' $gone '1'), (New-Row 'optional' $gone '0'), (New-Row 'last' $cmd '1'))
        mixedskip  = @((New-Row 'first' $cmd), (New-Row 'lost' $gone))
    }
    foreach ($name in $cases.Keys) {
        $cases[$name] | Export-Csv -LiteralPath "$work\$name.csv" -NoTypeInformation -Encoding UTF8
    }

    # The harness runs the module once with -Csv; this wrapper is what it runs.
    $wrapper = Join-Path $work 'all_cases.ps1'
    Set-Content -LiteralPath $wrapper -Encoding Ascii -Value @(
        "foreach (`$case in '$($cases.Keys -join "','")') {"
        '    Write-Host "CASE $case"'
        '    $Csv = Join-Path $PSScriptRoot "$case.csv"'
        # A missing drive makes Join-Path write an error; the row still counts.
        '    & (Join-Path $PSScriptRoot "process_runner.ps1") 2>$null | Out-Host'
        '}'
    )
    $prelude = Join-Path $work 'prelude.ps1'
    Set-Content -LiteralPath $prelude -Encoding Ascii -Value @(
        'function Resolve-ModuleDataPath { param($Path) return $Path }'
        'function Expand-UserEnvironmentVariables { param($Value) return $Value }'
        'function Remove-ZoneIdentifier { param($Path) }'
    )
    $text = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
        -ModuleScript $wrapper -Csv "$work\one.csv" -Prelude $prelude 2>&1 | Out-String -Width 4096

    $script:Out = @{}
    foreach ($part in ($text -split '(?m)^CASE ' | Select-Object -Skip 1)) {
        $name, $body = $part -split '\r?\n', 2
        $script:Out[$name.Trim()] = $body
    }
}

Describe 'generic_process_runner: a missing executable' {
    It 'is skipped when Required is <Case>' -TestCases @(
        @{ Case = 'nocolumn' }
        @{ Case = 'blank' }
        @{ Case = 'zero' }
    ) {
        param($Case)
        $script:Out[$Case] | Should -Match 'RESULT Success=0 Skip=1 Fail=0'
        $script:Out[$Case] | Should -Match '\[SKIP\] Executable not found: '
        $script:Out[$Case] | Should -Match 'a \[NOT FOUND\]'
        $script:Out[$Case] | Should -Not -Match 'REQUIRED|marked Required|unknown Required'
    }

    It 'is a failure when Required is 1 (<Case>)' -TestCases @(
        @{ Case = 'one';       Reason = 'Executable not found: ' }
        @{ Case = 'padded';    Reason = 'Executable not found: ' }
        @{ Case = 'emptypath'; Reason = 'ExecutablePath is empty' }
        @{ Case = 'folder';    Reason = 'Executable not found: ' }
        @{ Case = 'nodrive';   Reason = '' }
    ) {
        param($Case, $Reason)
        $script:Out[$Case] | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
        $script:Out[$Case] | Should -Match "\[ERROR\] a : $Reason.*\(Required\)"
        $script:Out[$Case] | Should -Match 'a \[NOT FOUND - REQUIRED\]'
        $script:Out[$Case] | Should -Match '1 of them are marked Required'
        $script:Out[$Case] | Should -Not -Match 'will be skipped|unknown Required'
    }

    It 'is a failure with a warning when the Required value is unknown' {
        $script:Out['typo'] | Should -Match "\[WARNING\] a : unknown Required value 'yes' - treated as 1"
        $script:Out['typo'] | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
    }

    It 'does not stop the other rows' {
        $script:Out['mixed'] | Should -Match '\[SUCCESS\] first '
        $script:Out['mixed'] | Should -Match '\[SUCCESS\] last '
        $script:Out['mixed'] | Should -Match 'RESULT Success=2 Skip=1 Fail=1'
    }

    It 'keeps the old result when the column is absent and another row succeeds' {
        $script:Out['mixedskip'] | Should -Match 'RESULT Success=1 Skip=1 Fail=0'
    }
}

Describe 'generic_process_runner: an executable that exists' {
    It 'runs as before with Required=1' {
        $script:Out['found'] | Should -Match 'RESULT Success=1 Skip=0 Fail=0'
        $script:Out['found'] | Should -Match 'Required: Yes'
        $script:Out['found'] | Should -Not -Match 'NOT FOUND'
    }
}
