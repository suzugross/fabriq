# ========================================
# Pester v5 tests: how the runner modules launch a process and read its result
# ========================================
# Targets  : modules/standard/generic_batch_runner/batch_runner.ps1
#            modules/standard/generic_process_runner/process_runner.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Each module script is copied to TestDrive and run once in a child
# powershell.exe with kernel stubs. The batches only write their arguments to
# a file and end with an exit code. Show-Info waits 300 ms, so every batch has
# ended before the module waits for it: the case in which ExitCode was empty.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Harness = "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1"

    $script:SlowInfo = @'
function Resolve-ModuleDataPath { param($Path) return $Path }
function Expand-UserEnvironmentVariables { param($Value) return $Value }
function Remove-ZoneIdentifier { param($Path) }
function Show-Info { param($Message) Write-Host "[INFO] $Message"; Start-Sleep -Milliseconds 300 }
'@
    # A process that Start-Process hands over after it has ended: neither the
    # handle nor the exit code can be read any more. This happens by chance on
    # a slow computer, so the modules must not start anything this way.
    $script:LateReturn = $script:SlowInfo + @'

function Start-Process {
    param($FilePath, $ArgumentList, $WorkingDirectory, [switch]$PassThru, [switch]$NoNewWindow)
    $PSBoundParameters['NoNewWindow'] = $true
    $p = Microsoft.PowerShell.Management\Start-Process @PSBoundParameters
    Start-Sleep -Milliseconds 1000
    return $p
}
'@

    function Invoke-Runner {
        param([string]$Script, [object[]]$Rows, [string]$Prelude, [string]$Name)
        $dir = Join-Path $script:Work $Name
        $null = New-Item -ItemType Directory -Path $dir -Force
        $module = Join-Path $dir (Split-Path $Script -Leaf)
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot $Script) -Destination $module
        $Rows | Export-Csv -LiteralPath "$dir\rows.csv" -NoTypeInformation -Encoding UTF8
        Set-Content -LiteralPath "$dir\prelude.ps1" -Value $Prelude -Encoding Ascii
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:Harness `
            -ModuleScript $module -Csv "$dir\rows.csv" -Prelude "$dir\prelude.ps1" 2>&1
        return ($output | Out-String -Width 4096)
    }

    function New-EchoBatch {
        param([string]$Folder)
        $null = [System.IO.Directory]::CreateDirectory((Join-Path $script:Work $Folder))
        $path = Join-Path $script:Work "$Folder\echo.bat"
        # %~dp0 is not used: the result file name comes from the first argument.
        $lines = '@echo off', '>"%FABRIQ_TEST_OUT%\%~1.txt" echo [%2][%3][%4]', 'exit /b 0', ''
        [System.IO.File]::WriteAllText($path, ($lines -join "`r`n"), [System.Text.Encoding]::ASCII)
        return $path
    }

    function New-BatchRow {
        param($Description, $BatchPath, $Arguments, $TimeoutSec = '', $SuccessCodes = '')
        return [PSCustomObject]@{
            Enabled = 1; Description = $Description; BatchPath = $BatchPath
            Arguments = $Arguments; TimeoutSec = $TimeoutSec; SuccessCodes = $SuccessCodes
        }
    }

    $script:RcBat = Join-Path $script:Work 'rc.bat'
    [System.IO.File]::WriteAllText($script:RcBat, "@exit /b %1`r`n")
    $script:OldOut = $env:FABRIQ_TEST_OUT
    $env:FABRIQ_TEST_OUT = $script:Work
}

AfterAll {
    $env:FABRIQ_TEST_OUT = $script:OldOut
}

Describe 'generic_batch_runner: arguments and paths' {
    BeforeAll {
        $plain = New-EchoBatch 'plain'
        $japanese = -join [char[]](0x65E5, 0x672C, 0x8A9E)
        $rows = @(
            New-BatchRow 'quoted'      $plain 'quoted a1 "b 2"'
            New-BatchRow 'quotedfirst' $plain '"quotedfirst" "b 2" a1'
            New-BatchRow 'unquoted'    $plain 'unquoted a1 b2'
            New-BatchRow 'noargs'      $plain ''
            New-BatchRow 'space'       (New-EchoBatch 'with space') 'space a1 "b 2"'
            New-BatchRow 'amp'         (New-EchoBatch 'a & b')      'amp a1 "b 2"'
            New-BatchRow 'caret'       (New-EchoBatch 'a^b')        'caret a1 "b 2"'
            New-BatchRow 'paren'       (New-EchoBatch 'dir (x86)')  'paren a1 "b 2"'
            New-BatchRow 'japanese'    (New-EchoBatch $japanese)    'japanese a1 "b 2"'
        )
        $script:ArgOutput = Invoke-Runner -Script 'modules\standard\generic_batch_runner\batch_runner.ps1' `
            -Rows $rows -Prelude $script:SlowInfo -Name 'args'
    }

    It 'passes the arguments of <Name> to the batch' -TestCases @(
        @{ Name = 'quoted';      Expected = '[a1]["b 2"][]' }
        @{ Name = 'quotedfirst'; Expected = '["b 2"][a1][]' }
        @{ Name = 'unquoted';    Expected = '[a1][b2][]' }
        @{ Name = 'space';       Expected = '[a1]["b 2"][]' }
        @{ Name = 'amp';         Expected = '[a1]["b 2"][]' }
        @{ Name = 'caret';       Expected = '[a1]["b 2"][]' }
        @{ Name = 'paren';       Expected = '[a1]["b 2"][]' }
        @{ Name = 'japanese';    Expected = '[a1]["b 2"][]' }
    ) {
        param($Name, $Expected)
        Join-Path $script:Work "$Name.txt" | Should -Exist
        Get-Content -LiteralPath (Join-Path $script:Work "$Name.txt") | Should -BeExactly $Expected
    }

    It 'runs a batch without arguments' {
        # Without a first argument the result file is ".txt".
        Get-Content -LiteralPath (Join-Path $script:Work '.txt') | Should -BeExactly '[][][]'
    }

    It 'counts every row as Success' {
        $script:ArgOutput | Should -Match 'RESULT Success=9 Skip=0 Fail=0'
    }
}

Describe 'generic_batch_runner: exit codes' {
    BeforeAll {
        $slow = Join-Path $script:Work 'slow.bat'
        [System.IO.File]::WriteAllText($slow, "@ping -n 5 127.0.0.1 >nul`r`n")
        $rows = @(
            New-BatchRow 'zero'        $script:RcBat '0'
            New-BatchRow 'zerolimit'   $script:RcBat '0' '30'
            New-BatchRow 'allowed'     $script:RcBat '3010' '' '0, 3010'
            New-BatchRow 'notallowed'  $script:RcBat '3'
            New-BatchRow 'toolong'     $slow '' '1' '0,-1'
        )
        $script:CodeOutput = Invoke-Runner -Script 'modules\standard\generic_batch_runner\batch_runner.ps1' `
            -Rows $rows -Prelude $script:SlowInfo -Name 'codes'
    }

    It 'reads the exit code of a batch that ended before the wait' {
        $script:CodeOutput | Should -Match '\[SUCCESS\] zero \(ExitCode: 0\)'
        $script:CodeOutput | Should -Match '\[SUCCESS\] zerolimit \(ExitCode: 0\)'
    }

    It 'still applies SuccessCodes' {
        $script:CodeOutput | Should -Match '\[SUCCESS\] allowed \(ExitCode: 3010\)'
        $script:CodeOutput | Should -Match '\[ERROR\] notallowed \(ExitCode: 3, Expected: 0\)'
    }

    It 'reports a timeout as a failure even when the code of a killed process is allowed' {
        $script:CodeOutput | Should -Match '\[ERROR\] toolong : Timed out after 1s'
        $script:CodeOutput | Should -Match 'RESULT Success=3 Skip=0 Fail=2'
    }

    It 'reads the exit code however early the batch ends' {
        $output = Invoke-Runner -Script 'modules\standard\generic_batch_runner\batch_runner.ps1' `
            -Rows @((New-BatchRow 'early' $script:RcBat '0'), (New-BatchRow 'earlybad' $script:RcBat '3')) -Prelude $script:LateReturn -Name 'early'
        $output | Should -Match '\[SUCCESS\] early \(ExitCode: 0\)'
        $output | Should -Match '\[ERROR\] earlybad \(ExitCode: 3, Expected: 0\)'
    }
}

Describe 'generic_process_runner: exit codes' {
    BeforeAll {
        function New-ProcessRow {
            param($Description, $Code, $NoNewWindow, $WorkingDirectory = '')
            return [PSCustomObject]@{
                Enabled = 1; Description = $Description; ExecutablePath = "$env:SystemRoot\System32\cmd.exe"
                Arguments = "/c exit $Code"; WorkingDirectory = $WorkingDirectory; TimeoutSec = '0'; SuccessCodes = '0'
                NoNewWindow = $NoNewWindow; WaitProcessName = ''
            }
        }
    }

    It 'reads the exit code of a process that ended before the wait' {
        $output = Invoke-Runner -Script 'modules\standard\generic_process_runner\process_runner.ps1' -Name 'process' `
            -Prelude $script:SlowInfo -Rows @(
                New-ProcessRow 'same' 0 '1'
                New-ProcessRow 'own'  0 '0'
                New-ProcessRow 'bad'  4 '1'
            )
        $output | Should -Match '\[SUCCESS\] same \(ExitCode: 0\)'
        $output | Should -Match '\[SUCCESS\] own \(ExitCode: 0\)'
        $output | Should -Match '\[ERROR\] bad \(ExitCode: 4, Expected: 0\)'
        $output | Should -Match 'RESULT Success=2 Skip=0 Fail=1'
    }

    It 'reads the exit code however early the process ends, without a new window' {
        $output = Invoke-Runner -Script 'modules\standard\generic_process_runner\process_runner.ps1' -Name 'processearly' `
            -Prelude $script:LateReturn -Rows @((New-ProcessRow 'early' 0 '1'), (New-ProcessRow 'earlybad' 4 '1'))
        $output | Should -Match '\[SUCCESS\] early \(ExitCode: 0\)'
        $output | Should -Match '\[ERROR\] earlybad \(ExitCode: 4, Expected: 0\)'
    }

    It 'runs in a relative working folder, counted from the PowerShell location' {
        $null = New-Item -ItemType Directory -Path (Join-Path $script:Work 'processdir\sub') -Force
        $row = New-ProcessRow 'here' 0 '1' '.\sub'
        $row.Arguments = '/c cd'
        $output = Invoke-Runner -Script 'modules\standard\generic_process_runner\process_runner.ps1' -Name 'processdir' `
            -Prelude $script:SlowInfo -Rows @($row)
        $output | Should -Match '\[SUCCESS\] here \(ExitCode: 0\)'
        $output | Should -Match '(?m)\\processdir\\sub\s*$'
    }

    It 'fails with the reason when the exit code cannot be read' {
        $output = Invoke-Runner -Script 'modules\standard\generic_process_runner\process_runner.ps1' -Name 'processlost' `
            -Prelude $script:LateReturn -Rows @(New-ProcessRow 'lost' 0 '0')
        $output | Should -Match '\[ERROR\] lost : finished, but its exit code could not be read'
        $output | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
    }
}
