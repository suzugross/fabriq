# ========================================
# Pester v5 tests: process_killer stops what is listed and nothing else
# ========================================
# Target   : modules/standard/process_killer
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: Get-Process, Stop-Process and Get-CimInstance are replaced by
# functions that work on a list, so no process of this PC can be stopped. The
# one test with the real commands starts its own program under a unique name.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work     = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that Status is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    $script:Main = Join-Path $script:Work 'process_killer.ps1'
    $text = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'modules\standard\process_killer\process_killer.ps1'))
    [System.IO.File]::WriteAllText($script:Main, $text.Replace('$stopWaitSeconds    = 5', '$stopWaitSeconds    = 1'))

    function Invoke-Killer {
        # Processes: "name" or "name:kind", kind = denied / stays / back
        param([string[]]$Names, [string[]]$Processes = @(), [switch]$Real)
        $testLog = New-Object System.Collections.Generic.List[string]
        $script:Log = $testLog
        $table = New-Object System.Collections.ArrayList
        $state = @{ NextId = 900000; Back = @() }
        [void]$table.Add([PSCustomObject]@{ Id = $PID; ProcessName = 'powershell'; Kind = ''; StartTime = [datetime]'2026-01-01' })
        [void]$table.Add([PSCustomObject]@{ Id = 800001; ProcessName = 'conhost'; Kind = ''; StartTime = [datetime]'2026-01-01' })
        foreach ($p in $Processes) {
            $n, $kind = $p -split ':'
            $state.NextId++
            [void]$table.Add([PSCustomObject]@{ Id = $state.NextId; ProcessName = $n; Kind = "$kind"; StartTime = [datetime]'2026-01-01' })
        }
        $script:Table = $table

        function Show-Info    { param($Message) $testLog.Add("[INFO] $Message") }
        function Show-Success { param($Message) $testLog.Add("[SUCCESS] $Message") }
        function Show-Warning { param($Message) $testLog.Add("[WARNING] $Message") }
        function Show-Error   { param($Message) $testLog.Add("[ERROR] $Message") }
        function Show-Skip    { param($Message) $testLog.Add("[SKIP] $Message") }
        function Show-Separator { }
        function Write-Host { param($Object, $ForegroundColor) $testLog.Add("$Object") }
        function Confirm-ModuleExecution { param($Message) return $null }
        function Import-ModuleCsv {
            param($Path, [switch]$FilterEnabled, $RequiredColumns)
            return , @($Names | ForEach-Object { [PSCustomObject]@{ Enabled = '1'; ProcessName = $_; Description = "row $_"; Segment = '' } })
        }
        if (-not $Real) {
            function Get-Process {
                [CmdletBinding()] param([ValidateNotNullOrEmpty()][string]$Name)
                @($table | Where-Object { -not $Name -or $_.ProcessName -like $Name })
            }
            function Stop-Process {
                [CmdletBinding()] param($InputObject, [string]$Name, [switch]$Force)
                $hit = if ($InputObject) { @($table | Where-Object { $_.Id -eq $InputObject.Id }) } else { @($table | Where-Object { $_.ProcessName -like $Name }) }
                foreach ($p in $hit) {
                    if ($p.Kind -eq 'denied') { Write-Error 'Access is denied'; continue }
                    if ($p.Kind -eq 'stays') { continue }
                    [void]$table.Remove($p)
                    if ($p.Kind -eq 'back') { $state.Back += $p.ProcessName }
                }
            }
            function Get-CimInstance {
                [CmdletBinding()] param($ClassName, $Filter)
                if ($Filter -like 'ProcessId*') { return [PSCustomObject]@{ ProcessId = $PID; ParentProcessId = 800001 } }
                foreach ($p in $table) { if ($p.ProcessName -eq 'conhost') { [PSCustomObject]@{ ProcessId = $p.Id; ParentProcessId = 4 } } }
            }
            function Start-Sleep {
                param($Seconds, $Milliseconds)
                foreach ($n in $state.Back) { $state.NextId++; [void]$table.Add([PSCustomObject]@{ Id = $state.NextId; ProcessName = $n; Kind = ''; StartTime = [datetime]'2026-01-02' }) }
                $state.Back = @()
            }
        }
        $out = @(& $script:Main)
        return $out[-1]
    }
    function Get-Alive { param([string]$Name) @($script:Table | Where-Object { $_.ProcessName -eq $Name }).Count }
}

Describe 'process_killer' {

    It 'stops every instance' {
        $r = Invoke-Killer 'app' 'app', 'app', 'other'
        $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
        Get-Alive 'app'   | Should -Be 0
        Get-Alive 'other' | Should -Be 1
    }

    It 'skips a process that is not running' {
        $r = Invoke-Killer 'app' 'other'
        $r.Status | Should -Be 'Skipped'; $r.Verified | Should -BeTrue
    }

    It 'finds the process when the CSV says "<Name>"' -ForEach @(
        @{ Name = 'app.exe'; Process = 'app' }
        @{ Name = 'APP.EXE'; Process = 'app' }
        @{ Name = ' app ';   Process = 'app' }
        @{ Name = 'app[1]';  Process = 'app[1]' }
        @{ Name = 'a.b+c';   Process = 'a.b+c' }
        @{ Name = 'ap*';     Process = 'app' }
        @{ Name = 'ap?';     Process = 'app' }
    ) {
        (Invoke-Killer $Name $Process, 'other').Status | Should -Be 'Success'
        Get-Alive $Process | Should -Be 0
        Get-Alive 'other'  | Should -Be 1
    }

    It 'does not stop a process whose name only contains the text' {
        (Invoke-Killer 'app' 'app2', 'myapp').Status | Should -Be 'Skipped'
        Get-Alive 'app2' | Should -Be 1
    }

    It 'fails only the row "<Name>" and stops the others' -ForEach @(
        @{ Name = '' }, @{ Name = '.exe' }, @{ Name = '*' }, @{ Name = '?*' }, @{ Name = 'lsass' },
        @{ Name = 'svchost.exe' }, @{ Name = 'win*' }
    ) {
        $r = Invoke-Killer $Name, 'app' 'app', 'lsass', 'svchost', 'winlogon', 'other'
        $r.Status | Should -Be 'Partial'; $r.Verified | Should -BeFalse
        Get-Alive 'app' | Should -Be 0
        foreach ($n in 'lsass', 'svchost', 'winlogon', 'other') { Get-Alive $n | Should -Be 1 }
    }

    It 'leaves fabriq itself running, but stops another PowerShell' {
        $r = Invoke-Killer 'powershell' 'powershell'
        $r.Status | Should -Be 'Success'
        @($script:Table | Where-Object { $_.ProcessName -eq 'powershell' }).Id | Should -Be $PID
        ($script:Log -join "`n") | Should -Match 'fabriq itself'
    }

    It 'leaves the console window of fabriq open' {
        [void](Invoke-Killer 'conhost' 'conhost')
        @($script:Table | Where-Object { $_.ProcessName -eq 'conhost' }).Id | Should -Be 800001
    }

    It 'fails when one instance cannot be stopped, and stops the other' {
        $r = Invoke-Killer 'app' 'app:denied', 'app'
        $r.Status | Should -Be 'Error'; $r.Verified | Should -BeFalse
        Get-Alive 'app' | Should -Be 1
        ($script:Log -join "`n") | Should -Match '1 of 2 still running'
    }

    It 'fails when a process stays without an error' {
        $r = Invoke-Killer 'app' 'app:stays'
        $r.Status | Should -Be 'Error'; $r.Verified | Should -BeFalse
    }

    It 'reports a process that is started again' {
        $r = Invoke-Killer 'app', 'other' 'app:back', 'other'
        $r.Status | Should -Be 'Success'; $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'started again: app\)'
    }

    It 'accepts that Windows starts explorer again' {
        $r = Invoke-Killer 'explorer' 'explorer:back'
        $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
    }

    It 'works with the real commands' {
        $name = "fqkill$PID"
        $exe  = Join-Path $script:Work "$name.exe"
        [System.IO.File]::Copy("$env:SystemRoot\System32\ping.exe", $exe)
        $psi = New-Object System.Diagnostics.ProcessStartInfo ($exe, '-n 60 127.0.0.1')
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        $started = @(1..2 | ForEach-Object { [System.Diagnostics.Process]::Start($psi) })
        try {
            $r = Invoke-Killer "$name.exe" -Real
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            foreach ($p in $started) { $p.HasExited | Should -BeTrue }
        }
        finally { foreach ($p in $started) { if (-not $p.HasExited) { $p.Kill() } } }
    }
}
