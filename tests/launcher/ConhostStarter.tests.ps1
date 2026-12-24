# ========================================
# Pester v5 tests: the launcher starts the console again when it fails early
# ========================================
# Target   : dev/launcher/ConhostStarter.cs (used by Fabriq.exe, Fabriq_IOS.exe)
#            and the signal block at the top of the two entry scripts
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Right after a user's first sign-in, conhost.exe can end without starting
# powershell.exe. A windowless stub stands in for conhost.exe here. It counts
# its starts, so both "retried" and "never started twice" can be checked.
# The last test uses the real conhost.exe and powershell.exe.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    Add-Type -Path (Join-Path $script:RepoRoot 'dev\launcher\ConhostStarter.cs')

    # Arguments: <log file> <starts that fail> <exit code of a failure> <then>
    $script:Stub = Join-Path $script:Work 'stub.exe'
    Add-Type -OutputAssembly $script:Stub -OutputType WindowsApplication -TypeDefinition @'
using System;
using System.IO;
using System.Threading;
public class FabriqConhostStub {
    public static int Main(string[] a) {
        File.AppendAllText(a[0], "x");
        if (new FileInfo(a[0]).Length <= int.Parse(a[1])) return unchecked((int)Convert.ToUInt32(a[2], 16));
        if (a[3] == "silent") { Thread.Sleep(3000); return 0; }
        EventWaitHandle.OpenExisting(Environment.GetEnvironmentVariable("FABRIQ_LAUNCH_SIGNAL")).Set();
        if (a[3] == "signal-exit") return 1;
        Thread.Sleep(3000);
        return 0;
    }
}
'@

    function Invoke-Starter {
        param([string]$Case, [int]$Failures, [string]$Code, [string]$Then, [int]$WatchMs = 5000, [int]$BudgetMs = 20000)
        $log = Join-Path $script:Work "$Case.log"
        $psi = New-Object System.Diagnostics.ProcessStartInfo $script:Stub
        $psi.Arguments = "`"$log`" $Failures $Code $Then"
        $psi.UseShellExecute = $true
        $reason = [Fabriq.ConhostStarter]::Start($psi, $WatchMs, 100, $BudgetMs)
        # Time for a wrong extra start to show up in the log
        Start-Sleep -Milliseconds 400
        return [PSCustomObject]@{ Reason = $reason; Starts = (Get-Item -LiteralPath $log).Length }
    }
}

AfterAll {
    Remove-Item Env:FABRIQ_LAUNCH_SIGNAL -ErrorAction SilentlyContinue

    # The stub can stay alive for 3 seconds after its test. Windows does not let
    # a running program be deleted, so Pester could not clean up TestDrive.
    $limit = [Diagnostics.Stopwatch]::StartNew()
    while ((Test-Path -LiteralPath $script:Stub) -and $limit.ElapsedMilliseconds -lt 15000) {
        try {
            [IO.File]::Open($script:Stub, 'Open', 'ReadWrite', 'None').Dispose()
            break
        }
        catch { Start-Sleep -Milliseconds 100 }
    }
}

Describe 'ConhostStarter' {

    It 'starts again after early ends with exit code <Code>' -ForEach @(
        @{ Code = '80070003' }
        @{ Code = '00000000' }
    ) {
        $r = Invoke-Starter -Case "retry_$Code" -Failures 2 -Code $Code -Then 'signal'
        $r.Reason | Should -BeNullOrEmpty
        $r.Starts | Should -Be 3
    }

    It 'gives up after the time budget and reports the exit code' {
        $r = Invoke-Starter -Case 'giveup' -Failures 1000 -Code '80070003' -Then 'signal' -BudgetMs 1000
        $r.Reason | Should -Match '0x80070003'
        $r.Reason | Should -Match 'Attempts: \d+'
        $r.Starts | Should -BeGreaterThan 1
    }

    It 'never starts twice when the script ran and ended quickly with exit 1' {
        $r = Invoke-Starter -Case 'quick_end' -Failures 0 -Code '0' -Then 'signal-exit'
        $r.Reason | Should -BeNullOrEmpty
        $r.Starts | Should -Be 1
    }

    It 'treats a console that stays alive without a signal as started' {
        $r = Invoke-Starter -Case 'silent' -Failures 0 -Code '0' -Then 'silent' -WatchMs 700
        $r.Reason | Should -BeNullOrEmpty
        $r.Starts | Should -Be 1
    }

    It 'reports a program that cannot be started at all' {
        $psi = New-Object System.Diagnostics.ProcessStartInfo (Join-Path $script:Work 'missing.exe')
        $psi.UseShellExecute = $true
        $psi.ErrorDialog = $false
        [Fabriq.ConhostStarter]::Start($psi, 500, 50, 200) | Should -Match 'could not be started'
    }
}

Describe 'Signal from the entry scripts' {

    It '<Script> reports through the real conhost.exe and clears the variable' -ForEach @(
        @{ Script = 'kernel\main.ps1' }
        @{ Script = 'apps\fabriq_ios\fabriq_ios.ps1' }
    ) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $script:RepoRoot $Script), [ref]$null, [ref]$null)
        $first = $ast.EndBlock.Statements[0].Extent.Text
        $first | Should -Match 'FABRIQ_LAUNCH_SIGNAL' -Because 'the signal must be the very first step'

        $name = [IO.Path]::GetFileNameWithoutExtension($Script)
        $probe = Join-Path $script:Work "$name.probe.ps1"
        $out = Join-Path $script:Work "$name.out"
        # Ends at once with exit 1: only the signal can tell that it ran
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @(
            $first, "Add-Content -LiteralPath '$out' -Value ""ran [`$env:FABRIQ_LAUNCH_SIGNAL]""", 'exit 1')

        $psi = New-Object System.Diagnostics.ProcessStartInfo 'conhost.exe'
        $psi.Arguments = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$probe`""
        $psi.UseShellExecute = $true
        $psi.WindowStyle = 'Hidden'
        [Fabriq.ConhostStarter]::Start($psi, 20000, 100, 1000) | Should -BeNullOrEmpty

        $limit = [Diagnostics.Stopwatch]::StartNew()
        while (-not (Test-Path -LiteralPath $out) -and $limit.ElapsedMilliseconds -lt 10000) { Start-Sleep -Milliseconds 50 }
        Start-Sleep -Milliseconds 600
        @(Get-Content -LiteralPath $out) | Should -Be @('ran []')
    }
}
