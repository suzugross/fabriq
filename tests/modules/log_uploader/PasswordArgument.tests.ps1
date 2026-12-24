# ========================================
# Pester v5 tests: a password must reach net.exe unchanged
# ========================================
# Target   : modules/extended/log_uploader/log_uploader.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Windows PowerShell 5.1 breaks a native argument that holds a double quote,
# or a space together with a trailing backslash. The module script runs once
# in a child powershell.exe with kernel stubs. PATH puts a stand-in net.exe
# first; it only writes down the arguments it received, so no share is
# contacted. That says nothing about how another program reads the same
# command line (cmdkey.exe ignores such arguments).
# ========================================

BeforeDiscovery {
    $script:Cases = @(
        @{ Index = 0; Name = 'quote in the middle';           Password = 'pa"ss' }
        @{ Index = 1; Name = 'quote at the end';              Password = 'end"' }
        @{ Index = 2; Name = 'two quotes';                    Password = '"two"' }
        @{ Index = 3; Name = 'quote and space';               Password = 'pa"s s' }
        @{ Index = 4; Name = 'backslash before quote';        Password = 'a\"b' }
        @{ Index = 5; Name = 'two backslashes before quote';  Password = 'a\\"b' }
        @{ Index = 6; Name = 'trailing backslash';            Password = 'end\' }
        @{ Index = 7; Name = 'space and trailing backslash';  Password = 'sp ace\' }
        @{ Index = 8; Name = 'space and two trailing backslashes'; Password = 'sp ace\\' }
        @{ Index = 9; Name = 'symbols';                       Password = '&%^!$''<>|,;`(){}' }
        @{ Index = 10; Name = 'non-ASCII';                     Password = [string][char]0x65E5 + [char]0x672C }
        @{ Index = 11; Name = 'plain';                         Password = 'Plain123' }
    )
}

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Bin = Join-Path $script:Work 'bin'
    $null = New-Item -ItemType Directory -Path $script:Bin, (Join-Path $script:Work 'logs'), (Join-Path $script:Work 'kernel\csv')
    Set-Content -LiteralPath (Join-Path $script:Work 'logs\a.log') -Value 'x'

    # One line per call; the arguments are joined with 0x1F. Exit code 2 (as
    # net.exe gives for a wrong password) unless the user is "good".
    $recorder = Join-Path $script:Bin 'net.exe'
    Add-Type -OutputAssembly $recorder -OutputType ConsoleApplication -TypeDefinition @'
using System;
using System.IO;
public class FabriqArgRecorder {
    public static int Main(string[] a) {
        string self = System.Reflection.Assembly.GetExecutingAssembly().Location;
        File.AppendAllText(self + ".log", string.Join("\u001f", a) + "\n");
        Console.WriteLine("LEAK " + string.Join(" ", a));
        Console.Error.WriteLine("LEAK " + string.Join(" ", a));
        return Array.IndexOf(a, "/user:good") >= 0 ? 0 : 2;
    }
}
'@

    function Invoke-Module {
        param([string]$ModulePath, [object[]]$Rows, [string]$Tool)
        $csv = Join-Path $script:Work "$Tool.csv"
        $Rows | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1" `
            -ModuleScript (Join-Path $script:RepoRoot $ModulePath) -Csv $csv -Bin $script:Bin 2>&1 | Out-String
        $calls = @(Get-Content -LiteralPath (Join-Path $script:Bin "$Tool.log") -Encoding UTF8 |
            ForEach-Object { , ($_ -split [char]0x1F) })
        return [PSCustomObject]@{ Output = $output; Calls = $calls }
    }

    # Same list as in BeforeDiscovery, whose variables do not exist at run time
    $script:Passwords = @(
        'pa"ss', 'end"', '"two"', 'pa"s s', 'a\"b', 'a\\"b', 'end\', 'sp ace\', 'sp ace\\',
        '&%^!$''<>|,;`(){}', ([string][char]0x65E5 + [char]0x672C), 'Plain123')

    $uploadRows = @($script:Passwords | ForEach-Object {
        [PSCustomObject]@{ Path = '\\localhost\fabriq_no_such_share\x'; Type = 'UNC'; Enabled = '1'; AuthUser = 'DOM\bad'; AuthPass = $_; Description = 'bad' }
    })
    $uploadRows += [PSCustomObject]@{ Path = '\\localhost\fabriq_no_such_share\x'; Type = 'UNC'; Enabled = '1'; AuthUser = 'good'; AuthPass = 'Plain123'; Description = 'good' }
    $script:Upload = Invoke-Module -ModulePath 'modules\extended\log_uploader\log_uploader.ps1' -Rows $uploadRows -Tool 'net.exe'
}

Describe 'log_uploader: password given to net.exe' {

    It 'arrives unchanged: <Name>' -ForEach $script:Cases {
        $wanted = 'use', '\\localhost\fabriq_no_such_share', $Password, '/user:DOM\bad'
        # By position: another row's broken value could look like this one
        ($script:Upload.Calls[$Index] -join '<>') | Should -BeExactly ($wanted -join '<>')
    }

    It 'counts a refused password as a failure and keeps the exit code in the message' {
        [regex]::Matches($script:Upload.Output, 'net use failed \(ExitCode=2\)').Count | Should -Be 12
    }

    It 'goes on after exit code 0 and disconnects the share' {
        $script:Upload.Output | Should -Match 'Connected: \\\\localhost\\fabriq_no_such_share'
        $script:Upload.Calls[-1] | Should -Be @('use', '\\localhost\fabriq_no_such_share', '/delete', '/y')
    }

    It 'shows neither the tool output nor a password' {
        $script:Upload.Output | Should -Match 'RESULT Error'
        $script:Upload.Output | Should -Not -Match 'LEAK'
        $script:Passwords.Count | Should -Be 12
        foreach ($p in $script:Passwords) { $script:Upload.Output.Contains($p) | Should -BeFalse }
    }
}
