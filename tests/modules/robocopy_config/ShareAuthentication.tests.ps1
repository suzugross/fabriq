# ========================================
# Pester v5 tests: signing in to a share with AuthUser / AuthPass
# ========================================
# Target   : modules/standard/robocopy_config/robocopy_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The module script runs in a child powershell.exe with kernel stubs.
# robocopy.exe and net.exe are stand-ins that only write down their arguments.
# Refused sign-in: the real Windows API, with a made-up user and share on this
# computer. Accepted sign-in: a stand-in for the API, because a real one needs
# an account; a real share is checked on the test VM.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Source = Join-Path $script:Work 'source'
    $script:Bin = Join-Path $script:Work 'bin'
    $null = New-Item -ItemType Directory -Path $script:Source, $script:Bin
    Set-Content -LiteralPath (Join-Path $script:Source 'a.txt') -Value 'x'
    $script:Share = '\\localhost\fabriq_no_such_share'

    # One line per call; the arguments are joined with 0x1F
    Add-Type -OutputAssembly (Join-Path $script:Bin 'net.exe') -OutputType ConsoleApplication -TypeDefinition @'
using System;
using System.IO;
public class FabriqCallRecorder {
    public static int Main(string[] a) {
        File.AppendAllText(System.Reflection.Assembly.GetExecutingAssembly().Location + ".log", string.Join("\u001f", a) + "\n");
        return 0;
    }
}
'@
    Copy-Item -LiteralPath (Join-Path $script:Bin 'net.exe') -Destination (Join-Path $script:Bin 'robocopy.exe')

    # Stand-in for the module's API type. Writes down what it received and
    # refuses every user except "good".
    $script:ApiLog = Join-Path $script:Work 'api.log'
    $script:Prelude = Join-Path $script:Work 'prelude.ps1'
    Set-Content -LiteralPath $script:Prelude -Encoding Ascii -Value @"
Add-Type -TypeDefinition 'namespace FabriqRobocopy { public static class Network {
    public static int Connect(string share, string user, string password) {
        System.IO.File.AppendAllText(@"$script:ApiLog", share + "\u001f" + user + "\u001f" + password + "\n");
        return user == "good" ? 0 : 1326; } } }'
"@

    function New-Job {
        param([string]$Id, [string]$User, [string]$Password)
        [PSCustomObject]@{
            Enabled = '1'; ID = $Id; Source = $script:Source; Destination = "$script:Share\$Id"; Recursive = '0'; Mirror = '0'
            CopyACL = '0'; SkipOlder = '0'; FileFilter = ''; CustomOptions = ''; AuthUser = $User; AuthPass = $Password; Description = "job $Id" }
    }

    function Get-Calls {
        param([string]$Path)
        if (-not (Test-Path -LiteralPath $Path)) { return }
        Get-Content -LiteralPath $Path -Encoding UTF8 | ForEach-Object { $_ -replace [char]0x1F, '<>' }
    }

    function Invoke-RobocopyModule {
        param([string]$Name, [object[]]$Rows, [string]$Prelude)
        Get-ChildItem -Path $script:Bin -Filter '*.log' | Remove-Item
        $csv = Join-Path $script:Work "$Name.csv"
        $Rows | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
        $more = if ($Prelude) { @('-Prelude', $Prelude) } else { @() }
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1" `
            -ModuleScript (Join-Path $script:RepoRoot 'modules\standard\robocopy_config\robocopy_config.ps1') -Csv $csv -Bin $script:Bin @more 2>&1 | Out-String
        return [PSCustomObject]@{
            Output = $output
            Net    = @(Get-Calls (Join-Path $script:Bin 'net.exe.log'))
            Copies = @(Get-Calls (Join-Path $script:Bin 'robocopy.exe.log')) }
    }
}

Describe 'robocopy_config: a refused sign-in (real Windows API)' {

    BeforeAll {
        $script:Refused = Invoke-RobocopyModule -Name 'refused' -Rows @(New-Job -Id '1' -User 'fabriq_no_such_user' -Password 'Wrong"Pass 1')
    }

    It 'is a failure with the Win32 error, without waiting for input' {
        $script:Refused.Output | Should -Match 'Connection failed \(error [1-9]\d*\): \\\\localhost\\fabriq_no_such_share'
        $script:Refused.Output | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
    }

    It 'copies nothing and shows no password' {
        $script:Refused.Copies.Count | Should -Be 0
        $script:Refused.Output.Contains('Wrong') | Should -BeFalse
    }
}

Describe 'robocopy_config: jobs with a sign-in' {

    BeforeAll {
        $script:Passwords = @('pa"s s', 'sp ace\', ([string][char]0x65E5 + [char]0x672C + '"1'))
        $jobs = @(New-Job -Id '0' -User 'bad' -Password 'Wrong"Pass 1')
        $jobs += @(for ($i = 0; $i -lt $script:Passwords.Count; $i++) { New-Job -Id "$($i + 1)" -User 'good' -Password $script:Passwords[$i] })
        $jobs += New-Job -Id '9' -User '' -Password ''
        $script:Jobs = Invoke-RobocopyModule -Name 'jobs' -Rows $jobs -Prelude $script:Prelude
    }

    It 'hands the password over unchanged' {
        $wanted = @("$script:Share<>bad<>Wrong`"Pass 1") + @($script:Passwords | ForEach-Object { "$script:Share<>good<>$_" })
        (@(Get-Calls $script:ApiLog) -join "`n") | Should -BeExactly ($wanted -join "`n")
    }

    It 'skips only the refused job' {
        $script:Jobs.Output | Should -Match 'RESULT Success=4 Skip=0 Fail=1'
        $script:Jobs.Output | Should -Match 'Connection failed \(error 1326\)'
        $script:Jobs.Copies.Count | Should -Be 4
        ($script:Jobs.Copies -join "`n") | Should -Not -Match 'fabriq_no_such_share\\0'
    }

    It 'disconnects after each connected job, and only then' {
        $script:Jobs.Net | Should -Be (@("use<>$script:Share<>/delete<>/y") * 3)
    }

    It 'gives no program a password and shows none' {
        foreach ($p in $script:Passwords + 'Wrong"Pass 1') {
            $script:Jobs.Output.Contains($p) | Should -BeFalse
            (($script:Jobs.Net + $script:Jobs.Copies) -join "`n").Contains($p) | Should -BeFalse
        }
    }
}

Describe 'robocopy_config: when the source is looked up' {

    BeforeAll {
        # Test-Path and the API write into one list, so the order is visible.
        # A path on the share "locked" exists only after a sign-in, one on
        # "open" always; a name with "missing" never exists.
        $script:Events = Join-Path $script:Work 'events.log'
        $orderPrelude = Join-Path $script:Work 'order.ps1'
        Set-Content -LiteralPath $orderPrelude -Encoding Ascii -Value @"
Add-Type -TypeDefinition 'namespace FabriqRobocopy { public static class Network {
    public static bool SignedIn;
    public static int Connect(string share, string user, string password) {
        System.IO.File.AppendAllText(@"$script:Events", "connect " + share + "\n");
        if (user != "good") { return 1326; }
        SignedIn = true; return 0; } } }'
function Test-Path {
    param([string]`$Path)
    [System.IO.File]::AppendAllText('$script:Events', "look `$Path``n")
    if (`$Path -like '*missing*') { return `$false }
    if (`$Path -like '\\srv\locked*') { return [FabriqRobocopy.Network]::SignedIn }
    return `$true
}
"@
        function Invoke-OrderJob {
            param([string]$Source, [string]$Destination = 'C:\fabriq_test_target', [string]$User = 'good')
            if ([System.IO.File]::Exists($script:Events)) { [System.IO.File]::Delete($script:Events) }
            $job = New-Job -Id '1' -User $User -Password $(if ($User) { 'Any"1' })
            $job.Source = $Source
            $job.Destination = $Destination
            $run = Invoke-RobocopyModule -Name 'order' -Rows @($job) -Prelude $orderPrelude
            $run | Add-Member -NotePropertyName Events -NotePropertyValue @(Get-Calls $script:Events)
            return $run
        }
    }

    It 'looks at a share only after the sign-in, and copies' {
        $run = Invoke-OrderJob -Source '\\srv\locked\data'
        $run.Events | Should -Be @('connect \\srv\locked', 'look \\srv\locked\data')
        $run.Output | Should -Match 'RESULT Success=1 Skip=0 Fail=0'
        $run.Output | Should -Match '\[CHECK AFTER SIGN-IN\] job 1'
        $run.Output | Should -Not -Match 'NOT FOUND'
        $run.Copies.Count | Should -Be 1
        $run.Net | Should -Be @('use<>\\srv\locked<>/delete<>/y')
    }

    It 'disconnects when the source is missing after the sign-in' {
        $run = Invoke-OrderJob -Source '\\srv\locked\missing'
        $run.Output | Should -Match 'Source not found: \\\\srv\\locked\\missing'
        $run.Output | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
        $run.Copies.Count | Should -Be 0
        $run.Net | Should -Be @('use<>\\srv\locked<>/delete<>/y')
    }

    It 'does not look at the share when the sign-in is refused' {
        $run = Invoke-OrderJob -Source '\\srv\locked\data' -User 'bad'
        $run.Events | Should -Be @('connect \\srv\locked')
        $run.Output | Should -Match 'Connection failed \(error 1326\)'
        $run.Copies.Count | Should -Be 0
        $run.Net.Count | Should -Be 0
    }

    It 'does not sign in when a local source is missing' {
        $run = Invoke-OrderJob -Source 'C:\fabriq_missing' -Destination '\\srv\locked\target'
        $run.Output | Should -Match 'Source not found: C:\\fabriq_missing'
        ($run.Events -join "`n") | Should -Not -Match 'connect'
        $run.Net.Count | Should -Be 0
    }

    It 'handles a share without AuthUser as before' {
        $run = Invoke-OrderJob -Source '\\srv\open\data' -User ''
        ($run.Events -join "`n") | Should -Not -Match 'connect'
        $run.Output | Should -Match '\[READY\] job 1'
        $run.Output | Should -Match 'RESULT Success=1 Skip=0 Fail=0'
    }
}
