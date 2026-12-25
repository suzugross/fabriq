# ========================================
# Pester v5 tests: sysprep_config removes resume_state.json before sysprep
# ========================================
# Target   : modules/standard/sysprep_config/sysprep_config.ps1
#            kernel/common.ps1 :: Clear-FabriqResumeState
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The module runs through the real Invoke-SafeCommandAsync (the default way)
# in a child powershell.exe, with the real kernel functions and a real
# resume_state.json, inside a temp copy of the fabriq tree.
#
# SAFETY: every C:\Windows path in the module copy points into TestDrive and
# SysprepExe is a text file there. Start-Process, Start-Sleep and
# Get-ItemProperty are replaced at the end of the copied common.ps1. The real
# sysprep and the registry are never touched.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # Appended to the copied common.ps1, so it is active in the module runspace.
    $script:Stubs = @'

function Start-Sleep { param($Seconds, $Milliseconds) }
function Get-ItemProperty {
    param($LiteralPath, $Path, $Name, $ErrorAction)
    if ($LiteralPath -ne 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Setup\State') { return $null }
    if (-not (Test-Path -LiteralPath '.\completed')) { return $null }
    return [PSCustomObject]@{ ImageState = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE' }
}
function Start-Process {
    param($FilePath, $ArgumentList, [switch]$Wait, [switch]$PassThru, $ErrorAction)
    $there = Test-Path -LiteralPath '.\kernel\json\resume_state.json'
    Add-Content -LiteralPath '.\starts.txt' -Value "state=$there args=$ArgumentList"
    if ($env:FABRIQ_TEST_SYSPREP -eq 'throw') { throw 'cannot start' }
    if ($env:FABRIQ_TEST_SYSPREP -eq 'ok') {
        Set-Content -LiteralPath '.\completed' -Value ''
        Set-Content -LiteralPath (Join-Path (Split-Path $FilePath -Parent) 'Sysprep_succeeded.tag') -Value ''
    }
    return [PSCustomObject]@{ ExitCode = 0 }
}
function Confirm-Execution {
    param([string]$Message)
    if ($env:FABRIQ_TEST_DECLINE -eq 'first'  -and $Message -notmatch 'Execute sysprep') { return $false }
    if ($env:FABRIQ_TEST_DECLINE -eq 'second' -and $Message -match 'Execute sysprep') { return $false }
    return $true
}
'@

    $script:Harness = Join-Path $script:Work 'harness.ps1'
    Set-Content -LiteralPath $script:Harness -Encoding UTF8 -Value @'
param([string]$Root, [string]$Sysprep, [string]$Decline, [int]$Runs, [int]$Lock)
Set-Location -LiteralPath $Root
$env:FABRIQ_TEST_SYSPREP = $Sysprep
$env:FABRIQ_TEST_DECLINE = $Decline
. .\kernel\common.ps1
$handle = $null
if ($Lock) { $handle = [System.IO.File]::Open((Join-Path $Root 'kernel\json\resume_state.json'), 'Open', 'Read', 'None') }
$last = $null
for ($i = 0; $i -lt $Runs; $i++) {
    $last = Invoke-SafeCommandAsync -ScriptPath '.\modules\standard\sysprep_config\sysprep_config.ps1' -OperationName 'Sysprep' -ContinueOnError
}
if ($handle) { $handle.Dispose() }
[PSCustomObject]@{ Status = $last.Status; Message = $last.Message; Verified = $last.Verified } |
    ConvertTo-Json | Set-Content -LiteralPath '.\result.json' -Encoding UTF8
'@

    function Invoke-SysprepFlow {
        param(
            [string]$Shutdown = 'shutdown',
            [ValidateSet('ok', 'fail', 'throw')][string]$Sysprep = 'ok',
            [string]$Decline = 'none',
            [int]$Runs = 1,
            [string]$CommonTail = '',
            [switch]$NoState,
            [switch]$Lock
        )
        $root = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $moduleDir   = Join-Path $root 'modules\standard\sysprep_config'
        $fakeWindows = Join-Path $root 'Windows'
        $sysprepDir  = Join-Path $fakeWindows 'System32\Sysprep'
        foreach ($dir in $moduleDir, (Join-Path $sysprepDir 'Panther'), (Join-Path $root 'kernel\json')) {
            $null = New-Item -ItemType Directory -Path $dir
        }
        $bom = New-Object System.Text.UTF8Encoding($true)

        $common = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'kernel\common.ps1'))
        [System.IO.File]::WriteAllText((Join-Path $root 'kernel\common.ps1'), ($common + $script:Stubs + "`r`n" + $CommonTail), $bom)

        $source = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'modules\standard\sysprep_config\sysprep_config.ps1'))
        $source = $source.Replace('C:\Windows', $fakeWindows)
        if ($source -match 'C:\\Windows') { throw 'the module copy still refers to C:\Windows' }
        [System.IO.File]::WriteAllText((Join-Path $moduleDir 'sysprep_config.ps1'), $source, $bom)

        $exe = Join-Path $sysprepDir 'sysprep.exe'
        Set-Content -LiteralPath $exe -Value 'dummy'
        Set-Content -LiteralPath (Join-Path $moduleDir 'sysprep_list.csv') -Encoding UTF8 -Value @(
            'Enabled,SysprepExe,Mode,Shutdown', "1,$exe,oobe,$Shutdown")
        Set-Content -LiteralPath (Join-Path $moduleDir 'unattend_list.csv') -Encoding UTF8 -Value @(
            'Enabled,SettingName,Value', '1,ComputerName,*')
        Set-Content -LiteralPath (Join-Path $moduleDir 'setupcomplete_list.csv') -Encoding UTF8 -Value @(
            'Enabled,Order,ActionType,Target', '1,10,DeleteUser,Test-User')
        $stateFile = Join-Path $root 'kernel\json\resume_state.json'
        if (-not $NoState) { Set-Content -LiteralPath $stateFile -Value '{}' }

        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:Harness `
            -Root $root -Sysprep $Sysprep -Decline $Decline -Runs $Runs -Lock ([int][bool]$Lock) 2>&1 | Out-String
        $resultFile = Join-Path $root 'result.json'
        if (-not (Test-Path -LiteralPath $resultFile)) { throw "no result: $output" }

        $result = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
        $startsFile = Join-Path $root 'starts.txt'
        $starts = @(if (Test-Path -LiteralPath $startsFile) { Get-Content -LiteralPath $startsFile })
        $result | Add-Member -NotePropertyName Output -NotePropertyValue $output
        $result | Add-Member -NotePropertyName Starts -NotePropertyValue $starts
        $result | Add-Member -NotePropertyName StateLeft -NotePropertyValue (Test-Path -LiteralPath $stateFile)
        $result | Add-Member -NotePropertyName Deployed -NotePropertyValue (
            (Test-Path -LiteralPath (Join-Path $sysprepDir 'unattend.xml')) -or
            (Test-Path -LiteralPath (Join-Path $fakeWindows 'Setup')))
        return $result
    }
}

Describe 'sysprep_config: resume_state.json is gone before sysprep starts' {

    It 'removes the file before sysprep starts with /<Shutdown>' -TestCases @(
        @{ Shutdown = 'shutdown' }
        @{ Shutdown = 'reboot' }
        @{ Shutdown = 'quit' }
    ) {
        param($Shutdown)
        $r = Invoke-SysprepFlow -Shutdown $Shutdown
        $r.Status | Should -Be 'Success' -Because $r.Output
        $r.Starts.Count | Should -Be 1
        $r.Starts[0] | Should -Match "^state=False args=/generalize /oobe /$Shutdown /unattend:"
        $r.StateLeft | Should -BeFalse
    }

    It 'runs sysprep when there is no state file' {
        $r = Invoke-SysprepFlow -NoState
        $r.Status | Should -Be 'Success' -Because $r.Output
        $r.Starts.Count | Should -Be 1
    }

    It 'does not write the file back when sysprep <Case>, and can run again' -TestCases @(
        @{ Case = 'stops at validation'; Sysprep = 'fail';  Message = 'Sysprep failed' }
        @{ Case = 'cannot start';        Sysprep = 'throw'; Message = 'Sysprep execution failed: cannot start' }
    ) {
        param($Case, $Sysprep, $Message)
        $r = Invoke-SysprepFlow -Sysprep $Sysprep -Runs 2
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match $Message
        $r.Starts.Count | Should -Be 2
        @($r.Starts | Where-Object { $_ -notmatch '^state=False' }).Count | Should -Be 0
        $r.StateLeft | Should -BeFalse
    }
}

Describe 'sysprep_config: sysprep does not start' {

    It 'returns Error when the file is in use' {
        $r = Invoke-SysprepFlow -Lock
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'resume_state\.json could not be removed\. Sysprep not executed\.'
        $r.Verified | Should -BeNullOrEmpty
        $r.Starts.Count | Should -Be 0
        $r.StateLeft | Should -BeTrue
    }

    It 'returns Error when the kernel function <Case>' -TestCases @(
        @{ Case = 'throws';          Tail = 'function Clear-FabriqResumeState { throw "boom" }' }
        @{ Case = 'returns nothing'; Tail = 'function Clear-FabriqResumeState { }' }
    ) {
        param($Case, $Tail)
        $r = Invoke-SysprepFlow -CommonTail $Tail
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Sysprep not executed'
        $r.Starts.Count | Should -Be 0
    }

    It 'deploys nothing with a kernel that has no Clear-FabriqResumeState' {
        $r = Invoke-SysprepFlow -CommonTail 'Remove-Item Function:\Clear-FabriqResumeState -ErrorAction SilentlyContinue'
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Kernel is too old'
        $r.Starts.Count | Should -Be 0
        $r.Deployed | Should -BeFalse
        $r.StateLeft | Should -BeTrue
    }

    It 'keeps the file when the <Decline> confirmation is declined' -TestCases @(
        @{ Decline = 'first';  Status = 'Cancelled' }
        @{ Decline = 'second'; Status = 'Success' }
    ) {
        param($Decline, $Status)
        $r = Invoke-SysprepFlow -Decline $Decline
        $r.Status | Should -Be $Status
        $r.Starts.Count | Should -Be 0
        $r.StateLeft | Should -BeTrue
    }
}
