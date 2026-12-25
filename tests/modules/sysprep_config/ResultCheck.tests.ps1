# ========================================
# Pester v5 tests: sysprep_config judges the result by ImageState and the tag
# ========================================
# Target   : modules/standard/sysprep_config/sysprep_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe. Every
# C:\Windows path in the copy points into TestDrive, SysprepExe is a text
# file in TestDrive, and Start-Process, Start-Sleep and Get-ItemProperty are
# replaced by functions. The real sysprep and the registry are never touched.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    $script:Oobe     = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE'
    $script:Audit    = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_AUDIT'
    $script:Complete = 'IMAGE_STATE_COMPLETE'

    $script:Harness = Join-Path $script:Work 'harness.ps1'
    Set-Content -LiteralPath $script:Harness -Encoding UTF8 -Value @'
param([string]$ModuleScript, [string]$SysprepDir, [string]$InitialState, [string]$ScenarioFile, [string]$ResultFile)
$global:ImageState = $InitialState
$global:LateState  = $null
$global:LateTag    = $false
$global:Sleeps     = 0
$global:Starts     = @()
$global:LogPath    = Join-Path $SysprepDir 'Panther\setuperr.log'
$global:TagPath    = Join-Path $SysprepDir 'Sysprep_succeeded.tag'
$global:Scenario   = [scriptblock]::Create([System.IO.File]::ReadAllText($ScenarioFile))
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function Clear-FabriqResumeState { return $true }
function Resolve-ModuleDataPath { param($Path) return $Path }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}
function New-ModuleResult {
    param($Status, $Message, $Verified = $null)
    return [PSCustomObject]@{ Status = $Status; Message = $Message; Verified = $Verified }
}
function Get-ItemProperty {
    param($LiteralPath, $Name, $ErrorAction)
    if ($LiteralPath -ne 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Setup\State') { throw "unexpected read: $LiteralPath" }
    if (-not $global:ImageState) { return $null }
    return [PSCustomObject]@{ ImageState = $global:ImageState }
}
function Start-Sleep {
    param($Seconds)
    $global:Sleeps++
    if ($global:LateState -and $global:Sleeps -eq 3) { $global:ImageState = $global:LateState }
    if ($global:LateTag -and $global:Sleeps -eq 3) { Write-Tag }
}
function Write-Tag { Set-Content -LiteralPath $global:TagPath -Value 'new' }
function Add-Log { param([string[]]$Line) Add-Content -LiteralPath $global:LogPath -Value $Line -Encoding UTF8 }
function Start-Process {
    param($FilePath, $ArgumentList, [switch]$Wait, [switch]$PassThru, $ErrorAction)
    $global:Starts += $ArgumentList
    $code = & $global:Scenario
    return [PSCustomObject]@{ ExitCode = [int]$code }
}
$result = & $ModuleScript
[PSCustomObject]@{
    Status = $result.Status; Message = $result.Message; Verified = $result.Verified
    Sleeps = $global:Sleeps; Starts = @($global:Starts)
} | ConvertTo-Json | Set-Content -LiteralPath $ResultFile -Encoding UTF8
'@

    function Get-PackageLine {
        param([string]$Package)
        return "2026-12-24 10:00:00, Error                 SYSPRP Package $Package was installed for a user, but not provisioned for all users. This package will not function properly in the sysprep image."
    }

    # Scenario: script text run in place of sysprep; its output is the exit code.
    function Invoke-SysprepConfig {
        param(
            [string]$Scenario,
            [string]$Mode = 'oobe',
            [string]$InitialState = $script:Complete,
            [string[]]$OldLog,
            [switch]$OldTag
        )
        $root = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $moduleDir = Join-Path $root 'module'
        $fakeWindows = Join-Path $root 'Windows'
        $sysprepDir = Join-Path $fakeWindows 'System32\Sysprep'
        $null = New-Item -ItemType Directory -Path $moduleDir
        $null = New-Item -ItemType Directory -Path (Join-Path $sysprepDir 'Panther')

        $source = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'modules\standard\sysprep_config\sysprep_config.ps1'))
        $source = $source.Replace('C:\Windows', $fakeWindows)
        if ($source -match 'C:\\Windows') { throw 'the module copy still refers to C:\Windows' }
        $modulePath = Join-Path $moduleDir 'sysprep_config.ps1'
        [System.IO.File]::WriteAllText($modulePath, $source, (New-Object System.Text.UTF8Encoding($true)))

        $exe = Join-Path $sysprepDir 'sysprep.exe'
        Set-Content -LiteralPath $exe -Value 'dummy'
        Set-Content -LiteralPath (Join-Path $moduleDir 'sysprep_list.csv') -Encoding UTF8 -Value @(
            'Enabled,SysprepExe,Mode,Shutdown', "1,$exe,$Mode,shutdown")
        Set-Content -LiteralPath (Join-Path $moduleDir 'unattend_list.csv') -Encoding UTF8 -Value @(
            'Enabled,SettingName,Value', '1,ComputerName,*')
        Set-Content -LiteralPath (Join-Path $moduleDir 'setupcomplete_list.csv') -Encoding UTF8 -Value @(
            'Enabled,Order,ActionType,Target', '1,10,DeleteUser,Test-User')

        if ($OldLog) { Set-Content -LiteralPath (Join-Path $sysprepDir 'Panther\setuperr.log') -Value $OldLog -Encoding UTF8 }
        if ($OldTag) {
            $tag = Join-Path $sysprepDir 'Sysprep_succeeded.tag'
            Set-Content -LiteralPath $tag -Value ''
            (Get-Item -LiteralPath $tag).LastWriteTimeUtc = [DateTime]::UtcNow.AddHours(-1)
        }

        $scenarioFile = Join-Path $root 'scenario.txt'
        [System.IO.File]::WriteAllText($scenarioFile, $Scenario)
        $resultFile = Join-Path $root 'result.json'
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:Harness `
            -ModuleScript $modulePath -SysprepDir $sysprepDir -InitialState $InitialState `
            -ScenarioFile $scenarioFile -ResultFile $resultFile 2>&1 | Out-String
        if (-not (Test-Path -LiteralPath $resultFile)) { throw "no result: $output" }

        $result = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
        $result | Add-Member -NotePropertyName Output -NotePropertyValue $output
        $result | Add-Member -NotePropertyName Deployed -NotePropertyValue (
            (Test-Path -LiteralPath (Join-Path $sysprepDir 'unattend.xml')) -or
            (Test-Path -LiteralPath (Join-Path $fakeWindows 'Setup')))
        return $result
    }

    $script:BcdLine = '2026-12-24 10:00:00, Error      [0x0f0082] SYSPRP BCD: BiUpdateEfiEntry failed c000000d'
}

Describe 'sysprep_config: confirmed runs' {

    It 'returns Success for <Mode> even when BCD errors were logged' -TestCases @(
        @{ Mode = 'oobe';  State = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE' }
        @{ Mode = 'AUDIT'; State = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_AUDIT' }
    ) {
        param($Mode, $State)
        $r = Invoke-SysprepConfig -Mode $Mode -Scenario "Add-Log '$script:BcdLine'; `$global:ImageState = '$State'; Write-Tag; 0"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be "Sysprep completed ($($Mode.ToLowerInvariant())/shutdown)"
        $r.Starts.Count | Should -Be 1
        $r.Starts[0] | Should -Match "^/generalize /$Mode /shutdown /unattend:"
        $r.Sleeps | Should -Be 0
        $r.Deployed | Should -BeTrue
    }

    It 'waits for a state that arrives late' {
        $r = Invoke-SysprepConfig -Scenario "`$global:LateState = '$script:Oobe'; Write-Tag; 0"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Sleeps | Should -Be 3
    }

    It 'waits for a tag that arrives late' {
        $r = Invoke-SysprepConfig -Scenario "`$global:ImageState = '$script:Oobe'; `$global:LateTag = `$true; 0"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Sleeps | Should -Be 3
    }

    It 'replaces the tag and state of an earlier run' {
        $r = Invoke-SysprepConfig -InitialState $script:Oobe -OldTag -Scenario 'Write-Tag; 0'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }
}

Describe 'sysprep_config: runs that did not complete' {

    It 'returns Error with the package names when validation stops with exit code 0' {
        $lines = @((Get-PackageLine 'New.App_1.0_x64__abc'), (Get-PackageLine 'New.App_1.0_x64__abc'), (Get-PackageLine 'Other.App_2.0_x64__def'))
        $scenario = "Add-Log @('$($lines -join "','")', '2026-12-24 10:00:01, Error SYSPRP hr = 0x80073cf2', '$script:BcdLine'); 0"
        $r = Invoke-SysprepConfig -Scenario $scenario
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Verified | Should -Not -BeNullOrEmpty
        $r.Message | Should -Match 'exit code: 0, ImageState: IMAGE_STATE_COMPLETE'
        $r.Message | Should -Match 'blocking apps: New\.App_1\.0_x64__abc, Other\.App_2\.0_x64__def$'
        $r.Output | Should -Match '\[ERROR\] Sysprep did not complete'
        $r.Output | Should -Match '0x80073cf2'
        $r.Output | Should -Not -Match 'BCD:'
        $r.Sleeps | Should -Be 10
    }

    It 'does not report packages from an earlier run' {
        $r = Invoke-SysprepConfig -OldLog (Get-PackageLine 'Old.App_1.0_x64__abc') `
            -Scenario "Add-Log '$(Get-PackageLine 'New.App_1.0_x64__abc')'; 0"
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'New\.App'
        ($r.Message + $r.Output) | Should -Not -Match 'Old\.App'
    }

    It 'points to the log when only an earlier run logged a package' {
        $r = Invoke-SysprepConfig -OldLog (Get-PackageLine 'Old.App_1.0_x64__abc') -Scenario '0'
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'see .*Panther\\setuperr\.log$'
        ($r.Message + $r.Output) | Should -Not -Match 'Old\.App'
    }

    It 'reads the whole log when it was recreated and is shorter' {
        $old = @(1..5 | ForEach-Object { Get-PackageLine "Old.App$_" })
        $r = Invoke-SysprepConfig -OldLog $old `
            -Scenario "Remove-Item -LiteralPath `$global:LogPath; Add-Log '$(Get-PackageLine 'New.App_1.0_x64__abc')'; 0"
        $r.Message | Should -Match 'blocking apps: New\.App_1\.0_x64__abc$'
    }

    It 'rejects the expected state (before the run: <InitialState>) when the tag is <Case>' -TestCases @(
        @{ Case = 'missing'; OldTag = $false; InitialState = 'IMAGE_STATE_COMPLETE' }
        @{ Case = 'old';     OldTag = $true;  InitialState = 'IMAGE_STATE_COMPLETE' }
        @{ Case = 'missing'; OldTag = $false; InitialState = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE' }
        @{ Case = 'old';     OldTag = $true;  InitialState = 'IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE' }
    ) {
        param($Case, $OldTag, $InitialState)
        $r = Invoke-SysprepConfig -InitialState $InitialState -OldTag:$OldTag -Scenario "`$global:ImageState = '$script:Oobe'; 0"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Verified | Should -Not -BeNullOrEmpty
        $r.Message | Should -Match 'ImageState: IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE \(no new Sysprep_succeeded\.tag\)'
        $r.Sleeps | Should -Be 10
    }

    It 'returns Error when the tag is new but the state is not the expected one' {
        $r = Invoke-SysprepConfig -Scenario 'Write-Tag; 0'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Not -Match 'Sysprep_succeeded'
    }

    It 'returns Error for a non-zero exit code, whatever the state is' {
        $r = Invoke-SysprepConfig -Scenario "`$global:ImageState = '$script:Oobe'; Write-Tag; 31"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'exit code: 31'
        $r.Sleeps | Should -Be 0
    }

    It 'returns Error when ImageState is that of the other mode' {
        $r = Invoke-SysprepConfig -Scenario "`$global:ImageState = '$script:Audit'; Write-Tag; 0"
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match $script:Audit
    }

    It 'returns Error when ImageState cannot be read' {
        $r = Invoke-SysprepConfig -Scenario '$global:ImageState = $null; Write-Tag; 0'
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'ImageState: unreadable'
    }

    It 'returns Error and points to the log when the log is missing' {
        $r = Invoke-SysprepConfig -Scenario '0'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'see .*Panther\\setuperr\.log$'
        $r.Output | Should -Match '\[WARNING\] Sysprep log not found'
    }

    It 'returns Error and points to the log when the log is locked' {
        $r = Invoke-SysprepConfig -Scenario "Add-Log '$(Get-PackageLine 'New.App')'; `$global:Lock = [System.IO.File]::Open(`$global:LogPath, 'Open', 'Read', 'None'); 0"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'see .*Panther\\setuperr\.log$'
        $r.Output | Should -Match '\[WARNING\] Sysprep log could not be read'
    }

    It 'reads the log while another process still has it open for writing' {
        $r = Invoke-SysprepConfig -Scenario "Add-Log '$(Get-PackageLine 'New.App')'; `$global:Writer = [System.IO.File]::Open(`$global:LogPath, 'Open', 'Write', 'ReadWrite'); 0"
        $r.Message | Should -Match 'blocking apps: New\.App$'
    }

    It 'returns Error without a verification result when sysprep cannot start' {
        $r = Invoke-SysprepConfig -Scenario "throw 'cannot start'"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeNullOrEmpty
        $r.Message | Should -Match 'Sysprep execution failed: cannot start'
    }
}

Describe 'sysprep_config: invalid Mode' {

    It 'deploys nothing and starts nothing for "<Mode>"' -TestCases @(
        @{ Mode = 'generalize' }
        @{ Mode = '' }
    ) {
        param($Mode)
        $r = Invoke-SysprepConfig -Mode $Mode -Scenario '0'
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Invalid Mode value'
        @($r.Starts).Count | Should -Be 0
        $r.Deployed | Should -BeFalse
    }
}
