# ========================================
# Pester v5 tests: windows_feature_config and features Windows does not have
# ========================================
# Target   : modules/standard/windows_feature_config/windows_feature_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# three DISM cmdlets are functions that work on a table in memory. The child
# also has no module path and no module auto-loading, so a cmdlet without a
# stub is "not recognized" there instead of changing this PC. The first test
# checks that.
#
# Like the real cmdlet, the stub returns nothing, without an error, for a
# name it does not know.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result and gate functions, so that the outcome is decided as
    # in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $kernelText = @{}
    foreach ($name in 'New-ModuleResult', 'New-BatchResult', 'Get-FabriqGateBarrier') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $kernelText[$name] = $fn.Extent.Text
    }
    $script:KernelText = @($kernelText['New-ModuleResult'], $kernelText['New-BatchResult'])
    . ([scriptblock]::Create($kernelText['Get-FabriqGateBarrier']))

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
$env:PSModulePath = ''
$PSModuleAutoLoadingPreference = 'None'
'@

    $script:Stubs = @'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Test-AdminPrivilege { return $true }
function Resolve-ModuleDataPath { param($Path) return $Path }
function Confirm-ModuleExecution { param($Message) & $global:OnConfirm; return $null }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Calls = New-Object System.Collections.ArrayList
$global:ListQueries = 0
$global:Features = @{ Other = 'Disabled' }
# Hooks a test can replace.
$global:OnConfirm = { }
$global:OnQuery = { param($Name) }
$global:OnList = { }
$global:OnDisable = { param($Name) $global:Features[$Name] = 'DisablePending' }

function Get-WindowsOptionalFeature {
    [CmdletBinding()]
    param([switch]$Online, [string]$FeatureName)
    if ($PSBoundParameters.ContainsKey('FeatureName')) {
        & $global:OnQuery $FeatureName
        if ($global:Features.ContainsKey($FeatureName)) {
            [PSCustomObject]@{ FeatureName = $FeatureName; State = $global:Features[$FeatureName] }
        }
        return
    }
    $global:ListQueries++
    & $global:OnList
    foreach ($n in $global:Features.Keys) { [PSCustomObject]@{ FeatureName = $n; State = $global:Features[$n] } }
}
function Enable-WindowsOptionalFeature {
    [CmdletBinding()]
    param([switch]$Online, [string]$FeatureName, [switch]$NoRestart, [switch]$All, [string]$Source, [switch]$LimitAccess)
    [void]$global:Calls.Add("enable $FeatureName")
    $global:Features[$FeatureName] = 'Enabled'
}
function Disable-WindowsOptionalFeature {
    [CmdletBinding()]
    param([switch]$Online, [string]$FeatureName, [switch]$NoRestart)
    [void]$global:Calls.Add("disable $FeatureName")
    & $global:OnDisable $FeatureName
}
'@

    $script:Run = @'
$out = @(& $ModuleScript)
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Calls       = @($global:Calls)
    ListQueries = $global:ListQueries
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module on the PC described by $Setup. $Rows are "Action,FeatureName".
    function Invoke-FeatureConfig {
        param([string[]]$Rows, [scriptblock]$Setup = { })
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\windows_feature_config\windows_feature_config.ps1') -Destination $dir
        $lines = @('Enabled,Action,FeatureName,IncludeAllSubFeatures,Source,LimitAccess,Description,Segment') +
            @($Rows | ForEach-Object { "1,$_,,,,Some description," })
        Set-Content -LiteralPath (Join-Path $dir 'windows_feature_list.csv') -Value $lines -Encoding Ascii
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'windows_feature_config.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }

    # True when a __GATE__ after the module would stop the profile.
    function Test-GateBlocks {
        param($Result)
        $rows = @([PSCustomObject]@{ Order = 10 }, [PSCustomObject]@{ Order = 20; _IsGate = $true })
        return ($null -ne (Get-FabriqGateBarrier -Rows $rows -StatusMap @{ 10 = $Result.Status } -VerifiedMap @{ 10 = $Result.Verified }))
    }
}

Describe 'windows_feature_config test isolation' {

    It 'cannot reach the real DISM cmdlets, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Get-WindowsOptionalFeature', 'Enable-WindowsOptionalFeature', 'Disable-WindowsOptionalFeature',
                  'Dism\Enable-WindowsOptionalFeature', 'Dism\Disable-WindowsOptionalFeature') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 5
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'windows_feature_config: disabling a feature Windows does not have' {

    It 'is Skipped without a verification result and does not stop at a gate' {
        $r = Invoke-FeatureConfig 'Disable,GoneA', 'Disable,GoneB'
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -Be $null
        $r.Message | Should -Be 'Success: 0, Skip: 2, Fail: 0 (not found, skipped: GoneA, GoneB)'
        $r.OutputCount | Should -Be 1
        $r.Calls | Should -BeNullOrEmpty
        Test-GateBlocks $r | Should -BeFalse
        $r.Screen | Should -Match ([regex]::Escape('[NOT FOUND - SKIP]'))
        $r.Screen | Should -Match '\[SKIP\] .*GoneA'
        $r.Screen | Should -Not -Match 'VERIFY FAILED'
        # One list per pass, however many names are missing.
        $r.ListQueries | Should -Be 2
    }

    It 'does not spoil a run in which another row is applied' {
        $r = Invoke-FeatureConfig 'Disable,Gone', 'Disable,Real' { $global:Features.Real = 'Enabled' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be 'Success: 1, Skip: 1, Fail: 0 (not found, skipped: Gone)'
        $r.Calls | Should -Be @('disable Real')
        Test-GateBlocks $r | Should -BeFalse
    }

    It 'is Skipped together with a row already in its target state' {
        $r = Invoke-FeatureConfig 'Disable,Gone', 'Disable,Other'
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        Test-GateBlocks $r | Should -BeFalse
    }

    It 'does not hide the failure of another row' {
        $r = Invoke-FeatureConfig 'Disable,Gone', 'Disable,Real' {
            $global:Features.Real = 'Enabled'
            $global:OnDisable = { throw 'boom' }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        Test-GateBlocks $r | Should -BeTrue
    }

    It 'does not turn a run with only an invalid row besides it into an unverified one' {
        $r = Invoke-FeatureConfig 'Disable,Gone', 'Remove,Other'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
    }
}

Describe 'windows_feature_config: enabling a feature Windows does not have' {

    It 'still fails' {
        $r = Invoke-FeatureConfig 'Enable,Gone'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Message | Should -Be 'Success: 0, Skip: 0, Fail: 1'
        $r.Screen | Should -Match ([regex]::Escape('[ERROR] Unknown feature: Gone'))
        $r.Calls | Should -BeNullOrEmpty
    }

    It 'still gives Partial next to an applied row' {
        $r = Invoke-FeatureConfig 'Enable,Gone', 'Enable,Other'
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -Be $false
        $r.Calls | Should -Be @('enable Other')
    }
}

Describe 'windows_feature_config: a state that cannot be read is a failure, not a missing feature' {

    It 'fails when <Name>' -TestCases @(
        @{ Name = 'the query by name throws'; Row = 'Disable,Gone'; Reason = '0x800702E4 needs elevation'; Setup = {
            $global:OnQuery = { throw (New-Object System.Runtime.InteropServices.COMException 'needs elevation', 0x800702E4) } } }
        @{ Name = 'the feature list throws'; Row = 'Disable,Gone'; Reason = 'feature list: 0x80070003 bad image'; Setup = {
            $global:OnList = { throw (New-Object System.Runtime.InteropServices.COMException 'bad image', 0x80070003) } } }
        @{ Name = 'the feature list is empty'; Row = 'Disable,Gone'; Reason = 'the feature list is empty'; Setup = {
            $global:Features = @{} } }
        @{ Name = 'the list has the feature but the query by name is empty'; Row = 'Disable,Real'; Reason = 'is in the feature list'; Setup = {
            $global:OnList = { [PSCustomObject]@{ FeatureName = 'real'; State = 'Enabled' } } } }
        @{ Name = 'the CSV name has a stray space'; Row = 'Disable,Real '; Reason = 'is in the feature list'; Setup = {
            $global:Features.Real = 'Enabled' } }
        @{ Name = 'the CSV name is blank'; Row = 'Disable,'; Reason = 'empty name'; Setup = {
            $global:OnQuery = { param($Name) if (-not $Name) { throw 'empty name' } } } }
    ) {
        $r = Invoke-FeatureConfig $Row $Setup
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Message | Should -Be 'Success: 0, Skip: 0, Fail: 1'
        $r.Calls | Should -BeNullOrEmpty
        $r.Screen | Should -Match ([regex]::Escape('[QUERY FAILED]'))
        $r.Screen | Should -Match ([regex]::Escape($Reason))
        Test-GateBlocks $r | Should -BeTrue
    }
}

Describe 'windows_feature_config: the state changes before the verification' {

    It 'fails the verification when the state can no longer be read' {
        $r = Invoke-FeatureConfig 'Disable,Real' {
            $global:Features.Real = 'Enabled'
            $global:OnDisable = { $global:OnQuery = { throw 'DISM is broken' } }
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -Be $false
        $r.Screen | Should -Match 'VERIFY FAILED.*DISM is broken'
        Test-GateBlocks $r | Should -BeTrue
    }

    It 'passes when a disabled feature is gone afterwards' {
        $r = Invoke-FeatureConfig 'Disable,Real' {
            $global:Features.Real = 'Enabled'
            $global:OnDisable = { param($Name) $global:Features.Remove($Name) }
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }

    It 'fails the verification when a missing feature shows up enabled' {
        $r = Invoke-FeatureConfig 'Disable,Late' { $global:OnConfirm = { $global:Features.Late = 'Enabled' } }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -Be $false
        Test-GateBlocks $r | Should -BeTrue
    }
}

Describe 'windows_feature_config: features that exist' {

    It 'reads no feature list when every name is known' {
        $r = Invoke-FeatureConfig 'Disable,Real', 'Enable,Other' { $global:Features.Real = 'Enabled' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be 'Success: 2, Skip: 0, Fail: 0'
        $r.Calls | Should -Be @('disable Real', 'enable Other')
        $r.ListQueries | Should -Be 0
    }
}
