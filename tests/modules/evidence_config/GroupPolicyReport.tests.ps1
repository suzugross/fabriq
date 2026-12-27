# ========================================
# Pester v5 tests: evidence_config section 24 (Group Policy Report)
# ========================================
# Target   : modules/standard/evidence_config/evidence_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: every scenario runs the module in one child powershell.exe with all
# sections except 24 disabled. gpresult is a function that only writes a dummy
# file, so no real policy data is read. Output goes to TestDrive.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    $harness = Join-Path $script:Work 'harness.ps1'
    Set-Content -LiteralPath $harness -Encoding UTF8 -Value @'
param([string]$ModuleScript, [string]$WorkRoot)

function Show-Info { param($Message) }
function Write-Host { }
function Confirm-ModuleExecution { param($Message) return $null }
function Resolve-ModuleDataPath { param($Path) return $Path }
function Import-ModuleCsv {
    param($Path)
    foreach ($row in (Import-Csv -LiteralPath $Path -Encoding UTF8)) {
        $on = if ($row.Id -eq '24' -and -not $global:Case.Disabled) { '1' } else { '0' }
        [PSCustomObject]@{ Id = $row.Id; Title = $row.Title; Enabled = $on }
    }
}
function New-BatchResult { param([int]$Success, [int]$Fail, $Title) return [PSCustomObject]@{ Success = $Success; Fail = $Fail } }
function Get-CimInstance { param($ClassName, $ErrorAction) return [PSCustomObject]@{ PartOfDomain = $false; Domain = 'WORKGROUP' } }

# Each step is: exit code, and whether the report file is written.
function gpresult {
    $global:Calls += ($args -join ' ')
    $path = $args[[array]::IndexOf($args, '/h') + 1]
    $global:TempFile = $path
    $step = $global:Case.Steps[$global:Calls.Count - 1]
    if ($step.File) { Set-Content -LiteralPath $path -Value "dummy report $($global:Calls.Count)" }
    $global:LASTEXITCODE = $step.Exit
    'dummy gpresult output'
}

$cases = @{
    full          = @{ Steps = @(@{ Exit = 0; File = $true }) }
    computerOnly  = @{ Steps = @(@{ Exit = 0; File = $false }, @{ Exit = 0; File = $true }) }
    exitCode      = @{ Steps = @(@{ Exit = 1; File = $false }) }
    exitCodeFile  = @{ Steps = @(@{ Exit = 1; File = $true }) }
    retryNoFile   = @{ Steps = @(@{ Exit = 0; File = $false }, @{ Exit = 0; File = $false }) }
    retryExitCode = @{ Steps = @(@{ Exit = 0; File = $false }, @{ Exit = 5; File = $true }) }
    disabled      = @{ Steps = @(); Disabled = $true }
}

$env:SELECTED_NEW_PCNAME = 'PC1'
$global:FabriqUniqueId = 'TESTUID'
$all = @{}
foreach ($name in $cases.Keys) {
    $global:Case = $cases[$name]
    $global:Calls = @()
    $global:TempFile = $null
    $global:FabriqEvidenceBasePath = Join-Path $WorkRoot $name
    $result = & $ModuleScript
    $dir = Join-Path $global:FabriqEvidenceBasePath 'pc_information'
    $manifest = Get-Content -LiteralPath (Join-Path $dir 'manifest.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $summary = Join-Path $dir '24_GroupPolicySummary.txt'
    $html = Join-Path $dir '24_GroupPolicy.html'
    $all[$name] = @{
        Calls    = @($global:Calls)
        Success  = $result.Success
        Fail     = $result.Fail
        Section  = @($manifest.sections | Where-Object { $_.id -eq '24' })[0]
        Partial  = $manifest.summary.partialCount
        Summary  = if (Test-Path -LiteralPath $summary) { [System.IO.File]::ReadAllText($summary) } else { '' }
        Html     = if (Test-Path -LiteralPath $html) { (Get-Content -LiteralPath $html -Raw).Trim() } else { '' }
        TempLeft = [bool]($global:TempFile -and (Test-Path -LiteralPath $global:TempFile))
    }
}
$all | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $WorkRoot 'result.json') -Encoding UTF8
'@

    $module = Join-Path $script:RepoRoot 'modules\standard\evidence_config\evidence_config.ps1'
    $script:Output = & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $harness -ModuleScript $module -WorkRoot $script:Work 2>&1 | Out-String
    $resultFile = Join-Path $script:Work 'result.json'
    if (-not (Test-Path -LiteralPath $resultFile)) { throw "The child process wrote no result: $script:Output" }
    $script:R = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
}

Describe 'evidence_config section 24' {
    It 'keeps the full report and does not run gpresult again' {
        $c = $script:R.full
        @($c.Calls).Count | Should -Be 1
        $c.Calls[0] | Should -Not -Match '/scope'
        $c.Section.status | Should -Be 'Success'
        $c.Section.reason | Should -BeNullOrEmpty
        $c.Html | Should -Be 'dummy report 1'
        $c.Summary | Should -Match 'Report scope:\s+Computer and user'
        $c.Fail | Should -Be 0
    }

    It 'collects the computer side alone when gpresult returns 0 without a file' {
        $c = $script:R.computerOnly
        @($c.Calls).Count | Should -Be 2
        $c.Calls[1] | Should -Match '^/scope computer /h '
        $c.Section.status | Should -Be 'Partial'
        $c.Section.reason | Should -Match 'computer side only'
        @($c.Section.files) | Should -Be @('24_GroupPolicySummary.txt', '24_GroupPolicy.html')
        $c.Partial | Should -Be 1
        $c.Html | Should -Be 'dummy report 2'
    }

    It 'does not count the computer side alone as a failure' {
        $script:R.computerOnly.Fail | Should -Be 0
        $script:R.computerOnly.Success | Should -Be $script:R.full.Success
    }

    It 'says in the summary that the user side is missing' {
        $s = $script:R.computerOnly.Summary
        $s | Should -Match 'Report scope:\s+Computer only'
        $s | Should -Not -Match 'reflects the executing user'
        [regex]::Matches($s, '(?m)^gpresult exit code:\s+0').Count | Should -Be 1
        $s | Should -Match 'Computer-only retry exit code: 0'
    }

    It 'fails at once when the exit code is not 0 (<Name>)' -TestCases @(
        @{ Name = 'exitCode' }
        @{ Name = 'exitCodeFile' }
    ) {
        param($Name)
        $c = $script:R.$Name
        @($c.Calls).Count | Should -Be 1
        $c.Section.status | Should -Be 'Failed'
        $c.Section.reason | Should -Match 'exit=1'
        $c.Fail | Should -Be 1
        $c.Html | Should -BeNullOrEmpty
    }

    It 'fails when the computer side cannot be collected either (<Name>)' -TestCases @(
        @{ Name = 'retryNoFile'; Reason = 'retry exit=0, temp html present=False' }
        @{ Name = 'retryExitCode'; Reason = 'retry exit=5, temp html present=True' }
    ) {
        param($Name, $Reason)
        $c = $script:R.$Name
        @($c.Calls).Count | Should -Be 2
        $c.Section.status | Should -Be 'Failed'
        $c.Section.reason | Should -Match ([regex]::Escape($Reason))
        @($c.Section.files).Count | Should -Be 0
        $c.Fail | Should -Be 1
    }

    It 'does not run gpresult when the section is disabled' {
        @($script:R.disabled.Calls).Count | Should -Be 0
        $script:R.disabled.Section.status | Should -Be 'Skipped'
    }

    It 'leaves no temporary file in any case' {
        foreach ($p in $script:R.PSObject.Properties) { $p.Value.TempLeft | Should -BeFalse -Because $p.Name }
    }
}
