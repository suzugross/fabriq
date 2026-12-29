# ========================================
# Pester v5 tests: evidence_config section 22 (Office License)
# ========================================
# Target   : modules/standard/evidence_config/evidence_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: every scenario runs the module in one child powershell.exe with all
# sections except 22 disabled. The Click-to-Run registry key and C:\Users are
# faked, and ProgramFiles points to TestDrive, where OSPP.vbs is a dummy script
# that prints fixed text through the real cscript.exe.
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
        $on = if ($row.Id -eq '22') { '1' } else { '0' }
        [PSCustomObject]@{ Id = $row.Id; Title = $row.Title; Enabled = $on }
    }
}
function New-BatchResult { param([int]$Success, [int]$Fail, $Title) return [PSCustomObject]@{ Success = $Success; Fail = $Fail } }

function Test-Path {
    [CmdletBinding()]
    param([Parameter(Position = 0)]$Path, $LiteralPath, $PathType)
    if ("$Path" -like 'HKLM:*ClickToRun*') { return [bool]$global:Case.Product }
    Microsoft.PowerShell.Management\Test-Path @PSBoundParameters
}
function Get-ItemProperty {
    [CmdletBinding()]
    param([Parameter(Position = 0)]$Path)
    if ("$Path" -like 'HKLM:*ClickToRun*') { return [PSCustomObject]@{ ProductReleaseIds = $global:Case.Product } }
    Microsoft.PowerShell.Management\Get-ItemProperty @PSBoundParameters
}
function Get-ChildItem {
    [CmdletBinding()]
    param([Parameter(Position = 0)]$Path, [switch]$Directory, [switch]$File)
    if ("$Path" -eq 'C:\Users') { $PSBoundParameters['Path'] = $global:UsersDir }
    Microsoft.PowerShell.Management\Get-ChildItem @PSBoundParameters
}

$licensed = 'LICENSE STATUS:  ---LICENSED--- '
$grace    = 'LICENSE STATUS:  ---OOB_GRACE--- '
$notify   = @('LICENSE STATUS:  ---NOTIFICATIONS--- ', 'ERROR CODE: 0xC004F009')
$noKey    = @('---Processing--------------------------', '<No installed product keys detected>', '---Exiting-----------------------------')
$cases = @{
    licensed      = @{ Product = 'ProPlus2024Volume'; Ospp = @('LICENSE NAME: Office 24', $licensed) }
    twoLicensed   = @{ Product = 'ProPlus2024Volume,VisioPro2024Volume'; Ospp = @($licensed, $licensed) }
    noKey         = @{ Product = 'ProPlus2024Volume'; Ospp = $noKey }
    grace         = @{ Product = 'ProPlus2024Volume'; Ospp = @($grace) }
    notifications = @{ Product = 'ProPlus2024Volume'; Ospp = $notify }
    unlicensed    = @{ Product = 'ProPlus2024Volume'; Ospp = @('LICENSE STATUS:  ---UNLICENSED--- ') }
    mixed         = @{ Product = 'ProPlus2024Volume,VisioPro2024Volume'; Ospp = @($licensed, $grace) }
    noStatus      = @{ Product = 'ProPlus2024Volume'; Ospp = @('Input Error: something else') }
    empty         = @{ Product = 'ProPlus2024Volume'; Ospp = @() }
    noOspp        = @{ Product = 'ProPlus2024Volume' }
    subNoSignIn   = @{ Product = 'O365ProPlusRetail'; Ospp = $notify }
    subNoKey      = @{ Product = 'O365ProPlusRetail'; Ospp = $noKey }
    subSignedIn   = @{ Product = 'O365ProPlusRetail'; Ospp = $notify; Vnext = $true }
    noOffice      = @{ Product = '' }
}

$env:SELECTED_NEW_PCNAME = 'PC1'
$global:FabriqUniqueId = 'TESTUID'
$all = @{}
foreach ($name in $cases.Keys) {
    $global:Case = $cases[$name]
    $root = Join-Path $WorkRoot $name
    $global:UsersDir = Join-Path $root 'Users'
    $officeDir = Join-Path $root 'PF\Microsoft Office\root\Office16'
    $null = New-Item -ItemType Directory -Force -Path $global:UsersDir, $officeDir
    $env:ProgramFiles = Join-Path $root 'PF'
    ${env:ProgramFiles(x86)} = Join-Path $root 'PF86'
    if ($global:Case.ContainsKey('Ospp')) {
        $vbs = @("' dummy") + @($global:Case.Ospp | ForEach-Object { 'WScript.Echo "' + $_ + '"' })
        Set-Content -LiteralPath (Join-Path $officeDir 'OSPP.vbs') -Value $vbs -Encoding ASCII
    }
    if ($global:Case.Vnext) {
        $licDir = Join-Path $global:UsersDir 'user1\AppData\Local\Microsoft\Office\Licenses\5'
        $null = New-Item -ItemType Directory -Force -Path $licDir
        $inner = '{"Status":"Provisioned","LicenseType":"Subscription","ProductReleaseId":"O365ProPlusRetail"}'
        $outer = '{"License":"' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($inner)) + '"}'
        [IO.File]::WriteAllBytes((Join-Path $licDir '1'), [Text.Encoding]::Unicode.GetBytes($outer))
    }
    $global:FabriqEvidenceBasePath = Join-Path $root 'evidence'
    $result = & $ModuleScript
    $dir = Join-Path $global:FabriqEvidenceBasePath 'pc_information'
    $manifest = Get-Content -LiteralPath (Join-Path $dir 'manifest.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $text = [System.IO.File]::ReadAllText((Join-Path $dir '22_OfficeLicense.txt'))
    $all[$name] = @{
        Success    = $result.Success
        Fail       = $result.Fail
        Section    = @($manifest.sections | Where-Object { $_.id -eq '22' })[0]
        Conclusion = @([regex]::Matches($text, 'CONCLUSION: (.+?)\r?\n') | ForEach-Object { $_.Groups[1].Value.Trim() })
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

Describe 'evidence_config section 22' {
    It 'is licensed only when every status is LICENSED (<Name>)' -TestCases @(
        @{ Name = 'licensed' }
        @{ Name = 'twoLicensed' }
    ) {
        param($Name)
        $c = $script:R.$Name
        @($c.Conclusion) | Should -Be @('VL/buy-once Office, OSPP appears licensed.')
        $c.Section.status | Should -Be 'Success'
        $c.Section.reason | Should -BeNullOrEmpty
    }

    It 'fails the section when Office is not activated (<Name>)' -TestCases @(
        @{ Name = 'noKey'; Text = 'no product key installed.' }
        @{ Name = 'grace'; Text = 'activation required (OSPP status: OOB_GRACE).' }
        @{ Name = 'notifications'; Text = 'activation required (OSPP status: NOTIFICATIONS).' }
        @{ Name = 'unlicensed'; Text = 'activation required (OSPP status: UNLICENSED).' }
        @{ Name = 'mixed'; Text = 'activation required (OSPP status: LICENSED, OOB_GRACE).' }
        @{ Name = 'noStatus'; Text = 'activation status could not be read.' }
        @{ Name = 'empty'; Text = 'activation status could not be read.' }
        @{ Name = 'noOspp'; Text = 'activation status could not be read.' }
    ) {
        param($Name, $Text)
        $c = $script:R.$Name
        @($c.Conclusion) | Should -Be @("VL/buy-once Office, $Text")
        $c.Section.status | Should -Be 'Failed'
        $c.Section.reason | Should -Match 'ProPlus2024Volume'
    }

    It 'keeps the subscription and no-Office verdicts (<Name>)' -TestCases @(
        @{ Name = 'subNoSignIn'; Status = 'Partial'; Text = 'M365 subscription installed but no Provisioned' }
        @{ Name = 'subNoKey'; Status = 'Partial'; Text = 'M365 subscription installed but no Provisioned' }
        @{ Name = 'subSignedIn'; Status = 'Success'; Text = 'LICENSED \(M365 subscription, 1 Provisioned' }
        @{ Name = 'noOffice'; Status = 'Success'; Text = 'No Office detected' }
    ) {
        param($Name, $Status, $Text)
        $c = $script:R.$Name
        @($c.Conclusion).Count | Should -Be 1
        @($c.Conclusion)[0] | Should -Match $Text
        $c.Section.status | Should -Be $Status
    }

    It 'never counts a license verdict as a collection failure' {
        foreach ($p in $script:R.PSObject.Properties) {
            $p.Value.Fail | Should -Be 0 -Because $p.Name
            $p.Value.Success | Should -Be 1 -Because $p.Name
        }
    }
}
