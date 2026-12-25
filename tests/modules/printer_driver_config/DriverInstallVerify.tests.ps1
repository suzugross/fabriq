# ========================================
# Pester v5 tests: printer_driver_install's verification covers every name
# ========================================
# Target   : modules/standard/printer_driver_config/printer_driver_install.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# printer cmdlets and pnputil are functions that work on a table in memory.
# The child also has no module path, no module auto-loading and no PATH, so a
# cmdlet or tool without a stub is "not recognized" there instead of changing
# this PC. The first test checks that.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that the outcome is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    }

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
$env:PSModulePath = ''
$env:PATH = ''
$PSModuleAutoLoadingPreference = 'None'
Get-ChildItem Env: | Where-Object { $_.Name -like 'SELECTED_*' } | ForEach-Object { Remove-Item -LiteralPath "Env:$($_.Name)" }
'@

    $script:Stubs = @'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Resolve-ModuleDataPath { param($Path) return $Path }
function Confirm-ModuleExecution { param($Message) return $null }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Drivers = New-Object System.Collections.ArrayList

function Get-CimInstance {
    [CmdletBinding()] param([string]$ClassName)
    if ($ClassName -ne 'Win32_OperatingSystem') { throw "unexpected class $ClassName" }
    [PSCustomObject]@{ Version = '10.0.26300'; ProductType = 1; SuiteMask = 256 }
}
# 259: the package is already in the driver store. A test can choose another code.
$global:PnpExitCode = 259
function pnputil { $global:LASTEXITCODE = $global:PnpExitCode }
function Get-PrinterDriver {
    [CmdletBinding()] param([string]$Name)
    foreach ($d in @($global:Drivers)) { if (-not $Name -or $d -like $Name) { [PSCustomObject]@{ Name = $d } } }
}
function Add-PrinterDriver {
    [CmdletBinding()] param([string]$Name, [string]$InfPath)
    [void]$global:Drivers.Add($Name)
}
'@

    $script:Run = @'
$out = @(& $ModuleScript)
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Drivers     = @($global:Drivers)
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # The INF on the PC offers "Driver A" and "Driver B". $Requested go to
    # printer_driver_list.csv, $Installed are registered beforehand. pnputil ends
    # with $PnpExitCode; with -AddFails, Add-PrinterDriver refuses every driver.
    function Invoke-DriverInstall {
        param([string[]]$Requested, [string[]]$Installed = @(), [int]$PnpExitCode = 259, [switch]$AddFails)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path (Join-Path $dir 'INF\Model')
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\printer_driver_config\printer_driver_install.ps1') -Destination $dir
        Set-Content -LiteralPath (Join-Path $dir 'INF\Model\fabriq_test_only.inf') -Encoding Ascii -Value @(
            '[Version]', 'Class=Printer', '[Manufacturer]', '"Test"=Models,NTamd64,NTx86'
            '[Models.NTamd64]', '"Driver A" = INSTALL_A', '"Driver B" = INSTALL_B'
            '[Models.NTx86]', '"Driver A" = INSTALL_A', '"Driver B" = INSTALL_B')
        $lines = @('Enabled,TargetHost,DriverName,Description') + @($Requested | ForEach-Object { "1,,$_,Some description" })
        Set-Content -LiteralPath (Join-Path $dir 'printer_driver_list.csv') -Value $lines -Encoding Ascii
        $setup = @($Installed | ForEach-Object { "[void]`$global:Drivers.Add('$_')" })
        $setup += "`$global:PnpExitCode = $PnpExitCode"
        if ($AddFails) { $setup += "function Add-PrinterDriver { [CmdletBinding()] param([string]`$Name, [string]`$InfPath) throw 'refused by test' }" }
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs) + $setup + @($script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'printer_driver_install.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }
}

Describe 'printer_driver_install test isolation' {

    It 'cannot reach the real printer cmdlets or pnputil, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Get-PrinterDriver', 'Add-PrinterDriver', 'PrintManagement\Add-PrinterDriver', 'pnputil', 'pnputil.exe') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 5
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'printer_driver_install: names that no INF offers' {

    It 'fails the verification next to a driver that is already registered' {
        $r = Invoke-DriverInstall 'Driver A', 'Gone' -Installed 'Driver A'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Message | Should -Be 'Success: 0, Skip: 1, Fail: 1'
        $r.OutputCount | Should -Be 1
        $r.Screen | Should -Match 'VERIFY FAILED\] Gone'
        $r.Screen | Should -Match 'Gone .*\(FAIL\)'
    }

    It 'fails the verification next to a driver that is installed now' {
        $r = Invoke-DriverInstall 'Driver A', 'Gone'
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -Be $false
        $r.Drivers | Should -Be @('Driver A')
    }

    It 'still counts as a failure when the driver is registered, but reads back' {
        $r = Invoke-DriverInstall 'Driver A', 'Other' -Installed 'Driver A', 'Other'
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Be 'Success: 0, Skip: 1, Fail: 1'
        $r.Verified | Should -BeTrue
        $r.Screen | Should -Match 'VERIFIED\] Other'
    }

    It 'is an error without a verification result when no name matches' {
        $r = Invoke-DriverInstall 'Gone'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $null
    }
}

Describe 'printer_driver_install: names the INF offers' {

    It 'passes the verification when all of them are registered' {
        $r = Invoke-DriverInstall 'Driver A', 'Driver B' -Installed 'Driver B'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be 'Success: 1, Skip: 1, Fail: 0'
    }
}

Describe 'printer_driver_install: pnputil exit codes' {

    It 'treats 3010 as registered, and says that a restart is required' {
        $r = Invoke-DriverInstall 'Driver A' -PnpExitCode 3010
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.Drivers | Should -Be @('Driver A')
        $r.Screen | Should -Match '\[WARNING\] A system restart is required'
    }

    It 'still fails after 3010 when the driver cannot be added' {
        $r = Invoke-DriverInstall 'Driver A' -PnpExitCode 3010 -AddFails
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
    }

    It 'does not ask for a restart after <Code>' -ForEach @(@{ Code = 0 }, @{ Code = 259 }) {
        $r = Invoke-DriverInstall 'Driver A' -PnpExitCode $Code
        $r.Status | Should -Be 'Success'
        $r.Screen | Should -Not -Match 'restart is required'
    }

    It 'fails on any other code, without adding the driver' -ForEach @(@{ Code = 2 }, @{ Code = 5 }) {
        $r = Invoke-DriverInstall 'Driver A' -PnpExitCode $Code
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        @($r.Drivers).Count | Should -Be 0
    }
}
