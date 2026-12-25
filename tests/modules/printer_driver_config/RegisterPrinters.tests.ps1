# ========================================
# Pester v5 tests: printer_config and printers that are already registered
# ========================================
# Target   : modules/standard/printer_driver_config/printer_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# printer cmdlets are functions that work on tables in memory. The child also
# has no module path, no module auto-loading and no PATH, so a cmdlet or tool
# without a stub is "not recognized" there instead of changing this PC. The
# first test checks that.
#
# Like the real cmdlets, the Get-Printer and Set-Printer stubs treat -Name as
# a wildcard pattern. All addresses are documentation addresses (192.0.2.0/24).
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
function Confirm-ModuleExecution { param($Message) return (& $global:OnConfirm) }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Calls = New-Object System.Collections.ArrayList
$global:Printers = New-Object System.Collections.ArrayList
$global:Ports = New-Object System.Collections.ArrayList
$global:Drivers = @('Driver A', 'Driver B')
# Hooks a test can replace.
$global:OnConfirm = { return $null }
$global:OnSet = { }
$global:SetIsIgnored = $false
$global:DriverListFails = $false

function Set-FakePort {
    param([string]$Name, $Address)
    [void]$global:Ports.Add([PSCustomObject]@{ Name = $Name; PrinterHostAddress = $Address })
}
function Set-FakePrinter {
    param([string]$Name, [string]$Driver, [string]$Port, [string]$Type = 'Local', [int]$JobCount = 0)
    [void]$global:Printers.Add([PSCustomObject]@{
        Name = $Name; DriverName = $Driver; PortName = $Port; Type = $Type; JobCount = $JobCount })
}

function Get-PrinterDriver {
    [CmdletBinding()] param([string]$Name)
    if ($global:DriverListFails) { throw 'the spooler does not answer' }
    foreach ($d in $global:Drivers) { if (-not $Name -or $d -like $Name) { [PSCustomObject]@{ Name = $d } } }
}
function Get-Printer {
    [CmdletBinding()] param([string]$Name)
    foreach ($p in @($global:Printers)) {
        # A copy, as from the real cmdlet: it does not follow later changes.
        if (-not $Name -or $p.Name -like $Name) { $p.PSObject.Copy() }
    }
}
function Get-PrinterPort {
    [CmdletBinding()] param([string]$Name)
    foreach ($p in @($global:Ports)) { if (-not $Name -or $p.Name -like $Name) { $p.PSObject.Copy() } }
}
function Add-PrinterPort {
    [CmdletBinding()] param([string]$Name, [string]$PrinterHostAddress)
    [void]$global:Calls.Add("addport $Name")
    if (-not $PrinterHostAddress) { throw 'no address' }
    Set-FakePort $Name $PrinterHostAddress
}
function Add-Printer {
    [CmdletBinding()] param([string]$Name, [string]$DriverName, [string]$PortName)
    [void]$global:Calls.Add("add $Name")
    if ($DriverName -notin $global:Drivers) { throw 'the driver does not exist' }
    Set-FakePrinter $Name $DriverName $PortName
}
function Set-Printer {
    [CmdletBinding()] param([string]$Name, $InputObject, [string]$DriverName, [string]$PortName)
    $pattern = $Name
    if ($InputObject) { $pattern = [System.Management.Automation.WildcardPattern]::Escape($InputObject.Name) }
    $what = @()
    if ($PSBoundParameters.ContainsKey('DriverName')) { $what += "driver=$DriverName" }
    if ($PSBoundParameters.ContainsKey('PortName')) { $what += "port=$PortName" }
    foreach ($p in @($global:Printers)) {
        if ($p.Name -notlike $pattern) { continue }
        [void]$global:Calls.Add("set $($p.Name) $($what -join ' ')")
        & $global:OnSet
        if ($global:SetIsIgnored) { continue }
        if ($PSBoundParameters.ContainsKey('DriverName')) { $p.DriverName = $DriverName }
        if ($PSBoundParameters.ContainsKey('PortName')) { $p.PortName = $PortName }
    }
}
# The module must never remove anything.
function Remove-Printer     { [void]$global:Calls.Add('remove printer') }
function Remove-PrinterPort { [void]$global:Calls.Add('remove port') }
function Remove-PrintJob    { [void]$global:Calls.Add('remove job') }
function Restart-Service    { [void]$global:Calls.Add('restart service') }
'@

    $script:Run = @'
$runs = foreach ($n in 1..$RunCount) {
    $global:Calls.Clear()
    $out = @(& $ModuleScript)
    [PSCustomObject]@{
        OutputCount = $out.Count
        Status      = $out[-1].Status
        Message     = $out[-1].Message
        Verified    = $out[-1].Verified
        Calls       = @($global:Calls)
        Printers    = @($global:Printers | ForEach-Object { "$($_.Name)|$($_.DriverName)|$($_.PortName)" })
        Ports       = @($global:Ports | ForEach-Object { "$($_.Name)|$($_.PrinterHostAddress)" })
    }
}
ConvertTo-Json -InputObject @($runs) -Depth 4 | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module on the PC described by $Setup and returns one result per
    # run. $Rows are "Name,Driver,Address"; they come from printer_list.csv, or
    # from the SELECTED_PRINTER_* variables with -Source Hostlist.
    function Invoke-PrinterConfig {
        param([string[]]$Rows, [scriptblock]$Setup = { }, [string]$Source = 'CSV', [int]$RunCount = 1,
              [string[]]$HostlistRows = @())
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\printer_driver_config\printer_config.ps1') -Destination $dir
        if ($Source -eq 'Hostlist') { $HostlistRows = $Rows; $Rows = @() }
        $lines = @('Enabled,TargetHost,PrinterName,DriverName,PortAddress,Description') +
            @($Rows | Where-Object { $_ } | ForEach-Object { "1,,$_,Some description" })
        Set-Content -LiteralPath (Join-Path $dir 'printer_list.csv') -Value $lines -Encoding Ascii
        $environment = @()
        $i = 0
        foreach ($row in $HostlistRows) {
            $i++
            $f = $row.Split(',')
            $environment += "`$env:SELECTED_PRINTER_${i}_NAME = '$($f[0])'"
            $environment += "`$env:SELECTED_PRINTER_${i}_DRIVER = '$($f[1])'"
            $environment += "`$env:SELECTED_PRINTER_${i}_PORT = '$($f[2])'"
        }
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText +
            @($script:Stubs) + $environment + @("`$RunCount = $RunCount", $Setup.ToString(), $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'printer_config.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $results = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        foreach ($r in $results) { $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen }
        return $results
    }
}

Describe 'printer_config test isolation' {

    It 'cannot reach the real printer cmdlets or tools, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Get-Printer', 'Set-Printer', 'Add-Printer', 'Add-PrinterPort', 'Remove-Printer', 'Remove-PrinterPort',
                  'PrintManagement\Set-Printer', 'PrintManagement\Add-Printer', 'pnputil.exe', 'rundll32.exe') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 10
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'printer_config: a printer that is not registered yet' {

    It 'is created with its port, and skipped on the next run' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' -RunCount 2
        $r[0].Status | Should -Be 'Success'
        $r[0].Verified | Should -BeTrue
        $r[0].OutputCount | Should -Be 1
        $r[0].Calls | Should -Be @('addport IP_192.0.2.10', 'add P1')
        $r[0].Printers | Should -Be @('P1|Driver A|IP_192.0.2.10')
        $r[0].Screen | Should -Match ([regex]::Escape('[CREATE]'))
        $r[1].Status | Should -Be 'Skipped'
        $r[1].Verified | Should -BeTrue
        $r[1].Calls | Should -BeNullOrEmpty
    }

    It 'fails when its driver is missing' {
        $r = Invoke-PrinterConfig 'P1,Driver X,192.0.2.10'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Printers | Should -BeNullOrEmpty
    }

    It 'fails when its name is blank' {
        $r = Invoke-PrinterConfig ',Driver A,192.0.2.10' { function Add-Printer { throw 'empty name' } }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
    }

    It 'is not touched when the user cancels' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.11' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'
            $global:OnConfirm = { New-ModuleResult -Status 'Cancelled' -Message 'User canceled' }
        }
        $r.Status | Should -Be 'Cancelled'
        $r.Calls | Should -BeNullOrEmpty
    }
}

Describe 'printer_config: a registered printer' {

    It 'is skipped without any change when everything matches' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'
        }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        $r.Calls | Should -BeNullOrEmpty
        $r.Screen | Should -Match ([regex]::Escape('[SKIP]'))
    }

    It 'gets its port corrected without touching the driver, from <Source>' -TestCases @(
        @{ Source = 'CSV' }
        @{ Source = 'Hostlist' }
    ) {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' -Source $Source -RunCount 2 {
            Set-FakePort 'IP_192.0.2.99' '192.0.2.99'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.99'
        }
        $r[0].Status | Should -Be 'Success'
        $r[0].Verified | Should -BeTrue
        $r[0].Calls | Should -Be @('addport IP_192.0.2.10', 'set P1 port=IP_192.0.2.10')
        $r[0].Printers | Should -Be @('P1|Driver A|IP_192.0.2.10')
        # The old port stays.
        $r[0].Ports | Should -Be @('IP_192.0.2.99|192.0.2.99', 'IP_192.0.2.10|192.0.2.10')
        $r[0].Screen | Should -Match ([regex]::Escape('[CHANGE]'))
        $r[0].Screen | Should -Match ([regex]::Escape('IP_192.0.2.99 -> IP_192.0.2.10'))
        $r[1].Status | Should -Be 'Skipped'
        $r[1].Verified | Should -BeTrue
        $r[1].Calls | Should -BeNullOrEmpty
    }

    It 'gets its driver corrected without touching the port' {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Calls | Should -Be @('set P1 driver=Driver B')
        $r.Screen | Should -Match 'Driver A -> Driver B'
    }

    It 'gets the driver and the port corrected in one call' {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePort 'IP_192.0.2.99' '192.0.2.99'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.99'
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Calls | Should -Be @('set P1 driver=Driver B port=IP_192.0.2.10')
    }

    It 'is corrected when it was on a <Port> port' -TestCases @(
        @{ Port = 'USB001' }
        @{ Port = 'WSD-1234' }
    ) {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' ([scriptblock]::Create(
            "Set-FakePort '$Port' `$null; Set-FakePrinter 'P1' 'Driver A' '$Port'"))
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Printers | Should -Be @('P1|Driver A|IP_192.0.2.10')
        $r.Ports | Should -Contain "$Port|"
    }

    It 'is still corrected when the driver list cannot be read' {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' {
            $global:DriverListFails = $true
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }

    It 'does not change a printer whose name merely matches as a pattern' {
        $r = Invoke-PrinterConfig 'Printer[1],Driver B,192.0.2.10' -RunCount 2 {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePort 'IP_192.0.2.99' '192.0.2.99'
            Set-FakePrinter 'Printer1' 'Driver A' 'IP_192.0.2.99'
            Set-FakePrinter 'Printer[1]' 'Driver A' 'IP_192.0.2.10'
        }
        $r[0].Status | Should -Be 'Success'
        $r[0].Verified | Should -BeTrue
        $r[0].Printers | Should -Be @('Printer1|Driver A|IP_192.0.2.99', 'Printer[1]|Driver B|IP_192.0.2.10')
        $r[1].Status | Should -Be 'Skipped'
        $r[1].Verified | Should -BeTrue
    }
}

Describe 'printer_config: a registered printer that cannot be corrected' {

    It 'fails untouched when the driver is <Name>, from <Source>' -TestCases @(
        @{ Name = 'missing'; Driver = 'Driver X'; Source = 'CSV' }
        @{ Name = 'missing'; Driver = 'Driver X'; Source = 'Hostlist' }
        @{ Name = 'blank'; Driver = ''; Source = 'CSV' }
        @{ Name = 'blank'; Driver = ''; Source = 'Hostlist' }
    ) {
        $r = Invoke-PrinterConfig "P1,$Driver,192.0.2.10" -Source $Source {
            Set-FakePort 'IP_192.0.2.99' '192.0.2.99'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.99'
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Calls | Should -BeNullOrEmpty
        $r.Screen | Should -Match ([regex]::Escape('[BLOCKED]'))
    }

    It 'fails and shows the waiting jobs when Windows refuses the change' {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10' -JobCount 3
            $global:OnSet = { throw 'the printer is busy' }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Calls | Should -Be @('set P1 driver=Driver B')
        $r.Screen | Should -Match 'the printer is busy.*3'
    }

    It 'fails the verification when the change is accepted but not made' {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'
            $global:SetIsIgnored = $true
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -Be $false
    }

    It 'does not touch a printer of type "<Type>"' -TestCases @(
        @{ Type = 'Connection' }
        @{ Type = '' }
    ) {
        $r = Invoke-PrinterConfig 'P1,Driver B,192.0.2.10' ([scriptblock]::Create(
            "Set-FakePort 'IP_192.0.2.10' '192.0.2.10'; Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10' -Type '$Type'"))
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Calls | Should -BeNullOrEmpty
    }

    It 'does not pass a shared printer that happens to match' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.10'
            Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10' -Type 'Connection'
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
    }
}

Describe 'printer_config: a port whose name and address disagree' {

    It 'is not used or changed for <Name>, from <Source>' -TestCases @(
        @{ Name = 'a printer already on it'; Source = 'CSV'; Existing = "Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'" }
        @{ Name = 'a printer already on it'; Source = 'Hostlist'; Existing = "Set-FakePrinter 'P1' 'Driver A' 'IP_192.0.2.10'" }
        @{ Name = 'a printer on another port'; Source = 'CSV'; Existing = "Set-FakePort 'USB001' `$null; Set-FakePrinter 'P1' 'Driver A' 'USB001'" }
        @{ Name = 'a new printer'; Source = 'CSV'; Existing = '' }
        @{ Name = 'a new printer'; Source = 'Hostlist'; Existing = '' }
    ) {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' -Source $Source ([scriptblock]::Create(
            "Set-FakePort 'IP_192.0.2.10' '192.0.2.20'; $Existing"))
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Calls | Should -BeNullOrEmpty
        $r.Ports | Should -Contain 'IP_192.0.2.10|192.0.2.20'
        $r.Screen | Should -Match '192\.0\.2\.20'
    }

    It 'is reported with the printers that use it' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' {
            Set-FakePort 'IP_192.0.2.10' '192.0.2.20'
            Set-FakePrinter 'Someone else' 'Driver B' 'IP_192.0.2.10'
        }
        $r.Status | Should -Be 'Error'
        $r.Calls | Should -BeNullOrEmpty
        $r.Screen | Should -Match 'Someone else'
        $r.Printers | Should -Be @('Someone else|Driver B|IP_192.0.2.10')
    }
}

Describe 'printer_config: the same printer name twice' {

    It 'is registered once when both rows say the same' {
        $r = Invoke-PrinterConfig 'P1,Driver A,192.0.2.10' -HostlistRows 'p1,Driver A,192.0.2.10'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be 'Success: 1, Skip: 1, Fail: 0'
    }

    It 'keeps the first row (<Name>) and fails the other, on every run' -TestCases @(
        @{ Name = 'two CSV rows'; Rows = @('P1,Driver A,192.0.2.10', 'P1,Driver B,192.0.2.11'); HostlistRows = @() }
        @{ Name = 'hostlist before CSV'; Rows = @('P1,Driver B,192.0.2.11'); HostlistRows = @('P1,Driver A,192.0.2.10') }
    ) {
        $r = Invoke-PrinterConfig $Rows -HostlistRows $HostlistRows -RunCount 2
        $r[0].Status | Should -Be 'Partial'
        $r[0].Verified | Should -Be $false
        $r[0].Printers | Should -Be @('P1|Driver A|IP_192.0.2.10')
        $r[1].Status | Should -Be 'Error'
        $r[1].Verified | Should -Be $false
        $r[1].Calls | Should -BeNullOrEmpty
        $r[1].Printers | Should -Be @('P1|Driver A|IP_192.0.2.10')
    }
}
