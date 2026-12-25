# ========================================
# Pester v5 tests: dpi_config picks the connected display and its real scale
# ========================================
# Target   : modules/extended/dpi_config/dpi_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which
#   - the registry cmdlets are functions that work on a table in memory,
#   - the registry drives are removed and PATH is empty (no reg.exe),
#   - the class that asks Windows about the displays is a stand-in that is
#     defined first, so the module never compiles the real one.
# The first test checks that. Neither the displays nor the registry of the
# PC that runs the tests matter.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = @(foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    })

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
$env:PSModulePath = ''
$env:PATH = ''
$PSModuleAutoLoadingPreference = 'None'
Microsoft.PowerShell.Management\Remove-PSDrive -Name HKCU, HKLM -Force

Add-Type -TypeDefinition @"
using System.Collections.Generic;
public class FabriqDpiDisplayQuery {
    public class DisplayPath {
        public string SourceKey;
        public bool HasPosition;
        public int X;
        public int Y;
        public int NameStatus;
        public string MonitorId;
        public string FriendlyName;
        public int DpiStatus;
        public int MinRel;
        public int CurRel;
        public int MaxRel;
    }
    public class QueryResult {
        public int Status;
        public DisplayPath[] Paths;
    }
    public static bool IsStandIn = true;
    // One answer per query; the last one stays.
    public static List<QueryResult> Answers = new List<QueryResult>();
    public static QueryResult Query() {
        QueryResult next = Answers[0];
        if (Answers.Count > 1) Answers.RemoveAt(0);
        return next;
    }
}
"@
'@

    $script:Stubs = @'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Start-Sleep { }
function Test-AdminPrivilege { return $true }
function Resolve-HkcuRoot { @{ PsDrivePath = 'HKCU:'; Label = 'Current User'; Redirected = $false } }
function Confirm-ModuleExecution {
    param($Message)
    [void]$global:Calls.Add('confirm')
    if ($global:AnswerNo) { return (New-ModuleResult -Status 'Cancelled' -Message 'User canceled') }
    return $null
}
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:AutoPilotMode = $true
$global:AutoConfirmMode = $false
$global:AnswerNo = $false
$global:HiveLoadCode = 0
$global:Calls = New-Object System.Collections.ArrayList
$global:Prompts = 0
$global:Answers = New-Object System.Collections.Queue
$global:OnSet = { param($Path, $Value) $global:Reg[$Path] = $Value }

function Read-Host {
    param($Prompt)
    $global:Prompts++
    if ($global:Answers.Count -eq 0) { throw "unexpected prompt: $Prompt" }
    return $global:Answers.Dequeue()
}

# Registry in memory: path -> DpiValue, or $null for a key without the value.
$global:PerMonitor = 'HKCU:\Control Panel\Desktop\PerMonitorSettings'
$global:Hive = 'HKU:\Hive\Control Panel\Desktop\PerMonitorSettings'
$global:Configuration = 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers\Configuration'
$global:ScaleFactors = 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers\ScaleFactors'
$global:Reg = @{}

function Join-Path { param($Path, $ChildPath) return "$($Path.TrimEnd('\'))\$ChildPath" }
function Test-Path {
    param($Path)
    if ($Path -like '*\ntuser.dat') { return $true }
    return [bool]@($global:Reg.Keys | Where-Object { $_ -eq $Path -or $_.StartsWith("$Path\", [StringComparison]::OrdinalIgnoreCase) }).Count
}
function Get-ChildItem {
    [CmdletBinding()] param($Path)
    foreach ($k in @($global:Reg.Keys)) {
        if ($k.StartsWith("$Path\", [StringComparison]::OrdinalIgnoreCase)) { [PSCustomObject]@{ PSChildName = $k.Substring($Path.Length + 1) } }
    }
}
function Get-ItemProperty {
    [CmdletBinding()] param($Path, $Name)
    if ($null -eq $global:Reg[$Path]) { Write-Error "no value at $Path"; return }
    # PS 5.1 returns a DWORD above Int32.MaxValue as an unsigned number
    $v = [long]$global:Reg[$Path]
    if ($v -lt 0) { $v += 4294967296 }
    [PSCustomObject]@{ DpiValue = $v }
}
function New-Item { param($Path, [switch]$Force) if (-not $global:Reg.ContainsKey($Path)) { $global:Reg[$Path] = $null } }
function Set-ItemProperty {
    [CmdletBinding()] param($Path, $Name, $Value, $Type, [switch]$Force)
    [void]$global:Calls.Add("set $Path=$Value")
    & $global:OnSet $Path $Value
}
function New-ItemProperty {
    [CmdletBinding()] param($Path, $Name, $Value, $PropertyType, [switch]$Force)
    [void]$global:Calls.Add("set $Path=$Value")
    & $global:OnSet $Path $Value
}
function Get-PSDrive { [CmdletBinding()] param($Name) }
function New-PSDrive { param($Name, $PSProvider, $Root) }
function Remove-PSDrive { param($Name, [switch]$Force) }
function reg {
    [void]$global:Calls.Add("reg $($args[0])")
    $global:LASTEXITCODE = if ($args[0] -eq 'load') { $global:HiveLoadCode } else { 0 }
}

# Displays. Min is the distance from the recommended scale down to 100%:
# 0 = recommended 100%, -2 = recommended 150%.
function New-Display {
    param([string]$Id, [int]$Min = 0, [int]$Max = 4, [int]$X = 0, [int]$Y = 0, [string]$Source = "s$X,$Y",
          [int]$NameStatus = 0, [int]$DpiStatus = 0, [switch]$NoPosition)
    $d = New-Object FabriqDpiDisplayQuery+DisplayPath
    $d.SourceKey = $Source; $d.HasPosition = -not $NoPosition; $d.X = $X; $d.Y = $Y
    $d.NameStatus = $NameStatus; $d.DpiStatus = $DpiStatus; $d.MinRel = $Min; $d.MaxRel = $Max
    if ($NameStatus -eq 0) { $d.MonitorId = $Id }
    return $d
}
function Add-Answer {
    param([object[]]$Displays = @(), [int]$Status = 0)
    $a = New-Object FabriqDpiDisplayQuery+QueryResult
    $a.Status = $Status
    $a.Paths = [FabriqDpiDisplayQuery+DisplayPath[]]$Displays
    [FabriqDpiDisplayQuery]::Answers.Add($a)
}
function Set-Displays {
    param([object[]]$Displays = @(), [int]$Status = 0)
    [FabriqDpiDisplayQuery]::Answers.Clear()
    Add-Answer -Displays $Displays -Status $Status
}

# The PC of the report: one display without an EDID, two keys left behind.
$global:VmId = 'NOEDID_15AD_0405_00000000_000F0000_0'
$global:VmKey = "$VmId^20ED182961F2CFDB3A2D28C95A99744F"
$global:Reg["$Configuration\MSBDD_NOEDID_15AD_0405_00000000_000F0000_0^C13AE38966E73205F75BFACA84EB83A5"] = $null
$global:Reg["$Configuration\MSNILNOEDID_1414_008D_FFFFFFFF_FFFFFFFF_0^030B4FCE00727AC1593E5B6FD18648D6"] = $null
$global:Reg["$Configuration\$VmKey"] = $null
Set-Displays (New-Display $VmId -Max 2)
'@

    $script:Run = @'
$out = @(& $ModuleScript)
$values = @{}
foreach ($k in $global:Reg.Keys) {
    if ($k -like "$PerMonitor\*") { $values["HKCU " + $k.Substring($PerMonitor.Length + 1)] = $global:Reg[$k] }
    if ($k -like "$Hive\*") { $values["HIVE " + $k.Substring($Hive.Length + 1)] = $global:Reg[$k] }
}
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Prompts     = $global:Prompts
    Writes      = @($global:Calls | Where-Object { $_ -like 'set *' }).Count
    Calls       = @($global:Calls)
    Values      = [PSCustomObject]$values
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module on the PC described by $Setup. $Rows are "HardwareID,ScalePercent".
    function Invoke-DpiConfig {
        param([string[]]$Rows, [scriptblock]$Setup = { })
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\extended\dpi_config\dpi_config.ps1') -Destination $dir
        $lines = @('Enabled,HardwareID,ScalePercent,Description,Segment') + @($Rows | ForEach-Object { "1,$_,Some description," })
        Set-Content -LiteralPath (Join-Path $dir 'dpi_list.csv') -Value $lines -Encoding Ascii
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screenPath = Join-Path $dir 'screen.txt'
        $p = Start-Process -FilePath powershell.exe -PassThru -WindowStyle Hidden `
            -RedirectStandardOutput $screenPath -RedirectStandardError (Join-Path $dir 'stderr.txt') `
            -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$harness`" -ModuleScript `"$(Join-Path $dir 'dpi_config.ps1')`" -ResultPath `"$resultPath`""
        if (-not $p.WaitForExit(120000)) { $p.Kill(); throw 'The module did not come back within 120 seconds' }
        $screen = (Get-Content -LiteralPath $screenPath, (Join-Path $dir 'stderr.txt')) -join "`n"
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }

    $script:VmKey = 'NOEDID_15AD_0405_00000000_000F0000_0^20ED182961F2CFDB3A2D28C95A99744F'

    # Nothing was written, not even the hive was opened.
    function Assert-Untouched {
        param($Result, [string]$Reason)
        $Result.Status | Should -Be 'Error'
        $Result.Verified | Should -Be $false
        $Result.Prompts | Should -Be 0
        $Result.Calls | Should -BeNullOrEmpty
        $Result.OutputCount | Should -Be 1
        $Result.Message | Should -Match ([regex]::Escape($Reason))
    }
}

Describe 'dpi_config test isolation' {

    It 'cannot reach the registry, reg.exe or the real display class' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
$found = @()
if (Microsoft.PowerShell.Management\Test-Path 'HKCU:\Control Panel') { $found += 'HKCU' }
if (Microsoft.PowerShell.Management\Test-Path 'HKLM:\SYSTEM') { $found += 'HKLM' }
if (Get-Command reg, reg.exe -ErrorAction SilentlyContinue) { $found += 'reg' }
if (-not [FabriqDpiDisplayQuery]::IsStandIn) { $found += 'class' }
"found: $($found -join ',')"
'@)
        $out = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        $out | Should -Be 'found: '
    }

    It 'uses a stand-in with the same members as the real class' {
        $module = [IO.File]::ReadAllText((Join-Path $script:RepoRoot 'modules\extended\dpi_config\dpi_config.ps1'))
        foreach ($class in 'DisplayPath', 'QueryResult') {
            $members = foreach ($text in $module, $script:Isolation) {
                $body = [regex]::Match($text, "(?s)public class $class \{(.*?)\}").Groups[1].Value
                @([regex]::Matches($body, 'public ([\w\[\]]+ \w+);') | ForEach-Object { $_.Groups[1].Value }) -join '|'
            }
            $members[0] | Should -Not -BeNullOrEmpty
            $members[1] | Should -Be $members[0]
        }
        $module | Should -Match 'public static QueryResult Query\(\)'
    }
}

Describe 'dpi_config: AUTO uses the connected primary display' {

    It 'does not wait for an answer when other displays left their keys behind' {
        $r = Invoke-DpiConfig 'AUTO,100'
        $r.Prompts | Should -Be 0
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.OutputCount | Should -Be 1
        $r.Values."HKCU $script:VmKey" | Should -Be 0
        $r.Values."HIVE $script:VmKey" | Should -Be 0
        $r.Writes | Should -Be 2
    }

    It 'writes one step up for 125% on a display with 100% recommended' {
        $r = Invoke-DpiConfig 'AUTO,125'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values."HKCU $script:VmKey" | Should -Be 1
        $r.Values."HIVE $script:VmKey" | Should -Be 1
    }

    It 'leaves a correct value alone' {
        $r = Invoke-DpiConfig 'AUTO,125' { $Reg["$PerMonitor\$VmKey"] = 1; $Reg["$Hive\$VmKey"] = 1 }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        $r.Writes | Should -Be 0
    }

    It 'repairs the value an earlier version wrote' {
        $r = Invoke-DpiConfig 'AUTO,125' { $Reg["$PerMonitor\$VmKey"] = -1; $Reg["$Hive\$VmKey"] = -1 }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values."HKCU $script:VmKey" | Should -Be 1
        $r.Values."HIVE $script:VmKey" | Should -Be 1
    }

    It 'writes one step down for 125% on a display with 150% recommended' {
        $r = Invoke-DpiConfig 'AUTO,125' { Set-Displays (New-Display $VmId -Min -2 -Max 2) }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values."HKCU $script:VmKey" | Should -Be -1
        $r.Values."HIVE $script:VmKey" | Should -Be -1
    }

    It 'finds the primary display when Windows lists it second' {
        $r = Invoke-DpiConfig 'AUTO,125' {
            Set-Displays (New-Display 'AAA1111_1' -X 1920 -Min -2), (New-Display 'BBB2222_1')
            $Reg["$ScaleFactors\AAA1111_1^01"] = $null
            $Reg["$ScaleFactors\BBB2222_1^02"] = $null
            $Reg["$PerMonitor\AAA1111_1^01"] = 0
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values.'HKCU BBB2222_1^02' | Should -Be 1
        $r.Values.'HKCU AAA1111_1^01' | Should -Be 0
        $r.Writes | Should -Be 2
    }

    It 'ignores a key that stands for a set of displays' {
        $r = Invoke-DpiConfig 'AUTO,125' {
            $Reg["$Configuration\$VmId+AAA1111_1^0A"] = $null
            $Reg["$Configuration\AAA1111_1+$VmId^0B"] = $null
        }
        $r.Status | Should -Be 'Success'
        $r.Writes | Should -Be 2
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }

    It 'writes nothing when <Name>' -TestCases @(
        @{ Name = 'the recommended scale cannot be read'; Reason = 'recommended scale could not be read (code 31)'; Setup = {
            Set-Displays (New-Display $VmId -DpiStatus 31) } }
        @{ Name = 'Windows does not return the display id'; Reason = 'did not return the display id (code 87)'; Setup = {
            Set-Displays (New-Display $VmId -NameStatus 87) } }
        @{ Name = 'the display has no registry key'; Reason = 'no registry key found'; Setup = {
            $Reg.Remove("$Configuration\$VmKey") } }
        @{ Name = 'the display has two registry keys'; Reason = '2 different registry keys'; Setup = {
            $Reg["$PerMonitor\$VmId^FF"] = 0 } }
        @{ Name = 'the display is duplicated from one image'; Reason = 'is duplicated'; Setup = {
            Set-Displays (New-Display $VmId -Source 'a'), (New-Display 'AAA1111_1' -Source 'a') } }
        @{ Name = 'two images are at the same place'; Reason = 'is duplicated'; Setup = {
            Set-Displays (New-Display $VmId -Source 'a'), (New-Display 'AAA1111_1' -Source 'b') } }
        @{ Name = 'two displays have the same id'; Reason = 'share the id'; Setup = {
            Set-Displays (New-Display $VmId), (New-Display $VmId -X 1920) } }
        @{ Name = 'no display is known to be the primary one'; Reason = 'primary display could not be determined'; Setup = {
            Set-Displays (New-Display $VmId -NoPosition) } }
        @{ Name = 'the displays cannot be read'; Reason = 'could not be read (code 5)'; Setup = {
            Set-Displays -Status 5 } }
        @{ Name = 'no display is connected'; Reason = 'no connected display'; Setup = {
            Set-Displays } }
    ) {
        Assert-Untouched (Invoke-DpiConfig 'AUTO,125' $Setup) $Reason
    }

    It 'writes nothing for a scale the resolution does not allow' {
        Assert-Untouched (Invoke-DpiConfig 'AUTO,175') '175% is not available at the current resolution (up to 150%)'
    }
}

Describe 'dpi_config: HardwareID' {

    It 'accepts <Id> for a connected display' -TestCases @(
        @{ Id = 'NOEDID_15AD' }
        @{ Id = 'NOEDID_15AD_0405_00000000_000F0000_0^20ED182961F2CFDB3A2D28C95A99744F' }
    ) {
        $r = Invoke-DpiConfig "$Id,125"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }

    It 'fails for a display that is not connected, even when its key is there' {
        $r = Invoke-DpiConfig 'MSBDD,125' {
            $Reg["$PerMonitor\MSBDD_NOEDID_15AD_0405_00000000_000F0000_0^C13AE38966E73205F75BFACA84EB83A5"] = 0
        }
        Assert-Untouched $r "no connected display matches 'MSBDD'"
    }

    It 'gives the reason when the matching display cannot be configured' {
        Assert-Untouched (Invoke-DpiConfig 'NOEDID_15AD,125' { $Reg.Remove("$Configuration\$VmKey") }) 'no registry key found'
    }

    It 'uses the recommended scale of each display of the same model' {
        $r = Invoke-DpiConfig 'CMN14D4,125' {
            Set-Displays (New-Display 'CMN14D40_1'), (New-Display 'CMN14D40_2' -X 1920 -Min -2)
            $Reg["$ScaleFactors\CMN14D40_1^01"] = $null
            $Reg["$ScaleFactors\CMN14D40_2^02"] = $null
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values.'HKCU CMN14D40_1^01' | Should -Be 1
        $r.Values.'HKCU CMN14D40_2^02' | Should -Be -1
    }
}

Describe 'dpi_config: questions to the operator' {

    It 'never asks in <Mode> for a row with <Blank>' -TestCases @(
        @{ Mode = 'AutoPilot'; Blank = 'no display'; Row = ',125'; Reason = 'HardwareID is blank'; Setup = { } }
        @{ Mode = 'AutoPilot'; Blank = 'no scale'; Row = 'AUTO,'; Reason = 'ScalePercent is blank'; Setup = { } }
        @{ Mode = 'a single run'; Blank = 'no display'; Row = ',125'; Reason = 'HardwareID is blank'; Setup = {
            $global:AutoPilotMode = $false; $global:AutoConfirmMode = $true } }
        @{ Mode = 'a single run'; Blank = 'no scale'; Row = 'AUTO,'; Reason = 'ScalePercent is blank'; Setup = {
            $global:AutoPilotMode = $false; $global:AutoConfirmMode = $true } }
    ) {
        Assert-Untouched (Invoke-DpiConfig $Row $Setup) $Reason
    }

    It 'asks in a manual run and skips on 0 for a row with <Blank>' -TestCases @(
        @{ Blank = 'no display'; Row = ',125' }
        @{ Blank = 'no scale'; Row = 'AUTO,' }
    ) {
        $r = Invoke-DpiConfig $Row { $global:AutoPilotMode = $false; $Answers.Enqueue('0') }
        $r.Prompts | Should -Be 1
        $r.Status | Should -Be 'Skipped'
        $r.Writes | Should -Be 0
    }

    It 'applies the display and the scale the operator selects' {
        $r = Invoke-DpiConfig ',' { $global:AutoPilotMode = $false; $Answers.Enqueue('1'); $Answers.Enqueue('2') }
        $r.Prompts | Should -Be 2
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }

    It 'fails when the operator selects a scale that is not available' {
        $r = Invoke-DpiConfig 'AUTO,' { $global:AutoPilotMode = $false; $Answers.Enqueue('5') }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Writes | Should -Be 0
    }

    It 'lets the operator select when AUTO cannot decide in a manual run' {
        $r = Invoke-DpiConfig 'AUTO,125' {
            $global:AutoPilotMode = $false
            $Answers.Enqueue('1')
            Set-Displays (New-Display 'AAA1111_1' -DpiStatus 31), (New-Display $VmId -X 1920)
        }
        $r.Prompts | Should -Be 1
        $r.Status | Should -Be 'Success'
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }

    It 'fails in a manual run without a display that can be configured' {
        Assert-Untouched (Invoke-DpiConfig 'AUTO,125' {
            $global:AutoPilotMode = $false
            Set-Displays (New-Display $VmId -DpiStatus 31)
        }) 'no connected display can be configured'
    }

    It 'changes nothing after No' {
        $r = Invoke-DpiConfig 'AUTO,125' { $global:AutoPilotMode = $false; $global:AnswerNo = $true }
        $r.Status | Should -Be 'Cancelled'
        $r.Calls | Should -Be @('confirm')
    }
}

Describe 'dpi_config: verification' {

    It 'fails when <Name>' -TestCases @(
        @{ Name = 'the recommended scale changes during the run'; Reason = 'recommended scale changed from 100% to 150%'; Setup = {
            Add-Answer (New-Display $VmId -Min -2 -Max 2) } }
        @{ Name = 'the display goes away during the run'; Reason = 'no longer found'; Setup = {
            Add-Answer (New-Display 'AAA1111_1') } }
        @{ Name = 'the value does not stay'; Reason = 'could not be read back'; Setup = {
            $global:OnSet = { param($Path, $Value) $global:Reg[$Path] = 0 } } }
    ) {
        $r = Invoke-DpiConfig 'AUTO,125' $Setup
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Screen | Should -Match ([regex]::Escape($Reason))
        # The hive is always closed again
        $r.Calls[-1] | Should -Be 'reg unload'
    }

    It 'also checks a value that was already there' {
        $r = Invoke-DpiConfig 'AUTO,125' {
            $Reg["$PerMonitor\$VmKey"] = 1; $Reg["$Hive\$VmKey"] = 1
            Add-Answer (New-Display $VmId -Min -2 -Max 2)
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Writes | Should -Be 0
    }

    It 'fails when a write is refused' {
        $r = Invoke-DpiConfig 'AUTO,125' { $global:OnSet = { throw 'access denied' } }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Calls[-1] | Should -Be 'reg unload'
    }

    It 'applies the rows it can decide and reports the others' {
        $r = Invoke-DpiConfig 'MSBDD,125', 'AUTO,125'
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -Be $false
        $r.Message | Should -Be "Success: 1, Skip: 0, Fail: 1 (no connected display matches 'MSBDD')"
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }

    It 'still configures the current user when the default profile cannot be opened' {
        $r = Invoke-DpiConfig 'AUTO,125' { $global:HiveLoadCode = 1 }
        $r.Status | Should -Be 'Success'
        $r.Writes | Should -Be 1
        $r.Values."HKCU $script:VmKey" | Should -Be 1
    }
}
