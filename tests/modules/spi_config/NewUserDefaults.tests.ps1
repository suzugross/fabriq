# ========================================
# Pester v5 tests: spi_config covers the current user AND new users
# ========================================
# Target   : modules/standard/spi_config/spi_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which
#   - SpiHelper is a stand-in that is defined first, so the module never
#     compiles the class that calls Windows,
#   - the registry and file cmdlets are functions that work on tables in
#     memory, and the registry drives are removed,
#   - reg is a function as well, so no hive is ever mounted.
# The first test checks that.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:ModulePath = Join-Path $script:RepoRoot 'modules\standard\spi_config\spi_config.ps1'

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
using System;
using System.Collections.Generic;
public class SpiHelper {
    public static bool IsStandIn = true;
    public static Dictionary<uint, int> Values = new Dictionary<uint, int>();
    public static HashSet<uint> ReadsUiParam = new HashSet<uint> { 0x000B, 0x0017, 0x0060, 0x006B };
    public static HashSet<uint> Refuses = new HashSet<uint>();
    public static List<string> Sets = new List<string>();
    public static int GetValue(uint getAction) {
        if (!Values.ContainsKey(getAction + 1)) throw new Exception("GET failed");
        return Values[getAction + 1];
    }
    // Like Windows: a value in the wrong parameter counts as 0, and the call succeeds
    static bool Set(uint action, uint ui, int pv) {
        Sets.Add(action.ToString("X4"));
        if (Refuses.Contains(action)) return false;
        Values[action] = ReadsUiParam.Contains(action) ? (int)ui : pv;
        return true;
    }
    public static bool SetPvParam(uint action, int value) { return Set(action, 0, value); }
    public static bool SetUiParam(uint action, uint value) { return Set(action, value, 0); }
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
$global:IsAdmin = $true
$global:OtherUser = $false
$global:AnswerNo = $false
$global:RegisterFails = $false
$global:Confirms = 0
function Test-AdminPrivilege { return $global:IsAdmin }
function Resolve-HkcuRoot { @{ PsDrivePath = 'HKCU:'; Label = 'Current User'; Redirected = $global:OtherUser } }
function Confirm-ModuleExecution {
    param($Message)
    $global:Confirms++
    if ($global:AnswerNo) { return (New-ModuleResult -Status 'Cancelled' -Message 'User canceled') }
    return $null
}
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

# Registry keys in memory (path -> values) and files (path -> lines)
$global:Effects = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects'
$global:Entry   = 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{fabriq-spi-config}'
$global:Script  = 'C:\ProgramData\fabriq\apply_spi.ps1'
$global:Reg = @{}
$global:Files = @{}
$global:SubKeys = 0
$global:Removed = New-Object System.Collections.ArrayList
$global:Names = [ordered]@{ 0x1043 = 'ControlAnimations'; 0x1025 = 'DropShadow'; 0x1005 = 'ComboBoxAnimation'; 0x1017 = 'TooltipAnimation'
    0x101B = 'CursorShadow'; 0x1003 = 'MenuAnimation'; 0x1015 = 'SelectionFade'; 0x1007 = 'ListBoxSmoothScrolling' }
foreach ($a in $global:Names.Keys) {
    [SpiHelper]::Values[[uint32]$a] = 1
    $global:Reg["$Effects\$($global:Names[[object]$a])"] = @{ DefaultValue = 1 }
}
[SpiHelper]::Values[[uint32]0x1001] = 0
[SpiHelper]::Values[[uint32]0x0071] = 10
[SpiHelper]::Values[[uint32]0x006B] = 400

# The Default profile: marks (item -> value) and the state of the mount
$global:HiveFile = "$env:SystemDrive\Users\Default\ntuser.dat"
$global:HiveKey  = 'HKEY_USERS\fabriq_spi_default'
$global:HiveRoot = "Registry::$HiveKey\Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects"
$global:Files[$HiveFile] = @('hive')
$global:Marks = @{}
$global:Mounted = $false
$global:LoadFails = $false
$global:UnloadFailures = 0      # number of unload calls that fail
$global:MarkReadFails = $false
$global:MarkRemoveFails = $false
$global:RegCalls = New-Object System.Collections.ArrayList
function reg {
    $verb, $key, $file = @($args | ForEach-Object { $_ })
    [void]$global:RegCalls.Add("$verb")
    if ($key -ne $global:HiveKey) { throw "unexpected hive key $key" }
    $ok = switch ($verb) {
        'query'  { $global:Mounted }
        'load'   {
            if ($file -ne $global:HiveFile) { throw "unexpected hive file $file" }
            if ($global:LoadFails -or $global:Mounted) { $false } else { $global:Mounted = $true; $true }
        }
        'unload' {
            if ($global:UnloadFailures -gt 0) { $global:UnloadFailures--; $false }
            elseif ($global:Mounted) { $global:Mounted = $false; $true }
            else { $false }
        }
        default  { throw "unexpected reg $verb" }
    }
    $global:LASTEXITCODE = [int](-not $ok)
    # Like reg.exe, whose stderr throws when the preference is 'Stop'
    if (-not $ok) { Write-Error 'reg failed' }
}
function Start-Sleep { param($Seconds) }
function Set-AllMarks { foreach ($n in $global:Names.Values) { $global:Marks[$n] = 1 } }
function Get-MarkName {
    param($LiteralPath)
    if (-not $global:Mounted) { throw 'the hive is not mounted' }
    if (-not $LiteralPath.StartsWith("$global:HiveRoot\")) { throw "unexpected path $LiteralPath" }
    return $LiteralPath.Substring($global:HiveRoot.Length + 1)
}
function Remove-ItemProperty {
    [CmdletBinding()] param($LiteralPath, $Name, [switch]$Force)
    if ($Name -ne 'DefaultApplied') { throw "unexpected value $Name" }
    if ($global:MarkRemoveFails) { throw 'access denied' }
    $global:Marks.Remove((Get-MarkName $LiteralPath))
}

function Set-CurrentUserOff { foreach ($a in $global:Names.Keys) { [SpiHelper]::Values[[uint32]$a] = 0 } }
function Set-NewUsersOff { foreach ($n in $global:Names.Values) { $global:Reg["$Effects\$n"].DefaultValue = 0 } }
function Add-OldEntry {
    $global:Reg[$Entry] = @{ StubPath = "cmd.exe /c powershell.exe -File `"$($global:Script)`"" }
    $global:Files[$global:Script] = @('old')
}

function Test-Path {
    [CmdletBinding()] param($LiteralPath, $PathType)
    if ($LiteralPath -like 'Registry::*') { $null = Get-MarkName $LiteralPath; return $true }
    if ($PathType -eq 'Leaf') { return $global:Files.ContainsKey($LiteralPath) }
    return $global:Reg.ContainsKey($LiteralPath)
}
function Get-Item { [CmdletBinding()] param($LiteralPath) [PSCustomObject]@{ SubKeyCount = $global:SubKeys } }
function Get-ItemProperty {
    [CmdletBinding()] param($LiteralPath, $Name)
    if ($LiteralPath -like 'Registry::*') {
        if ($global:MarkReadFails) { throw 'access denied' }
        $mark = Get-MarkName $LiteralPath
        if ($global:Marks.ContainsKey($mark)) { return [PSCustomObject]@{ DefaultApplied = $global:Marks[$mark] } }
        return
    }
    $key = $global:Reg[$LiteralPath]
    if ($null -eq $key -or -not $key.ContainsKey($Name)) { Write-Error "no $Name at $LiteralPath"; return }
    [PSCustomObject]@{ $Name = $key[$Name] }
}
function Set-ItemProperty {
    [CmdletBinding()] param($LiteralPath, $Name, $Value, $Type, [switch]$Force)
    if ("$Type" -ne 'DWord') { throw "unexpected type $Type" }
    $global:Reg[$LiteralPath][$Name] = $Value
}
function Get-Content { [CmdletBinding()] param($LiteralPath, $Encoding) $global:Files[$LiteralPath] }
function Remove-Item {
    [CmdletBinding()] param($LiteralPath, [switch]$Force)
    [void]$global:Removed.Add($LiteralPath)
    $global:Reg.Remove($LiteralPath); $global:Files.Remove($LiteralPath)
}
function Register-FabriqActiveSetup {
    param($GUID, $Description, $ScriptName, $ScriptLines)
    if ($global:RegisterFails) { return $false }
    $path = "C:\ProgramData\fabriq\$ScriptName"
    $global:Files[$path] = @($ScriptLines)
    $global:Reg["HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\$GUID"] = @{ StubPath = "cmd.exe /c powershell.exe -File `"$path`"" }
    return $true
}
'@

    $script:Run = @'
function Invoke-Module { return @(& $ModuleScript) }
$out = @(Invoke-Module)
$first = $out[-1]
$setsFirst = [SpiHelper]::Sets.Count
$marksFirst = @($global:Marks.Keys | Sort-Object)
$mountedFirst = $global:Mounted
$regFirst = @($global:RegCalls)
$second = @(Invoke-Module)[-1]
$defaults = [ordered]@{}
foreach ($n in $global:Names.Values) { if ($global:Reg.ContainsKey("$Effects\$n")) { $defaults[$n] = $global:Reg["$Effects\$n"].DefaultValue } }
[PSCustomObject]@{
    OutputCount  = $out.Count
    Status       = $first.Status
    Message      = $first.Message
    Verified     = $first.Verified
    SecondStatus = $second.Status
    SecondVerified = $second.Verified
    Sets         = $setsFirst
    Marks        = $marksFirst
    Mounted      = $mountedFirst
    RegCalls     = $regFirst
    Confirms     = $global:Confirms
    Defaults     = [PSCustomObject]$defaults
    EntryExists  = $global:Reg.ContainsKey($Entry)
    ScriptLines  = @($global:Files[$global:Script])
    Removed      = @($global:Removed)
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Rows are "SpiAction,ValueMode,Value". Without rows: the eight effects OFF.
    $script:EightOff = '0x1043', '0x1025', '0x1005', '0x1017', '0x101B', '0x1003', '0x1015', '0x1007' | ForEach-Object { "$_,bool,0" }
    function Invoke-SpiConfig {
        param([string[]]$Rows = $script:EightOff, [scriptblock]$Setup = { })
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath $script:ModulePath -Destination $dir
        Set-Content -LiteralPath (Join-Path $dir 'spi_list.csv') -Encoding Ascii -Value (
            @('Enabled,SpiAction,ValueMode,Value,Description,Segment') + @($Rows | ForEach-Object { "1,$_,Row $_," -replace '(Row [^,]+),([^,]+),([^,]+),$', '$1 $2 $3,' }))
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screenPath = Join-Path $dir 'screen.txt'
        $p = Start-Process -FilePath powershell.exe -PassThru -WindowStyle Hidden `
            -RedirectStandardOutput $screenPath -RedirectStandardError (Join-Path $dir 'stderr.txt') `
            -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$harness`" -ModuleScript `"$(Join-Path $dir 'spi_config.ps1')`" -ResultPath `"$resultPath`""
        if (-not $p.WaitForExit(120000)) { $p.Kill(); throw 'The module did not come back within 120 seconds' }
        $screen = (Get-Content -LiteralPath $screenPath, (Join-Path $dir 'stderr.txt')) -join "`n"
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }
}

Describe 'spi_config test isolation' {
    It 'cannot reach the registry or the real SpiHelper' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
$found = @()
if (Microsoft.PowerShell.Management\Test-Path 'HKLM:\SOFTWARE') { $found += 'HKLM' }
if (Microsoft.PowerShell.Management\Test-Path 'HKCU:\Control Panel') { $found += 'HKCU' }
if (-not [SpiHelper]::IsStandIn) { $found += 'class' }
"found: $($found -join ',')"
'@)
        @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe) | Should -Be 'found: '
    }

    It 'the module keeps an existing SpiHelper instead of compiling its own' {
        [IO.File]::ReadAllText($script:ModulePath) | Should -Match "if \(-not \('SpiHelper' -as \[type\]\)\)"
    }
}

Describe 'spi_config: the eight visual effects' {

    It 'sets the current user and the Windows default for new users' {
        $r = Invoke-SpiConfig
        $r.OutputCount | Should -Be 1
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 8, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.Sets | Should -Be 8
        @($r.Defaults.PSObject.Properties).Count | Should -Be 8
        $r.Defaults.PSObject.Properties.Value | Should -Be (@(0) * 8)
        $r.EntryExists | Should -BeFalse
        $r.SecondStatus | Should -Be 'Skipped'
        $r.SecondVerified | Should -BeTrue
    }

    It 'maps every action to its own item' {
        $names = [ordered]@{ '0x1043' = 'ControlAnimations'; '0x1025' = 'DropShadow'; '0x1005' = 'ComboBoxAnimation'; '0x1017' = 'TooltipAnimation'
            '0x101B' = 'CursorShadow'; '0x1003' = 'MenuAnimation'; '0x1015' = 'SelectionFade'; '0x1007' = 'ListBoxSmoothScrolling' }
        $text = [IO.File]::ReadAllText($script:ModulePath)
        foreach ($a in $names.Keys) { $text | Should -Match "'$a' = '$($names[$a])'" }
    }

    It 'configures new users even when the current user already matches' {
        $r = Invoke-SpiConfig -Setup { Set-CurrentUserOff }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 8, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.Sets | Should -Be 0
        $r.Defaults.PSObject.Properties.Value | Should -Be (@(0) * 8)
    }

    It 'is skipped without a question when both already match' {
        $r = Invoke-SpiConfig -Setup { Set-CurrentUserOff; Set-NewUsersOff }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        $r.Confirms | Should -Be 0
    }

    It 'can switch an effect ON for new users' {
        $r = Invoke-SpiConfig '0x101B,bool,1' { [SpiHelper]::Values[[uint32]0x101B] = 0; $Reg["$Effects\CursorShadow"].DefaultValue = 0 }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Defaults.CursorShadow | Should -Be 1
    }

    It 'changes nothing when the operator answers No' {
        $r = Invoke-SpiConfig -Setup { $global:AnswerNo = $true }
        $r.Status | Should -Be 'Cancelled'
        $r.Sets | Should -Be 0
        $r.Defaults.PSObject.Properties.Value | Should -Be (@(1) * 8)
    }

    It 'fails the row instead of creating an item that Windows does not know' {
        $r = Invoke-SpiConfig -Setup { $Reg.Remove("$Effects\DropShadow") }
        $r.Status | Should -Be 'Partial'
        $r.Message | Should -Match 'Success: 7, Skip: 0, Fail: 1'
        $r.Verified | Should -Be $false
        $r.Defaults.PSObject.Properties.Name | Should -Not -Contain 'DropShadow'
    }
}

Describe 'spi_config: DefaultApplied in the Default profile (Sysprep with CopyProfile)' {

    It 'removes the marks and is skipped the next time' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 8, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.Marks | Should -BeNullOrEmpty
        $r.Mounted | Should -BeFalse
        $r.SecondStatus | Should -Be 'Skipped'
        $r.SecondVerified | Should -BeTrue
    }

    It 'is not skipped when only a mark is left' {
        $r = Invoke-SpiConfig -Setup { Set-CurrentUserOff; Set-NewUsersOff; $Marks['MenuAnimation'] = 1 }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 1, Skip: 7, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.Confirms | Should -Be 1
        $r.Marks | Should -BeNullOrEmpty
    }

    It 'keeps the marks of items that are not configured' {
        $r = Invoke-SpiConfig '0x1003,bool,0' { Set-AllMarks }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Marks.Count | Should -Be 7
        $r.Marks | Should -Not -Contain 'MenuAnimation'
    }

    It 'keeps the mark when the Windows default is not on target' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks; $Reg.Remove("$Effects\DropShadow") }
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -Be $false
        $r.Marks | Should -Be 'DropShadow'
    }

    It 'changes nothing when the operator answers No, and leaves no mount' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks; $global:AnswerNo = $true }
        $r.Status | Should -Be 'Cancelled'
        $r.Marks.Count | Should -Be 8
        $r.Mounted | Should -BeFalse
    }

    It 'does not mount the hive when no row needs it' {
        $r = Invoke-SpiConfig '0x0071,pvParam,7'
        $r.Verified | Should -BeTrue
        $r.RegCalls | Should -BeNullOrEmpty
    }

    It 'fails instead of skipping when <What>' -ForEach @(
        @{ What = 'the hive cannot be loaded'; Setup = { $global:LoadFails = $true } }
        @{ What = 'ntuser.dat is missing'; Setup = { $Files.Remove($HiveFile) } }
        @{ What = 'the marks cannot be read'; Setup = { $global:MarkReadFails = $true } }
        @{ What = 'the hive cannot be unloaded'; Setup = { $global:UnloadFailures = 1000 } }
    ) {
        $r = Invoke-SpiConfig -Setup ([scriptblock]::Create("Set-CurrentUserOff; Set-NewUsersOff; $Setup"))
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Success: 0, Skip: 0, Fail: 8'
        $r.Verified | Should -Be $false
    }

    It 'fails the rows whose mark cannot be removed and unmounts the hive' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks; $global:MarkRemoveFails = $true }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
        $r.Mounted | Should -BeFalse
    }

    It 'works when the caller stops on errors' {
        $r = Invoke-SpiConfig -Setup { $global:ErrorActionPreference = 'Stop'; $ErrorActionPreference = 'Stop'; Set-AllMarks; $global:UnloadFailures = 1 }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Marks | Should -BeNullOrEmpty
        $r.Mounted | Should -BeFalse
    }

    It 'retries the unload once' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks; $global:UnloadFailures = 1 }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Mounted | Should -BeFalse
    }

    It 'unloads its own mount of an interrupted run first' {
        $r = Invoke-SpiConfig -Setup { Set-AllMarks; $global:Mounted = $true }
        $r.RegCalls[0..2] | Should -Be @('query', 'unload', 'load')
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }

    It 'does not call it verified without admin rights, even when the Windows default matches' {
        $r = Invoke-SpiConfig -Setup { Set-CurrentUserOff; Set-NewUsersOff; $global:IsAdmin = $false }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -Be $false
        $r.Message | Should -Match 'new users NOT configured'
        $r.RegCalls | Should -BeNullOrEmpty
    }
}

Describe 'spi_config: Active Setup' {

    It 'removes the entry of an earlier version, which would override the defaults' {
        $r = Invoke-SpiConfig -Setup { Set-CurrentUserOff; Set-NewUsersOff; Add-OldEntry }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 1, Skip: 8, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.EntryExists | Should -BeFalse
        $r.Removed.Count | Should -Be 2
        $r.Removed[0] | Should -Be 'HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{fabriq-spi-config}'
        $r.Removed[1] | Should -Be 'C:\ProgramData\fabriq\apply_spi.ps1'
        $r.SecondStatus | Should -Be 'Skipped'
    }

    It 'does not touch an entry with subkeys' {
        $r = Invoke-SpiConfig -Setup { Add-OldEntry; $global:SubKeys = 1 }
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -Be $false
        $r.Removed | Should -BeNullOrEmpty
        $r.EntryExists | Should -BeTrue
    }

    It 'leaves the entry alone when there is no bool row' {
        $r = Invoke-SpiConfig '0x0071,pvParam,7' { Add-OldEntry }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.EntryExists | Should -BeTrue
        $r.Removed | Should -BeNullOrEmpty
    }

    It 'registers only the bool rows without a Windows default' {
        $r = Invoke-SpiConfig ($script:EightOff + '0x1001,bool,1' + '0x0071,pvParam,7') { Add-OldEntry }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Match 'Success: 10, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.EntryExists | Should -BeTrue
        $r.ScriptLines.Count | Should -Be 2
        $r.ScriptLines[1] | Should -Be '[S]::SystemParametersInfo(0x1001,0,[IntPtr]1,3)'
        $r.SecondStatus | Should -Be 'Skipped'
    }

    It 'fails the rows that depend on a failed registration' {
        $r = Invoke-SpiConfig ($script:EightOff + '0x1001,bool,1') { $global:RegisterFails = $true }
        $r.Status | Should -Be 'Partial'
        $r.Message | Should -Match 'Success: 8, Skip: 0, Fail: 1'
        $r.Verified | Should -Be $false
    }
}

Describe 'spi_config: results that must not look applied' {

    It 'reports a value that landed in the wrong parameter' {
        $r = Invoke-SpiConfig '0x006B,pvParam,250'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -Be $false
        $r.Screen | Should -Match 'VERIFY FAILED.*expected: 250, current user: 0'
    }

    It 'accepts the same value in the right parameter' {
        $r = Invoke-SpiConfig '0x006B,uiParam,250'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }

    It 'does not verify a value that cannot be read' {
        $r = Invoke-SpiConfig '0x2001,pvParam,0' { [void][SpiHelper]::Refuses.Add([uint32]0x2001) }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -Be $false
    }

    It 'fails a row with an unusable <What> and applies the others' -ForEach @(
        @{ What = 'ValueMode'; Row = '0x1025,flag,0' }
        @{ What = 'SpiAction'; Row = 'shadow,bool,0' }
        @{ What = 'Value'; Row = '0x1025,bool,off' }
        @{ What = 'negative uiParam'; Row = '0x006B,uiParam,-1' }
    ) {
        $r = Invoke-SpiConfig @($Row, '0x1043,bool,0')
        $r.Status | Should -Be 'Partial'
        $r.Message | Should -Match 'Success: 1, Skip: 0, Fail: 1'
        $r.Verified | Should -Be $false
        $r.Defaults.ControlAnimations | Should -Be 0
    }

    It 'says that new users are not configured without admin rights' {
        $r = Invoke-SpiConfig -Setup { $global:IsAdmin = $false }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -Be $false
        $r.Message | Should -Match 'new users NOT configured'
        $r.Defaults.PSObject.Properties.Value | Should -Be (@(1) * 8)
    }

    It 'does not verify when elevated as a different user' {
        $r = Invoke-SpiConfig -Setup { $global:OtherUser = $true }
        $r.Verified | Should -Be $false
        $r.SecondStatus | Should -Be 'Skipped'
        $r.SecondVerified | Should -Be $false
    }
}
