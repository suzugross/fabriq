# ========================================
# Pester v5 tests: the C# in dpi_config and dpi_api_config matches wingdi.h
# ========================================
# Target   : modules/extended/dpi_config/dpi_config.ps1
#            modules/standard/dpi_api_config/dpi_api_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: the C# is compiled in a child powershell.exe. Only sizes, offsets
# and MovePrimaryFirst (which works on its arguments) are used; no function
# that talks to Windows is called, so no display is needed.
# ========================================

BeforeDiscovery {
    $script:Classes = @(
        @{ Class = 'FabriqDpiDisplayQuery'; Variable = 'displayQuerySource'; Module = 'modules\extended\dpi_config\dpi_config.ps1' }
        @{ Class = 'NativeDpiHelper'; Variable = 'dpiSource'; Module = 'modules\standard\dpi_api_config\dpi_api_config.ps1' }
    )
}

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    function Get-ModuleCSharp {
        param([string]$Module, [string]$Variable)
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $Module), [ref]$null, [ref]$null)
        $assignment = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq "`$$Variable"
        }.GetNewClosure(), $true)
        if (-not $assignment) { throw "`$$Variable not found in $Module" }
        return $assignment.Right.Expression.Value
    }

    # Compiles the C# of a module and returns what $Script writes as JSON.
    function Invoke-WithClass {
        param([string]$Source, [string]$Script)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Set-Content -LiteralPath (Join-Path $dir 'source.cs') -Value $Source -Encoding UTF8
        Set-Content -LiteralPath (Join-Path $dir 'run.ps1') -Encoding Ascii -Value @(
            '$ErrorActionPreference = "Stop"'
            'Add-Type -TypeDefinition (Get-Content -LiteralPath "$PSScriptRoot\source.cs" -Raw) -Language CSharp'
            $Script)
        $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $dir 'run.ps1') 2>&1 | Out-String
        if ($LASTEXITCODE -ne 0) { throw $out }
        return ($out | ConvertFrom-Json)
    }
}

Describe 'Layout of the display structures in <Class>' -ForEach $script:Classes {

    BeforeAll {
        $script:Layout = Invoke-WithClass (Get-ModuleCSharp $Module $Variable) (@'
$m = [System.Runtime.InteropServices.Marshal]
function Size($n) { $m::SizeOf([type]"CLASS+$n") }
function Offset($n, $f) { [int]$m::OffsetOf([type]"CLASS+$n", $f) }
[PSCustomObject]@{
    Path         = Size 'DISPLAYCONFIG_PATH_INFO'
    PathTarget   = Offset 'DISPLAYCONFIG_PATH_INFO' 'targetInfo'
    PathFlags    = Offset 'DISPLAYCONFIG_PATH_INFO' 'flags'
    TargetFlags  = Offset 'DISPLAYCONFIG_PATH_TARGET_INFO' 'statusFlags'
    Mode         = Size 'DISPLAYCONFIG_MODE_INFO'
    ModeX        = Offset 'DISPLAYCONFIG_MODE_INFO' 'positionX'
    ModeY        = Offset 'DISPLAYCONFIG_MODE_INFO' 'positionY'
    ScaleGet     = Size 'DISPLAYCONFIG_SOURCE_DPI_SCALE_GET'
    TargetName   = if ('CLASS+DISPLAYCONFIG_TARGET_DEVICE_NAME' -as [type]) { Size 'DISPLAYCONFIG_TARGET_DEVICE_NAME' }
} | ConvertTo-Json
'@ -replace 'CLASS', $Class)
    }

    It 'has a path of 72 bytes' {
        $script:Layout.Path | Should -Be 72
        $script:Layout.PathTarget | Should -Be 20
        $script:Layout.TargetFlags | Should -Be 44
        $script:Layout.PathFlags | Should -Be 68
    }

    It 'has a mode of 64 bytes with the position of a source at 28' {
        $script:Layout.Mode | Should -Be 64
        $script:Layout.ModeX | Should -Be 28
        $script:Layout.ModeY | Should -Be 32
    }

    It 'has the packet sizes Windows expects' {
        $script:Layout.ScaleGet | Should -Be 32
        if ($Class -eq 'FabriqDpiDisplayQuery') { $script:Layout.TargetName | Should -Be 420 }
    }
}

Describe 'dpi_api_config: MonitorIndex 0 is the primary display' {

    BeforeAll {
        # Paths are given as "x,y" (or "?" for no position); the result lists
        # the original numbers in their new order.
        $script:Order = Invoke-WithClass ((Get-ModuleCSharp 'modules\standard\dpi_api_config\dpi_api_config.ps1' 'dpiSource') + @'

public static class OrderProbe {
    public static string Run(string[] positions) {
        var paths = new NativeDpiHelper.DISPLAYCONFIG_PATH_INFO[positions.Length];
        var modes = new NativeDpiHelper.DISPLAYCONFIG_MODE_INFO[positions.Length * 2];
        for (int i = 0; i < positions.Length; i++) {
            paths[i].sourceInfo.id = (uint)i;
            modes[i * 2].infoType = 2;
            paths[i].sourceInfo.modeInfoIdx = 0xffffffff;
            if (positions[i] == "?") continue;
            paths[i].sourceInfo.modeInfoIdx = (uint)(i * 2 + 1);
            modes[i * 2 + 1].infoType = 1;
            modes[i * 2 + 1].positionX = int.Parse(positions[i].Split(',')[0]);
            modes[i * 2 + 1].positionY = int.Parse(positions[i].Split(',')[1]);
        }
        bool ok = NativeDpiHelper.MovePrimaryFirst(paths, (uint)paths.Length, modes);
        var ids = new string[paths.Length];
        for (int i = 0; i < ids.Length; i++) ids[i] = paths[i].sourceInfo.id.ToString();
        return ok + ":" + string.Join(",", ids);
    }
}
'@) @'
[PSCustomObject]@{
    First   = [OrderProbe]::Run(@('0,0', '1920,0', '3840,0'))
    Third   = [OrderProbe]::Run(@('-1920,0', '0,1080', '0,0', '1920,0'))
    Single  = [OrderProbe]::Run(@('?'))
    Unknown = [OrderProbe]::Run(@('?', '1920,0'))
} | ConvertTo-Json
'@
    }

    It 'keeps the order when the primary display is first' {
        $script:Order.First | Should -Be 'True:0,1,2'
    }

    It 'moves the primary display to the front and keeps the others in order' {
        $script:Order.Third | Should -Be 'True:2,0,1,3'
    }

    It 'accepts a single display without a position' {
        $script:Order.Single | Should -Be 'True:0'
    }

    It 'refuses several displays without a known primary one' {
        $script:Order.Unknown | Should -Be 'False:0,1'
    }
}

Describe 'Names of the PerMonitorSettings keys' {

    # Key names seen on real PCs: "<monitor id>^<MD5 of the monitor id>". The
    # module relies on the part before '^' only; this records the rule.
    It 'ends <Id> with <Hash>' -TestCases @(
        @{ Id = 'NOEDID_15AD_0405_00000000_000F0000_0'; Hash = '20ED182961F2CFDB3A2D28C95A99744F' }
        @{ Id = 'MSBDD_NOEDID_15AD_0405_00000000_000F0000_0'; Hash = 'C13AE38966E73205F75BFACA84EB83A5' }
        @{ Id = 'MSNILNOEDID_1414_008D_FFFFFFFF_FFFFFFFF_0'; Hash = '030B4FCE00727AC1593E5B6FD18648D6' }
        @{ Id = 'LEN41410_00_07E3_24'; Hash = 'A8DD7E34' }
    ) {
        $md5 = [System.Security.Cryptography.MD5]::Create()
        try { $actual = [BitConverter]::ToString($md5.ComputeHash([Text.Encoding]::ASCII.GetBytes($Id))) -replace '-' }
        finally { $md5.Dispose() }
        $actual.StartsWith($Hash) | Should -BeTrue
    }
}
