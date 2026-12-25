# ========================================
# Display DPI Scaling Configuration Script
# ========================================
# Modifies per-monitor DPI scaling via registry
# (HKCU + Default User Hive) based on CSV
# configuration (dpi_list.csv).
# Sign-out or restart required for changes.
# ========================================

# Check Administrator Privileges
if (-not (Test-AdminPrivilege)) {
    Show-Error "This script requires administrator privileges."
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}

# Resolve logged-on user's HKCU target
$hkcuInfo = Resolve-HkcuRoot

Write-Host ""
Show-Separator
Write-Host "Display DPI Scaling Configuration" -ForegroundColor Cyan
if ($hkcuInfo.Redirected) {
    Write-Host "  Target: $($hkcuInfo.Label)" -ForegroundColor Magenta
}
Show-Separator
Write-Host ""

# ========================================
# Constants
# ========================================
$script:PerMonitorBasePath = $hkcuInfo.PsDrivePath + '\Control Panel\Desktop\PerMonitorSettings'
$script:GraphicsConfigPath = 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers\Configuration'
$script:ScaleFactorsPath   = 'HKLM:\SYSTEM\CurrentControlSet\Control\GraphicsDrivers\ScaleFactors'
$HIVE_PATH = "$env:SystemDrive\Users\Default\ntuser.dat"
$HIVE_KEY = "HKEY_USERS\Hive"

# Supported scale values
$script:SupportedScales = @(100, 125, 150, 175, 200)

# Scale steps Windows knows. DpiValue is the number of steps from the
# recommended scale of the display.
$script:DpiSteps = @(100, 125, 150, 175, 200, 225, 250, 300, 350, 400, 450, 500)

# ========================================
# C# Display Query (read-only)
# ========================================
# Returns the raw facts about every active display path. Choosing the
# primary display, the registry key and the scale is done in PowerShell.
#
# The PerMonitorSettings key of a display is named "<monitor id>^<hash>".
# Windows returns the monitor id for a target through the undocumented
# device info type -7, so the key is looked up from the connected display
# and never guessed from the key names that are left in the registry.
#
# Class name differs from dpi_api_config's NativeDpiHelper
# to avoid type conflicts in the same session.
# ========================================
$displayQuerySource = @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

public class FabriqDpiDisplayQuery {

    public const int ERROR_SUCCESS = 0;
    public const int ERROR_INVALID_PARAMETER = 87;
    public const int ERROR_INSUFFICIENT_BUFFER = 122;
    public const uint QDC_ONLY_ACTIVE_PATHS = 0x00000002;
    public const uint MODE_INFO_TYPE_SOURCE = 1;

    // --- Structures (sizes must match wingdi.h, see StructLayout.tests.ps1) ---
    [StructLayout(LayoutKind.Sequential)]
    public struct LUID {
        public uint LowPart;
        public int HighPart;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_PATH_SOURCE_INFO {
        public LUID adapterId;
        public uint id;
        public uint modeInfoIdx;
        public uint statusFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_PATH_TARGET_INFO {
        public LUID adapterId;
        public uint id;
        public uint modeInfoIdx;
        public uint outputTechnology;
        public uint rotation;
        public uint scaling;
        public uint refreshRateNumerator;
        public uint refreshRateDenominator;
        public uint scanLineOrdering;
        public int targetAvailable;
        public uint statusFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_PATH_INFO {
        public DISPLAYCONFIG_PATH_SOURCE_INFO sourceInfo;
        public DISPLAYCONFIG_PATH_TARGET_INFO targetInfo;
        public uint flags;
    }

    // The union is declared as its source mode member plus padding.
    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_MODE_INFO {
        public uint infoType;
        public uint id;
        public LUID adapterId;
        public uint width;
        public uint height;
        public uint pixelFormat;
        public int positionX;
        public int positionY;
        [MarshalAs(UnmanagedType.ByValArray, SizeConst = 28)]
        public byte[] rest;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_DEVICE_INFO_HEADER {
        public int type;
        public uint size;
        public LUID adapterId;
        public uint id;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct DISPLAYCONFIG_SOURCE_DPI_SCALE_GET {
        public DISPLAYCONFIG_DEVICE_INFO_HEADER header;
        public int minScaleRel;
        public int curScaleRel;
        public int maxScaleRel;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct DISPLAYCONFIG_TARGET_DEVICE_NAME {
        public DISPLAYCONFIG_DEVICE_INFO_HEADER header;
        public uint flags;
        public uint outputTechnology;
        public ushort edidManufactureId;
        public ushort edidProductCodeId;
        public uint connectorInstance;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
        public string monitorFriendlyDeviceName;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)]
        public string monitorDevicePath;
    }

    // --- Results ---
    public class DisplayPath {
        public string SourceKey;     // same value = same desktop image (duplicated)
        public bool HasPosition;
        public int X;
        public int Y;
        public int NameStatus;       // Win32 code of the monitor id query
        public string MonitorId;
        public string FriendlyName;
        public int DpiStatus;        // Win32 code of the scale query
        public int MinRel;
        public int CurRel;
        public int MaxRel;
    }

    public class QueryResult {
        public int Status;
        public DisplayPath[] Paths;
    }

    // --- P/Invoke ---
    [DllImport("user32.dll")]
    private static extern int GetDisplayConfigBufferSizes(uint flags, out uint numPathArrayElements, out uint numModeInfoArrayElements);

    [DllImport("user32.dll")]
    private static extern int QueryDisplayConfig(uint flags, ref uint numPathArrayElements, [Out] DISPLAYCONFIG_PATH_INFO[] pathArray, ref uint numModeInfoArrayElements, [Out] DISPLAYCONFIG_MODE_INFO[] modeInfoArray, IntPtr currentTopologyId);

    [DllImport("user32.dll")]
    private static extern int DisplayConfigGetDeviceInfo(ref DISPLAYCONFIG_SOURCE_DPI_SCALE_GET requestPacket);

    [DllImport("user32.dll")]
    private static extern int DisplayConfigGetDeviceInfo(ref DISPLAYCONFIG_TARGET_DEVICE_NAME requestPacket);

    [DllImport("user32.dll")]
    private static extern int DisplayConfigGetDeviceInfo(IntPtr requestPacket);

    private const int MonitorIdOffset = 20;
    private const int MonitorIdChars = 260;
    private const int MonitorIdBuffer = 4096;

    private static int TryGetMonitorId(IntPtr buffer, int size, LUID adapterId, uint targetId, out string monitorId) {
        monitorId = null;
        Marshal.Copy(new byte[MonitorIdBuffer], 0, buffer, MonitorIdBuffer);
        Marshal.WriteInt32(buffer, 0, -7);
        Marshal.WriteInt32(buffer, 4, size);
        Marshal.WriteInt32(buffer, 8, unchecked((int)adapterId.LowPart));
        Marshal.WriteInt32(buffer, 12, adapterId.HighPart);
        Marshal.WriteInt32(buffer, 16, unchecked((int)targetId));
        int status = DisplayConfigGetDeviceInfo(buffer);
        if (status == ERROR_SUCCESS) {
            string text = Marshal.PtrToStringUni(new IntPtr(buffer.ToInt64() + MonitorIdOffset), MonitorIdChars);
            int end = text.IndexOf('\0');
            monitorId = (end >= 0) ? text.Substring(0, end) : text;
        }
        return status;
    }

    private static int GetMonitorId(LUID adapterId, uint targetId, out string monitorId) {
        IntPtr buffer = Marshal.AllocHGlobal(MonitorIdBuffer);
        try {
            // 944 is the size Windows 11 26H2 accepts. The size is not
            // documented, so other builds get the remaining candidates.
            int status = TryGetMonitorId(buffer, 944, adapterId, targetId, out monitorId);
            for (int size = 540; status == ERROR_INVALID_PARAMETER && size <= 2048; size += 4) {
                status = TryGetMonitorId(buffer, size, adapterId, targetId, out monitorId);
            }
            return status;
        }
        finally {
            Marshal.FreeHGlobal(buffer);
        }
    }

    public static QueryResult Query() {
        var result = new QueryResult();
        result.Paths = new DisplayPath[0];

        DISPLAYCONFIG_PATH_INFO[] paths = null;
        DISPLAYCONFIG_MODE_INFO[] modes = null;
        uint numPaths = 0;
        uint numModes = 0;

        // The configuration can change between the two calls
        for (int attempt = 0; attempt < 3; attempt++) {
            result.Status = GetDisplayConfigBufferSizes(QDC_ONLY_ACTIVE_PATHS, out numPaths, out numModes);
            if (result.Status != ERROR_SUCCESS) return result;
            paths = new DISPLAYCONFIG_PATH_INFO[numPaths];
            modes = new DISPLAYCONFIG_MODE_INFO[numModes];
            result.Status = QueryDisplayConfig(QDC_ONLY_ACTIVE_PATHS, ref numPaths, paths, ref numModes, modes, IntPtr.Zero);
            if (result.Status != ERROR_INSUFFICIENT_BUFFER) break;
        }
        if (result.Status != ERROR_SUCCESS) return result;

        var list = new List<DisplayPath>();
        for (uint i = 0; i < numPaths; i++) {
            var source = paths[i].sourceInfo;
            var target = paths[i].targetInfo;
            var item = new DisplayPath();
            item.SourceKey = source.adapterId.HighPart + ":" + source.adapterId.LowPart + ":" + source.id;

            if (source.modeInfoIdx < numModes && modes[source.modeInfoIdx].infoType == MODE_INFO_TYPE_SOURCE) {
                item.HasPosition = true;
                item.X = modes[source.modeInfoIdx].positionX;
                item.Y = modes[source.modeInfoIdx].positionY;
            }

            item.NameStatus = GetMonitorId(target.adapterId, target.id, out item.MonitorId);

            var name = new DISPLAYCONFIG_TARGET_DEVICE_NAME();
            name.header.type = 2; // DISPLAYCONFIG_DEVICE_INFO_GET_TARGET_NAME
            name.header.size = (uint)Marshal.SizeOf(typeof(DISPLAYCONFIG_TARGET_DEVICE_NAME));
            name.header.adapterId = target.adapterId;
            name.header.id = target.id;
            if (DisplayConfigGetDeviceInfo(ref name) == ERROR_SUCCESS) item.FriendlyName = name.monitorFriendlyDeviceName;

            var scale = new DISPLAYCONFIG_SOURCE_DPI_SCALE_GET();
            scale.header.type = -3; // GET_DPI_SCALE
            scale.header.size = (uint)Marshal.SizeOf(typeof(DISPLAYCONFIG_SOURCE_DPI_SCALE_GET));
            scale.header.adapterId = source.adapterId;
            scale.header.id = source.id;
            item.DpiStatus = DisplayConfigGetDeviceInfo(ref scale);
            item.MinRel = scale.minScaleRel;
            item.CurRel = scale.curScaleRel;
            item.MaxRel = scale.maxScaleRel;

            list.Add(item);
        }
        result.Paths = list.ToArray();
        return result;
    }
}
"@

if (-not ('FabriqDpiDisplayQuery' -as [type])) {
    try {
        Add-Type -TypeDefinition $displayQuerySource -Language CSharp -ErrorAction Stop
    }
    catch {
        Show-Error "Failed to compile FabriqDpiDisplayQuery: $($_.Exception.Message)"
        return (New-ModuleResult -Status "Error" -Message "C# compilation failed")
    }
}

# ========================================
# Helper Functions
# ========================================

# Nobody answers a prompt in these modes (same condition as Wait-KeyPress)
function Test-UnattendedRun {
    return [bool]($global:AutoPilotMode -or $global:AutoConfirmMode)
}

# Names of the registry keys that belong to one monitor id. The part before
# the last '^' must be the whole id: a key left by another display, or one
# that stands for a set of displays, does not match.
function Find-DisplayKeyNames {
    param([string]$MonitorId)
    $names = @{}
    foreach ($base in @($script:PerMonitorBasePath, $script:ScaleFactorsPath, $script:GraphicsConfigPath)) {
        if (-not (Test-Path $base)) { continue }
        foreach ($key in @(Get-ChildItem $base -ErrorAction SilentlyContinue)) {
            $name = [string]$key.PSChildName
            $pos = $name.LastIndexOf('^')
            if ($pos -gt 0 -and $name.Substring(0, $pos) -eq $MonitorId) { $names[$name] = $true }
        }
    }
    return @($names.Keys)
}

# Every connected display with its registry key and recommended scale.
# Problem is empty only when both are known; nothing is written otherwise.
function Get-ConnectedDisplays {
    $query = [FabriqDpiDisplayQuery]::Query()
    if ($query.Status -ne 0) {
        return [PSCustomObject]@{ Displays = @(); Problem = "the connected displays could not be read (code $($query.Status))" }
    }
    $paths = @($query.Paths)
    if ($paths.Count -eq 0) {
        return [PSCustomObject]@{ Displays = @(); Problem = "Windows reports no connected display" }
    }

    $displays = @()
    foreach ($p in $paths) {
        $sameImage = @($paths | Where-Object {
            $_.SourceKey -eq $p.SourceKey -or
            ($p.HasPosition -and $_.HasPosition -and $_.X -eq $p.X -and $_.Y -eq $p.Y)
        })
        $sameId = @($paths | Where-Object { $_.MonitorId -and $_.MonitorId -eq $p.MonitorId })

        $keyName = $null
        $recommended = $null
        $problem = ""
        if ($p.NameStatus -ne 0 -or [string]::IsNullOrWhiteSpace($p.MonitorId)) {
            $problem = "Windows did not return the display id (code $($p.NameStatus))"
        }
        elseif ($sameImage.Count -gt 1) {
            $problem = "the display is duplicated; extend the displays or connect only one"
        }
        elseif ($sameId.Count -gt 1) {
            $problem = "connected displays share the id '$($p.MonitorId)'"
        }
        else {
            $keys = @(Find-DisplayKeyNames -MonitorId $p.MonitorId)
            if ($keys.Count -eq 1) { $keyName = $keys[0] }
            elseif ($keys.Count -eq 0) { $problem = "no registry key found for '$($p.MonitorId)'" }
            else { $problem = "$($keys.Count) different registry keys found for '$($p.MonitorId)'" }
        }

        # The lowest scale is 100%, so minScaleRel is the distance from the
        # recommended scale down to 100%.
        if ($p.DpiStatus -eq 0 -and $p.MinRel -le 0 -and (-$p.MinRel) -lt $script:DpiSteps.Count) {
            $recommended = $script:DpiSteps[-$p.MinRel]
        }
        elseif (-not $problem) {
            $problem = "the recommended scale could not be read (code $($p.DpiStatus))"
        }

        $displays += [PSCustomObject]@{
            MonitorId    = [string]$p.MonitorId
            FriendlyName = [string]$p.FriendlyName
            IsPrimary    = [bool]($p.HasPosition -and $p.X -eq 0 -and $p.Y -eq 0)
            KeyName      = $keyName
            Recommended  = $recommended
            MinRel       = $p.MinRel
            MaxRel       = $p.MaxRel
            Problem      = $problem
        }
    }
    return [PSCustomObject]@{ Displays = $displays; Problem = "" }
}

# DpiValue (steps from the recommended scale) for a scale on one display.
function Get-DpiValueForScale {
    param(
        [int]$ScalePercent,
        $Display
    )
    $offset = [Array]::IndexOf($script:DpiSteps, $ScalePercent) - [Array]::IndexOf($script:DpiSteps, [int]$Display.Recommended)
    if ($offset -lt $Display.MinRel -or $offset -gt $Display.MaxRel) {
        $highest = Convert-DpiToPercent -DpiValue $Display.MaxRel -Recommended $Display.Recommended
        return [PSCustomObject]@{
            DpiValue = $null
            Problem  = "$ScalePercent% is not available at the current resolution (up to $highest%); set the resolution first"
        }
    }
    return [PSCustomObject]@{ DpiValue = $offset; Problem = "" }
}

# Scale percent for a stored DpiValue, or $null when it is outside the steps.
function Convert-DpiToPercent {
    param(
        [int]$DpiValue,
        [int]$Recommended
    )
    $recIdx = [Array]::IndexOf($script:DpiSteps, $Recommended)
    $idx = $recIdx + $DpiValue
    if ($recIdx -lt 0 -or $idx -lt 0 -or $idx -ge $script:DpiSteps.Count) { return $null }
    return $script:DpiSteps[$idx]
}

function Get-CurrentDpiValue {
    param([string]$KeyPath)
    try {
        $props = Get-ItemProperty $KeyPath -Name 'DpiValue' -ErrorAction Stop
        $raw = [long]$props.DpiValue
        # DpiValue is a signed offset stored as a DWORD; PS 5.1 reads 0xFFFFFFFF
        # back as the unsigned 4294967295, so reinterpret values above Int32.Max
        # as their signed equivalent (e.g. 4294967295 -> -1) instead of [int]-
        # casting (which overflows and used to return $null, breaking idempotency
        # and verification for negative DPI offsets).
        if ($raw -gt 2147483647) { return [int]($raw - 4294967296) }
        return [int]$raw
    }
    catch {
        return $null
    }
}

function Get-CurrentPercentText {
    param($Display)
    $val = Get-CurrentDpiValue -KeyPath (Join-Path $script:PerMonitorBasePath $Display.KeyName)
    if ($null -eq $val) { return "Not set" }
    $percent = Convert-DpiToPercent -DpiValue $val -Recommended $Display.Recommended
    if ($null -eq $percent) { return "Unknown($val)" }
    return "$percent%"
}

function Select-DisplayInteractive {
    param(
        [object[]]$Displays,
        [string]$Description
    )

    if (Test-UnattendedRun) { return $null }

    Write-Host ""
    Show-Separator
    Write-Host "Connected Displays" -ForegroundColor Cyan
    Show-Separator
    Write-Host ""

    $idx = 0
    foreach ($d in $Displays) {
        $idx++
        $primaryMark = if ($d.IsPrimary) { " (Primary)" } else { "" }
        Write-Host "[$idx] $($d.KeyName)$primaryMark" -ForegroundColor White
        if ($d.FriendlyName) { Write-Host "    Name: $($d.FriendlyName)" -ForegroundColor Gray }
        Write-Host "    Current: $(Get-CurrentPercentText -Display $d) | Recommended: $($d.Recommended)%" -ForegroundColor Gray
        Write-Host ""
    }

    if (-not [string]::IsNullOrEmpty($Description)) {
        Write-Host "Description: $Description" -ForegroundColor Cyan
    }
    Write-Host ""

    $selection = Read-Host "Select display number (or 0 to skip)"
    $selNum = 0
    if (-not [int]::TryParse($selection, [ref]$selNum)) {
        Show-Info "Invalid input, skipping"
        return $null
    }

    if ($selNum -le 0 -or $selNum -gt $Displays.Count) {
        Show-Info "Skipped"
        return $null
    }

    return $Displays[$selNum - 1]
}

function Select-ScaleInteractive {
    param($Display)

    if (Test-UnattendedRun) { return $null }

    Write-Host ""
    Write-Host "Available Scale Settings: $($Display.KeyName)" -ForegroundColor Cyan
    $idx = 0
    foreach ($s in $script:SupportedScales) {
        $idx++
        if ((Get-DpiValueForScale -ScalePercent $s -Display $Display).Problem) {
            Write-Host "  [$idx] ${s}% (Not available at the current resolution)" -ForegroundColor DarkGray
        }
        elseif ($s -eq $Display.Recommended) {
            Write-Host "  [$idx] ${s}% (Recommended)" -ForegroundColor Green
        }
        else {
            Write-Host "  [$idx] ${s}%" -ForegroundColor White
        }
    }
    Write-Host ""

    $selection = Read-Host "Select scale (or 0 to skip)"
    $selNum = 0
    if (-not [int]::TryParse($selection, [ref]$selNum)) {
        Show-Info "Invalid input, skipping"
        return $null
    }

    if ($selNum -le 0 -or $selNum -gt $script:SupportedScales.Count) {
        Show-Info "Skipped"
        return $null
    }

    return $script:SupportedScales[$selNum - 1]
}

# Checks the stored values against the CSV scale with a new display query, so
# that a wrong key or a wrong recommended scale is not confirmed by itself.
# Returns the reason when they do not agree, or an empty string.
function Get-ScaleMismatch {
    param(
        $Display,
        [int]$ScalePercent,
        [bool]$HiveLoaded
    )
    $now = @((Get-ConnectedDisplays).Displays | Where-Object { $_.KeyName -and $_.KeyName -eq $Display.KeyName })
    if ($now.Count -ne 1) { return "the display is no longer found" }
    if ($now[0].Problem) { return $now[0].Problem }
    if ($now[0].Recommended -ne $Display.Recommended) {
        return "the recommended scale changed from $($Display.Recommended)% to $($now[0].Recommended)%"
    }

    $keyPaths = @((Join-Path $script:PerMonitorBasePath $Display.KeyName))
    if ($HiveLoaded) { $keyPaths += "HKU:\Hive\Control Panel\Desktop\PerMonitorSettings\$($Display.KeyName)" }
    foreach ($path in $keyPaths) {
        $val = Get-CurrentDpiValue -KeyPath $path
        $percent = if ($null -eq $val) { $null } else { Convert-DpiToPercent -DpiValue $val -Recommended $now[0].Recommended }
        if ($percent -ne $ScalePercent) { return "DpiValue '$val' in $path is not $ScalePercent%" }
    }
    return ""
}

function Write-DpiValue {
    param(
        [string]$FullKeyName,
        [int]$DpiValue,
        [bool]$HiveLoaded
    )

    $hkcuChanged = $false
    $hiveChanged = $false
    $hasError = $false
    $verifyFail = $false

    # --- HKCU ---
    $hkcuPath = Join-Path $script:PerMonitorBasePath $FullKeyName
    $currentHkcu = Get-CurrentDpiValue -KeyPath $hkcuPath

    if ($null -ne $currentHkcu -and $currentHkcu -eq $DpiValue) {
        Write-Host "  [HKCU] Already configured (Skip)" -ForegroundColor Gray
    }
    else {
        try {
            if (-not (Test-Path $hkcuPath)) {
                $null = New-Item -Path $hkcuPath -Force
            }
            $existing = Get-ItemProperty $hkcuPath -Name 'DpiValue' -ErrorAction SilentlyContinue
            if ($existing) {
                Set-ItemProperty -Path $hkcuPath -Name 'DpiValue' -Value $DpiValue -Type DWord -Force -ErrorAction Stop
            }
            else {
                $null = New-ItemProperty -Path $hkcuPath -Name 'DpiValue' -Value $DpiValue -PropertyType DWord -Force -ErrorAction Stop
            }
            Write-Host "  [HKCU] Configured" -ForegroundColor Green
            $hkcuChanged = $true
            # Post-Apply Verification: re-read the value just written (compare as [int]; DpiValue is signed).
            $vHkcu = Get-CurrentDpiValue -KeyPath $hkcuPath
            if ($null -eq $vHkcu -or [int]$vHkcu -ne [int]$DpiValue) { Write-Host "  [HKCU] Verify FAILED (read $vHkcu, expected $DpiValue)" -ForegroundColor Red; $verifyFail = $true }
        }
        catch {
            Write-Host "  [HKCU] Error: $_"
            $hasError = $true
        }
    }

    # --- HIVE (Default User) ---
    if ($HiveLoaded) {
        $hivePath = "HKU:\Hive\Control Panel\Desktop\PerMonitorSettings\$FullKeyName"
        $currentHive = Get-CurrentDpiValue -KeyPath $hivePath

        if ($null -ne $currentHive -and $currentHive -eq $DpiValue) {
            Write-Host "  [HIVE] Already configured (Skip)" -ForegroundColor Gray
        }
        else {
            try {
                if (-not (Test-Path $hivePath)) {
                    $null = New-Item -Path $hivePath -Force
                }
                $existingHive = Get-ItemProperty $hivePath -Name 'DpiValue' -ErrorAction SilentlyContinue
                if ($existingHive) {
                    Set-ItemProperty -Path $hivePath -Name 'DpiValue' -Value $DpiValue -Type DWord -Force -ErrorAction Stop
                }
                else {
                    $null = New-ItemProperty -Path $hivePath -Name 'DpiValue' -Value $DpiValue -PropertyType DWord -Force -ErrorAction Stop
                }
                Write-Host "  [HIVE] Configured" -ForegroundColor Green
                $hiveChanged = $true
                $vHive = Get-CurrentDpiValue -KeyPath $hivePath
                if ($null -eq $vHive -or [int]$vHive -ne [int]$DpiValue) { Write-Host "  [HIVE] Verify FAILED (read $vHive, expected $DpiValue)" -ForegroundColor Red; $verifyFail = $true }
            }
            catch {
                Write-Host "  [HIVE] Error: $_"
                $hasError = $true
            }
        }
    }
    else {
        Write-Host "  [HIVE] Skipped (Hive not loaded)" -ForegroundColor Gray
    }

    return [PSCustomObject]@{
        HkcuChanged = $hkcuChanged
        HiveChanged = $hiveChanged
        HasError    = $hasError
        Verified    = (-not $verifyFail)
    }
}

# ========================================
# Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "dpi_list.csv"

$items = Import-ModuleCsv -Path $csvPath -FilterEnabled
if ($null -eq $items) { return (New-ModuleResult -Status "Error" -Message "Failed to load dpi_list.csv") }
if ($items.Count -eq 0) { return (New-ModuleResult -Status "Skipped" -Message "No enabled entries") }
Write-Host ""

# ========================================
# Validate CSV Data
# ========================================
$validItems = @()
foreach ($item in $items) {
    $sp = $item.ScalePercent.Trim()

    # ScalePercent empty = interactive selection (valid)
    if ([string]::IsNullOrWhiteSpace($sp)) {
        $validItems += $item
        continue
    }

    $spNum = 0
    if (-not [int]::TryParse($sp, [ref]$spNum)) {
        Show-Warning "Invalid ScalePercent for '$($item.Description)': '$sp' - skipping"
        continue
    }
    if ($spNum -notin $script:SupportedScales) {
        Show-Warning "Unsupported ScalePercent '$spNum' for '$($item.Description)' (valid: $($script:SupportedScales -join ',')) - skipping"
        continue
    }
    $validItems += $item
}

if ($validItems.Count -eq 0) {
    Show-Error "No valid entries after validation"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "No valid entries after validation")
}

# ========================================
# Resolve Display Targets
# ========================================
$connected = Get-ConnectedDisplays
$usableDisplays = @($connected.Displays | Where-Object { -not $_.Problem })
$unattended = Test-UnattendedRun

if ($connected.Problem) { Show-Warning "Display query: $($connected.Problem)" }
foreach ($d in $connected.Displays) {
    $primaryMark = if ($d.IsPrimary) { " (Primary)" } else { "" }
    if ($d.Problem) { Show-Warning "Display$primaryMark '$($d.MonitorId)': $($d.Problem)" }
    else { Show-Info "Display$primaryMark $($d.KeyName): recommended $($d.Recommended)%" }
}
Write-Host ""

# One target per display. State: Ready / Ask (operator selects during the
# apply phase) / Fail (Problem says why; nothing is written).
$targets = @()

foreach ($item in $validItems) {
    $hwId = $item.HardwareID.Trim()
    $sp = $item.ScalePercent.Trim()

    $rowDisplays = @()
    $problem = ""
    $askDisplay = $false

    if ([string]::IsNullOrWhiteSpace($hwId) -or $hwId -eq "AUTO") {
        if ($hwId -eq "AUTO") {
            $primary = @($connected.Displays | Where-Object { $_.IsPrimary })
            if ($primary.Count -eq 1 -and -not $primary[0].Problem) { $rowDisplays = $primary }
            elseif ($primary.Count -gt 0) { $problem = $primary[0].Problem }
            elseif ($connected.Problem) { $problem = $connected.Problem }
            else { $problem = "the primary display could not be determined" }
        }
        else {
            $problem = "HardwareID is blank and nobody can select a display in this run"
        }

        # Undecided: the operator selects, unless nobody is there to do it
        if ($rowDisplays.Count -eq 0 -and -not $unattended) {
            if ($usableDisplays.Count -gt 0) { $askDisplay = $true; $problem = "" }
            elseif ($connected.Problem) { $problem = $connected.Problem }
            else { $problem = "no connected display can be configured" }
        }
    }
    else {
        # Prefix match on connected displays only. Keys of displays that are
        # not connected stay untouched: their recommended scale is unknown.
        $matched = @($connected.Displays | Where-Object {
            $_.KeyName -like "$hwId*" -or
            (-not $_.KeyName -and $_.MonitorId -and ($_.MonitorId -like "$hwId*" -or $hwId -like "$($_.MonitorId)^*"))
        })
        $undecided = @($matched | Where-Object { $_.Problem })
        if ($undecided.Count -gt 0) { $problem = $undecided[0].Problem }
        elseif ($matched.Count -gt 0) { $rowDisplays = $matched }
        elseif ($connected.Problem) { $problem = $connected.Problem }
        else { $problem = "no connected display matches '$hwId'" }
    }

    $askScale = [string]::IsNullOrWhiteSpace($sp)
    if ($askScale -and $unattended -and -not $problem) {
        $problem = "ScalePercent is blank and nobody can select a scale in this run"
    }

    if ($problem -or $askDisplay) {
        $targets += [PSCustomObject]@{
            Item     = $item
            Display  = $null
            DpiValue = $null
            State    = if ($problem) { "Fail" } else { "Ask" }
            Problem  = $problem
        }
        continue
    }

    foreach ($d in $rowDisplays) {
        $plan = if ($askScale) { $null } else { Get-DpiValueForScale -ScalePercent ([int]$sp) -Display $d }
        $targets += [PSCustomObject]@{
            Item     = $item
            Display  = $d
            DpiValue = if ($plan) { $plan.DpiValue } else { $null }
            State    = if ($askScale) { "Ask" } elseif ($plan.Problem) { "Fail" } else { "Ready" }
            Problem  = if ($plan) { $plan.Problem } else { "" }
        }
    }
}

# ========================================
# List Settings with Idempotency Check
# ========================================
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Target DPI Scaling Settings" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

$index = 0
foreach ($target in $targets) {
    $index++
    $item = $target.Item
    $sp = $item.ScalePercent.Trim()
    $scaleStr = if ($sp) { "${sp}%" } else { "TBD (Interactive)" }
    $displayStr = if ($item.HardwareID.Trim()) { $item.HardwareID.Trim() } else { "(Interactive Selection)" }

    if ($target.State -eq "Fail") {
        $marker = "[ERROR]"
        $markerColor = "Red"
    }
    elseif ($target.State -eq "Ask") {
        $marker = "[Interactive]"
        $markerColor = "Yellow"
    }
    elseif ((Get-CurrentDpiValue -KeyPath (Join-Path $script:PerMonitorBasePath $target.Display.KeyName)) -eq $target.DpiValue) {
        $marker = "[Current]"
        $markerColor = "Gray"
    }
    else {
        $marker = "[Change]"
        $markerColor = "White"
    }

    Write-Host "[$index] $displayStr -> $scaleStr  $marker" -ForegroundColor $markerColor
    if ($target.Display) {
        Write-Host "    Matched: $($target.Display.KeyName)" -ForegroundColor Gray
        Write-Host "    Current: $(Get-CurrentPercentText -Display $target.Display) | $($item.Description)" -ForegroundColor Gray
    }
    else {
        Write-Host "    $($item.Description)" -ForegroundColor Gray
    }
    if ($target.State -eq "Fail") {
        Write-Host "    $($target.Problem)" -ForegroundColor Red
    }
    elseif ($target.State -eq "Ask") {
        Write-Host "    Display and/or scale will be selected during apply phase" -ForegroundColor Gray
    }
    Write-Host ""
}

Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

# Nothing can be applied: stop before the confirmation and the hive load
$failedTargets = @($targets | Where-Object { $_.State -eq "Fail" })
$problemSuffix = ""
if ($failedTargets.Count -gt 0) {
    $problemSuffix = "(" + (@($failedTargets | ForEach-Object { $_.Problem } | Select-Object -Unique) -join "; ") + ")"
}
if ($failedTargets.Count -eq $targets.Count) {
    foreach ($target in $failedTargets) { Show-Error "$($target.Item.Description): $($target.Problem)" }
    Write-Host ""
    return (New-BatchResult -Fail $failedTargets.Count -Title "Execution Results" -MessageSuffix $problemSuffix -Verified $false)
}

# ========================================
# Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Apply the above DPI scaling settings?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Load Default Profile Hive
# ========================================
$hiveLoaded = $false

if (Test-Path $HIVE_PATH) {
    Show-Info "Loading Default Profile Hive..."
    & reg load $HIVE_KEY $HIVE_PATH 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Show-Success "Hive loaded: $HIVE_KEY"
        $hiveLoaded = $true
        if (-not (Get-PSDrive -Name HKU -ErrorAction SilentlyContinue)) {
            $null = New-PSDrive -Name HKU -PSProvider Registry -Root HKEY_USERS
        }
    }
    else {
        Show-Error "Failed to load Hive"
        Show-Info "Configuring HKCU only"
    }
}
else {
    Show-Error "ntuser.dat not found: $HIVE_PATH"
    Show-Info "Configuring HKCU only"
}
Write-Host ""

# ========================================
# Apply Settings
# ========================================
Show-Info "Applying DPI scaling settings..."
Write-Host ""

$successCount = 0
$skipCount = 0
$failCount = 0
$verifyPass = 0
$verifyFail = 0
$anyWritten = $false

$index = 0
foreach ($target in $targets) {
    $index++
    $item = $target.Item
    $sp = $item.ScalePercent.Trim()
    $display = $target.Display
    $targetDpi = $target.DpiValue

    if ($target.State -eq "Fail") {
        Show-Error "[$index] $($item.Description): $($target.Problem)"
        $failCount++
        $verifyFail++
        Write-Host ""
        continue
    }

    if ($null -eq $display) {
        $display = Select-DisplayInteractive -Displays $usableDisplays -Description $item.Description
        if ($null -eq $display) {
            Show-Skip "No display selected"
            $skipCount++
            Write-Host ""
            continue
        }
    }

    if ($sp) {
        $scalePercent = [int]$sp
    }
    else {
        $scalePercent = Select-ScaleInteractive -Display $display
        if ($null -eq $scalePercent) {
            Show-Skip "No scale selected"
            $skipCount++
            Write-Host ""
            continue
        }
    }

    if ($target.State -eq "Ask") {
        $plan = Get-DpiValueForScale -ScalePercent $scalePercent -Display $display
        if ($plan.Problem) {
            Show-Error "[$index] $($display.KeyName): $($plan.Problem)"
            $failCount++
            $verifyFail++
            Write-Host ""
            continue
        }
        $targetDpi = $plan.DpiValue
    }

    Write-Host "[$index] $($display.KeyName) -> $scalePercent% (DpiValue: $targetDpi)" -ForegroundColor Cyan

    $result = Write-DpiValue -FullKeyName $display.KeyName -DpiValue $targetDpi -HiveLoaded $hiveLoaded
    if ($result.HkcuChanged -or $result.HiveChanged) { $anyWritten = $true }

    if ($result.HasError) {
        $failCount++
        $verifyFail++
        Write-Host ""
        continue
    }

    $mismatch = if (-not $result.Verified) { "the written value could not be read back" }
        else { Get-ScaleMismatch -Display $display -ScalePercent $scalePercent -HiveLoaded $hiveLoaded }
    if ($mismatch) {
        Show-Error "[$index] Verification failed: $mismatch"
        $failCount++
        $verifyFail++
    }
    else {
        $verifyPass++
        if ($result.HkcuChanged -or $result.HiveChanged) { $successCount++ } else { $skipCount++ }
    }

    Write-Host ""
}

# ========================================
# Unload Hive
# ========================================
if ($hiveLoaded) {
    Show-Info "Unloading Hive..."

    if (Get-PSDrive -Name HKU -ErrorAction SilentlyContinue) {
        Remove-PSDrive -Name HKU -Force
    }

    [gc]::Collect()
    Start-Sleep -Seconds 1

    & reg unload $HIVE_KEY 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Show-Success "Hive unloaded"
    }
    else {
        Show-Warning "Failed to unload Hive. Retrying..."
        Start-Sleep -Seconds 2
        [gc]::Collect()
        & reg unload $HIVE_KEY 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) {
            Show-Success "Hive unloaded (Retry success)"
        }
        else {
            Show-Error "Failed to unload Hive. Please unload manually."
        }
    }
    Write-Host ""
}

# ========================================
# Result Summary
# ========================================
if ($anyWritten) {
    Show-Warning "Sign-out or restart may be required for changes to take effect."
    Write-Host ""
}
$verified = if (($verifyPass + $verifyFail) -gt 0) { ($verifyFail -eq 0) } else { $null }
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount -Title "Execution Results" -MessageSuffix $problemSuffix -Verified $verified)
