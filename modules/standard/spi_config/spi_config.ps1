# ========================================
# SPI Configuration Script (SystemParametersInfo)
# ========================================
# Applies settings through the Windows SystemParametersInfo API,
# driven by CSV: visual effects (UserPreferencesMask bits), mouse
# speed, keyboard settings, etc.
#
# [NOTES]
# - Current user: applied through SPI, effective immediately. A plain
#   registry write would only be picked up at the next sign-in.
# - New users: at the first sign-in Windows applies the DefaultValue of
#   HKLM ... Explorer\VisualEffects\<item> to the new profile and thereby
#   overwrites what the Default profile holds. The visual effects are
#   therefore written there. Windows skips an item whose DefaultApplied
#   mark is already in the Default profile (Sysprep with CopyProfile puts
#   it there), so that mark is removed for the configured items.
#   Other bool rows have no such default and use
#   Active Setup. uiParam / pvParam rows apply to the current user only.
# - The new-user part requires admin privileges.
# ========================================

$ENABLE_STARTUP_BATCH = $false  # Set to $true to enable Startup batch deployment

Write-Host ""
Show-Separator
Write-Host "SPI Configuration (SystemParametersInfo)" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# ========================================
# C# Native Class Definition
# ========================================
# Implementation modeled on the P/Invoke pattern from dpi_api_config.
# Supports three ValueModes (bool, uiParam, pvParam).
# GET action codes are derived as (SET action - 1) per Win32 convention.
# ========================================
$spiSource = @"
using System;
using System.Runtime.InteropServices;

public class SpiHelper {

    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool SystemParametersInfo(
        uint uiAction, uint uiParam, IntPtr pvParam, uint fWinIni);

    // SPIF_UPDATEINIFILE | SPIF_SENDCHANGE
    private const uint SPIF = 0x0003;

    /// <summary>
    /// GET: Read current value via pvParam pointer.
    /// Works for all SPI types (bool returns 0/1, int returns value).
    /// GET action = SET action - 1 (standard SPI convention).
    /// Throws Win32Exception when the GET itself fails - returning the
    /// zero-initialized buffer instead made rows with target value 0
    /// look "already set" (false Skip) on machines where the GET is
    /// unsupported. The PowerShell side catches and treats it as
    /// "current value unknown" -> Apply.
    /// </summary>
    public static int GetValue(uint getAction) {
        IntPtr ptr = Marshal.AllocHGlobal(4);
        try {
            Marshal.WriteInt32(ptr, 0);
            if (!SystemParametersInfo(getAction, 0, ptr, 0)) {
                throw new System.ComponentModel.Win32Exception(
                    Marshal.GetLastWin32Error(),
                    "SystemParametersInfo GET failed (action=0x" + getAction.ToString("X") + ")");
            }
            return Marshal.ReadInt32(ptr);
        } finally {
            Marshal.FreeHGlobal(ptr);
        }
    }

    /// <summary>
    /// SET (bool / pvParam mode): value passed as pvParam IntPtr.
    /// For bool: 0=OFF, 1=ON. For pvParam: arbitrary integer.
    /// </summary>
    public static bool SetPvParam(uint action, int value) {
        return SystemParametersInfo(action, 0, (IntPtr)value, SPIF);
    }

    /// <summary>
    /// SET (uiParam mode): value passed as uiParam.
    /// Used by keyboard speed, keyboard delay, etc.
    /// </summary>
    public static bool SetUiParam(uint action, uint value) {
        return SystemParametersInfo(action, value, IntPtr.Zero, SPIF);
    }
}
"@

if (-not ('SpiHelper' -as [type])) {
    try {
        Add-Type -TypeDefinition $spiSource -Language CSharp -ErrorAction Stop
    }
    catch {
        Show-Error "Failed to compile SpiHelper: $($_.Exception.Message)"
        return (New-ModuleResult -Status "Error" -Message "C# compilation failed")
    }
}


# ========================================
# New-user targets
# ========================================
# SET action -> item name below HKLM ... Explorer\VisualEffects
$visualEffectNames = @{
    '0x1003' = 'MenuAnimation'
    '0x1005' = 'ComboBoxAnimation'
    '0x1007' = 'ListBoxSmoothScrolling'
    '0x1015' = 'SelectionFade'
    '0x1017' = 'TooltipAnimation'
    '0x101B' = 'CursorShadow'
    '0x1025' = 'DropShadow'
    '0x1043' = 'ControlAnimations'
}
$visualEffectsRoot = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects'

# Default profile, mounted only while it is read or written
$HIVE_PATH = "$env:SystemDrive\Users\Default\ntuser.dat"
$HIVE_KEY  = "HKEY_USERS\fabriq_spi_default"   # unique mount key
$hiveEffectsRoot = "Registry::$HIVE_KEY\Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects"

$activeSetupGuid   = '{fabriq-spi-config}'
$activeSetupKey    = "HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\$activeSetupGuid"
$activeSetupScript = 'C:\ProgramData\fabriq\apply_spi.ps1'


# ========================================
# Local helpers
# ========================================

# Turn a CSV row into a work item. Problem is set when the row cannot be used.
function ConvertTo-SpiItem {
    param($Row)

    $item = [PSCustomObject]@{
        Name       = $Row.Description
        ActionText = $Row.SpiAction
        Mode       = $Row.ValueMode
        SetAction  = [uint32]0
        Target     = 0
        EffectName = $null      # VisualEffects item (new users)
        EffectKey  = $null      # HKLM VisualEffects key (new users)
        Marked     = $null      # DefaultApplied in the Default profile; $null = unknown
        MarkRemoved = $false
        UsesActiveSetup = $false
        Problem    = $null
        Changed    = $false
        Failed     = $false
    }

    if ($item.Mode -notin @('bool', 'uiParam', 'pvParam')) {
        $item.Problem = "Unknown ValueMode: $($item.Mode)"
        return $item
    }
    try {
        $item.SetAction = [Convert]::ToUInt32($Row.SpiAction, 16)
        $item.Target    = [int]$Row.Value
        if ($item.Mode -eq 'uiParam') { $null = [uint32]$item.Target }
    }
    catch {
        $item.Problem = "Invalid SpiAction or Value: '$($Row.SpiAction)' / '$($Row.Value)'"
        return $item
    }

    if ($item.Mode -eq 'bool') {
        $item.Target = [int]($item.Target -ne 0)
        $effectName = $visualEffectNames['0x{0:X4}' -f $item.SetAction]
        if ($effectName) {
            $item.EffectName = $effectName
            $item.EffectKey  = "$visualEffectsRoot\$effectName"
        }
        else { $item.UsesActiveSetup = $true }
    }
    return $item
}

# Current value in this session, or $null when it cannot be read.
function Get-SpiCurrentValue {
    param($Item)
    try { return [SpiHelper]::GetValue($Item.SetAction - 1) }
    catch { return $null }
}

# Default that new users receive, or $null when there is none.
function Get-NewUserDefault {
    param($Item)
    return (Get-ItemProperty -LiteralPath $Item.EffectKey -Name 'DefaultValue' -ErrorAction SilentlyContinue).DefaultValue
}

function Test-CurrentUserMatch {
    param($Item)
    if ($Item.Problem) { return $false }
    $value = Get-SpiCurrentValue $Item
    return ($null -ne $value -and $value -eq $Item.Target)
}

function Test-WindowsDefaultMatch {
    param($Item)
    $value = Get-NewUserDefault $Item
    return ($null -ne $value -and $value -eq $Item.Target)
}

# Rows without a VisualEffects item are covered by the Active Setup check.
# An unknown mark ($null) is not a match.
function Test-NewUserDefaultMatch {
    param($Item)
    if (-not $Item.EffectKey) { return $true }
    return ((Test-WindowsDefaultMatch $Item) -and $Item.Marked -eq $false)
}

# Runs reg.exe and returns whether it succeeded. reg.exe writes to stderr when
# it fails, which would throw when the caller's preference is 'Stop'.
function Invoke-RegExe {
    param([string[]]$Arguments)
    $ErrorActionPreference = 'Continue'
    & reg $Arguments 2>&1 | Out-Null
    return ($LASTEXITCODE -eq 0)
}

function Dismount-DefaultHive {
    foreach ($delay in 1, 2) {
        # Release the registry handles of this process first
        [gc]::Collect()
        [gc]::WaitForPendingFinalizers()
        Start-Sleep -Seconds $delay
        if (Invoke-RegExe 'unload', $HIVE_KEY) { return $true }
    }
    return $false
}

# Needs the mounted hive. Throws when the item cannot be read.
function Test-DefaultProfileMark {
    param([string]$EffectName)
    $key = "$hiveEffectsRoot\$EffectName"
    if (-not (Test-Path -LiteralPath $key -ErrorAction Stop)) { return $false }
    $values = Get-ItemProperty -LiteralPath $key -ErrorAction Stop
    return ($null -ne $values -and $values.PSObject.Properties.Name -contains 'DefaultApplied')
}

# Mounts the Default profile, removes the marks of the given items, reads the
# marks of all items into Marked and unmounts it again. Returns $null when
# everything worked, otherwise the reason; Marked is then unknown.
function Update-DefaultProfileMark {
    param([object[]]$Items, [object[]]$RemoveFor = @())

    foreach ($item in $Items) { $item.Marked = $null }
    if (-not (Test-Path -LiteralPath $HIVE_PATH -PathType Leaf)) { return "not found: $HIVE_PATH" }

    # Left behind by an interrupted run of this module
    if ((Invoke-RegExe 'query', $HIVE_KEY) -and -not (Dismount-DefaultHive)) { return "an earlier mount cannot be unloaded: $HIVE_KEY" }

    if (-not (Invoke-RegExe 'load', $HIVE_KEY, $HIVE_PATH)) { return "cannot be loaded: $HIVE_PATH" }

    $reason   = $null
    $found    = @{}
    $unloaded = $false
    try {
        foreach ($item in $RemoveFor) {
            if (Test-DefaultProfileMark $item.EffectName) {
                Remove-ItemProperty -LiteralPath "$hiveEffectsRoot\$($item.EffectName)" -Name 'DefaultApplied' -Force -ErrorAction Stop
                $item.MarkRemoved = $true
            }
        }
        foreach ($item in $Items) { $found[$item.EffectName] = Test-DefaultProfileMark $item.EffectName }
    }
    catch   { $reason = $_.Exception.Message }
    finally { $unloaded = Dismount-DefaultHive }

    # A locked ntuser.dat breaks Sysprep and the creation of new profiles
    if (-not $unloaded) { return "cannot be unloaded: $HIVE_KEY" }
    if ($reason) { return $reason }

    foreach ($item in $Items) { $item.Marked = $found[$item.EffectName] }
    return $null
}

# What keeps new users from receiving the target, for display.
function Get-NewUserProblem {
    param($Item)
    if (-not (Test-WindowsDefaultMatch $Item)) { return (Format-SpiValue $Item (Get-NewUserDefault $Item)) }
    if ($Item.Marked) { return 'blocked by DefaultApplied in the Default profile' }
    return 'the Default profile could not be read'
}

# Script that applies the given items in another user's session.
function Get-SpiScriptLine {
    param([object[]]$Items)
    "Add-Type 'using System;using System.Runtime.InteropServices;public class S{[DllImport(""user32.dll"")]public static extern bool SystemParametersInfo(uint a,uint b,IntPtr c,uint d);}'"
    foreach ($i in $Items) {
        $action = '0x{0:X4}' -f $i.SetAction
        if ($i.Mode -eq 'uiParam') { "[S]::SystemParametersInfo($action,$($i.Target),[IntPtr]::Zero,3)" }
        else                       { "[S]::SystemParametersInfo($action,0,[IntPtr]$($i.Target),3)" }
    }
}

function Test-ActiveSetupEntry {
    return (Test-Path -LiteralPath $activeSetupKey)
}

function Test-ActiveSetupScript {
    return (Test-Path -LiteralPath $activeSetupScript -PathType Leaf)
}

# True when Active Setup is in the state the CSV asks for.
function Test-ActiveSetupMatch {
    if (-not $managesActiveSetup) { return $true }

    if ($activeSetupItems.Count -eq 0) {
        # Nothing to register: an entry of an earlier run would override the defaults
        if (Test-ActiveSetupEntry) { return $false }
        return ($ENABLE_STARTUP_BATCH -or -not (Test-ActiveSetupScript))
    }

    if (-not (Test-ActiveSetupEntry) -or -not (Test-ActiveSetupScript)) { return $false }
    $stub = (Get-ItemProperty -LiteralPath $activeSetupKey -Name 'StubPath' -ErrorAction SilentlyContinue).StubPath
    if ("$stub" -notlike "*$activeSetupScript*") { return $false }
    $expected = if ($ENABLE_STARTUP_BATCH) { $startupBatchLines } else { $activeSetupLines }
    $actual = @(Get-Content -LiteralPath $activeSetupScript -Encoding UTF8 -ErrorAction SilentlyContinue)
    return (($actual -join "`n") -eq ($expected -join "`n"))
}

# Removes only this module's own entry and script, never recursively.
function Remove-OwnActiveSetup {
    try {
        if (Test-ActiveSetupEntry) {
            # Without -Recurse, Remove-Item would stop at a prompt for subkeys
            if ((Get-Item -LiteralPath $activeSetupKey -ErrorAction Stop).SubKeyCount -gt 0) {
                Show-Error "Active Setup entry has unexpected subkeys, not removed: $activeSetupKey"
                return $false
            }
            Remove-Item -LiteralPath $activeSetupKey -Force -ErrorAction Stop
        }
        if (-not $ENABLE_STARTUP_BATCH -and (Test-ActiveSetupScript)) {
            Remove-Item -LiteralPath $activeSetupScript -Force -ErrorAction Stop
        }
        Show-Success "Removed the Active Setup entry of an earlier run: $activeSetupGuid"
        return $true
    }
    catch {
        Show-Error "Failed to remove the earlier Active Setup entry: $($_.Exception.Message)"
        return $false
    }
}

function Format-SpiValue {
    param($Item, $Value)
    if ($null -eq $Value) { return 'Unknown' }
    if ($Item.Mode -ne 'bool') { return "$Value" }
    if ($Value -eq 0) { return 'OFF' }
    return 'ON'
}


# ========================================
# Step 1: Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "spi_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "SpiAction", "ValueMode", "Value", "Description")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load spi_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}

$items = @($enabledItems | ForEach-Object { ConvertTo-SpiItem $_ })
$usableItems = @($items | Where-Object { -not $_.Problem })

# Without any bool row the Active Setup entry of an earlier run is left alone.
$activeSetupItems   = @($usableItems | Where-Object { $_.UsesActiveSetup })
$managesActiveSetup = @($usableItems | Where-Object { $_.Mode -eq 'bool' }).Count -gt 0
$activeSetupLines   = @(Get-SpiScriptLine $activeSetupItems)
$startupBatchLines  = @(Get-SpiScriptLine $usableItems)
$effectItems        = @($usableItems | Where-Object { $_.EffectKey })


# ========================================
# Step 2: Prerequisite check
# ========================================
# SPI itself needs no admin privileges. The new-user part does (HKLM and
# the Default profile, which cannot even be read without them).
$isAdmin = Test-AdminPrivilege

if ($effectItems.Count -gt 0 -and $isAdmin) {
    $markProblem = Update-DefaultProfileMark -Items $effectItems
    if ($markProblem) {
        Show-Warning "Default profile: $markProblem"
        Write-Host ""
    }
}

# SPI saves to the profile of the user this process runs as.
$otherUser = [bool](Resolve-HkcuRoot).Redirected
if ($otherUser) {
    Show-Warning "Elevated as a different user: the signed-in user may lose these settings at the next sign-in"
    Write-Host ""
}


# ========================================
# Step 3: Dry-run summary before execution
# ========================================
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "SPI Settings" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

$hasChanges = $ENABLE_STARTUP_BATCH

foreach ($item in $items) {
    if ($item.Problem) {
        Write-Host "  [INVALID] $($item.Name)" -ForegroundColor Red
        Write-Host "    $($item.Problem)" -ForegroundColor DarkGray
        Write-Host ""
        $hasChanges = $true
        continue
    }

    if ((Test-CurrentUserMatch $item) -and (Test-NewUserDefaultMatch $item)) {
        $marker = "[SKIP]"
        $markerColor = "Gray"
    }
    else {
        $marker = "[APPLY]"
        $markerColor = "Yellow"
        $hasChanges = $true
    }

    $targetDisplay = Format-SpiValue $item $item.Target
    Write-Host "  $marker $($item.Name)" -ForegroundColor $markerColor
    Write-Host "    Action: $($item.ActionText) ($($item.Mode))  Current: $(Format-SpiValue $item (Get-SpiCurrentValue $item)) -> Target: $targetDisplay" -ForegroundColor DarkGray
    if ($item.EffectKey) {
        Write-Host "    New users: $(Format-SpiValue $item (Get-NewUserDefault $item)) -> $targetDisplay (Windows default)" -ForegroundColor DarkGray
        if ($item.Marked) {
            Write-Host "    New users: DefaultApplied in the Default profile blocks this default -> remove" -ForegroundColor DarkGray
        }
        elseif ($null -eq $item.Marked) {
            Write-Host "    New users: the Default profile could not be read" -ForegroundColor DarkGray
        }
    }
    elseif ($item.UsesActiveSetup) {
        Write-Host "    New users: $targetDisplay (Active Setup)" -ForegroundColor DarkGray
    }
    Write-Host ""
}

if (-not (Test-ActiveSetupMatch)) {
    $hasChanges = $true
    $activeSetupPlan = if ($activeSetupItems.Count -gt 0) { "register" } else { "remove the entry of an earlier run" }
    Write-Host "  [APPLY] Active Setup: $activeSetupPlan" -ForegroundColor Yellow
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

if (-not $hasChanges) {
    Show-Skip "All SPI settings already match target values"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "All SPI settings already match" -Verified (-not $otherUser))
}


# ========================================
# Step 4: User confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Apply the above SPI settings?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Apply to the current user
# ========================================
foreach ($item in $items) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Processing: $($item.Name)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    if ($item.Problem) {
        Show-Error $item.Problem
        $item.Failed = $true
        Write-Host ""
        continue
    }

    $targetDisplay = Format-SpiValue $item $item.Target

    # ----------------------------------------
    # Idempotency check (Skip path)
    # ----------------------------------------
    if (Test-CurrentUserMatch $item) {
        Show-Skip "Already set ($targetDisplay)"
        Write-Host ""
        continue
    }

    # ----------------------------------------
    # Main work
    # ----------------------------------------
    try {
        $applied = if ($item.Mode -eq 'uiParam') { [SpiHelper]::SetUiParam($item.SetAction, [uint32]$item.Target) }
            else { [SpiHelper]::SetPvParam($item.SetAction, $item.Target) }

        if ($applied) {
            Show-Success "Set to $targetDisplay"
            $item.Changed = $true
        }
        else {
            Show-Error "SystemParametersInfo returned false (Action: $($item.ActionText))"
            $item.Failed = $true
        }
    }
    catch {
        Show-Error "Failed: $($item.Name) : $_"
        $item.Failed = $true
    }

    Write-Host ""
}


# ========================================
# Step 5.2: Defaults for new users
# ========================================
Write-Host ""
Show-Separator
Write-Host "Settings for New Users" -ForegroundColor Cyan
Show-Separator
Write-Host ""

$ownEntryRemoved = $false
$removeFailed    = $false
$messageSuffix   = ""

$newUserPending = $ENABLE_STARTUP_BATCH -or -not (Test-ActiveSetupMatch) -or
    @($usableItems | Where-Object { -not (Test-NewUserDefaultMatch $_) }).Count -gt 0

if (-not $newUserPending) {
    Show-Skip "Settings for new users already match"
    Write-Host ""
}
elseif (-not $isAdmin) {
    Show-Warning "Admin privileges required for new users - applied to the current user only"
    $messageSuffix = "(new users NOT configured - admin required)"
    Write-Host ""
}
else {
    foreach ($item in $effectItems) {
        if (Test-WindowsDefaultMatch $item) { continue }

        # A missing key means that this Windows does not know the item:
        # creating it would look applied without having any effect.
        if (-not (Test-Path -LiteralPath $item.EffectKey)) {
            Show-Error "New users: $($item.Name) - not available on this Windows: $($item.EffectKey)"
            $item.Failed = $true
            continue
        }
        try {
            Set-ItemProperty -LiteralPath $item.EffectKey -Name 'DefaultValue' -Value $item.Target -Type DWord -Force -ErrorAction Stop
            Show-Success "New users: $($item.Name) - $(Format-SpiValue $item $item.Target)"
            $item.Changed = $true
        }
        catch {
            Show-Error "New users: $($item.Name) - $($_.Exception.Message)"
            $item.Failed = $true
        }
    }

    # ----------------------------------------
    # Default profile: marks that keep Windows from applying the default
    # ----------------------------------------
    # Only where the default is on target: without the mark, new users get
    # whatever the default is. The marks of all other items are kept.
    $markItems = @($effectItems | Where-Object { (Test-WindowsDefaultMatch $_) -and $_.Marked -ne $false })
    if ($markItems.Count -gt 0) {
        $markProblem = Update-DefaultProfileMark -Items $effectItems -RemoveFor $markItems
        if ($markProblem) {
            Show-Error "Default profile: $markProblem"
            foreach ($item in $markItems) { $item.Failed = $true }
        }
        else {
            foreach ($item in @($markItems | Where-Object { $_.MarkRemoved })) {
                Show-Success "New users: $($item.Name) - DefaultApplied removed from the Default profile"
                $item.Changed = $true
            }
        }
    }

    # ----------------------------------------
    # Active Setup: bool rows without a Windows default
    # ----------------------------------------
    if (-not (Test-ActiveSetupMatch)) {
        if ($activeSetupItems.Count -gt 0) {
            $registered = Register-FabriqActiveSetup `
                -GUID $activeSetupGuid `
                -Description "Fabriq SPI Configuration" `
                -ScriptName (Split-Path $activeSetupScript -Leaf) `
                -ScriptLines $activeSetupLines

            foreach ($item in $activeSetupItems) {
                if ($registered) { $item.Changed = $true } else { $item.Failed = $true }
            }
        }
        elseif (Remove-OwnActiveSetup) { $ownEntryRemoved = $true }
        else                           { $removeFailed = $true }
    }
    Write-Host ""
}


# ========================================
# Startup Batch Deployment (for new users)
# ========================================
# Deploy a Startup-triggered batch that applies all rows after
# Explorer has fully started, then restarts Explorer.
# ========================================
$startupBatchFailed = $false

if ($ENABLE_STARTUP_BATCH -and $isAdmin) {
    Write-Host ""
    Show-Separator
    Write-Host "Startup Batch Deployment (for new users)" -ForegroundColor Cyan
    Show-Separator
    Write-Host ""

    if ($usableItems.Count -eq 0) {
        Show-Skip "No items to deploy for Startup Batch"
    }
    else {
        try {
            $scriptDir = Split-Path $activeSetupScript -Parent
            if (-not (Test-Path -LiteralPath $scriptDir)) {
                New-Item -Path $scriptDir -ItemType Directory -Force -ErrorAction Stop | Out-Null
            }
            $startupBatchLines | Set-Content -LiteralPath $activeSetupScript -Force -Encoding UTF8 -ErrorAction Stop
            Show-Success "Script deployed: $activeSetupScript"

            # Deploy launcher and Startup trigger
            $launcherResult = Deploy-FabriqUserSetupLauncher
            $triggerResult  = Deploy-FabriqStartupTrigger
            $startupBatchFailed = (-not $launcherResult -or -not $triggerResult)
        }
        catch {
            Show-Error "Startup Batch script failed: $($_.Exception.Message)"
            $startupBatchFailed = $true
        }
        if ($startupBatchFailed) {
            Show-Warning "Startup Batch deployment incomplete"
        }
    }
    Write-Host ""
}


# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
# Read everything back. This also catches a wrong ValueMode: Windows then
# reports success but stores another value.
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Verification" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White

$verifyFail = 0

if ($effectItems.Count -gt 0 -and $isAdmin) {
    $markProblem = Update-DefaultProfileMark -Items $effectItems
    if ($markProblem) {
        Show-Error "Default profile: $markProblem"
        foreach ($item in $effectItems) { $item.Failed = $true }
    }
}

foreach ($item in $items) {
    $problems = @()
    if (-not (Test-CurrentUserMatch $item)) {
        $actual = if ($item.Problem) { 'not applied' } else { Format-SpiValue $item (Get-SpiCurrentValue $item) }
        $problems += "current user: $actual"
    }
    if (-not (Test-NewUserDefaultMatch $item)) {
        $problems += "new users: $(Get-NewUserProblem $item)"
    }

    if ($problems.Count -eq 0) {
        Write-Host "  [VERIFIED] $($item.Name)" -ForegroundColor Green
    }
    else {
        Write-Host "  [VERIFY FAILED] $($item.Name) (expected: $(Format-SpiValue $item $item.Target), $($problems -join ', '))" -ForegroundColor Red
        $verifyFail++
    }
}

if (-not (Test-ActiveSetupMatch)) {
    Write-Host "  [VERIFY FAILED] Active Setup is not in the expected state" -ForegroundColor Red
    $verifyFail++
}
if ($startupBatchFailed) { $verifyFail++ }
if ($otherUser) {
    Write-Host "  [VERIFY FAILED] Not confirmed for the signed-in user (elevated as a different user)" -ForegroundColor Red
    $verifyFail++
}
Write-Host ""

$verified = ($verifyFail -eq 0)


# ========================================
# Step 6: Results
# ========================================
# One count per CSV row: Fail if any part failed, Success if any part changed.
$failCount    = @($items | Where-Object { $_.Failed }).Count
$successCount = @($items | Where-Object { -not $_.Failed -and $_.Changed }).Count
$skipCount    = $items.Count - $failCount - $successCount

# The cleanup belongs to no row
if ($ownEntryRemoved) { $successCount++ }
if ($removeFailed)    { $failCount++ }

return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "SPI Configuration Results" -MessageSuffix $messageSuffix -Verified $verified)
