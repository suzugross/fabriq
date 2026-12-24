# ========================================
# Registry Configuration (HKCU + Default Profile)
# ========================================

$HIVE_PATH = "$env:SystemDrive\Users\Default\ntuser.dat"
$HIVE_KEY = "HKEY_USERS\Hive"
$ENABLE_ACTIVE_SETUP = $false  # Set to $true to enable Active Setup registration
$ENABLE_STARTUP_BATCH = $false # Set to $true to enable Startup batch deployment
$FORCE_OVERWRITE = $true       # Set to $false to enable idempotency checks and skip already-configured settings

# Resolve logged-on user's HKCU target
$hkcuInfo = Resolve-HkcuRoot
$hkcuRoot = $hkcuInfo.PsDrivePath
$hkcuLabel = $hkcuInfo.Label
$loggedOnUserRedirected = $hkcuInfo.Redirected

Write-Host ""
Show-Separator
Write-Host "Registry Config (HKCU + Default Profile)" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# Find CSV files
$csvFiles = @(Get-ModuleDataFiles -Directory $PSScriptRoot -Filter "reg_hkcu_list*.csv")

if ($csvFiles.Count -eq 0) {
    Show-Error "No files matching reg_hkcu_list*.csv found"
    return (New-ModuleResult -Status "Error" -Message "No files matching reg_hkcu_list*.csv found")
}

# Load CSV
$allItems = @()
$loadedFileCount = 0

foreach ($csvFile in $csvFiles) {
    $items = Import-ModuleCsv -Path $csvFile.FullName
    if ($null -ne $items) {
        $allItems += $items
        Show-Info "Loaded $($csvFile.Name) ($($items.Count) items)"
        $loadedFileCount++
    }
}

if ($loadedFileCount -eq 0) {
    Show-Error "Failed to load any CSV files"
    return (New-ModuleResult -Status "Error" -Message "Failed to load any CSV files")
}

$regItems = @($allItems | Where-Object { $_.'Enabled' -eq '1' })
$skippedCount = $allItems.Count - $regItems.Count

Write-Host ""
$skipMsg = if ($skippedCount -gt 0) { " ($skippedCount skipped)" } else { "" }
Show-Info "Total: $($regItems.Count) enabled$skipMsg"
Write-Host ""

if ($regItems.Count -eq 0) {
    Show-Info "No valid registry settings found"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No valid registry settings found")
}

# ========================================
# Registry Numeric Conversion Helpers
# ========================================
# DWORD is unsigned 32-bit on the wire, but .NET stores it as Int32 -
# values 0x80000000-0xFFFFFFFF must be written as the bit-equal negative
# Int32 (a plain [int] cast of '4294967295' simply throws).
# Get-ItemProperty returns those values as a positive UInt32 (smaller ones
# as Int32), while RegistryKey.GetValue returns the negative Int32, so
# comparisons must pass the value read back through the same conversion.
# QWORD behaves the same way with Int64 / UInt64.
# Accepts decimal, 0x-prefixed hex, and signed literals from CSV.
function ConvertTo-RegistryDWordValue {
    param([Parameter(Mandatory)][string]$Value)
    $v = $Value.Trim()
    if ($v -match '^-') { return [int]$v }
    $u = if ($v -match '^0[xX]') { [Convert]::ToUInt32($v.Substring(2), 16) } else { [uint32]$v }
    return [BitConverter]::ToInt32([BitConverter]::GetBytes($u), 0)
}

function ConvertTo-RegistryQWordValue {
    param([Parameter(Mandatory)][string]$Value)
    $v = $Value.Trim()
    if ($v -match '^-') { return [long]$v }
    $u = if ($v -match '^0[xX]') { [Convert]::ToUInt64($v.Substring(2), 16) } else { [uint64]$v }
    return [BitConverter]::ToInt64([BitConverter]::GetBytes($u), 0)
}

# ========================================
# Idempotency Helper
# ========================================
function Test-RegistryValueMatch {
    param(
        [string]$Path,
        [string]$Name,
        [string]$ExpectedValue,
        [string]$Type
    )

    try {
        if (-not (Test-Path $Path)) { return $false }

        $prop = Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue
        if ($null -eq $prop) { return $false }

        $currentValue = $prop.$Name

        # .ToString(), not a [string] cast: the cast would turn the one-byte
        # REG_BINARY 01 into '1' and report it as equal to the DWORD 1.
        switch ($Type) {
            'DWord'  { return ((ConvertTo-RegistryDWordValue $currentValue.ToString()) -eq (ConvertTo-RegistryDWordValue $ExpectedValue)) }
            'QWord'  { return ((ConvertTo-RegistryQWordValue $currentValue.ToString()) -eq (ConvertTo-RegistryQWordValue $ExpectedValue)) }
            'Binary' {
                $currentHex = ($currentValue | ForEach-Object { '{0:X2}' -f $_ }) -join ''
                $expectedHex = ($ExpectedValue -replace '[^0-9A-Fa-f]', '').ToUpper()
                return ($currentHex -eq $expectedHex)
            }
            'MultiString' {
                $currentJoined = ($currentValue -join "`n")
                return ($currentJoined -eq $ExpectedValue)
            }
            'ExpandString' {
                # Get-ItemProperty auto-expands REG_EXPAND_SZ, so comparing
                # it against the raw CSV value (%VAR% kept) always fails.
                # Read the unexpanded data instead.
                $rawValue = (Get-Item -LiteralPath $Path).GetValue($Name, $null,
                    [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                return ([string]$rawValue -eq [string]$ExpectedValue)
            }
            default {
                return ([string]$currentValue -eq [string]$ExpectedValue)
            }
        }
    }
    catch {
        return $false
    }
}

# ========================================
# List Changes
# ========================================
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "The following registry changes will be applied" -ForegroundColor Yellow
Write-Host "  Target 1: HKCU - $hkcuLabel" -ForegroundColor Yellow
if ($loggedOnUserRedirected) {
    Write-Host "             (Redirected from elevated admin to logged-on user)" -ForegroundColor Magenta
}
Write-Host "  Target 2: Default Profile (For New Users)" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

if ($FORCE_OVERWRITE) {
    Write-Host "[FORCE MODE] All settings will be applied regardless of current state" -ForegroundColor Magenta
    Write-Host ""
}

foreach ($item in $regItems) {
    $checkPath = $item.'KeyPath' -replace '^HKEY_CURRENT_USER', $hkcuRoot
    $isKeyOnly = [string]::IsNullOrWhiteSpace($item.'KeyName')

    if ($isKeyOnly) {
        $isMatch = (Test-Path $checkPath)
    }
    else {
        $checkType = switch ($item.'Type') {
            'REG_SZ' { 'String' }; 'REG_DWORD' { 'DWord' }; 'REG_QWORD' { 'QWord' }
            'REG_BINARY' { 'Binary' }; 'REG_MULTI_SZ' { 'MultiString' }; 'REG_EXPAND_SZ' { 'ExpandString' }
            default { 'String' }
        }
        $isMatch = Test-RegistryValueMatch -Path $checkPath -Name $item.'KeyName' -ExpectedValue $item.'Value' -Type $checkType
    }

    $marker = if ($isMatch) { "[Current]" } else { "[Change]" }
    $markerColor = if ($isMatch) { "Gray" } else { "White" }

    Write-Host "[$($item.'AdminID')] $($item.'SettingTitle')  $marker" -ForegroundColor $markerColor
    Write-Host "  Path:  $($item.'KeyPath')"
    if ($isKeyOnly) {
        Write-Host "  Key:   (key only - no value)"
        if ((-not [string]::IsNullOrWhiteSpace($item.'Value')) -or (-not [string]::IsNullOrWhiteSpace($item.'Type'))) {
            Show-Warning "KeyName empty -> key-only mode; supplied Value '$($item.'Value')' (Type '$($item.'Type')') will be ignored"
        }
    }
    else {
        Write-Host "  Key:   $($item.'KeyName')"
        Write-Host "  Type:  $($item.'Type')"
        Write-Host "  Value: $($item.'Value')"
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

# Confirmation
$cancelResult = Confirm-ModuleExecution -Message "Apply the above registry changes?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""
Show-Info "Starting registry configuration..."
Write-Host ""

# ========================================
# Load Default Profile Hive
# ========================================
$hiveLoaded = $false
$hiveUnloadFailed = $false

if (Test-Path $HIVE_PATH) {
    Show-Info "Loading Default Profile Hive..."
    & reg load $HIVE_KEY $HIVE_PATH 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) {
        Show-Success "Hive loaded: $HIVE_KEY"
        $hiveLoaded = $true
        # Create PSDrive for HKU access
        if (-not (Get-PSDrive -Name HKU -ErrorAction SilentlyContinue)) {
            New-PSDrive -Name HKU -PSProvider Registry -Root HKEY_USERS | Out-Null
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
$successCount = 0
$skipCount = 0
$failCount = 0

foreach ($item in $regItems) {
    Write-Host "[$($item.'AdminID')] $($item.'SettingTitle')" -ForegroundColor Yellow

    $regPathOriginal = $item.'KeyPath'
    $regKey = $item.'KeyName'
    $regValue = $item.'Value'

    # ----------------------------------------
    # Key-only mode: empty KeyName creates the key with no value
    # (equivalent to: reg add "<key>" /f) on both HKCU and Default
    # Profile hive. FORCE_OVERWRITE does not apply (a value-less key
    # has nothing to overwrite); always idempotent.
    # ----------------------------------------
    if ([string]::IsNullOrWhiteSpace($regKey)) {
        $keyChanged = $false
        $keyError   = $false

        # HKCU (logged-on user)
        $hkcuKeyPath = $regPathOriginal -replace '^HKEY_CURRENT_USER', $hkcuRoot
        if (Test-Path $hkcuKeyPath) {
            Write-Host "  [HKCU] Key already exists (Skip)" -ForegroundColor Gray
        }
        else {
            try {
                New-Item -Path $hkcuKeyPath -Force | Out-Null
                Write-Host "  [HKCU] Key created" -ForegroundColor Green
                $keyChanged = $true
            }
            catch {
                Write-Host "  [HKCU] Error: $_" -ForegroundColor Red
                $keyError = $true
            }
        }

        # Default Profile hive
        if ($hiveLoaded) {
            $hiveKeyPath = $regPathOriginal -replace '^HKEY_CURRENT_USER', 'HKU:\Hive'
            if (Test-Path $hiveKeyPath) {
                Write-Host "  [HIVE] Key already exists (Skip)" -ForegroundColor Gray
            }
            else {
                try {
                    New-Item -Path $hiveKeyPath -Force | Out-Null
                    Write-Host "  [HIVE] Key created" -ForegroundColor Green
                    $keyChanged = $true
                }
                catch {
                    Write-Host "  [HIVE] Error: $_" -ForegroundColor Red
                    $keyError = $true
                }
            }
        }
        else {
            Write-Host "  [HIVE] Skipped (Hive not loaded)" -ForegroundColor Gray
        }

        if ($keyError) { $failCount++ }
        elseif ($keyChanged) { $successCount++ }
        else { $skipCount++ }

        Write-Host ""
        continue
    }

    # Convert Type
    $regType = switch ($item.'Type') {
        'REG_SZ'        { 'String' }
        'REG_DWORD'     { 'DWord' }
        'REG_QWORD'     { 'QWord' }
        'REG_BINARY'    { 'Binary' }
        'REG_MULTI_SZ'  { 'MultiString' }
        'REG_EXPAND_SZ' { 'ExpandString' }
        default         { 'String' }
    }

    # Cast value to appropriate type
    $regValueTyped = $regValue
    if ($regType -eq 'DWord') {
        $regValueTyped = ConvertTo-RegistryDWordValue $regValue
    }
    elseif ($regType -eq 'QWord') {
        $regValueTyped = ConvertTo-RegistryQWordValue $regValue
    }
    elseif ($regType -eq 'Binary') {
        $hex = $regValue -replace '[^0-9A-Fa-f]', ''
        $regValueTyped = [byte[]]@(for ($i = 0; $i -lt $hex.Length; $i += 2) {
            [Convert]::ToByte($hex.Substring($i, 2), 16)
        })
    }

    $hkcuChanged = $false
    $hiveChanged = $false
    $hasError = $false

    # ========================================
    # 1. Apply to HKCU (logged-on user)
    # ========================================
    $hkcuPath = $regPathOriginal -replace '^HKEY_CURRENT_USER', $hkcuRoot

    # Idempotency check for HKCU
    if (-not $FORCE_OVERWRITE -and (Test-RegistryValueMatch -Path $hkcuPath -Name $regKey -ExpectedValue $regValue -Type $regType)) {
        Write-Host "  [HKCU] Already configured (Skip)" -ForegroundColor Gray
    }
    else {
        Write-Host "  [HKCU] Applying to current user..." -ForegroundColor Gray

        try {
            if (-not (Test-Path $hkcuPath)) {
                New-Item -Path $hkcuPath -Force | Out-Null
            }

            $existingValue = Get-ItemProperty -Path $hkcuPath -Name $regKey -ErrorAction SilentlyContinue
            if ($existingValue) {
                Set-ItemProperty -Path $hkcuPath -Name $regKey -Value $regValueTyped -Type $regType -Force -ErrorAction Stop
            }
            else {
                New-ItemProperty -Path $hkcuPath -Name $regKey -Value $regValueTyped -PropertyType $regType -Force -ErrorAction Stop | Out-Null
            }

            Write-Host "  [HKCU] Configured" -ForegroundColor Green
            $hkcuChanged = $true
        }
        catch {
            Write-Host "  [HKCU] Error: $_" -ForegroundColor Red
            $failCount++
            $hasError = $true
            Write-Host ""
            continue
        }
    }

    # ========================================
    # 2. Apply to Default Profile (HIVE)
    # ========================================
    if ($hiveLoaded) {
        $hivePsPath = $regPathOriginal -replace '^HKEY_CURRENT_USER', 'HKU:\Hive'

        # Idempotency check for HIVE
        if (-not $FORCE_OVERWRITE -and (Test-RegistryValueMatch -Path $hivePsPath -Name $regKey -ExpectedValue $regValue -Type $regType)) {
            Write-Host "  [HIVE] Already configured (Skip)" -ForegroundColor Gray
        }
        else {
            Write-Host "  [HIVE] Applying to Default Profile..." -ForegroundColor Gray

            try {
                if (-not (Test-Path $hivePsPath)) {
                    New-Item -Path $hivePsPath -Force | Out-Null
                }

                $existingHiveValue = Get-ItemProperty -Path $hivePsPath -Name $regKey -ErrorAction SilentlyContinue
                if ($existingHiveValue) {
                    Set-ItemProperty -Path $hivePsPath -Name $regKey -Value $regValueTyped -Type $regType -Force -ErrorAction Stop
                }
                else {
                    New-ItemProperty -Path $hivePsPath -Name $regKey -Value $regValueTyped -PropertyType $regType -Force -ErrorAction Stop | Out-Null
                }

                Write-Host "  [HIVE] Configured" -ForegroundColor Green
                $hiveChanged = $true
            }
            catch {
                Write-Host "  [HIVE] Error: $_" -ForegroundColor Red
                $failCount++
                $hasError = $true
                Write-Host ""
                continue
            }
        }
    }
    else {
        Write-Host "  [HIVE] Skipped (Hive not loaded)" -ForegroundColor Gray
    }

    if (-not $hasError) {
        if (-not $hkcuChanged -and -not $hiveChanged) {
            $skipCount++
        }
        else {
            $successCount++
        }
    }
    Write-Host ""
}

# ========================================
# Step 5.5: Post-Apply Verification (before Hive unload)
# ========================================
Show-Info "Verifying applied settings..."
Write-Host ""

$verifyPass = 0
$verifyFail = 0

foreach ($item in $regItems) {
    $checkType = switch ($item.'Type') {
        'REG_SZ'        { 'String' }
        'REG_DWORD'     { 'DWord' }
        'REG_QWORD'     { 'QWord' }
        'REG_BINARY'    { 'Binary' }
        'REG_MULTI_SZ'  { 'MultiString' }
        'REG_EXPAND_SZ' { 'ExpandString' }
        default         { 'String' }
    }
    $displayName = $item.'SettingTitle'
    $isKeyOnly = [string]::IsNullOrWhiteSpace($item.'KeyName')

    # Verify HKCU (current user)
    $hkcuPath = $item.'KeyPath' -replace '^HKEY_CURRENT_USER', $hkcuRoot
    $hkcuMatch = if ($isKeyOnly) { Test-Path $hkcuPath } else { Test-RegistryValueMatch -Path $hkcuPath -Name $item.'KeyName' -ExpectedValue $item.'Value' -Type $checkType }

    if ($hkcuMatch) {
        Write-Host "  [VERIFIED] $displayName [HKCU]" -ForegroundColor Green
        $verifyPass++
    } else {
        Write-Host "  [VERIFY FAILED] $displayName [HKCU]" -ForegroundColor Red
        $verifyFail++
    }

    # Verify HIVE (Default Profile)
    if ($hiveLoaded) {
        $hivePath = $item.'KeyPath' -replace '^HKEY_CURRENT_USER', 'HKU:\Hive'
        $hiveMatch = if ($isKeyOnly) { Test-Path $hivePath } else { Test-RegistryValueMatch -Path $hivePath -Name $item.'KeyName' -ExpectedValue $item.'Value' -Type $checkType }

        if ($hiveMatch) {
            Write-Host "  [VERIFIED] $displayName [HIVE]" -ForegroundColor Green
            $verifyPass++
        } else {
            Write-Host "  [VERIFY FAILED] $displayName [HIVE]" -ForegroundColor Red
            $verifyFail++
        }
    } else {
        # The hive never loaded, so the Default-profile half of this row
        # was NOT applied. Count it as a verification failure (fail-closed,
        # symmetric with the unload-failure handling below) instead of
        # silently skipping it, which reported Verified=true with half the
        # module contract unwritten.
        Write-Host "  [VERIFY FAILED] $displayName [HIVE] (hive not loaded)" -ForegroundColor Red
        $verifyFail++
    }
}

Write-Host ""
$verified = ($verifyFail -eq 0)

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
            # ntuser.dat stays locked - downstream sysprep (CopyProfile) /
            # new-profile creation can fail. Degrade the module result.
            $hiveUnloadFailed = $true
        }
    }
    Write-Host ""
}

# ========================================
# Active Setup Registration (for new users)
# ========================================
# Register Active Setup so new users receive HKCU settings at first logon.
# This supplements the Default Profile hive write (belt and suspenders).
# Uses reg.exe commands which work for standard (non-admin) users.
# ========================================
if ($ENABLE_ACTIVE_SETUP) {
    Write-Host ""
    Show-Separator
    Write-Host "Active Setup Registration (for new users)" -ForegroundColor Cyan
    Show-Separator
    Write-Host ""

    # Generate reg add commands from CSV items
    $regAddLines = @()
    foreach ($item in $regItems) {
        if ([string]::IsNullOrWhiteSpace($item.KeyName)) {
            # Key-only: create the key with no value
            $regAddLines += "reg add `"$($item.KeyPath)`" /f"
            continue
        }
        $cmd = "reg add `"$($item.KeyPath)`" /t $($item.Type) /f"
        if ($item.KeyName -eq '@') {
            $cmd += " /ve"
        }
        else {
            $cmd += " /v `"$($item.KeyName)`""
        }
        $cmd += " /d `"$($item.Value)`""
        $regAddLines += $cmd
    }

    if ($regAddLines.Count -eq 0) {
        Show-Skip "No items to register for Active Setup"
    }
    else {
        $asResult = Register-FabriqActiveSetup `
            -GUID "{fabriq-reg-hkcu-config}" `
            -Description "Fabriq HKCU Registry Configuration" `
            -ScriptName "apply_hkcu.ps1" `
            -ScriptLines $regAddLines

        if (-not $asResult) {
            Show-Warning "Active Setup registration failed - Default Profile hive write still applies"
        }
    }
    Write-Host ""
}

# ========================================
# Startup Batch Deployment (for new users)
# ========================================
# Deploy a Startup-triggered batch that applies HKCU settings
# after Explorer has fully started, then restarts Explorer.
# This supplements Active Setup to handle timing issues where
# Explorer initialization overwrites settings.
# ========================================
if ($ENABLE_STARTUP_BATCH) {
    Write-Host ""
    Show-Separator
    Write-Host "Startup Batch Deployment (for new users)" -ForegroundColor Cyan
    Show-Separator
    Write-Host ""

    if ($regAddLines.Count -eq 0) {
        Show-Skip "No items to deploy for Startup Batch"
    }
    else {
        # Deploy apply_hkcu.ps1 (same content as Active Setup script)
        $scriptDir = "C:\ProgramData\fabriq"
        if (-not (Test-Path $scriptDir)) {
            New-Item -Path $scriptDir -ItemType Directory -Force | Out-Null
        }
        $regAddLines | Set-Content -Path (Join-Path $scriptDir "apply_hkcu.ps1") -Force -Encoding UTF8
        Show-Success "Script deployed: $scriptDir\apply_hkcu.ps1"

        # Deploy launcher and Startup trigger
        $launcherResult = Deploy-FabriqUserSetupLauncher
        $triggerResult  = Deploy-FabriqStartupTrigger

        if (-not $launcherResult -or -not $triggerResult) {
            Show-Warning "Startup Batch deployment incomplete - Active Setup still applies"
        }
    }
    Write-Host ""
}

# Summary
if ($hiveUnloadFailed) {
    # Fail+1 degrades Status to Partial/Error; Verified forced false -
    # the Default-profile half of the contract is not in a clean state.
    return (New-BatchResult -Success $successCount -Skip $skipCount -Fail ($failCount + 1) `
        -Title "Configuration Results" `
        -MessageSuffix "(hive unload FAILED - ntuser.dat may remain locked)" -Verified $false)
}
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount -Title "Configuration Results" -Verified $verified)