# ========================================
# Sysprep Config - Sysprep Preparation & Execution
# ========================================
# Generates unattend.xml and SetupComplete.cmd from CSV,
# deploys them to the system, and executes sysprep.
#
# [NOTES]
# - Requires administrator privileges
# - Sysprep execution is irreversible (shutdown/reboot)
# - Two-phase confirmation for safety
# - Sysprep exits with 0 even when it stops at its validation step, so
#   success also needs the ImageState value and a new Sysprep_succeeded.tag
# - resume_state.json (protected passphrase / PIN) is removed right before
#   sysprep starts, so it does not end up in the image. It is not restored
#   when sysprep fails: sysprep may still complete after that verdict.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Sysprep Config" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# ========================================
# Deploy-target paths
# ========================================
$unattendDeployPath      = "C:\Windows\System32\Sysprep\unattend.xml"
$setupCompleteDeployDir  = "C:\Windows\Setup\Scripts"
$setupCompleteDeployPath = Join-Path $setupCompleteDeployDir "SetupComplete.cmd"
$sourceStagingDir        = Join-Path $setupCompleteDeployDir "source"
$sourceDir               = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "source")

# ========================================
# Unattend.xml template (fixed sections + placeholders)
# ========================================
# Fixed sections:
#   specialize  -> time zone (Tokyo Standard Time)
#   oobeSystem  -> locale (ja-JP), prevent device encryption
#
# Variable sections (placeholders):
#   {{GENERALIZE_DRIVER_BLOCK}} -> DoNotCleanUpNonPresentDevices, PersistAllDeviceInstalls
#                                  (defaults to true/true when CSV row absent or Enabled=0)
#   {{SPECIALIZE_SETTINGS}}     -> ComputerName, CopyProfile
#   {{OOBE_BLOCK}}              -> per-skip settings inside <OOBE>
#   {{USER_ACCOUNTS_BLOCK}}     -> TestUserName, EnableAdministrator
# ========================================
$xmlTemplate = @'
<?xml version="1.0" encoding="utf-8"?>
<unattend xmlns="urn:schemas-microsoft-com:unattend">
    <settings pass="generalize">
        <component name="Microsoft-Windows-PnpSysprep" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
{{GENERALIZE_DRIVER_BLOCK}}        </component>
    </settings>
    <settings pass="specialize">
        <component name="Microsoft-Windows-Shell-Setup" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
{{SPECIALIZE_SETTINGS}}            <TimeZone>Tokyo Standard Time</TimeZone>
        </component>
    </settings>
    <settings pass="oobeSystem">
        <component name="Microsoft-Windows-International-Core" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
            <InputLocale>ja-JP</InputLocale>
            <SystemLocale>ja-JP</SystemLocale>
            <UILanguage>ja-JP</UILanguage>
            <UILanguageFallback>ja-JP</UILanguageFallback>
            <UserLocale>ja-JP</UserLocale>
        </component>
        <component name="Microsoft-Windows-Shell-Setup" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
{{OOBE_BLOCK}}{{USER_ACCOUNTS_BLOCK}}        </component>
        <component name="Microsoft-Windows-SecureStartup-FilterDriver" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS" xmlns:wcm="http://schemas.microsoft.com/WMIConfig/2002/State" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
            <PreventDeviceEncryption>true</PreventDeviceEncryption>
        </component>
    </settings>
    <cpi:offlineImage cpi:source="wim:c:/install.wim#Windows 11 Pro" xmlns:cpi="urn:schemas-microsoft-com:cpi" />
</unattend>
'@

# ========================================
# SetupComplete.cmd template (header / footer)
# ========================================
$cmdHeader = @'
@echo off
echo [%date% %time%] SetupComplete.cmd execution started > C:\Windows\Setup\Scripts\SetupComplete.log
'@

$cmdFooter = @'
echo [%date% %time%] SetupComplete.cmd execution completed >> C:\Windows\Setup\Scripts\SetupComplete.log
exit
'@

# OOBE setting names (used for category classification)
$oobeSettingNames = @(
    "HideEULAPage",
    "ProtectYourPC",
    "HideWirelessSetupInOOBE",
    "HideOnlineAccountScreens",
    "HideOEMRegistrationScreen"
)

# ========================================
# Sysprep result check
# ========================================
$imageStateKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Setup\State"
$imageStateWaitSeconds = 10

# Mode -> ImageState once sysprep has completed. Sysprep also sets this value
# for a few seconds at its start, so it proves nothing without the new tag.
$expectedImageStates = @{
    "oobe"  = "IMAGE_STATE_GENERALIZE_RESEAL_TO_OOBE"
    "audit" = "IMAGE_STATE_GENERALIZE_RESEAL_TO_AUDIT"
}

# Returns the current ImageState, or "" when it cannot be read.
function Get-SysprepImageState {
    $prop = Get-ItemProperty -LiteralPath $imageStateKey -Name "ImageState" -ErrorAction SilentlyContinue
    if ($null -eq $prop) { return "" }
    return [string]$prop.ImageState
}

# Returns the error lines added to setuperr.log after $Offset (bytes).
# A log that is now shorter was recreated, so it is read from the start.
# BCD errors are dropped: a successful sysprep writes them too.
function Get-SysprepNewLogError {
    param(
        [string]$Path,
        [long]$Offset
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        Show-Warning "Sysprep log not found: $Path"
        return
    }

    $text = ""
    try {
        $stream = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            if ($stream.Length -ge $Offset) { $null = $stream.Seek($Offset, [System.IO.SeekOrigin]::Begin) }
            $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
            $text = $reader.ReadToEnd()
        }
        finally {
            $stream.Dispose()
        }
    }
    catch {
        Show-Warning "Sysprep log could not be read: $Path - $_"
        return
    }

    $text -split "\r?\n" | Where-Object { $_ -match ',\s*Error\s' -and $_ -notmatch 'BCD:' }
}


# ========================================
# Step 1: Load CSVs (3 files)
# ========================================

# --- 1-1: sysprep_list.csv (sysprep execution settings, single row) ---
$sysprepCsvPath = Join-Path $PSScriptRoot "sysprep_list.csv"

$sysprepItems = Import-ModuleCsv -Path $sysprepCsvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "SysprepExe", "Mode", "Shutdown")

if ($null -eq $sysprepItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load sysprep_list.csv")
}
if ($sysprepItems.Count -eq 0) {
    return (New-ModuleResult -Status "Error" -Message "No enabled sysprep configuration")
}

$sysprepConfig = $sysprepItems[0]

# --- 1-1b: DeploySetupComplete toggle (optional column) ---
# Column absent or empty value -> true (v1.1.x behavior, backward compatible).
# Only "true" / "false" (case-insensitive) are accepted; any other value is
# an Error (fail closed - never guess the operator's intent).
$deploySetupComplete = $true
$rawToggle = ""
if ($null -ne $sysprepConfig.PSObject.Properties['DeploySetupComplete']) {
    $rawToggle = [string]$sysprepConfig.DeploySetupComplete
}
switch ($rawToggle.Trim().ToLowerInvariant()) {
    ""      { $deploySetupComplete = $true }
    "true"  { $deploySetupComplete = $true }
    "false" { $deploySetupComplete = $false }
    default {
        Show-Error "Invalid DeploySetupComplete value: '$rawToggle' (expected true / false)"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Invalid DeploySetupComplete value: $rawToggle")
    }
}

# --- 1-1c: Mode (oobe / audit only; it decides the ImageState expected after
#     the run, so any other value is an Error before anything is deployed) ---
$sysprepMode = ([string]$sysprepConfig.Mode).Trim().ToLowerInvariant()
if (-not $expectedImageStates.ContainsKey($sysprepMode)) {
    Show-Error "Invalid Mode value: '$($sysprepConfig.Mode)' (expected oobe / audit)"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Invalid Mode value: $($sysprepConfig.Mode)")
}
$expectedImageState = $expectedImageStates[$sysprepMode]

# --- 1-2: unattend_list.csv (answer-file settings as key/value rows) ---
$unattendCsvPath = Join-Path $PSScriptRoot "unattend_list.csv"

$unattendItems = Import-ModuleCsv -Path $unattendCsvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "SettingName", "Value")

if ($null -eq $unattendItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load unattend_list.csv")
}

# Convert to a key/value hashtable. Continue even on 0 rows so the XML
# still gets generated using only the fixed sections.
$settings = @{}
foreach ($item in $unattendItems) {
    $settings[$item.SettingName] = $item.Value
}

# --- 1-3: setupcomplete_list.csv (SetupComplete action definitions) ---
$setupCsvPath = Join-Path $PSScriptRoot "setupcomplete_list.csv"

$setupItems = Import-ModuleCsv -Path $setupCsvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "Order", "ActionType", "Target")

if ($null -eq $setupItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load setupcomplete_list.csv")
}

# Sort by Order ascending. Continue even on 0 rows so the CMD still
# gets generated with header + footer only.
if ($setupItems.Count -gt 0) {
    $setupItems = @($setupItems | Sort-Object { [int]$_.Order })
}

# Extract CopyFile actions
$copyFileActions = @($setupItems | Where-Object { $_.ActionType -eq "CopyFile" })


# ========================================
# Step 2: Prerequisite checks
# ========================================

# --- Confirm the kernel can remove the resume state (kernel 3.8.0) ---
if (-not (Get-Command "Clear-FabriqResumeState" -CommandType Function -ErrorAction SilentlyContinue)) {
    Show-Error "This version of sysprep_config needs kernel 3.8.0 or later. Update kernel/ and run it again."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Kernel is too old (Clear-FabriqResumeState not found). Sysprep not executed.")
}

# --- Confirm sysprep.exe exists ---
if (-not (Test-Path $sysprepConfig.SysprepExe)) {
    Show-Error "sysprep.exe not found: $($sysprepConfig.SysprepExe)"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "sysprep.exe not found")
}

# --- Confirm source/ directory exists (only when CopyFile actions are present
#     and SetupComplete deployment is enabled - ignored rows must not block) ---
if ($deploySetupComplete -and $copyFileActions.Count -gt 0) {
    if (-not (Test-Path $sourceDir)) {
        Show-Error "source/ directory not found: $sourceDir"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "source/ directory not found")
    }
}

# --- Create deploy-target directories (SetupComplete deployment only;
#     skipped entirely when disabled so no trace is left on the system) ---
$deployDirs = if ($deploySetupComplete) { @($setupCompleteDeployDir, $sourceStagingDir) } else { @() }
foreach ($dir in $deployDirs) {
    if (-not (Test-Path $dir)) {
        try {
            $null = New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop
            Show-Info "Created directory: $dir"
        }
        catch {
            Show-Error "Failed to create directory: $dir - $_"
            Write-Host ""
            return (New-ModuleResult -Status "Error" -Message "Deploy directory creation failed")
        }
    }
}


# ========================================
# Step 3: Dry-run summary before execution
# ========================================

# --- [Sysprep Settings] ---
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Sysprep Settings" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Executable: $($sysprepConfig.SysprepExe)" -ForegroundColor White
Write-Host "  Mode:       /$sysprepMode" -ForegroundColor White
Write-Host "  Shutdown:   /$($sysprepConfig.Shutdown)" -ForegroundColor White
Write-Host ""

# --- [Unattend.xml Setting List] ---
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Unattend.xml Settings" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

if ($unattendItems.Count -eq 0) {
    Write-Host "  (defaults only)" -ForegroundColor DarkGray
}
else {
    foreach ($item in $unattendItems) {
        # Mask AdminPassword in the display
        $displayValue = if ($item.SettingName -eq "AdminPassword" -and $item.Value -ne "") {
            "********"
        } else {
            $item.Value
        }
        Write-Host "  $($item.SettingName) = $displayValue" -ForegroundColor White
    }
}
Write-Host ""

# --- [SetupComplete.cmd Action List] ---
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "SetupComplete.cmd Actions" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

if (-not $deploySetupComplete) {
    Write-Host "  (deployment disabled: DeploySetupComplete=false)" -ForegroundColor DarkGray
    if ($setupItems.Count -gt 0) {
        Show-Warning "$($setupItems.Count) action(s) are defined but will be IGNORED (DeploySetupComplete=false)"
    }
}
elseif ($setupItems.Count -eq 0) {
    Write-Host "  (no actions)" -ForegroundColor DarkGray
}
else {
    $index = 0
    foreach ($action in $setupItems) {
        $index++

        switch ($action.ActionType) {
            "DeleteUser" {
                Write-Host "  [$index] DeleteUser: $($action.Target)" -ForegroundColor White
            }
            "CopyFile" {
                $srcCheckPath = Join-Path $sourceDir $action.Target
                if (Test-Path $srcCheckPath) {
                    $marker = "[FOUND]"
                    $markerColor = "White"
                }
                else {
                    $marker = "[NOT FOUND]"
                    $markerColor = "Red"
                }
                Write-Host "  [$index] CopyFile: $($action.Target)  $marker" -ForegroundColor $markerColor
                Write-Host "      Dest: $($action.Destination)" -ForegroundColor DarkGray
            }
            "Command" {
                $cmdDisplay = if ($action.Target.Length -gt 70) {
                    $action.Target.Substring(0, 67) + "..."
                } else {
                    $action.Target
                }
                Write-Host "  [$index] Command: $cmdDisplay" -ForegroundColor White
            }
        }

        if ($action.Description) {
            Write-Host "      $($action.Description)" -ForegroundColor Gray
        }
        Write-Host ""
    }
}

# --- [Deploy Targets] ---
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Deploy Targets" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

if (Test-Path $unattendDeployPath) {
    Write-Host "  unattend.xml      -> $unattendDeployPath  [OVERWRITE]" -ForegroundColor Yellow
}
else {
    Write-Host "  unattend.xml      -> $unattendDeployPath  [NEW]" -ForegroundColor White
}

if (-not $deploySetupComplete) {
    if (Test-Path $setupCompleteDeployPath) {
        Write-Host "  SetupComplete.cmd -> $setupCompleteDeployPath  [SKIPPED - EXISTING FILE REMAINS, will run at first boot]" -ForegroundColor Red
    }
    else {
        Write-Host "  SetupComplete.cmd -> $setupCompleteDeployPath  [SKIPPED]" -ForegroundColor DarkGray
    }
}
elseif (Test-Path $setupCompleteDeployPath) {
    Write-Host "  SetupComplete.cmd -> $setupCompleteDeployPath  [OVERWRITE]" -ForegroundColor Yellow
}
else {
    Write-Host "  SetupComplete.cmd -> $setupCompleteDeployPath  [NEW]" -ForegroundColor White
}
Write-Host ""


# ========================================
# Step 4: First confirmation (generate and deploy files)
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Generate and deploy configuration files?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: File generation and deploy
# ========================================

# --- 5-1: Copy source/ -> staging directory (skipped when disabled) ---
if ($deploySetupComplete -and (Test-Path $sourceDir)) {
    $sourceContents = @(Get-ChildItem -Path $sourceDir -ErrorAction SilentlyContinue)
    if ($sourceContents.Count -gt 0) {
        try {
            $null = Copy-Item -Path "$sourceDir\*" -Destination $sourceStagingDir -Recurse -Force -ErrorAction Stop
            Show-Success "Source files staged: $($sourceContents.Count) items -> $sourceStagingDir"
        }
        catch {
            Show-Error "Failed to stage source files: $_"
            Write-Host ""
            return (New-ModuleResult -Status "Error" -Message "Source staging failed: $_")
        }
    }
}

# --- 5-2: Generate unattend.xml dynamically -> deploy ---
Show-Info "Generating unattend.xml..."

# Build {{GENERALIZE_DRIVER_BLOCK}}
# Note: unlike other SettingName entries, these two settings always emit the
# element. Row-absent or Enabled=0 falls back to the historical default "true"
# (preserves byte-identical output of v1.0.x). Set Enabled=1 + Value=false to
# explicitly emit <...>false</...>.
# CSV-sourced values are XML-escaped at every insertion point below
# ([System.Security.SecurityElement]::Escape - same pattern as
# ssid_config). An AdminPassword containing & < > used to produce
# invalid XML that failed at OOBE. The XML parser decodes the entities,
# so the applied values stay byte-identical to the CSV.
$generalizeDriverBlock = ""
$dontCleanup = if ($settings.ContainsKey("DoNotCleanUpNonPresentDevices")) {
    $settings["DoNotCleanUpNonPresentDevices"]
} else {
    "true"
}
$generalizeDriverBlock += "            <DoNotCleanUpNonPresentDevices>$([System.Security.SecurityElement]::Escape($dontCleanup))</DoNotCleanUpNonPresentDevices>`r`n"

$persistAll = if ($settings.ContainsKey("PersistAllDeviceInstalls")) {
    $settings["PersistAllDeviceInstalls"]
} else {
    "true"
}
$generalizeDriverBlock += "            <PersistAllDeviceInstalls>$([System.Security.SecurityElement]::Escape($persistAll))</PersistAllDeviceInstalls>`r`n"

# Build {{SPECIALIZE_SETTINGS}}
$specializeBlock = ""
if ($settings.ContainsKey("ComputerName")) {
    $specializeBlock += "            <ComputerName>$([System.Security.SecurityElement]::Escape($settings['ComputerName']))</ComputerName>`r`n"
}
if ($settings.ContainsKey("CopyProfile")) {
    $specializeBlock += "            <CopyProfile>$([System.Security.SecurityElement]::Escape($settings['CopyProfile']))</CopyProfile>`r`n"
}

# Build {{OOBE_BLOCK}}
$oobeContent = ""
foreach ($name in $oobeSettingNames) {
    if ($settings.ContainsKey($name)) {
        $oobeContent += "                <$name>$([System.Security.SecurityElement]::Escape($settings[$name]))</$name>`r`n"
    }
}
if ($oobeContent -ne "") {
    $oobeBlock = "            <OOBE>`r`n$oobeContent            </OOBE>`r`n"
}
else {
    $oobeBlock = ""
}

# Build {{USER_ACCOUNTS_BLOCK}}
$userAccountsContent = ""

# AdministratorPassword block
if ($settings.ContainsKey("EnableAdministrator") -and $settings["EnableAdministrator"] -eq "true") {
    $adminPassword = ""
    if ($settings.ContainsKey("AdminPassword")) {
        $adminPassword = $settings["AdminPassword"]
    }
    $userAccountsContent += "                <AdministratorPassword>`r`n"
    $userAccountsContent += "                    <Value>$([System.Security.SecurityElement]::Escape($adminPassword))</Value>`r`n"
    $userAccountsContent += "                    <PlainText>true</PlainText>`r`n"
    $userAccountsContent += "                </AdministratorPassword>`r`n"
}

# LocalAccount block
if ($settings.ContainsKey("TestUserName") -and $settings["TestUserName"] -ne "") {
    $testUser = $settings["TestUserName"]
    $userAccountsContent += "                <LocalAccounts>`r`n"
    $userAccountsContent += "                    <LocalAccount wcm:action=`"add`">`r`n"
    $userAccountsContent += "                        <Name>$([System.Security.SecurityElement]::Escape($testUser))</Name>`r`n"
    $userAccountsContent += "                        <Group>Administrators</Group>`r`n"
    $userAccountsContent += "                    </LocalAccount>`r`n"
    $userAccountsContent += "                </LocalAccounts>`r`n"
}

if ($userAccountsContent -ne "") {
    $userAccountsBlock = "            <UserAccounts>`r`n$userAccountsContent            </UserAccounts>`r`n"
}
else {
    $userAccountsBlock = ""
}

# Substitute placeholders (use .Replace for safe literal replacement)
$xmlContent = $xmlTemplate.Replace('{{GENERALIZE_DRIVER_BLOCK}}', $generalizeDriverBlock)
$xmlContent = $xmlContent.Replace('{{SPECIALIZE_SETTINGS}}', $specializeBlock)
$xmlContent = $xmlContent.Replace('{{OOBE_BLOCK}}', $oobeBlock)
$xmlContent = $xmlContent.Replace('{{USER_ACCOUNTS_BLOCK}}', $userAccountsBlock)

# Write unattend.xml
try {
    $xmlContent | Out-File -FilePath $unattendDeployPath -Encoding UTF8 -Force -ErrorAction Stop

    if (-not (Test-Path $unattendDeployPath)) {
        Show-Error "unattend.xml was not created: $unattendDeployPath"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "unattend.xml not found after write")
    }

    $fileSize = (Get-Item $unattendDeployPath).Length
    if ($fileSize -eq 0) {
        Show-Error "unattend.xml is empty"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "unattend.xml is empty after write")
    }

    Show-Success "unattend.xml deployed ($fileSize bytes)"
    Write-Host "  Path: $unattendDeployPath" -ForegroundColor DarkGray
}
catch {
    Show-Error "Failed to write unattend.xml: $_"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Failed to write unattend.xml: $_")
}

# --- 5-3: Generate SetupComplete.cmd dynamically -> deploy (skipped when disabled) ---
if (-not $deploySetupComplete) {
    Show-Info "SetupComplete.cmd deployment skipped (DeploySetupComplete=false)"
}
else {
    Show-Info "Generating SetupComplete.cmd..."

    $cmdBody = $cmdHeader + "`r`n"

    foreach ($action in $setupItems) {
        $cmdBody += "`r`n"
        $cmdBody += "REM --- [$($action.ActionType)] $($action.Target) ---`r`n"

        switch ($action.ActionType) {
            "DeleteUser" {
                $cmdBody += "net user `"$($action.Target)`" /delete`r`n"
            }
            "CopyFile" {
                $cmdBody += "xcopy /Y /E /C /I `"$sourceStagingDir\$($action.Target)`" `"$($action.Destination)`"`r`n"
            }
            "Command" {
                $cmdBody += "$($action.Target)`r`n"
            }
        }
    }

    $cmdBody += "`r`n"
    $cmdBody += $cmdFooter

    # Write SetupComplete.cmd
    try {
        # ANSI, not UTF8: cmd.exe does not skip a UTF-8 BOM - the first line
        # (@echo off) always misparses (field-verified 2026-06-12). ANSI also
        # keeps Japanese action paths readable (system codepage = CP932 on
        # Japanese Windows).
        $cmdBody | Out-File -FilePath $setupCompleteDeployPath -Encoding Default -Force -ErrorAction Stop

        if (-not (Test-Path $setupCompleteDeployPath)) {
            Show-Error "SetupComplete.cmd was not created: $setupCompleteDeployPath"
            Write-Host ""
            return (New-ModuleResult -Status "Error" -Message "SetupComplete.cmd not found after write")
        }

        $fileSize = (Get-Item $setupCompleteDeployPath).Length
        if ($fileSize -eq 0) {
            Show-Error "SetupComplete.cmd is empty"
            Write-Host ""
            return (New-ModuleResult -Status "Error" -Message "SetupComplete.cmd is empty after write")
        }

        Show-Success "SetupComplete.cmd deployed ($fileSize bytes)"
        Write-Host "  Path: $setupCompleteDeployPath" -ForegroundColor DarkGray
    }
    catch {
        Show-Error "Failed to write SetupComplete.cmd: $_"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Failed to write SetupComplete.cmd: $_")
    }
}

Write-Host ""


# ========================================
# Step 5.5: Second confirmation (Sysprep execution)
# ========================================
$sysprepArgs = "/generalize /$sysprepMode /$($sysprepConfig.Shutdown) /unattend:$unattendDeployPath"
$sysprepCommand = "$($sysprepConfig.SysprepExe) $sysprepArgs"

Write-Host "========================================" -ForegroundColor Red
Write-Host "Sysprep Execution" -ForegroundColor Red
Write-Host "========================================" -ForegroundColor Red
Write-Host ""
Write-Host "  Command: $sysprepCommand" -ForegroundColor White
Write-Host ""

Show-Warning "This operation is irreversible. The PC will $($sysprepConfig.Shutdown) after sysprep completes."
Write-Host ""

$cancelResult = Confirm-ModuleExecution -Message "Execute sysprep? (PC will $($sysprepConfig.Shutdown))"
if ($null -ne $cancelResult) {
    # File deploy already succeeded; return Success even though sysprep was skipped
    Show-Info "Files deployed successfully. Sysprep was not executed."
    Write-Host ""
    return (New-ModuleResult -Status "Success" -Message "Files deployed. Sysprep not executed.")
}

Write-Host ""

# --- Record the log size and the start time (to tell this run from earlier ones) ---
$sysprepDir     = Split-Path -Parent $sysprepConfig.SysprepExe
$setupErrLog    = Join-Path $sysprepDir "Panther\setuperr.log"
$succeededTag   = Join-Path $sysprepDir "Sysprep_succeeded.tag"
$logOffset      = [long]0
$logBefore      = Get-Item -LiteralPath $setupErrLog -ErrorAction SilentlyContinue
if ($null -ne $logBefore) { $logOffset = [long]$logBefore.Length }
$startTimeUtc   = [DateTime]::UtcNow

# --- Remove the resume state (anything but a confirmed removal stops here) ---
$stateCleared = $false
try {
    $stateCleared = ((Clear-FabriqResumeState) -eq $true)
}
catch {
    Show-Error "Failed to remove the resume state: $_"
}
if (-not $stateCleared) {
    Show-Error "Sysprep was not executed: resume_state.json (protected passphrase / PIN) would remain in the image."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "resume_state.json could not be removed. Sysprep not executed.")
}

# --- Run Sysprep ---
Show-Info "Executing sysprep..."
try {
    $proc = Start-Process -FilePath $sysprepConfig.SysprepExe -ArgumentList $sysprepArgs `
        -Wait -PassThru -ErrorAction Stop
}
catch {
    Show-Error "Sysprep execution failed: $_"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Sysprep execution failed: $_")
}


# ========================================
# Step 5.6: Post-Apply Verification
# ========================================
# Control can return here in every Shutdown mode: /shutdown and /reboot only
# start the stop of the PC, and nothing stops when the validation step fails.
$exitCode   = $proc.ExitCode
$confirmed  = $false
$stateAfter = Get-SysprepImageState

if ($exitCode -eq 0) {
    # ImageState alone is not enough: during a run it goes from the expected
    # value to IMAGE_STATE_UNDEPLOYABLE and back (seen on Windows 11 26H2), so
    # a run that stopped early could leave it there. Sysprep writes the tag
    # when it has succeeded; an old tag belongs to an earlier run.
    for ($waited = 0; $waited -le $imageStateWaitSeconds; $waited++) {
        if ($waited -gt 0) {
            Start-Sleep -Seconds 1
            $stateAfter = Get-SysprepImageState
        }
        if ($stateAfter -ne $expectedImageState) { continue }

        $tag = Get-Item -LiteralPath $succeededTag -ErrorAction SilentlyContinue
        if ($null -eq $tag -or $tag.LastWriteTimeUtc -lt $startTimeUtc) { continue }

        $confirmed = $true
        break
    }
}

if (-not $confirmed) {
    $stateText = if ($stateAfter) { $stateAfter } else { "unreadable" }
    $reason = "exit code: $exitCode, ImageState: $stateText"
    if ($exitCode -eq 0 -and $stateAfter -eq $expectedImageState) {
        $reason += " (no new Sysprep_succeeded.tag)"
    }
    Show-Error "Sysprep did not complete ($reason)"

    $newErrors = @(Get-SysprepNewLogError -Path $setupErrLog -Offset $logOffset)
    $packages = @($newErrors | ForEach-Object {
        if ($_ -match 'Package (\S+) was installed for a user') { $Matches[1] }
    } | Select-Object -Unique)

    foreach ($package in $packages) {
        Show-Error "App blocking sysprep: $package"
    }
    $otherErrors = @($newErrors | Where-Object { $_ -notmatch 'Package \S+ was installed for a user' })
    foreach ($line in ($otherErrors | Select-Object -First 5)) {
        Write-Host "  $line" -ForegroundColor DarkGray
    }
    Write-Host "  Log: $setupErrLog" -ForegroundColor DarkGray
    Write-Host ""

    $detail = if ($packages.Count -gt 0) { "blocking apps: $($packages -join ', ')" } else { "see $setupErrLog" }
    return (New-ModuleResult -Status "Error" -Message "Sysprep failed ($reason) - $detail" -Verified $false)
}

Show-Success "Sysprep completed (exit code: $exitCode, ImageState: $stateAfter)"
Write-Host ""


# ========================================
# Step 6: Return result
# ========================================
return (New-ModuleResult -Status "Success" -Message "Sysprep completed ($sysprepMode/$($sysprepConfig.Shutdown))" -Verified $true)
