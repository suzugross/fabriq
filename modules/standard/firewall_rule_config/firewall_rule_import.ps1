# ========================================
# Firewall Rule Import Script
# ========================================
# [PURPOSE]
# Restore a Windows Firewall policy snapshot (.wfw) produced by
# firewall_rule_export.ps1 or by `netsh advfirewall export`. Destructive:
# the operation REPLACES all existing rules, profile states, and IPsec
# settings.
#
# [SAFETY]
# Only rows with IAcknowledgeReplace=1 are executed. Any other value
# rejects the row and counts as a failure (data validation error).
# AutoPilot mode also honors this gate.
#
# A .wfw file that does not match the SHA256 in its manifest.txt is rejected
# before anything is changed: netsh loads a damaged file without an error and
# leaves the computer without rules. The current policy is saved first and
# put back when the import fails or rules are missing afterwards.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Firewall Rule Import" -ForegroundColor Cyan
Show-Separator
Write-Host ""

. (Join-Path $PSScriptRoot "lib\FirewallPolicy.ps1")

# ========================================
# Helper: Resolve SourcePath
# ========================================
# Resolution rules:
#   1. Absolute path (drive letter / UNC) -> used as-is
#   2. Relative path -> resolved against <module>\backup\
#   3. If the resolved path points to a directory, append policy.wfw
# Operators must NOT include the leading "backup/" segment in relative
# paths, otherwise the result becomes <module>\backup\backup\... and fails.
function Resolve-ImportSource {
    param([string]$Path)

    if ([System.IO.Path]::IsPathRooted($Path)) {
        $resolved = $Path
    }
    else {
        $resolved = Join-Path (Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup")) $Path
    }

    if (Test-Path -LiteralPath $resolved -PathType Container) {
        $resolved = Join-Path $resolved "policy.wfw"
    }

    return $resolved
}

# ========================================
# Helper: Check the policy after an import
# ========================================
# Pass      : every rule in rule_names.txt is there. Extra rules are fine:
#             Windows adds some on its own.
# Unchecked : there is nothing to compare with
# Mismatch  : only a rule count is known, and it differs. Windows can cause
#             this, so the import is kept.
# Fail      : rules are missing, or there are no rules
function Test-ImportedPolicy {
    param($Plan)

    $result = [PSCustomObject]@{ State = 'Fail'; Detail = ''; Count = -1 }
    try { $names = @(Get-FirewallRuleNames) }
    catch {
        $result.Detail = "could not read the rules after the import: $_"
        return $result
    }
    $result.Count = $names.Count

    if ($names.Count -eq 0) {
        $result.Detail = "no rules present after import"
    }
    elseif ($null -ne $Plan.ExpectedNames) {
        $missing = @(Get-MissingName -Expected $Plan.ExpectedNames -Actual $names)
        if ($missing.Count -eq 0) {
            $result.State = 'Pass'
            $result.Detail = "name-set ($($Plan.ExpectedNames.Count) expected, $($names.Count) actual; superset OK)"
        }
        else {
            $result.Detail = "$($missing.Count) of $($Plan.ExpectedNames.Count) expected rules missing after import " +
                "(first 5): $(($missing | Select-Object -First 5) -join ', ')"
        }
    }
    elseif ($null -eq $Plan.ExpectedRules) {
        $result.State = 'Unchecked'
        $result.Detail = "no rule_names.txt or manifest.txt next to the file"
    }
    elseif ($names.Count -eq $Plan.ExpectedRules) {
        $result.State = 'Pass'
        $result.Detail = "count-only (legacy backup, no rule_names.txt)"
    }
    else {
        $result.State = 'Mismatch'
        $result.Detail = "rule count mismatch (expected=$($Plan.ExpectedRules), got=$($names.Count))"
    }
    return $result
}

function Get-MissingName {
    param([string[]]$Expected, [string[]]$Actual)
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ($Actual, [System.StringComparer]::OrdinalIgnoreCase)
    return @($Expected | Where-Object { -not $set.Contains($_) })
}

# ========================================
# Helper: Put the previous policy back
# ========================================
# Returns $true when the previous rules are there again.
function Restore-PreviousPolicy {
    param([string]$Path, $PreviousNames)

    Show-Info "Putting the previous policy back..."
    try {
        $output = Invoke-NetshCapture -Arguments @('advfirewall', 'import', $Path)
        if ($LASTEXITCODE -ne 0) { throw "netsh advfirewall import failed (exit=$LASTEXITCODE): $output" }
        $missing = @(Get-MissingName -Expected $PreviousNames -Actual @(Get-FirewallRuleNames))
        if ($missing.Count -gt 0) { throw "$($missing.Count) of the previous rules are still missing" }
    }
    catch {
        Show-Error "The previous policy could not be put back completely: $_"
        return $false
    }
    Show-Info "The previous policy is back."
    return $true
}

# ========================================
# Step 0: Privilege Check
# ========================================
if (-not (Test-AdminPrivilege)) {
    Show-Error "Administrator privileges are required for netsh advfirewall import."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}

# ========================================
# Step 1: Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "firewall_rule_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "Mode", "SourcePath", "DestinationPath", "IAcknowledgeReplace")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load firewall_rule_list.csv")
}

$selection = Select-FirewallRows -Items $enabledItems -Mode 'Import'
$importItems = $selection.Rows
$failCount = $selection.BadCount
if ($importItems.Count -eq 0) {
    if ($failCount -gt 0) {
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Unknown Mode in $failCount row(s), no Import entries")
    }
    Show-Skip "No enabled Import entries"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No enabled Import entries")
}

# ========================================
# Step 2: Acknowledgement Gate + Source Validation
# ========================================
$successCount = 0
$skipCount    = 0

$plans = @()
foreach ($item in $importItems) {
    $desc = if ($item.Description) { $item.Description } else { "Firewall import" }

    if ($item.IAcknowledgeReplace -ne "1") {
        Show-Error "[REJECTED] $desc : IAcknowledgeReplace must be '1' for destructive import (got '$($item.IAcknowledgeReplace)')"
        $failCount++
        continue
    }

    if ([string]::IsNullOrWhiteSpace($item.SourcePath)) {
        Show-Error "[REJECTED] $desc : SourcePath is empty"
        $failCount++
        continue
    }

    $resolvedSource = Resolve-ImportSource -Path $item.SourcePath
    if (-not (Test-Path -LiteralPath $resolvedSource -PathType Leaf)) {
        Show-Error "[REJECTED] $desc : Source file not found"
        Write-Host "    Original  : $($item.SourcePath)" -ForegroundColor DarkGray
        Write-Host "    Resolved  : $resolvedSource" -ForegroundColor DarkGray
        $failCount++
        continue
    }

    # Try to read sidecar manifest if it sits next to the .wfw file
    $sourceDir   = Split-Path -Parent $resolvedSource
    $manifestPath = Join-Path $sourceDir "manifest.txt"
    $expectedRules = $null
    $sourceOs      = $null
    $expectedHash  = $null
    $manifestExists = Test-Path -LiteralPath $manifestPath
    if ($manifestExists) {
        try {
            $manifestText = Get-Content -LiteralPath $manifestPath -Raw -ErrorAction Stop
            if ($manifestText -match 'Rule Count\s*:\s*(\d+)') {
                $expectedRules = [int]$Matches[1]
            }
            if ($manifestText -match 'OS Caption\s*:\s*(.+)') {
                $sourceOs = $Matches[1].Trim()
            }
            if ($manifestText -match 'WFW SHA256\s*:\s*([0-9A-Fa-f]{64})') {
                $expectedHash = $Matches[1]
            }
        }
        catch {
            Show-Warning "Could not read manifest at $manifestPath : $_"
            $manifestExists = $false
        }
    }

    # Try to load rule_names.txt sidecar (Name-set verification source)
    $namesFile = Join-Path $sourceDir "rule_names.txt"
    $expectedNames = $null
    if (Test-Path -LiteralPath $namesFile) {
        try {
            $names = @(Get-Content -LiteralPath $namesFile -Encoding UTF8 -ErrorAction Stop |
                Where-Object { $_.Trim() -ne '' })
            if ($names.Count -gt 0) { $expectedNames = $names }
        }
        catch {
            Show-Warning "Could not read rule_names.txt at $namesFile : $_"
        }
    }

    if ($expectedHash) {
        try { $actualHash = (Get-FileHash -LiteralPath $resolvedSource -Algorithm SHA256 -ErrorAction Stop).Hash }
        catch {
            Show-Error "[REJECTED] $desc : Source file cannot be read: $_"
            $failCount++
            continue
        }
        if ($actualHash -ne $expectedHash) {
            Show-Error "[REJECTED] $desc : The file is damaged, or is not the one manifest.txt describes (SHA256 differs)"
            Write-Host "    File : $resolvedSource" -ForegroundColor DarkGray
            $failCount++
            continue
        }
    }

    $plans += [PSCustomObject]@{
        Description    = $desc
        OriginalPath   = $item.SourcePath
        ResolvedPath   = $resolvedSource
        ManifestExists = $manifestExists
        ExpectedRules  = $expectedRules
        ExpectedNames  = $expectedNames
        SourceOs       = $sourceOs
    }
}

if ($plans.Count -eq 0) {
    if ($failCount -gt 0) {
        Show-Error "All Import entries were rejected ($failCount item(s))."
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "All Import entries were rejected ($failCount)")
    }
    Show-Skip "No valid Import entries"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No valid Import entries")
}

# ========================================
# Step 3: Pre-Execution Preview
# ========================================
$currentRuleCount = -1
try {
    $currentRuleCount = @(Get-NetFirewallRule -ErrorAction Stop).Count
}
catch {
    Show-Warning "Could not enumerate current firewall rules: $_"
}

$currentOs = (Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).Caption

Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Planned Imports (DESTRUCTIVE)" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Hostname           : $env:COMPUTERNAME" -ForegroundColor White
Write-Host "  Current rule count : $currentRuleCount" -ForegroundColor White
Write-Host "  Current OS         : $currentOs" -ForegroundColor White
Write-Host ""

foreach ($plan in $plans) {
    Write-Host "  [APPLY] $($plan.Description)" -ForegroundColor Yellow
    Write-Host "    Source         : $($plan.OriginalPath)" -ForegroundColor DarkGray
    if ($plan.OriginalPath -ne $plan.ResolvedPath) {
        Write-Host "      (resolved)   : $($plan.ResolvedPath)" -ForegroundColor DarkGray
    }
    if ($plan.ManifestExists) {
        $rulesText = if ($null -ne $plan.ExpectedRules) { $plan.ExpectedRules } else { "<unknown>" }
        Write-Host "    Expected rules : $rulesText" -ForegroundColor DarkGray
        if ($plan.SourceOs) {
            Write-Host "    Source OS      : $($plan.SourceOs)" -ForegroundColor DarkGray
            if ($currentOs -and $plan.SourceOs -ne $currentOs) {
                Show-Warning "    OS mismatch (source vs current). Import may partially fail."
            }
        }
    }
    else {
        Write-Host "    Manifest       : <not found> (a damaged file cannot be detected)" -ForegroundColor DarkGray
    }
    if ($null -ne $plan.ExpectedNames) {
        Write-Host "    Verify method  : Name-set ($($plan.ExpectedNames.Count) rule names loaded)" -ForegroundColor DarkGray
    }
    elseif ($null -ne $plan.ExpectedRules) {
        Write-Host "    Verify method  : count-only (rule_names.txt not present)" -ForegroundColor DarkGray
    }
    else {
        Write-Host "    Verify method  : none (nothing to compare with)" -ForegroundColor DarkGray
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""
Show-Warning "ALL EXISTING RULES, PROFILE STATES, AND IPSEC SETTINGS WILL BE REPLACED."
Write-Host ""

# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Replace the firewall policy with the above source(s)?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Step 5: Apply
# ========================================
$passCount      = 0
$uncheckedCount = 0
$verifyFail     = 0

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$backupRoot = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup") -ForWrite
$rowNumber = 0

foreach ($plan in $plans) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Importing: $($plan.Description)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    # Save the current policy first. Nothing is changed when that fails.
    $rowNumber++
    $savedPath = Join-Path $backupRoot "before_import_$($timestamp)_$rowNumber.wfw"
    try {
        if (-not (Test-Path -LiteralPath $backupRoot)) {
            New-Item -Path $backupRoot -ItemType Directory -Force -ErrorAction Stop | Out-Null
        }
        $previousNames = @(Get-FirewallRuleNames)
        $netshOutput = Invoke-NetshCapture -Arguments @('advfirewall', 'export', $savedPath)
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $savedPath)) {
            throw "netsh advfirewall export failed (exit=$LASTEXITCODE): $netshOutput"
        }
    }
    catch {
        Show-Error "Not imported, because the current policy could not be saved: '$($plan.Description)': $_"
        $failCount++
        Write-Host ""
        continue
    }

    $keepSaved = $false
    try {
        $netshOutput = Invoke-NetshCapture -Arguments @('advfirewall', 'import', $plan.ResolvedPath)
        if ($LASTEXITCODE -ne 0) {
            throw "netsh advfirewall import failed (exit=$LASTEXITCODE): $netshOutput"
        }

        # ----------------------------------------
        # Step 5.5: Post-Apply Verification
        # ----------------------------------------
        $check = Test-ImportedPolicy -Plan $plan
        Write-Host "  Before rule count : $($previousNames.Count)" -ForegroundColor DarkGray
        Write-Host "  After rule count  : $($check.Count)" -ForegroundColor DarkGray

        if ($check.State -eq 'Fail') {
            $verifyFail++
            throw $check.Detail
        }

        Show-Success "Imported: $($plan.ResolvedPath)"
        $successCount++
        if ($check.State -eq 'Pass') {
            Write-Host "  [VERIFIED] $($plan.Description) [$($check.Detail)]" -ForegroundColor Green
            $passCount++
        }
        elseif ($check.State -eq 'Unchecked') {
            Show-Warning "The result could not be verified: $($check.Detail)"
            $uncheckedCount++
        }
        else {
            Write-Host "  [VERIFY FAILED] $($plan.Description) : $($check.Detail)" -ForegroundColor Red
            $verifyFail++
            $keepSaved = $true
        }
    }
    catch {
        Show-Error "Import failed for '$($plan.Description)': $_"
        $failCount++
        $keepSaved = -not (Restore-PreviousPolicy -Path $savedPath -PreviousNames $previousNames)
    }

    if ($keepSaved) {
        Show-Warning "The policy from before the import is kept: $savedPath"
    }
    else {
        Remove-Item -LiteralPath $savedPath -Force -ErrorAction SilentlyContinue
    }
    Write-Host ""
}

# ========================================
# Step 6: Result
# ========================================
$verified = $null
if ($verifyFail -gt 0) { $verified = $false }
elseif ($uncheckedCount -eq 0 -and $passCount -gt 0) { $verified = $true }

$suffix = if ($uncheckedCount -gt 0) { "($uncheckedCount could not be verified: no rule_names.txt)" } else { "" }

return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Firewall Rule Import Results" -MessageSuffix $suffix -Verified $verified)
