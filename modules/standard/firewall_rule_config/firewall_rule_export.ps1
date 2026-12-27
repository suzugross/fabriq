# ========================================
# Firewall Rule Export Script
# ========================================
# [PURPOSE]
# Snapshot the current Windows Firewall policy (rules + profile state +
# logging + IPsec) to a portable .wfw file plus human-readable sidecar
# manifest files. Non-destructive.
#
# [OUTPUTS] (per snapshot directory)
#   policy.wfw        - netsh advfirewall export (restore source of truth)
#   rules_show.txt    - netsh advfirewall firewall show rule name=all verbose
#   rules.json        - Get-NetFirewallRule subset, JSON-formatted
#   profiles.json     - Get-NetFirewallProfile, JSON-formatted
#   rule_names.txt    - one rule Name per line, checked after an import
#   manifest.txt      - Hostname / OS / Rule count / Profile states / Hash
#
# An existing snapshot is never overwritten.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Firewall Rule Export" -ForegroundColor Cyan
Show-Separator
Write-Host ""

. (Join-Path $PSScriptRoot "lib\FirewallPolicy.ps1")

# ========================================
# Helper: Auto-register Import entry into firewall_rule_list.csv
# ========================================
# Append a single Import row to the CSV pointing at the freshly created
# policy.wfw, with Enabled=0 and IAcknowledgeReplace=0 (gates so it does
# not fire on the next run unless the operator explicitly turns it on).
# Encoding (UTF-8 BOM vs ANSI) and trailing-newline state are detected
# from the existing file and preserved.
function Add-ImportEntry {
    param(
        [Parameter(Mandatory)][string]$CsvPath,
        [Parameter(Mandatory)][string]$WfwAbsolutePath,
        [Parameter(Mandatory)][string]$BackupRoot,
        [string]$Segment = ''
    )

    if (-not (Test-Path -LiteralPath $CsvPath)) {
        Show-Warning "Cannot auto-register Import entry: CSV not found at $CsvPath"
        return
    }

    # Compute SourcePath: relative form when wfw lives under <module>\backup\,
    # absolute path otherwise. The Import script's Resolve-ImportSource
    # treats relative as anchored under <module>\backup\.
    $resolvedWfw  = [System.IO.Path]::GetFullPath($WfwAbsolutePath)
    $resolvedRoot = [System.IO.Path]::GetFullPath($BackupRoot).TrimEnd('\') + '\'
    if ($resolvedWfw.StartsWith($resolvedRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        $sourcePath = ($resolvedWfw.Substring($resolvedRoot.Length)) -replace '\\', '/'
    }
    else {
        $sourcePath = $resolvedWfw
    }

    # Read header to determine column order
    try {
        # Some tools write the names in quotes.
        $headerLine = Get-Content -LiteralPath $CsvPath -TotalCount 1 -ErrorAction Stop
        $columns = @($headerLine -split ',' | ForEach-Object { $_.Trim().Trim('"') })
    }
    catch {
        Show-Warning "Cannot auto-register Import entry: failed to read CSV header: $_"
        return
    }

    # Detect encoding from BOM and trailing-newline state from raw bytes
    $bytes = [System.IO.File]::ReadAllBytes($CsvPath)
    $hasBom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
    $encoding = if ($hasBom) { 'UTF8' } else { 'Default' }
    $endsWithNewline = $bytes.Length -gt 0 -and ($bytes[$bytes.Length - 1] -eq 0x0A -or $bytes[$bytes.Length - 1] -eq 0x0D)

    # Build the row by column name; unknown columns become empty
    $description = "Auto-registered from Export at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    $values = @{
        'Enabled'             = '0'
        'Mode'                = 'Import'
        'SourcePath'          = $sourcePath
        'DestinationPath'     = ''
        'IAcknowledgeReplace' = '0'
        'Description'         = $description
        'Segment'             = $Segment
    }

    $fields = foreach ($col in $columns) {
        $v = if ($values.ContainsKey($col)) { $values[$col] } else { '' }
        if ($null -eq $v) { $v = '' }
        if ($v -match '[",\r\n]') {
            '"' + ($v -replace '"', '""') + '"'
        } else {
            $v
        }
    }
    $newLine = $fields -join ','

    try {
        $valueToAppend = if ($endsWithNewline) { $newLine } else { "`r`n$newLine" }
        Add-Content -LiteralPath $CsvPath -Value $valueToAppend -Encoding $encoding -ErrorAction Stop
        Show-Info "Auto-registered Import entry: $sourcePath"
    }
    catch {
        Show-Warning "Failed to auto-register Import entry (continuing): $_"
    }
}

# ========================================
# Helper: Choose the snapshot folder
# ========================================
# netsh does not overwrite a file. When the folder already has a snapshot
# (a second run, or another computer that saves to the same share), a new
# folder is used, so that the earlier snapshot stays as it is.
function Get-SnapshotFolder {
    param([string]$Destination, [string]$BackupRoot, [string]$Timestamp, $Taken)

    if ([string]::IsNullOrWhiteSpace($Destination)) {
        $folder = Join-Path $BackupRoot $Timestamp
        $next = $folder
    }
    else {
        $Destination = $Destination.Trim()
        if ($Destination -match '^([A-Za-z]:[\\/]|[\\/]{2})') { $folder = $Destination }
        elseif ([System.IO.Path]::IsPathRooted($Destination)) { throw "Not a full path: $Destination" }
        else { $folder = Join-Path $BackupRoot $Destination }
        $folder = [System.IO.Path]::GetFullPath($folder)
        $next = Join-Path $folder "$($env:COMPUTERNAME)_$Timestamp"
    }

    # The folder, then the name with computer and time, then _2, _3 ...
    $candidate = $folder
    $number = 1
    while ($Taken.Contains($candidate.TrimEnd('\')) -or
        (Test-Path -LiteralPath ([System.IO.Path]::Combine($candidate, 'policy.wfw')))) {
        if ($candidate -eq $folder -and $next -ne $folder) { $candidate = $next }
        else {
            $number++
            $candidate = "$($next)_$number"
        }
    }
    [void]$Taken.Add($candidate.TrimEnd('\'))
    return $candidate
}

# ========================================
# Step 0: Privilege Check
# ========================================
if (-not (Test-AdminPrivilege)) {
    Show-Error "Administrator privileges are required for netsh advfirewall export."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}

# ========================================
# Step 1: Load CSV
# ========================================
$csvPath = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "firewall_rule_list.csv")

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "Mode", "SourcePath", "DestinationPath", "IAcknowledgeReplace")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load firewall_rule_list.csv")
}

$selection = Select-FirewallRows -Items $enabledItems -Mode 'Export'
$exportItems = $selection.Rows
$failCount = $selection.BadCount
if ($exportItems.Count -eq 0) {
    if ($failCount -gt 0) {
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Unknown Mode in $failCount row(s), no Export entries")
    }
    Show-Skip "No enabled Export entries"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No enabled Export entries")
}

# ========================================
# Step 2: Resolve Destinations
# ========================================
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$defaultBackupRoot = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup") -ForWrite

$plans = @()
$taken = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($item in $exportItems) {
    $desc = if ($item.Description) { $item.Description } else { "Firewall snapshot" }
    try {
        $dest = Get-SnapshotFolder -Destination $item.DestinationPath -BackupRoot $defaultBackupRoot `
            -Timestamp $timestamp -Taken $taken
    }
    catch {
        Show-Error "[REJECTED] $desc : cannot use DestinationPath: $($_.Exception.Message)"
        $failCount++
        continue
    }
    $plans += [PSCustomObject]@{
        Description = $desc
        Destination = $dest
        Segment     = if ($null -ne $item.PSObject.Properties['Segment']) { $item.Segment } else { '' }
    }
}

if ($plans.Count -eq 0) {
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "All Export entries were rejected ($failCount)")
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

Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Planned Snapshots" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Hostname           : $env:COMPUTERNAME" -ForegroundColor White
Write-Host "  Current rule count : $currentRuleCount" -ForegroundColor White
Write-Host ""

foreach ($plan in $plans) {
    Write-Host "  [APPLY] $($plan.Description)" -ForegroundColor Yellow
    Write-Host "    Destination: $($plan.Destination)" -ForegroundColor DarkGray
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Export the firewall policy to the above destination(s)?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Step 5: Apply
# ========================================
$successCount = 0
$skipCount    = 0
$verifyExpectations = @()

foreach ($plan in $plans) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Exporting: $($plan.Description)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    try {
        if (-not (Test-Path -LiteralPath $plan.Destination)) {
            New-Item -Path $plan.Destination -ItemType Directory -Force | Out-Null
        }

        $wfwPath      = Join-Path $plan.Destination "policy.wfw"
        $showPath     = Join-Path $plan.Destination "rules_show.txt"
        $rulesJson    = Join-Path $plan.Destination "rules.json"
        $profilesJson = Join-Path $plan.Destination "profiles.json"
        $manifestPath = Join-Path $plan.Destination "manifest.txt"

        # Windows adds and removes rules on its own. A rule that came or went
        # while netsh was running may not be in the file, so only the names
        # seen both before and after are recorded for the check after import.
        $namesBefore = New-Object 'System.Collections.Generic.HashSet[string]' (
            [string[]]@(Get-FirewallRuleNames), [System.StringComparer]::OrdinalIgnoreCase)

        # 1) netsh export -> policy.wfw
        $netshOutput = Invoke-NetshCapture -Arguments @('advfirewall', 'export', $wfwPath)
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $wfwPath)) {
            throw "netsh advfirewall export failed (exit=$LASTEXITCODE): $netshOutput"
        }

        # 2) netsh show rule -> rules_show.txt (audit trail)
        $showOutput = Invoke-NetshCapture -Arguments @('advfirewall', 'firewall', 'show', 'rule', 'name=all', 'verbose')
        Set-Content -LiteralPath $showPath -Value $showOutput -Encoding UTF8

        # 3) Get-NetFirewallRule -> rules.json (curated property subset to avoid CIM bloat)
        $rulesArray = @(Get-NetFirewallRule -ErrorAction Stop)
        try {
            $rulesArray |
                Select-Object DisplayName, Name, Description, Group, Enabled, Profile, `
                              Direction, Action, EdgeTraversalPolicy, LooseSourceMapping, `
                              LocalOnlyMapping, Owner, PolicyStoreSource, PolicyStoreSourceType |
                ConvertTo-Json -Depth 5 |
                Set-Content -LiteralPath $rulesJson -Encoding UTF8
        }
        catch {
            Show-Warning "rules.json generation failed (continuing): $_"
        }

        # 4) Get-NetFirewallProfile -> profiles.json
        $profilesArray = @(Get-NetFirewallProfile -ErrorAction Stop)
        try {
            $profilesArray | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $profilesJson -Encoding UTF8
        }
        catch {
            Show-Warning "profiles.json generation failed (continuing): $_"
        }

        # 5) rule_names.txt - one Name per line, used by Import for
        #    Name-set containment verification (robust against Windows'
        #    background dynamic rule add/remove activity that makes rule
        #    counts noisy across snapshot/restore boundaries).
        $namesPath = Join-Path $plan.Destination "rule_names.txt"
        $names = @($rulesArray | ForEach-Object { $_.Name } | Where-Object { $namesBefore.Contains($_) })
        try {
            $names | Set-Content -LiteralPath $namesPath -Encoding UTF8
        }
        catch {
            Show-Warning "rule_names.txt generation failed (continuing): $_"
        }

        # 6) manifest.txt
        $wfwHash = (Get-FileHash -LiteralPath $wfwPath -Algorithm SHA256).Hash
        $wfwSize = (Get-Item -LiteralPath $wfwPath).Length
        $osCaption = (Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).Caption
        $osVersion = [System.Environment]::OSVersion.Version.ToString()
        $profileLines = $profilesArray | ForEach-Object {
            "  $($_.Name): Enabled=$($_.Enabled), DefaultInbound=$($_.DefaultInboundAction), DefaultOutbound=$($_.DefaultOutboundAction), LogAllowed=$($_.LogAllowed), LogBlocked=$($_.LogBlocked)"
        }
        $manifest = @(
            "Fabriq Firewall Snapshot Manifest"
            "Timestamp        : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz')"
            "Hostname         : $env:COMPUTERNAME"
            "OS Caption       : $osCaption"
            "OS Version       : $osVersion"
            "Rule Count       : $($rulesArray.Count)"
            "WFW File         : policy.wfw"
            "WFW Size (bytes) : $wfwSize"
            "WFW SHA256       : $wfwHash"
            "Names File       : rule_names.txt"
            "Profile States   :"
        ) + $profileLines
        Set-Content -LiteralPath $manifestPath -Value $manifest -Encoding UTF8

        Show-Success "Snapshot saved: $($plan.Destination)"
        Write-Host "  policy.wfw size : $wfwSize bytes" -ForegroundColor DarkGray
        Write-Host "  rule count      : $($rulesArray.Count)" -ForegroundColor DarkGray
        $successCount++

        $verifyExpectations += [PSCustomObject]@{
            Description   = $plan.Description
            WfwPath       = $wfwPath
            ManifestPath  = $manifestPath
            NamesPath     = $namesPath
            ExpectedRules = $names.Count
        }

        # Auto-register Import entry into firewall_rule_list.csv (Enabled=0)
        Add-ImportEntry -CsvPath $csvPath -WfwAbsolutePath $wfwPath `
            -BackupRoot $defaultBackupRoot -Segment $plan.Segment
    }
    catch {
        Show-Error "Export failed for '$($plan.Description)': $_"
        $failCount++
    }

    Write-Host ""
}

# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
$verified = $null
if ($verifyExpectations.Count -gt 0) {
    Show-Info "Verifying exported snapshots..."
    Write-Host ""

    $verifyPass = 0
    $verifyFail = 0
    $minSize = 1024  # heuristic: a healthy .wfw is far larger than 1KB

    # Note: we deliberately do NOT compare a fresh Get-NetFirewallRule count
    # to the recorded rule count here. Windows' background services (mpssvc /
    # AppX / GPO) add and remove rules on their own schedule, so a delta
    # between snapshot time and verify time (a few hundred ms later) is noise,
    # not a real failure. File integrity + Names file line-count consistency
    # is sufficient evidence that the export captured a coherent snapshot.

    foreach ($exp in $verifyExpectations) {
        $reasons = @()

        if (-not (Test-Path -LiteralPath $exp.WfwPath)) {
            $reasons += "wfw missing"
        }
        else {
            $size = (Get-Item -LiteralPath $exp.WfwPath).Length
            if ($size -lt $minSize) {
                $reasons += "wfw too small ($size bytes)"
            }
        }

        if (-not (Test-Path -LiteralPath $exp.ManifestPath)) {
            $reasons += "manifest missing"
        }

        if (-not (Test-Path -LiteralPath $exp.NamesPath)) {
            $reasons += "rule_names.txt missing"
        }
        else {
            $namesLines = @(Get-Content -LiteralPath $exp.NamesPath -Encoding UTF8 | Where-Object { $_.Trim() -ne '' })
            if ($namesLines.Count -ne $exp.ExpectedRules) {
                $reasons += "rule_names.txt line count ($($namesLines.Count)) != recorded name count ($($exp.ExpectedRules))"
            }
        }

        if ($reasons.Count -eq 0) {
            Write-Host "  [VERIFIED] $($exp.Description)" -ForegroundColor Green
            $verifyPass++
        }
        else {
            Write-Host "  [VERIFY FAILED] $($exp.Description) : $($reasons -join '; ')" -ForegroundColor Red
            $verifyFail++
        }
    }

    Write-Host ""
    $verified = ($verifyFail -eq 0)
}

# ========================================
# Step 6: Result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Firewall Rule Export Results" -Verified $verified)
