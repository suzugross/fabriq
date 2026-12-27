# ========================================
# Bloatware Remove Script
# ========================================
# Reads bloatware_list.csv and uninstalls the
# enabled legacy desktop applications by dynamically
# looking up UninstallString from the registry at
# runtime using DisplayName / MatchPattern.
#
# This approach eliminates version-specific path
# mismatches and CSV comma corruption issues that
# occur with static UninstallString storage.
#
# NOTES:
# - Administrator privileges are required.
# - Entries matching NoRemove=1 or SystemComponent=1
#   in the registry are automatically skipped.
# - MatchPattern supports wildcards (-like operator).
#   If omitted, DisplayName is used for exact match.
# - An app counts as removed when its registry entry is
#   gone. The exit code alone does not decide: some
#   uninstallers return another code after a success,
#   others return 0 before (or without) removing anything.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Bloatware Remove" -ForegroundColor Cyan
Show-Separator
Write-Host ""


# ========================================
# Helper: Auto-quote unquoted executable paths
# Some registry UninstallStrings omit quotes around
# paths that contain spaces. cmd.exe /c splits on
# the first space and fails to locate the binary.
# Already-quoted strings are returned unchanged.
# ========================================
function Invoke-QuoteUninstallPath {
    param([string]$CmdString)

    # Already quoted -> return as-is (covers most entries)
    if ($CmdString -match '^"') { return $CmdString }

    # Drive-rooted path: extract up to the .exe/.bat/.cmd/.msi boundary,
    # then quote the executable portion, preserving any trailing arguments.
    if ($CmdString -match '^([A-Za-z]:\\.+?\.(?:exe|bat|cmd|msi))(\s+.*)?$') {
        $exePart = $Matches[1].Trim()
        $argPart = if ($Matches[2]) { $Matches[2].Trim() } else { "" }
        if ($argPart) {
            return "`"$exePart`" $argPart"
        } else {
            return "`"$exePart`""
        }
    }

    # Not a recognized pattern (e.g. bare command name) -> return unchanged
    return $CmdString
}


. (Join-Path $PSScriptRoot 'lib\UninstallRegistry.ps1')

# How long an entry may stay after an uninstaller that returned 0. Some hand
# the work to another process and return at once.
$removalWaitSeconds = 30


# ========================================
# Helper: What one CSV row means
# ========================================
function Get-RowTarget {
    param($Item)
    $hasPattern = -not [string]::IsNullOrWhiteSpace($Item.MatchPattern)
    $search     = if ($hasPattern) { $Item.MatchPattern } else { $Item.DisplayName }
    $tooBroad   = $hasPattern -and (Test-WildcardOnly $search)
    [PSCustomObject]@{
        Label    = if ($Item.Description) { $Item.Description } else { $Item.DisplayName }
        Pattern  = $search
        TooBroad = $tooBroad
        Entries  = @(if (-not $tooBroad -and $search) { Find-UninstallEntry -Pattern $search -ExactMatch:(-not $hasPattern) })
    }
}


# ========================================
# Step 1: CSV load
# ========================================
$csvPath = Join-Path $PSScriptRoot "bloatware_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "DisplayName")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load bloatware_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}


# ========================================
# Step 2: Pre-flight check
# ========================================
if (-not (Test-AdminPrivilege)) {
    Show-Error "Administrator privileges are required to uninstall applications."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}


# ========================================
# Step 3: Pre-execution display
# ========================================
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Uninstall Targets" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

foreach ($item in $enabledItems) {
    $row = Get-RowTarget $item

    if ($row.TooBroad) {
        Write-Host "  [INVALID] $($row.Label)" -ForegroundColor Red
        Write-Host "    MatchPattern '$($row.Pattern)' would match every app" -ForegroundColor DarkGray
        Write-Host ""
        continue
    }
    if ($row.Entries.Count -eq 0) {
        Write-Host "  [NOT FOUND] $($row.Label)" -ForegroundColor DarkGray
        Write-Host "    (Not installed or already removed)" -ForegroundColor DarkGray
        Write-Host ""
        continue
    }

    foreach ($reg in $row.Entries) {
        # Safety skip flags from live registry
        if ($reg.Protected) {
            Write-Host "  [SKIP] $($reg.DisplayName)" -ForegroundColor DarkGray
            Write-Host "    Reason: $($reg.Protected)" -ForegroundColor DarkGray
            Write-Host ""
            continue
        }
        if ($reg.Scope -eq 'User') {
            Write-Host "  [USER ONLY] $($reg.DisplayName)" -ForegroundColor Yellow
            Write-Host "    Installed for the current user only; it will not be removed" -ForegroundColor DarkGray
            Write-Host ""
            continue
        }

        # Determine display method label
        $method = if (-not [string]::IsNullOrWhiteSpace($reg.QuietUninstallString)) {
            "QuietUninstall"
        } elseif ($reg.WindowsInstaller -eq "1") {
            "MSI (/qn)"
        } elseif (-not [string]::IsNullOrWhiteSpace($reg.UninstallString)) {
            "Uninstall"
        } else {
            "No uninstall string"
        }

        Write-Host "  [INSTALLED] $($reg.DisplayName)" -ForegroundColor Yellow
        Write-Host "    Publisher: $($reg.Publisher)" -ForegroundColor DarkGray
        Write-Host "    Version:   $($reg.DisplayVersion) ($($reg.Architecture))" -ForegroundColor DarkGray
        Write-Host "    Method:    $method" -ForegroundColor DarkGray
        Write-Host ""
    }
}

Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""


# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Uninstall the applications listed above?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Uninstall loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0

foreach ($item in $enabledItems) {
    # Re-scan registry (do not cache; prior uninstall may have removed entries)
    $row = Get-RowTarget $item

    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Processing: $($row.Label)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    if ($row.TooBroad) {
        Show-Error "MatchPattern '$($row.Pattern)' would match every app. Nothing was removed for this row."
        Write-Host ""
        $failCount++
        continue
    }
    if ($row.Entries.Count -eq 0) {
        Show-Skip "Not found in registry (already uninstalled or not present)"
        Write-Host ""
        $skipCount++
        continue
    }

    foreach ($reg in $row.Entries) {
        # ----------------------------------------
        # Safety skip checks (from live registry)
        # ----------------------------------------
        if ($reg.Protected) {
            Show-Skip "$($reg.DisplayName): $($reg.Protected)"
            Write-Host ""
            $skipCount++
            continue
        }
        if ($reg.Scope -eq 'User') {
            Show-Warning "$($reg.DisplayName) is installed for the current user only. This module removes apps that are installed for all users."
            Write-Host ""
            $skipCount++
            continue
        }

        # The uninstaller of an earlier entry may have removed this one too
        if (-not (Test-UninstallEntry $reg)) {
            Show-Skip "$($reg.DisplayName): Already uninstalled (registry key not found)"
            Write-Host ""
            $skipCount++
            continue
        }

        # ----------------------------------------
        # Determine uninstall method from live registry data
        # ----------------------------------------
        $useMethod = ""
        $cmdString = ""
        $msiGuid   = ""

        if (-not [string]::IsNullOrWhiteSpace($reg.QuietUninstallString)) {
            # Priority 1: QuietUninstallString
            $useMethod = "quiet"
            $cmdString = $reg.QuietUninstallString
        } elseif ($reg.WindowsInstaller -eq "1" -and -not [string]::IsNullOrWhiteSpace($reg.UninstallString)) {
            # Priority 2: MSI - extract GUID for silent uninstall
            if ($reg.UninstallString -match '\{[0-9A-Fa-f\-]+\}') {
                $useMethod = "msi"
                $msiGuid   = $Matches[0]
            } else {
                Show-Warning "MSI GUID not found in UninstallString. Falling back to standard method."
                $useMethod = "standard"
                $cmdString = $reg.UninstallString
            }
        } elseif (-not [string]::IsNullOrWhiteSpace($reg.UninstallString)) {
            # Priority 3: UninstallString as-is
            $useMethod = "standard"
            $cmdString = $reg.UninstallString
        } else {
            Show-Error "$($reg.DisplayName): No uninstall string available"
            Write-Host ""
            $failCount++
            continue
        }

        # ----------------------------------------
        # Execute uninstall
        # ----------------------------------------
        try {
            $proc = $null

            # /s with an outer pair of quotes: cmd.exe removes exactly that pair,
            # so quoted arguments in the uninstall string stay intact.
            switch ($useMethod) {
                "quiet" {
                    $cmdToRun = Invoke-QuoteUninstallPath $cmdString
                    Show-Info "Method: QuietUninstall"
                    Show-Info "Command: $cmdToRun"
                    $proc = Start-Process -FilePath "cmd.exe" `
                        -ArgumentList "/s /c `"$cmdToRun`"" `
                        -Wait -NoNewWindow -PassThru -ErrorAction Stop
                }
                "msi" {
                    $msiArgs = "/X$msiGuid /qn /norestart"
                    Show-Info "Method: MSI (/qn)"
                    Show-Info "Command: msiexec.exe $msiArgs"
                    $proc = Start-Process -FilePath "msiexec.exe" `
                        -ArgumentList $msiArgs `
                        -Wait -NoNewWindow -PassThru -ErrorAction Stop
                }
                "standard" {
                    $cmdToRun = Invoke-QuoteUninstallPath $cmdString
                    Show-Info "Method: Uninstall"
                    Show-Info "Command: $cmdToRun"
                    $proc = Start-Process -FilePath "cmd.exe" `
                        -ArgumentList "/s /c `"$cmdToRun`"" `
                        -Wait -NoNewWindow -PassThru -ErrorAction Stop
                }
            }

            # ----------------------------------------
            # Judge by the registry entry, not by the exit code
            # ----------------------------------------
            $exitCode    = $proc.ExitCode
            $needsReboot = $exitCode -in 3010, 1641
            $isLeft      = Test-UninstallEntry $reg

            if ($isLeft -and $exitCode -eq 0) {
                Show-Info "The uninstaller has ended, but the app is still registered. Waiting up to $removalWaitSeconds seconds..."
                $watch = [System.Diagnostics.Stopwatch]::StartNew()
                while ($isLeft -and $watch.Elapsed.TotalSeconds -lt $removalWaitSeconds) {
                    Start-Sleep -Seconds 1
                    $isLeft = Test-UninstallEntry $reg
                }
            }

            if ($isLeft -and -not $needsReboot) {
                Show-Error "$($reg.DisplayName) is still installed (ExitCode: $exitCode)"
                Show-Info "Check application logs for details."
                $failCount++
            }
            else {
                if ($isLeft) {
                    Show-Warning "$($reg.DisplayName) is still registered until the PC restarts (ExitCode: $exitCode)"
                }
                else {
                    Show-Success "$($reg.DisplayName) uninstalled successfully (ExitCode: $exitCode)"
                    if ($exitCode -ne 0 -and -not $needsReboot) {
                        Show-Warning "The uninstaller returned $exitCode, but the app is no longer registered."
                    }
                }
                if ($needsReboot) {
                    Show-Warning "A reboot is required to complete the uninstallation."
                }
                $successCount++
            }
        }
        catch {
            Show-Error "Failed: $($reg.DisplayName) : $_"
            $failCount++
        }

        Write-Host ""
    }
}


# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
Show-Info "Verifying uninstalled apps..."
Write-Host ""

$verifyPass = 0
$verifyFail = 0

foreach ($item in $enabledItems) {
    $row  = Get-RowTarget $item
    $left = @($row.Entries | Where-Object { -not $_.Protected })

    if ($row.TooBroad) {
        Write-Host "  [VERIFY FAILED] $($row.Label) (MatchPattern would match every app)" -ForegroundColor Red
        $verifyFail++
    } elseif ($left.Count -gt 0) {
        $names = ($left | ForEach-Object { "$($_.DisplayName) [$($_.Architecture)]" }) -join ", "
        Write-Host "  [VERIFY FAILED] $($row.Label) (still installed: $names)" -ForegroundColor Red
        $verifyFail++
    } else {
        $detail = if ($row.Entries.Count -gt 0) { "only protected entries are left" } else { "not found in registry" }
        Write-Host "  [VERIFIED] $($row.Label) ($detail)" -ForegroundColor Green
        $verifyPass++
    }
}

Write-Host ""
$verified = ($verifyFail -eq 0)


# ========================================
# Step 6: Result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Bloatware Remove Results" -Verified $verified)
