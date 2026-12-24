# ========================================
# Store App Removal Script
# ========================================

Show-Info "Executing Store App removal process..."
Write-Host ""

# ========================================
# Helpers
# ========================================
# Both queries throw on failure (-ErrorAction Stop): a query that fails must
# never look like "not installed".

function Get-StoreAppInstalled {
    # Packages installed for at least one user on this PC. A package that is
    # only staged belongs to no user and is left out. Bundles are not returned
    # by default, but Remove-AppxPackage -AllUsers needs them (parent package).
    param([string]$Name)

    $packages = @(Get-AppxPackage -Name $Name -AllUsers -PackageTypeFilter Main, Bundle -ErrorAction Stop)
    foreach ($package in $packages) {
        $entries = @($package.PackageUserInformation | Where-Object { $_ -and "$($_.InstallState)" -ne 'Staged' })
        if ($entries.Count -eq 0) { continue }

        $users = @(foreach ($entry in $entries) {
            $id = $entry.UserSecurityId
            if ($id.Username) { "$($id.Username)" }
            elseif ($id.Sid) { "$($id.Sid)" }
            else { 'unknown user' }
        })
        [PSCustomObject]@{
            Name            = $package.Name
            PackageFullName = $package.PackageFullName
            IsBundle        = [bool]$package.IsBundle
            Users           = $users
        }
    }
}

function Get-StoreAppProvisioned {
    param([string]$Name)
    Get-AppxProvisionedPackage -Online -ErrorAction Stop | Where-Object { $_.DisplayName -eq $Name }
}

function Format-StoreAppRemaining {
    # "MSTeams (user1, user2)"; a wildcard AppName can match several names.
    param([array]$Packages)
    $labels = foreach ($group in @($Packages | Group-Object -Property Name)) {
        $users = @($group.Group | ForEach-Object { $_.Users } | Sort-Object -Unique)
        "$($group.Name) ($($users -join ', '))"
    }
    return (@($labels) -join ', ')
}

# ========================================
# Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "storeapp_list.csv"

$appList = Import-ModuleCsv -Path $csvPath -FilterEnabled
if ($null -eq $appList) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load storeapp_list.csv")
}
if ($appList.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}

# Sort by No, tolerating malformed values: a non-numeric No must not kill
# the whole module (the removal target is AppName; No is display ordering
# only). Unparsable rows are warned once and sorted last, still processed.
$badNoRows = @($appList | Where-Object { $no = 0; -not [int]::TryParse("$($_.No)", [ref]$no) })
if ($badNoRows.Count -gt 0) {
    Show-Warning "$($badNoRows.Count) row(s) have a non-numeric No column - sorted last, still processed"
}
$appList = @($appList | Sort-Object { $no = 0; if ([int]::TryParse("$($_.No)", [ref]$no)) { $no } else { [int]::MaxValue } })
Write-Host ""

# ========================================
# List Apps to Remove
# ========================================
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Store App Removal List" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

foreach ($app in $appList) {
    Write-Host "  [$($app.No)] $($app.Description)" -ForegroundColor Yellow
    Write-Host "       $($app.AppName)" -ForegroundColor Gray
}

Write-Host ""
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

# ========================================
# Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Delete the Store Apps listed above?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Removal Process
# ========================================
# One record per app. It is counted once, after the verification.
$outcomes = @()

foreach ($app in $appList) {
    $appName = $app.AppName
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "[$($app.No)] $($app.Description) ($appName)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    $outcome = [PSCustomObject]@{ App = $app; Removed = $false; Failed = $false }
    $outcomes += $outcome

    # --- Remove AppxPackage (All Users) ---
    try {
        $installed = @(Get-StoreAppInstalled -Name $appName)
        if ($installed.Count -eq 0) {
            Show-Info "AppxPackage not installed for any user"
        }
        else {
            # Bundles first: that normally removes their main package too.
            foreach ($isBundle in @($true, $false)) {
                $targets = @($installed | Where-Object { $_.IsBundle -eq $isBundle })
                if ($targets.Count -eq 0) { continue }

                foreach ($target in $targets) {
                    try {
                        $null = Remove-AppxPackage -Package $target.PackageFullName -AllUsers -ErrorAction Stop
                    }
                    catch {
                        # The next query decides whether the removal worked.
                        Show-Warning "Remove-AppxPackage reported an error for $($target.PackageFullName): $_"
                    }
                }
                $installed = @(Get-StoreAppInstalled -Name $appName)
            }

            if ($installed.Count -eq 0) {
                Show-Success "AppxPackage removed for all users"
                $outcome.Removed = $true
            }
        }
    }
    catch {
        Show-Error "Failed to query AppxPackage: $_"
        $outcome.Failed = $true
        Write-Host ""
        continue
    }

    if ($installed.Count -gt 0) {
        # Deprovisioned but still installed for a user is the state that makes
        # Sysprep fail, so the provisioned package must stay as well.
        Show-Error "AppxPackage still installed: $(Format-StoreAppRemaining -Packages $installed)"
        Show-Info "ProvisionedPackage kept"
        $outcome.Failed = $true
        Write-Host ""
        continue
    }

    # --- Remove AppxProvisionedPackage (Provisioned) ---
    try {
        $provisioned = @(Get-StoreAppProvisioned -Name $appName)
    }
    catch {
        Show-Error "Failed to query ProvisionedPackage: $_"
        $outcome.Failed = $true
        Write-Host ""
        continue
    }

    if ($provisioned.Count -eq 0) {
        Show-Info "ProvisionedPackage not installed"
    }
    foreach ($package in $provisioned) {
        try {
            $null = Remove-AppxProvisionedPackage -Online -PackageName $package.PackageName -ErrorAction Stop
            Show-Success "ProvisionedPackage removed"
            $outcome.Removed = $true
        }
        catch {
            Show-Error "Failed to remove ProvisionedPackage: $_"
            $outcome.Failed = $true
        }
    }

    Write-Host ""
}

# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
Show-Info "Verifying removed apps..."
Write-Host ""

$verified = $true
$remaining = @()
$unchecked = @()

foreach ($outcome in $outcomes) {
    $appName = $outcome.App.AppName
    $displayName = $outcome.App.Description

    try {
        $installed = @(Get-StoreAppInstalled -Name $appName)
        $provisioned = @(Get-StoreAppProvisioned -Name $appName)
    }
    catch {
        Write-Host "  [VERIFY FAILED] $displayName (query failed: $_)" -ForegroundColor Red
        $unchecked += $appName
        $outcome.Failed = $true
        $verified = $false
        continue
    }

    $left = @()
    if ($installed.Count -gt 0) { $left += Format-StoreAppRemaining -Packages $installed }
    if ($provisioned.Count -gt 0) { $left += "$appName (provisioned)" }

    if ($left.Count -eq 0) {
        Write-Host "  [VERIFIED] $displayName (not installed)" -ForegroundColor Green
    }
    else {
        Write-Host "  [VERIFY FAILED] $displayName (still: $($left -join ', '))" -ForegroundColor Red
        $remaining += $left
        $outcome.Failed = $true
        $verified = $false
    }
}

Write-Host ""

# ========================================
# Result Summary
# ========================================
$failCount = @($outcomes | Where-Object { $_.Failed }).Count
$successCount = @($outcomes | Where-Object { -not $_.Failed -and $_.Removed }).Count
$skipCount = @($outcomes | Where-Object { -not $_.Failed -and -not $_.Removed }).Count

$notes = @()
if ($remaining.Count -gt 0) { $notes += "Remaining: $($remaining -join ', ')" }
if ($unchecked.Count -gt 0) { $notes += "Could not verify: $($unchecked -join ', ')" }
foreach ($note in $notes) { Show-Error $note }

return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount -Title "Execution Results" -MessageSuffix ($notes -join '; ') -Verified $verified)
