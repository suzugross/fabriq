# ========================================
# User Profile Deletion Script
# ========================================
# Deletes the user profiles specified in profile_list.csv. Uses
# Win32_UserProfile (WMI) to unregister a profile from Windows, and removes
# the folder itself when Windows has no record of it or leaves it behind.
#
# NOTES:
# - Administrator privileges required.
# - A row stands for the folder C:\Users\<UserName> AND for the profile of
#   the local account <UserName>. They differ when the folder name was
#   already taken at the first sign-in: Windows then creates
#   <UserName>.<PC name>. The account is matched by SID, because
#   <UserName>.<something> can also belong to a domain user of that name.
# - Shared folders (Public, Default, ...), links and profiles in use are
#   never deleted and are reported as Error.
# ========================================

# Check Administrator Privileges
if (-not (Test-AdminPrivilege)) {
    Show-Error "This script requires administrator privileges."
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}

Write-Host ""
Show-Separator
Write-Host "User Profile Deletion" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# Folders in C:\Users that belong to Windows, not to a user. "All Users" is a
# link to C:\ProgramData; new users get a copy of "Default".
$SHARED_FOLDERS = 'Public', 'Default', 'Default User', 'All Users'


# ========================================
# Local Helper Functions
# ========================================

function Get-ProfileRecord {
    # Every profile that Windows knows. Throws when the list cannot be read:
    # without it, a registered profile would look like a leftover folder.
    foreach ($p in @(Get-CimInstance Win32_UserProfile -ErrorAction Stop)) {
        [PSCustomObject]@{
            Sid     = [string]$p.SID
            Path    = "$($p.LocalPath)".TrimEnd('\')
            Loaded  = [bool]$p.Loaded
            Special = [bool]$p.Special
            Cim     = $p
        }
    }
}

function Resolve-ProfileTarget {
    param([string]$UserName, [object[]]$Records, [string]$UsersBase)
    # Decides what a CSV row stands for. Reads only.
    #   Action  : Delete / Absent / Blocked
    #   Records : profile records to remove
    #   Paths   : folders that must be gone afterwards
    #   Unowned : <UserName>.<something> folders that are left alone, because
    #             nothing shows that they belong to this user
    $result = [PSCustomObject]@{ Action = 'Blocked'; Reason = ''; Records = @(); Paths = @(); Unowned = @() }

    # Destructive path guard (CLAUDE.md section 8): an empty UserName would
    # stand for C:\Users itself, and '..' for C:\.
    if (-not (Test-FabriqSafePathComponent -Value $UserName)) {
        $result.Reason = "Invalid UserName (empty, '.', '..', separator, wildcard or trailing dot/space)"
        return $result
    }
    if ($UserName -in $SHARED_FOLDERS) {
        $result.Reason = "Shared Windows folder, not a user profile"
        return $result
    }

    $folder       = Join-Path $UsersBase $UserName
    $folderRecord = @($Records | Where-Object { $_.Path -eq $folder }) | Select-Object -First 1

    # Compared here and not with -Name, which accepts wildcards ("user[1]")
    $account = @(Get-LocalUser -ErrorAction Stop | Where-Object { $_.Name -eq $UserName }) | Select-Object -First 1
    $accountRecord = $null
    if ($null -ne $account) {
        $accountRecord = @($Records | Where-Object { $_.Sid -eq [string]$account.SID }) | Select-Object -First 1
    }

    if ($null -ne $folderRecord -and $null -ne $accountRecord -and $folderRecord.Sid -ne $accountRecord.Sid) {
        $result.Reason = "$folder belongs to another user; the profile of $UserName is $($accountRecord.Path)"
        return $result
    }

    $records = @(@($folderRecord, $accountRecord) | Where-Object { $null -ne $_ } | Select-Object -First 1)
    $paths   = @(@($folder) + @($records | ForEach-Object { $_.Path }) | Where-Object { $_ } | Select-Object -Unique)

    foreach ($record in $records) {
        if ($record.Special) { $result.Reason = "Windows system profile"; return $result }
        if ($record.Loaded)  { $result.Reason = "The profile is in use (signed in, or a restart is needed): $($record.Path)"; return $result }
    }
    foreach ($path in $paths) {
        # Everything that gets deleted is a direct child of C:\Users
        if ((Split-Path -Path $path -Parent) -ne $UsersBase -or
            -not (Test-FabriqSafePathComponent -Value (Split-Path -Path $path -Leaf)) -or
            (Split-Path -Path $path -Leaf) -in $SHARED_FOLDERS) {
            $result.Reason = "Not a user folder in ${UsersBase}: $path"
            return $result
        }
        $item = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
        if ($null -ne $item -and ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) {
            $result.Reason = "Link to another folder: $path"
            return $result
        }
    }

    $existing = @($paths | Where-Object { Test-Path -LiteralPath $_ })
    $result.Records = $records
    $result.Paths   = $paths
    $result.Action  = if ($records.Count -gt 0 -or $existing.Count -gt 0) { 'Delete' } else { 'Absent' }
    $result.Unowned = @(Get-ChildItem -LiteralPath $UsersBase -Directory -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name.StartsWith("$UserName.", [System.StringComparison]::OrdinalIgnoreCase) -and $_.FullName -notin $paths } |
        ForEach-Object { $_.Name })
    return $result
}


# ========================================
# Step 1: CSV load
# ========================================
$csvPath = Join-Path $PSScriptRoot "profile_list.csv"

$profileList = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "UserName")

if ($null -eq $profileList) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load profile_list.csv")
}
if ($profileList.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries in profile_list.csv")
}


# ========================================
# Step 2: Pre-flight check
# ========================================
$usersBase = Join-Path $env:SystemDrive "Users"

if (-not (Test-Path -LiteralPath $usersBase)) {
    Show-Error "Users directory not found: $usersBase"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Users directory not found: $usersBase")
}

try {
    $records = @(Get-ProfileRecord)
    $rows = @(foreach ($entry in $profileList) {
        [PSCustomObject]@{
            UserName = [string]$entry.UserName
            Name     = if ($entry.Description) { $entry.Description } else { $entry.UserName }
            Target   = Resolve-ProfileTarget -UserName $entry.UserName -Records $records -UsersBase $usersBase
        }
    })
}
catch {
    Show-Error "Cannot read the user profiles of this PC: $_"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Cannot read the user profiles of this PC: $_")
}


# ========================================
# Step 3: Pre-execution display
# ========================================
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Profiles to Delete" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

foreach ($row in $rows) {
    switch ($row.Target.Action) {
        'Blocked' {
            Write-Host "  [BLOCKED] $($row.Name)" -ForegroundColor Red
            Write-Host "    UserName: '$($row.UserName)'" -ForegroundColor DarkGray
            Write-Host "    Reason: $($row.Target.Reason) - will be recorded as Fail" -ForegroundColor Red
        }
        'Absent' {
            Write-Host "  [SKIP]   $($row.Name)" -ForegroundColor DarkGray
            Write-Host "    Path: $($row.Target.Paths -join ', ')  (not found)" -ForegroundColor DarkGray
        }
        default {
            Write-Host "  [APPLY]  $($row.Name)" -ForegroundColor Yellow
            foreach ($path in $row.Target.Paths) {
                $note = if (Test-Path -LiteralPath $path) { "" } else { "  (no folder)" }
                Write-Host "    Path: $path$note" -ForegroundColor DarkGray
            }
        }
    }
    Write-Host ""
}

Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""


# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Delete the listed user profiles?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Deletion loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0
$verifyPass   = 0
$verifyFail   = 0
$unowned      = @()

foreach ($row in $rows) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Deleting Profile: $($row.Name)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    try {
        # Read again: the user can have signed in since the list was shown,
        # and an earlier row can have deleted the same profile.
        $target = Resolve-ProfileTarget -UserName $row.UserName -Records @(Get-ProfileRecord) -UsersBase $usersBase

        if ($target.Action -eq 'Blocked') {
            Show-Error "Blocked: UserName '$($row.UserName)' ($($target.Reason))"
            $failCount++
            $verifyFail++
            Write-Host ""
            continue
        }

        foreach ($name in $target.Unowned) {
            Show-Warning "Not deleted: $(Join-Path $usersBase $name) (cannot tell whether it belongs to $($row.UserName))"
            if ($name -notin $unowned) { $unowned += $name }
        }

        if ($target.Action -eq 'Absent') {
            Show-Skip "Profile not found: $($target.Paths -join ', ')"
            $skipCount++
            $verifyPass++
            Write-Host ""
            continue
        }

        # Stage 1: WMI deletion (properly unregisters the profile from Windows)
        foreach ($record in $target.Records) {
            Show-Info "Path: $($record.Path)"
            $record.Cim | Remove-CimInstance -ErrorAction Stop
            Show-Info "WMI profile record removed"
        }

        # Stage 2: Folder removal (no record, or WMI left the folder)
        foreach ($path in $target.Paths) {
            if (Test-Path -LiteralPath $path) {
                Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
                Show-Info "Profile folder removed: $path"
            }
        }

        Show-Success "Deleted profile: $($row.Name)"
        $successCount++

        # Post-apply verification: folders gone AND no WMI profile record
        $remaining = @($target.Paths | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { "folder still present: $_" })
        $sids = @($target.Records | ForEach-Object { $_.Sid })
        $remaining += @(Get-ProfileRecord | Where-Object { $_.Path -in $target.Paths -or $_.Sid -in $sids } |
            ForEach-Object { "WMI record still present: $($_.Path)" })
        if ($remaining.Count -eq 0) {
            $verifyPass++
        }
        else {
            Show-Warning "Verification mismatch: profile '$($row.Name)' ($($remaining -join '; '))"
            $verifyFail++
        }
    }
    catch {
        Show-Error "Failed to delete profile '$($row.Name)': $_"
        $failCount++
        $verifyFail++
    }

    Write-Host ""
}


# ========================================
# Step 6: Result
# ========================================
$suffix = if ($unowned.Count -gt 0) { "(not deleted, owner unknown: $($unowned -join ', '))" } else { "" }
$verified = if (($verifyPass + $verifyFail) -gt 0) { ($verifyFail -eq 0) } else { $null }
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount -Verified $verified `
    -Title "Profile Deletion Results" -MessageSuffix $suffix)
