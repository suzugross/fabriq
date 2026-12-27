# ========================================
# ACL Hybrid Restore Script
# ========================================
# Restores directory ACLs using a hybrid approach:
# 1. Full restore from icacls /restore (bulk ACLs)
# 2. Individual overrides for non-inherited subdirectories (shallow-to-deep)
#
# After that the ACLs are saved again and compared with the backup, item by
# item (Post-Apply Verification).
#
# [NOTES]
# - Administrator privileges required
# - Requires prior backup from ACL Backup module
# - Restore order: full tree first, then individual overrides (shallow to deep)
# - Symbolic links and junctions, and what they point to, are not changed
# ========================================

Write-Host ""
Show-Separator
Write-Host "ACL Hybrid Restore" -ForegroundColor Cyan
Show-Separator
Write-Host ""


# ========================================
# Shared library
# ========================================
. (Join-Path $PSScriptRoot "lib\AclFile.ps1")


# ========================================
# Step 1: CSV reading
# ========================================
$csvPath = Join-Path $PSScriptRoot "acl_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "Id", "TargetPath")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load acl_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}

# Expand environment variables in TargetPath
foreach ($item in $enabledItems) {
    $item.TargetPath = Expand-UserEnvironmentVariables $item.TargetPath
}


# ========================================
# Step 2: Pre-flight check
# ========================================
if (-not (Test-AdminPrivilege)) {
    Show-Error "Administrator privileges are required."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Administrator privileges required")
}

$icaclsCmd = Get-Command "icacls.exe" -ErrorAction SilentlyContinue
if (-not $icaclsCmd) {
    Show-Error "icacls.exe not found on this system."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "icacls.exe not found")
}

$backupBaseDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup")
if (-not (Test-Path -LiteralPath $backupBaseDir)) {
    Show-Error "Backup directory not found: $backupBaseDir"
    Show-Info "Run 'ACL Backup' first to create a backup."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Backup directory not found. Run ACL Backup first.")
}


# ========================================
# Step 3: Pre-execution display (dry-run)
# ========================================
$plan = @(Get-AclRowPlan -Items $enabledItems -BackupBase $backupBaseDir -RequireBackup)

Write-Host "========================================" -ForegroundColor Yellow
Write-Host "ACL Restore Targets" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

foreach ($row in $plan) {
    if ($row.State -eq 'Blocked') {
        Write-Host "  [BLOCKED] $($row.DisplayName)" -ForegroundColor Red
        Write-Host "    $($row.Reason)" -ForegroundColor DarkGray
    }
    elseif ($row.State -eq 'Absent') {
        Write-Host "  [TARGET NOT FOUND] $($row.DisplayName)" -ForegroundColor Red
        Write-Host "    Path: $($row.Path)" -ForegroundColor DarkGray
    }
    else {
        Write-Host "  [RESTORE] $($row.DisplayName)" -ForegroundColor Yellow
        Write-Host "    Path: $($row.Path)" -ForegroundColor DarkGray
        Write-Host "    Backup: $($row.BackupDir)" -ForegroundColor DarkGray
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

Show-Warning "This will OVERWRITE current ACL settings on the target directories."
Write-Host ""


# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Restore ACL settings from backup?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Execution loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0
$goneCount    = 0

$tempBase = [System.IO.Path]::GetTempPath()

foreach ($row in $plan) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Restoring: $($row.DisplayName)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    if ($row.State -eq 'Blocked') {
        Show-Error $row.Reason
        Write-Host ""
        $failCount++
        continue
    }
    if ($row.State -eq 'Absent') {
        Show-Skip $row.Reason
        Write-Host ""
        $skipCount++
        continue
    }

    $target = $row.Target
    $tempName = "fabriq_acl_$([guid]::NewGuid().ToString('N'))"
    try {
        Repair-AclBackup -BackupBase $backupBaseDir -Name $row.BackupName
        $backup = Read-AclFile -Path (Join-Path $row.BackupDir "_full_acl.txt") -Prefix $target.Prefix
        if ($backup.Count -eq 0) { throw "The backup file has no entries for this folder" }

        $tempDir = Join-Path $tempBase $tempName
        New-Item -ItemType Directory -Path $tempDir -ErrorAction Stop | Out-Null
        $tempFile = Join-Path $tempDir "acl.txt"

        # Phase A: Full tree restore. Only items that are there now and are
        # not behind a link go into the file. Restoring a folder can make its
        # contents readable again, so repeat until nothing new shows up.
        Show-Info "Phase 1: Full tree restore..."
        $done = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        while ($true) {
            $tree = Get-AclTree -Target $target
            $keys = @(foreach ($key in $backup.Keys) { if ($tree.Items.ContainsKey($key) -and $done.Add($key)) { $key } })
            if ($keys.Count -eq 0) { break }
            Write-AclFile -Path $tempFile -Prefix $target.Prefix -Entries $backup -Keys $keys
            Invoke-Icacls "`"$($target.RestoreArg)`" /restore `"$tempFile`" /C /Q"
        }

        # Phase B: Individual overrides (shallow-to-deep order)
        $manifestPath = Join-Path $row.BackupDir "_manifest.csv"
        $manifest = @()
        if (Test-Path -LiteralPath $manifestPath) {
            $manifest = @(Import-Csv -LiteralPath $manifestPath -Encoding UTF8 -ErrorAction Stop |
                Where-Object { $_.RelativePath -and $tree.Items.ContainsKey($_.RelativePath) } |
                Sort-Object { [int]$_.Depth })
        }
        else { Show-Warning "Manifest not found. Skipping individual overrides." }

        Show-Info "Phase 2: $($manifest.Count) individual overrides..."
        foreach ($entry in $manifest) {
            $file = Join-Path $row.BackupDir "individual\$($entry.BackupFile)"
            $folder = Get-AclTarget -Path ([System.IO.Path]::Combine($target.Path, $entry.RelativePath))
            $entries = Read-AclFile -Path $file -Prefix $folder.Prefix
            $keys = @(foreach ($key in $entries.Keys) {
                if ($tree.Items.ContainsKey("$($entry.RelativePath)\$key".TrimEnd('\'))) { $key }
            })
            if ($keys.Count -eq 0) { continue }
            Write-AclFile -Path $tempFile -Prefix $folder.Prefix -Entries $entries -Keys $keys
            Invoke-Icacls "`"$($folder.RestoreArg)`" /restore `"$tempFile`" /C /Q"
        }

        # ----------------------------------------
        # Step 5.5: Post-Apply Verification
        # ----------------------------------------
        Show-Info "Comparing the folder with the backup..."
        $now = Save-AclTree -Target $target -Tree $tree -TempFile $tempFile
        $bad = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($key in $now.Missing) { [void]$bad.Add($key) }
        $gone = @(foreach ($key in $backup.Keys) {
            if ($tree.Items.ContainsKey($key)) {
                if ((Get-ComparableSddl $backup[$key]) -cne (Get-ComparableSddl $now.Entries[$key])) { [void]$bad.Add($key) }
            }
            elseif (-not (Test-AclKeyUnder $key $tree.Links) -and -not (Test-AclKeyUnder $key $tree.Unreadable)) { $key }
        })
        $added = @(foreach ($key in $tree.Items.Keys) { if (-not $backup.Contains($key)) { $key } })

        if ($tree.Links.Count -gt 0) { Show-Info "Links left alone: $($tree.Links.Count)" }
        if ($added.Count -gt 0) { Show-Info "Not in the backup, left alone: $($added.Count) item(s)" }
        if ($gone.Count -gt 0) {
            Show-Warning "In the backup, but no longer in the folder: $($gone.Count) item(s)"
            Show-AclItemList -Target $target -Keys $gone
            $goneCount += $gone.Count
        }

        if ($bad.Count -gt 0) {
            Show-Error "Not restored: $($bad.Count) item(s) differ from the backup or cannot be read: $($row.DisplayName)"
            Show-AclItemList -Target $target -Keys @($bad)
            $failCount++
        }
        else {
            Show-Success "Completed: $($row.DisplayName) ($($backup.Count - $gone.Count) items)"
            $successCount++
        }
    }
    catch {
        Show-Error "Failed: $($row.DisplayName) : $_"
        $failCount++
    }
    finally {
        try { Remove-AclWorkFolder -Base $tempBase -Name $tempName }
        catch { Show-Warning "Could not delete the work folder: $_" }
    }

    Write-Host ""
}


# ========================================
# Step 6: Result
# ========================================
$verified = $null
if ($failCount -gt 0 -or $goneCount -gt 0) { $verified = $false }
elseif ($successCount -gt 0) { $verified = $true }

$suffix = if ($goneCount -gt 0) { "($goneCount items in the backup are no longer in the folder)" } else { "" }

return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "ACL Restore Results" -MessageSuffix $suffix -Verified $verified)
