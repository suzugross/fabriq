# ========================================
# ACL Hybrid Backup Script
# ========================================
# Backs up directory ACLs using a hybrid approach:
# 1. Full recursive icacls /save /T for the entire tree
# 2. One extra file per subdirectory with inheritance disabled
#
# The new backup is made in a work folder and replaces the old one only when
# every item was saved.
#
# [NOTES]
# - Administrator privileges required
# - Symbolic links and junctions, and what they point to, are left out
# - Backup files are stored under backup/{Id}_{SafeName}/
# ========================================

Write-Host ""
Show-Separator
Write-Host "ACL Hybrid Backup" -ForegroundColor Cyan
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


# ========================================
# Step 3: Pre-execution display (dry-run)
# ========================================
$backupBaseDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup") -ForWrite
$plan = @(Get-AclRowPlan -Items $enabledItems -BackupBase $backupBaseDir)

Write-Host "========================================" -ForegroundColor Yellow
Write-Host "ACL Backup Targets" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

foreach ($row in $plan) {
    if ($row.State -eq 'Blocked') {
        Write-Host "  [BLOCKED] $($row.DisplayName)" -ForegroundColor Red
        Write-Host "    $($row.Reason)" -ForegroundColor DarkGray
    }
    elseif ($row.State -eq 'Absent') {
        Write-Host "  [NOT FOUND] $($row.DisplayName)" -ForegroundColor Red
        Write-Host "    Path: $($row.Path)" -ForegroundColor DarkGray
    }
    else {
        $label = if ($row.BackupExists) { "[OVERWRITE]" } else { "[NEW]" }
        $color = if ($row.BackupExists) { "Yellow" } else { "Green" }
        Write-Host "  $label $($row.DisplayName)" -ForegroundColor $color
        Write-Host "    Path: $($row.Path)" -ForegroundColor DarkGray
        Write-Host "    Backup: $($row.BackupDir)" -ForegroundColor DarkGray
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""


# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Execute ACL backup for the above targets?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Execution loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0

$workBase     = Join-Path $backupBaseDir ".work"
$previousBase = Join-Path $backupBaseDir ".previous"

foreach ($row in $plan) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Backing up: $($row.DisplayName)" -ForegroundColor Cyan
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
    $name = $row.BackupName
    try {
        Repair-AclBackup -BackupBase $backupBaseDir -Name $name

        # Phase A: List the folder first, so that the work files are not in it
        Show-Info "Listing the folder..."
        $tree = Get-AclTree -Target $target
        Show-Info "Items: $($tree.Items.Count), links left out: $($tree.Links.Count)"

        # Phase B: Full tree backup into the work folder
        Remove-AclWorkFolder -Base $workBase -Name $name
        $workDir = Join-Path $workBase $name
        $individualDir = Join-Path $workDir "individual"
        New-Item -ItemType Directory -Path $individualDir -Force -ErrorAction Stop | Out-Null

        Show-Info "Phase 1: Full tree backup..."
        $fullFile = Join-Path $workDir "_full_acl.txt"
        $saved = Save-AclTree -Target $target -Tree $tree -TempFile $fullFile
        if ($saved.Missing.Count -gt 0) {
            Show-Error "Could not read $($saved.Missing.Count) item(s):"
            Show-AclItemList -Target $target -Keys $saved.Missing
            throw "The backup is not complete, so it was not kept. An earlier backup is unchanged."
        }
        Write-AclFile -Path $fullFile -Prefix $target.Prefix -Entries $saved.Entries -Keys $saved.Keys

        # Phase C: One file per subdirectory with inheritance disabled
        $groups = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($key in $saved.Keys) {
            if ($key -and $tree.Items[$key] -and (Get-ComparableSddl $saved.Entries[$key]).StartsWith('D:P')) {
                $groups[$key] = New-Object 'System.Collections.Generic.List[string]'
            }
        }
        if ($groups.Count -gt 0) {
            foreach ($key in $saved.Keys) {
                foreach ($parent in (Get-ParentKeys $key)) {
                    if ($groups.Contains($parent)) { $groups[$parent].Add($key) }
                }
            }
        }
        $manifestEntries = @(foreach ($folder in $groups.Keys) {
            $hash = Get-PathHash $folder
            $leaf = [System.IO.Path]::GetFileName($folder)
            $entries = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($key in $groups[$folder]) {
                $entries[$key.Substring($folder.Length).TrimStart('\')] = $saved.Entries[$key]
            }
            Write-AclFile -Path (Join-Path $individualDir "${hash}_acl.txt") -Prefix $leaf -Entries $entries -Keys @($entries.Keys)
            [PSCustomObject]@{
                RelativePath = $folder
                Hash         = $hash
                BackupFile   = "${hash}_acl.txt"
                Depth        = $folder.Split('\').Count
            }
        })
        Show-Info "Phase 2: $($manifestEntries.Count) subdirectories with inheritance disabled"

        # Phase D: Write manifest CSV
        $manifestPath = Join-Path $workDir "_manifest.csv"
        if ($manifestEntries.Count -gt 0) {
            $manifestEntries | Export-Csv -LiteralPath $manifestPath -NoTypeInformation -Encoding UTF8 -Force -ErrorAction Stop
        }
        else {
            "RelativePath,Hash,BackupFile,Depth" | Set-Content -LiteralPath $manifestPath -Encoding UTF8 -ErrorAction Stop
        }

        # Phase E: Replace the old backup. It stays in .previous until the
        # new one is in place, see Repair-AclBackup.
        if (Test-Path -LiteralPath $row.BackupDir) {
            New-Item -ItemType Directory -Path $previousBase -Force -ErrorAction Stop | Out-Null
            [System.IO.Directory]::Move($row.BackupDir, (Join-Path $previousBase $name))
        }
        [System.IO.Directory]::Move($workDir, $row.BackupDir)
        Repair-AclBackup -BackupBase $backupBaseDir -Name $name

        Show-Success "Completed: $($row.DisplayName) ($($saved.Keys.Count) items)"
        $successCount++
    }
    catch {
        Show-Error "Failed: $($row.DisplayName) : $_"
        $failCount++
        try { Repair-AclBackup -BackupBase $backupBaseDir -Name $name }
        catch { Show-Error "Could not put the earlier backup back: $_" }
    }
    finally {
        try { Remove-AclWorkFolder -Base $workBase -Name $name }
        catch { Show-Warning "Could not delete the work folder: $_" }
    }

    Write-Host ""
}

foreach ($folder in $workBase, $previousBase) {
    if ((Test-Path -LiteralPath $folder) -and @(Get-ChildItem -LiteralPath $folder -Force).Count -eq 0) {
        Remove-Item -LiteralPath $folder -Force -ErrorAction SilentlyContinue
    }
}


# ========================================
# Step 6: Result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "ACL Backup Results")
