# ========================================
# Registry Import (Template)
# ========================================
# Imports .reg files from the backup/ directory.
# Uses the latest backup file for each registry path
# defined in reg_list.csv.
# Copy this directory and edit reg_list.csv to create
# custom registry import modules.
#
# [NOTES]
# - reg.exe returns 0 for files that are cut off or have broken lines, so a
#   file is checked before the import and the registry is read back after it.
# - An import merges: values added after the backup stay.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Registry Import" -ForegroundColor Cyan
Show-Separator
Write-Host ""

. (Join-Path $PSScriptRoot 'lib\RegFile.ps1')

# --- CSV Loading ---
$csvPath = Join-Path $PSScriptRoot "reg_list.csv"

$items = Import-ModuleCsv -Path $csvPath -FilterEnabled -RequiredColumns @("Enabled", "RegistryPath")
if ($null -eq $items) { return (New-ModuleResult -Status "Error" -Message "Failed to load reg_list.csv") }
if ($items.Count -eq 0) { return (New-ModuleResult -Status "Skipped" -Message "No enabled entries") }

# --- Backup directory check ---
$backupDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup")
if (-not (Test-Path -LiteralPath $backupDir)) {
    Show-Error "backup/ directory not found: $backupDir"
    Show-Info "Run 'Registry Backup' first to create backup files."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "backup/ directory not found")
}

$hkcuInfo = Resolve-HkcuRoot

# --- Find and check the latest backup file for each entry ---
$importTargets = @(foreach ($item in $items) {
    $target = [PSCustomObject]@{
        KeyPath     = Resolve-RegKeyPath $item.RegistryPath
        Label       = "$($item.RegistryPath)"
        Description = $item.Description
        Backup      = $null
        BackupCount = 0
        Check       = $null
        Reason      = ''
    }
    if (-not $target.KeyPath) {
        $target.Reason = "Not a registry path: '$($target.Label)'"
        $target
        continue
    }
    $target.Label = $target.KeyPath
    try {
        $backups = @(Find-RegBackup -BackupDir $backupDir -KeyPath $target.KeyPath)
        $target.BackupCount = $backups.Count
        if ($backups.Count -eq 0) {
            $target.Reason = "No backup file found"
        }
        else {
            $target.Backup = $backups[0]
            $target.Check  = Test-RegBackup -File $backups[0].File -KeyPath $target.KeyPath
            if ($target.Check.Reason) { $target.Reason = "$($backups[0].File.Name): $($target.Check.Reason)" }
        }
    }
    catch {
        $target.Reason = "Cannot read the backup: $($_.Exception.Message)"
    }
    $target
})

# --- Display target list ---
Show-Info "Import targets: $($importTargets.Count) registry keys"
if ($hkcuInfo.Redirected) { Show-Info "HKEY_CURRENT_USER is the one of $($hkcuInfo.Label)" }
Write-Host ""

$index = 0
foreach ($target in $importTargets) {
    $index++

    if (-not $target.Reason) {
        Write-Host "  [$index] $($target.Label)  [Ready]" -ForegroundColor Green
        Write-Host "      File: $($target.Backup.File.Name) ($($target.Backup.Time.ToString('yyyy-MM-dd HH:mm:ss')))" -ForegroundColor White
        if ($target.BackupCount -gt 1) {
            Write-Host "      ($($target.BackupCount) backups available, using latest)" -ForegroundColor Gray
        }
    }
    else {
        $marker = if ($target.Backup) { "[Broken]" } elseif ($target.KeyPath) { "[Missing]" } else { "[INVALID]" }
        Write-Host "  [$index] $($target.Label)  $marker" -ForegroundColor Red
        Write-Host "      $($target.Reason)" -ForegroundColor Red
    }

    if ($target.Description) {
        Write-Host "      $($target.Description)" -ForegroundColor Gray
    }
    Write-Host ""
}

# Check if any files are available
$readyTargets = @($importTargets | Where-Object { -not $_.Reason })
if ($readyTargets.Count -eq 0) {
    Show-Error "No usable backup file for any entry"
    Show-Info "Run 'Registry Backup' first to create backup files."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "No usable backup files")
}

# --- Confirmation ---
Show-Warning "This will merge registry data into the current system."
Write-Host ""
$cancelResult = Confirm-ModuleExecution -Message "Import the above registry backups?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# --- Execute import ---
$successCount = 0
$failCount = 0
$verifyFail = 0
$total = $importTargets.Count
$current = 0

foreach ($target in $importTargets) {
    $current++

    Write-Host "[$current/$total] $($target.Label)" -ForegroundColor Cyan

    if ($target.Reason) {
        Show-Error $target.Reason
        $failCount++
        Write-Host ""
        continue
    }

    if (-not $target.Check.HasHash) {
        Show-Warning "This backup has no .sha256 file (made by an older version): a file that lost whole lines cannot be detected"
    }

    $native   = ConvertTo-NativeKeyPath -KeyPath $target.KeyPath -HkcuInfo $hkcuInfo
    $tempBase = Join-Path ([System.IO.Path]::GetTempPath()) "fabriq_reg_$([guid]::NewGuid().ToString('N'))"
    $nowFile  = "${tempBase}_now.reg"
    $copyFile = "${tempBase}_copy.reg"
    try {
        $importFile = $target.Backup.File.FullName
        if ($native -ne $target.KeyPath) {
            Convert-RegFile -Source $importFile -Destination $copyFile -From 'HKEY_CURRENT_USER' -To $hkcuInfo.RegExePath
            $importFile = $copyFile
        }
        elseif ($target.Check.Content.HasLineBreak) {
            Convert-RegFile -Source $importFile -Destination $copyFile
            $importFile = $copyFile
        }

        $run = Invoke-RegExe "import `"$importFile`""
        $imported = ($run.ExitCode -eq 0)
        if ($imported) {
            Show-Success "Imported: $($target.Backup.File.Name)"
            $successCount++
        }
        else {
            # reg.exe goes on after a key it may not write
            Show-Error "reg.exe exit code: $($run.ExitCode) $($run.Output)"
            $failCount++
        }

        # Post-apply verification: export the key again and compare. After a
        # failure this shows what is still different.
        $run = Invoke-RegExe "export `"$native`" `"$nowFile`" /y"
        $now = if ($run.ExitCode -eq 0) { Read-RegFile -Path $nowFile } else { $null }
        if ($null -eq $now) {
            Show-Warning "Verification: the key cannot be read back"
            $verifyFail++
        }
        else {
            $diff = @(Compare-RegContent -Backup $target.Check.Content -Now $now -KeyPath $target.KeyPath -NativePath $native)
            if ($diff.Count -gt 0) {
                Show-Warning "Verification: $($diff.Count) items differ from the backup"
                Show-RegKeyList -Names $diff
                $verifyFail++
            }
            elseif (-not $imported) {
                Show-Info "Everything in the backup is in the registry; only writing it again was refused"
            }
        }
    }
    catch {
        Show-Error "$($_.Exception.Message)"
        $failCount++
    }
    finally {
        foreach ($file in @($nowFile, $copyFile)) {
            if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
        }
    }

    Write-Host ""
}

# --- Summary ---
if ($successCount -gt 0) {
    Show-Warning "Some changes may require sign-out or restart to take effect."
    Write-Host ""
}
$verified = (($verifyFail + $failCount) -eq 0)
return (New-BatchResult -Success $successCount -Fail $failCount -Verified $verified -Title "Registry Import Results")
