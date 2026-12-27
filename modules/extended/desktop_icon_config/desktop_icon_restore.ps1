# ========================================
# Desktop Icon Layout Restore
# ========================================
# Imports the latest desktop icon layout backup (.reg)
# from the backup/ directory to restore icon positions.
#
# [NOTES]
# - Explorer keeps the layout in memory and writes it back at sign-out and at
#   shutdown, over the imported one. So it is ended by force right after the
#   import; it starts again and reads the imported layout.
# ========================================

. (Join-Path $PSScriptRoot 'lib\IconLayout.ps1')

# Resolve logged-on user's HKCU target
$hkcuInfo = Resolve-HkcuRoot

Write-Host ""
Show-Separator
Write-Host "Desktop Icon Layout Restore" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# --- Find backup files ---
$backupDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup")

if (-not (Test-Path -LiteralPath $backupDir)) {
    Show-Error "backup/ directory not found: $backupDir"
    Show-Info "Run 'Desktop Icon Backup' first."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "backup/ directory not found")
}

$backupFiles = @(Get-IconLayoutBackup -BackupDir $backupDir)

if ($backupFiles.Count -eq 0) {
    Show-Error "No backup files found in: $backupDir"
    Show-Info "Run 'Desktop Icon Backup' first."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "No backup files found")
}

$latestBackup = $backupFiles[0].File

# --- Display backup info ---
$fileSize = $latestBackup.Length
$sizeStr = if ($fileSize -gt 1KB) {
    "{0:N1} KB" -f ($fileSize / 1KB)
} else {
    "$fileSize bytes"
}

Write-Host "  Latest backup:" -ForegroundColor White
Write-Host "    File: $($latestBackup.Name)" -ForegroundColor White
Write-Host "    Date: $($backupFiles[0].Time.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor White
Write-Host "    Size: $sizeStr" -ForegroundColor White
if ($hkcuInfo.Redirected) {
    Write-Host "  Target:       $($hkcuInfo.Label)" -ForegroundColor Magenta
}

if ($backupFiles.Count -gt 1) {
    Write-Host "    ($($backupFiles.Count) backups available, using latest)" -ForegroundColor Gray
}

Write-Host ""

# --- Show all available backups if multiple ---
if ($backupFiles.Count -gt 1) {
    Write-Host "  Available backups:" -ForegroundColor Gray
    $showCount = [Math]::Min($backupFiles.Count, 5)
    for ($i = 0; $i -lt $showCount; $i++) {
        $marker = if ($i -eq 0) { " <- Latest" } else { "" }
        Write-Host "    [$($i + 1)] $($backupFiles[$i].File.Name) ($($backupFiles[$i].Time.ToString('yyyy-MM-dd HH:mm')))$marker" -ForegroundColor DarkGray
    }
    if ($backupFiles.Count -gt 5) {
        Write-Host "    ... and $($backupFiles.Count - 5) more" -ForegroundColor DarkGray
    }
    Write-Host ""
}

# --- Check the backup before anything is written ---
# An older backup is not used instead: nobody would notice the wrong layout.
$portablePath = "HKEY_CURRENT_USER\$iconLayoutSubKey"
try {
    $backup = Read-IconLayoutFile -Path $latestBackup.FullName -KeyPath $portablePath
    $problem = $backup.Problem
}
catch { $problem = $_.Exception.Message }
if ($problem) {
    Show-Error "The latest backup cannot be used: $problem"
    Show-Info "Run 'Desktop Icon Backup' again, or remove this file to use an older one."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "$($latestBackup.Name): $problem")
}

# --- Confirmation ---
Show-Warning "This will overwrite current desktop icon layout."
Show-Warning "Explorer will be restarted: the taskbar disappears briefly and open folder windows close."
Write-Host ""
$cancelResult = Confirm-ModuleExecution -Message "Restore desktop icon layout from backup?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# --- Execute import ---
Show-Info "Importing registry data..."

$registryPath = "$($hkcuInfo.RegExePath)\$iconLayoutSubKey"
$tempBase     = Join-Path ([System.IO.Path]::GetTempPath()) "fabriq_desktop_$([guid]::NewGuid().ToString('N'))"
$copyFile     = "${tempBase}_copy.reg"
$nowFile      = "${tempBase}_now.reg"

try {
    $importFile = $latestBackup.FullName

    # When redirected, rewrite .reg to target logged-on user's hive via HKU
    if ($hkcuInfo.Redirected) {
        Show-Info "Redirecting import to logged-on user ($($hkcuInfo.Label))..."
        Convert-IconLayoutFile -Source $importFile -Destination $copyFile -From 'HKEY_CURRENT_USER' -To $hkcuInfo.RegExePath
        $importFile = $copyFile
    }

    $run = Invoke-RegExe "import `"$importFile`""
    if ($run.ExitCode -ne 0) { throw "reg.exe exit code: $($run.ExitCode) $($run.Output)" }

    # --- Post-apply verification: read the key back ---
    # Not repeated after Explorer has started again: it then rewrites the
    # layout when an icon is new or missing on this PC.
    $run = Invoke-RegExe "export `"$registryPath`" `"$nowFile`" /y"
    if ($run.ExitCode -ne 0) { throw "The layout cannot be read back: $($run.Output)" }
    $now = Read-IconLayoutFile -Path $nowFile -KeyPath $registryPath
    $differ = @(foreach ($name in $backup.Values.Keys) {
        if (-not $now.Values.ContainsKey($name) -or $now.Values[$name] -cne $backup.Values[$name]) { $name.TrimStart('|') }
    })
    if ($differ.Count -gt 0) { throw "The registry differs from the backup after the import: $($differ -join ', ')" }

    # --- Make Explorer read the imported layout ---
    Show-Info "Restarting Explorer..."
    $explorer = Restart-ExplorerForLayout -CanStart (-not $hkcuInfo.Redirected)

    Write-Host ""
    Show-Separator
    Write-Host "Restore Results" -ForegroundColor Cyan
    Show-Separator
    Write-Host "  Status:   Success" -ForegroundColor Green
    Write-Host "  File:     $($latestBackup.Name)" -ForegroundColor White
    Write-Host "  Explorer: $explorer" -ForegroundColor White
    Show-Separator
    Write-Host ""

    if ($explorer -eq 'Failed') {
        Show-Warning "Verification: Explorer was not restarted. The layout is lost at the next sign-out."
        Write-Host ""
        return (New-ModuleResult -Status "Success" -Message "Layout imported, but Explorer was not restarted" -Verified $false)
    }
    $message = if ($explorer -eq 'Restarted') { "Restore completed (Explorer restarted)" } else { "Restore completed (shown when Explorer starts)" }
    Show-Success $message
    Write-Host ""
    return (New-ModuleResult -Status "Success" -Message $message -Verified $true)
}
catch {
    Show-Error "$($_.Exception.Message)"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Import failed: $($_.Exception.Message)" -Verified $false)
}
finally {
    foreach ($file in @($copyFile, $nowFile)) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
    }
}
