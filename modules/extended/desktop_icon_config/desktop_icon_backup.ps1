# ========================================
# Desktop Icon Layout Backup
# ========================================
# Exports the desktop icon layout registry key
# (HKCU\Software\Microsoft\Windows\Shell\Bags\1\Desktop)
# to a .reg file for later restoration.
# The file gets its final name only after its content was checked.
# ========================================

. (Join-Path $PSScriptRoot 'lib\IconLayout.ps1')

# Resolve logged-on user's HKCU target
$hkcuInfo = Resolve-HkcuRoot

Write-Host ""
Show-Separator
Write-Host "Desktop Icon Layout Backup" -ForegroundColor Cyan
Show-Separator
Write-Host ""

$registryPath = "$($hkcuInfo.RegExePath)\$iconLayoutSubKey"

# --- Check if registry key exists ---
$checkPath = "$($hkcuInfo.PsDrivePath)\$iconLayoutSubKey"
$keyExists = Test-Path $checkPath -ErrorAction SilentlyContinue

Write-Host "  Registry Key: $registryPath" -ForegroundColor White
if ($hkcuInfo.Redirected) {
    Write-Host "  Target:       $($hkcuInfo.Label)" -ForegroundColor Magenta
}
if ($keyExists) {
    Write-Host "  Status:       Exists [OK]" -ForegroundColor Green
}
else {
    Write-Host "  Status:       Not Found [--]" -ForegroundColor Yellow
}
Write-Host ""

Show-Info "Arrange your desktop icons in the desired layout"
Write-Host "       before proceeding with the backup." -ForegroundColor Yellow
Write-Host ""

# --- Confirmation ---
$cancelResult = Confirm-ModuleExecution -Message "Backup desktop icon layout?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# --- Backup directory ---
$backupDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "backup") -ForWrite
if (-not (Test-Path -LiteralPath $backupDir)) {
    try {
        $null = New-Item -ItemType Directory -Path $backupDir -Force -ErrorAction Stop
    }
    catch {
        Show-Error "Failed to create backup directory: $_"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Failed to create backup dir")
    }
}

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$exportFile = Join-Path $backupDir "DesktopIcons_${timestamp}.reg"
for ($n = 2; Test-Path -LiteralPath $exportFile; $n++) { $exportFile = Join-Path $backupDir "DesktopIcons_${timestamp}_$n.reg" }

# --- Execute backup ---
Show-Info "Exporting registry key..."

# Not *.reg, so an interrupted run leaves nothing the restore would take
$tempFile = Join-Path $backupDir "~$([guid]::NewGuid().ToString('N')).tmp"
try {
    $run = Invoke-RegExe "export `"$registryPath`" `"$tempFile`" /y"
    if ($run.ExitCode -ne 0) { throw "reg.exe exit code: $($run.ExitCode) $($run.Output)" }

    $content = Read-IconLayoutFile -Path $tempFile -KeyPath $registryPath
    if ($content.Problem) { throw "The export cannot be used: $($content.Problem)" }

    # Normalize exported .reg to portable HKEY_CURRENT_USER format
    if ($hkcuInfo.Redirected) {
        Convert-IconLayoutFile -Source $tempFile -Destination $tempFile -From $hkcuInfo.RegExePath -To 'HKEY_CURRENT_USER'
    }
    [System.IO.File]::Move($tempFile, $exportFile)

    $fileSize = (New-Object System.IO.FileInfo $exportFile).Length
    $sizeStr = if ($fileSize -gt 1KB) {
        "{0:N1} KB" -f ($fileSize / 1KB)
    } else {
        "$fileSize bytes"
    }

    Write-Host ""
    Show-Separator
    Write-Host "Backup Results" -ForegroundColor Cyan
    Show-Separator
    Write-Host "  Status:   Success" -ForegroundColor Green
    Write-Host "  File:     $([System.IO.Path]::GetFileName($exportFile))" -ForegroundColor White
    Write-Host "  Size:     $sizeStr" -ForegroundColor White
    Write-Host "  Location: $backupDir" -ForegroundColor White
    Show-Separator
    Write-Host ""

    return (New-ModuleResult -Status "Success" -Message "Backup completed ($sizeStr)" -Verified $true)
}
catch {
    Show-Error "$($_.Exception.Message)"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Export failed: $($_.Exception.Message)" -Verified $false)
}
finally {
    if (Test-Path -LiteralPath $tempFile) {
        Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
    }
}
