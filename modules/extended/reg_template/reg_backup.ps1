# ========================================
# Registry Backup (Template)
# ========================================
# Exports registry keys defined in reg_list.csv to .reg files.
# Copy this directory and edit reg_list.csv to create
# custom registry backup modules.
#
# [NOTES]
# - reg.exe returns 0 even when it leaves out subkeys it may not read, so the
#   file is compared with the keys in the registry.
# - A file gets its final name only after that check. Next to it, a .sha256
#   file lets the import see later damage.
# ========================================

Write-Host ""
Show-Separator
Write-Host "Registry Backup" -ForegroundColor Cyan
Show-Separator
Write-Host ""

. (Join-Path $PSScriptRoot 'lib\RegFile.ps1')

# --- CSV Loading ---
$csvPath = Join-Path $PSScriptRoot "reg_list.csv"

$items = Import-ModuleCsv -Path $csvPath -FilterEnabled -RequiredColumns @("Enabled", "RegistryPath")
if ($null -eq $items) { return (New-ModuleResult -Status "Error" -Message "Failed to load reg_list.csv") }
if ($items.Count -eq 0) { return (New-ModuleResult -Status "Skipped" -Message "No enabled entries") }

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
$hkcuInfo  = Resolve-HkcuRoot

# --- Display target list ---
Show-Info "Backup targets: $($items.Count) registry keys"
if ($hkcuInfo.Redirected) { Show-Info "HKEY_CURRENT_USER is the one of $($hkcuInfo.Label)" }
Write-Host ""

$targets = @(foreach ($item in $items) {
    $keyPath = Resolve-RegKeyPath $item.RegistryPath
    $native  = if ($keyPath) { ConvertTo-NativeKeyPath -KeyPath $keyPath -HkcuInfo $hkcuInfo } else { $null }
    [PSCustomObject]@{ Input = "$($item.RegistryPath)"; KeyPath = $keyPath; Native = $native; Description = $item.Description }
})

$index = 0
foreach ($target in $targets) {
    $index++
    $label = if ($target.KeyPath) { $target.KeyPath } else { $target.Input }
    $marker = "[INVALID]"; $markerColor = "Red"
    if ($target.KeyPath) {
        if (Test-RegKeyListed -NativePath $target.Native) { $marker = "[OK]"; $markerColor = "Green" }
        else { $marker = "[--]"; $markerColor = "Yellow" }
    }
    Write-Host "  [$index] $label  $marker" -ForegroundColor $markerColor
    if ($target.Description) {
        Write-Host "      $($target.Description)" -ForegroundColor Gray
    }
}
Write-Host ""

# --- Confirmation ---
$cancelResult = Confirm-ModuleExecution -Message "Export the above registry keys?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# --- Execute backup ---
$successCount = 0
$failCount = 0
$verifyFail = 0
$total = $targets.Count
$current = 0

foreach ($target in $targets) {
    $current++
    Write-Host "[$current/$total] $(if ($target.KeyPath) { $target.KeyPath } else { $target.Input })" -ForegroundColor Cyan

    if (-not $target.KeyPath) {
        Show-Error "Not a registry path: '$($target.Input)'"
        $failCount++
        Write-Host ""
        continue
    }

    # Not *.reg, so an interrupted run leaves nothing the import would take
    $tempFile = Join-Path $backupDir "~$([guid]::NewGuid().ToString('N')).tmp"
    $hashFile = $null
    try {
        # Listed before the export: a key created during it is not missing
        $tree = Get-RegKeyTree -NativePath $target.Native
        if ($null -eq $tree) { throw "Registry key not found" }

        $run = Invoke-RegExe "export `"$($target.Native)`" `"$tempFile`" /y"
        if ($run.ExitCode -ne 0) { throw "reg.exe exit code: $($run.ExitCode) $($run.Output)" }

        $content = Read-RegFile -Path $tempFile
        if (-not $content.Keys.ContainsKey($target.Native)) { throw "The export does not contain the key" }
        $missing = @(foreach ($name in $tree) {
            if (-not $content.Keys.ContainsKey($name) -and (Test-RegKeyListed -NativePath $name)) { $name }
        })

        if ($target.Native -ne $target.KeyPath) {
            Convert-RegFile -Source $tempFile -Destination $tempFile -From $hkcuInfo.RegExePath -To 'HKEY_CURRENT_USER'
        }

        # Two keys can have the same name here (only the first 80 characters
        # are used, and "\" becomes "_").
        $baseName = "${timestamp}_$(Get-RegFileSafeName $target.KeyPath)"
        $exportFile = Join-Path $backupDir "$baseName.reg"
        for ($n = 2; Test-Path -LiteralPath $exportFile; $n++) { $exportFile = Join-Path $backupDir "${baseName}_$n.reg" }

        $hashFile = "$exportFile.sha256"
        $fileName = [System.IO.Path]::GetFileName($exportFile)
        [System.IO.File]::WriteAllText($hashFile, "$(Get-RegFileHash $tempFile) *$fileName`r`n")
        [System.IO.File]::Move($tempFile, $exportFile)

        Show-Success "Exported: $fileName ($($content.Keys.Count) keys)"
        $successCount++

        if ($missing.Count -gt 0) {
            Show-Warning "Verification: $($missing.Count) subkeys are not in the backup, because they may not be read"
            Show-RegKeyList -Names $missing
            $verifyFail++
        }
    }
    catch {
        Show-Error "$($_.Exception.Message)"
        $failCount++
        foreach ($file in @($tempFile, $hashFile)) {
            if ($file -and (Test-Path -LiteralPath $file)) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
        }
    }

    Write-Host ""
}

# --- Summary ---
Show-Info "Location: $backupDir"
Write-Host ""
$verified = (($verifyFail + $failCount) -eq 0)
return (New-BatchResult -Success $successCount -Fail $failCount -Verified $verified -Title "Registry Backup Results")
