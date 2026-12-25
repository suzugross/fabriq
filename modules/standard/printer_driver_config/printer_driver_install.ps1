# ========================================
# Printer Driver Installation Script
# ========================================
# Supports two modes:
#   Auto mode:        Reads driver names from hostlist environment variables,
#                     scans INF files to find matching drivers, and installs automatically.
#   Interactive mode:  Falls back to manual folder/INF selection when no host is selected.
# ========================================

$INF_DIR = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "INF")

# ========================================
# Helper Functions
# ========================================

function Get-InfTargetOsInfo {
    # OS facts used to pick a models section the way setupapi does:
    # architecture token, version (Major.Minor.Build), ProductType and SuiteMask.
    # Read once per run (Get-ValidInfFiles is called once per model folder).
    # If Win32_OperatingSystem cannot be read, the version falls back to
    # [Environment]::OSVersion and ProductType/SuiteMask stay unknown, so any
    # section decorated with them is treated as not applicable (safe side).
    $arch = if ([Environment]::Is64BitOperatingSystem) { "NTamd64" } else { "NTx86" }

    $os = $null
    try {
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop | Select-Object -First 1
    }
    catch {
        $os = $null
    }

    $version = $null
    $productType = $null
    $suiteMask = $null
    if ($os) {
        $parsed = $null
        if ([version]::TryParse("$($os.Version)", [ref]$parsed)) {
            $version = $parsed
            if ($null -ne $os.ProductType) { $productType = [long]$os.ProductType }
            if ($null -ne $os.SuiteMask) { $suiteMask = [long]$os.SuiteMask }
        }
    }
    if ($null -eq $version) {
        $version = [Environment]::OSVersion.Version
    }

    return [PSCustomObject]@{
        Arch        = $arch
        Major       = [long]$version.Major
        Minor       = [long]$version.Minor
        Build       = [long][Math]::Max($version.Build, 0)
        ProductType = $productType
        SuiteMask   = $suiteMask
    }
}

function ConvertFrom-InfDecoration {
    # Parses the part after the architecture token of a TargetOSVersion
    # decoration: Major.Minor.ProductType.SuiteMask.Build (all optional from
    # the right, inner fields may be empty, e.g. "10.0...19041").
    # Returns $null when the suffix is not a version (e.g. ".Services" of a
    # DDInstall section), so such sections are never taken for model sections.
    param([string]$Suffix)

    if ([string]::IsNullOrEmpty($Suffix)) {
        return [PSCustomObject]@{
            Undecorated = $true
            Major       = $null
            Minor       = $null
            ProductType = $null
            SuiteMask   = $null
            Build       = $null
        }
    }

    $fields = $Suffix.Split('.')
    if ($fields.Count -gt 5) { return $null }

    $values = @($null, $null, $null, $null, $null)
    for ($i = 0; $i -lt $fields.Count; $i++) {
        $f = $fields[$i].Trim()
        if ($f -eq '') { continue }
        if ($f -match '^\d+$') {
            $values[$i] = [long]$f
        }
        elseif ($f -match '^0[xX][0-9A-Fa-f]+$') {
            $values[$i] = [Convert]::ToInt64($f.Substring(2), 16)
        }
        else {
            return $null
        }
    }

    # A version decoration must name at least the major version
    if ($null -eq $values[0]) { return $null }

    return [PSCustomObject]@{
        Undecorated = $false
        Major       = $values[0]
        Minor       = $values[1]
        ProductType = $values[2]
        SuiteMask   = $values[3]
        Build       = $values[4]
    }
}

function Test-InfDecorationApplies {
    # True when a decorated models section may be used on this OS:
    # Major.Minor (and Build, when given) not newer than the OS, ProductType
    # equal to the OS ProductType and SuiteMask bits present in the OS, when given.
    param(
        [PSCustomObject]$Decoration,
        [PSCustomObject]$OsInfo
    )

    if ($null -eq $Decoration -or $Decoration.Undecorated) { return $false }

    $minor = if ($null -ne $Decoration.Minor) { $Decoration.Minor } else { 0 }
    if ($Decoration.Major -gt $OsInfo.Major) { return $false }
    if ($Decoration.Major -eq $OsInfo.Major -and $minor -gt $OsInfo.Minor) { return $false }

    if ($null -ne $Decoration.Build -and $Decoration.Build -gt $OsInfo.Build) { return $false }

    if ($null -ne $Decoration.ProductType) {
        if ($null -eq $OsInfo.ProductType) { return $false }
        if ($Decoration.ProductType -ne $OsInfo.ProductType) { return $false }
    }

    if ($null -ne $Decoration.SuiteMask -and $Decoration.SuiteMask -ne 0) {
        if ($null -eq $OsInfo.SuiteMask) { return $false }
        if (($OsInfo.SuiteMask -band $Decoration.SuiteMask) -ne $Decoration.SuiteMask) { return $false }
    }

    return $true
}

function Test-InfIsPrinterClass {
    # False only when the [Version] section declares a setup class that is not
    # Printer (ClassGUID first, Class name when no GUID literal is given).
    # An INF that declares neither is kept, as before this check existed.
    # Example of an excluded INF: EPSON's E_WGENEP.INF (Class=USB), shipped
    # next to the printer INF through CopyINF.
    param([string[]]$Lines)

    # Setup class GUID of printers
    $printerClassGuid = '{4D36E979-E325-11CE-BFC1-08002BE10318}'

    $inVersion = $false
    $classGuid = $null
    $className = $null

    foreach ($line in $Lines) {
        $trimmed = $line.Trim()

        if ($trimmed -match '^\[') {
            if ($inVersion) { break }
            $inVersion = ($trimmed -match '^\[Version\]')
            continue
        }
        if (-not $inVersion) { continue }

        if ($trimmed -match '^ClassGUID\s*=\s*(\{[0-9A-Fa-f-]+\})') {
            $classGuid = $Matches[1]
        }
        elseif ($trimmed -match '^Class\s*=\s*"?([^";\s]+)') {
            $className = $Matches[1]
        }
    }

    if ($classGuid) { return ($classGuid -ieq $printerClassGuid) }
    if ($className) { return ($className -ieq 'Printer') }
    return $true
}

function Get-InfModelNames {
    # Returns the model names Windows would offer from this INF on this OS.
    # Models sections are grouped by their name ("EPSON" for [EPSON.NTamd64.10.0]).
    # Per group, the newest decorated section that applies to the OS is used
    # (ties: higher Build, then ProductType given, then SuiteMask given); the
    # undecorated [<name>.<arch>] is used only when no decorated one applies.
    # A selected section that is empty yields no names (no further fallback).
    # Sections of other architectures (NTarm64, NTx86 on x64, ...) are not read.
    param(
        [string[]]$Lines,
        [PSCustomObject]$OsInfo
    )

    $headerPattern = '^\[(.+)\.' + [regex]::Escape($OsInfo.Arch) + '(?:\.([^\]]+))?\]\s*(;.*)?$'

    $sections = @{}
    $sectionOrder = @()
    $current = $null

    foreach ($line in $Lines) {
        $trimmed = $line.Trim()

        if ($trimmed -match '^\[') {
            $current = $null
            if ($trimmed -match $headerPattern) {
                $baseName = $Matches[1]
                $suffix = $Matches[2]
                $decoration = ConvertFrom-InfDecoration -Suffix $suffix
                if ($null -eq $decoration) { continue }

                $key = ($baseName + '|' + $suffix).ToLowerInvariant()
                if (-not $sections.ContainsKey($key)) {
                    $sections[$key] = [PSCustomObject]@{
                        BaseKey     = $baseName.ToLowerInvariant()
                        SectionName = $trimmed -replace '\s*;.*$', ''
                        Decoration  = $decoration
                        Names       = New-Object System.Collections.Generic.List[string]
                    }
                    $sectionOrder += $key
                }
                # A section split over several headers is merged, as setupapi does
                $current = $sections[$key]
            }
            continue
        }

        if ($null -ne $current -and $trimmed -match '^"(.+?)"\s*=') {
            $foundModel = $Matches[1]
            if (-not $current.Names.Contains($foundModel)) {
                $current.Names.Add($foundModel)
            }
        }
    }

    $modelNames = @()
    $selectedSections = @()
    $doneBases = @{}

    foreach ($key in $sectionOrder) {
        $baseKey = $sections[$key].BaseKey
        if ($doneBases.ContainsKey($baseKey)) { continue }
        $doneBases[$baseKey] = $true

        $group = @($sectionOrder | ForEach-Object { $sections[$_] } | Where-Object { $_.BaseKey -eq $baseKey })

        $applicable = @($group | Where-Object { Test-InfDecorationApplies -Decoration $_.Decoration -OsInfo $OsInfo })

        $chosen = $null
        if ($applicable.Count -gt 0) {
            $chosen = $applicable | Sort-Object -Descending -Property `
                @{ Expression = { $_.Decoration.Major } },
                @{ Expression = { if ($null -ne $_.Decoration.Minor) { $_.Decoration.Minor } else { 0 } } },
                @{ Expression = { if ($null -ne $_.Decoration.Build) { $_.Decoration.Build } else { 0 } } },
                @{ Expression = { $null -ne $_.Decoration.ProductType } },
                @{ Expression = { $null -ne $_.Decoration.SuiteMask } } |
                Select-Object -First 1
        }
        else {
            $chosen = $group | Where-Object { $_.Decoration.Undecorated } | Select-Object -First 1
        }

        if ($null -eq $chosen) { continue }

        $selectedSections += $chosen.SectionName
        foreach ($name in $chosen.Names) {
            if ($name -notin $modelNames) { $modelNames += $name }
        }
    }

    return [PSCustomObject]@{
        ModelNames       = $modelNames
        SelectedSections = $selectedSections
    }
}

function Get-ValidInfFiles {
    param(
        [string]$FolderPath,
        [string]$BasePath,
        [PSCustomObject]$OsInfo
    )
    if ($null -eq $OsInfo) { $OsInfo = Get-InfTargetOsInfo }
    $arch = $OsInfo.Arch

    $allInfFiles = Get-ChildItem -Path $FolderPath -Recurse -Filter "*.inf"
    if ($allInfFiles.Count -eq 0) { return @() }

    $validInfFiles = @()

    foreach ($inf in $allInfFiles) {
        $content = Get-Content -Path $inf.FullName -Encoding Default -ErrorAction SilentlyContinue
        if (-not $content) { continue }

        # Skip INFs of another setup class (not a printer driver package)
        if (-not (Test-InfIsPrinterClass -Lines $content)) { continue }

        # Get model section names from Manufacturer section
        $inManufacturer = $false
        $modelSectionNames = @()

        foreach ($line in $content) {
            $trimmed = $line.Trim()

            if ($trimmed -match '^\[Manufacturer\]') {
                $inManufacturer = $true
                continue
            }

            if ($inManufacturer -and $trimmed -match '^\[') {
                break
            }

            if ($inManufacturer -and $trimmed -match $arch) {
                $modelSectionNames += $trimmed
            }
        }

        if ($modelSectionNames.Count -eq 0) { continue }

        # Collect model names from the models section(s) Windows would select
        $selection = Get-InfModelNames -Lines $content -OsInfo $OsInfo
        $modelNames = @($selection.ModelNames)

        if ($modelNames.Count -gt 0) {
            $validInfFiles += [PSCustomObject]@{
                Path       = $inf.FullName
                Name       = $inf.Name
                RelPath    = $inf.FullName.Replace($BasePath + "\", "")
                ModelNames = $modelNames
            }
        }
    }

    return $validInfFiles
}

function Install-DriverFromInf {
    param(
        [PSCustomObject]$InfInfo,
        [string[]]$FilterDriverNames
    )

    $result = @{ Success = 0; Skip = 0; Fail = 0 }

    # --- Register to Driver Store with pnputil ---
    Show-Info "Registering to Driver Store: $($InfInfo.Name)"

    $pnpResult = & pnputil /add-driver "$($InfInfo.Path)" /install 2>&1
    $pnpExitCode = $LASTEXITCODE

    # exit 259 (ERROR_NO_MORE_ITEMS) is pnputil's locale-independent signal for
    # "package already in driver store, nothing to add" — treat as success.
    $pnpAlreadyInStore = ($pnpExitCode -eq 259)
    # exit 3010 (ERROR_SUCCESS_REBOOT_REQUIRED): the package was added and a
    # restart completes it - treat as success, like driver_import_config.ps1.
    $pnpRestartRequired = ($pnpExitCode -eq 3010)
    $pnpOk = ($pnpExitCode -eq 0) -or $pnpAlreadyInStore -or $pnpRestartRequired

    if (-not $pnpOk) {
        Show-Error "Failed to register driver with pnputil: $($InfInfo.Name)"
        foreach ($line in $pnpResult) {
            Show-Warning "  $line"
        }
        $result.Fail++
        return $result
    }

    if ($pnpAlreadyInStore) {
        Show-Skip "Driver already exists in Driver Store"
    }
    else {
        Show-Success "Registered to Driver Store"
        if ($pnpRestartRequired) {
            Show-Warning "A system restart is required to complete driver installation."
        }
    }

    # --- Resolve INF Path in Driver Store (best effort) ---
    # If the resolution fails (e.g. a pre-staged package occupies a folder named
    # after a different INF basename), we do NOT early-return. Strategy 2 in the
    # model loop below will rescue via -Name only.
    $infBaseName = $InfInfo.Name.ToLower() -replace '\.inf$', ''
    $storeDir = Get-ChildItem "C:\WINDOWS\System32\DriverStore\FileRepository" -Directory -Filter "${infBaseName}.inf_amd64_*" -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1

    $storeInfPath = $null
    if ($storeDir) {
        $candidatePath = Join-Path $storeDir.FullName $InfInfo.Name
        if (Test-Path $candidatePath) {
            $storeInfPath = $candidatePath
            Show-Info "Store Path: $storeInfPath"
        }
        else {
            Show-Info "INF file not present at expected store path: $candidatePath"
            Show-Info "Will use -Name only fallback for each model"
        }
    }
    else {
        Show-Info "Store folder for '$infBaseName' not found in DriverStore FileRepository"
        Show-Info "Will use -Name only fallback (driver may be in DriverStore under a different INF basename)"
    }

    # --- Register Each Model with Add-PrinterDriver ---
    $targetModels = if ($FilterDriverNames -and $FilterDriverNames.Count -gt 0) {
        $filtered = $InfInfo.ModelNames | Where-Object { $_ -in $FilterDriverNames }
        if ($filtered.Count -gt 0) { $filtered } else { $InfInfo.ModelNames }
    }
    else {
        $InfInfo.ModelNames
    }

    foreach ($driverName in $targetModels) {
        Show-Info "Registering printer driver: $driverName"

        $existingDriver = Get-PrinterDriver -Name $driverName -ErrorAction SilentlyContinue
        if ($existingDriver) {
            Show-Skip "Driver already registered: $driverName"
            $result.Skip++
            continue
        }

        $registered = $false

        # Strategy 1: -Name -InfPath (preferred — pins registration to a specific INF in the store)
        if ($storeInfPath) {
            try {
                Add-PrinterDriver -Name $driverName -InfPath $storeInfPath -ErrorAction Stop
                Show-Success "Registration complete: $driverName"
                $result.Success++
                $registered = $true
            }
            catch {
                Show-Warning "Add-PrinterDriver -InfPath failed for ${driverName}: $($_.Exception.Message)"
                Show-Info "Falling back to -Name only"
            }
        }

        # Strategy 2: -Name only (rescues from pre-staged DriverStore packages whose
        # repository folder name differs from this INF's basename — e.g. drivers
        # placed by Windows Update or OEM image)
        if (-not $registered) {
            try {
                Add-PrinterDriver -Name $driverName -ErrorAction Stop
                Show-Success "Registration complete (from DriverStore global): $driverName"
                $result.Success++
                $registered = $true
            }
            catch {
                Show-Error "Registration failed: $driverName - $($_.Exception.Message)"
                $result.Fail++
            }
        }
    }

    return $result
}


# ========================================
# Main Script
# ========================================

Write-Host ""
Show-Separator
Write-Host "Printer Driver Installation" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# Check INF folder existence
if (-not (Test-Path $INF_DIR)) {
    Show-Error "INF folder not found: $INF_DIR"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "INF folder not found")
}

# ========================================
# Step 0: Auto-extract EXE/ZIP archives in INF/
# ========================================
# If INF/ contains .exe or .zip files, extract them to same-named folders
# using the bundled 7z.exe. Already-extracted folders are skipped (idempotent).
# If 7z.exe is not available, .zip files fall back to Expand-Archive.
$7zPath = Join-Path $PSScriptRoot "tools\7z.exe"
$has7z = Test-Path $7zPath

$archives = @(Get-ChildItem -Path $INF_DIR -File | Where-Object {
    $_.Extension -in @('.exe', '.zip')
})

if ($archives.Count -gt 0) {
    Show-Info "Found $($archives.Count) archive(s) in INF/"

    if (-not $has7z) {
        Show-Warning "7z.exe not found in tools/ - cannot extract .exe archives"
        Show-Info "Place 7z.exe + 7z.dll in: $(Join-Path $PSScriptRoot 'tools')"

        foreach ($arc in $archives) {
            if ($arc.Extension -eq '.zip') {
                $targetDir = Join-Path $INF_DIR ($arc.BaseName)
                if (Test-Path $targetDir) {
                    Show-Skip "Already extracted: $($arc.Name)"
                    continue
                }
                Show-Info "Extracting (Expand-Archive): $($arc.Name)"
                try {
                    Expand-Archive -Path $arc.FullName -DestinationPath $targetDir -Force -ErrorAction Stop
                    Show-Success "Extracted: $($arc.Name) -> $($arc.BaseName)/"
                }
                catch {
                    Show-Warning "Failed to extract $($arc.Name): $_"
                }
            }
        }
    }
    else {
        foreach ($arc in $archives) {
            $targetDir = Join-Path $INF_DIR ($arc.BaseName)
            if (Test-Path $targetDir) {
                Show-Skip "Already extracted: $($arc.Name)"
                continue
            }
            Show-Info "Extracting: $($arc.Name)"
            $null = & $7zPath x $arc.FullName "-o$targetDir" -y -bso0 -bsp0 2>&1
            if ($LASTEXITCODE -eq 0) {
                Show-Success "Extracted: $($arc.Name) -> $($arc.BaseName)/"
            }
            else {
                Show-Warning "Failed to extract $($arc.Name) (exit code: $LASTEXITCODE)"
                # Containment assert (CLAUDE.md section 8): only clean up a
                # directory that verifiably sits inside the module's INF dir
                # (guards against Join-Path collapsing to an unintended root).
                $infFull    = [System.IO.Path]::GetFullPath($INF_DIR).TrimEnd('\').ToLowerInvariant()
                $targetFull = [System.IO.Path]::GetFullPath($targetDir).TrimEnd('\').ToLowerInvariant()
                if ($targetFull.StartsWith($infFull + '\') -and (Test-Path $targetDir)) {
                    Remove-Item -Path $targetDir -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    Write-Host ""
}

# Get subfolders in INF (assumed as model names)
$modelFolders = Get-ChildItem -Path $INF_DIR -Directory
if ($modelFolders.Count -eq 0) {
    Show-Error "No model folders found in INF directory"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "No model folders found in INF directory")
}

# OS facts for INF models-section selection (TargetOSVersion decorations)
$infOsInfo = Get-InfTargetOsInfo
$infOsProductType = if ($null -ne $infOsInfo.ProductType) { $infOsInfo.ProductType } else { "unknown" }
Show-Info "INF target: $($infOsInfo.Arch) $($infOsInfo.Major).$($infOsInfo.Minor).$($infOsInfo.Build) (ProductType: $infOsProductType)"

# ========================================
# Mode Detection
# ========================================
# Collect driver names from two sources (unioned):
#   1. Hostlist environment variables (SELECTED_PRINTER_1..10_DRIVER)
#   2. printer_driver_list.csv (optional, module-local, TargetHost filtered)
$autoDriverNames = @()

for ($i = 1; $i -le 10; $i++) {
    $driverName = [Environment]::GetEnvironmentVariable("SELECTED_PRINTER_${i}_DRIVER")
    if (-not [string]::IsNullOrEmpty($driverName) -and $driverName -notin $autoDriverNames) {
        $autoDriverNames += $driverName
    }
}

# Collect from printer_driver_list.csv (optional)
# TargetHost column: empty = all hosts, value = exact match with SELECTED_NEW_PCNAME.
$driverCsvPath = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "printer_driver_list.csv")
$currentHost = [Environment]::GetEnvironmentVariable("SELECTED_NEW_PCNAME")

if (Test-Path $driverCsvPath) {
    $csvDrivers = Import-ModuleCsv -Path $driverCsvPath -FilterEnabled `
        -RequiredColumns @("Enabled", "TargetHost", "DriverName")

    if ($null -eq $csvDrivers) {
        Show-Warning "Failed to load printer_driver_list.csv (continuing with hostlist only)"
    }
    else {
        $csvMatched = 0
        foreach ($row in @($csvDrivers)) {
            $targetHost = if ($null -ne $row.TargetHost) { $row.TargetHost.Trim() } else { "" }
            $isAllHosts = [string]::IsNullOrEmpty($targetHost)
            $isMatch = $isAllHosts -or ($targetHost -ieq $currentHost)

            if (-not $isMatch) { continue }

            $name = $row.DriverName
            if (-not [string]::IsNullOrEmpty($name) -and $name -notin $autoDriverNames) {
                $autoDriverNames += $name
                $csvMatched++
            }
        }
        if ($csvMatched -gt 0) {
            Show-Info "printer_driver_list.csv: $csvMatched new driver(s) added"
        }
    }
}

$isAutoMode = ($autoDriverNames.Count -gt 0)


if ($isAutoMode) {
    # ========================================
    # AUTO MODE
    # ========================================
    Show-Info "Auto mode: $($autoDriverNames.Count) unique driver(s) from hostlist"
    Write-Host ""

    # Step 1: Scan all INF folders and build driver name mapping
    Show-Info "Scanning INF files for driver names..."

    $driverMap = @{}

    foreach ($folder in $modelFolders) {
        $validInfs = Get-ValidInfFiles -FolderPath $folder.FullName -BasePath $folder.FullName -OsInfo $infOsInfo
        foreach ($inf in $validInfs) {
            foreach ($model in $inf.ModelNames) {
                if (-not $driverMap.ContainsKey($model)) {
                    $driverMap[$model] = [PSCustomObject]@{
                        InfInfo    = $inf
                        FolderName = $folder.Name
                    }
                }
            }
        }
    }

    Show-Info "Found $($driverMap.Count) driver(s) in INF files"
    Write-Host ""

    # Step 2: Match hostlist drivers against INF driver names
    $matchedDrivers = @()
    $unmatchedDrivers = @()

    foreach ($reqDriver in $autoDriverNames) {
        if ($driverMap.ContainsKey($reqDriver)) {
            $matchedDrivers += [PSCustomObject]@{
                DriverName = $reqDriver
                InfInfo    = $driverMap[$reqDriver].InfInfo
                FolderName = $driverMap[$reqDriver].FolderName
            }
        }
        else {
            $unmatchedDrivers += $reqDriver
        }
    }

    # Step 3: Display confirmation summary
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "Auto Install: Printer Drivers" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host ""

    $idx = 1
    foreach ($m in $matchedDrivers) {
        Write-Host "  [$idx] $($m.DriverName)" -ForegroundColor White
        Write-Host "      Folder: $($m.FolderName)" -ForegroundColor DarkGray
        Write-Host "      INF:    $($m.InfInfo.Name)" -ForegroundColor DarkGray
        Write-Host ""
        $idx++
    }

    foreach ($u in $unmatchedDrivers) {
        Write-Host "  [!] $u -> No matching driver in INF files (FAIL)" -ForegroundColor Yellow
        Write-Host ""
    }

    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host ""

    if ($matchedDrivers.Count -eq 0) {
        Show-Warning "No matching drivers found in INF files"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "No matching drivers found in INF files")
    }

    # Step 4: Confirm execution
    $cancelResult = Confirm-ModuleExecution -Message "Do you want to install?"
    if ($null -ne $cancelResult) { return $cancelResult }

    Write-Host ""

    # Step 5: Install matched drivers
    $successCount = 0
    $skipCount = 0
    $failCount = 0

    # Deduplicate by INF path (multiple drivers may share the same INF)
    $processedInfs = @{}

    foreach ($m in $matchedDrivers) {
        Write-Host "========================================" -ForegroundColor Yellow
        Write-Host "[Processing] $($m.DriverName)" -ForegroundColor Yellow
        Write-Host "========================================" -ForegroundColor Yellow

        $infPath = $m.InfInfo.Path

        if (-not $processedInfs.ContainsKey($infPath)) {
            $r = Install-DriverFromInf -InfInfo $m.InfInfo -FilterDriverNames @($m.DriverName)
            $processedInfs[$infPath] = $true
        }
        else {
            # INF already registered in driver store, only need Add-PrinterDriver
            $r = Install-DriverFromInf -InfInfo $m.InfInfo -FilterDriverNames @($m.DriverName)
        }

        $successCount += $r.Success
        $skipCount += $r.Skip
        $failCount += $r.Fail
        Write-Host ""
    }

    $failCount += $unmatchedDrivers.Count

    # ========================================
    # Step 5.5: Post-Apply Verification
    # ========================================
    # Read back the registered printer drivers for every requested name, including
    # names no INF offers: a name left out here would report a failed run as verified.
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Post-Apply Verification" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan

    $verifyPass = 0
    $verifyFail = 0

    foreach ($name in $autoDriverNames) {
        $actual = Get-PrinterDriver -Name $name -ErrorAction SilentlyContinue
        if ($null -ne $actual) {
            Write-Host "  [VERIFIED] $name" -ForegroundColor Green
            $verifyPass++
        }
        else {
            $reason = if ($name -in $unmatchedDrivers) { "not registered (no matching driver in INF files)" } else { "not found in driver store" }
            Write-Host "  [VERIFY FAILED] $name - $reason" -ForegroundColor Red
            $verifyFail++
        }
    }

    Write-Host ""
    $verified = ($verifyFail -eq 0)

    return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
        -Title "Installation Results" -Verified $verified)
}
else {
    # ========================================
    # INTERACTIVE MODE (Original flow)
    # ========================================
    Show-Info "Interactive mode (no host selected)"
    Write-Host ""

    # Step 1: Select Model
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "[Step 1] Select printer model to install" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host ""

    for ($i = 0; $i -lt $modelFolders.Count; $i++) {
        Write-Host "  [$($i + 1)] $($modelFolders[$i].Name)" -ForegroundColor White
    }

    Write-Host ""
    Write-Host -NoNewline "Enter number (0 to cancel): "
    $modelChoice = Read-Host

    if ($modelChoice -eq '0') {
        Write-Host ""
        Show-Info "Canceled"
        Write-Host ""
        return (New-ModuleResult -Status "Cancelled" -Message "User canceled")
    }

    $modelNum = 0
    if (-not [int]::TryParse($modelChoice, [ref]$modelNum) -or $modelNum -lt 1 -or $modelNum -gt $modelFolders.Count) {
        Write-Host ""
        Show-Error "Invalid number"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "Invalid number")
    }

    $selectedFolder = $modelFolders[$modelNum - 1]
    $modelName = $selectedFolder.Name

    Write-Host ""
    Show-Info "Selected: $modelName"
    Write-Host ""

    # Step 2: Search INF Files & Check Architecture
    Show-Info "Searching for INF files..."

    $validInfFiles = Get-ValidInfFiles -FolderPath $selectedFolder.FullName -BasePath $selectedFolder.FullName -OsInfo $infOsInfo

    if ($validInfFiles.Count -eq 0) {
        $arch = if ([Environment]::Is64BitOperatingSystem) { "NTamd64" } else { "NTx86" }
        Show-Error "No INF files found for current architecture ($arch)"
        Write-Host ""
        return (New-ModuleResult -Status "Error" -Message "No INF files found for current architecture ($arch)")
    }

    # Select INF (Auto-select if only one)
    $selectedInf = $null

    if ($validInfFiles.Count -eq 1) {
        $selectedInf = $validInfFiles[0]
        Show-Info "INF File: $($selectedInf.Name) (Auto-selected)"
    }
    else {
        Write-Host ""
        Write-Host "========================================" -ForegroundColor Yellow
        Write-Host "[Step 2] Select INF File" -ForegroundColor Yellow
        Write-Host "========================================" -ForegroundColor Yellow
        Write-Host ""

        for ($i = 0; $i -lt $validInfFiles.Count; $i++) {
            $inf = $validInfFiles[$i]
            $models = $inf.ModelNames -join ", "
            Write-Host "  [$($i + 1)] $($inf.RelPath)" -ForegroundColor White
            Write-Host "         Models: $models" -ForegroundColor Gray
        }

        Write-Host ""
        Write-Host -NoNewline "Enter number (0 to cancel): "
        $infChoice = Read-Host

        if ($infChoice -eq '0') {
            Write-Host ""
            Show-Info "Canceled"
            Write-Host ""
            return (New-ModuleResult -Status "Cancelled" -Message "User canceled")
        }

        $infNum = 0
        if (-not [int]::TryParse($infChoice, [ref]$infNum) -or $infNum -lt 1 -or $infNum -gt $validInfFiles.Count) {
            Write-Host ""
            Show-Error "Invalid number"
            Write-Host ""
            return (New-ModuleResult -Status "Error" -Message "Invalid number")
        }

        $selectedInf = $validInfFiles[$infNum - 1]
    }

    Write-Host ""

    # Confirm Installation
    $arch = if ([Environment]::Is64BitOperatingSystem) { "NTamd64" } else { "NTx86" }

    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "The following drivers will be installed" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Model Folder:  $modelName" -ForegroundColor White
    Write-Host "  INF File:      $($selectedInf.Name)" -ForegroundColor White
    Write-Host "  Target Models: $($selectedInf.ModelNames -join ', ')" -ForegroundColor White
    Write-Host "  Architecture:  $arch" -ForegroundColor White
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host ""

    $cancelResult = Confirm-ModuleExecution -Message "Do you want to install?"
    if ($null -ne $cancelResult) { return $cancelResult }

    Write-Host ""

    # Install
    $r = Install-DriverFromInf -InfInfo $selectedInf

    return (New-BatchResult -Success $r.Success -Skip $r.Skip -Fail $r.Fail -Title "Installation Results")
}
