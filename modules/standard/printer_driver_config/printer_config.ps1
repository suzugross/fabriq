# ========================================
# Printer Registration Script
# ========================================
# [PURPOSE]
# Register TCP/IP ports and printers from two sources:
#   1. Hostlist environment variables (SELECTED_PRINTER_1..10_*)
#   2. printer_list.csv (module-local, TargetHost filtered)
# Both sources are unioned. A printer that is already registered is
# brought to the listed driver and port; it is never deleted or recreated,
# and old ports are left in place. When the same PrinterName is listed
# twice with different settings, the first entry wins and the other fails.
# ========================================

# ========================================
# Helper Functions
# ========================================

function Get-ExactPrinter {
    # Get-Printer and Set-Printer treat -Name as a wildcard pattern, so a name
    # such as "MFP[1F]" would miss its own printer and could hit another one.
    param([string]$Name)
    return Get-Printer -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -eq $Name } |
        Select-Object -First 1
}

function Get-PrinterPlan {
    # Compares one entry with the current state. Changes nothing.
    # Action: Create / Change / Match / Blocked (cannot be brought to the
    # expected state safely; Reason says why).
    param(
        [PSCustomObject]$Row,
        [string[]]$InstalledDrivers
    )

    $portName = "IP_$($Row.Port)"
    $printer = Get-ExactPrinter -Name $Row.Name
    $port = Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue

    $plan = [PSCustomObject]@{
        Action       = "Match"
        Reason       = ""
        Printer      = $printer
        Port         = $port
        PortName     = $portName
        ChangeDriver = $false
        ChangePort   = $false
    }

    if ($Row.Conflict) {
        $plan.Action = "Blocked"
        $plan.Reason = "an earlier entry has the same printer name with other settings"
        return $plan
    }

    # Changing a connection would change the printer on the print server
    if ($null -ne $printer -and "$($printer.Type)" -ne "Local") {
        $plan.Action = "Blocked"
        $plan.Reason = "the registered printer is not a local printer (Type: $($printer.Type))"
        return $plan
    }

    # The address of an existing port is never changed: other printers may use it
    if ($null -ne $port -and $port.PrinterHostAddress -ne $Row.Port) {
        $users = @(Get-Printer -ErrorAction SilentlyContinue |
            Where-Object { $_.PortName -eq $portName } |
            ForEach-Object { $_.Name })
        $usedBy = if ($users.Count -gt 0) { $users -join ", " } else { "none" }
        $plan.Action = "Blocked"
        $plan.Reason = "port $portName points to '$($port.PrinterHostAddress)' (used by: $usedBy)"
        return $plan
    }

    if ($null -eq $printer) {
        $plan.Action = "Create"
        return $plan
    }

    $plan.ChangeDriver = ($printer.DriverName -ne $Row.Driver)
    $plan.ChangePort   = ($printer.PortName -ne $portName)

    # Checked before anything is changed, so that the port is not changed alone.
    # An empty driver list means it could not be read: let Set-Printer decide.
    if ($plan.ChangeDriver) {
        if ([string]::IsNullOrWhiteSpace($Row.Driver)) {
            $plan.Action = "Blocked"
            $plan.Reason = "no driver name is given"
            return $plan
        }
        if ($InstalledDrivers.Count -gt 0 -and $Row.Driver -notin $InstalledDrivers) {
            $plan.Action = "Blocked"
            $plan.Reason = "driver is not installed: $($Row.Driver)"
            return $plan
        }
    }

    if ($plan.ChangeDriver -or $plan.ChangePort) {
        $plan.Action = "Change"
    }
    return $plan
}

Write-Host ""
Show-Separator
Write-Host "Printer Registration" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# ========================================
# Step 1: Collect Printers from Hostlist Environment Variables
# ========================================
Show-Info "Loading printer settings..."

$printers = @()

for ($i = 1; $i -le 10; $i++) {
    $name   = [Environment]::GetEnvironmentVariable("SELECTED_PRINTER_${i}_NAME")
    $driver = [Environment]::GetEnvironmentVariable("SELECTED_PRINTER_${i}_DRIVER")
    $port   = [Environment]::GetEnvironmentVariable("SELECTED_PRINTER_${i}_PORT")

    if (-not [string]::IsNullOrEmpty($name)) {
        $printers += [PSCustomObject]@{
            Source = "Hostlist"
            Label  = "Printer $i"
            Name   = $name
            Driver = $driver
            Port   = $port
        }
    }
}

# ========================================
# Step 1.5: Collect Printers from printer_list.csv (optional)
# ========================================
# TargetHost column: empty = all hosts, value = exact match with SELECTED_NEW_PCNAME.
# Comparison is case-insensitive.
$csvPath = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot "printer_list.csv")
$currentHost = [Environment]::GetEnvironmentVariable("SELECTED_NEW_PCNAME")

if (Test-Path $csvPath) {
    $csvItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
        -RequiredColumns @("Enabled", "TargetHost", "PrinterName", "DriverName", "PortAddress")

    if ($null -eq $csvItems) {
        Show-Warning "Failed to load printer_list.csv (continuing with hostlist only)"
    }
    else {
        $matched = 0
        foreach ($row in @($csvItems)) {
            $targetHost = if ($null -ne $row.TargetHost) { $row.TargetHost.Trim() } else { "" }
            $isAllHosts = [string]::IsNullOrEmpty($targetHost)
            $isMatch = $isAllHosts -or ($targetHost -ieq $currentHost)

            if (-not $isMatch) { continue }

            $printers += [PSCustomObject]@{
                Source = "CSV"
                Label  = if ($isAllHosts) { "All hosts" } else { "Host: $targetHost" }
                Name   = $row.PrinterName
                Driver = $row.DriverName
                Port   = $row.PortAddress
            }
            $matched++
        }
        if ($matched -gt 0) {
            Show-Info "printer_list.csv: $matched entries matched current host"
        }
    }
}

if ($printers.Count -eq 0) {
    Show-Info "No printers to register (no hostlist entries and no matching CSV entries)"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No printers to register")
}

# Mark entries that contradict an earlier one. Applying both would rewrite the
# printer back and forth on every run.
$firstByName = @{}
foreach ($p in $printers) {
    $conflict = $false
    $key = "$($p.Name)"
    if ($firstByName.ContainsKey($key)) {
        $first = $firstByName[$key]
        $conflict = ($first.Driver -ne $p.Driver) -or ($first.Port -ne $p.Port)
    }
    else {
        $firstByName[$key] = $p
    }
    $p | Add-Member -NotePropertyName Conflict -NotePropertyValue $conflict
}

# Driver existence check
Show-Info "Checking driver existence..."

$installedDrivers = @()
try {
    $installedDrivers = @(Get-PrinterDriver -ErrorAction Stop | Select-Object -ExpandProperty Name)
}
catch {
    Show-Warning "Failed to list drivers: $_"
}

# ========================================
# Step 2: Display & Confirm Settings
# ========================================
Write-Host ""
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "The following printers will be registered or corrected:" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

$idx = 1
foreach ($p in $printers) {
    $tag = "[{0,-8}]" -f $p.Source
    $plan = Get-PrinterPlan -Row $p -InstalledDrivers $installedDrivers
    $marker, $markerColor = switch ($plan.Action) {
        "Create"  { "[CREATE]", "White" }
        "Change"  { "[CHANGE]", "Yellow" }
        "Match"   { "[SKIP]", "Gray" }
        "Blocked" { "[BLOCKED]", "Red" }
    }
    Write-Host "  $tag $idx. $($p.Label)  $marker" -ForegroundColor $markerColor
    Write-Host "    Name:       $($p.Name)" -ForegroundColor White
    Write-Host "    Driver:     $($p.Driver)" -ForegroundColor White
    Write-Host "    Port (IP):  $($p.Port)" -ForegroundColor White
    if ($plan.Action -eq "Change") {
        if ($plan.ChangeDriver) {
            Write-Host "    Driver: $($plan.Printer.DriverName) -> $($p.Driver)" -ForegroundColor Yellow
        }
        if ($plan.ChangePort) {
            Write-Host "    Port:   $($plan.Printer.PortName) -> $($plan.PortName)" -ForegroundColor Yellow
        }
    }
    elseif ($plan.Action -eq "Blocked") {
        Write-Host "    Will fail: $($plan.Reason)" -ForegroundColor Red
    }
    Write-Host ""
    $idx++
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

$missingDrivers = @()
foreach ($p in $printers) {
    if ($installedDrivers.Count -gt 0 -and $p.Driver -notin $installedDrivers) {
        $missingDrivers += $p
    }
}

if ($missingDrivers.Count -gt 0) {
    Write-Host ""
    Show-Warning "The following drivers are not installed:"
    foreach ($m in $missingDrivers) {
        Write-Host "  - $($m.Driver) ($($m.Source): $($m.Name))" -ForegroundColor Yellow
    }
    Write-Host ""
    Write-Host "  Please install drivers first via [6] Printer Drivers menu" -ForegroundColor Yellow
    Write-Host ""
}

$cancelResult = Confirm-ModuleExecution -Message "Do you want to proceed with registration?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Step 5: Registration Loop
# ========================================
$successCount = 0
$skipCount = 0
$failCount = 0

foreach ($p in $printers) {
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "[Processing] $($p.Source): $($p.Name)" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Yellow

    # Planned again here: the state may have changed since the preview
    $plan = Get-PrinterPlan -Row $p -InstalledDrivers $installedDrivers
    $portName = $plan.PortName

    if ($plan.Action -eq "Blocked") {
        Show-Error "Cannot register printer: $($p.Name) - $($plan.Reason)"
        $failCount++
        Write-Host ""
        continue
    }

    if ($plan.Action -eq "Match") {
        Show-Skip "Printer already registered as listed: $($p.Name)"
        $skipCount++
        Write-Host ""
        continue
    }

    # --- Create Port ---
    if ($null -ne $plan.Port) {
        Show-Info "Port already exists: $portName"
    }
    else {
        Show-Info "Creating TCP/IP Port: $portName ($($p.Port))"
        try {
            Add-PrinterPort -Name $portName -PrinterHostAddress $($p.Port) -ErrorAction Stop
            Show-Success "Port created: $portName"
        }
        catch {
            Show-Error "Failed to create port: $portName - $_"
            $failCount++
            Write-Host ""
            continue
        }
    }

    # --- Correct Registered Printer ---
    if ($plan.Action -eq "Change") {
        # Only what differs is passed, in one call. The previous values are
        # logged because a run with an outdated list replaces manual changes.
        $setParams = @{ InputObject = $plan.Printer; ErrorAction = "Stop" }
        Show-Info "Correcting printer: $($p.Name)"
        if ($plan.ChangeDriver) {
            Show-Info "  Driver: $($plan.Printer.DriverName) -> $($p.Driver)"
            $setParams.DriverName = $p.Driver
        }
        if ($plan.ChangePort) {
            Show-Info "  Port: $($plan.Printer.PortName) -> $portName"
            $setParams.PortName = $portName
        }

        try {
            Set-Printer @setParams
            Show-Success "Printer corrected: $($p.Name)"
            $successCount++
        }
        catch {
            Show-Error "Failed to correct printer: $($p.Name) - $_ (jobs in queue: $($plan.Printer.JobCount))"
            $failCount++
        }
        Write-Host ""
        continue
    }

    # --- Create Printer ---
    Show-Info "Creating printer: $($p.Name)"

    try {
        Add-Printer -Name $p.Name -DriverName $p.Driver -PortName $portName -ErrorAction Stop
        Show-Success "Printer created: $($p.Name)"
        $successCount++
    }
    catch {
        Show-Error "Failed to create printer: $($p.Name) - $_"
        $failCount++
    }

    Write-Host ""
}

# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
# Read back each expected printer and confirm: existence, type, driver name, port address.
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Post-Apply Verification" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

$verifyPass = 0
$verifyFail = 0

foreach ($p in $printers) {
    $expectedPortName = "IP_$($p.Port)"
    $actualPrinter = Get-ExactPrinter -Name $p.Name
    $actualPort = Get-PrinterPort -Name $expectedPortName -ErrorAction SilentlyContinue

    $printerOk = $null -ne $actualPrinter
    $typeOk    = $printerOk -and ("$($actualPrinter.Type)" -eq "Local")
    $driverOk  = $printerOk -and ($actualPrinter.DriverName -eq $p.Driver)
    $portOk    = $null -ne $actualPort -and ($actualPort.PrinterHostAddress -eq $p.Port)
    $bindingOk = $printerOk -and ($actualPrinter.PortName -eq $expectedPortName)

    if ($printerOk -and $typeOk -and $driverOk -and $portOk -and $bindingOk) {
        Write-Host "  [VERIFIED] $($p.Name)" -ForegroundColor Green
        $verifyPass++
    }
    else {
        $reason = @()
        if (-not $printerOk) { $reason += "printer not found" }
        if ($printerOk -and -not $typeOk) { $reason += "not a local printer (Type: $($actualPrinter.Type))" }
        if ($printerOk -and -not $driverOk) { $reason += "driver mismatch ($($actualPrinter.DriverName))" }
        if (-not $portOk) { $reason += "port mismatch" }
        if ($printerOk -and -not $bindingOk) { $reason += "binding mismatch ($($actualPrinter.PortName))" }
        Write-Host "  [VERIFY FAILED] $($p.Name) - $($reason -join ', ')" -ForegroundColor Red
        $verifyFail++
    }
}

Write-Host ""
$verified = ($verifyFail -eq 0)

# ========================================
# Step 6: Result Summary
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Registration Results" -Verified $verified)
