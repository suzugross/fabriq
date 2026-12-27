
# ========================================
# Process Killer Script
# ========================================
# Forcibly stop the processes listed in process_list.csv.
# Does nothing when the target process is not running (idempotent).
#
# [NOTES]
# - ProcessName is the name without .exe (a trailing .exe is ignored).
#   "*" and "?" are wildcards; "[" and "]" are ordinary characters.
# - fabriq itself, and processes Windows cannot run without, are never stopped.
# - Without admin privileges, processes owned by other users may not be killable
# ========================================

Write-Host ""
Show-Separator
Write-Host "Process Killer" -ForegroundColor Cyan
Show-Separator
Write-Host ""

$stopWaitSeconds    = 5   # for a stopped process to disappear
$restartWaitSeconds = 2   # before looking for processes that came back

# Windows stops with an error, or signs the user out, when one of these ends.
$criticalNames = @(
    'System', 'Idle', 'Registry', 'Secure System', 'Memory Compression',
    'smss', 'csrss', 'wininit', 'winlogon', 'services', 'lsass', 'LsaIso', 'svchost'
)

function ConvertTo-NamePattern {
    param([string]$Name)
    return '^' + [regex]::Escape($Name).Replace('\*', '.*').Replace('\?', '.') + '$'
}

# Processes that fabriq needs to go on: this PowerShell and its console window
function Get-OwnProcessId {
    $PID
    try {
        $own = Get-CimInstance Win32_Process -Filter "ProcessId = $PID" -ErrorAction Stop
        Get-CimInstance Win32_Process -Filter "Name = 'conhost.exe'" -ErrorAction Stop |
            Where-Object { $_.ProcessId -eq $own.ParentProcessId -or $_.ParentProcessId -eq $PID } |
            ForEach-Object { [int]$_.ProcessId }
    }
    catch {
        # Which console is ours is unknown, so keep all of them
        Get-Process -Name conhost -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }
    }
}

function Find-TargetProcess {
    param($Target)
    $all = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match $Target.Pattern })
    return [PSCustomObject]@{
        Stop = @($all | Where-Object { $ownIds -notcontains $_.Id })
        Own  = @($all | Where-Object { $ownIds -contains $_.Id })
    }
}

# The start time tells a process from a later one with the same number.
function Get-ProcessKey {
    param($Process)
    $started = try { $Process.StartTime.Ticks } catch { '' }
    return "$($Process.Id)/$started"
}


# ========================================
# Step 1: Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "process_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "ProcessName", "Description")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load process_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}


# ========================================
# Step 2: Prerequisite check
# ========================================
# Rows that must not run are marked here and counted as failures in Step 5.
$ownIds = @(Get-OwnProcessId)

$targets = @(foreach ($item in $enabledItems) {
    $name    = "$($item.ProcessName)".Trim() -replace '\.exe$', ''
    $pattern = ConvertTo-NamePattern $name
    $reason  = ''
    if ($name -eq '') {
        $reason = "ProcessName is empty"
    }
    elseif (($name -replace '[*?\s]', '') -eq '') {
        $reason = "ProcessName '$name' would match every process"
    }
    else {
        $critical = @($criticalNames | Where-Object { $_ -match $pattern })
        if ($critical.Count -gt 0) { $reason = "'$name' matches a process Windows cannot run without: $($critical -join ', ')" }
    }
    [PSCustomObject]@{ Name = $name; Pattern = $pattern; Description = $item.Description; Reason = $reason }
})


# ========================================
# Step 3: Dry-run summary before execution
# ========================================
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Target Processes" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

foreach ($target in $targets) {
    if ($target.Reason) {
        Write-Host "  [INVALID] $($target.Description)" -ForegroundColor Red
        Write-Host "    $($target.Reason)" -ForegroundColor Red
        Write-Host ""
        continue
    }
    $found = Find-TargetProcess $target
    if ($found.Stop.Count -gt 0) {
        Write-Host "  [Running] $($target.Description)" -ForegroundColor Yellow
        Write-Host "    Process: $($target.Name)  ($($found.Stop.Count) instance(s))" -ForegroundColor DarkGray
    }
    else {
        Write-Host "  [Not Running] $($target.Description)" -ForegroundColor DarkGray
        Write-Host "    Process: $($target.Name)" -ForegroundColor DarkGray
    }
    if ($found.Own.Count -gt 0) {
        Write-Host "    fabriq itself also has this name and is left running" -ForegroundColor DarkGray
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""


# ========================================
# Step 4: User confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Terminate the above running processes?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Apply-settings loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0
$stopped      = @()

foreach ($target in $targets) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Processing: $($target.Description)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    if ($target.Reason) {
        Show-Error $target.Reason
        Write-Host ""
        $failCount++
        continue
    }

    $found = Find-TargetProcess $target
    if ($found.Own.Count -gt 0) {
        Show-Warning "Left running, because it is fabriq itself: $((@($found.Own | ForEach-Object { "$($_.ProcessName) ($($_.Id))" })) -join ', ')"
    }

    # ----------------------------------------
    # Idempotency: skip when the process is not running
    # ----------------------------------------
    if ($found.Stop.Count -eq 0) {
        Show-Skip "Already not running: $($target.Name)"
        Write-Host ""
        $skipCount++
        continue
    }

    # ----------------------------------------
    # Main work: force-stop, then wait until they are gone
    # ----------------------------------------
    $keys = @($found.Stop | ForEach-Object { Get-ProcessKey $_ })
    $lastError = ''
    $refused = @()
    foreach ($process in $found.Stop) {
        try { Stop-Process -InputObject $process -Force -ErrorAction Stop }
        catch {
            $lastError = "$($_.Exception.Message)"
            $refused += Get-ProcessKey $process
        }
    }

    $deadline = (Get-Date).AddSeconds($stopWaitSeconds)
    while ($true) {
        $left = @((Find-TargetProcess $target).Stop | Where-Object { $keys -contains (Get-ProcessKey $_) })
        # Waiting does not help for one that refused, for example "access denied"
        $ending = @($left | Where-Object { $refused -notcontains (Get-ProcessKey $_) })
        if ($ending.Count -eq 0 -or (Get-Date) -ge $deadline) { break }
        Start-Sleep -Milliseconds 200
    }

    if ($left.Count -eq 0) {
        Show-Success "Terminated: $($target.Name)  ($($found.Stop.Count) instance(s))"
        $successCount++
        $stopped += $target
    }
    else {
        Show-Error "Failed to terminate: $($target.Name)  ($($left.Count) of $($found.Stop.Count) still running) $lastError"
        $failCount++
    }

    Write-Host ""
}


# ========================================
# Step 5.5: Post-apply verification
# ========================================
# Some programs are started again at once by a watcher.
$restarted = @()
if ($stopped.Count -gt 0) {
    Start-Sleep -Seconds $restartWaitSeconds
    foreach ($target in $stopped) {
        # Windows itself starts explorer again; that is how it should be
        $back = @((Find-TargetProcess $target).Stop | Where-Object { $_.ProcessName -ne 'explorer' })
        if ($back.Count -eq 0) { continue }
        Show-Warning "Verification: started again after it was terminated: $($target.Name)  ($($back.Count) instance(s))"
        $restarted += $target.Name
    }
    if ($restarted.Count -gt 0) { Write-Host "" }
}


# ========================================
# Step 6: Aggregate and return result
# ========================================
$suffix = if ($restarted.Count -gt 0) { "(started again: $($restarted -join ', '))" } else { "" }
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Process Killer Results" -MessageSuffix $suffix `
    -Verified (($failCount + $restarted.Count) -eq 0))
