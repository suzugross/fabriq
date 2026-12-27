# ========================================
# Generic Process Runner Script
# ========================================
# Generic module that runs arbitrary EXE files defined in a CSV.
#
# [NOTES]
# - ExecutablePath accepts absolute paths, environment variables,
#   or paths relative to WorkingDirectory
# - When WorkingDirectory is empty, paths are resolved relative to the MODULE
#   DATA ROOT through Resolve-ModuleDataPath, so a profile data folder (PDF)
#   can ship process_list.csv AND the payload it names
#   (dev/PROFILE_DATA_OVERLAY_PLAN.md). Without an overlay context the
#   resolution is an identity mapping = pre-overlay behavior.
# - Required=1 (optional column): a missing executable counts as a failure
#   instead of a skip, so ErrorMode and __GATE__ can react to it
# ========================================

Write-Host ""
Show-Separator
Write-Host "Generic Process Runner" -ForegroundColor Cyan
Show-Separator
Write-Host ""


# ========================================
# Step 1: Load CSV
# ========================================
$csvPath = Join-Path $PSScriptRoot "process_list.csv"

$processList = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "Description", "ExecutablePath", "Arguments", "WorkingDirectory", "TimeoutSec", "SuccessCodes", "NoNewWindow")

if ($null -eq $processList) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load process_list.csv")
}
if ($processList.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled process entries")
}
Write-Host ""


# ========================================
# Step 2: Path resolution
# ========================================
# Resolved once up front so the dry-run summary and the execution loop can
# never disagree about which file a row points at (script_looper uses the same
# _ResolvedPath pattern).
#
# The module data root is the profile-side module folder while an overlay is
# active, otherwise $PSScriptRoot. Using it as the default working directory
# keeps the documented "CWD = module root" semantics while pointing
# CWD-relative references at the active data set.
$moduleDataRoot = Resolve-ModuleDataPath -Path $PSScriptRoot

foreach ($proc in $processList) {
    $workDir = if (-not [string]::IsNullOrWhiteSpace($proc.WorkingDirectory)) {
        Expand-UserEnvironmentVariables ($proc.WorkingDirectory)
    } else {
        ""
    }

    # A blank ExecutablePath must short-circuit: Expand-UserEnvironmentVariables
    # rejects an empty mandatory string, and an empty relative path would
    # resolve to a directory that then looks like a valid target.
    $fullPath = ""
    if (-not [string]::IsNullOrWhiteSpace($proc.ExecutablePath)) {
        $exePath = Expand-UserEnvironmentVariables ($proc.ExecutablePath)
        if ([System.IO.Path]::IsPathRooted($exePath)) {
            $fullPath = $exePath
        } elseif (-not [string]::IsNullOrWhiteSpace($workDir)) {
            $fullPath = Join-Path $workDir $exePath
        } else {
            $fullPath = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot $exePath)
        }
    }

    $execWorkDir = if (-not [string]::IsNullOrWhiteSpace($workDir)) { $workDir } else { $moduleDataRoot }

    $null = $proc | Add-Member -NotePropertyName "_ResolvedPath" -NotePropertyValue $fullPath -Force
    $null = $proc | Add-Member -NotePropertyName "_WorkDir"      -NotePropertyValue $execWorkDir -Force

    # Optional column. An unknown value counts as required: a typo must not
    # turn a row that has to run into a silent skip.
    $requiredValue = "$($proc.Required)".Trim()
    if ($requiredValue -notin @('', '0', '1')) {
        Show-Warning "$($proc.Description) : unknown Required value '$requiredValue' - treated as 1"
    }
    $null = $proc | Add-Member -NotePropertyName "_Required" -NotePropertyValue ($requiredValue -notin @('', '0')) -Force
}


# ========================================
# Step 3: Dry-run summary before execution
# ========================================
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Process Execution List" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

$missingCount         = 0
$missingRequiredCount = 0

foreach ($proc in $processList) {
    $fullPath = $proc._ResolvedPath

    # Format parameters for display
    $exists  = (-not [string]::IsNullOrWhiteSpace($fullPath)) -and (Test-Path -LiteralPath $fullPath -PathType Leaf)
    $timeout = if ([string]::IsNullOrWhiteSpace($proc.TimeoutSec) -or $proc.TimeoutSec -eq '0') { "None" } else { "$($proc.TimeoutSec)s" }
    $codes   = if ([string]::IsNullOrWhiteSpace($proc.SuccessCodes)) { "0" } else { $proc.SuccessCodes }
    $window  = if ($proc.NoNewWindow -eq '1') { "NoNewWindow" } else { "NewWindow" }
    $dispWorkDir = if (-not [string]::IsNullOrWhiteSpace($proc.WorkingDirectory)) { $proc._WorkDir } else { "(default: $($proc._WorkDir))" }

    if ($exists) {
        Write-Host "  $($proc.Description)" -ForegroundColor Yellow
        Write-Host "    EXE:      $fullPath"
        Write-Host "    WorkDir:  $dispWorkDir"
        Write-Host "    Timeout:  $timeout / SuccessCodes: $codes / Window: $window"
        if (-not [string]::IsNullOrWhiteSpace($proc.Arguments)) {
            Write-Host "    Args:     $($proc.Arguments)"
        }
        if (-not [string]::IsNullOrWhiteSpace($proc.WaitProcessName)) {
            Write-Host "    WaitFor:  $($proc.WaitProcessName) (poll until process exits)"
        }
        if ($proc._Required) {
            Write-Host "    Required: Yes"
        }
    }
    else {
        $missingTag = if ($proc._Required) { "[NOT FOUND - REQUIRED]" } else { "[NOT FOUND]" }
        Write-Host "  $($proc.Description) $missingTag" -ForegroundColor Red
        if ([string]::IsNullOrWhiteSpace($fullPath)) {
            Write-Host "    EXE:      (ExecutablePath is empty)"
        }
        else {
            Write-Host "    EXE:      $fullPath"
        }
        $missingCount++
        if ($proc._Required) { $missingRequiredCount++ }
    }
    Write-Host ""
}

Write-Host "----------------------------------------" -ForegroundColor White
Write-Host ""

if ($missingCount -gt 0) {
    Show-Warning "$missingCount executable(s) not found"
    if ($missingCount -gt $missingRequiredCount) {
        Show-Info "Missing executables will be skipped during execution"
    }
    if ($missingRequiredCount -gt 0) {
        Show-Warning "$missingRequiredCount of them are marked Required and will be counted as failures"
    }
    Write-Host ""
}


# ========================================
# Step 4: User confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Proceed with process execution?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Process-execution loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0

foreach ($proc in $processList) {
    $desc = $proc.Description

    # --- Resolved in Step 2 ---
    $fullPath = $proc._ResolvedPath

    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Executing: $desc" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    # --- Existence check ---
    $missingReason = ""
    if ([string]::IsNullOrWhiteSpace($fullPath)) {
        $missingReason = "ExecutablePath is empty"
    }
    elseif (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
        $missingReason = "Executable not found: $fullPath"
    }
    if ($missingReason) {
        if ($proc._Required) {
            Show-Error "$desc : $missingReason (Required)"
            $failCount++
        }
        else {
            Show-Skip $missingReason
            $skipCount++
        }
        Write-Host ""
        continue
    }

    # --- Format parameters ---
    $successCodes = if ([string]::IsNullOrWhiteSpace($proc.SuccessCodes)) { "0" } else { $proc.SuccessCodes }
    $timeoutSec   = if ([string]::IsNullOrWhiteSpace($proc.TimeoutSec) -or $proc.TimeoutSec -eq '0') { 0 } else { [int]$proc.TimeoutSec }
    $successList  = @($successCodes -split ',' | ForEach-Object { [int]$_.Trim() })

    # --- Working directory (resolved in Step 2) ---
    $execWorkDir = $proc._WorkDir

    # --- Build the Start-Process arguments (used when a new window is opened) ---
    $spParams = @{
        FilePath         = $fullPath
        WorkingDirectory = $execWorkDir
        PassThru         = $true
    }

    if (-not [string]::IsNullOrWhiteSpace($proc.Arguments)) {
        $spParams.ArgumentList = $proc.Arguments
    }

    # An exe that carries the Mark of the Web makes Start-Process stop at the
    # "Open File - Security Warning" dialog before it returns, so TimeoutSec
    # cannot rescue it. NoNewWindow=1 does not go through that dialog.
    # The catch covers media without stream support, which hold no mark.
    $stillMarked = $false
    try {
        Remove-ZoneIdentifier -Path $fullPath
        $stillMarked = [bool](Get-Item -LiteralPath $fullPath -Stream Zone.Identifier -ErrorAction SilentlyContinue)
    }
    catch { }
    if ($stillMarked -and $proc.NoNewWindow -ne '1') {
        Show-Warning "Mark of the Web could not be removed (read-only file?). A security warning dialog may block: $fullPath"
    }

    try {
        if ($proc.NoNewWindow -eq '1') {
            # Not Start-Process: with -NoNewWindow its ExitCode is empty when the
            # process ends before the handle is read, and a successful run is
            # then reported as an error.
            # .NET does not follow Set-Location, so relative paths are made full.
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName         = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($fullPath)
            $psi.Arguments        = [string]$proc.Arguments
            $psi.WorkingDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($execWorkDir)
            $psi.UseShellExecute  = $false
            $process = [System.Diagnostics.Process]::Start($psi)
        }
        else {
            $process = Start-Process @spParams
            $null = $process.Handle
        }

        Show-Info "Process started (PID: $($process.Id))"

        # --- Timeout watch ---
        $timedOut = $false
        $stillRunning = $false
        # Default ceiling for the WaitProcessName polling phase when
        # TimeoutSec=0 (the Guide promises that phase is hang-proof).
        # The MAIN Wait-Process below stays unlimited by documented
        # design (operator-interactive GUI installers).
        $defaultPollCeilingSec = 3600
        if ($timeoutSec -gt 0) {
            $null = $process | Wait-Process -Timeout $timeoutSec -ErrorAction SilentlyContinue
            if (-not $process.HasExited) {
                $timedOut = $true
                Show-Error "Timeout ($($timeoutSec)s exceeded). Killing process..."
                $process | Stop-Process -Force -ErrorAction SilentlyContinue
            }
        } else {
            $process | Wait-Process
        }

        # --- Post-execution process polling (WaitProcessName) ---
        $waitProcessName = if (
            ($proc.PSObject.Properties.Name -contains 'WaitProcessName') -and
            (-not [string]::IsNullOrWhiteSpace($proc.WaitProcessName))
        ) { $proc.WaitProcessName } else { "" }

        if (-not [string]::IsNullOrWhiteSpace($waitProcessName) -and -not $timedOut) {
            Show-Info "Waiting for process '$waitProcessName' to complete..."
            $pollInterval = 5
            $elapsed = 0
            # Explicit TimeoutSec keeps its documented kill-on-timeout
            # behavior. TimeoutSec=0 used to poll forever here (while a
            # zombie child has no operator-visible UI to act on); it now
            # gets the default ceiling WITHOUT killing - a legitimately
            # slow installer must not be shot at an arbitrary cap, so the
            # item is counted as Error and the process is left running
            # for the operator / ErrorMode to decide.
            $pollCeilingSec = if ($timeoutSec -gt 0) { $timeoutSec } else { $defaultPollCeilingSec }
            while ($true) {
                $running = Get-Process -Name $waitProcessName -ErrorAction SilentlyContinue
                if (-not $running) { break }
                $elapsed += $pollInterval
                if ($elapsed -ge $pollCeilingSec) {
                    if ($timeoutSec -gt 0) {
                        $timedOut = $true
                        Show-Error "Timeout ($($timeoutSec)s exceeded) while waiting for '$waitProcessName'"
                        $running | Stop-Process -Force -ErrorAction SilentlyContinue
                    }
                    else {
                        $stillRunning = $true
                        Show-Error "'$waitProcessName' still running after default ceiling (${defaultPollCeilingSec}s) - NOT killed"
                    }
                    break
                }
                Start-Sleep -Seconds $pollInterval
            }
            if (-not $timedOut -and -not $stillRunning) {
                Show-Success "Process '$waitProcessName' has completed"
            }
        }

        $exitCode = $process.ExitCode

        # --- Decide the result ---
        if ($timedOut) {
            Show-Error "$desc : Timed out after $($timeoutSec)s"
            $failCount++
        }
        elseif ($stillRunning) {
            Show-Error "$desc : '$waitProcessName' still running after ${defaultPollCeilingSec}s ceiling (left running)"
            $failCount++
        }
        elseif ($null -eq $exitCode) {
            Show-Error "$desc : finished, but its exit code could not be read"
            $failCount++
        }
        elseif ($exitCode -in $successList) {
            Show-Success "$desc (ExitCode: $exitCode)"
            $successCount++
        }
        else {
            Show-Error "$desc (ExitCode: $exitCode, Expected: $successCodes)"
            $failCount++
        }
    }
    catch {
        Show-Error "$desc : $($_.Exception.Message)"
        $failCount++
    }

    Write-Host ""
}


# ========================================
# Step 6: Aggregate and return result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Process Runner Results")
