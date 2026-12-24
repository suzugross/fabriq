# ========================================
# Robocopy Config Script
# ========================================
# Executes Robocopy jobs defined in robocopy_list.csv.
# Arguments are built from CSV flag columns (Recursive, Mirror,
# CopyACL, SkipOlder) with a CustomOptions escape hatch.
# Optional FileFilter column enables single-file or wildcard copy.
#
# [NOTES]
# - Requires administrator privileges for some operations
# - Robocopy ExitCode 0-7 = success/warning, 8+ = failure
# - Source must exist; Destination reachability is delegated to Robocopy
# - A source on a share with AuthUser/AuthPass is looked up after the sign-in
# - Baseline /R:3 /W:5 /NP is always applied (safeguard)
# - UNC authentication via optional AuthUser/AuthPass columns
# ========================================

Write-Host ""
Show-Separator
Write-Host "Robocopy" -ForegroundColor Cyan
Show-Separator
Write-Host ""


# ========================================
# Helper Functions
# ========================================

# After "net use /delete" the server can keep the session of the previous user
# for a while (about 14 s was seen). Another user name for the same server is
# refused until then, with ERROR_NETNAME_DELETED (64) or
# ERROR_SESSION_CREDENTIAL_CONFLICT (1219). Only these two are tried again: a
# wrong password must fail at once, or the account could be locked out.
$SIGN_IN_RETRY_ERRORS  = @(64, 1219)
$SIGN_IN_RETRY_DELAY   = 2
$SIGN_IN_RETRY_SECONDS = 30
$SIGN_IN_MAX_TRIES     = 15

# Returns "\\server\share" of a UNC path, otherwise $null.
function Get-UncShareRoot {
    param([string]$Path)
    if ($Path -match '^(\\\\[^\\]+\\[^\\]+)') { return $Matches[1] }
    return $null
}

# Loads the API that connects to a share. Throws when it cannot be compiled.
# The API is used instead of "net use" because net.exe takes the password
# either as an argument, where process-creation auditing (Event 4688) records
# it, or from its prompt, which does not work with piped input. The API never
# prompts, and "net use /delete" removes the connection.
function Initialize-NetworkApi {
    if (([System.Management.Automation.PSTypeName]'FabriqRobocopy.Network').Type) { return }
    Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace FabriqRobocopy
{
    public static class Network
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct NETRESOURCE
        {
            public int Scope;
            public int Type;
            public int DisplayType;
            public int Usage;
            public string LocalName;
            public string RemoteName;
            public string Comment;
            public string Provider;
        }

        [DllImport("mpr.dll", EntryPoint = "WNetAddConnection2W", CharSet = CharSet.Unicode)]
        private static extern int WNetAddConnection2(ref NETRESOURCE resource, string password, string user, int flags);

        private const int ResourceTypeDisk = 1;
        private const int ConnectTemporary = 4;

        // The SMB client, a fixed name in every Windows language. Without it,
        // Windows also tries WebDAV after a refusal, which takes 20 s or more.
        private const string SmbProvider = "Microsoft Windows Network";

        // Connects without a drive letter. Returns 0 or the Win32 error code.
        public static int Connect(string share, string user, string password)
        {
            NETRESOURCE resource = new NETRESOURCE();
            resource.Type = ResourceTypeDisk;
            resource.RemoteName = share;
            resource.Provider = SmbProvider;
            return WNetAddConnection2(ref resource, password, user, ConnectTemporary);
        }
    }
}
'@
}


# ========================================
# Step 1: CSV reading
# ========================================
$csvPath = Join-Path $PSScriptRoot "robocopy_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("Enabled", "ID", "Source", "Destination", "Recursive", "Mirror", "CopyACL", "SkipOlder")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load robocopy_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}


# ========================================
# Step 2: Pre-flight check
# ========================================
$robocopyPath = Get-Command "robocopy.exe" -ErrorAction SilentlyContinue
if (-not $robocopyPath) {
    Show-Error "robocopy.exe not found on this system."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "robocopy.exe not found")
}


# ========================================
# Step 3: Pre-execution display
# ========================================
Write-Host ""
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Robocopy Jobs" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

foreach ($item in $enabledItems) {
    $displayName = if ($item.Description) { $item.Description } else { "Job $($item.ID)" }

    # Source existence check for display. A share that needs a sign-in is not
    # touched yet: it would look missing, and access with the current account
    # can make Windows refuse the other user name later (error 1219).
    $useAuth = -not [string]::IsNullOrWhiteSpace($item.AuthUser) -and
               -not [string]::IsNullOrWhiteSpace($item.AuthPass)

    if ($useAuth -and (Get-UncShareRoot $item.Source)) {
        Write-Host "  [CHECK AFTER SIGN-IN] $displayName" -ForegroundColor Yellow
    }
    elseif (Test-Path $item.Source) {
        Write-Host "  [READY] $displayName" -ForegroundColor Yellow
    }
    else {
        Write-Host "  [SRC NOT FOUND] $displayName" -ForegroundColor Red
    }

    Write-Host "    ID:   $($item.ID)" -ForegroundColor DarkGray
    Write-Host "    Src:  $($item.Source)" -ForegroundColor DarkGray
    Write-Host "    Dst:  $($item.Destination)" -ForegroundColor DarkGray
    if (-not [string]::IsNullOrWhiteSpace($item.FileFilter)) {
        Write-Host "    Filter: $($item.FileFilter)" -ForegroundColor DarkGray
    }

    # Build flag summary for display
    $flags = @()
    if ($item.Mirror -eq "1")    { $flags += "MIR" }
    elseif ($item.Recursive -eq "1") { $flags += "E" }
    if ($item.CopyACL -eq "1")   { $flags += "COPYALL" }
    if ($item.SkipOlder -eq "1") { $flags += "XO" }
    $flagStr = if ($flags.Count -gt 0) { ($flags -join ", ") } else { "(none)" }
    Write-Host "    Flags: $flagStr" -ForegroundColor DarkGray

    if (-not [string]::IsNullOrWhiteSpace($item.CustomOptions)) {
        Write-Host "    Custom: $($item.CustomOptions)" -ForegroundColor DarkGray
    }

    # Show auth info (user only, never password)
    if (-not [string]::IsNullOrWhiteSpace($item.AuthUser)) {
        Write-Host "    Auth: $($item.AuthUser)" -ForegroundColor DarkGray
    }

    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""


# ========================================
# Step 4: Confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Execute the above Robocopy jobs?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Execution loop
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0

foreach ($item in $enabledItems) {
    $displayName = if ($item.Description) { $item.Description } else { "Job $($item.ID)" }

    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Executing: $displayName" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    $useAuth = -not [string]::IsNullOrWhiteSpace($item.AuthUser) -and
               -not [string]::IsNullOrWhiteSpace($item.AuthPass)
    $checkAfterSignIn = $useAuth -and $null -ne (Get-UncShareRoot $item.Source)

    # ----------------------------------------
    # Source existence check (outside try)
    # ----------------------------------------
    if (-not $checkAfterSignIn -and -not (Test-Path $item.Source)) {
        Show-Error "Source not found: $($item.Source)"
        Write-Host ""
        $failCount++
        continue
    }

    # ----------------------------------------
    # UNC authentication: connect to the shares
    # ----------------------------------------
    $connectedShares = @()
    $authFailed = $false

    if ($useAuth) {
        # Extract unique UNC share roots from Source and Destination
        $uncShares = @()
        foreach ($path in @($item.Source, $item.Destination)) {
            $share = Get-UncShareRoot $path
            if ($share -and $uncShares -inotcontains $share) {
                $uncShares += $share
            }
        }

        # Connect
        foreach ($share in $uncShares) {
            Show-Info "Authenticating: $share (User: $($item.AuthUser))"

            try {
                Initialize-NetworkApi
                $timer = [System.Diagnostics.Stopwatch]::StartNew()
                $try = 1
                while ($true) {
                    # Called directly: an argument of a PowerShell function
                    # could be written to the PowerShell event log
                    $connectError = [FabriqRobocopy.Network]::Connect($share, $item.AuthUser, $item.AuthPass)
                    if ($SIGN_IN_RETRY_ERRORS -notcontains $connectError) { break }
                    if ($try -ge $SIGN_IN_MAX_TRIES -or $timer.Elapsed.TotalSeconds -ge $SIGN_IN_RETRY_SECONDS) { break }
                    if ($try -eq 1) {
                        Show-Info "The previous connection is still closing (error $connectError). Trying again for up to $SIGN_IN_RETRY_SECONDS seconds..."
                    }
                    Start-Sleep -Seconds $SIGN_IN_RETRY_DELAY
                    $try++
                }
                if ($connectError -ne 0) {
                    Show-Error "Connection failed (error ${connectError}): $share"
                    Write-Host "  $((New-Object System.ComponentModel.Win32Exception $connectError).Message)" -ForegroundColor DarkGray
                    $authFailed = $true
                    break
                }
            }
            catch {
                # Without $_: no exception text can bring the password to the log
                Show-Error "Connection failed (API not available): $share"
                $authFailed = $true
                break
            }

            Show-Success "Connected: $share"
            $connectedShares += $share
        }
    }

    # If authentication failed, cleanup and skip this job
    if ($authFailed) {
        foreach ($s in $connectedShares) {
            & net use $s /delete /y 2>&1 | Out-Null
        }
        Write-Host ""
        $failCount++
        continue
    }

    # Source on a share that needed the sign-in
    if ($checkAfterSignIn -and -not (Test-Path $item.Source)) {
        Show-Error "Source not found: $($item.Source)"
        foreach ($s in $connectedShares) { & net use $s /delete /y 2>&1 | Out-Null }
        Write-Host ""
        $failCount++
        continue
    }

    # ----------------------------------------
    # Destructive /MIR safeguards (CLAUDE.md section 8)
    # ----------------------------------------
    # /MIR makes the destination identical to the source, so it DELETES
    # everything in the destination that is absent from the source. Two
    # ways this turns catastrophic: (a) the source exists but is EMPTY
    # (a recreated/cleared/mis-resolved share) -> the entire destination is
    # wiped; (b) the destination is a protected local root (e.g. C:\Windows).
    # These checks run unconditionally (outside the confirmation gate) so
    # they also hold under AutoPilot auto-Y. Source enumeration happens AFTER
    # connecting, so authenticated UNC sources can be read. The guard runs before
    # the try/finally, so connections are removed inline on block.
    if ($item.Mirror -eq "1") {
        # (a) Empty-source guard. Select -First 1 short-circuits huge trees.
        $srcHasContent = $null -ne (Get-ChildItem -LiteralPath $item.Source -Force -ErrorAction SilentlyContinue | Select-Object -First 1)
        if (-not $srcHasContent) {
            Show-Error "Refusing /MIR from an empty source (would delete the destination): $($item.Source)"
            foreach ($s in $connectedShares) { & net use $s /delete /y 2>&1 | Out-Null }
            Write-Host ""
            $failCount++
            continue
        }
        # (b) Protected-path guard for LOCAL destinations only. UNC paths are
        # legitimate network shares (guard (a) still protects them), and
        # Test-FabriqProtectedPath blocks all UNC forms, so only drive-letter
        # destinations are checked against the protected-root list.
        $destNorm = "$($item.Destination)" -replace '/', '\'
        if ($destNorm -notmatch '^\\\\') {
            $destGuard = Test-FabriqProtectedPath -Path $item.Destination
            if (-not $destGuard.IsSafe) {
                Show-Error "Refusing /MIR onto a protected path ($($destGuard.Reason)): $($item.Destination)"
                foreach ($s in $connectedShares) { & net use $s /delete /y 2>&1 | Out-Null }
                Write-Host ""
                $failCount++
                continue
            }
        }
    }

    # ----------------------------------------
    # Main processing: Robocopy execution
    # ----------------------------------------
    try {
        Show-Info "Source:      $($item.Source)"
        Show-Info "Destination: $($item.Destination)"

        # Build arguments from CSV flags
        # Baseline: safeguard against default retry hell + progress suppression
        $arguments = "`"$($item.Source)`" `"$($item.Destination)`""
        if (-not [string]::IsNullOrWhiteSpace($item.FileFilter)) {
            $arguments += " `"$($item.FileFilter)`""
        }
        $arguments += " /R:3 /W:5 /NP"

        # Mirror vs Recursive (Mirror takes priority)
        if ($item.Mirror -eq "1") {
            $arguments += " /MIR"
        }
        elseif ($item.Recursive -eq "1") {
            $arguments += " /E"
        }

        # Copy attributes
        if ($item.CopyACL -eq "1") {
            $arguments += " /COPYALL /DCOPY:DAT"
        }
        else {
            $arguments += " /COPY:DAT /DCOPY:DAT"
        }

        # Skip older files
        if ($item.SkipOlder -eq "1") {
            $arguments += " /XO"
        }

        # Escape hatch: custom options (appended last)
        if (-not [string]::IsNullOrWhiteSpace($item.CustomOptions)) {
            $arguments += " $($item.CustomOptions)"
        }

        # Display final command line for verification
        Show-Info "Arguments:  $arguments"

        $proc = Start-Process -FilePath "robocopy.exe" `
            -ArgumentList $arguments `
            -Wait -NoNewWindow -PassThru -ErrorAction Stop

        $exitCode = $proc.ExitCode

        # ----------------------------------------
        # Exit code evaluation
        # Robocopy: 0-7 = success/warning, 8+ = failure
        # ----------------------------------------
        if ($exitCode -le 1) {
            # 0: No change, 1: Files copied
            Show-Success "Completed (ExitCode=$exitCode): $displayName"
            $successCount++
        }
        elseif ($exitCode -le 3) {
            # 2: Extra files, 3: Copied + Extra
            Show-Success "Completed with extra files (ExitCode=$exitCode): $displayName"
            $successCount++
        }
        elseif ($exitCode -le 7) {
            # 4-7: Mismatched files detected
            Show-Warning "Completed with mismatches (ExitCode=$exitCode): $displayName"
            $successCount++
        }
        else {
            # 8+: Serious error
            Show-Error "Failed (ExitCode=$exitCode): $displayName"
            $failCount++
        }
    }
    catch {
        Show-Error "Failed: $displayName : $_"
        $failCount++
    }
    finally {
        # ----------------------------------------
        # UNC cleanup: disconnect all shares (silent)
        # ----------------------------------------
        foreach ($share in $connectedShares) {
            & net use $share /delete /y 2>&1 | Out-Null
        }
    }

    Write-Host ""
}


# ========================================
# Step 6: Result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Robocopy Results")
