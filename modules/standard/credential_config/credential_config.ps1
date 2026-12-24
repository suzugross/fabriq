# ========================================
# Credential Manager Config
# ========================================
# Registers credentials into the CURRENT USER's Windows Credential
# Manager (vault) with the CredWrite API, driven by credential_list.csv.
# Supports Generic, Domain Password, and RDP (TERMSRV/) credential types.
#
# [SCOPE - read before use]
# CredWrite writes ONLY to the vault of the account that RUNS this module
# (the kitting account). The credentials do NOT appear for any other user
# who logs in later, because each vault is DPAPI-encrypted per user. This
# module is for kitting-session credential staging, NOT for provisioning
# the delivered end-user's vault. See Guide.txt.
#
# [NOTES]
# - No admin rights are required (writes the current user's own vault).
# - Running as SYSTEM (S-1-5-18) is rejected: SYSTEM has no interactive
#   user vault, so the write would be useless.
# - cmdkey.exe is not used: it returns exit 0 for arguments it ignored, it
#   cannot take a password that holds a double quote, and it shows the
#   password on its command line (Event 4688 / Sysmon EID 1).
# - Every entry is read back after the write. A row counts as a success only
#   when the entry exists with the expected user name and, for Generic / RDP,
#   the expected password.
# - Post-Apply Verification (-Verified) stays $null: Windows never returns
#   the password of a Domain entry, so a PASS would claim more than was
#   checked (this module is on the verification-exclusion list).
# ========================================

Write-Host ""
Show-Separator
Write-Host "Credential Manager Config" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# ========================================
# Helper Functions
# ========================================

# CRED_TYPE_GENERIC / CRED_TYPE_DOMAIN_PASSWORD
$VAULT_TYPE_GENERIC = 1
$VAULT_TYPE_DOMAIN  = 2

function Get-MaskedSecret {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return "**" }
    if ($Value.Length -gt 2) {
        return $Value[0] + ("*" * ($Value.Length - 2)) + $Value[-1]
    }
    return "**"
}

# Loads the vault API. Throws when the type cannot be compiled.
function Initialize-VaultApi {
    if (([System.Management.Automation.PSTypeName]'FabriqCredential.Vault').Type) { return }
    Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace FabriqCredential
{
    public static class Vault
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct CREDENTIAL
        {
            public int Flags;
            public int Type;
            public string TargetName;
            public string Comment;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
            public int CredentialBlobSize;
            public IntPtr CredentialBlob;
            public int Persist;
            public int AttributeCount;
            public IntPtr Attributes;
            public string TargetAlias;
            public string UserName;
        }

        [DllImport("advapi32.dll", EntryPoint = "CredWriteW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredWrite(ref CREDENTIAL credential, int flags);

        [DllImport("advapi32.dll", EntryPoint = "CredReadW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CredRead(string target, int type, int flags, out IntPtr credential);

        [DllImport("advapi32.dll")]
        private static extern void CredFree(IntPtr credential);

        // CRED_PERSIST_ENTERPRISE, the same as cmdkey.exe
        private const int Persist = 3;

        // Returns 0 or the Win32 error code. An existing entry is overwritten.
        public static int Write(string target, int type, string user, string password)
        {
            IntPtr blob = Marshal.StringToHGlobalUni(password);
            try
            {
                CREDENTIAL credential = new CREDENTIAL();
                credential.Type = type;
                credential.TargetName = target;
                credential.UserName = user;
                credential.CredentialBlob = blob;
                credential.CredentialBlobSize = password.Length * 2;
                credential.Persist = Persist;
                return CredWrite(ref credential, 0) ? 0 : Marshal.GetLastWin32Error();
            }
            finally
            {
                Marshal.ZeroFreeGlobalAllocUnicode(blob);
            }
        }

        // Returns 0 or the Win32 error code. The password is null when Windows
        // does not return it, which is always the case for a Domain entry.
        public static int Read(string target, int type, out string user, out string password)
        {
            user = null;
            password = null;
            IntPtr pointer;
            if (!CredRead(target, type, 0, out pointer)) { return Marshal.GetLastWin32Error(); }
            try
            {
                CREDENTIAL credential = (CREDENTIAL)Marshal.PtrToStructure(pointer, typeof(CREDENTIAL));
                user = credential.UserName;
                if (credential.CredentialBlobSize > 0)
                {
                    password = Marshal.PtrToStringUni(credential.CredentialBlob, credential.CredentialBlobSize / 2);
                }
                return 0;
            }
            finally
            {
                CredFree(pointer);
            }
        }
    }
}
'@
}

function Get-Win32ErrorText {
    param([int]$Code)
    return "error ${Code}: " + (New-Object System.ComponentModel.Win32Exception $Code).Message
}

# Writes one credential and reads it back. Returns $null when the entry is
# really there, otherwise the reason. The reason never holds the password.
function Register-VaultCredential {
    param([Parameter(Mandatory)]$Plan)

    $code = [FabriqCredential.Vault]::Write($Plan.EffectiveTarget, $Plan.VaultType, $Plan.User, $Plan.Password)
    if ($code -ne 0) { return "write failed, $(Get-Win32ErrorText $code)" }

    $storedUser = $null
    $storedPassword = $null
    $code = [FabriqCredential.Vault]::Read($Plan.EffectiveTarget, $Plan.VaultType, [ref]$storedUser, [ref]$storedPassword)
    if ($code -ne 0) { return "not in the vault after the write, $(Get-Win32ErrorText $code)" }

    # [string]::Equals, because -ceq ignores some Unicode characters
    if (-not [string]::Equals($storedUser, $Plan.User, [System.StringComparison]::OrdinalIgnoreCase)) {
        return "the vault holds another user name"
    }
    if ($Plan.VaultType -eq $VAULT_TYPE_GENERIC -and
        -not [string]::Equals($storedPassword, $Plan.Password, [System.StringComparison]::Ordinal)) {
        return "the vault holds another password"
    }
    return $null
}

function Resolve-CredentialPlan {
    # Normalizes one CSV row into an apply plan, or returns an invalid marker
    # with a human-readable reason. Computes the effective vault target
    # (TERMSRV/ prefix for RDP) and the vault type up front.
    param($Item)

    $credType    = ("" + $Item.CredType).Trim()
    $target      = ("" + $Item.TargetName).Trim()
    $user        = ("" + $Item.UserName).Trim()
    $password    = "" + $Item.Password
    $displayName = if ($Item.Description) { $Item.Description } else { $target }
    $typeKey     = $credType.ToUpperInvariant()

    if ($typeKey -notin @("GENERIC", "DOMAIN", "RDP")) {
        return @{ Valid = $false; DisplayName = $displayName; Reason = "invalid CredType '$credType' (expected Generic/Domain/RDP)" }
    }
    if ([string]::IsNullOrWhiteSpace($target)) {
        return @{ Valid = $false; DisplayName = $displayName; Reason = "blank TargetName" }
    }
    if ([string]::IsNullOrWhiteSpace($user)) {
        return @{ Valid = $false; DisplayName = $displayName; Reason = "blank UserName" }
    }
    if ([string]::IsNullOrEmpty($password)) {
        return @{ Valid = $false; DisplayName = $displayName; Reason = "blank Password" }
    }

    switch ($typeKey) {
        "GENERIC" {
            $effectiveTarget = $target
            $vaultType = $VAULT_TYPE_GENERIC
            $typeLabel = "Generic"
        }
        "DOMAIN" {
            $effectiveTarget = $target
            $vaultType = $VAULT_TYPE_DOMAIN
            $typeLabel = "Domain Password"
        }
        "RDP" {
            $effectiveTarget = if ($target -like "TERMSRV/*") { $target } else { "TERMSRV/$target" }
            $vaultType = $VAULT_TYPE_GENERIC
            $typeLabel = "RDP (Generic, TERMSRV)"
        }
    }

    if ([string]::IsNullOrWhiteSpace($effectiveTarget)) {
        return @{ Valid = $false; DisplayName = $displayName; Reason = "empty effective target after normalization" }
    }

    return @{
        Valid           = $true
        DisplayName     = $displayName
        TypeKey         = $typeKey
        TypeLabel       = $typeLabel
        Target          = $target
        EffectiveTarget = $effectiveTarget
        VaultType       = $vaultType
        User            = $user
        Password        = $password
    }
}

# ========================================
# Step 1: Load CSV
# ========================================
# Load WITHOUT -FilterEnabled and filter Enabled manually (autologon_config
# pattern). Import-ModuleCsv -FilterEnabled returns @() when no rows are
# enabled, which PowerShell unwraps to $null at the call site - that would
# be indistinguishable from a genuine load failure. Loading all rows lets us
# report a real load failure as Error and an all-disabled CSV as Skipped.
$csvPath = Join-Path $PSScriptRoot "credential_list.csv"
$allItems = Import-ModuleCsv -Path $csvPath `
    -RequiredColumns @("Enabled", "CredType", "TargetName", "UserName", "Password")

if ($null -eq $allItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load credential_list.csv")
}

$enabledItems = @($allItems | Where-Object { $_.Enabled -eq "1" })
if ($enabledItems.Count -eq 0) {
    Show-Skip "No enabled entries in credential_list.csv"
    Write-Host ""
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}

# ========================================
# Step 2: Validate rows (fail before any side effect)
# ========================================
# Validate the COMPUTED effective target here, not just the raw input, and
# abort the whole run on any invalid row so a typo never registers silently.
$plans = @()
$invalid = @()
foreach ($item in $enabledItems) {
    $plan = Resolve-CredentialPlan -Item $item
    if ($plan.Valid) {
        $plans += $plan
    }
    else {
        $invalid += "$($plan.DisplayName) : $($plan.Reason)"
    }
}

if ($invalid.Count -gt 0) {
    Show-Error "Invalid credential rows found ($($invalid.Count)). Fix the CSV before applying:"
    foreach ($reason in $invalid) {
        Show-Error "  - $reason"
    }
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Validation failed for $($invalid.Count) row(s)")
}

# ========================================
# Step 2.5: Vault-scope guard (current-user vault)
# ========================================
# CredWrite writes to the CURRENT USER vault only. SYSTEM has no interactive
# vault, so fail loud there instead of writing a dead vault. For any normal
# account, state plainly WHOSE vault is being written (operator visibility).
$currentIdentity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
$currentName = $currentIdentity.Name
$currentSid  = $currentIdentity.User.Value

if ($currentSid -eq "S-1-5-18") {
    Show-Error "Running as LocalSystem (SYSTEM). It has no vault that an interactive user could use."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Cannot register credentials under SYSTEM context")
}

try {
    Initialize-VaultApi
}
catch {
    Show-Error "The Credential Manager API could not be loaded: $_"
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Credential Manager API could not be loaded")
}

# ========================================
# Step 3: Dry-run summary before execution
# ========================================
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Credential Registration Targets" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""
Show-Info "Target vault (current user): $currentName"
Show-Warning "Credentials are stored in THIS account's vault only; other users will not see them."
Write-Host ""

foreach ($plan in $plans) {
    Write-Host "  [REGISTER] $($plan.DisplayName)" -ForegroundColor White
    Write-Host "      Type:   $($plan.TypeLabel)" -ForegroundColor DarkGray
    Write-Host "      Target: $($plan.EffectiveTarget)" -ForegroundColor DarkGray
    Write-Host "      User:   $($plan.User)" -ForegroundColor DarkGray
    Write-Host "      Pass:   $(Get-MaskedSecret $plan.Password)" -ForegroundColor DarkGray
    Write-Host ""
}

Write-Host "  Existing entries for the same target are overwritten (last-write-wins)." -ForegroundColor DarkGray
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

# ========================================
# Step 4: User confirmation
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Register the above credentials into the current user's Credential Manager?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""

# ========================================
# Step 5: Apply-settings loop
# ========================================
# CredWrite silently overwrites an existing target (last-write-wins), so
# registration is idempotent and we always (re)apply rather than skip: the
# password of a Domain entry cannot be compared, and a skip could leave a
# stale one. A row is a success only after the entry was read back.
$successCount = 0
$skipCount    = 0
$failCount    = 0
$total        = $plans.Count
$current      = 0

foreach ($plan in $plans) {
    $current++
    Write-Host "[$current/$total] $($plan.DisplayName)" -ForegroundColor Cyan

    try {
        $problem = Register-VaultCredential -Plan $plan

        if ($null -eq $problem) {
            Show-Success "Registered: $($plan.DisplayName) [$($plan.TypeLabel)] -> $($plan.EffectiveTarget) (user $($plan.User))"
            $successCount++
        }
        else {
            Show-Error "Not registered: $($plan.DisplayName) [$($plan.TypeLabel)] -> $($plan.EffectiveTarget) ($problem)"
            $failCount++
        }
    }
    catch {
        # Deliberately omit $_ here, so that no exception text can bring the
        # password to the console or the transcript.
        Show-Error "Registration error for $($plan.DisplayName) [$($plan.TypeLabel)] -> $($plan.EffectiveTarget)"
        $failCount++
    }

    Write-Host ""
}

# ========================================
# Step 5.5: Post-Apply Verification - done per row, not reported
# ========================================
# Step 5 already counts a row only after reading it back. -Verified stays
# $null all the same: Windows never returns the password of a Domain entry,
# so a PASS would claim more than was checked. See Guide.txt.

# ========================================
# Step 6: Aggregate and return result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Credential Manager Config Results")
