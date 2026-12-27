# ========================================
# Firewall Policy Library
# ========================================
# Shared by firewall_rule_export.ps1 and firewall_rule_import.ps1.
# ========================================

# ========================================
# Helper: Capture netsh output with correct encoding
# ========================================
# Use the .NET Process API with StandardOutputEncoding=UTF-8. Empirical
# observation on Windows 10/11 (verified on a JP host with consoleCP=932):
# when netsh's stdout is redirected to a pipe, netsh writes its output in
# UTF-8 regardless of the parent's chcp state - querying the raw bytes
# from the redirected pipe shows UTF-8 sequences that correctly decode to
# Japanese rule names (e.g. bytes E8 A6 8F E5 89 87 E5 90 8D = the "rule name" kanji).
#
# The PS 5.1 `& exe 2>&1` capture path attaches a real console and reads
# via [Console]::OutputEncoding, which can drift out of sync with the
# actual console CP and produce mojibake (UTF-8 bytes decoded as CP932 ->
# the "rule name" kanji becomes unreadable mojibake). Process API + explicit StandardOutput-
# Encoding=UTF8 bypasses that mismatch entirely without mutating any host
# console state.
#
# Note: this differs from Invoke-CScriptCapture in evidence_config, which
# uses the OEM codepage - cscript's redirected-stdout encoding behavior
# differs from netsh's. The choice here is netsh-specific and validated
# empirically.
function Invoke-NetshCapture {
    param([Parameter(Mandatory)][string[]]$Arguments)

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'netsh.exe'
    $psi.Arguments = ($Arguments | ForEach-Object {
        if ($_ -match '\s') { '"' + $_ + '"' } else { $_ }
    }) -join ' '
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError  = $true
    $psi.UseShellExecute        = $false
    $psi.CreateNoWindow         = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding  = [System.Text.Encoding]::UTF8

    $p = [System.Diagnostics.Process]::Start($psi)
    $outText = $p.StandardOutput.ReadToEnd()
    $errText = $p.StandardError.ReadToEnd()
    $p.WaitForExit()
    $global:LASTEXITCODE = $p.ExitCode

    $combined = $outText
    if (-not [string]::IsNullOrWhiteSpace($errText)) {
        $combined += "`n[stderr]`n$errText"
    }
    return $combined
}

function Get-FirewallRuleNames {
    # The unique Name of every rule in the local store. Throws when the rules
    # cannot be read.
    return @(Get-NetFirewallRule -ErrorAction Stop | ForEach-Object { $_.Name })
}

function Select-FirewallRows {
    # Rows of one Mode. A row with any other text than Export / Import would
    # be ignored by both scripts, so it is reported as a failure by both.
    param($Items, [string]$Mode)

    $rows = @()
    $badCount = 0
    foreach ($item in $Items) {
        $value = ([string]$item.Mode).Trim()
        if ($value -eq $Mode) { $rows += $item }
        elseif (@('Export', 'Import') -notcontains $value) {
            Show-Error "[REJECTED] $($item.Description) : Mode must be Export or Import (got '$($item.Mode)')"
            $badCount++
        }
    }
    return [PSCustomObject]@{ Rows = $rows; BadCount = $badCount }
}
