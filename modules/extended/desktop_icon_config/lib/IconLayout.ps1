# ========================================
# Desktop icon layout: backup files and Explorer
# (used by desktop_icon_backup.ps1 / desktop_icon_restore.ps1)
# ========================================
# reg.exe returns 0 for a file that is cut off or holds something else, so the
# content of a backup is checked here.
# ========================================

$iconLayoutSubKey = 'Software\Microsoft\Windows\Shell\Bags\1\Desktop'

function Invoke-RegExe {
    param([string]$Arguments)
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName               = Join-Path $env:SystemRoot 'System32\reg.exe'
    $psi.Arguments              = $Arguments
    $psi.UseShellExecute        = $false
    $psi.CreateNoWindow         = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError  = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $text = $proc.StandardOutput.ReadToEnd() + $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    return [PSCustomObject]@{ ExitCode = $proc.ExitCode; Output = ($text -replace '\s+', ' ').Trim() }
}

# Problem = '' when the file holds a complete layout of $KeyPath and nothing
# else. Values: "<subkey>|<value name>" -> data.
function Read-IconLayoutFile {
    param([string]$Path, [string]$KeyPath)
    $values = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $result = [PSCustomObject]@{ Problem = ''; Values = $values }

    $text  = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::Default)
    $lines = $text -split "`r?`n"
    if ($lines[0].Trim() -notin 'Windows Registry Editor Version 5.00', 'REGEDIT4') { $result.Problem = 'not a .reg file'; return $result }
    if (-not $text.EndsWith("`n")) { $result.Problem = 'the file is cut off'; return $result }

    $section = $null
    for ($i = 1; $i -lt $lines.Length; $i++) {
        $line = $lines[$i].Trim()
        if ($line -eq '' -or $line[0] -eq ';') { continue }
        if ($line -match '^\[(.+)\]$') {
            $name = $Matches[1]
            if ($name -ne $KeyPath -and -not $name.StartsWith("$KeyPath\", [System.StringComparison]::OrdinalIgnoreCase)) {
                $result.Problem = "the file contains another key: $name"
                return $result
            }
            $section = $name.Substring($KeyPath.Length)
            continue
        }
        $start = $i + 1
        while ($line.EndsWith('\') -and ($i + 1) -lt $lines.Length) {
            $i++
            $line = $line.Substring(0, $line.Length - 1) + $lines[$i].Trim()
        }
        if ($null -eq $section -or $line -notmatch '^("(?:[^"\\]|\\.)*"|@)=("(?:[^"\\]|\\.)*"|dword:[0-9a-fA-F]{8}|hex(?:\([0-9a-fA-F]+\))?:(?:[0-9a-fA-F]{2}(?:,[0-9a-fA-F]{2})*)?)$') {
            $result.Problem = "the file is damaged (line $start)"
            return $result
        }
        $values["$section|$($Matches[1])"] = if ($Matches[2][0] -eq '"') { $Matches[2] } else { $Matches[2].ToLowerInvariant() }
    }
    # This value holds the positions. Without it, nothing would be restored.
    if (-not $values.ContainsKey('|"IconLayouts"') -or $values['|"IconLayouts"'] -notmatch '^hex:[0-9a-f]') {
        $result.Problem = 'the file contains no icon positions (IconLayouts)'
    }
    return $result
}

# Rewrites the start of the key names (HKEY_CURRENT_USER <-> HKEY_USERS\<SID>)
function Convert-IconLayoutFile {
    param([string]$Source, [string]$Destination, [string]$From, [string]$To)
    $text = [System.IO.File]::ReadAllText($Source, [System.Text.Encoding]::Default)
    $text = [regex]::Replace($text, "(?mi)^\[$([regex]::Escape($From))(?=\\)", "[$To".Replace('$', '$$'))
    [System.IO.File]::WriteAllText($Destination, $text, [System.Text.Encoding]::Unicode)
}

# Newest first, by the time in the name. Copying a file can change its own time.
function Get-IconLayoutBackup {
    param([string]$BackupDir)
    $found = foreach ($file in @(Get-ChildItem -LiteralPath $BackupDir -Filter 'DesktopIcons_*.reg' -File -ErrorAction SilentlyContinue)) {
        $time  = $file.LastWriteTime
        $stamp = [datetime]::MinValue
        if ($file.Name -match '^DesktopIcons_(\d{8}_\d{6})' -and
            [datetime]::TryParseExact($Matches[1], 'yyyyMMdd_HHmmss', [cultureinfo]::InvariantCulture, 'None', [ref]$stamp)) { $time = $stamp }
        [PSCustomObject]@{ File = $file; Time = $time }
    }
    return @($found | Sort-Object -Property @{ Expression = 'Time'; Descending = $true }, @{ Expression = { $_.File.LastWriteTime }; Descending = $true })
}

# Ends Explorer by force, so that it does not write its own layout back, and
# waits until it runs again. Returns 'Restarted', 'NotRunning' or 'Failed'.
function Restart-ExplorerForLayout {
    param([bool]$CanStart, [int]$MaxWait = 15)
    $oldIds = @(Get-Process -Name explorer -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    if ($oldIds.Count -eq 0) { return 'NotRunning' }
    try { Stop-Process -Id $oldIds -Force -ErrorAction Stop }
    catch { Show-Warning "Failed to stop Explorer: $($_.Exception.Message)" }

    for ($round = 1; $round -le 2; $round++) {
        for ($elapsed = 0; $elapsed -lt $MaxWait; $elapsed++) {
            Start-Sleep -Seconds 1
            $ids = @(Get-Process -Name explorer -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
            if (@($ids | Where-Object { $oldIds -contains $_ }).Count -gt 0) { continue }
            if ($ids.Count -gt 0) { return 'Restarted' }
        }
        # Windows starts it again by itself. Only when that did not happen, and
        # never for another user: it would run under the account of fabriq.
        if ($round -eq 2 -or -not $CanStart -or $ids.Count -gt 0) { break }
        Start-Process explorer.exe
    }
    return 'Failed'
}
