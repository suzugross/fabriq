# ========================================
# Registry keys and .reg files (used by reg_backup.ps1 / reg_import.ps1)
# ========================================
# reg.exe cannot be judged by its exit code: it returns 0 when it leaves out
# subkeys it may not read, and when it imports a file that is cut off or has
# broken lines. These functions read the registry and the files themselves.
# ========================================

# "HKLM:\SOFTWARE\X\" -> "HKEY_LOCAL_MACHINE\SOFTWARE\X". $null = not a key path.
function Resolve-RegKeyPath {
    param([string]$Path)
    $hives = @{
        'HKLM' = 'HKEY_LOCAL_MACHINE'; 'HKEY_LOCAL_MACHINE' = 'HKEY_LOCAL_MACHINE'
        'HKCU' = 'HKEY_CURRENT_USER';  'HKEY_CURRENT_USER'  = 'HKEY_CURRENT_USER'
        'HKCR' = 'HKEY_CLASSES_ROOT';  'HKEY_CLASSES_ROOT'  = 'HKEY_CLASSES_ROOT'
        'HKU'  = 'HKEY_USERS';         'HKEY_USERS'         = 'HKEY_USERS'
        'HKCC' = 'HKEY_CURRENT_CONFIG'; 'HKEY_CURRENT_CONFIG' = 'HKEY_CURRENT_CONFIG'
    }
    # The address bar of regedit puts the word for "Computer" in front.
    $text = "$Path".Trim() -replace '^(?!HK)[^\\]+\\(?=HKEY_)', '' -replace '\\{2,}', '\'
    $text = $text.TrimEnd('\')
    if ($text -eq '' -or $text -match '["\r\n]') { return $null }
    $root, $rest = $text -split '\\', 2
    $hive = $hives[$root.TrimEnd(':')]
    if (-not $hive) { return $null }
    if ($rest) { return "$hive\$rest" }
    return $hive
}

function Get-RegFileSafeName {
    param([string]$KeyPath)
    $safe = $KeyPath -replace '[\\/:*?"<>|]', '_'
    if ($safe.Length -gt 80) { $safe = $safe.Substring(0, 80) }
    return $safe
}

# HKEY_CURRENT_USER of the signed-in user, also when fabriq runs under another
# account. Files always say HKEY_CURRENT_USER.
function ConvertTo-NativeKeyPath {
    param([string]$KeyPath, $HkcuInfo)
    if ($HkcuInfo.Redirected -and ($KeyPath -match '^HKEY_CURRENT_USER(?=\\|$)')) {
        return $HkcuInfo.RegExePath + $KeyPath.Substring('HKEY_CURRENT_USER'.Length)
    }
    return $KeyPath
}

function Open-RegKey {
    # $null = does not exist. Throws when it may not be read.
    param([string]$NativePath)
    $root, $rest = $NativePath -split '\\', 2
    $hive = switch ($root) {
        'HKEY_LOCAL_MACHINE'  { [Microsoft.Win32.Registry]::LocalMachine }
        'HKEY_CURRENT_USER'   { [Microsoft.Win32.Registry]::CurrentUser }
        'HKEY_CLASSES_ROOT'   { [Microsoft.Win32.Registry]::ClassesRoot }
        'HKEY_USERS'          { [Microsoft.Win32.Registry]::Users }
        'HKEY_CURRENT_CONFIG' { [Microsoft.Win32.Registry]::CurrentConfig }
    }
    if (-not $rest) { return $hive }
    return $hive.OpenSubKey($rest)
}

# Full names of the key and all its subkeys, with the ones that may not be read.
function Get-RegKeyTree {
    param([string]$NativePath)
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $stack = New-Object 'System.Collections.Generic.Stack[object]'
    $root = Open-RegKey -NativePath $NativePath
    if ($null -eq $root) { return $null }
    $stack.Push(@($NativePath, $root))
    while ($stack.Count -gt 0) {
        $path, $key = $stack.Pop()
        [void]$names.Add($path)
        try {
            foreach ($child in $key.GetSubKeyNames()) {
                $sub = $null
                try { $sub = $key.OpenSubKey($child) } catch { [void]$names.Add("$path\$child"); continue }
                if ($null -ne $sub) { $stack.Push(@("$path\$child", $sub)) }
            }
        }
        catch { Write-Verbose "Deleted while reading: $path" }
        finally { $key.Close() }
    }
    return , $names
}

function Test-RegKeyListed {
    # Looks in the parent, because the key itself may not be readable
    param([string]$NativePath)
    $cut = $NativePath.LastIndexOf('\')
    if ($cut -lt 0) { return $true }
    try {
        $parent = Open-RegKey -NativePath $NativePath.Substring(0, $cut)
        if ($null -eq $parent) { return $false }
        try { return ($parent.GetSubKeyNames() -contains $NativePath.Substring($cut + 1)) }
        finally { $parent.Close() }
    }
    catch { return $false }
}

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

# The data part "..." of a .reg line as hex(1). reg.exe writes a text with line
# breaks as it is, but drops it without an error when it reads that file.
function ConvertTo-RegHexText {
    param([string]$Quoted)
    $text = [regex]::Replace($Quoted.Substring(1, $Quoted.Length - 2), '\\(.)', '$1')
    $bytes = [System.Text.Encoding]::Unicode.GetBytes($text + [char]0)
    return 'hex(1):' + [System.BitConverter]::ToString($bytes).Replace('-', ',').ToLowerInvariant()
}

# Reads a .reg file. Keys: section -> (value name -> data). Problem: the first
# thing in the file that reg.exe would skip without an error, or ''.
# HasLineBreak: a text has line breaks, so the file needs Convert-RegFile.
function Read-RegFile {
    param([string]$Path)
    $ignoreCase = [System.StringComparer]::OrdinalIgnoreCase
    $keys    = New-Object 'System.Collections.Generic.Dictionary[string,object]' ($ignoreCase)
    $deleted = New-Object 'System.Collections.Generic.List[string]'
    $problem = ''
    $hasLineBreak = $false
    $entry = New-Object regex '^("(?:[^"\\]|\\.)*"|@)=(.*)$', 'Singleline'
    $data  = New-Object regex '^(-|dword:[0-9a-f]{1,8}|hex(\([0-9a-f]+\))?:([0-9a-f]{1,2}(,[0-9a-f]{1,2})*,?)?)$', 'IgnoreCase'

    # ANSI only matters for the old REGEDIT4 format; others carry a BOM.
    $text  = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::Default)
    $lines = $text -split "`r?`n"
    if ($lines[0].Trim() -notin 'Windows Registry Editor Version 5.00', 'REGEDIT4') { $problem = 'not a .reg file' }
    elseif (-not $text.EndsWith("`n")) { $problem = 'the last line has no line end (the file may be cut off)' }

    $current = $null
    for ($i = 1; $i -lt $lines.Length; $i++) {
        $line = $lines[$i]
        if ($line -eq '' -or $line[0] -eq ';') { continue }
        if ($line[0] -eq '[') {
            $name = $line.TrimEnd()
            if (-not $name.EndsWith(']')) { if (-not $problem) { $problem = "line $($i + 1)" }; $current = $null; continue }
            $name = $name.Substring(1, $name.Length - 2)
            if ($name.StartsWith('-')) { $deleted.Add($name.Substring(1)); $current = $null; continue }
            if (-not $keys.ContainsKey($name)) {
                $keys[$name] = New-Object 'System.Collections.Generic.Dictionary[string,string]' ($ignoreCase)
            }
            $current = $keys[$name]
            continue
        }
        $start = $i
        $m = $entry.Match($line)
        $ok = $m.Success -and ($null -ne $current)
        if ($ok) {
            $value = $m.Groups[2].Value.Trim()
            if ($value.StartsWith('"')) {
                # A text can contain line breaks. It ends at a quote without a
                # backslash in front, and that is always the end of a line.
                $part = $value.Substring(1)
                $all  = New-Object System.Text.StringBuilder ($value)
                while (-not ($part -match '(?<!\\)(?:\\\\)*"$')) {
                    $i++
                    if ($i -ge $lines.Length) { $ok = $false; break }
                    $part = $lines[$i]
                    [void]$all.Append("`n").Append($part)
                }
                $value = $all.ToString()
                if ($ok -and $value.Contains("`n")) { $hasLineBreak = $true; $value = ConvertTo-RegHexText $value }
            }
            else {
                if ($value.EndsWith('\')) {
                    $all = New-Object System.Text.StringBuilder
                    while ($value.EndsWith('\')) {
                        [void]$all.Append($value, 0, $value.Length - 1)
                        $i++
                        $value = if ($i -lt $lines.Length) { $lines[$i].Trim() } else { '' }
                        if ($value -eq '') { $ok = $false }
                    }
                    $value = $all.Append($value).ToString()
                }
                $value = $value.ToLowerInvariant()
                if (-not $data.IsMatch($value)) { $ok = $false }
            }
        }
        if ($ok) { $current[$m.Groups[1].Value] = $value }
        elseif (-not $problem) { $problem = "line $($start + 1)" }
    }
    return [PSCustomObject]@{ Keys = $keys; Deleted = $deleted; Problem = $problem; HasLineBreak = $hasLineBreak }
}

# First key in a .reg file, without reading the rest. '' = none.
function Get-RegFileFirstKey {
    param([string]$Path)
    $reader = New-Object System.IO.StreamReader ($Path, [System.Text.Encoding]::Default, $true)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line -match '^\[-?(.+)\]\s*$') { return $Matches[1] }
        }
    }
    finally { $reader.Close() }
    return ''
}

# Writes a copy that reg.exe reads completely (see ConvertTo-RegHexText). With
# -From / -To, the start of the key names is renamed, for HKEY_CURRENT_USER.
function Convert-RegFile {
    param([string]$Source, [string]$Destination, [string]$From, [string]$To)
    $text = [System.IO.File]::ReadAllText($Source, [System.Text.Encoding]::Default)
    $text = [regex]::Replace($text, '(?m)^("(?:[^"\\]|\\.)*"|@)=("(?:[^"\\]|\\.)*")(?=\r?$)', {
        param($m)
        if (-not $m.Groups[2].Value.Contains("`n")) { return $m.Value }
        $hex = ConvertTo-RegHexText $m.Groups[2].Value.Replace("`r`n", "`n")
        # Lines of 25 bytes, as reg.exe writes them
        $m.Groups[1].Value + '=' + [regex]::Replace($hex, '((?:[0-9a-f]{2},){25})(?=.)', "`$1\`r`n  ")
    })
    if ($From) {
        $text = [regex]::Replace($text, "(?mi)^\[(-?)$([regex]::Escape($From))(?=[\\\]])", { param($m) '[' + $m.Groups[1].Value + $To }.GetNewClosure())
    }
    [System.IO.File]::WriteAllText($Destination, $text, [System.Text.Encoding]::Unicode)
}
function Get-RegFileHash {
    param([string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash
}

# Backups of a key, newest first. Found by the key inside the file, because
# two keys can have the same file name. A file without any key counts by name,
# so that a damaged newest backup is reported and not passed over.
function Find-RegBackup {
    param([string]$BackupDir, [string]$KeyPath)
    $namePattern = '^(?:.*_)?' + [regex]::Escape((Get-RegFileSafeName $KeyPath)) + '(?:_\d+)?\.reg$'
    $found = foreach ($file in @(Get-ChildItem -LiteralPath $BackupDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq '.reg' })) {
        $first = Get-RegFileFirstKey -Path $file.FullName
        $isMatch = if ($first) { (Resolve-RegKeyPath $first) -eq $KeyPath } else { $file.Name -match $namePattern }
        if (-not $isMatch) { continue }
        $time = $file.LastWriteTime
        if ($file.Name -match '^(\d{8}_\d{6})_') {
            $stamp = [datetime]::MinValue
            if ([datetime]::TryParseExact($Matches[1], 'yyyyMMdd_HHmmss', [cultureinfo]::InvariantCulture, 'None', [ref]$stamp)) { $time = $stamp }
        }
        [PSCustomObject]@{ File = $file; Time = $time }
    }
    return @($found | Sort-Object -Property @{ Expression = 'Time'; Descending = $true }, @{ Expression = { $_.File.LastWriteTime }; Descending = $true })
}

# Checks a backup before anything is written. Reason '' = usable.
function Test-RegBackup {
    param($File, [string]$KeyPath)
    $result = [PSCustomObject]@{ Reason = ''; HasHash = $false; Content = $null }
    $hashFile = "$($File.FullName).sha256"
    if (Test-Path -LiteralPath $hashFile) {
        $result.HasHash = $true
        $saved = ("$([System.IO.File]::ReadAllText($hashFile))".Trim() -split '\s+')[0]
        if ($saved -ne (Get-RegFileHash $File.FullName)) {
            $result.Reason = 'the file was changed or damaged after the backup (SHA256 differs)'
            return $result
        }
    }
    $content = Read-RegFile -Path $File.FullName
    $result.Content = $content
    if ($content.Problem -and -not $result.HasHash) {
        $result.Reason = "the file is damaged: $($content.Problem)"
        return $result
    }
    if ($content.Keys.Count -eq 0 -and $content.Deleted.Count -eq 0) {
        $result.Reason = 'the file contains no registry key'
        return $result
    }
    foreach ($name in @($content.Keys.Keys) + @($content.Deleted)) {
        if ($name -ne $KeyPath -and -not $name.StartsWith("$KeyPath\", [System.StringComparison]::OrdinalIgnoreCase)) {
            $result.Reason = "the file also contains another key: $name"
            return $result
        }
    }
    return $result
}

# What is in the backup but not (or not the same) in the registry now.
# Values that were added after the backup are not a difference.
function Compare-RegContent {
    param($Backup, $Now, [string]$KeyPath, [string]$NativePath)
    foreach ($name in $Backup.Keys.Keys) {
        $native = $NativePath + $name.Substring($KeyPath.Length)
        if (-not $Now.Keys.ContainsKey($native)) { "[$name]"; continue }
        $nowValues = $Now.Keys[$native]
        foreach ($pair in $Backup.Keys[$name].GetEnumerator()) {
            $exists = $nowValues.ContainsKey($pair.Key)
            if ($pair.Value -eq '-') { if ($exists) { "[$name] $($pair.Key)" }; continue }
            if (-not $exists -or $nowValues[$pair.Key] -cne $pair.Value) { "[$name] $($pair.Key)" }
        }
    }
    foreach ($name in $Backup.Deleted) {
        if (-not $Backup.Keys.ContainsKey($name) -and $Now.Keys.ContainsKey($NativePath + $name.Substring($KeyPath.Length))) { "[-$name]" }
    }
}

function Show-RegKeyList {
    # At most 5 lines, so that a large key does not flood the screen
    param([string[]]$Names)
    foreach ($name in @($Names | Select-Object -First 5)) { Write-Host "      $name" -ForegroundColor Yellow }
    if ($Names.Count -gt 5) { Write-Host "      ... and $($Names.Count - 5) more" -ForegroundColor Yellow }
}
