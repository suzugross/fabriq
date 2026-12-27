# ========================================
# ACL Backup File Library
# ========================================
# Shared by acl_backup.ps1 and acl_restore.ps1.
#
# icacls returns exit code 0 with /C even when it could not process some
# items, and it follows links with /T. So the exit code is never trusted
# alone: the folder is listed here (without following links) and compared
# with what icacls saved.
#
# File format (icacls /save): UTF-16LE without BOM, two lines per item:
# the path relative to the parent of the target, then the SDDL.
# In this library an item is named relative to the target ("" = the target).
# ========================================

# Windows keeps these at the top of every drive and administrators cannot
# read them. They are left out when the target is a drive.
$script:ACL_DRIVE_SYSTEM_ITEMS = @('System Volume Information', '$RECYCLE.BIN')

function Get-PathHash {
    param([string]$RelativePath)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($RelativePath.ToLower())
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $hash = $sha.ComputeHash($bytes)
    return ($hash[0..7] | ForEach-Object { $_.ToString("x2") }) -join ""
}

function Get-AclTarget {
    # Turns TargetPath into the arguments icacls needs. Throws when the path
    # cannot be used. The "\." endings matter: "D:\" in quotes breaks the
    # command line, because the backslash escapes the closing quote.
    param([string]$Path)

    if ($Path -notmatch '^([A-Za-z]:[\\/]|\\\\)') { throw "Not a full path" }
    try { $full = [System.IO.Path]::GetFullPath($Path) }
    catch { throw "Not a valid path" }

    $trimmed = $full.TrimEnd('\')
    $isRoot = $trimmed -eq [System.IO.Path]::GetPathRoot($full).TrimEnd('\')
    $leaf = [System.IO.Path]::GetFileName($trimmed)

    if ($isRoot) {
        $saveArg = "$trimmed\."
        $restoreArg = $saveArg
        $prefix = '.'
        # Same folder name as before 1.2.0 for a drive ("E:\" -> "E__")
        $safeName = if ($leaf) { $leaf } else { "$trimmed\" }
    }
    else {
        $saveArg = $trimmed
        $restoreArg = [System.IO.Path]::GetDirectoryName($trimmed).TrimEnd('\') + '\.'
        $prefix = $leaf
        $safeName = $leaf
    }

    return [PSCustomObject]@{
        Path       = if ($isRoot) { "$trimmed\" } else { $trimmed }
        IsRoot     = $isRoot
        SaveArg    = $saveArg
        RestoreArg = $restoreArg
        Prefix     = $prefix
        SafeName   = ($safeName -replace '[\\/:*?"<>|]', '_')
    }
}

function Get-AclRowPlan {
    # Checks every row before anything is changed.
    # State: Ready / Absent (no target folder) / Blocked (see Reason)
    param($Items, [string]$BackupBase, [switch]$RequireBackup)

    $plan = @(foreach ($item in $Items) {
        $row = [PSCustomObject]@{
            DisplayName  = if ($item.Description) { $item.Description } else { $item.TargetPath }
            Path         = [string]$item.TargetPath
            State        = 'Ready'
            Reason       = ''
            Target       = $null
            BackupName   = ''
            BackupDir    = ''
            BackupExists = $false
        }

        # The Id becomes part of a folder that is replaced and deleted later.
        if (-not (Test-FabriqSafePathComponent -Value ([string]$item.Id))) {
            $row.State = 'Blocked'
            $row.Reason = "Invalid Id in CSV: '$($item.Id)' (not a safe path component)"
            $row
            continue
        }
        try { $row.Target = Get-AclTarget -Path $row.Path }
        catch {
            $row.State = 'Blocked'
            $row.Reason = "$($_.Exception.Message): '$($row.Path)'"
            $row
            continue
        }

        $row.Path = $row.Target.Path
        $row.BackupName = "$($item.Id)_$($row.Target.SafeName)"
        $row.BackupDir = Join-Path $BackupBase $row.BackupName
        $previousDir = Join-Path (Join-Path $BackupBase '.previous') $row.BackupName
        $row.BackupExists = @($row.BackupDir, $previousDir | Where-Object {
            Test-Path -LiteralPath (Join-Path $_ '_full_acl.txt') -PathType Leaf
        }).Count -gt 0

        if (Test-Path -LiteralPath $row.Path -PathType Leaf) {
            $row.State = 'Blocked'
            $row.Reason = "Not a folder: $($row.Path)"
        }
        elseif (-not (Test-Path -LiteralPath $row.Path -PathType Container)) {
            $row.State = 'Absent'
            $row.Reason = "Target folder not found: $($row.Path)"
        }
        elseif ($RequireBackup -and -not $row.BackupExists) {
            $row.State = 'Blocked'
            $row.Reason = "Backup not found: $($row.BackupDir)"
        }
        $row
    })

    # Two rows with one backup folder would overwrite each other.
    $plan | Where-Object { $_.BackupName } | Group-Object -Property BackupName |
        Where-Object { $_.Count -gt 1 } | ForEach-Object {
            foreach ($row in $_.Group) {
                $row.State = 'Blocked'
                $row.Reason = "Same Id and folder name in $($_.Count) rows (backup folder: $($row.BackupName))"
            }
        }

    return $plan
}

function Get-AclTree {
    # Lists everything below the target. Junctions and symbolic links are
    # listed in Links and never entered. Other reparse points (for example
    # OneDrive files) are normal items.
    param($Target)

    $ignoreCase = [System.StringComparer]::OrdinalIgnoreCase
    $items = New-Object 'System.Collections.Generic.Dictionary[string,bool]' $ignoreCase
    $links = New-Object 'System.Collections.Generic.HashSet[string]' $ignoreCase
    $unreadable = New-Object 'System.Collections.Generic.List[string]'

    $items[''] = $true
    $stack = New-Object 'System.Collections.Generic.Stack[string]'
    $stack.Push('')

    while ($stack.Count -gt 0) {
        $relative = $stack.Pop()
        $folder = [System.IO.Path]::Combine($Target.Path, $relative)
        try { $children = ([System.IO.DirectoryInfo]$folder).GetFileSystemInfos() }
        catch {
            $unreadable.Add($relative)
            continue
        }

        foreach ($child in $children) {
            if ($relative -eq '') {
                if ($Target.IsRoot -and $script:ACL_DRIVE_SYSTEM_ITEMS -contains $child.Name) { continue }
                $key = $child.Name
            }
            else { $key = "$relative\$($child.Name)" }

            if ($child.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                $entry = Get-Item -LiteralPath $child.FullName -Force -ErrorAction SilentlyContinue
                if ($null -eq $entry) {
                    $unreadable.Add($key)
                    continue
                }
                if (@('Junction', 'SymbolicLink') -contains $entry.LinkType) {
                    [void]$links.Add($key)
                    continue
                }
            }

            $isFolder = $child -is [System.IO.DirectoryInfo]
            $items[$key] = $isFolder
            if ($isFolder) { $stack.Push($key) }
        }
    }

    return [PSCustomObject]@{ Items = $items; Links = $links; Unreadable = $unreadable }
}

function Get-ParentKeys {
    # The item itself, then its parents, without the target ("").
    param([string]$Key)
    while ($Key) {
        $Key
        $cut = $Key.LastIndexOf('\')
        $Key = if ($cut -lt 0) { '' } else { $Key.Substring(0, $cut) }
    }
}

function Test-AclKeyUnder {
    # True when the item is one of Folders, or is inside one of them.
    param([string]$Key, $Folders)
    if ($Folders.Count -eq 0) { return $false }
    foreach ($parent in (Get-ParentKeys $Key)) {
        if ($Folders.Contains($parent)) { return $true }
    }
    return $Folders.Contains('')
}

function Read-AclFile {
    # Returns item -> SDDL, in file order (parents come first).
    param([string]$Path, [string]$Prefix)

    $entries = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $name = $null
    foreach ($line in [System.IO.File]::ReadAllLines($Path, [System.Text.Encoding]::Unicode)) {
        # A path in this file never has a colon, and an SDDL always does.
        if ($line.IndexOf(':') -lt 0) {
            $name = $line
            continue
        }
        if ($null -eq $name) { continue }
        if ($name -eq $Prefix) { $entries[''] = $line }
        elseif ($name.StartsWith("$Prefix\", [System.StringComparison]::OrdinalIgnoreCase)) {
            $entries[$name.Substring($Prefix.Length + 1)] = $line
        }
        $name = $null
    }
    # The comma keeps an empty dictionary from becoming $null.
    return ,$entries
}

function Write-AclFile {
    param([string]$Path, [string]$Prefix, $Entries, $Keys)

    $lines = New-Object 'System.Collections.Generic.List[string]'
    foreach ($key in $Keys) {
        $lines.Add($(if ($key -eq '') { $Prefix } else { "$Prefix\$key" }))
        $lines.Add($Entries[[string]$key])
    }
    [System.IO.File]::WriteAllLines($Path, $lines, (New-Object System.Text.UnicodeEncoding $false, $false))
}

function Invoke-Icacls {
    param([string]$Arguments)
    # Not Start-Process: with -Wait it takes about a second for every call, and
    # without it ExitCode is empty when icacls ends before the handle is read.
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName        = 'icacls.exe'
    $psi.Arguments       = $Arguments
    $psi.UseShellExecute = $false
    $proc = [System.Diagnostics.Process]::Start($psi)
    $proc.WaitForExit()
    if ($proc.ExitCode -ne 0) { throw "icacls failed (ExitCode=$($proc.ExitCode)): icacls $Arguments" }
}

function Save-AclTree {
    # Saves the ACLs of the items in Tree. Missing = items that exist but
    # whose ACL could not be read, and folders that could not be listed.
    param($Target, $Tree, [string]$TempFile)

    Invoke-Icacls "`"$($Target.SaveArg)`" /save `"$TempFile`" /T /C /Q"
    $saved = Read-AclFile -Path $TempFile -Prefix $Target.Prefix

    $keys = @(foreach ($key in $saved.Keys) { if ($Tree.Items.ContainsKey($key)) { $key } })
    $missing = @(foreach ($key in $Tree.Items.Keys) { if (-not $saved.Contains($key)) { $key } })
    if ($missing.Count -gt 0) {
        # Leave out what was deleted while icacls was running.
        $now = Get-AclTree -Target $Target
        $missing = @($missing | Where-Object { $now.Items.ContainsKey($_) -or (Test-AclKeyUnder $_ $now.Unreadable) })
    }
    $missing = @(@($missing) + @($Tree.Unreadable) | Select-Object -Unique)

    return [PSCustomObject]@{ Entries = $saved; Keys = $keys; Missing = $missing }
}

function Get-ComparableSddl {
    # Keeps "protected" and every ACE, drops the AI / AR control flags:
    # Windows sets those when it writes an ACL, and they grant nothing.
    # An inherited ACE is dropped when the same ACE comes earlier as a direct
    # one: it changes nothing. Windows can add such copies while it restores a
    # folder whose ACL has no inheritance marks.
    param([string]$Sddl)
    $m = [regex]::Match($Sddl, '^D:((?:P|AR|AI)*)((?:\(|S:|$).*)$')
    if (-not $m.Success) { return $Sddl }
    $protected = if ($m.Groups[1].Value.Contains('P')) { 'P' } else { '' }

    $direct = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $kept = foreach ($part in [regex]::Split($m.Groups[2].Value, '(\([^()]*\))')) {
        # (type;flags;rights;...) - flags are two letters each, ID = inherited
        $ace = [regex]::Match($part, '^(\([^;]*;)((?:[A-Z]{2})*)(;.*)$')
        if ($ace.Success) {
            $flags = @([regex]::Matches($ace.Groups[2].Value, '..') | ForEach-Object { $_.Value })
            if ($flags -ccontains 'ID') {
                $other = @($flags | Where-Object { $_ -cne 'ID' }) -join ''
                if ($direct.Contains("$($ace.Groups[1].Value)$other$($ace.Groups[3].Value)")) { continue }
            }
            else { [void]$direct.Add($part) }
        }
        $part
    }
    return "D:$protected$($kept -join '')"
}

function Remove-AclWorkFolder {
    # Deletes one folder directly below Base, and nothing else.
    param([string]$Base, [string]$Name)

    if ([string]::IsNullOrWhiteSpace($Base) -or -not (Test-FabriqSafePathComponent -Value $Name)) {
        throw "Refused to delete: '$Name' in '$Base'"
    }
    $path = [System.IO.Path]::GetFullPath((Join-Path $Base $Name)).TrimEnd('\')
    $parent = [System.IO.Path]::GetFullPath($Base).TrimEnd('\')
    if ([System.IO.Path]::GetDirectoryName($path).TrimEnd('\') -ne $parent) {
        throw "Refused to delete a folder outside '$parent': $path"
    }
    if (Test-Path -LiteralPath $path) {
        Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
    }
}

function Repair-AclBackup {
    # A replacement that was cut off leaves the last good backup in
    # .previous. Put it back, or delete it when the new one is in place.
    param([string]$BackupBase, [string]$Name)

    $previousBase = Join-Path $BackupBase '.previous'
    $previous = Join-Path $previousBase $Name
    if (-not (Test-Path -LiteralPath $previous)) { return }

    $current = Join-Path $BackupBase $Name
    if (Test-Path -LiteralPath $current) {
        Remove-AclWorkFolder -Base $previousBase -Name $Name
    }
    else {
        [System.IO.Directory]::Move($previous, $current)
        Show-Warning "The last backup was not finished. The one before it was put back: $Name"
    }
}

function Show-AclItemList {
    # Up to 5 items, so that a large tree does not flood the log.
    param($Target, $Keys)
    foreach ($key in @($Keys | Select-Object -First 5)) {
        Write-Host "    $([System.IO.Path]::Combine($Target.Path, $key))" -ForegroundColor DarkGray
    }
    if (@($Keys).Count -gt 5) { Write-Host "    ... and $(@($Keys).Count - 5) more" -ForegroundColor DarkGray }
}
