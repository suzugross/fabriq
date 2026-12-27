# ========================================
# Partition Config Script
# ========================================
# Shrinks an existing partition and creates new partitions
# using PowerShell Storage cmdlets (Resize-Partition, New-Partition, Format-Volume).
# Supports multiple partition splits (e.g., C -> D + E).
#
# [NOTES]
# - Administrator privileges required
# - Every row is checked before the first change. If one row cannot be
#   applied, the module returns Error and changes nothing.
# - Only a partition created by this run is ever formatted. A partition that
#   already exists is compared with the CSV: it matches (Skip) or it does not
#   (Error). A volume locked by BitLocker looks exactly like an unformatted
#   one (FileSystemType 'Unknown'), so "no file system" is not proof that a
#   partition holds no data.
# - New partitions go to the disk that holds the source drive. Windows can
#   number the disks differently after a restart, so the DiskNumber column is
#   only compared with it (Warning).
# ========================================

Write-Host ""
Show-Separator
Write-Host "Partition Config" -ForegroundColor Cyan
Show-Separator
Write-Host ""

# A "use all remaining space" partition below this size means that there was
# no space to use (every disk has a few MB of alignment gaps).
$MIN_REMAINING_MB = 1024

# Supported file systems and the longest volume label that each accepts.
$LABEL_LIMIT = [ordered]@{ NTFS = 32; ReFS = 32; FAT = 11; FAT32 = 11; exFAT = 11 }


# ========================================
# Local Helper Functions
# ========================================

function ConvertTo-WholeNumber {
    param([string]$Text)
    # Returns $null for anything that is not a whole number >= 0
    $number = 0
    if ([int]::TryParse($Text.Trim(), [ref]$number) -and $number -ge 0) { return $number }
    return $null
}

function Get-PartitionSizeMB {
    param([string]$DriveLetter)
    $partition = Get-Partition -DriveLetter $DriveLetter -ErrorAction SilentlyContinue
    if ($null -eq $partition) { return 0 }
    return [math]::Round($partition.Size / 1MB, 0)
}

function Get-DiskFreeBytes {
    param([int]$DiskNumber)
    # Unallocated space on the disk, or $null when it cannot be read.
    # Extended partitions (MBR types 5 and 15) contain the logical ones and
    # would be counted twice.
    $disk = Get-Disk -Number $DiskNumber -ErrorAction SilentlyContinue
    $partitions = @(Get-Partition -DiskNumber $DiskNumber -ErrorAction SilentlyContinue)
    if ($null -eq $disk -or $partitions.Count -eq 0) { return $null }
    $used = [int64]0
    foreach ($p in $partitions) {
        if ($p.MbrType -notin 5, 15) { $used += [int64]$p.Size }
    }
    return [math]::Max([int64]$disk.Size - $used, [int64]$disk.LargestFreeExtent)
}

function Get-DriveLetterUse {
    param([string]$DriveLetter)
    # Free      : nothing uses the letter
    # Partition : a partition uses it
    # Movable   : a CD-ROM or an empty card reader uses it; it can be relocated
    # Other     : anything else (network drive, a disk Get-Partition cannot
    #             read). Never relocated.
    $partition = Get-Partition -DriveLetter $DriveLetter -ErrorAction SilentlyContinue
    if ($null -ne $partition) { return 'Partition' }
    $logicalDisk = Get-WmiObject Win32_LogicalDisk -Filter "DeviceID='${DriveLetter}:'" -ErrorAction SilentlyContinue
    if ($null -eq $logicalDisk) { return 'Free' }
    $volume = Get-WmiObject Win32_Volume -Filter "DriveLetter='${DriveLetter}:'" -ErrorAction SilentlyContinue
    if ($null -ne $volume -and $logicalDisk.DriveType -in 2, 5) { return 'Movable' }
    return 'Other'
}

function Get-RelocationLetter {
    param([string[]]$Reserved)
    # A free letter for a relocated device; never one that a CSV row needs
    foreach ($candidate in 'Z','Y','X','W','V','U','T','S','R','Q') {
        if ($candidate -in $Reserved) { continue }
        if ((Get-DriveLetterUse -DriveLetter $candidate) -eq 'Free') { return $candidate }
    }
    return $null
}

function Move-ConflictingDriveLetter {
    param([string]$DriveLetter, [string[]]$Reserved)
    # Relocate a conflicting device (e.g., CD-ROM) to a free drive letter
    $freeLetter = Get-RelocationLetter -Reserved $Reserved
    if (-not $freeLetter) { throw "no free drive letter to relocate $($DriveLetter): to" }
    $device = Get-WmiObject Win32_Volume -Filter "DriveLetter='${DriveLetter}:'" -ErrorAction Stop
    if ($null -eq $device) { throw "the device on $($DriveLetter): cannot be read" }
    $device.DriveLetter = "${freeLetter}:"
    $device.Put() | Out-Null
    Show-Info "Relocated conflicting drive $($DriveLetter): -> $($freeLetter):"
}

function Get-RowMismatch {
    param($Row, [int]$DiskNumber)
    # Compares the partition on the row's drive letter with the row.
    # Returns $null when it is what the CSV asks for, else the reason.
    $partition = Get-Partition -DriveLetter $Row.Letter -ErrorAction SilentlyContinue
    if ($null -eq $partition) { return "partition not found" }
    if ([int]$partition.DiskNumber -ne $DiskNumber) {
        return "is on disk $($partition.DiskNumber), not on disk $DiskNumber with $($Row.Source):"
    }

    $volume = Get-Volume -DriveLetter $Row.Letter -ErrorAction SilentlyContinue
    if ($null -eq $volume) { return "volume state cannot be read" }
    $actualFS = [string]$volume.FileSystemType
    if ($actualFS -eq '' -or $actualFS -eq 'Unknown') {
        return "has no readable file system (locked by BitLocker, or not formatted)"
    }
    if ($actualFS -ne $Row.FileSystem) { return "file system is $actualFS (expected: $($Row.FileSystem))" }
    if ($Row.Label -and [string]$volume.FileSystemLabel -ne $Row.Label) {
        return "label is '$($volume.FileSystemLabel)' (expected: '$($Row.Label)')"
    }

    if ($Row.SizeMB -gt 0) {
        $actualMB = [math]::Round($partition.Size / 1MB, 0)
        if ([math]::Abs($actualMB - $Row.SizeMB) -gt ($Row.SizeMB * 0.05)) {
            return "size is $actualMB MB (expected: ~$($Row.SizeMB) MB)"
        }
    } else {
        # "All remaining space" takes the largest free area, so no larger one
        # can be left.
        $disk = Get-Disk -Number $DiskNumber -ErrorAction SilentlyContinue
        if ($null -eq $disk) { return "free space on disk $DiskNumber cannot be read" }
        if ([int64]$disk.LargestFreeExtent -gt [int64]$partition.Size) {
            return "does not use the remaining space ($([math]::Round($disk.LargestFreeExtent / 1MB, 0)) MB still free)"
        }
    }
    return $null
}


# ========================================
# Step 1: CSV Read
# ========================================
$csvPath = Join-Path $PSScriptRoot "partition_list.csv"

$enabledItems = Import-ModuleCsv -Path $csvPath -FilterEnabled `
    -RequiredColumns @("DiskNumber", "SourceDriveLetter", "SourceSizeMB", "NewDriveLetter", "NewSizeMB", "FileSystem")

if ($null -eq $enabledItems) {
    return (New-ModuleResult -Status "Error" -Message "Failed to load partition_list.csv")
}
if ($enabledItems.Count -eq 0) {
    return (New-ModuleResult -Status "Skipped" -Message "No enabled entries")
}


# ========================================
# Step 2: Preflight (reads only, changes nothing)
# ========================================
$problems = @()

# ----------------------------------------
# 2a: CSV values
# ----------------------------------------
$rowNumber = 0
$rows = @(foreach ($item in $enabledItems) {
    $rowNumber++
    $letter  = "$($item.NewDriveLetter)".Trim().ToUpper()
    $source  = "$($item.SourceDriveLetter)".Trim().ToUpper()
    $fsText  = "$($item.FileSystem)".Trim()
    $fs      = $LABEL_LIMIT.Keys | Where-Object { $_ -eq $fsText } | Select-Object -First 1
    # A blank NewSizeMB has always meant 0 (use all remaining space)
    $sizeText = "$($item.NewSizeMB)".Trim()
    if ($sizeText -eq '') { $sizeText = '0' }

    [PSCustomObject]@{
        Number     = $rowNumber
        Letter     = $letter
        Source     = $source
        TargetMB   = ConvertTo-WholeNumber "$($item.SourceSizeMB)"
        SizeMB     = ConvertTo-WholeNumber $sizeText
        FileSystem = if ($fs) { $fs } else { $fsText }
        Label      = "$($item.VolumeLabel)".Trim()
        CsvDisk    = ConvertTo-WholeNumber "$($item.DiskNumber)"
        Name       = if ($item.Description) { $item.Description } else { "$($letter): partition" }
        Disk       = $null
        Action     = ''
    }
})

foreach ($row in $rows) {
    $at = "Row $($row.Number)"
    if ($row.Letter -notmatch '^[A-Z]$') { $problems += "${at}: NewDriveLetter '$($row.Letter)' is not a drive letter" }
    if ($row.Source -notmatch '^[A-Z]$') { $problems += "${at}: SourceDriveLetter '$($row.Source)' is not a drive letter" }
    if ($row.Letter -eq $row.Source)     { $problems += "${at}: NewDriveLetter and SourceDriveLetter are the same" }
    if (-not $row.TargetMB)              { $problems += "${at}: SourceSizeMB must be a whole number above 0" }
    if ($null -eq $row.SizeMB)           { $problems += "${at}: NewSizeMB must be a whole number (0 = all remaining space)" }
    if ($row.FileSystem -notin $LABEL_LIMIT.Keys) {
        $problems += "${at}: FileSystem '$($row.FileSystem)' is not supported"
    } elseif ($row.Label.Length -gt $LABEL_LIMIT[$row.FileSystem]) {
        $problems += "${at}: VolumeLabel is longer than $($LABEL_LIMIT[$row.FileSystem]) characters"
    }
}

# NewSizeMB=0 (use max) appears at most once and is the last entry
$useMaxRows = @($rows | Where-Object { $_.SizeMB -eq 0 })
if ($useMaxRows.Count -gt 1) {
    $problems += "Only one row may have NewSizeMB=0 (all remaining space)"
} elseif ($useMaxRows.Count -eq 1 -and $rows[-1].SizeMB -ne 0) {
    $problems += "The NewSizeMB=0 row must be the last row"
}

$duplicates = @($rows | Group-Object Letter | Where-Object { $_.Count -gt 1 })
if ($duplicates.Count -gt 0) {
    $problems += "Duplicate NewDriveLetter: $(@($duplicates | ForEach-Object { $_.Name }) -join ', ')"
}

# ----------------------------------------
# 2b: State of the PC (only when the CSV itself is sound)
# ----------------------------------------
# Shrink targets, deduplicated by letter+size
$shrinkTargets = @()
$sources = @{}

if ($problems.Count -eq 0) {
    foreach ($row in $rows) {
        if (-not $sources.ContainsKey($row.Source)) {
            $partition = Get-Partition -DriveLetter $row.Source -ErrorAction SilentlyContinue
            $sources[$row.Source] = [PSCustomObject]@{ Partition = $partition; NeedsShrink = $false; FreedBytes = [int64]0 }
            if ($null -eq $partition) { $problems += "$($row.Source): source partition not found" }
        }
        $info = $sources[$row.Source]
        if ($null -eq $info.Partition) { continue }

        $row.Disk = [int]$info.Partition.DiskNumber
        if ($null -ne $row.CsvDisk -and $row.CsvDisk -ne $row.Disk) {
            Show-Warning "$($row.Letter): the CSV says disk $($row.CsvDisk), but $($row.Source): is on disk $($row.Disk) - disk $($row.Disk) is used"
        }

        if (@($shrinkTargets | Where-Object { $_.Letter -eq $row.Source -and $_.TargetMB -eq $row.TargetMB }).Count -eq 0) {
            $currentMB = [math]::Round($info.Partition.Size / 1MB, 0)
            $shrinkTargets += [PSCustomObject]@{ Letter = $row.Source; TargetMB = $row.TargetMB; CurrentMB = $currentMB }
            if ($currentMB -gt $row.TargetMB) {
                $info.NeedsShrink = $true
                $targetBytes = [int64]$row.TargetMB * 1MB
                $info.FreedBytes = [math]::Max($info.FreedBytes, [int64]$info.Partition.Size - $targetBytes)
                try {
                    $supportedSize = Get-PartitionSupportedSize -DriveLetter $row.Source -ErrorAction Stop
                    if ($targetBytes -lt $supportedSize.SizeMin) {
                        $problems += "$($row.Source): cannot be shrunk to $($row.TargetMB) MB (minimum: $([math]::Ceiling($supportedSize.SizeMin / 1MB)) MB)"
                    }
                }
                catch {
                    $problems += "$($row.Source): the minimum size cannot be read: $_"
                }
            }
        }
    }
}

if ($problems.Count -eq 0) {
    $newLetters = @($rows | ForEach-Object { $_.Letter })

    foreach ($row in $rows) {
        switch (Get-DriveLetterUse -DriveLetter $row.Letter) {
            'Free'    { $row.Action = 'Create' }
            'Movable' {
                $row.Action = 'Relocate'
                if (-not (Get-RelocationLetter -Reserved $newLetters)) {
                    $problems += "$($row.Letter): is used by another device, and no letter is free to move it to"
                }
            }
            'Partition' {
                $mismatch = Get-RowMismatch -Row $row -DiskNumber $row.Disk
                if ($mismatch) {
                    $problems += "$($row.Letter): already exists but does not match the CSV: $mismatch"
                } else {
                    $row.Action = 'Exists'
                }
            }
            default { $problems += "$($row.Letter): is used by a network drive or by a disk that cannot be read" }
        }
    }

    # Every partition of this source exists, yet the source is still larger
    # than its target: they were not made by this CSV. Shrinking now would
    # only leave unused space.
    foreach ($letter in $sources.Keys) {
        $toCreate = @($rows | Where-Object { $_.Source -eq $letter -and $_.Action -ne 'Exists' })
        if ($sources[$letter].NeedsShrink -and $toCreate.Count -eq 0) {
            $problems += "$($letter): is larger than the CSV asks for, but the new partitions already exist"
        }
    }

    # Space. This is the least that is needed: it never rejects a layout that
    # could work, and it stops the ones that cannot before C: is shrunk.
    foreach ($diskGroup in @($rows | Where-Object { $_.Action -in 'Create', 'Relocate' } | Group-Object Disk)) {
        $diskNumber = [int]$diskGroup.Name
        $available = Get-DiskFreeBytes -DiskNumber $diskNumber
        if ($null -eq $available) {
            $problems += "Free space on disk $diskNumber cannot be read"
            continue
        }
        foreach ($info in $sources.Values) {
            if ([int]$info.Partition.DiskNumber -eq $diskNumber) { $available += $info.FreedBytes }
        }
        $needed = [int64]0
        foreach ($row in $diskGroup.Group) {
            $needed += [int64]$(if ($row.SizeMB -eq 0) { $MIN_REMAINING_MB } else { $row.SizeMB }) * 1MB
        }
        if ($needed -gt $available) {
            $problems += "Not enough space on disk ${diskNumber}: at least $([math]::Round($needed / 1MB, 0)) MB needed, $([math]::Floor($available / 1MB)) MB available"
        }
    }
}

if ($problems.Count -gt 0) {
    foreach ($problem in $problems) { Show-Error $problem }
    Show-Info "Nothing was changed."
    Write-Host ""
    return (New-ModuleResult -Status "Error" -Message "Nothing was changed. $($problems -join '; ')")
}


# ========================================
# Step 3: Dry-run Display
# ========================================
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "Partition Changes" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""

foreach ($src in $shrinkTargets) {
    if ($src.CurrentMB -le $src.TargetMB) {
        Write-Host "  [SKIP] $($src.Letter): shrink - already $($src.CurrentMB) MB (<= target $($src.TargetMB) MB)" -ForegroundColor DarkGray
    } else {
        Write-Host "  [APPLY] $($src.Letter): shrink $($src.CurrentMB) MB -> $($src.TargetMB) MB" -ForegroundColor Yellow
    }
    Write-Host ""
}

foreach ($row in $rows) {
    if ($row.Action -eq 'Exists') {
        Write-Host "  [SKIP] $($row.Letter): already exists and matches ($(Get-PartitionSizeMB -DriveLetter $row.Letter) MB)" -ForegroundColor DarkGray
    } else {
        if ($row.Action -eq 'Relocate') {
            Write-Host "  [RELOCATE] $($row.Letter): is used by another device (CD-ROM etc.) - will be relocated" -ForegroundColor Yellow
        }
        $sizeLabel = if ($row.SizeMB -eq 0) { "remaining space" } else { "$($row.SizeMB) MB" }
        Write-Host "  [APPLY] $($row.Name)" -ForegroundColor Yellow
        Write-Host "    Drive: $($row.Letter):  Disk: $($row.Disk)  Size: $sizeLabel  FS: $($row.FileSystem)  Label: $($row.Label)" -ForegroundColor DarkGray
    }
    Write-Host ""
}

Write-Host "========================================" -ForegroundColor Yellow
Write-Host ""


# ========================================
# Step 4: Confirm Execution
# ========================================
$cancelResult = Confirm-ModuleExecution -Message "Apply partition changes?"
if ($null -ne $cancelResult) { return $cancelResult }

Write-Host ""


# ========================================
# Step 5: Apply Changes
# ========================================
$successCount = 0
$skipCount    = 0
$failCount    = 0

# ----------------------------------------
# Phase A: Shrink source partitions
# ----------------------------------------
foreach ($src in $shrinkTargets) {
    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Shrinking: $($src.Letter): -> $($src.TargetMB) MB" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    # Read again: an earlier row can have shrunk the same drive further
    $currentMB = Get-PartitionSizeMB -DriveLetter $src.Letter
    if ($currentMB -gt 0 -and $currentMB -le $src.TargetMB) {
        Show-Skip "$($src.Letter): is already $($currentMB) MB (<= target $($src.TargetMB) MB)"
        Write-Host ""
        continue
    }

    try {
        Resize-Partition -DriveLetter $src.Letter -Size ([int64]$src.TargetMB * 1MB) -ErrorAction Stop
        Show-Success "Shrunk $($src.Letter): to $($src.TargetMB) MB"
        $successCount++
    }
    catch {
        Show-Error "Failed to shrink $($src.Letter): $_"
        $failCount++
    }

    Write-Host ""
    if ($failCount -gt 0) { break }
}

if ($failCount -gt 0) {
    # Without the freed space, "all remaining space" would be some other gap.
    Show-Error "No partition was created because the shrink failed."
    Write-Host ""
    return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
        -Title "Partition Config Results" -MessageSuffix "(shrink failed, no partition created)" -Verified $false)
}

# ----------------------------------------
# Phase B: Create new partitions (in CSV order)
# ----------------------------------------
foreach ($row in $rows) {
    $letter = $row.Letter

    Write-Host "----------------------------------------" -ForegroundColor White
    Write-Host "Creating: $($row.Name)" -ForegroundColor Cyan
    Write-Host "----------------------------------------" -ForegroundColor White

    if ($row.Action -eq 'Exists') {
        Show-Skip "$($letter): already exists and matches"
        Write-Host ""
        $skipCount++
        continue
    }

    if ($failCount -gt 0) {
        # A later "all remaining space" row would take the space of the
        # failed one, and a re-run could not repair that.
        Show-Error "$($letter): not created because an earlier partition failed"
        Write-Host ""
        $failCount++
        continue
    }

    $newPartition = $null
    try {
        if ($row.Action -eq 'Relocate') {
            Move-ConflictingDriveLetter -DriveLetter $letter -Reserved $newLetters
        }

        if ($row.SizeMB -eq 0) {
            $newPartition = New-Partition -DiskNumber $row.Disk -UseMaximumSize -DriveLetter $letter -ErrorAction Stop
        } else {
            $newPartition = New-Partition -DiskNumber $row.Disk -Size ([int64]$row.SizeMB * 1MB) -DriveLetter $letter -ErrorAction Stop
        }

        # Format the partition object that was just returned, not "whatever
        # has this drive letter".
        Format-Volume -Partition $newPartition -FileSystem $row.FileSystem -NewFileSystemLabel $row.Label -Confirm:$false -ErrorAction Stop | Out-Null

        Show-Success "Created $($letter): ($(Get-PartitionSizeMB -DriveLetter $letter) MB, $($row.FileSystem), Label: $($row.Label))"
        $successCount++
    }
    catch {
        Show-Error "Failed to create $($letter): $_"
        if ($null -ne $newPartition) {
            Show-Error "$($letter): was created but not formatted. Delete it in Disk Management before running this again."
        }
        $failCount++
    }

    Write-Host ""
}


# ========================================
# Step 5.5: Post-Apply Verification
# ========================================
$verifyFail = 0

Write-Host "----------------------------------------" -ForegroundColor White
Write-Host "Verification" -ForegroundColor Cyan
Write-Host "----------------------------------------" -ForegroundColor White

# Source partitions. The shrink step accepts "already at or below target" as
# applied, so only a partition still larger than the target (+5%) fails.
foreach ($src in $shrinkTargets) {
    $actualMB = Get-PartitionSizeMB -DriveLetter $src.Letter
    if ($actualMB -le 0) {
        Write-Host "  [VERIFY FAILED] $($src.Letter): partition size unreadable" -ForegroundColor Red
        $verifyFail++
    } elseif ($actualMB -le ($src.TargetMB * 1.05)) {
        Write-Host "  [VERIFIED] $($src.Letter): size $($actualMB) MB (target: <= $($src.TargetMB) MB)" -ForegroundColor Green
    } else {
        Write-Host "  [VERIFY FAILED] $($src.Letter): size $($actualMB) MB (expected: <= ~$($src.TargetMB) MB)" -ForegroundColor Red
        $verifyFail++
    }
}

# New partitions, with the same comparison as the preflight
foreach ($row in $rows) {
    $mismatch = Get-RowMismatch -Row $row -DiskNumber $row.Disk
    if ($mismatch) {
        Write-Host "  [VERIFY FAILED] $($row.Letter): $mismatch" -ForegroundColor Red
        $verifyFail++
    } else {
        Write-Host "  [VERIFIED] $($row.Letter): disk $($row.Disk), $($row.FileSystem), $(Get-PartitionSizeMB -DriveLetter $row.Letter) MB" -ForegroundColor Green
    }
}

Write-Host ""

$verified = ($verifyFail -eq 0)


# ========================================
# Step 6: Return Result
# ========================================
return (New-BatchResult -Success $successCount -Skip $skipCount -Fail $failCount `
    -Title "Partition Config Results" -Verified $verified)
