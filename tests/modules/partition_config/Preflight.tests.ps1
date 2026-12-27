# ========================================
# Pester v5 tests: partition_config checks every row before the first change
# ========================================
# Target   : modules/standard/partition_config/partition_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# Storage cmdlets and Get-WmiObject are functions that work on a table in
# memory. The child also has no module path and no module auto-loading, so a
# cmdlet without a stub is "not recognized" there instead of changing this PC.
# The first test checks that.
#
# The PC that most tests start from (as on the test VM):
#   disk 0 : C: 64300 MB, a recovery partition behind it, no free space
#   disk 1 : E: 5000 MB, no free space
#   D:     : CD-ROM
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that the outcome is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = @(foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    })

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
Remove-Item Alias:gwmi -ErrorAction SilentlyContinue
$env:PSModulePath = ''
$PSModuleAutoLoadingPreference = 'None'
'@

    $script:Stubs = @'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Calls = New-Object System.Collections.ArrayList
$global:OnResize = { }
$global:OnFormat = { }
$global:MinimumMB = 32175
# Unallocated space per disk, in MB, as one area
$global:Free = @{ 0 = 1; 1 = 1 }
$global:Parts = New-Object System.Collections.ArrayList
$global:Devices = New-Object System.Collections.ArrayList

function Add-Part {
    param([int]$Disk, [string]$Letter, [int]$MB, [string]$FS = 'NTFS', [string]$Label = '')
    [void]$global:Parts.Add([PSCustomObject]@{
        DiskNumber = $Disk; DriveLetter = $Letter; Size = [int64]$MB * 1MB; MbrType = $null; FS = $FS; Label = $Label })
}
# DriveType: 2 = removable, 3 = local, 4 = network, 5 = CD-ROM
function Add-Device {
    param([string]$Letter, [int]$DriveType)
    [void]$global:Devices.Add([PSCustomObject]@{ DriveLetter = "${Letter}:"; DriveType = $DriveType })
}
Add-Part 0 'C' 64300
Add-Part 0 '' 1017
Add-Part 1 'E' 5000 'NTFS' 'DATA'
Add-Device 'D' 5

function Get-Partition {
    [CmdletBinding()] param([string]$DriveLetter, [int]$DiskNumber = -1)
    if ($DriveLetter) { return $global:Parts | Where-Object { $_.DriveLetter -eq $DriveLetter } }
    $global:Parts | Where-Object { $_.DiskNumber -eq $DiskNumber }
}
function Get-Disk {
    [CmdletBinding()] param([int]$Number)
    $sum = ($global:Parts | Where-Object { $_.DiskNumber -eq $Number } | Measure-Object Size -Sum).Sum
    $free = [int64]$global:Free[$Number] * 1MB
    [PSCustomObject]@{ Number = $Number; Size = [int64]$sum + $free; LargestFreeExtent = $free }
}
function Get-Volume {
    [CmdletBinding()] param([string]$DriveLetter)
    $global:Parts | Where-Object { $_.DriveLetter -eq $DriveLetter -and $_.FS -ne 'UNREADABLE' } |
        ForEach-Object { [PSCustomObject]@{
            FileSystemType = $_.FS; FileSystemLabel = $_.Label
            FileSystem = $(if ($_.FS -eq 'Unknown') { '' } else { $_.FS }) } }
}
function Get-PartitionSupportedSize {
    [CmdletBinding()] param([string]$DriveLetter)
    [PSCustomObject]@{ SizeMin = [int64]$global:MinimumMB * 1MB }
}
function Resize-Partition {
    [CmdletBinding()] param([string]$DriveLetter, [int64]$Size)
    [void]$global:Calls.Add("resize $DriveLetter $($Size / 1MB)")
    & $global:OnResize
    $p = Get-Partition -DriveLetter $DriveLetter
    $global:Free[$p.DiskNumber] += ($p.Size - $Size) / 1MB
    $p.Size = $Size
}
function New-Partition {
    [CmdletBinding()] param([int]$DiskNumber, [switch]$UseMaximumSize, [int64]$Size, [string]$DriveLetter)
    $mb = if ($UseMaximumSize) { $global:Free[$DiskNumber] } else { $Size / 1MB }
    [void]$global:Calls.Add("new disk$DiskNumber $DriveLetter $mb")
    if ($mb -gt $global:Free[$DiskNumber]) { throw 'Not enough available capacity' }
    if ($global:Devices | Where-Object { $_.DriveLetter -eq "${DriveLetter}:" }) { throw 'The requested access path is already in use' }
    $global:Free[$DiskNumber] -= $mb
    Add-Part $DiskNumber $DriveLetter $mb 'Unknown'
    Get-Partition -DriveLetter $DriveLetter
}
function Format-Volume {
    [CmdletBinding(SupportsShouldProcess)] param($Partition, [string]$FileSystem, [string]$NewFileSystemLabel)
    [void]$global:Calls.Add("format $($Partition.DriveLetter) $FileSystem $NewFileSystemLabel")
    & $global:OnFormat
    $Partition.FS = $FileSystem
    $Partition.Label = $NewFileSystemLabel
}
function Get-WmiObject {
    [CmdletBinding()] param([Parameter(Position = 0)][string]$Class, [string]$Filter)
    $letter = [regex]::Match($Filter, "'([A-Z]:)'").Groups[1].Value
    $device = $global:Devices | Where-Object { $_.DriveLetter -eq $letter } | Select-Object -First 1
    if ($device) {
        # A network drive has a logical disk, but no volume
        if ($Class -eq 'Win32_Volume' -and $device.DriveType -eq 4) { return }
        if (-not $device.PSObject.Methods['Put']) {
            $device | Add-Member ScriptMethod Put { [void]$global:Calls.Add("move to $($this.DriveLetter)") }
        }
        return $device
    }
    $part = $global:Parts | Where-Object { "$($_.DriveLetter):" -eq $letter }
    if ($part) { [PSCustomObject]@{ DriveLetter = $letter; DriveType = 3 } }
}
'@

    $script:Run = @'
$out = @(& $ModuleScript)
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Calls       = @($global:Calls)
    Parts       = @($global:Parts | Where-Object { $_.DriveLetter } | ForEach-Object {
        "$($_.DriveLetter) disk$($_.DiskNumber) $($_.Size / 1MB) $($_.FS) $($_.Label)".Trim() })
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module on the PC described by $Setup. $Rows are
    # "DiskNumber,SourceDriveLetter,SourceSizeMB,NewDriveLetter,NewSizeMB,FileSystem,VolumeLabel".
    function Invoke-PartitionConfig {
        param([string[]]$Rows, [scriptblock]$Setup = { }, [switch]$Twice)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\partition_config\partition_config.ps1') -Destination $dir
        $lines = @('Enabled,DiskNumber,SourceDriveLetter,SourceSizeMB,NewDriveLetter,NewSizeMB,FileSystem,VolumeLabel,Description,Segment') +
            @($Rows | ForEach-Object { "1,$_,," })
        Set-Content -LiteralPath (Join-Path $dir 'partition_list.csv') -Value $lines -Encoding Ascii
        $first = if ($Twice) { '$null = & $ModuleScript; $global:Calls.Clear()' } else { '' }
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $first, $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'partition_config.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }

    function Assert-NothingChanged {
        param($Result, [string]$Reason)
        $Result.Status | Should -Be 'Error'
        $Result.Message | Should -Match ([regex]::Escape($Reason))
        $Result.Message | Should -BeLike 'Nothing was changed.*'
        @($Result.Calls).Count | Should -Be 0
        $Result.OutputCount | Should -Be 1
    }
}

Describe 'partition_config test isolation' {

    It 'cannot reach the real Storage cmdlets, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Resize-Partition', 'New-Partition', 'Format-Volume', 'Remove-Partition', 'Set-Partition',
                  'Storage\Resize-Partition', 'Storage\New-Partition', 'Storage\Format-Volume') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 8
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'partition_config: layouts that can be applied' {

    It 'shrinks C:, moves the CD-ROM and creates D: from the remaining space' {
        $r = Invoke-PartitionConfig '0,C,54060,D,0,NTFS,Data'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.OutputCount | Should -Be 1
        $r.Calls | Should -Be @('resize C 54060', 'move to Z:', 'new disk0 D 10241', 'format D NTFS Data')
        $r.Parts | Should -Contain 'C disk0 54060 NTFS'
        $r.Parts | Should -Contain 'D disk0 10241 NTFS Data'
    }

    It 'creates two partitions from one shrink' {
        $r = Invoke-PartitionConfig '0,C,44060,D,10240,NTFS,Data', '0,C,44060,F,0,ntfs,Backup'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        @($r.Calls -like 'resize*').Count | Should -Be 1
        $r.Parts | Should -Contain 'D disk0 10240 NTFS Data'
        $r.Parts | Should -Contain 'F disk0 10001 NTFS Backup'
    }

    It 'is Skipped and changes nothing on the second run (NewSizeMB=<Size>)' -ForEach @(@{ Size = 0 }, @{ Size = 10240 }) {
        $r = Invoke-PartitionConfig "0,C,54060,D,$Size,NTFS,Data" -Twice
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        @($r.Calls).Count | Should -Be 0
    }

    It 'adds a second partition to a PC that already has the first' {
        $r = Invoke-PartitionConfig '0,C,44060,D,10240,NTFS,Data', '0,C,44060,F,10240,NTFS,Backup' {
            $global:Devices.Clear(); $global:Parts[0].Size = [int64]54060 * 1MB
            Add-Part 0 'D' 10240 'NTFS' 'Data'; $global:Free[0] = 300
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Calls | Should -Be @('resize C 44060', 'new disk0 F 10240', 'format F NTFS Backup')
    }

    It 'does not move the CD-ROM to a letter that another row needs' {
        $r = Invoke-PartitionConfig '0,C,44060,D,10240,NTFS,Data', '0,C,44060,Z,0,NTFS,Backup'
        $r.Status | Should -Be 'Success'
        $r.Calls | Should -Contain 'move to Y:'
    }
}

Describe 'partition_config: the disk of the source drive is used' {

    BeforeAll {
        # After a restart Windows has numbered the disks the other way round.
        # Disk 0 (E:) even has room, so a partition could be made there.
        $script:Swapped = {
            $global:Parts[0].DiskNumber = 1; $global:Parts[1].DiskNumber = 1; $global:Parts[2].DiskNumber = 0
            $global:Free = @{ 0 = 20000; 1 = 1 }
        }
    }

    It 'creates D: on the disk of C:, whatever DiskNumber says' {
        $r = Invoke-PartitionConfig '0,C,54060,D,0,NTFS,Data' $script:Swapped
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Parts | Should -Contain 'D disk1 10241 NTFS Data'
        $r.Screen | Should -Match '\[WARNING\] D: the CSV says disk 0, but C: is on disk 1'
    }

    It 'is still Skipped when the numbers change after D: was made' {
        $r = Invoke-PartitionConfig '1,C,54060,D,0,NTFS,Data' -Twice
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
    }
}

Describe 'partition_config: an existing partition is never formatted' {

    It 'stops at a D: without a readable file system (locked by BitLocker looks the same)' {
        $r = Invoke-PartitionConfig '0,C,54060,D,10240,NTFS,Data' {
            $global:Devices.Clear(); $global:Parts[0].Size = [int64]54060 * 1MB; Add-Part 0 'D' 10240 'Unknown'
        }
        Assert-NothingChanged $r 'D: already exists but does not match the CSV: has no readable file system (locked by BitLocker, or not formatted)'
        $r.Parts | Should -Contain 'D disk0 10240 Unknown'
    }

    It 'stops at a D: whose volume cannot be read' {
        $r = Invoke-PartitionConfig '0,C,54060,D,10240,NTFS,Data' {
            $global:Devices.Clear(); $global:Parts[0].Size = [int64]54060 * 1MB; Add-Part 0 'D' 10240 'UNREADABLE'
        }
        Assert-NothingChanged $r 'volume state cannot be read'
    }
}

Describe 'partition_config: nothing is changed when a row cannot be applied' {

    It 'letter of a partition on another disk (NewSizeMB=<Size>)' -ForEach @(@{ Size = 0 }, @{ Size = 10240 }) {
        $r = Invoke-PartitionConfig "0,C,54060,E,$Size,NTFS,Data"
        Assert-NothingChanged $r 'E: already exists but does not match the CSV: is on disk 1, not on disk 0 with C:'
    }

    It 'existing D: with <Case>' -ForEach @(
        @{ Case = 'another label'; MB = 10240; FS = 'NTFS'; Label = 'OLD'; Size = 0; Free = 1; Reason = "label is 'OLD'" }
        @{ Case = 'another size'; MB = 5000; FS = 'NTFS'; Label = 'Data'; Size = 10240; Free = 5240; Reason = 'size is 5000 MB' }
        @{ Case = 'more space left than it uses'; MB = 5000; FS = 'NTFS'; Label = 'Data'; Size = 0; Free = 5240; Reason = 'does not use the remaining space' }
        @{ Case = 'another file system'; MB = 10240; FS = 'FAT32'; Label = 'Data'; Size = 0; Free = 1; Reason = 'file system is FAT32' }
    ) {
        $setup = [scriptblock]::Create("`$global:Devices.Clear(); `$global:Parts[0].Size = [int64]54060 * 1MB; `$global:Free[0] = $Free; Add-Part 0 'D' $MB '$FS' '$Label'")
        Assert-NothingChanged (Invoke-PartitionConfig "0,C,54060,D,$Size,NTFS,Data" $setup) $Reason
    }

    It 'D: matches, but C: is still larger than its target' {
        $r = Invoke-PartitionConfig '0,C,54060,D,10240,NTFS,Data' {
            $global:Devices.Clear(); Add-Part 0 'D' 10240 'NTFS' 'Data'
        }
        Assert-NothingChanged $r 'C: is larger than the CSV asks for, but the new partitions already exist'
    }

    It 'letter of a network drive' {
        $r = Invoke-PartitionConfig '0,C,54060,N,0,NTFS,Data' { Add-Device 'N' 4 }
        Assert-NothingChanged $r 'N: is used by a network drive'
    }

    It 'local disk that Get-Partition does not report is not moved to another letter' {
        $r = Invoke-PartitionConfig '0,C,54060,G,0,NTFS,Data' { Add-Device 'G' 3 }
        Assert-NothingChanged $r 'by a disk that cannot be read'
    }

    It '<Case>' -ForEach @(
        @{ Case = 'C: is smaller than the target and there is no free space, remaining space'; Row = '0,C,102400,D,0,NTFS,Data'; Reason = 'Not enough space on disk 0' }
        @{ Case = 'C: is smaller than the target and there is no free space, fixed size'; Row = '0,C,102400,D,10240,NTFS,Data'; Reason = 'Not enough space on disk 0' }
        @{ Case = 'the shrink frees less than D: needs'; Row = '0,C,59760,D,10240,NTFS,Data'; Reason = 'Not enough space on disk 0' }
        @{ Case = 'C: cannot be shrunk that far'; Row = '0,C,20480,D,0,NTFS,Data'; Reason = 'C: cannot be shrunk to 20480 MB (minimum: 32175 MB)' }
        @{ Case = 'the source drive does not exist'; Row = '0,Q,20480,D,0,NTFS,Data'; Reason = 'Q: source partition not found' }
        @{ Case = 'blank sizes and letters'; Row = '0,,,,,NTFS,'; Reason = 'SourceSizeMB must be a whole number above 0' }
        @{ Case = 'a size that is not a number'; Row = '0,C,54060,D,10GB,NTFS,Data'; Reason = 'NewSizeMB must be a whole number' }
        @{ Case = 'an unknown file system'; Row = '0,C,54060,D,0,NTSF,Data'; Reason = "FileSystem 'NTSF' is not supported" }
        @{ Case = 'the same letter for source and new'; Row = '0,C,54060,C,0,NTFS,'; Reason = 'are the same' }
    ) {
        Assert-NothingChanged (Invoke-PartitionConfig $Row) $Reason
    }

    It 'one bad row stops the good rows too' {
        $r = Invoke-PartitionConfig '0,C,44060,D,10240,NTFS,Data', '0,C,44060,E,0,NTFS,Backup'
        Assert-NothingChanged $r 'E: already exists but does not match the CSV'
    }
}

Describe 'partition_config: a failure while applying' {

    It 'creates nothing when the shrink fails, although there is free space' {
        $r = Invoke-PartitionConfig '0,C,54060,D,0,NTFS,Data' {
            $global:Free[0] = 3000; $global:OnResize = { throw 'volume with errors' }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'shrink failed, no partition created'
        $r.Calls | Should -Be @('resize C 54060')
    }

    It 'does not give the space of a failed partition to the next row' {
        $r = Invoke-PartitionConfig '0,C,44060,D,10240,NTFS,Data', '0,C,44060,F,0,NTFS,Backup' {
            $global:OnFormat = { throw 'format failed' }
        }
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 2'
        @($r.Calls -like 'new *') | Should -Be @('new disk0 D 10240')
        $r.Screen | Should -Match 'D: was created but not formatted'
    }
}
