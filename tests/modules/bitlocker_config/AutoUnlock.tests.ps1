# ========================================
# Pester v5 tests: bitlocker_config Auto Unlock result
# ========================================
# Target   : modules/standard/bitlocker_config/bitlocker_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: every scenario runs in one child powershell.exe where module
# auto-loading is off and all BitLocker, TPM and registry commands are
# functions that only change a table in memory. No real drive is touched.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    $harness = Join-Path $script:Work 'harness.ps1'
    Set-Content -LiteralPath $harness -Encoding UTF8 -Value @'
param([string]$ModuleScript, [string]$ScenarioFile, [string]$ResultFile, [string]$EvidenceRoot)
Import-Module Microsoft.PowerShell.Management, Microsoft.PowerShell.Utility, Microsoft.PowerShell.Security
$PSModuleAutoLoadingPreference = 'None'

function Show-Info    { param($Message) $global:Log += "[INFO] $Message" }
function Show-Success { param($Message) $global:Log += "[SUCCESS] $Message" }
function Show-Warning { param($Message) $global:Log += "[WARNING] $Message" }
function Show-Error   { param($Message) $global:Log += "[ERROR] $Message" }
function Show-Skip    { param($Message) $global:Log += "[SKIP] $Message" }
function Write-Host { }
function Confirm-ModuleExecution { param($Message) return $null }
function Import-ModuleCsv { param($Path, [switch]$FilterEnabled) return ,@($global:Rows) }
function New-ModuleResult { param($Status, $Message, $Verified = $null) return [PSCustomObject]@{ Status = $Status; Message = $Message; Verified = $Verified } }
function New-BatchResult {
    param([int]$Success, [int]$Skip, [int]$Fail, $Title, $MessageSuffix, $Verified)
    $status = if ($Fail -eq 0 -and $Success -gt 0) { 'Success' } elseif ($Success -gt 0) { 'Partial' } elseif ($Fail -gt 0) { 'Error' } else { 'Skipped' }
    return [PSCustomObject]@{ Status = $status; Message = "Success: $Success, Skip: $Skip, Fail: $Fail $MessageSuffix"; Verified = $Verified }
}
function Get-Tpm { param($ErrorAction) return [PSCustomObject]@{ TpmPresent = $true; TpmReady = $true } }
function Set-ItemProperty { param($Path, $Name, $Value, $Type, [switch]$Force, $ErrorAction) }
function Test-Path {
    param($Path)
    if ($Path -match '^([A-Z]:)\\$') { return ($global:Vol.ContainsKey($Matches[1]) -and $global:Vol[$Matches[1]].LockStatus -ne 'Locked') }
    if ($Path -like 'HKLM:*') { return $true }
    return (Microsoft.PowerShell.Management\Test-Path -Path $Path)
}
function Get-BitLockerVolume {
    param($MountPoint, $ErrorAction)
    if (-not $global:Vol.ContainsKey($MountPoint)) { return $null }
    $v = $global:Vol[$MountPoint]
    $copy = @{}; foreach ($k in $v.Keys) { $copy[$k] = $v[$k] }
    $copy.KeyProtector = @($v.KeyProtector)
    return [PSCustomObject]$copy
}
function Add-Protector {
    param($MountPoint, $Type, $Auto = $null)
    $id = '{' + [guid]::NewGuid().ToString().ToUpper() + '}'
    $rp = if ($Type -eq 'RecoveryPassword') { "DUMMY-KEY-$MountPoint" } else { '' }
    $global:Vol[$MountPoint].KeyProtector = @($global:Vol[$MountPoint].KeyProtector) + [PSCustomObject]@{ KeyProtectorType = $Type; KeyProtectorId = $id; RecoveryPassword = $rp; AutoUnlockProtector = $Auto }
}
function Enable-BitLocker {
    param($MountPoint, $EncryptionMethod, [switch]$RecoveryPasswordProtector, [switch]$TpmAndPinProtector, $Pin, [switch]$UsedSpaceOnly, [switch]$SkipHardwareTest, $ErrorAction)
    $global:Calls += "encrypt $MountPoint"
    $global:Vol[$MountPoint].VolumeStatus = 'EncryptionInProgress'
    $global:Vol[$MountPoint].EncryptionMethod = $EncryptionMethod
    if ($TpmAndPinProtector) { Add-Protector $MountPoint 'TpmPin' } else { Add-Protector $MountPoint 'RecoveryPassword' }
}
function Add-BitLockerKeyProtector {
    param($MountPoint, [switch]$RecoveryPasswordProtector, [switch]$TpmAndPinProtector, $Pin, $ErrorAction)
    if ($TpmAndPinProtector) { Add-Protector $MountPoint 'TpmPin' } else { Add-Protector $MountPoint 'RecoveryPassword' }
}
function Remove-BitLockerKeyProtector {
    param($MountPoint, $KeyProtectorId, $ErrorAction)
    $global:Vol[$MountPoint].KeyProtector = @($global:Vol[$MountPoint].KeyProtector | Where-Object { $_.KeyProtectorId -ne $KeyProtectorId })
}
function Enable-StubUnlock {
    param($MountPoint)
    $global:Vol[$MountPoint].AutoUnlockEnabled = $true
    Add-Protector $MountPoint 'ExternalKey' $true
    Set-KeyStore $MountPoint $global:Vol[$MountPoint].KeyProtector[-1].KeyProtectorId
}
function Enable-BitLockerAutoUnlock {
    param($MountPoint, $ErrorAction)
    $saved = Microsoft.PowerShell.Management\Test-Path -Path (Join-Path $global:FabriqEvidenceBasePath "bitlocker\PC1_$($MountPoint[0]).txt")
    $global:Calls += "unlock $MountPoint saved=$saved"
    switch ($global:Unlock[$MountPoint]) {
        'throw'        { throw 'dummy 0x80310020' }
        'silent'       { return }
        'throwEnabled' { Enable-StubUnlock $MountPoint; throw 'dummy late error' }
        default        { Enable-StubUnlock $MountPoint }
    }
    return $global:Vol[$MountPoint]
}

# Registry and CIM reads. An alias wins over the function in the module.
function Get-StubKeyPresence {
    param($Hive, $SubKey)
    $global:Keys += "$Hive\$SubKey"
    if ($SubKey -match '\\$') { return 'Denied' }
    $name = $SubKey.Split('\')[-1]
    if ($Hive -eq 'CurrentUser') {
        if ($global:Store.HkcuError) { return 'Error' }
        if ($global:Store.Hkcu -contains $name) { return 'Opened' }
        return 'Missing'
    }
    if ($global:Store.Hklm.ContainsKey($name)) { return $global:Store.Hklm[$name] }
    if ($global:Store.DenyAll) { return 'Denied' }
    return 'Missing'
}
Set-Alias -Name Get-RegistryKeyPresence -Value Get-StubKeyPresence -Scope Global
function Get-CimInstance {
    param($Namespace, $ClassName, $Filter, $ErrorAction)
    if ($Filter -notmatch "^DriveLetter = '([A-Z]:)'$") { throw "unexpected filter: $Filter" }
    $id = $global:VolumeId[$Matches[1]]
    if ($id -eq 'throw') { throw 'dummy CIM error' }
    return [PSCustomObject]@{ PersistentVolumeID = $id }
}
# Put the key of a drive where the scenario says Windows stores it.
function Set-KeyStore {
    param($MountPoint, $Id)
    $kind = $global:Scope[$MountPoint]
    $vid = $global:VolumeId[$MountPoint]
    switch ($kind) {
        'user'        { $global:Store.Hkcu += $Id }
        'userStale'   { $global:Store.Hkcu += $Id; $global:Store.Hklm[$vid] = 'Denied' }
        'machineOpen' { $global:Store.Hklm[$vid] = 'Opened' }
        'none'        { }
        'hkcuError'   { $global:Store.HkcuError = $true; $global:Store.Hklm[$vid] = 'Denied' }
        'denyAll'     { $global:Store.DenyAll = $true; $global:Store.Hklm[$vid] = 'Denied' }
        'hklmError'   { $global:Store.Hklm[$vid] = 'Error' }
        'noVolumeId'  { $global:VolumeId[$MountPoint] = '' }
        'cimError'    { $global:VolumeId[$MountPoint] = 'throw' }
        default       { $global:Store.Hklm[$vid] = 'Denied' }
    }
    $kp = $global:Vol[$MountPoint].KeyProtector[-1]
    if ($kind -eq 'badId') { $kp.KeyProtectorId = '' }
    if ($kind -eq 'twoActive') { Add-Protector $MountPoint 'ExternalKey' $true }
    if ($kind -eq 'oldKey') { Add-Protector $MountPoint 'ExternalKey' $false; $global:Store.Hkcu += $global:Vol[$MountPoint].KeyProtector[-1].KeyProtectorId }
}

$env:SELECTED_PIN = ''
$env:SELECTED_NEW_PCNAME = 'PC1'
$all = @{}
foreach ($sc in @((Get-Content -LiteralPath $ScenarioFile -Raw -Encoding UTF8 | ConvertFrom-Json))) {
    $global:Rows = @(); $global:Vol = @{}; $global:Unlock = @{}; $global:Scope = @{}; $global:VolumeId = @{}
    $global:Store = @{ Hkcu = @(); Hklm = @{}; HkcuError = $false; DenyAll = $false }
    $global:FabriqEvidenceBasePath = Join-Path $EvidenceRoot $sc.Name
    foreach ($d in $sc.Drives) {
        $global:Rows += [PSCustomObject]@{ TargetDrive = $d.Drive; EncryptionMethod = 'XtsAes128'; UsedSpaceOnly = 'TRUE'; SkipHardwareTest = 'TRUE'; AutoUnlock = $d.AutoUnlock; Description = ''; Pin = "$($d.Pin)" }
        if ($d.State -eq 'Absent') { continue }
        $global:Vol[$d.Drive] = @{
            MountPoint = $d.Drive; VolumeType = $(if ($d.Drive -eq 'C:') { 'OperatingSystem' } else { 'Data' })
            VolumeStatus = 'FullyDecrypted'; ProtectionStatus = 'Off'; LockStatus = 'Unlocked'; EncryptionPercentage = 0
            EncryptionMethod = 'None'; AutoUnlockEnabled = $null; AutoUnlockKeyStored = $null; KeyProtector = @()
        }
        if ($d.State -in 'Applied', 'Locked') { $global:Vol[$d.Drive].VolumeStatus = 'FullyEncrypted'; $global:Vol[$d.Drive].ProtectionStatus = 'On'; Add-Protector $d.Drive 'RecoveryPassword' }
        if ($d.State -eq 'Locked') { $global:Vol[$d.Drive].LockStatus = 'Locked'; $global:Vol[$d.Drive].ProtectionStatus = 'Unknown' }
        $global:Scope[$d.Drive] = "$($d.Scope)"
        $global:VolumeId[$d.Drive] = '{' + [guid]::NewGuid().ToString().ToUpper() + '}'
        if ($d.Enabled) { Enable-StubUnlock $d.Drive }
        $global:Unlock[$d.Drive] = "$($d.Unlock)"
    }
    $runs = @()
    for ($i = 0; $i -lt [Math]::Max(1, [int]$sc.Runs); $i++) {
        if ($i -gt 0) { foreach ($k in @($global:Unlock.Keys)) { $global:Unlock[$k] = '' } }
        $global:Log = @(); $global:Calls = @(); $global:Keys = @()
        $r = @(& $ModuleScript)
        $files = @{}
        Get-ChildItem -Path (Join-Path $global:FabriqEvidenceBasePath 'bitlocker\*.txt') -ErrorAction SilentlyContinue | ForEach-Object { $files[$_.Name] = [IO.File]::ReadAllText($_.FullName) }
        $runs += [PSCustomObject]@{ Outputs = $r.Count; Status = $r[-1].Status; Message = $r[-1].Message; Verified = $r[-1].Verified; Calls = @($global:Calls); Keys = @($global:Keys); Log = @($global:Log); Files = $files }
    }
    $all[$sc.Name] = $runs
}
$all | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ResultFile -Encoding UTF8
'@

    function New-Drive { param($Drive, $AutoUnlock = 'TRUE', $State = 'New', $Unlock = '', [switch]$Enabled, $Pin = '', $Scope = '')
        return @{ Drive = $Drive; AutoUnlock = $AutoUnlock; State = $State; Unlock = $Unlock; Enabled = [bool]$Enabled; Pin = $Pin; Scope = $Scope }
    }
    $os = New-Drive 'C:' 'FALSE'
    $scenarios = @(
        @{ Name = 'fail';         Runs = 2; Drives = @($os, (New-Drive 'Q:' -Unlock 'throw')) }
        @{ Name = 'silent';       Runs = 1; Drives = @((New-Drive 'Q:' -Unlock 'silent')) }
        @{ Name = 'throwEnabled'; Runs = 1; Drives = @((New-Drive 'Q:' -Unlock 'throwEnabled')) }
        @{ Name = 'appliedFail';  Runs = 1; Drives = @((New-Drive 'Q:' -State 'Applied' -Unlock 'throw')) }
        @{ Name = 'appliedOn';    Runs = 1; Drives = @((New-Drive 'Q:' -State 'Applied' -Enabled)) }
        @{ Name = 'osRow';        Runs = 2; Drives = @((New-Drive 'C:' 'TRUE')) }
        @{ Name = 'notWanted';    Runs = 2; Drives = @($os, (New-Drive 'Q:' 'FALSE')) }
        @{ Name = 'locked';       Runs = 1; Drives = @($os, (New-Drive 'Q:' -State 'Locked')) }
        @{ Name = 'lockedOnly';   Runs = 1; Drives = @((New-Drive 'Q:' -State 'Locked')) }
        @{ Name = 'lockedNoAuto'; Runs = 1; Drives = @((New-Drive 'Q:' 'FALSE' -State 'Locked')) }
        @{ Name = 'absent';       Runs = 1; Drives = @((New-Drive 'Q:' -State 'Absent')) }
        @{ Name = 'twoDrives';    Runs = 2; Drives = @($os, (New-Drive 'Q:' -Scope 'user'), (New-Drive 'R:')) }
        @{ Name = 'pin';          Runs = 2; Drives = @((New-Drive 'C:' 'FALSE' -Pin '123456')) }
    )
    foreach ($scope in 'machine', 'machineOpen', 'user', 'userStale', 'none', 'hkcuError', 'denyAll', 'hklmError', 'noVolumeId', 'cimError', 'badId', 'twoActive', 'oldKey') {
        $scenarios += @{ Name = "scope_$scope"; Runs = 2; Drives = @((New-Drive 'Q:' -Scope $scope)) }
    }
    $scenarioFile = Join-Path $script:Work 'scenarios.json'
    $resultFile = Join-Path $script:Work 'result.json'
    ConvertTo-Json -InputObject $scenarios -Depth 6 | Set-Content -LiteralPath $scenarioFile -Encoding UTF8
    $module = Join-Path $script:RepoRoot 'modules\standard\bitlocker_config\bitlocker_config.ps1'
    $script:ChildOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness -ModuleScript $module -ScenarioFile $scenarioFile -ResultFile $resultFile -EvidenceRoot (Join-Path $script:Work 'evidence') 2>&1 | Out-String
    if (-not (Test-Path -LiteralPath $resultFile)) { throw "harness wrote no result: $script:ChildOutput" }
    $script:R = Get-Content -LiteralPath $resultFile -Raw -Encoding UTF8 | ConvertFrom-Json
    function Get-Run { param($Name, $Index = 0) return @($script:R.$Name)[$Index] }
}

Describe 'bitlocker_config Auto Unlock' {
    It 'runs without errors in the child process and returns one object' {
        $script:ChildOutput.Trim() | Should -BeNullOrEmpty
        foreach ($p in $script:R.PSObject.Properties) { foreach ($run in @($p.Value)) { $run.Outputs | Should -Be 1 } }
    }
    It 'counts the row as failed when Auto Unlock cannot be set, and keeps the recovery key' {
        $r = Get-Run 'fail'
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'Success: 1, Skip: 0, Fail: 1 .*Q: not set'
        $r.Files.'PC1_Q.txt' | Should -Match 'DUMMY-KEY-Q:'
        ($r.Log -join "`n") | Should -Match 'dummy 0x80310020'
        $r.Calls | Should -Contain 'unlock Q: saved=True'
    }
    It 'sets only Auto Unlock when the failed row is run again' {
        $r = Get-Run 'fail' 1
        $r.Calls | Should -Be @('unlock Q: saved=True')
        $r.Message | Should -Match 'Success: 1, Skip: 1, Fail: 0'
        $r.Files.'PC1_Q.txt' | Should -Match 'DUMMY-KEY-Q:'
    }
    It 'fails when the command returns but the read-back is not true' {
        (Get-Run 'silent').Status | Should -Be 'Error'
        (Get-Run 'silent').Verified | Should -BeFalse
    }
    It 'trusts the read-back when the command throws but Auto Unlock is on' {
        (Get-Run 'throwEnabled').Status | Should -Be 'Success'
        (Get-Run 'throwEnabled').Verified | Should -BeTrue
    }
    It 'fails an applied drive that still cannot be set' {
        (Get-Run 'appliedFail').Status | Should -Be 'Error'
        (Get-Run 'appliedFail').Verified | Should -BeFalse
    }
    It 'does not set it again when it is already on' {
        @((Get-Run 'appliedOn').Calls).Count | Should -Be 0
        (Get-Run 'appliedOn').Status | Should -Be 'Skipped'
        (Get-Run 'appliedOn').Verified | Should -BeTrue
    }
    It 'ignores AutoUnlock on the OS drive with a warning' {
        foreach ($i in 0, 1) {
            $r = Get-Run 'osRow' $i
            ($r.Calls -join ' ') | Should -Not -Match 'unlock'
            ($r.Log -join "`n") | Should -Match 'only applies to data drives'
            $r.Verified | Should -BeTrue
        }
    }
    It 'leaves rows without AutoUnlock as before' {
        (Get-Run 'notWanted').Status | Should -Be 'Success'
        (Get-Run 'notWanted').Verified | Should -BeTrue
        (Get-Run 'notWanted' 1).Status | Should -Be 'Skipped'
        (Get-Run 'notWanted' 1).Verified | Should -BeTrue
    }
    It 'counts a locked AutoUnlock drive as failed and writes no evidence for it' {
        $r = Get-Run 'locked'
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match 'Q: locked'
        $r.Files.PSObject.Properties.Name | Should -Not -Contain 'PC1_Q.txt'
        (Get-Run 'lockedOnly').Status | Should -Be 'Error'
        (Get-Run 'lockedOnly').Verified | Should -BeFalse
    }
    It 'still skips an absent drive and a locked drive without AutoUnlock' {
        (Get-Run 'absent').Status | Should -Be 'Skipped'
        (Get-Run 'lockedNoAuto').Status | Should -Be 'Skipped'
    }
    It 'keeps the PIN path unchanged' {
        (Get-Run 'pin').Status | Should -Be 'Success'
        (Get-Run 'pin').Verified | Should -BeTrue
        (Get-Run 'pin' 1).Status | Should -Be 'Skipped'
    }
}

Describe 'bitlocker_config Auto Unlock key location' {
    It 'passes when the key is saved for the whole PC (<Scope>), also on a re-run' -ForEach @(
        @{ Scope = 'machine' }, @{ Scope = 'machineOpen' }, @{ Scope = 'oldKey' }
    ) {
        $first = Get-Run "scope_$Scope"
        $first.Status | Should -Be 'Success'
        $first.Verified | Should -BeTrue
        $second = Get-Run "scope_$Scope" 1
        $second.Status | Should -Be 'Skipped'
        $second.Verified | Should -BeTrue
        @($second.Calls).Count | Should -Be 0
    }
    It 'keeps Success but fails the verification when the key is for one user (<Scope>), also on a re-run' -ForEach @(
        @{ Scope = 'user' }, @{ Scope = 'userStale' }
    ) {
        $first = Get-Run "scope_$Scope"
        $first.Status | Should -Be 'Success'
        $first.Verified | Should -BeFalse
        $first.Message | Should -Match 'Q: one user only'
        ($first.Log -join "`n") | Should -Match 'need the recovery key'
        $second = Get-Run "scope_$Scope" 1
        $second.Status | Should -Be 'Skipped'
        $second.Verified | Should -BeFalse
        @($second.Calls).Count | Should -Be 0
    }
    It 'fails the verification when the location cannot be confirmed (<Scope>)' -ForEach @(
        @{ Scope = 'none' }, @{ Scope = 'hkcuError' }, @{ Scope = 'denyAll' }, @{ Scope = 'hklmError' }
        @{ Scope = 'noVolumeId' }, @{ Scope = 'cimError' }, @{ Scope = 'badId' }, @{ Scope = 'twoActive' }
    ) {
        foreach ($i in 0, 1) {
            $r = Get-Run "scope_$Scope" $i
            $r.Status | Should -Be @('Success', 'Skipped')[$i]
            $r.Verified | Should -BeFalse
            $r.Message | Should -Match 'Q: key location not confirmed'
        }
    }
    It 'names only the drive with the problem when there are two data drives' {
        foreach ($i in 0, 1) {
            $r = Get-Run 'twoDrives' $i
            $r.Verified | Should -BeFalse
            $r.Message | Should -Match 'Q: one user only'
            $r.Message | Should -Not -Match 'R:'
        }
    }
    It 'never opens the parent key' {
        foreach ($p in $script:R.PSObject.Properties) { foreach ($run in @($p.Value)) { foreach ($k in @($run.Keys)) { $k | Should -Match 'AutoUnlock\\\{[0-9a-fA-F-]{36}\}$' } } }
    }
}

Describe 'Get-RegistryKeyPresence on the real registry (read-only)' {
    BeforeAll {
        $path = Join-Path $script:RepoRoot 'modules\standard\bitlocker_config\bitlocker_config.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-RegistryKeyPresence' }, $true)
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    It 'tells an existing SYSTEM-only key from a missing one' {
        Get-RegistryKeyPresence -Hive LocalMachine -SubKey 'SAM\SAM' | Should -Be 'Denied'
        Get-RegistryKeyPresence -Hive LocalMachine -SubKey "SAM\SAM\$([guid]::NewGuid().ToString('B'))" | Should -Be 'Missing'
    }
    It 'reports a readable key and an unusable name' {
        Get-RegistryKeyPresence -Hive CurrentUser -SubKey 'Software' | Should -Be 'Opened'
        Get-RegistryKeyPresence -Hive LocalMachine -SubKey ('SYSTEM\' + ('a' * 300)) | Should -Be 'Error'
    }
}
