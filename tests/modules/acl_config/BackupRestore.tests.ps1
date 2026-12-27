# ========================================
# Pester v5 tests: acl_config saves every item or nothing, and restores
# only the target folder
# ========================================
# Target   : modules/standard/acl_config (acl_backup.ps1, acl_restore.ps1)
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The real icacls.exe runs on real folders in TestDrive. A copy of the module
# is used, so the backup folder is in TestDrive too. Nothing outside
# TestDrive is changed, except one free drive letter that is mapped to
# TestDrive with subst and removed again. No administrator rights needed.
# The backup and restore privileges are off during the tests: some shells hand
# them over switched on, and then "deny" does not stop this process. Without
# this, a test can pass here and fail on the CI computer.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Source = Join-Path $script:RepoRoot 'modules\standard\acl_config'

    # The real guard and result functions, so that they decide as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'New-ModuleResult', 'New-BatchResult', 'Test-FabriqSafePathComponent') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    # Read without a scope name: inside the module, "script:" is the module script.
    $script:AclTest = @{ Rows = @(); Log = $null; OnConfirm = { } }
    function Add-Log { param($Tag, $Message) $AclTest.Log.Add("[$Tag] $Message") }
    function Show-Info    { param($Message) Add-Log INFO $Message }
    function Show-Success { param($Message) Add-Log SUCCESS $Message }
    function Show-Warning { param($Message) Add-Log WARNING $Message }
    function Show-Error   { param($Message) Add-Log ERROR $Message }
    function Show-Skip    { param($Message) Add-Log SKIP $Message }
    function Show-Separator { }
    function Test-AdminPrivilege { $true }
    function Expand-UserEnvironmentVariables { param($Value) [Environment]::ExpandEnvironmentVariables($Value) }
    function Resolve-ModuleDataPath { param($Path, [switch]$ForWrite) $Path }
    function Confirm-ModuleExecution { param($Message) & $AclTest.OnConfirm }
    function Import-ModuleCsv { param($Path, [switch]$FilterEnabled, $RequiredColumns) ,@($AclTest.Rows) }

    function Invoke-Acl {
        # Rows: "Id,TargetPath"
        param([string]$Script, [string[]]$Rows)
        $AclTest.Rows = @($Rows | ForEach-Object {
            $id, $path = $_ -split ',', 2
            [PSCustomObject]@{ Enabled = '1'; Id = $id; TargetPath = $path; Description = '' }
        })
        $AclTest.Log = New-Object 'System.Collections.Generic.List[string]'
        & (Join-Path $script:Module "acl_$Script.ps1") 6>$null | Select-Object -Last 1
    }

    function Invoke-Tool { param([string]$Exe, [string]$Arguments)
        $out = cmd /c "$Exe $Arguments 2>&1"
        if ($LASTEXITCODE -ne 0) { throw "$Exe $Arguments : $out" }
    }
    function Get-Sddl { param([string]$Path)
        ([System.IO.FileInfo]$Path).GetAccessControl('Access').GetSecurityDescriptorSddlForm('Access') -replace '^D:(P?)[A-Z]*\(', 'D:$1('
    }
    function Get-Snapshot {
        $all = @($script:T) + @(Get-ChildItem -LiteralPath $script:T -Recurse -Force | ForEach-Object { $_.FullName })
        @($all | Sort-Object | ForEach-Object { "$_ $(Get-Sddl $_)" }) -join "`n"
    }
    function Get-BackupHash { param([string]$Name)
        @(Get-ChildItem -LiteralPath (Join-Path $script:Module "backup\$Name") -Recurse -File | Sort-Object FullName |
            ForEach-Object { "$($_.FullName) $((Get-FileHash -LiteralPath $_.FullName).Hash)" }) -join "`n"
    }
    function Get-SavedNames { param([string]$Name)
        @([System.IO.File]::ReadAllLines((Join-Path $script:Module "backup\$Name\_full_acl.txt"), [System.Text.Encoding]::Unicode) |
            Where-Object { $_ -notmatch ':' })
    }
    function Get-Leftovers {
        @(Get-ChildItem -LiteralPath (Join-Path $script:Module 'backup') -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '.*' }).Count +
        @(Get-ChildItem -LiteralPath ([System.IO.Path]::GetTempPath()) -Directory -Filter 'fabriq_acl_*').Count
    }

    if (-not ('FabriqTests.AclAccess' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
namespace FabriqTests {
    public static class AclAccess {
        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        struct Tp { public int Count; public long Luid; public int Attr; }
        [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
        [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);
        [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr p, int access, out IntPtr t);
        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool LookupPrivilegeValue(string s, string n, out long luid);
        [DllImport("advapi32.dll", SetLastError = true)] static extern bool AdjustTokenPrivileges(IntPtr t, bool all, ref Tp n, int len, out Tp old, out int ret);
        // Returns true when the privilege was on before.
        public static bool SetPrivilege(string name, bool on) {
            IntPtr t;
            if (!OpenProcessToken(GetCurrentProcess(), 0x28, out t)) throw new Win32Exception();
            try {
                Tp n = new Tp(); Tp old; int ret; n.Count = 1; n.Attr = on ? 2 : 0;
                if (!LookupPrivilegeValue(null, name, out n.Luid)) throw new Win32Exception();
                if (!AdjustTokenPrivileges(t, false, ref n, Marshal.SizeOf(typeof(Tp)), out old, out ret)) throw new Win32Exception();
                return old.Count == 1 && (old.Attr & 2) != 0;
            } finally { CloseHandle(t); }
        }
        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool SetFileSecurity(string path, int info, byte[] sd);
        // Needs only the right to write the ACL. The .NET method also reads it.
        public static void WriteDacl(string path, byte[] sd) {
            if (!SetFileSecurity(path, 4, sd)) throw new Win32Exception();
        }
    }
}
'@
    }
    $script:HadPrivilege = @{}
    foreach ($name in 'SeBackupPrivilege', 'SeRestorePrivilege') {
        $script:HadPrivilege[$name] = [FabriqTests.AclAccess]::SetPrivilege($name, $false)
    }

    # Everyone=S-1-1-0, Users=S-1-5-32-545, Guests=S-1-5-32-546, OWNER RIGHTS=S-1-3-4
    $script:Me = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $script:Case = 0
}

AfterAll {
    foreach ($name in @($script:HadPrivilege.Keys)) {
        if ($script:HadPrivilege[$name]) { [void][FabriqTests.AclAccess]::SetPrivilege($name, $true) }
    }
}

Describe 'acl_config' {

    BeforeEach {
        $script:Case++
        $script:Module = Join-Path $script:Work "m$($script:Case)"
        Copy-Item -LiteralPath $script:Source -Destination $script:Module -Recurse
        if (Test-Path -LiteralPath "$($script:Module)\backup") { throw 'the module folder already has a backup' }
        $AclTest.OnConfirm = { }

        $script:Base = Join-Path $script:Work "t$($script:Case)"
        $script:T = Join-Path $script:Base 'Shared'
        $script:Jp = -join [char[]](0x7D4C, 0x7406)
        foreach ($folder in 'plain\inner', 'closed\deep', 'br[1]', $script:Jp) {
            New-Item -ItemType Directory -Path "$($script:T)\$folder" -Force | Out-Null
        }
        foreach ($file in 'top.txt', 'plain\a.txt', 'plain\inner\b.txt', 'closed\c.txt', 'closed\deep\d.txt', 'br[1]\e.txt', "$($script:Jp)\f.txt") {
            [System.IO.File]::WriteAllText("$($script:T)\$file", 'x')
        }
        $me = "*$($script:Me)"
        Invoke-Tool icacls "`"$($script:T)`" /inheritance:r /grant $($me):(OI)(CI)F *S-1-5-32-545:(OI)(CI)RX /Q"
        Invoke-Tool icacls "`"$($script:T)\closed`" /inheritance:r /grant $($me):(OI)(CI)F *S-1-5-32-546:(OI)(CI)M /Q"
        Invoke-Tool icacls "`"$($script:T)\closed\deep`" /inheritance:r /grant $($me):(OI)(CI)F *S-1-5-32-545:(OI)(CI)M /Q"
        Invoke-Tool icacls "`"$($script:T)\closed\deep\d.txt`" /deny *S-1-5-32-546:(W) /Q"
        Invoke-Tool icacls "`"$($script:T)\plain\inner\b.txt`" /inheritance:r /grant $($me):F *S-1-5-32-546:R /Q"
        Invoke-Tool icacls "`"$($script:T)\br[1]`" /grant *S-1-5-32-546:(OI)(CI)M /Q"
    }

    AfterEach {
        # Give the rights back, so that TestDrive can be deleted.
        # icacls cannot reset what it cannot read, so write a new ACL first.
        foreach ($path in "$($script:T)\new", "$($script:T)\plain\a.txt") {
            if (-not (Test-Path -LiteralPath $path)) { continue }
            $acl = New-Object System.Security.AccessControl.FileSecurity
            $acl.SetSecurityDescriptorSddlForm("D:(A;;FA;;;$($script:Me))", 'Access')
            [FabriqTests.AclAccess]::WriteDacl($path, $acl.GetSecurityDescriptorBinaryForm())
        }
        cmd /c "icacls `"$($script:Base)`" /reset /T /C /Q >nul 2>&1"
        Get-Leftovers | Should -Be 0
    }

    It 'restores every item after all permissions were reset' {
        $before = Get-Snapshot
        (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Success'
        @(Import-Csv -LiteralPath "$($script:Module)\backup\1_Shared\_manifest.csv").Count | Should -Be 2
        Invoke-Tool icacls "`"$($script:T)`" /reset /T /C /Q"
        Get-Snapshot | Should -Not -Be $before

        $r = Invoke-Acl restore "1,$($script:T)"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        Get-Snapshot | Should -Be $before
        (Invoke-Acl restore "1,$($script:T)").Verified | Should -BeTrue
        Get-Snapshot | Should -Be $before
    }

    It 'restores a folder whose contents could not be listed any more' {
        $before = Get-Snapshot
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        Invoke-Tool icacls "`"$($script:T)\closed\deep\d.txt`" /reset /Q"
        Invoke-Tool icacls "`"$($script:T)\closed`" /deny *S-1-1-0:(RD) /Q"
        { [System.IO.Directory]::GetFiles("$($script:T)\closed") } | Should -Throw

        $r = Invoke-Acl restore "1,$($script:T)"
        $r.Verified | Should -BeTrue
        Get-Snapshot | Should -Be $before
    }

    It 'keeps the earlier backup when <What>' -ForEach @(
        @{ What = 'the ACL of one file cannot be read'; Item = 'plain\a.txt'; Change = '/inheritance:r /grant *S-1-3-4:(WDAC)' }
        @{ What = 'one folder cannot be listed'; Item = 'closed\deep'; Change = '/deny *S-1-1-0:(RD)' }
    ) {
        (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Success'
        $before = Get-BackupHash '1_Shared'
        Invoke-Tool icacls "`"$($script:T)\$Item`" $Change /Q"

        $r = Invoke-Acl backup "1,$($script:T)"
        $r.Status | Should -Be 'Error'
        ($AclTest.Log -join "`n") | Should -Match 'Could not read 1 item'
        Get-BackupHash '1_Shared' | Should -Be $before
    }

    It 'fails when an item cannot be checked after the restore' {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        New-Item -ItemType Directory "$($script:T)\new" | Out-Null
        Invoke-Tool icacls "`"$($script:T)\new`" /inheritance:r /grant *S-1-3-4:(WDAC) /Q"

        $r = Invoke-Acl restore "1,$($script:T)"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
    }

    It 'fails when a permission is still different after the restore' {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        # The backup says one thing in the full file and another in the
        # individual file, so the full comparison has to notice.
        $file = @(Get-ChildItem -LiteralPath "$($script:Module)\backup\1_Shared\individual" -File)[0].FullName
        $lines = [System.IO.File]::ReadAllLines($file, [System.Text.Encoding]::Unicode)
        $lines[1] = $lines[1] + '(A;OICI;FR;;;WD)'
        [System.IO.File]::WriteAllLines($file, $lines, (New-Object System.Text.UnicodeEncoding $false, $false))

        $r = Invoke-Acl restore "1,$($script:T)"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        ($AclTest.Log -join "`n") | Should -Match 'Not restored'
    }

    It 'reports items that were deleted since the backup, and restores the rest' {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        $keep = Get-Sddl "$($script:T)\top.txt"
        Remove-Item -LiteralPath "$($script:T)\closed\deep" -Recurse -Force
        [System.IO.File]::WriteAllText("$($script:T)\plain\new.txt", 'x')
        $new = Get-Sddl "$($script:T)\plain\new.txt"
        Invoke-Tool icacls "`"$($script:T)\top.txt`" /grant *S-1-1-0:F /Q"

        $r = Invoke-Acl restore "1,$($script:T)"
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Match '2 items in the backup are no longer in the folder'
        Get-Sddl "$($script:T)\top.txt" | Should -Be $keep
        Get-Sddl "$($script:T)\plain\new.txt" | Should -Be $new
        ($AclTest.Log -join "`n") | Should -Match 'Not in the backup, left alone: 1'
    }

    It 'leaves a linked folder outside the target alone, also with an old backup' {
        $outside = Join-Path $script:Base 'Outside'
        New-Item -ItemType Directory "$outside\sub" -Force | Out-Null
        [System.IO.File]::WriteAllText("$outside\sub\o.txt", 'x')
        Invoke-Tool cmd "/c mklink /J `"$($script:T)\link`" `"$outside`""
        try {
            (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Success'
            Get-SavedNames '1_Shared' | Where-Object { $_ -like '*link*' } | Should -BeNullOrEmpty

            # What 1.1.0 saved: icacls as it is, with everything behind the link.
            $file = "$($script:Module)\backup\1_Shared\_full_acl.txt"
            Invoke-Tool icacls "`"$($script:T)`" /save `"$file`" /T /C /Q"
            Get-SavedNames '1_Shared' | Should -Contain 'Shared\link\sub\o.txt'

            Invoke-Tool icacls "`"$outside\sub`" /grant *S-1-1-0:(OI)(CI)F /Q"
            $before = @("$outside", "$outside\sub", "$outside\sub\o.txt" | ForEach-Object { Get-Sddl $_ }) -join ' '
            $r = Invoke-Acl restore "1,$($script:T)"
            $r.Verified | Should -BeTrue
            @("$outside", "$outside\sub", "$outside\sub\o.txt" | ForEach-Object { Get-Sddl $_ }) -join ' ' | Should -Be $before
        }
        finally { [System.IO.Directory]::Delete("$($script:T)\link") }
    }

    It 'handles <What>' -ForEach @(
        @{ What = 'a backslash at the end'; Suffix = '\'; Name = '1_Shared' }
        @{ What = 'brackets in the path'; Suffix = '\br[1]'; Name = '1_br[1]' }
        @{ What = 'a Japanese name'; Suffix = '\JP'; Name = '1_JP' }
    ) {
        $path = $script:T + $Suffix.Replace('JP', $script:Jp)
        $before = Get-Sddl $path.TrimEnd('\')
        (Invoke-Acl backup "1,$path").Status | Should -Be 'Success'
        Test-Path -LiteralPath "$($script:Module)\backup\$($Name.Replace('JP', $script:Jp))\_full_acl.txt" | Should -BeTrue
        Invoke-Tool icacls "`"$($path.TrimEnd('\'))`" /grant *S-1-1-0:F /Q"
        (Invoke-Acl restore "1,$path").Verified | Should -BeTrue
        Get-Sddl $path.TrimEnd('\') | Should -Be $before
    }

    It 'handles a drive, and a folder directly below a drive' {
        $used = @([System.IO.DriveInfo]::GetDrives() | ForEach-Object { $_.Name[0] }) + @(Get-PSDrive -PSProvider FileSystem | ForEach-Object { $_.Name[0] })
        $letter = @([char[]](80..90) | Where-Object { $used -notcontains $_ })[0]
        if (-not $letter) { throw 'no free drive letter' }
        Invoke-Tool subst "$($letter): `"$($script:Base)`""
        try {
            foreach ($path in "$($letter):\", "$($letter):\Shared") {
                (Invoke-Acl backup "1,$path").Status | Should -Be 'Success' -Because $path
                $before = Get-Snapshot
                Invoke-Tool icacls "`"$($script:T)\top.txt`" /grant *S-1-1-0:F /Q"
                (Invoke-Acl restore "1,$path").Verified | Should -BeTrue -Because $path
                Get-Snapshot | Should -Be $before -Because $path
            }
            Test-Path -LiteralPath "$($script:Module)\backup\1_$($letter)__" | Should -BeTrue
        }
        finally { Invoke-Tool subst "$($letter): /d" }
    }

    It 'leaves out the system folders at the top of a drive only' {
        . "$($script:Module)\lib\AclFile.ps1"
        New-Item -ItemType Directory "$($script:T)\System Volume Information\x", "$($script:T)\plain\System Volume Information" -Force | Out-Null
        $target = Get-AclTarget -Path $script:T
        (Get-AclTree -Target $target).Items.Keys | Should -Contain 'System Volume Information\x'
        $target.IsRoot = $true
        $keys = (Get-AclTree -Target $target).Items.Keys
        $keys | Should -Not -Contain 'System Volume Information'
        $keys | Should -Contain 'plain\System Volume Information'
    }

    It 'stops a row with <What> and still does the other row' -ForEach @(
        @{ What = 'an unsafe Id'; Id = '..\x'; Suffix = ''; Text = 'Invalid Id' }
        @{ What = 'a relative path'; Id = '2'; Suffix = $null; Text = 'Not a full path' }
        @{ What = 'a file'; Id = '2'; Suffix = '\top.txt'; Text = 'Not a folder' }
    ) {
        $path = if ($null -eq $Suffix) { 'Shared' } else { $script:T + $Suffix }
        $r = Invoke-Acl backup "$Id,$path", "1,$($script:T)\plain"
        $r.Status | Should -Be 'Partial'
        ($AclTest.Log -join "`n") | Should -Match $Text
        @(Get-ChildItem -LiteralPath "$($script:Module)\backup" -Force).Name | Should -Be '1_plain'
    }

    It 'stops both rows that would use the same backup folder' {
        New-Item -ItemType Directory "$($script:Base)\other\Shared" -Force | Out-Null
        $r = Invoke-Acl backup "1,$($script:T)", "1,$($script:Base)\other\shared"
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Fail: 2'
        Test-Path -LiteralPath "$($script:Module)\backup\1_Shared" | Should -BeFalse
        New-Item -ItemType Directory "$($script:Module)\backup" -Force | Out-Null
    }

    It 'fails a restore without a backup, and skips a target that is not there' {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        $r = Invoke-Acl restore "2,$($script:T)"
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r = Invoke-Acl restore "1,$($script:Base)\none\Shared"
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeNullOrEmpty
    }

    It 'puts the earlier backup back when the replacement was cut off, before <Next>' -ForEach @(
        @{ Next = 'a restore' }, @{ Next = 'a backup that fails' }
    ) {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        $before = Get-BackupHash '1_Shared'
        New-Item -ItemType Directory "$($script:Module)\backup\.previous" | Out-Null
        [System.IO.Directory]::Move("$($script:Module)\backup\1_Shared", "$($script:Module)\backup\.previous\1_Shared")
        if ($Next -eq 'a restore') {
            (Invoke-Acl restore "1,$($script:T)").Verified | Should -BeTrue
            [System.IO.Directory]::Delete("$($script:Module)\backup\.previous")
        }
        else {
            Invoke-Tool icacls "`"$($script:T)\plain\a.txt`" /inheritance:r /grant *S-1-3-4:(WDAC) /Q"
            (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Error'
        }
        Get-BackupHash '1_Shared' | Should -Be $before
    }

    It 'keeps the earlier backup when it cannot be replaced' {
        Invoke-Acl backup "1,$($script:T)" | Out-Null
        $before = Get-BackupHash '1_Shared'
        $lock = [System.IO.File]::Open("$($script:Module)\backup\1_Shared\_full_acl.txt", 'Open', 'Read', 'Read')
        try { (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Error' }
        finally { $lock.Close() }
        Get-BackupHash '1_Shared' | Should -Be $before
    }

    It 'changes nothing when the operator says no' {
        $AclTest.OnConfirm = { New-ModuleResult -Status 'Cancelled' -Message 'x' }
        (Invoke-Acl backup "1,$($script:T)").Status | Should -Be 'Cancelled'
        Test-Path -LiteralPath "$($script:Module)\backup" | Should -BeFalse
        New-Item -ItemType Directory "$($script:Module)\backup" | Out-Null
    }

    It 'compares <What>' -ForEach @(
        # What a restore made of a folder on the CI computer: no "AI" before,
        # and the same three ACEs once more, as inherited ones, after.
        @{ What = 'inherited copies of direct ACEs as equal'; Same = $true
           A = 'D:(A;OICI;FA;;;SY)(A;OICI;FA;;;BA)(A;OICI;FA;;;LA)'
           B = 'D:AI(A;OICI;FA;;;SY)(A;OICI;FA;;;BA)(A;OICI;FA;;;LA)(A;OICIID;FA;;;SY)(A;OICIID;FA;;;BA)(A;OICIID;FA;;;LA)' }
        @{ What = 'copies on a file as equal'; Same = $true; A = 'D:(A;;FA;;;SY)'; B = 'D:AI(A;;FA;;;SY)(A;ID;FA;;;SY)' }
        @{ What = 'an inherited ACE for somebody else as different'; Same = $false; A = 'D:(A;OICI;FA;;;SY)'; B = 'D:AI(A;OICI;FA;;;SY)(A;OICIID;FA;;;BU)' }
        @{ What = 'other rights as different'; Same = $false; A = 'D:(A;OICI;FR;;;BU)'; B = 'D:AI(A;OICI;FR;;;BU)(A;OICIID;FA;;;BU)' }
        @{ What = 'another reach as different'; Same = $false; A = 'D:(A;;FA;;;BU)'; B = 'D:AI(A;;FA;;;BU)(A;OICIID;FA;;;BU)' }
        @{ What = 'deny and allow as different'; Same = $false; A = 'D:(D;;FA;;;BU)'; B = 'D:AI(D;;FA;;;BU)(A;ID;FA;;;BU)' }
        @{ What = 'an ACE that is only inherited now as different'; Same = $false; A = 'D:(A;;FA;;;SY)(A;;FA;;;BU)'; B = 'D:AI(A;;FA;;;SY)(A;ID;FA;;;BU)' }
        @{ What = 'an inherited ACE before the direct one as different'; Same = $false; A = 'D:(A;ID;FA;;;BU)(D;;FA;;;WD)(A;;FA;;;BU)'; B = 'D:(D;;FA;;;WD)(A;;FA;;;BU)' }
        @{ What = 'a protected ACL as different'; Same = $false; A = 'D:P(A;;FA;;;SY)'; B = 'D:AI(A;;FA;;;SY)' }
        @{ What = 'a second direct ACE as different'; Same = $false; A = 'D:(A;;FA;;;SY)'; B = 'D:(A;;FA;;;SY)(A;;FA;;;SY)' }
        @{ What = 'ACEs with a condition as they are'; Same = $true
           A = 'D:(XA;;FX;;;WD;(@User.Title=="PM" && (Member_of {BA})))(A;ID;FA;;;SY)'
           B = 'D:AI(XA;;FX;;;WD;(@User.Title=="PM" && (Member_of {BA})))(A;ID;FA;;;SY)' }
        @{ What = 'other conditions as different'; Same = $false; A = 'D:(XA;;FX;;;WD;(@User.Title=="PM"))'; B = 'D:(XA;;FX;;;WD;(@User.Title=="VP"))' }
    ) {
        . "$($script:Module)\lib\AclFile.ps1"
        ((Get-ComparableSddl $A) -ceq (Get-ComparableSddl $B)) | Should -Be $Same
    }

    It 'reads the exit code however early icacls ends' {
        # Start-Process gives no exit code when it hands the process over late.
        # It happens by chance on a slow computer.
        function Start-Process {
            $p = Microsoft.PowerShell.Management\Start-Process @args
            Start-Sleep -Milliseconds 500
            $p
        }
        (Invoke-Acl backup "1,$($script:T)\plain").Status | Should -Be 'Success'
        (Invoke-Acl restore "1,$($script:T)\plain").Verified | Should -BeTrue
    }

    It 'refuses to delete anything but one folder below the base' {
        . "$($script:Module)\lib\AclFile.ps1"
        foreach ($name in '', ' ', '..', '.', 'a\b') {
            { Remove-AclWorkFolder -Base $script:Base -Name $name } | Should -Throw
        }
        { Remove-AclWorkFolder -Base '' -Name 'Shared' } | Should -Throw
        Test-Path -LiteralPath $script:T | Should -BeTrue
    }
}
