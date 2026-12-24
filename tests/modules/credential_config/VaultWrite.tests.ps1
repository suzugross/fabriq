# ========================================
# Pester v5 tests: credentials must really be in the vault, unchanged
# ========================================
# Target   : modules/standard/credential_config/credential_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The module script runs in a child powershell.exe with kernel stubs and
# writes to the REAL Credential Manager of the current user. A stand-in is
# not enough here: cmdkey.exe once received every argument unchanged, stored
# nothing and returned 0. All targets carry a random name, are read back with
# code of this file, and are deleted at the end.
# ========================================

BeforeDiscovery {
    $script:Cases = @(
        @{ Index = 0; Name = 'quote in the middle';           Password = 'pa"ss' }
        @{ Index = 1; Name = 'quote at the end';              Password = 'end"' }
        @{ Index = 2; Name = 'two quotes';                    Password = '"two"' }
        @{ Index = 3; Name = 'quote and space';               Password = 'pa"s s' }
        @{ Index = 4; Name = 'backslash before quote';        Password = 'a\"b' }
        @{ Index = 5; Name = 'trailing backslash';            Password = 'end\' }
        @{ Index = 6; Name = 'space and trailing backslash';  Password = 'sp ace\' }
        @{ Index = 7; Name = 'symbols';                       Password = '&%^!$''<>|,;`(){}' }
        @{ Index = 8; Name = 'non-ASCII';                     Password = [string][char]0x65E5 + [char]0x672C }
        @{ Index = 9; Name = 'plain';                         Password = 'Plain123' }
    )
}

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Prefix = 'fabriq-test-' + [guid]::NewGuid().ToString('N')
    $script:Written = New-Object System.Collections.ArrayList

    Add-Type -Namespace FabriqTest -Name VaultReader -MemberDefinition @'
[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
public struct CREDENTIAL {
    public int Flags; public int Type; public string TargetName; public string Comment;
    public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
    public int CredentialBlobSize; public IntPtr CredentialBlob; public int Persist;
    public int AttributeCount; public IntPtr Attributes; public string TargetAlias; public string UserName;
}
[DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern bool CredReadW(string target, int type, int flags, out IntPtr credential);
[DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern bool CredDeleteW(string target, int type, int flags);
[DllImport("advapi32.dll")]
public static extern void CredFree(IntPtr credential);
'@

    function Get-VaultEntry {
        param([string]$Target, [int]$Type)
        $pointer = [IntPtr]::Zero
        if (-not [FabriqTest.VaultReader]::CredReadW($Target, $Type, 0, [ref]$pointer)) { return $null }
        try {
            $c = [System.Runtime.InteropServices.Marshal]::PtrToStructure($pointer, [type][FabriqTest.VaultReader+CREDENTIAL])
            $password = if ($c.CredentialBlobSize -gt 0) {
                [System.Runtime.InteropServices.Marshal]::PtrToStringUni($c.CredentialBlob, $c.CredentialBlobSize / 2) }
            return [PSCustomObject]@{ User = $c.UserName; Password = $password; Persist = $c.Persist }
        }
        finally { [FabriqTest.VaultReader]::CredFree($pointer) }
    }

    function New-Row {
        param([string]$CredType, [string]$Target, [string]$User, [string]$Password)
        $null = $script:Written.Add($Target)
        [PSCustomObject]@{ Enabled = '1'; CredType = $CredType; TargetName = $Target; UserName = $User; Password = $Password; Description = "row $Target" }
    }

    function Invoke-CredentialModule {
        param([string]$Name, [object[]]$Rows, [string]$Prelude)
        $csv = Join-Path $script:Work "$Name.csv"
        $Rows | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
        $more = if ($Prelude) { @('-Prelude', $Prelude) } else { @() }
        return (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1" `
            -ModuleScript (Join-Path $script:RepoRoot 'modules\standard\credential_config\credential_config.ps1') -Csv $csv @more 2>&1 | Out-String)
    }

    # Same list as in BeforeDiscovery, whose variables do not exist at run time
    $script:Passwords = @(
        'pa"ss', 'end"', '"two"', 'pa"s s', 'a\"b', 'end\', 'sp ace\',
        '&%^!$''<>|,;`(){}', ([string][char]0x65E5 + [char]0x672C), 'Plain123')

    $rows = @(for ($i = 0; $i -lt $script:Passwords.Count; $i++) {
        New-Row -CredType 'Generic' -Target "$script:Prefix-$i" -User 'DOM\svc' -Password $script:Passwords[$i] })
    $rows += New-Row -CredType 'Domain' -Target "$script:Prefix-dom" -User 'DOM\svc' -Password 'pa"ss'
    $rows += New-Row -CredType 'RDP' -Target "$script:Prefix-rdp" -User 'DOM\svc' -Password 'pa"ss'
    $rows += New-Row -CredType 'Generic' -Target "$script:Prefix-twice" -User 'first' -Password 'FirstValue1'
    $rows += New-Row -CredType 'Generic' -Target "$script:Prefix-twice" -User 'second' -Password 'SecondValue2'
    $script:Output = Invoke-CredentialModule -Name 'real' -Rows $rows

    # A Domain entry refuses this user name, the row after it must still run
    $script:RefusedOutput = Invoke-CredentialModule -Name 'refused' -Rows @(
        (New-Row -CredType 'Domain' -Target "$script:Prefix-refused" -User '.\svc' -Password 'Refused"1')
        (New-Row -CredType 'Generic' -Target "$script:Prefix-after" -User 'svc' -Password 'AfterValue1'))
}

AfterAll {
    foreach ($target in $script:Written) {
        # Only names that this run made up
        if (-not $script:Prefix -or -not $target.StartsWith($script:Prefix)) { continue }
        foreach ($name in $target, "TERMSRV/$target") {
            foreach ($type in 1, 2) { $null = [FabriqTest.VaultReader]::CredDeleteW($name, $type, 0) }
        }
    }
}

Describe 'credential_config: entries in the vault' {

    It 'holds the unchanged password: <Name>' -ForEach $script:Cases {
        $entry = Get-VaultEntry -Target "$script:Prefix-$Index" -Type 1
        $entry | Should -Not -BeNullOrEmpty
        [string]::Equals($entry.Password, $Password, [System.StringComparison]::Ordinal) | Should -BeTrue
        $entry.User | Should -BeExactly 'DOM\svc'
        $entry.Persist | Should -Be 3
    }

    It 'stores a Domain row as a domain password' {
        $entry = Get-VaultEntry -Target "$script:Prefix-dom" -Type 2
        $entry.User | Should -BeExactly 'DOM\svc'
        $entry.Persist | Should -Be 3
        Get-VaultEntry -Target "$script:Prefix-dom" -Type 1 | Should -BeNullOrEmpty
    }

    It 'stores an RDP row under TERMSRV/' {
        (Get-VaultEntry -Target "TERMSRV/$script:Prefix-rdp" -Type 1).Password | Should -BeExactly 'pa"ss'
    }

    It 'overwrites an existing entry' {
        $entry = Get-VaultEntry -Target "$script:Prefix-twice" -Type 1
        $entry.User | Should -BeExactly 'second'
        $entry.Password | Should -BeExactly 'SecondValue2'
    }

    It 'counts every row as a success and shows no password' {
        $script:Output | Should -Match 'RESULT Success=14 Skip=0 Fail=0'
        foreach ($p in $script:Passwords + 'FirstValue1' + 'SecondValue2') { $script:Output.Contains($p) | Should -BeFalse }
    }
}

Describe 'credential_config: a row that is not registered' {

    It 'is a failure with the Win32 error, and the next row still runs' {
        $script:RefusedOutput | Should -Match 'RESULT Success=1 Skip=0 Fail=1'
        $script:RefusedOutput | Should -Match 'Not registered: .*write failed, error 2202'
        $script:RefusedOutput.Contains('Refused"1') | Should -BeFalse
        Get-VaultEntry -Target "$script:Prefix-refused" -Type 2 | Should -BeNullOrEmpty
        (Get-VaultEntry -Target "$script:Prefix-after" -Type 1).Password | Should -BeExactly 'AfterValue1'
    }

    It 'is a failure when the write reports success but <Name>' -ForEach @(
        @{ Name = 'the entry is missing';          Code = 1168; User = 'svc';   Stored = 'Secret"1'; Expected = 'not in the vault after the write, error 1168' }
        @{ Name = 'another user name is stored';   Code = 0;    User = 'other'; Stored = 'Secret"1'; Expected = 'the vault holds another user name' }
        @{ Name = 'another password is stored';    Code = 0;    User = 'svc';   Stored = 'Secret';   Expected = 'the vault holds another password' }
    ) {
        # Stand-in for the module's API type; nothing is written
        $prelude = Join-Path $script:Work 'prelude.ps1'
        Set-Content -LiteralPath $prelude -Encoding Ascii -Value @"
Add-Type -TypeDefinition 'namespace FabriqCredential { public static class Vault {
    public static int Write(string target, int type, string user, string password) { return 0; }
    public static int Read(string target, int type, out string user, out string password) {
        user = "$User"; password = "$($Stored.Replace('"', '\"'))"; return $Code; } } }'
"@
        $output = Invoke-CredentialModule -Name 'fake' -Prelude $prelude -Rows @(
            New-Row -CredType 'Generic' -Target "$script:Prefix-fake" -User 'svc' -Password 'Secret"1')
        $output | Should -Match 'RESULT Success=0 Skip=0 Fail=1'
        $output | Should -Match ([regex]::Escape($Expected))
        $output.Contains('Secret') | Should -BeFalse
        Get-VaultEntry -Target "$script:Prefix-fake" -Type 1 | Should -BeNullOrEmpty
    }
}
