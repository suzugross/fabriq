# ========================================
# Pester v5 tests: reg_template checks what was really saved and restored
# ========================================
# Target   : modules/extended/reg_template
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: the real reg.exe is used, but only on keys below
# HKCU\Software\FabriqTests\reg_<pid>, and with a copy of the module.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work     = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Base     = "Software\FabriqTests\reg_$PID"
    $script:Key      = "HKEY_CURRENT_USER\$($script:Base)"
    $script:Sid      = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value

    # The real result functions, so that Status is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    # Copy of the module (a folder name with a space and brackets)
    $script:Module = Join-Path $script:Work 'reg [t]'
    $script:Backup = Join-Path $script:Module 'backup'
    Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\extended\reg_template') -Destination $script:Module -Recurse
    [void][System.IO.Directory]::CreateDirectory($script:Backup)

    function Set-TestKey {
        param([string]$Sub, [hashtable]$Values = @{})
        $k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey("$($script:Base)\$Sub")
        foreach ($n in $Values.Keys) { $k.SetValue($n, $Values[$n]) }
        $k.Close()
    }
    function Get-TestValue {
        param([string]$Sub, [string]$Name)
        $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$($script:Base)\$Sub")
        if ($null -eq $k) { return $null }
        try { return $k.GetValue($Name) } finally { $k.Close() }
    }
    function Remove-TestKey { param([string]$Sub) [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree("$($script:Base)\$Sub", $false) }
    # Nobody may read the key / everybody may
    function Set-KeyLock {
        param([string]$Sub, [bool]$Locked)
        $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$($script:Base)\$Sub",
            [Microsoft.Win32.RegistryKeyPermissionCheck]::ReadWriteSubTree, [System.Security.AccessControl.RegistryRights]::ChangePermissions)
        $acl = New-Object System.Security.AccessControl.RegistrySecurity
        $acl.SetAccessRuleProtection($Locked, $false)
        $rights = if ($Locked) { 'ChangePermissions' } else { 'FullControl' }
        $everyone = New-Object System.Security.Principal.SecurityIdentifier 'S-1-1-0'
        $acl.AddAccessRule((New-Object System.Security.AccessControl.RegistryAccessRule ($everyone, $rights, 'Allow')))
        $k.SetAccessControl($acl)
        $k.Close()
    }

    function Invoke-Reg {
        param([ValidateSet('backup', 'import')][string]$Action, [string[]]$Paths,
              $Hkcu = @{ PsDrivePath = 'HKCU:'; RegExePath = 'HKEY_CURRENT_USER'; Label = 'Current User'; Redirected = $false; SID = $null })
        # The stand-ins run inside the module script, where $script: is another scope.
        $testLog = New-Object System.Collections.Generic.List[string]
        $script:Log = $testLog
        function Show-Info    { param($Message) $testLog.Add("[INFO] $Message") }
        function Show-Success { param($Message) $testLog.Add("[SUCCESS] $Message") }
        function Show-Warning { param($Message) $testLog.Add("[WARNING] $Message") }
        function Show-Error   { param($Message) $testLog.Add("[ERROR] $Message") }
        function Show-Skip    { param($Message) $testLog.Add("[SKIP] $Message") }
        function Show-Separator { }
        function Write-Host { param($Object, $ForegroundColor) $testLog.Add("$Object") }
        function Confirm-ModuleExecution { param($Message) return $null }
        function Resolve-ModuleDataPath { param($Path, [switch]$ForWrite) return $Path }
        function Resolve-HkcuRoot { return $Hkcu }
        function Import-ModuleCsv {
            param($Path, [switch]$FilterEnabled, $RequiredColumns)
            return , @($Paths | ForEach-Object { [PSCustomObject]@{ Enabled = '1'; RegistryPath = $_; Description = ''; Segment = '' } })
        }
        $out = @(& (Join-Path $script:Module "reg_$Action.ps1"))
        return $out[-1]
    }
    function Get-RegFile { @([System.IO.Directory]::GetFiles($script:Backup, '*.reg') | Sort-Object) }
    function Edit-RegFile {
        param([scriptblock]$Edit, [switch]$KeepHash)
        $file = @(Get-RegFile)[-1]
        $text = [System.IO.File]::ReadAllText($file)
        [System.IO.File]::WriteAllText($file, (& $Edit $text), [System.Text.Encoding]::Unicode)
        if (-not $KeepHash -and [System.IO.File]::Exists("$file.sha256")) { [System.IO.File]::Delete("$file.sha256") }
    }
}

AfterAll {
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree("Software\FabriqTests\reg_$PID", $false)
    # The parent key too, unless something else is in it (DeleteSubKey refuses then)
    try { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKey('Software\FabriqTests', $false) } catch { }
}

Describe 'reg_template' {

    BeforeEach {
        foreach ($f in [System.IO.Directory]::GetFiles($script:Backup)) { [System.IO.File]::Delete($f) }
        Remove-TestKey ''
        Set-TestKey 'A' @{ a1 = 'one'; a2 = 'two'; bin = [byte[]](1..100) }
        Set-TestKey 'A\Sub' @{ s = 'sub' }
    }

    Context 'Backup' {
        It 'saves a key, and the import brings it back' {
            Set-TestKey 'A' @{ break = ("q\`"`n" + ('z' * 80)); multi = [string[]]('x', 'y'); num = 5; quote = 'C:\dir\ "q" \'; lines = "[HKEY_LOCAL_MACHINE\X]`r`nsecond"; '' = 'default' }
            $r = Invoke-Reg backup "$($script:Key)\A"
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            Remove-TestKey 'A'
            $r = Invoke-Reg import "$($script:Key)\A"
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            Get-TestValue 'A' 'quote' | Should -Be 'C:\dir\ "q" \'
            Get-TestValue 'A' 'lines' | Should -Be "[HKEY_LOCAL_MACHINE\X]`r`nsecond"
            Get-TestValue 'A' 'break' | Should -Be ("q\`"`n" + ('z' * 80))
            Get-TestValue 'A' ''      | Should -Be 'default'
            (Get-TestValue 'A' 'bin').Count | Should -Be 100
            Get-TestValue 'A\Sub' 's' | Should -Be 'sub'
        }

        It 'keeps two keys whose names start with the same 80 characters' {
            $long = 'L\' + ('x' * 60)
            Set-TestKey "$long\Alpha" @{ who = 'alpha' }; Set-TestKey "$long\Beta" @{ who = 'beta' }
            (Invoke-Reg backup "$($script:Key)\$long\Alpha", "$($script:Key)\$long\Beta").Status | Should -Be 'Success'
            @(Get-RegFile).Count | Should -Be 2
            Set-TestKey "$long\Alpha" @{ who = 'X' }; Set-TestKey "$long\Beta" @{ who = 'X' }
            $r = Invoke-Reg import "$($script:Key)\$long\Alpha", "$($script:Key)\$long\Beta"
            $r.Verified | Should -BeTrue
            Get-TestValue "$long\Alpha" 'who' | Should -Be 'alpha'
            Get-TestValue "$long\Beta" 'who'  | Should -Be 'beta'
        }

        It 'keeps two keys that differ only in "\" and "_"' {
            Set-TestKey 'P\Q_R' @{ who = 'one' }; Set-TestKey 'P_Q\R' @{ who = 'two' }
            [void](Invoke-Reg backup "$($script:Key)\P\Q_R", "$($script:Key)\P_Q\R")
            @(Get-RegFile).Count | Should -Be 2
        }

        It 'reports a subkey that may not be read' {
            Set-TestKey 'A\Locked' @{ l = 'secret' }
            Set-KeyLock 'A\Locked' $true
            try { $r = Invoke-Reg backup "$($script:Key)\A" } finally { Set-KeyLock 'A\Locked' $false }
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeFalse
            ($script:Log -join "`n") | Should -Match 'A\\Locked'
        }

        It 'accepts <Form>' -ForEach @(
            @{ Form = 'a short name';         Text = 'HKCU\{0}\A' }
            @{ Form = 'the PowerShell form';  Text = 'HKCU:\{0}\A' }
            @{ Form = 'a backslash at the end'; Text = 'HKEY_CURRENT_USER\{0}\A\' }
            @{ Form = 'a copy from the address bar of regedit'; Text = 'Computer\HKEY_CURRENT_USER\{0}\A' }
        ) {
            $r = Invoke-Reg backup ($Text -f $script:Base)
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            # The import finds it under the full name as well
            (Invoke-Reg import "$($script:Key)\A").Status | Should -Be 'Success'
        }

        It 'handles brackets in a key name' {
            Set-TestKey 'B[1]' @{ b = 'x' }
            $r = Invoke-Reg backup "$($script:Key)\B[1]"
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            Remove-TestKey 'B[1]'
            (Invoke-Reg import "$($script:Key)\B[1]").Verified | Should -BeTrue
            Get-TestValue 'B[1]' 'b' | Should -Be 'x'
        }

        It 'fails only the row that is wrong (<Text>)' -ForEach @(
            @{ Text = '' }, @{ Text = 'NOPE\X' }, @{ Text = 'HKCU\Software\FabriqTests\does_not_exist' }
        ) {
            $r = Invoke-Reg backup $Text, "$($script:Key)\A"
            $r.Status | Should -Be 'Partial'; $r.Verified | Should -BeFalse
            @(Get-RegFile).Count | Should -Be 1
            @([System.IO.Directory]::GetFiles($script:Backup, '*.tmp')).Count | Should -Be 0
        }

        It 'saves and restores the signed-in user when fabriq runs under another account' {
            # The "hive" of that user is a test key
            $hive = "HKEY_USERS\$($script:Sid)\$($script:Base)\Hive"
            $hkcu = @{ PsDrivePath = ''; RegExePath = $hive; Label = 'other'; Redirected = $true; SID = $script:Sid }
            $sub  = "Software\FabriqTests\reg_$PID\OfUser"
            Set-TestKey "Hive\$sub" @{ who = 'signed-in user' }
            Set-TestKey 'OfUser' @{ who = 'account of fabriq' }
            (Invoke-Reg backup "HKCU\$sub" -Hkcu $hkcu).Status | Should -Be 'Success'
            $text = [System.IO.File]::ReadAllText(@(Get-RegFile)[0])
            $text | Should -Match 'signed-in user'
            $text | Should -Match ([regex]::Escape("[HKEY_CURRENT_USER\$sub]"))
            Set-TestKey "Hive\$sub" @{ who = 'X' }
            $r = Invoke-Reg import "HKCU\$sub" -Hkcu $hkcu
            $r.Verified | Should -BeTrue
            Get-TestValue "Hive\$sub" 'who' | Should -Be 'signed-in user'
            Get-TestValue 'OfUser' 'who'    | Should -Be 'account of fabriq'
        }
    }

    Context 'Import' {
        It 'refuses a backup that was changed later' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            Edit-RegFile { param($t) $t.Replace('"one"', '"CHANGED"') } -KeepHash
            $r = Invoke-Reg import "$($script:Key)\A"
            $r.Status | Should -Be 'Error'
            Get-TestValue 'A' 'a1' | Should -Be 'one'
        }

        It 'refuses a file without .sha256 that is damaged: <Name>' -ForEach @(
            @{ Name = 'cut in the middle of a line'; Edit = { param($t) $t.Substring(0, $t.IndexOf('"two"') + 3) } }
            @{ Name = 'cut in the middle of a value'; Edit = { param($t) $t.Substring(0, $t.LastIndexOf(',\') + 4) } }
            @{ Name = 'a broken line'; Edit = { param($t) $t.Replace('"a2"="two"', '"a2"=two') } }
            @{ Name = 'only the first line'; Edit = { param($t) "Windows Registry Editor Version 5.00`r`n`r`n" } }
            @{ Name = 'another key inside'; Edit = { param($t) $t + "[HKEY_CURRENT_USER\$($script:Base)\Other]`r`n`"x`"=`"y`"`r`n`r`n" } }
        ) {
            [void](Invoke-Reg backup "$($script:Key)\A")
            Edit-RegFile $Edit
            Remove-TestKey 'A'
            (Invoke-Reg import "$($script:Key)\A").Status | Should -Be 'Error'
            Get-TestValue 'A' 'a1'    | Should -BeNullOrEmpty
            Get-TestValue 'Other' 'x' | Should -BeNullOrEmpty
        }

        It 'does not pass over a damaged newest backup' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            $file = @(Get-RegFile)[0]
            [System.IO.File]::WriteAllText((Join-Path $script:Backup ('29990101_000000_' + [System.IO.Path]::GetFileName($file).Substring(16))), "Windows Registry Editor Version 5.00`r`n")
            (Invoke-Reg import "$($script:Key)\A").Status | Should -Be 'Error'
        }

        It 'uses a backup of an older version, with a warning' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            Edit-RegFile { param($t) $t }
            Remove-TestKey 'A'
            $r = Invoke-Reg import "$($script:Key)\A"
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            ($script:Log -join "`n") | Should -Match 'no \.sha256 file'
        }

        It 'takes the newest by the time in the name' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            $file = @(Get-RegFile)[0]
            $old  = Join-Path $script:Backup ('20200101_000000_' + [System.IO.Path]::GetFileName($file).Substring(16))
            [System.IO.File]::WriteAllText($old, [System.IO.File]::ReadAllText($file).Replace('"one"', '"OLD"'), [System.Text.Encoding]::Unicode)
            [System.IO.File]::SetLastWriteTime($old, (Get-Date).AddDays(1))
            [void](Invoke-Reg import "$($script:Key)\A")
            Get-TestValue 'A' 'a1' | Should -Be 'one'
        }

        It 'counts a row without a backup as failed' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            $r = Invoke-Reg import "$($script:Key)\None", "$($script:Key)\A"
            $r.Status | Should -Be 'Partial'; $r.Verified | Should -BeFalse
        }

        It 'keeps values that were added after the backup, and still passes' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            Set-TestKey 'A' @{ added = 'later'; a1 = 'X' }
            (Invoke-Reg import "$($script:Key)\A").Verified | Should -BeTrue
            Get-TestValue 'A' 'added' | Should -Be 'later'
            Get-TestValue 'A' 'a1'    | Should -Be 'one'
        }

        It 'fails when a subkey may not be written' {
            [void](Invoke-Reg backup "$($script:Key)\A")
            Set-KeyLock 'A\Sub' $true
            try { $r = Invoke-Reg import "$($script:Key)\A" } finally { Set-KeyLock 'A\Sub' $false }
            $r.Status | Should -Be 'Error'; $r.Verified | Should -BeFalse
            # The part that could not be read back is named
            ($script:Log -join "`n") | Should -Match 'A\\Sub'
        }

        It 'reports what is different after the import' {
            . (Join-Path $script:Module 'lib\RegFile.ps1')
            [void](Invoke-Reg backup "$($script:Key)\A")
            $saved = Read-RegFile (@(Get-RegFile)[0])
            Set-TestKey 'A' @{ a1 = 'ONE' }; Remove-TestKey 'A\Sub'
            [void](Invoke-Reg backup "$($script:Key)\A")
            $now  = Read-RegFile (@(Get-RegFile)[-1])
            $diff = @(Compare-RegContent -Backup $saved -Now $now -KeyPath "$($script:Key)\A" -NativePath "$($script:Key)\A")
            $diff.Count | Should -Be 2
            ($diff -join "`n") | Should -Match '"a1"'
            ($diff -join "`n") | Should -Match 'A\\Sub'
        }
    }
}
