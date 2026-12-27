# ========================================
# Pester v5 tests: bloatware_remove judges by what is still installed
# ========================================
# Target   : modules/standard/bloatware_remove
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: the uninstall entries of this PC are never read. A copy of the
# module is used whose three registry places point below
# HKCU\Software\FabriqTests\bloat_<pid>. The "apps" are keys in there, and
# their "uninstallers" are batches in TestDrive.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work     = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:RegBase  = "Software\FabriqTests\bloat_$PID"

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

    # Copy of the module (a folder name with a space) with the test registry
    $script:Module = Join-Path $script:Work 'bloat ware'
    Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\bloatware_remove') -Destination $script:Module -Recurse
    $lib  = Join-Path $script:Module 'lib\UninstallRegistry.ps1'
    $text = [System.IO.File]::ReadAllText($lib)
    foreach ($place in @(
        @("Hive = 'LocalMachine'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'", 'M64'),
        @("Hive = 'LocalMachine'; Path = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'", 'M32'),
        @("Hive = 'CurrentUser';  Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'", 'User')
    )) {
        if (-not $text.Contains($place[0])) { throw "Registry place not found in the module: $($place[0])" }
        $text = $text.Replace($place[0], "Hive = 'CurrentUser'; Path = '$($script:RegBase)\$($place[1])'")
    }
    if ($text -match "LocalMachine|CurrentVersion\\Uninstall") { throw 'The copy would still read the apps of this PC' }
    [System.IO.File]::WriteAllText($lib, $text)
    $main = Join-Path $script:Module 'bloatware_remove.ps1'
    $text = [System.IO.File]::ReadAllText($main)
    if (-not $text.Contains('$removalWaitSeconds = 30')) { throw 'Waiting time not found in the module' }
    [System.IO.File]::WriteAllText($main, $text.Replace('$removalWaitSeconds = 30', '$removalWaitSeconds = 4'))

    # A fake app. __DEL__ in the body removes its registry key.
    function New-App {
        param([string]$Name, [string]$Body = "__DEL__`r`nexit /b 0", [string]$Place = 'M64', [string]$Key = $Name,
              [hashtable]$Values = @{}, [string]$ValueName = 'QuietUninstallString')
        $script:AppCount++
        $bat = Join-Path $script:Work "unins$($script:AppCount).cmd"
        $sub = "$($script:RegBase)\$Place\$Key"
        [System.IO.File]::WriteAllText($bat, "@echo off`r`n>>`"%~dp0ran.txt`" echo $($script:AppCount)`r`n" +
            $Body.Replace('__DEL__', "reg delete `"HKCU\$sub`" /f >nul 2>&1") + "`r`n")
        $k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($sub)
        $k.SetValue('DisplayName', $Name)
        if ($ValueName) { $k.SetValue($ValueName, "`"$bat`"") }
        foreach ($v in $Values.Keys) { $k.SetValue($v, $Values[$v]) }
        $k.Close()
    }

    # Independent of the module: which fake apps are left, as Place:Name
    function Get-Left {
        foreach ($place in 'M64', 'M32', 'User') {
            $root = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$($script:RegBase)\$place")
            if ($null -eq $root) { continue }
            foreach ($n in $root.GetSubKeyNames()) { $k = $root.OpenSubKey($n); "${place}:$($k.GetValue('DisplayName'))"; $k.Close() }
            $root.Close()
        }
    }
    function Get-RunCount { @(Get-Content -LiteralPath "$($script:Work)\ran.txt" -ErrorAction SilentlyContinue).Count }

    function Invoke-Bloat {
        param([string]$DisplayName, [string]$MatchPattern = '')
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
        function Test-AdminPrivilege { return $true }
        function Confirm-ModuleExecution { param($Message) return $null }
        function Import-ModuleCsv {
            param($Path, [switch]$FilterEnabled, $RequiredColumns)
            return @([PSCustomObject]@{ Enabled = '1'; DisplayName = $DisplayName; MatchPattern = $MatchPattern; Description = ''; Segment = '' })
        }
        return @(& (Join-Path $script:Module 'bloatware_remove.ps1'))[-1]
    }

    function Clear-TestRegistry {
        if ($script:RegBase -notmatch '^Software\\FabriqTests\\bloat_\d+$') { throw "Unexpected registry path: $($script:RegBase)" }
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($script:RegBase, $false)
    }
}

Describe 'bloatware_remove' {
    BeforeEach {
        Clear-TestRegistry
        Remove-Item -LiteralPath "$($script:Work)\ran.txt" -ErrorAction SilentlyContinue
    }
    AfterAll {
        Clear-TestRegistry
        # The parent key too, unless something else is in it (DeleteSubKey refuses then)
        try { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKey('Software\FabriqTests', $false) } catch { }
    }

    It 'removes only the app that was asked for, and skips the second time' {
        New-App 'Zt One'
        New-App 'Zt Two'
        $r = Invoke-Bloat 'Zt One'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        Get-Left | Should -Be 'M64:Zt Two'
        (Invoke-Bloat 'Zt One').Status | Should -Be 'Skipped'
    }

    It 'runs <What> with its arguments' -ForEach @(
        @{ What = 'a quoted string';   Value = 'UninstallString';      Text = '"{0}" /S "x y"'; Expected = '[/S]["x y"]' }
        @{ What = 'an unquoted string'; Value = 'UninstallString';     Text = '{0} /S';         Expected = '[/S][]' }
        @{ What = 'a quiet string';    Value = 'QuietUninstallString'; Text = '"{0}" "x y"';    Expected = '["x y"][]' }
    ) {
        $dir = Join-Path $script:Work 'a folder'
        $null = New-Item -ItemType Directory -Path $dir -Force
        New-App 'Zt Args' -ValueName ''
        $sub = "HKCU\$($script:RegBase)\M64\Zt Args"
        [System.IO.File]::WriteAllText("$dir\unins.bat", "@echo off`r`n>`"%~dp0args.txt`" echo [%1][%2]`r`nreg delete `"$sub`" /f >nul`r`nexit /b 0`r`n")
        $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$($script:RegBase)\M64\Zt Args", $true)
        $k.SetValue($Value, ($Text -f "$dir\unins.bat"))
        $k.Close()
        (Invoke-Bloat 'Zt Args').Status | Should -Be 'Success'
        Get-Content -LiteralPath "$dir\args.txt" | Should -BeExactly $Expected
    }

    It 'counts an app that is gone as removed, also with exit code <Code>' -ForEach @(
        @{ Code = 19; Text = 'returned 19' }      # seen with the real Copilot
        @{ Code = 1605; Text = 'returned 1605' }
        @{ Code = 1641; Text = 'reboot is required' }
        @{ Code = 3010; Text = 'reboot is required' }
    ) {
        New-App 'Zt Code' -Body "__DEL__`r`nexit /b $Code"
        $r = Invoke-Bloat 'Zt Code'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        ($script:Log -match '^\[WARNING\]') -join "`n" | Should -Match $Text
    }

    It 'fails when the app is still there after exit code <Code>' -ForEach @(@{ Code = 0 }, @{ Code = 5 }) {
        New-App 'Zt Stays' -Body "exit /b $Code"
        $r = Invoke-Bloat 'Zt Stays'
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
    }

    It 'waits for an uninstaller that hands over the work' {
        # The uninstaller returns 0 at once; this process removes the entry later.
        New-App 'Zt Later' -Body 'exit /b 0'
        $late = Start-Process cmd.exe -ArgumentList "/c ping -n 4 127.0.0.1 >nul & reg delete `"HKCU\$($script:RegBase)\M64\Zt Later`" /f" -WindowStyle Hidden -PassThru
        try { $r = Invoke-Bloat 'Zt Later' } finally { $late.WaitForExit() }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
    }

    It 'leaves the check open when the removal needs a restart' {
        New-App 'Zt Reboot' -Body 'exit /b 3010'
        $r = Invoke-Bloat 'Zt Reboot'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeFalse
    }

    It 'fails when there is no uninstall string' {
        New-App 'Zt NoString' -ValueName ''
        (Invoke-Bloat 'Zt NoString').Status | Should -Be 'Error'
    }

    It 'is not stopped by a damaged value of another app' {
        New-App 'Zt Broken' -Key '000broken'
        Add-Type -Namespace FabriqTests -Name BloatReg -MemberDefinition '[DllImport("advapi32.dll", CharSet=CharSet.Unicode)] public static extern int RegSetKeyValueW(UIntPtr key, string sub, string name, int type, byte[] data, int size);'
        # HKEY_CURRENT_USER, a DWORD of 8 bytes
        [FabriqTests.BloatReg]::RegSetKeyValueW([UIntPtr][uint32]2147483649, "$($script:RegBase)\M64\000broken", 'NoModify', 4, (New-Object byte[] 8), 8) | Should -Be 0
        New-App 'Zt Good'
        (Invoke-Bloat 'Zt Good').Status | Should -Be 'Success'
        Get-Left | Should -Be 'M64:Zt Broken'
    }

    It 'finds brackets in <What>' -ForEach @(
        @{ What = 'the pattern';  Name = 'Zt App [x64]'; Key = 'ztapp';     Pattern = 'Zt App [x64]*' }
        @{ What = 'the key name'; Name = 'Zt Key';       Key = 'Zt[Key]1'; Pattern = '' }
        @{ What = 'a pattern that is no valid wildcard'; Name = 'Zt App [x64'; Key = 'ztapp'; Pattern = 'Zt App [x64*' }
    ) {
        New-App $Name -Key $Key
        $r = Invoke-Bloat $Name $Pattern
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        Get-Left | Should -BeNullOrEmpty
    }

    It 'still reads brackets as a wildcard too' {
        New-App 'Zt App 1'
        New-App 'Zt App 3'
        (Invoke-Bloat 'x' 'Zt App [12]').Status | Should -Be 'Success'
        Get-Left | Should -Be 'M64:Zt App 3'
    }

    It 'removes the same name from the 64-bit and the 32-bit part' {
        New-App 'Zt Both'
        New-App 'Zt Both' -Place M32
        $r = Invoke-Bloat 'Zt Both'
        $r.Verified | Should -BeTrue
        Get-Left | Should -BeNullOrEmpty
        Get-RunCount | Should -Be 2
    }

    It 'does not start the second uninstaller when the first removed both' {
        New-App 'Zt Pair' -Body "reg delete `"HKCU\$($script:RegBase)\M64\Zt Pair`" /f >nul`r`nreg delete `"HKCU\$($script:RegBase)\M32\Zt Pair`" /f >nul`r`nexit /b 0"
        New-App 'Zt Pair' -Place M32
        $r = Invoke-Bloat 'Zt Pair'
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        Get-RunCount | Should -Be 1
    }

    It 'reports an app of the current user, and does not touch it' {
        New-App 'Zt User' -Place User
        $r = Invoke-Bloat 'Zt User'
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeFalse
        $script:Log -join "`n" | Should -Match 'for the current user only'
        Get-RunCount | Should -Be 0
        Get-Left | Should -Be 'User:Zt User'
    }

    It 'refuses the pattern <Pattern>' -ForEach @(@{ Pattern = '*' }, @{ Pattern = '?*' }, @{ Pattern = '[a-z]*' }) {
        New-App 'Zt One'
        $r = Invoke-Bloat 'x' $Pattern
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        Get-RunCount | Should -Be 0
    }

    It 'leaves protected entries alone (<Flag>)' -ForEach @(@{ Flag = 'NoRemove' }, @{ Flag = 'SystemComponent' }) {
        New-App 'Zt Protected' -Values @{ $Flag = 1 }
        $r = Invoke-Bloat 'Zt Protected'
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        $script:Log -join "`n" | Should -Match 'only protected entries are left'
        Get-RunCount | Should -Be 0
    }
}
