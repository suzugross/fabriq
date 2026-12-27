# ========================================
# Pester v5 tests: desktop_icon_config checks its files and restarts Explorer
# ========================================
# Target   : modules/extended/desktop_icon_config
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module is used, in which the key is replaced by one
# below HKCU\Software\FabriqTests. The real reg.exe runs, but Explorer is only
# played by stand-ins: the one of this computer is never touched.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work     = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Base     = "Software\FabriqTests\icon_$PID"
    $script:Sub      = "$($script:Base)\Desktop"
    $script:Key      = "HKEY_CURRENT_USER\$($script:Sub)"
    $script:Sid      = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value

    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $fn = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'New-ModuleResult'
    }, $true)
    if (-not $fn) { throw 'New-ModuleResult not found in kernel/common.ps1' }
    . ([scriptblock]::Create($fn.Extent.Text))

    # Copy of the module (a folder name with a space and brackets), other key
    $script:Module = Join-Path $script:Work 'icon [t]'
    $script:Backup = Join-Path $script:Module 'backup'
    Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\extended\desktop_icon_config') -Destination $script:Module -Recurse
    [void][System.IO.Directory]::CreateDirectory($script:Backup)
    foreach ($f in [System.IO.Directory]::GetFiles($script:Module, '*.ps1', 'AllDirectories')) {
        $text = [System.IO.File]::ReadAllText($f).Replace('Software\Microsoft\Windows\Shell\Bags\1\Desktop', $script:Sub)
        if ($text -match 'Shell\\Bags') { throw "The real key is still named in $f" }
        [System.IO.File]::WriteAllText($f, $text)
    }

    $script:LayoutA = [byte[]](1..200)
    $script:LayoutB = [byte[]](200..1)
    function Set-Layout {
        param($Layout, [int]$IconSize = 48)
        $k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($script:Sub)
        $k.SetValue('IconSize', $IconSize)
        $k.SetValue('GroupByKey:FMTID', '{00000000-0000-0000-0000-000000000000}')
        if ($null -ne $Layout) { $k.SetValue('IconLayouts', [byte[]]$Layout) } else { $k.DeleteValue('IconLayouts', $false) }
        $k.Close()
    }
    function Get-Layout {
        param([string]$Name = 'IconLayouts')
        $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($script:Sub)
        if ($null -eq $k) { return '' }
        try { return (@($k.GetValue($Name)) -join ',') } finally { $k.Close() }
    }

    # $Explorer: Restarts / Absent / Stays (cannot be stopped) / Gone (Windows
    # does not start it again) / Dead (it cannot be started either)
    function Invoke-Icon {
        param([ValidateSet('backup', 'restore')][string]$Action, [string]$Explorer = 'Restarts', [switch]$OtherAccount, [string]$Answer = 'Y')
        # The stand-ins run inside the module script, where $script: is another scope.
        $testLog = New-Object System.Collections.Generic.List[string]
        $script:Log = $testLog
        $state = @{ Mode = $Explorer; Id = if ($Explorer -eq 'Absent') { 0 } else { 100 }; Layout = '' }
        $script:State = $state
        $layoutKey = $script:Sub
        $hkcu = if ($OtherAccount) {
            @{ PsDrivePath = "Registry::HKEY_USERS\$($script:Sid)"; RegExePath = "HKEY_USERS\$($script:Sid)"; Label = 'Other'; Redirected = $true; SID = $script:Sid }
        } else {
            @{ PsDrivePath = 'HKCU:'; RegExePath = 'HKEY_CURRENT_USER'; Label = 'Current User'; Redirected = $false; SID = $null }
        }
        function Show-Info    { param($Message) $testLog.Add("[INFO] $Message") }
        function Show-Success { param($Message) $testLog.Add("[SUCCESS] $Message") }
        function Show-Warning { param($Message) $testLog.Add("[WARNING] $Message") }
        function Show-Error   { param($Message) $testLog.Add("[ERROR] $Message") }
        function Show-Separator { }
        function Write-Host { param($Object, $ForegroundColor) $testLog.Add("$Object") }
        function Confirm-ModuleExecution { param($Message) if ($Answer -eq 'N') { return (New-ModuleResult -Status 'Cancelled' -Message 'no') } }
        function Resolve-ModuleDataPath { param($Path, [switch]$ForWrite) return $Path }
        function Resolve-HkcuRoot { return $hkcu }
        function Get-Process { param($Name) if ($state.Id) { [PSCustomObject]@{ Id = $state.Id; Name = 'explorer' } } }
        function Stop-Process {
            param($Id, $Name, [switch]$Force)
            $testLog.Add("STOP force=$Force")
            $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($layoutKey)
            if ($k) { $state.Layout = @($k.GetValue('IconLayouts')) -join ','; $k.Close() }
            switch ($state.Mode) { 'Stays' { throw 'Access is denied' } 'Restarts' { $state.Id = 200 } default { $state.Id = 0 } }
        }
        function Start-Process { param($FilePath) $testLog.Add("START $FilePath"); if ($state.Mode -ne 'Dead') { $state.Id = 300 } }
        function Start-Sleep { param($Seconds) }
        $out = @(& (Join-Path $script:Module "desktop_icon_$Action.ps1"))
        return $out[-1]
    }
    function Get-BackupFile { @([System.IO.Directory]::GetFiles($script:Backup) | Sort-Object) }
    function Edit-Backup {
        param([scriptblock]$Edit)
        $file = @(Get-BackupFile)[0]
        [System.IO.File]::WriteAllText($file, (& $Edit ([System.IO.File]::ReadAllText($file))), [System.Text.Encoding]::Unicode)
    }
}

AfterAll {
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree("Software\FabriqTests\icon_$PID", $false)
    # The parent key too, unless something else is in it (DeleteSubKey refuses then)
    try { [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKey('Software\FabriqTests', $false) } catch { }
}

Describe 'desktop_icon_config' {

    BeforeEach {
        foreach ($f in [System.IO.Directory]::GetFiles($script:Backup)) { [System.IO.File]::Delete($f) }
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($script:Base, $false)
        Set-Layout $script:LayoutA
    }

    Context 'Backup' {
        It 'saves the layout and leaves no other file' {
            $r = Invoke-Icon backup
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            $files = @(Get-BackupFile)
            $files.Count | Should -Be 1
            [System.IO.Path]::GetFileName($files[0]) | Should -Match '^DesktopIcons_\d{8}_\d{6}\.reg$'
        }
        It 'fails without a layout value, and leaves no file' {
            Set-Layout $null
            $r = Invoke-Icon backup
            $r.Status | Should -Be 'Error'; $r.Message | Should -Match 'IconLayouts'
            @(Get-BackupFile).Count | Should -Be 0
        }
        It 'fails without the key, and leaves no file' {
            [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($script:Base, $false)
            (Invoke-Icon backup).Status | Should -Be 'Error'
            @(Get-BackupFile).Count | Should -Be 0
        }
        It 'does not overwrite a backup of the same second' {
            1..3 | ForEach-Object { (Invoke-Icon backup).Status | Should -Be 'Success' }
            @(Get-BackupFile).Count | Should -Be 3
        }
        It 'saves the signed-in user under HKEY_CURRENT_USER when run by another account' {
            (Invoke-Icon backup -OtherAccount).Status | Should -Be 'Success'
            $text = [System.IO.File]::ReadAllText(@(Get-BackupFile)[0])
            $text | Should -Match ([regex]::Escape("[$($script:Key)]"))
            $text | Should -Not -Match 'HKEY_USERS'
        }
    }

    Context 'Restore' {
        BeforeEach {
            [void](Invoke-Icon backup)
            Set-Layout $script:LayoutB
        }
        It 'imports first, then ends Explorer by force' {
            $r = Invoke-Icon restore
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            $script:Log | Should -Contain 'STOP force=True'
            $script:State.Layout | Should -Be ($script:LayoutA -join ',')
            Get-Layout | Should -Be ($script:LayoutA -join ',')
        }
        It 'restores for the signed-in user when run by another account' {
            $r = Invoke-Icon restore -OtherAccount
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            Get-Layout | Should -Be ($script:LayoutA -join ',')
        }
        It 'restores when the key does not exist yet' {
            [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($script:Base, $false)
            (Invoke-Icon restore).Status | Should -Be 'Success'
            Get-Layout | Should -Be ($script:LayoutA -join ',')
        }
        It 'needs no restart when Explorer does not run' {
            $r = Invoke-Icon restore -Explorer Absent
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            @($script:Log | Where-Object { $_ -match '^(STOP|START)' }).Count | Should -Be 0
        }
        It 'starts Explorer when Windows does not' {
            $r = Invoke-Icon restore -Explorer Gone
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeTrue
            $script:Log | Should -Contain 'START explorer.exe'
        }
        It 'is not verified when Explorer <Mode>' -ForEach @(@{ Mode = 'Stays' }, @{ Mode = 'Dead' }) {
            $r = Invoke-Icon restore -Explorer $Mode
            $r.Status | Should -Be 'Success'; $r.Verified | Should -BeFalse
        }
        It 'never starts Explorer from another account' {
            $r = Invoke-Icon restore -Explorer Gone -OtherAccount
            $r.Verified | Should -BeFalse
            $script:Log | Should -Not -Contain 'START explorer.exe'
        }
        It 'changes nothing when the answer is no' {
            (Invoke-Icon restore -Answer N).Status | Should -Be 'Cancelled'
            Get-Layout | Should -Be ($script:LayoutB -join ',')
            $script:Log | Should -Not -Contain 'STOP force=True'
        }
        It 'refuses a file that <Case>, before anything is changed' -ForEach @(
            @{ Case = 'is cut off'; Edit = { param($t) $t.Substring(0, $t.IndexOf('"IconLayouts"') + 60) } }
            @{ Case = 'is cut off at the end of a line'; Edit = { param($t) $t.Substring(0, $t.IndexOf("\`r`n", $t.IndexOf('"IconLayouts"')) + 3) } }
            @{ Case = 'has only the header'; Edit = { param($t) "Windows Registry Editor Version 5.00`r`n`r`n" } }
            @{ Case = 'is empty'; Edit = { param($t) '' } }
            @{ Case = 'holds another key'; Edit = { param($t) $t.Replace('\Desktop]', '\Other]') } }
            @{ Case = 'holds a second key'; Edit = { param($t) $t + "[HKEY_CURRENT_USER\Software\FabriqTests\x]`r`n`"a`"=`"b`"`r`n" } }
            @{ Case = 'deletes the key'; Edit = { param($t) $t.Replace('[HKEY', '[-HKEY') } }
            @{ Case = 'has a damaged line'; Edit = { param($t) $t.Replace('dword:', 'dw0rd:') } }
            @{ Case = 'has no layout'; Edit = { param($t) $t.Replace('"IconLayouts"', '"Other"') } }
        ) {
            Edit-Backup $Edit
            $r = Invoke-Icon restore
            $r.Status | Should -Be 'Error'
            Get-Layout | Should -Be ($script:LayoutB -join ',')
            $script:Log | Should -Not -Contain 'STOP force=True'
        }
        It 'takes the newest by the time in the name, not by the file time' {
            $new = @(Get-BackupFile)[0]
            $old = Join-Path $script:Backup 'DesktopIcons_20200101_000000.reg'
            [System.IO.File]::WriteAllText($old, [System.IO.File]::ReadAllText($new).Replace('dword:00000030', 'dword:00000060'), [System.Text.Encoding]::Unicode)
            [System.IO.File]::SetLastWriteTime($old, (Get-Date).AddHours(1))
            (Invoke-Icon restore).Status | Should -Be 'Success'
            Get-Layout 'IconSize' | Should -Be '48'
        }
        It 'does not fall back to an older backup when the newest is damaged' {
            [System.IO.File]::WriteAllText((Join-Path $script:Backup 'DesktopIcons_20990101_000000.reg'), 'x')
            (Invoke-Icon restore).Status | Should -Be 'Error'
            Get-Layout | Should -Be ($script:LayoutB -join ',')
        }
        It 'fails without a backup' {
            foreach ($f in Get-BackupFile) { [System.IO.File]::Delete($f) }
            (Invoke-Icon restore).Status | Should -Be 'Error'
        }
        It 'leaves no temporary file' {
            $before = @([System.IO.Directory]::GetFiles([System.IO.Path]::GetTempPath(), 'fabriq_desktop_*')).Count
            [void](Invoke-Icon restore -OtherAccount)
            @([System.IO.Directory]::GetFiles([System.IO.Path]::GetTempPath(), 'fabriq_desktop_*')).Count | Should -Be $before
        }
    }
}
