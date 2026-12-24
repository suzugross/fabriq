# ========================================
# Pester v5 tests: quoted arguments on command lines that go through cmd.exe
# ========================================
# Targets  : modules/standard/app_config/app_config.ps1 (Type = bat)
#            modules/standard/bloatware_remove/bloatware_remove.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: bloatware_remove runs with a stand-in for Get-ItemProperty that
# returns only the rows of this test, so the uninstall entries of this PC are
# never read. The "uninstaller" is a batch that writes its arguments to a file.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    function Invoke-ModuleCopy {
        param([string]$Script, [string]$Folder, [object[]]$Rows, [string]$Prelude)
        $module = Join-Path $Folder (Split-Path $Script -Leaf)
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot $Script) -Destination $module
        $Rows | Export-Csv -LiteralPath "$Folder\rows.csv" -NoTypeInformation -Encoding UTF8
        Set-Content -LiteralPath "$Folder\prelude.ps1" -Value $Prelude -Encoding Ascii
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass `
            -File "$PSScriptRoot\..\..\_helpers\module_stub_harness.ps1" `
            -ModuleScript $module -Csv "$Folder\rows.csv" -Prelude "$Folder\prelude.ps1" 2>&1
        return ($output | Out-String -Width 4096)
    }

    # Writes the arguments after the first one to <first argument>.txt.
    $script:EchoBody = "@echo off`r`n>`"%~dp0%~1.txt`" echo [%2][%3]`r`nexit /b 0`r`n"
}

Describe 'app_config: bat installer' {
    It 'passes quoted and unquoted SilentArgs to the batch' {
        $dir = Join-Path $script:Work 'app config'
        $null = New-Item -ItemType Directory -Path "$dir\file" -Force
        [System.IO.File]::WriteAllText("$dir\file\setup.bat", $script:EchoBody)
        $rows = foreach ($silentArgs in 'quoted /mode "full install"', 'plain /quiet /norestart') {
            [PSCustomObject]@{ Enabled = 1; AppName = 'Probe'; FileName = 'setup.bat'; Type = 'bat'; SilentArgs = $silentArgs; Description = '' }
        }

        $output = Invoke-ModuleCopy -Script 'modules\standard\app_config\app_config.ps1' -Folder $dir -Rows $rows `
            -Prelude 'function Remove-ZoneIdentifier { param($Path) }; function Resolve-ModuleDataPath { param($Path) return $Path }'

        $output | Should -Match 'RESULT Success=2 Skip=0 Fail=0'
        Get-Content -LiteralPath "$dir\file\quoted.txt" | Should -BeExactly '[/mode]["full install"]'
        Get-Content -LiteralPath "$dir\file\plain.txt" | Should -BeExactly '[/quiet][/norestart]'
    }
}

Describe 'bloatware_remove: uninstall strings' {
    It 'runs quoted, unquoted and quiet uninstall strings with their arguments' {
        $dir = Join-Path $script:Work 'bloat ware'
        $null = New-Item -ItemType Directory -Path $dir -Force
        [System.IO.File]::WriteAllText("$dir\unins.bat", $script:EchoBody)
        $prelude = @'
function Test-AdminPrivilege { return $true }
function Get-ItemProperty {
    param([Parameter(Position = 0)]$Path)
    if ($Path -like '*WOW6432Node*') { return }
    $bat = Join-Path $PSScriptRoot 'unins.bat'
    [PSCustomObject]@{ DisplayName = 'ProbeQuoted';   PSPath = $PSScriptRoot; UninstallString = "`"$bat`" quoted /S `"x y`"" }
    [PSCustomObject]@{ DisplayName = 'ProbeUnquoted'; PSPath = $PSScriptRoot; UninstallString = "$bat unquoted /S" }
    [PSCustomObject]@{ DisplayName = 'ProbeQuiet';    PSPath = $PSScriptRoot; QuietUninstallString = "`"$bat`" quiet `"x y`"" }
}
'@
        $rows = @([PSCustomObject]@{ Enabled = 1; DisplayName = 'Probe'; MatchPattern = 'Probe*'; Description = '' })

        $output = Invoke-ModuleCopy -Script 'modules\standard\bloatware_remove\bloatware_remove.ps1' -Folder $dir -Rows $rows -Prelude $prelude

        $output | Should -Match 'RESULT Success=3 Skip=0 Fail=0'
        Get-Content -LiteralPath "$dir\quoted.txt" | Should -BeExactly '[/S]["x y"]'
        Get-Content -LiteralPath "$dir\unquoted.txt" | Should -BeExactly '[/S][]'
        Get-Content -LiteralPath "$dir\quiet.txt" | Should -BeExactly '["x y"][]'
    }
}
