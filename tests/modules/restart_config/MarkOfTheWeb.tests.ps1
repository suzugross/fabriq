# ========================================
# Pester v5 tests: restart_config clears the Mark of the Web from Fabriq.exe
# ========================================
# Target   : modules/standard/restart_config/restart_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# This module writes the RunOnce entry itself (it does not call
# Register-FabriqRunOnce), so it needs its own check.
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# registry cmdlets and the restart are replaced by functions. The kernel is
# not loaded there, so the real restart cannot be reached.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $fn = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq 'Remove-ZoneIdentifier'
    }, $true)
    if (-not $fn) { throw 'Remove-ZoneIdentifier not found in kernel/common.ps1' }

    $script:Harness = Join-Path $script:Work 'harness.ps1'
    Set-Content -LiteralPath $script:Harness -Encoding Ascii -Value @(@'
param([string]$ModuleScript)
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function New-ModuleResult { param($Status, $Message) return "RESULT $Status" }
function New-Item         { Write-Host 'STUB New-Item' }
function Get-ItemProperty { return $null }
function Set-ItemProperty { Write-Host "STUB Set-ItemProperty $args" }
function New-ItemProperty { Write-Host "STUB New-ItemProperty $args" }
function Restart-Computer { Write-Host 'STUB Restart-Computer' }
function Invoke-CountdownRestart { param($Seconds) Write-Host 'STUB restart' }
'@, $fn.Extent.Text, '& $ModuleScript | Out-Host')

    function Invoke-RestartConfig {
        param([string]$Case, [switch]$ReadOnly)
        $root = Join-Path $script:Work $Case
        $dir = Join-Path $root 'modules\standard\restart_config'
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\restart_config\restart_config.ps1') -Destination $dir
        $exe = Join-Path $root 'Fabriq.exe'
        Set-Content -LiteralPath $exe -Value 'dummy'
        Set-Content -LiteralPath $exe -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3"
        if ($ReadOnly) { Set-ItemProperty -LiteralPath $exe -Name IsReadOnly -Value $true }
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:Harness `
            -ModuleScript (Join-Path $dir 'restart_config.ps1') 2>&1 | Out-String
        $marked = [bool](Get-Item -LiteralPath $exe -Stream Zone.Identifier -ErrorAction SilentlyContinue)
        Set-ItemProperty -LiteralPath $exe -Name IsReadOnly -Value $false
        return [PSCustomObject]@{ Output = $output; Marked = $marked }
    }
}

Describe 'restart_config and the Mark of the Web' {

    It 'clears the mark, then registers RunOnce and restarts' {
        $r = Invoke-RestartConfig -Case 'marked'
        $r.Marked | Should -BeFalse
        $r.Output | Should -Match 'STUB New-ItemProperty .*FabriqAutoStart'
        $r.Output | Should -Match 'STUB restart'
        $r.Output | Should -Match 'RESULT Success'
        $r.Output | Should -Not -Match '\[WARNING\]'
    }

    It 'warns but still registers when the mark stays' {
        $r = Invoke-RestartConfig -Case 'readonly' -ReadOnly
        $r.Marked | Should -BeTrue
        $r.Output | Should -Match '\[WARNING\] Mark of the Web could not be removed'
        $r.Output | Should -Match 'STUB New-ItemProperty .*FabriqAutoStart'
        $r.Output | Should -Match 'RESULT Success'
    }
}
