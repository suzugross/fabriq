# ========================================
# Pester v5 tests: a downloaded installer must not stop an unattended run
# ========================================
# Targets  : modules/standard/app_config/app_config.ps1
#            modules/standard/generic_process_runner/process_runner.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# An exe carrying the Mark of the Web (Zone.Identifier) makes Start-Process
# (ShellExecute) open the "Open File - Security Warning" dialog and block.
# Both modules must clear the mark before they launch the file.
#
# Each module script is copied to TestDrive and run in a child powershell.exe
# with a time limit, because the regression being pinned is a HANG. Only
# Remove-ZoneIdentifier is the real kernel function (lifted out with the AST);
# the other kernel functions are stubs, so no kernel state is touched.
# The probe exe is compiled here, only writes a marker file, and is unsigned.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:TimeoutMs = 30000

    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $fn = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq 'Remove-ZoneIdentifier'
    }, $true)
    if (-not $fn) { throw 'Remove-ZoneIdentifier not found in kernel/common.ps1' }

    $script:HarnessPath = Join-Path $script:Work 'harness.ps1'
    $stubs = @'
param([string]$ModuleScript)
function Show-Info    { param($Message) Write-Output "[INFO] $Message" | Out-Host }
function Show-Success { param($Message) Write-Output "[SUCCESS] $Message" | Out-Host }
function Show-Warning { param($Message) Write-Output "[WARNING] $Message" | Out-Host }
function Show-Error   { param($Message) Write-Output "[ERROR] $Message" | Out-Host }
function Show-Skip    { param($Message) Write-Output "[SKIP] $Message" | Out-Host }
function Show-Separator { }
function Import-ModuleCsv { param($Path, $RequiredColumns, [switch]$FilterEnabled) return @(Import-Csv -Path $Path) }
function Resolve-ModuleDataPath { param($Path) return $Path }
function Expand-UserEnvironmentVariables { param($Value) return [Environment]::ExpandEnvironmentVariables($Value) }
function Confirm-ModuleExecution { param($Message) return $null }
function New-ModuleResult { param($Status, $Message) return "$Status $Message" }
function New-BatchResult { param($Success, $Skip, $Fail, $Title) return "Success=$Success Skip=$Skip Fail=$Fail" }
'@
    Set-Content -LiteralPath $script:HarnessPath -Encoding Ascii -Value @(
        $stubs, $fn.Extent.Text, '& $ModuleScript')

    $script:ProbeExe = Join-Path $script:Work 'probe.exe'
    Add-Type -OutputAssembly $script:ProbeExe -OutputType ConsoleApplication -TypeDefinition @'
public class FabriqMotwProbe {
    public static int Main(string[] a) {
        System.IO.File.WriteAllText(System.Reflection.Assembly.GetExecutingAssembly().Location + ".ran", "1");
        return 0;
    }
}
'@

    function Copy-MarkedProbe {
        param([string]$Destination)
        Copy-Item -LiteralPath $script:ProbeExe -Destination $Destination
        Set-Content -LiteralPath $Destination -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3"
    }

    function Test-Marked {
        param([string]$Path)
        return [bool](Get-Item -LiteralPath $Path -Stream Zone.Identifier -ErrorAction SilentlyContinue)
    }

    # Returns $true when the module finished by itself within the time limit.
    function Invoke-ModuleWithLimit {
        param([string]$ModuleScript)
        $psi = New-Object System.Diagnostics.ProcessStartInfo 'powershell.exe'
        $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$script:HarnessPath`" -ModuleScript `"$ModuleScript`""
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $child = [System.Diagnostics.Process]::Start($psi)
        if ($child.WaitForExit($script:TimeoutMs)) { return $true }
        $child.Kill()
        $child.WaitForExit()
        return $false
    }
}

Describe 'Mark of the Web on installers' {

    It 'app_config clears the whole file folder and runs the marked exe' {
        $module = Join-Path $script:Work 'app_config'
        New-Item -ItemType Directory -Path (Join-Path $module 'file\sub') -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\app_config\app_config.ps1') -Destination $module
        $exe = Join-Path $module 'file\setup.exe'
        $companion = Join-Path $module 'file\sub\companion.exe'
        Copy-MarkedProbe -Destination $exe
        Copy-MarkedProbe -Destination $companion
        Test-Marked -Path $exe | Should -BeTrue
        Set-Content -LiteralPath (Join-Path $module 'app_list.csv') -Encoding Ascii -Value @(
            'Enabled,AppName,FileName,Type,SilentArgs,Description,Segment',
            '1,Probe,setup.exe,exe,,,')

        Invoke-ModuleWithLimit -ModuleScript (Join-Path $module 'app_config.ps1') | Should -BeTrue

        "$exe.ran" | Should -Exist
        Test-Marked -Path $exe | Should -BeFalse
        Test-Marked -Path $companion | Should -BeFalse
    }

    It 'generic_process_runner runs the marked exe and leaves other files alone' {
        $module = Join-Path $script:Work 'generic_process_runner'
        New-Item -ItemType Directory -Path $module -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\generic_process_runner\process_runner.ps1') -Destination $module
        $exe = Join-Path $module 'tool.exe'
        $other = Join-Path $module 'other.exe'
        Copy-MarkedProbe -Destination $exe
        Copy-MarkedProbe -Destination $other
        Test-Marked -Path $exe | Should -BeTrue
        Set-Content -LiteralPath (Join-Path $module 'process_list.csv') -Encoding Ascii -Value @(
            'Enabled,Description,ExecutablePath,Arguments,WorkingDirectory,TimeoutSec,SuccessCodes,NoNewWindow,Segment,WaitProcessName',
            '1,Probe,tool.exe,,,0,0,0,,')

        Invoke-ModuleWithLimit -ModuleScript (Join-Path $module 'process_runner.ps1') | Should -BeTrue

        "$exe.ran" | Should -Exist
        Test-Marked -Path $exe | Should -BeFalse
        Test-Marked -Path $other | Should -BeTrue
    }
}
