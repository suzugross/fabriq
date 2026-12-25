# ========================================
# Pester v5 tests: system_finalize's cache removal
# ========================================
# Target   : modules/standard/system_finalize/system_finalize.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: the module runs in a child powershell.exe in which the process
# cmdlets are stubs (no regsvr32, Explorer is never stopped or started) and
# LOCALAPPDATA points into TestDrive, so only test files can be removed. The
# child refuses to run when LOCALAPPDATA is not the test folder.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that the outcome is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    }

    $script:Head = @'
param([string]$ModuleScript, [string]$ResultPath, [string]$LocalAppData)
$env:LOCALAPPDATA = $LocalAppData
if (-not (Test-Path -LiteralPath (Join-Path $env:LOCALAPPDATA 'fabriq_test_marker'))) { throw 'not the test folder' }
$global:CacheDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Explorer'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function Start-Sleep { param($Seconds) }
function Start-Process { return [PSCustomObject]@{ ExitCode = 0 } }
function Stop-Process { [CmdletBinding()] param($Name, [switch]$Force) }
function Get-Process { [CmdletBinding()] param($Name) return [PSCustomObject]@{ Name = 'explorer' } }
'@

    # Another process removes the file just before Remove-Item reaches it. The
    # provider error of the real incident ended the whole wildcard removal.
    $script:VanishStub = @'
function Remove-Item {
    [CmdletBinding()] param([string[]]$Path, [string]$LiteralPath, [switch]$Force)
    $targets = if ($LiteralPath) { @($LiteralPath) } else { @(Get-ChildItem -Path $Path -Force | ForEach-Object { $_.FullName }) }
    foreach ($t in $targets) {
        $existed = [IO.File]::Exists($t)
        [IO.File]::Delete($t)
        if (-not $existed -or $t -like '*thumbcache_768.db') { throw (New-Object System.IO.IOException("An object at the specified path $t does not exist.")) }
    }
}
# Test-Path is refused on a file that is being deleted
function Test-Path {
    [CmdletBinding()] param([string[]]$Path, [string]$LiteralPath)
    if ($LiteralPath -like '*thumbcache_768.db') { throw (New-Object System.UnauthorizedAccessException('Access is denied.')) }
    Microsoft.PowerShell.Management\Test-Path @PSBoundParameters
}
'@

    $script:Run = @'
$locks = @(foreach ($n in $global:LockNames) { [IO.File]::Open((Join-Path $global:CacheDir $n), 'Open', 'Read', 'None') })
try { $out = @(& $ModuleScript) } finally { $locks | ForEach-Object { $_.Dispose() } }
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Left        = @(Get-ChildItem -LiteralPath $global:CacheDir -Force | ForEach-Object { $_.Name })
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    function Invoke-Finalize {
        param([string[]]$Files = @(), [string[]]$Locked = @(), [switch]$Vanish)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $cache = Join-Path $dir 'local\Microsoft\Windows\Explorer'
        $null = New-Item -ItemType Directory -Path $cache
        Set-Content -LiteralPath (Join-Path $dir 'local\fabriq_test_marker') -Value 'x'
        foreach ($f in $Files) { Set-Content -LiteralPath (Join-Path $cache $f) -Value 'x' }
        $lockLine = '$global:LockNames = @(' + (@($Locked | ForEach-Object { "'$_'" }) -join ',') + ')'
        $parts = @($script:Head) + $script:KernelText + $lockLine
        if ($Vanish) { $parts += $script:VanishStub }
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value ($parts + $script:Run)
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $script:RepoRoot 'modules\standard\system_finalize\system_finalize.ps1') `
            -ResultPath $resultPath -LocalAppData (Join-Path $dir 'local') 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }
}

Describe 'system_finalize: cache removal' {

    It 'does not count a file that disappears during the removal as a failure' {
        $r = Invoke-Finalize 'thumbcache_16.db', 'thumbcache_768.db', 'thumbcache_96.db' -Vanish
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 2, Skip: 3, Fail: 0'
        @($r.Left).Count | Should -Be 0
        $r.Screen | Should -Match '\[SUCCESS\] Deleted: Thumbnail cache'
        $r.Screen | Should -Not -Match '\[ERROR\]'
    }

    It 'removes the other files and warns when one file is locked' {
        $r = Invoke-Finalize 'thumbcache_16.db', 'thumbcache_768.db', 'thumbcache_96.db' -Locked 'thumbcache_768.db'
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 2, Skip: 3, Fail: 0'
        $r.Left | Should -Be @('thumbcache_768.db')
        $r.Screen | Should -Match '\[WARNING\] Partially deleted .*Thumbnail cache'
    }

    It 'removes icon and thumbnail caches, and nothing else' {
        $r = Invoke-Finalize 'iconcache_16.db', 'thumbcache_16.db', 'other.db'
        $r.Status | Should -Be 'Success'
        $r.Left | Should -Be @('other.db')
        $r.Screen | Should -Not -Match 'Partially deleted'
        $r.OutputCount | Should -Be 1
    }

    It 'skips the caches that do not exist' {
        $r = Invoke-Finalize
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 1, Skip: 4, Fail: 0'
    }
}
