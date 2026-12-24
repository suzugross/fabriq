# ========================================
# Runs one module script with kernel stubs. Start it in a child process:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File <this file>
#       -ModuleScript <path> -Csv <path> [-Bin <folder>] [-Prelude <path>]
# ========================================
# -Csv     : the rows that Import-ModuleCsv returns
# -Bin     : put first in PATH, for stand-ins of native commands
# -Prelude : dot-sourced before the module, for example to load a stand-in type
# The result is printed as one line that starts with RESULT.
# ========================================
param(
    [Parameter(Mandatory)][string]$ModuleScript,
    [Parameter(Mandatory)][string]$Csv,
    [string]$Bin,
    [string]$Prelude
)
if ($Bin) { $env:PATH = "$Bin;$env:PATH" }
Set-Location (Split-Path $Csv -Parent)
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Import-ModuleCsv { param($Path, $RequiredColumns, [switch]$FilterEnabled) return @(Import-Csv -LiteralPath $Csv -Encoding UTF8) }
function Confirm-ModuleExecution { param($Message) return $null }
function New-ModuleResult { param($Status, $Message, $Details) return "RESULT $Status $Message / $($Details -join ' / ')" }
function New-BatchResult { param($Success, $Skip, $Fail, $Title, $Message) return "RESULT Success=$Success Skip=$Skip Fail=$Fail" }
if ($Prelude) { . $Prelude }
& $ModuleScript | Out-Host
