# ========================================
# Pester v5 static check: module data paths go through the overlay resolver
# ========================================
# Contract: dev/PROFILE_DATA_OVERLAY_PLAN.md section 4 / KERNEL_API.md 1.2
# Run     : powershell.exe -File ./dev/run_tests.ps1
#
# Bug class being pinned: a module builds a data path from $PSScriptRoot
# (asset folder, extra CSV, backup destination, CSV-column relative path)
# and uses it without Resolve-ModuleDataPath / Get-ModuleDataFiles /
# -ForWrite. With a profile data folder active the module then silently
# reads or writes the module directory instead of the profile's data set.
# This slipped past manual inventories three times (2026-09-16 generic
# runners, 2026-10-23 gpo_config / feature modules / evidence_config), so
# it is now checked mechanically for every script under modules/ and for
# the module template.
#
# Scanner: tests/_helpers/module_data_path_scan.ps1 (static AST, nothing
# is executed). Its known limits are listed there; the self-check below
# pins the shapes it must catch and the idioms it must accept.
# ========================================

BeforeDiscovery {
    $script:ScannerCases = @(
        # ---- shapes that must be reported (each one escaped a review once) ----
        @{ Name = 'folder enumeration (gpo_config before 0.2.0)'; Sink = 'Get-ChildItem'; Code = @'
$csvFiles = @(Get-ChildItem -Path $PSScriptRoot -Filter "x_list*.csv" -File | Sort-Object Name)
'@ }
        @{ Name = 'Test-Path before resolving (evidence_config before 1.9.0)'; Sink = 'Test-Path'; Code = @'
$p = Join-Path $PSScriptRoot 'x_list.csv'
if (Test-Path $p) { $rows = Import-ModuleCsv -Path $p }
'@ }
        @{ Name = 'backup written without -ForWrite (gpo_config before 0.2.0)'; Sink = 'New-Item'; Code = @'
$dir = Join-Path (Join-Path $PSScriptRoot "backup") $timestamp
New-Item -ItemType Directory -Path $dir -Force | Out-Null
'@ }
        @{ Name = 'CSV-column relative path (generic runners before 2026-09-16)'; Sink = 'Start-Process'; Code = @'
$exe = Join-Path $PSScriptRoot $item.ExecutablePath
Start-Process -FilePath $exe -Wait
'@ }
        @{ Name = 'module root handed to a local helper (feature modules)'; Sink = 'Resolve-X'; Code = @'
$resolved = Resolve-X -Path $item.Source -ModuleRoot $PSScriptRoot
'@ }
        @{ Name = '.NET file API'; Sink = '[IO.File]::WriteAllText'; Code = @'
[IO.File]::WriteAllText((Join-Path $PSScriptRoot 'out.csv'), 'x')
'@ }
        @{ Name = 'helper returning an unresolved path'; Sink = 'return'; Code = @'
function Get-AssetPath { param($n) return (Join-Path $PSScriptRoot $n) }
'@ }
        @{ Name = 'cross-module path inside the modules tree'; Sink = 'Test-Path'; Code = @'
$other = Join-Path $PSScriptRoot '..\local_user_config\local_user_list.csv'
$ok = Test-Path $other
'@ }
        # ---- idioms that must be accepted ----
        @{ Name = 'Import-ModuleCsv resolves internally'; Sink = $null; Code = @'
$csvPath = Join-Path $PSScriptRoot 'x_list.csv'
$rows = Import-ModuleCsv -Path $csvPath -FilterEnabled
'@ }
        @{ Name = 'resolved, then tested'; Sink = $null; Code = @'
$p = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot 'x_list.csv')
if (Test-Path $p) { }
'@ }
        @{ Name = 'reassigned through the resolver before use'; Sink = $null; Code = @'
$p = Join-Path $PSScriptRoot 'x_list.csv'
$p = Resolve-ModuleDataPath -Path $p
$ok = Test-Path $p
'@ }
        @{ Name = 'Get-ModuleDataFiles enumeration'; Sink = $null; Code = @'
$csvFiles = @(Get-ModuleDataFiles -Directory $PSScriptRoot -Filter "x_list*.csv")
'@ }
        @{ Name = 'resolved folder, child path tested'; Sink = $null; Code = @'
$xmlDir = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot 'xml')
$ok = Test-Path (Join-Path $xmlDir 'a.xml')
'@ }
        @{ Name = '-ForWrite destination, then written'; Sink = $null; Code = @'
$root = Resolve-ModuleDataPath -Path (Join-Path $PSScriptRoot 'backup') -ForWrite
New-Item -ItemType Directory -Path (Join-Path $root $timestamp) -Force | Out-Null
'@ }
        @{ Name = 'framework script dot-sourced'; Sink = $null; Code = @'
. (Join-Path $PSScriptRoot "lib\PolFile.ps1")
'@ }
        @{ Name = 'framework file VERSION'; Sink = $null; Code = @'
$v = Get-Content -Path (Join-Path $PSScriptRoot 'VERSION') -Raw
'@ }
        @{ Name = 'outside the modules tree (fabriq root)'; Sink = $null; Code = @'
$targetDir = Join-Path $PSScriptRoot "..\..\..\evidence\pc_information\$folderName"
New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
'@ }
        @{ Name = 'display only'; Sink = $null; Code = @'
$csvPath = Join-Path $PSScriptRoot 'x_list.csv'
Show-Info "CSV: $csvPath"
'@ }
    )
}

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    . "$PSScriptRoot\..\_helpers\module_data_path_scan.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot

    # Reviewed exceptions. Text is the first line of the consuming statement as
    # the scanner reports it. Helper = a local function in that file that must
    # itself resolve the path (checked below), so the exception stays honest.
    $script:Allowlist = @(
        @{ File   = 'modules/standard/windows_feature_config/windows_feature_config.ps1'
           Text   = 'Resolve-FeatureSourcePath -Path $item.Source -ModuleRoot $PSScriptRoot'
           Helper = 'Resolve-FeatureSourcePath'
           Reason = 'module-relative Source is resolved inside the helper (absolute / UNC Source passes through)' }
        @{ File   = 'modules/extended/server_feature_config/server_feature_config.ps1'
           Text   = 'Resolve-FeatureSourcePath -Path $item.Source -ModuleRoot $PSScriptRoot'
           Helper = 'Resolve-FeatureSourcePath'
           Reason = 'same helper as windows_feature_config' }
    )

    $targets = @(Get-ChildItem -LiteralPath (Join-Path $script:RepoRoot 'modules') -Recurse -Filter '*.ps1' -File)
    $targets += Get-Item -LiteralPath (Join-Path $script:RepoRoot 'dev\template\_template_script.ps1')
    $script:ScannedCount = $targets.Count

    $script:Findings = @()
    foreach ($f in $targets) {
        $rel = $f.FullName.Substring($script:RepoRoot.TrimEnd('\').Length + 1).Replace('\', '/')
        foreach ($hit in @(Find-UnresolvedModuleDataPath -Path $f.FullName)) {
            $script:Findings += [PSCustomObject]@{ File = $rel; Line = $hit.Line; Sink = $hit.Sink; Text = $hit.Text }
        }
    }

    function Test-MdpAllowed {
        param($Finding)
        foreach ($a in $script:Allowlist) {
            if ($a.File -eq $Finding.File -and $a.Text -eq $Finding.Text) { return $true }
        }
        return $false
    }
}

Describe 'Module data path scanner (self-check)' {
    It 'handles: <Name>' -ForEach $script:ScannerCases {
        $hits = @(Find-UnresolvedModuleDataPath -Source $Code)
        if ($null -eq $Sink) {
            ($hits | ForEach-Object { "L$($_.Line) [$($_.Sink)] $($_.Text)" }) | Should -BeNullOrEmpty
        }
        else {
            @($hits | ForEach-Object { $_.Sink }) | Should -Contain $Sink
        }
    }
}

Describe 'Module data paths go through the overlay resolver' {
    It 'scans every module script and the module template' {
        $script:ScannedCount | Should -BeGreaterThan 80
    }

    It 'has no unresolved module data path outside the reviewed allowlist' {
        $unexpected = @($script:Findings | Where-Object { -not (Test-MdpAllowed $_) } |
            ForEach-Object { "$($_.File):$($_.Line) [$($_.Sink)] $($_.Text)" })
        # Fix: wrap the path in Resolve-ModuleDataPath (read: file or folder,
        # write: -ForWrite) or enumerate with Get-ModuleDataFiles. Only a
        # reviewed exception goes to the allowlist above, with its reason.
        $unexpected | Should -BeNullOrEmpty
    }

    It 'keeps no stale allowlist entries' {
        $stale = @($script:Allowlist | Where-Object {
            $a = $_
            -not ($script:Findings | Where-Object { $_.File -eq $a.File -and $_.Text -eq $a.Text })
        } | ForEach-Object { "$($_.File): $($_.Text)" })
        $stale | Should -BeNullOrEmpty
    }

    It 'allowlisted helpers resolve the path themselves' {
        $broken = @()
        foreach ($a in @($script:Allowlist | Where-Object { $_.Helper })) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot ($a.File.Replace('/', '\'))), [ref]$tokens, [ref]$errors)
            $helperName = $a.Helper
            $fn = $ast.FindAll({ param($n)
                $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $helperName }, $true) |
                Select-Object -First 1
            $calls = if ($fn) {
                @($fn.FindAll({ param($n)
                    $n -is [System.Management.Automation.Language.CommandAst] -and
                    $n.GetCommandName() -in @('Resolve-ModuleDataPath', 'Get-ModuleDataFiles') }, $true))
            } else { @() }
            if ($calls.Count -eq 0) { $broken += "$($a.File): $helperName" }
        }
        $broken | Should -BeNullOrEmpty
    }
}
