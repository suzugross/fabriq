# ========================================
# Pester v5 tests: storeapp_config removes apps for all users
# ========================================
# Target   : modules/standard/storeapp_config/storeapp_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe in which the
# four Appx cmdlets are functions that work on a list in memory. The child
# also has no module path and no module auto-loading, so a cmdlet without a
# stub is "not recognized" there instead of reaching the apps on this PC.
# The first test checks that.
#
# The stubs behave like the real cmdlets where the module depends on it:
# without -AllUsers only the signed-in user's packages come back, without
# -PackageTypeFilter there are no bundles, and removing a bundle also
# removes its main package.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that Status is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = @(foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    })

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
$env:PSModulePath = ''
$PSModuleAutoLoadingPreference = 'None'
'@

    $script:Stubs = @'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Calls = New-Object System.Collections.ArrayList
$global:Packages = @()
$global:Provisioned = @()
# Hooks a test can replace. A removal hook that returns $false suppresses
# the normal effect of the removal.
$global:OnQuery = { param($Name) }
$global:OnProvisionedQuery = { }
$global:OnRemove = { param($FullName) $true }
$global:OnRemoveProvisioned = { param($PackageName) $true }

function New-User {
    param([string]$Username, [string]$Sid = "S-1-5-21-$Username", [string]$State = 'Installed')
    [PSCustomObject]@{ InstallState = $State; UserSecurityId = [PSCustomObject]@{ Username = $Username; Sid = $Sid } }
}
function New-Package {
    param([string]$Name, [object[]]$Users, [switch]$Bundle, [string]$Version = '1.0')
    $kind = if ($Bundle) { '~' } else { 'x64' }
    $global:Packages += [PSCustomObject]@{
        Name = $Name; IsBundle = [bool]$Bundle; PackageUserInformation = $Users
        PackageFullName = "${Name}_${Version}_${kind}"
    }
}
function New-Provisioned {
    param([string]$Name, [string]$Version = '1.0')
    $global:Provisioned += [PSCustomObject]@{ DisplayName = $Name; PackageName = "prov_${Name}_${Version}" }
}

function Get-AppxPackage {
    [CmdletBinding()]
    param([string]$Name, [switch]$AllUsers, [string[]]$PackageTypeFilter)
    & $global:OnQuery $Name
    foreach ($p in $global:Packages) {
        if ($p.Name -notlike $Name) { continue }
        if ($p.IsBundle -and $PackageTypeFilter -notcontains 'Bundle') { continue }
        if (-not $AllUsers -and @($p.PackageUserInformation | Where-Object { $_.UserSecurityId.Username -eq 'me' }).Count -eq 0) { continue }
        $p
    }
}
function Remove-AppxPackage {
    [CmdletBinding()]
    param([string]$Package, [switch]$AllUsers)
    [void]$global:Calls.Add("remove $Package AllUsers=$AllUsers")
    if (-not (& $global:OnRemove $Package)) { return }
    $target = @($global:Packages | Where-Object { $_.PackageFullName -eq $Package })[0]
    if (-not $target) { throw "package not found: $Package" }
    $global:Packages = @($global:Packages | Where-Object {
        $_.PackageFullName -ne $Package -and -not ($target.IsBundle -and $_.Name -eq $target.Name)
    })
}
function Get-AppxProvisionedPackage {
    [CmdletBinding()]
    param([switch]$Online)
    & $global:OnProvisionedQuery
    $global:Provisioned
}
function Remove-AppxProvisionedPackage {
    [CmdletBinding()]
    param([switch]$Online, [string]$PackageName)
    [void]$global:Calls.Add("deprovision $PackageName")
    if (-not (& $global:OnRemoveProvisioned $PackageName)) { return }
    $global:Provisioned = @($global:Provisioned | Where-Object { $_.PackageName -ne $PackageName })
    [PSCustomObject]@{ Online = $true }
}
'@

    $script:Run = @'
$out = @(& $ModuleScript)
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Calls       = @($global:Calls)
    Provisioned = @($global:Provisioned | ForEach-Object { $_.PackageName })
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module against the PC described by $Setup; $Apps are the
    # AppNames in storeapp_list.csv.
    function Invoke-StoreAppConfig {
        param([string[]]$Apps, [scriptblock]$Setup)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\storeapp_config\storeapp_config.ps1') -Destination $dir
        $no = 0
        $rows = @('No,AppName,Enabled,Description,Segment') + @($Apps | ForEach-Object { $no += 10; "$no,$_,1,Desc $_," })
        Set-Content -LiteralPath (Join-Path $dir 'storeapp_list.csv') -Value $rows -Encoding Ascii
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'storeapp_config.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }
}

Describe 'storeapp_config test isolation' {

    It 'cannot reach the real Appx cmdlets, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Get-AppxPackage', 'Remove-AppxPackage', 'Get-AppxProvisionedPackage', 'Remove-AppxProvisionedPackage',
                  'Appx\Remove-AppxPackage', 'Dism\Remove-AppxProvisionedPackage') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 6
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'storeapp_config removal for all users' {

    It 'removes an app that only another user has' {
        $r = Invoke-StoreAppConfig -Apps 'MSTeams' -Setup {
            New-Package MSTeams (New-User other)
            New-Provisioned MSTeams
        }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 0'
        $r.Verified | Should -BeTrue
        $r.OutputCount | Should -Be 1
        $r.Calls | Should -Be @('remove MSTeams_1.0_x64 AllUsers=True', 'deprovision prov_MSTeams_1.0')
    }

    It 'removes the bundle and leaves the main package to it' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User me) -Version 1.0
            New-Package App (New-User me) -Version 2.0 -Bundle
        }
        $r.Status | Should -Be 'Success'
        $r.Calls | Should -Be @('remove App_2.0_~ AllUsers=True')
    }

    It 'removes the main package itself when it outlives the bundle' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User me) -Version 1.0
            New-Package App (New-User me) -Version 2.0 -Bundle
            $global:OnRemove = {
                param($FullName)
                if ($FullName -notlike '*~') { return $true }
                $global:Packages = @($global:Packages | Where-Object { -not $_.IsBundle })
                return $false
            }
        }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 0'
        $r.Calls | Should -Be @('remove App_2.0_~ AllUsers=True', 'remove App_1.0_x64 AllUsers=True')
    }

    It 'succeeds when the removal throws but the app is gone' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User me)
            New-Provisioned App
            $global:OnRemove = { $global:Packages = @(); throw 'boom 0x80073CF1' }
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Screen | Should -Match 'boom 0x80073CF1'
        $r.Provisioned | Should -BeNullOrEmpty
    }

    It 'reports the users and keeps the provisioned copy when the app stays without an error' {
        $r = Invoke-StoreAppConfig -Apps 'MSTeams' -Setup {
            New-Package MSTeams (New-User user1), (New-User user2)
            New-Package MSTeams (New-User user1) -Bundle
            New-Provisioned MSTeams
            $global:OnRemove = { $false }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Be 'Success: 0, Skip: 0, Fail: 1 Remaining: MSTeams (user1, user2), MSTeams (provisioned)'
        $r.Screen | Should -Match ([regex]::Escape('[ERROR] Remaining: MSTeams (user1, user2)'))
        $r.Provisioned | Should -Be 'prov_MSTeams_1.0'
        @($r.Calls -like 'deprovision*').Count | Should -Be 0
    }

    It 'shows the SID when the user has no name' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User '' -Sid 'S-1-5-21-9-1001')
            $global:OnRemove = { $false }
        }
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match ([regex]::Escape('Remaining: App (S-1-5-21-9-1001)'))
    }

    It 'counts a paused package as installed' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup { New-Package App (New-User me -State Paused) }
        $r.Status | Should -Be 'Success'
        $r.Calls.Count | Should -Be 1
    }

    It 'fails when the installed packages cannot be queried' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Provisioned App
            $global:OnQuery = { throw 'access denied' }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Be 'Success: 0, Skip: 0, Fail: 1 Could not verify: App'
        $r.Calls | Should -BeNullOrEmpty
    }

    It 'treats a non-terminating query error as a failure too' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            $global:OnProvisionedQuery = { Write-Error 'DISM is busy' -ErrorAction $ErrorActionPreference }
        }
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
    }

    It 'fails when only the query of the verification fails' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User me)
            $global:QueryCount = 0
            $global:OnQuery = { $global:QueryCount++; if ($global:QueryCount -ge 3) { throw 'late failure' } }
        }
        $r.Calls.Count | Should -Be 1
        $r.Status | Should -Be 'Error'
        $r.Verified | Should -BeFalse
    }

    It 'does not count a package that is only staged' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup { New-Package App (New-User '' -Sid 'S-1-5-18' -State Staged) }
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
        $r.Calls | Should -BeNullOrEmpty
    }

    It 'removes every provisioned package of an app no user has' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Provisioned App -Version 1.0
            New-Provisioned App -Version 2.0
            New-Provisioned Other
        }
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 0'
        $r.Calls | Should -Be @('deprovision prov_App_1.0', 'deprovision prov_App_2.0')
        $r.Provisioned | Should -Be 'prov_Other_1.0'
    }

    It 'names a provisioned package that cannot be removed' {
        $r = Invoke-StoreAppConfig -Apps 'App' -Setup {
            New-Package App (New-User me)
            New-Provisioned App
            $global:OnRemoveProvisioned = { throw 'in use' }
        }
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Be 'Success: 0, Skip: 0, Fail: 1 Remaining: App (provisioned)'
    }

    It 'is skipped when nothing is there' {
        $r = Invoke-StoreAppConfig -Apps 'App', 'App2' -Setup { }
        $r.Status | Should -Be 'Skipped'
        $r.Message | Should -Be 'Success: 0, Skip: 2, Fail: 0'
        $r.Verified | Should -BeTrue
    }

    It 'counts each app once in a mixed run' {
        $r = Invoke-StoreAppConfig -Apps 'Good', 'Bad', 'Absent' -Setup {
            New-Package Good (New-User me)
            New-Provisioned Good
            New-Package Bad (New-User other)
            New-Provisioned Bad
            $global:OnRemove = { param($FullName) if ($FullName -like 'Bad*') { throw 'nope' }; $true }
        }
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -BeFalse
        $r.Message | Should -Be 'Success: 1, Skip: 1, Fail: 1 Remaining: Bad (other), Bad (provisioned)'
        $r.Provisioned | Should -Be 'prov_Bad_1.0'
    }
}
