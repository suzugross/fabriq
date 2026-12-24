# ========================================
# Pester v5 unit tests for autologon_config's cleanup marker
# ========================================
# Script : modules/standard/autologon_config/autologon_config.ps1
# Run    : powershell.exe -File ./dev/run_tests.ps1
#
# The kernel removes the plaintext password only when the marker says that
# this module wrote it. Pinned here: the marker is written before anything
# else, nothing is configured without it, and the kernel looks for the same
# name. The whole module runs against an in-memory Winlogon key.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'kernel\common.ps1')
    $script:ModuleScript = Join-Path $script:RepoRoot 'modules\standard\autologon_config\autologon_config.ps1'

    # ---- SAFETY: throwing stubs under the Pester mocks -----------------
    # The code under test writes HKLM Winlogon. A dropped mock must fail
    # loudly instead of reaching the registry of the machine running the
    # tests. Do not remove the stubs.
    function Get-ItemProperty    { [CmdletBinding()] param($Path, $Name) throw 'SAFETY STUB: Get-ItemProperty called without a Pester mock' }
    function Set-ItemProperty    { [CmdletBinding()] param($Path, $Name, $Value, $Type, [switch]$Force) throw 'SAFETY STUB: Set-ItemProperty called without a Pester mock' }
    function Remove-ItemProperty { [CmdletBinding()] param($Path, $Name, [switch]$Force) throw 'SAFETY STUB: Remove-ItemProperty called without a Pester mock' }
    # --------------------------------------------------------------------

    # In-memory Winlogon key. One shared object, read WITHOUT a scope prefix:
    # inside a module script $script: would mean that script's own scope.
    # $Fake.Locked lists values that refuse every
    # change; $Fake.Writes logs the value names in write order.
    $script:Fake = @{ Reg = @{}; Locked = @(); Writes = @(); ReadFails = $false }
    function Initialize-FakeWinlogon {
        param([hashtable]$Values = @{}, [string[]]$Locked = @())
        $Fake.Reg = @{} + $Values
        $Fake.Locked = $Locked
        $Fake.Writes = @()
        $Fake.ReadFails = $false
    }
}

Describe 'autologon_config cleanup marker' {

    BeforeEach {
        Mock Get-ItemProperty {
            if ($Fake.ReadFails) { throw 'read denied' }
            if ($Name -and -not $Fake.Reg.ContainsKey($Name)) { return $null }
            return [PSCustomObject]$Fake.Reg
        }
        Mock Set-ItemProperty {
            if ($Fake.Locked -contains $Name) { throw 'write denied' }
            $Fake.Writes += $Name
            $Fake.Reg[$Name] = $Value
        }
        Mock Remove-ItemProperty {
            if ($Fake.Locked -contains $Name) { throw 'delete denied' }
            if (-not $Fake.Reg.ContainsKey($Name)) {
                # Non-terminating in the real cmdlet: only -ErrorAction Stop throws
                if ("$($PesterBoundParameters['ErrorAction'])" -eq 'Stop') { throw 'value not found' }
                return
            }
            $Fake.Reg.Remove($Name)
        }
        Mock Show-Info { }
        Mock Show-Success { }
        Mock Show-Warning { }
        Mock Show-Error { }
        Mock Show-Skip { }
        Mock Confirm-ModuleExecution { $null }
        Mock Import-ModuleCsv {
            [PSCustomObject]@{ Enabled = '1'; No = '1'; User = 'user01'; Password = 'dummy'; Domain = ''; Description = '' }
        }
        $script:SavedUser = $env:FABRIQ_AUTOLOGON_USER
        $env:FABRIQ_AUTOLOGON_USER = 'user01'
    }

    AfterEach { $env:FABRIQ_AUTOLOGON_USER = $script:SavedUser }

    It 'writes the marker first and verifies it' {
        Initialize-FakeWinlogon
        $result = & $script:ModuleScript
        $result.Status   | Should -Be 'Success'
        $result.Verified | Should -BeTrue
        $Fake.Writes[0] | Should -Be 'FabriqAutoLogon'
        $Fake.Reg['FabriqAutoLogon'] | Should -Be '1'
        $Fake.Reg['AutoLogonCount']  | Should -Be 1
    }

    It 'configures nothing when the marker cannot be written' {
        Initialize-FakeWinlogon -Locked @('FabriqAutoLogon')
        $result = & $script:ModuleScript
        $result.Status | Should -Be 'Error'
        $Fake.Reg.Count | Should -Be 0
    }

    It 'skips a second run' {
        Initialize-FakeWinlogon
        $null = & $script:ModuleScript
        $Fake.Writes = @()
        (& $script:ModuleScript).Status | Should -Be 'Skipped'
        $Fake.Writes.Count | Should -Be 0
    }

    It 'does not skip matching values that carry no marker' {
        Initialize-FakeWinlogon -Values @{
            AutoAdminLogon = '1'; DefaultUserName = 'user01'; DefaultPassword = 'dummy'; AutoLogonCount = 1
        }
        (& $script:ModuleScript).Status | Should -Be 'Success'
        $Fake.Reg['FabriqAutoLogon'] | Should -Be '1'
    }

    It 'what the module writes, the kernel cleanup removes (same marker name)' {
        Initialize-FakeWinlogon
        $null = & $script:ModuleScript
        $Fake.Reg['DefaultPassword'] | Should -Be 'dummy'
        Clear-FabriqAutoLogon
        $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
        $Fake.Reg.ContainsKey('FabriqAutoLogon') | Should -BeFalse
    }
}
