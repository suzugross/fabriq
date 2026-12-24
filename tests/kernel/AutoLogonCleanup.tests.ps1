# ========================================
# Pester v5 unit tests for the one-time AutoLogon cleanup
# ========================================
# Functions: kernel/common.ps1 :: Remove-WinlogonAutoLogon,
#            Clear-FabriqAutoLogon, Complete-ProfileExecution (Step 0)
#            kernel/main.ps1   :: Clear-WindowsUpdateAutoLogon and the
#            places that call the cleanup
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Pins: the plaintext DefaultPassword that autologon_config writes is gone
# after a profile is completed; values without the ownership marker are
# never touched; "removed" is only reported after a read-back; a failed
# cleanup neither stops the completion nor goes unrecorded.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'kernel\common.ps1')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Clear-WindowsUpdateAutoLogon')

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

    function New-ArmedValues {
        param($Count = 1, [switch]$NoCount, [switch]$NoMarker)
        $v = @{ AutoAdminLogon = '1'; DefaultUserName = 'user01'; DefaultPassword = 'dummy' }
        if (-not $NoCount)  { $v['AutoLogonCount'] = $Count }
        if (-not $NoMarker) { $v['FabriqAutoLogon'] = '1' }
        return $v
    }
}

Describe 'One-time AutoLogon cleanup' {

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
        Mock Add-ExecutionResult { }
        Mock Write-ExecutionHistory { $true }
    }

    Context 'Clear-FabriqAutoLogon (completion / new session)' {

        It 'removes a <Name> logon and its marker, and keeps the user name' -ForEach @(
            @{ Name = 'used (count 0)';      Values = @{ Count = 0 } }
            @{ Name = 'used (count absent)'; Values = @{ NoCount = $true } }
            @{ Name = 'still armed';         Values = @{ Count = 1 } }
        ) {
            $values = $Values
            Initialize-FakeWinlogon -Values (New-ArmedValues @values)

            Clear-FabriqAutoLogon

            $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
            $Fake.Reg.ContainsKey('AutoLogonCount')  | Should -BeFalse
            $Fake.Reg.ContainsKey('FabriqAutoLogon') | Should -BeFalse
            $Fake.Reg['AutoAdminLogon']  | Should -Be '0'
            $Fake.Reg['DefaultUserName'] | Should -Be 'user01'
            Should -Invoke Show-Success -Exactly -Times 1
        }

        It 'says so when the removed logon had not been used' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -Count 1)
            Clear-FabriqAutoLogon
            Should -Invoke Show-Warning -Exactly -Times 1 -ParameterFilter { $Message -match 'not been used' }
        }

        It 'never touches an autologon without the marker' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -NoCount -NoMarker)

            Clear-FabriqAutoLogon -RecordFailure

            $Fake.Reg['DefaultPassword'] | Should -Be 'dummy'
            $Fake.Reg['AutoAdminLogon']  | Should -Be '1'
            Should -Invoke Set-ItemProperty -Exactly -Times 0
            Should -Invoke Remove-ItemProperty -Exactly -Times 0
            Should -Invoke Show-Info -Exactly -Times 1
        }

        It 'warns, records an Error and keeps the marker when the password stays' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -Count 0) -Locked @('DefaultPassword')

            Clear-FabriqAutoLogon -RecordFailure

            $Fake.Reg.ContainsKey('FabriqAutoLogon') | Should -BeTrue
            Should -Invoke Show-Success -Exactly -Times 0
            Should -Invoke Show-Warning -Exactly -Times 1 -ParameterFilter {
                $Message -match 'DefaultPassword' -and $Message -notmatch 'dummy'
            }
            Should -Invoke Write-ExecutionHistory -Exactly -Times 1 -ParameterFilter { $Status -eq 'Error' }

            # The next opportunity finishes the job.
            $Fake.Locked = @()
            Clear-FabriqAutoLogon
            $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
            $Fake.Reg.ContainsKey('FabriqAutoLogon') | Should -BeFalse
        }

        It 'does not throw when the key cannot be read, and records an Error' {
            Initialize-FakeWinlogon
            $Fake.ReadFails = $true
            { Clear-FabriqAutoLogon -RecordFailure } | Should -Not -Throw
            Should -Invoke Write-ExecutionHistory -Exactly -Times 1 -ParameterFilter { $Status -eq 'Error' }
        }
    }

    Context 'Clear-FabriqAutoLogon -ConsumedOnly (startup / dashboard closed)' {

        It 'removes a used logon (count <Count>)' -ForEach @(@{ Count = 0 }, @{ Count = $null }) {
            $values = if ($null -eq $Count) { New-ArmedValues -NoCount } else { New-ArmedValues -Count $Count }
            Initialize-FakeWinlogon -Values $values
            Clear-FabriqAutoLogon -ConsumedOnly
            $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
        }

        It 'keeps a logon that is still armed for the restart to come' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -Count 1)
            Clear-FabriqAutoLogon -ConsumedOnly
            $Fake.Reg['DefaultPassword'] | Should -Be 'dummy'
            $Fake.Reg['FabriqAutoLogon'] | Should -Be '1'
            Should -Invoke Set-ItemProperty -Exactly -Times 0
        }

        It 'is silent when there is nothing of ours' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -NoMarker)
            Clear-FabriqAutoLogon -ConsumedOnly
            $Fake.Reg['DefaultPassword'] | Should -Be 'dummy'
            Should -Invoke Show-Info -Exactly -Times 0
        }
    }

    Context 'Clear-WindowsUpdateAutoLogon' {

        It 'clears without the marker (the WU loop owns what it wrote)' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -Count 10 -NoMarker)
            Clear-WindowsUpdateAutoLogon
            $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
            Should -Invoke Show-Info -Exactly -Times 1 -ParameterFilter { $Message -match 'cleared' }
        }

        It 'takes a marker of autologon_config along' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -Count 10)
            Clear-WindowsUpdateAutoLogon
            $Fake.Reg.ContainsKey('FabriqAutoLogon') | Should -BeFalse
        }

        It 'does not report "cleared" when the password stays' {
            Initialize-FakeWinlogon -Values (New-ArmedValues -NoMarker) -Locked @('DefaultPassword')
            Clear-WindowsUpdateAutoLogon
            Should -Invoke Show-Info -Exactly -Times 0
            Should -Invoke Show-Warning -Exactly -Times 1 -ParameterFilter { $Message -match 'DefaultPassword' }
        }
    }
}

Describe 'Complete-ProfileExecution removes the AutoLogon first' {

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
        $script:Calls = @()
        Mock Write-KernelTelemetryEvent { }
        Mock Add-ExecutionResult { }
        Mock Write-ExecutionHistory { $script:Calls += 'record'; $true }
        Mock Export-ExecutionHistory { $script:Calls += 'export'; $null }
        Mock Export-HtmlChecklist { 'C:\fake\checklist.html' }
        # No log_uploader / view_report below TestDrive
        Push-Location $TestDrive
    }

    AfterEach {
        Pop-Location
        $global:FabriqLastProfileName = $null
        $global:FabriqLastProfilePath = $null
        $global:FabriqLastProfileModules = $null
    }

    It '<Mode>: the password is gone and the checklist is returned' -ForEach @(@{ Mode = 'Auto' }, @{ Mode = 'Manual' }) {
        Initialize-FakeWinlogon -Values (New-ArmedValues -Count 1)
        $ret = Complete-ProfileExecution -ProfileName 'P' -ProfilePath 'p.csv' -DefinedModules @('m') -Mode $Mode
        $ret | Should -Be 'C:\fake\checklist.html'
        $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
    }

    It 'a failed cleanup is recorded before the history export and does not stop the completion' {
        Initialize-FakeWinlogon -Values (New-ArmedValues) -Locked @('DefaultPassword')
        $ret = Complete-ProfileExecution -ProfileName 'P' -ProfilePath 'p.csv' -DefinedModules @('m')
        $ret | Should -Be 'C:\fake\checklist.html'
        $script:Calls | Should -Be @('record', 'export')
    }

    It 'a failure in a later step does not keep the password' {
        Initialize-FakeWinlogon -Values (New-ArmedValues)
        Mock Export-HtmlChecklist { throw 'disk full' }
        { Complete-ProfileExecution -ProfileName 'P' -ProfilePath 'p.csv' -DefinedModules @('m') } | Should -Throw
        $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
    }

    It 'an emptied profile still gets the cleanup' {
        Initialize-FakeWinlogon -Values (New-ArmedValues)
        $null = Complete-ProfileExecution -ProfileName 'P' -ProfilePath 'p.csv' -DefinedModules @()
        $Fake.Reg.ContainsKey('DefaultPassword') | Should -BeFalse
    }
}

Describe 'Where the cleanup is called (static)' {

    BeforeAll {
        $script:MainText = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'kernel\main.ps1') -Raw
    }

    It 'startup: after the WU loop, before the resume decision, used logons only' {
        $wu     = $script:MainText.IndexOf('if (Test-Path $wuStatePath) {', $script:MainText.IndexOf('# Resume Detection'))
        $clean  = $script:MainText.IndexOf('Clear-FabriqAutoLogon -ConsumedOnly', $wu)
        $resume = $script:MainText.IndexOf('$isFlexResuming = $false', $wu)
        $wu    | Should -BeGreaterThan 0
        $clean | Should -BeGreaterThan $wu
        $clean | Should -BeLessThan $resume
    }

    It 'leaving the FlexProfile dashboard: used logons only' {
        (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-FlexProfileLoop').ToString() |
            Should -Match 'Clear-FabriqAutoLogon -ConsumedOnly\s*\}\s*$'
    }

    It 'Reset-FabriqState removes it regardless of use' {
        (Get-Command Reset-FabriqState).ScriptBlock.ToString() | Should -Match 'Clear-FabriqAutoLogon\s*\r?\n'
    }
}
