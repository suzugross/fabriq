# ========================================
# Pester v5 unit tests for HostGroup (profile rows limited to some hosts)
# ========================================
# Functions: kernel/common.ps1 :: Get-FabriqHostGroupVerdict /
#            Test-FabriqRowNotApplicable / Test-FabriqProfileHostGroup /
#            Resolve-ProfileModules / Save-ResumeState /
#            Restore-HostEnvironment / Reset-FabriqState / Export-HtmlChecklist
#            kernel/main.ps1 :: Set-SelectedHostEnvironment /
#            Invoke-BatchExecution / Invoke-FlexProfileLoop / resume blocks
#            apps/fabriq_operator :: Get-FlexModuleStateMap
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Pins: a row for other hosts never runs, a row that cannot be judged
# neither runs nor disappears, and CSV files without the column behave as
# before.
#
# SAFETY: throwing stubs sit under the mocks (see FlexPendingFinalize).
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    . "$PSScriptRoot\..\_helpers\test_csv.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'kernel\common.ps1')
    . (Join-Path $script:RepoRoot 'apps\fabriq_operator\lib\flex_dashboard.ps1')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Set-SelectedHostEnvironment')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-BatchExecution')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-FlexProfileLoop')

    # ---- SAFETY STUBS -------------------------------------------------
    function Invoke-CountdownRestart   { throw 'SAFETY STUB: Invoke-CountdownRestart called without a Pester mock' }
    function Restart-Computer          { throw 'SAFETY STUB: Restart-Computer called without a Pester mock' }
    function Register-FabriqRunOnce    { throw 'SAFETY STUB: Register-FabriqRunOnce called without a Pester mock' }
    function Clear-FabriqAutoLogon     { param([switch]$ConsumedOnly) throw 'SAFETY STUB: Clear-FabriqAutoLogon called without a Pester mock' }
    function Capture-ScreenEvidence    { throw 'SAFETY STUB: Capture-ScreenEvidence called without a Pester mock' }
    function Complete-ProfileExecution { throw 'SAFETY STUB: Complete-ProfileExecution called without a Pester mock' }
    # --------------------------------------------------------------------

    $script:EnvNames = @(Get-ChildItem env: | Where-Object { $_.Name -like 'SELECTED_*' } | ForEach-Object { $_.Name }) +
        @('SELECTED_HOST_GROUP', 'FABRIQ_HOST_GROUP_COLUMN', 'SELECTED_KANRI_NO', 'SELECTED_NEW_PCNAME') | Sort-Object -Unique
    $script:SavedEnv = @{}
    foreach ($n in $script:EnvNames) { $script:SavedEnv[$n] = [Environment]::GetEnvironmentVariable($n) }

    $script:Columns = @('Order', 'ScriptPath', 'Enabled', 'Description', 'Segment', 'HostGroup')
    $script:AllModules = @(
        (New-MockModule -RelativePath 'standard\app\app.ps1' -MenuName 'App'),
        (New-MockModule -RelativePath 'standard\reg\reg.ps1' -MenuName 'Reg'),
        (New-MockModule -RelativePath 'standard\autologon_config\autologon_config.ps1' -MenuName 'AutoLogon')
    )

    # Selects a host the way the kernel does. $null = no HostGroup column.
    function Select-TestHost {
        param($HostGroup)
        $h = [PSCustomObject]@{ AdminID = 'K-1'; NewPCName = 'TEST-PC' }
        if ($null -ne $HostGroup) { $h | Add-Member -NotePropertyName HostGroup -NotePropertyValue $HostGroup }
        Set-SelectedHostEnvironment -SelectedHost $h
    }

    function New-Row {
        param([int]$Order, [string]$HostGroup = '', [string]$MenuName = "Module$Order", [switch]$Restart, [switch]$Gate)
        [PSCustomObject]@{
            Order = $Order; MenuName = $MenuName; Category = 'Test'; RelativePath = ''
            Script = "C:\fake\$Order.ps1"; _IsAsync = $false; _ErrorMode = ''
            _IsRestart = [bool]$Restart; _IsGate = [bool]$Gate; _HostGroup = $HostGroup
        }
    }

    # Writes a profile and remembers it for cleanup.
    function New-Profile {
        param([object[]]$Rows, [string[]]$Columns = $script:Columns)
        $script:TmpProfile = New-TestProfileCsv -Rows $Rows -Columns $Columns
        return $script:TmpProfile
    }
}

AfterAll {
    foreach ($n in $script:EnvNames) { [Environment]::SetEnvironmentVariable($n, $script:SavedEnv[$n], 'Process') }
}

Describe 'HostGroup' {

    BeforeEach {
        $script:TmpProfile = $null
        Mock Show-Info    { }
        Mock Show-Warning { }
        Mock Show-Error   { }
        Mock Show-Skip    { }
        Mock Write-Host   { }
        Mock Write-KernelTelemetryEvent { }
        Select-TestHost -HostGroup $null
    }

    AfterEach { Remove-TestProfileCsv -Path $script:TmpProfile }

    Context 'Judging a row' {

        It 'host "<HostValue>", row "<RowValue>": <Expected>' -ForEach @(
            @{ HostValue = 'GroupA';          RowValue = 'GroupA';        Expected = 'Applies' }
            @{ HostValue = 'GroupA';          RowValue = 'GroupB';        Expected = 'NotApplicable' }
            @{ HostValue = 'GroupA;GroupB';   RowValue = 'GroupB';        Expected = 'Applies' }
            @{ HostValue = ' GroupA ; b ;';   RowValue = ' groupa ';      Expected = 'Applies' }
            @{ HostValue = 'GroupAB';         RowValue = 'GroupA';        Expected = 'NotApplicable' }
            @{ HostValue = 'GroupA';          RowValue = 'Group*';        Expected = 'NotApplicable' }
            @{ HostValue = '';                RowValue = 'GroupA';        Expected = 'NotApplicable' }
            @{ HostValue = '';                RowValue = '';              Expected = 'Applies' }
            @{ HostValue = $null;             RowValue = '';              Expected = 'Applies' }
            @{ HostValue = $null;             RowValue = 'GroupA';        Expected = 'Unknown' }
            @{ HostValue = 'GroupA;GroupB';   RowValue = 'GroupA;GroupB'; Expected = 'Unknown' }
        ) {
            Select-TestHost -HostGroup $HostValue
            Get-FabriqHostGroupVerdict -Module (New-Row -Order 10 -HostGroup $RowValue) | Should -BeExactly $Expected
        }

        It 'does not depend on the culture (Turkish i)' {
            $saved = [System.Threading.Thread]::CurrentThread.CurrentCulture
            try {
                [System.Threading.Thread]::CurrentThread.CurrentCulture = 'tr-TR'
                Select-TestHost -HostGroup 'OFFICE'
                Get-FabriqHostGroupVerdict -Module (New-Row -Order 10 -HostGroup 'office') | Should -BeExactly 'Applies'
            }
            finally { [System.Threading.Thread]::CurrentThread.CurrentCulture = $saved }
        }

        It 'takes ENC: and __SELF__ literally' {
            foreach ($v in 'ENC:abc', '__SELF__') {
                Select-TestHost -HostGroup $v
                $env:SELECTED_HOST_GROUP | Should -BeExactly $v
            }
        }

        It 'a row object without the attribute runs everywhere' {
            Get-FabriqHostGroupVerdict -Module ([PSCustomObject]@{ Order = 10 }) | Should -BeExactly 'Applies'
        }
    }

    Context 'Reading the profile' {

        It 'carries HostGroup on module and AUTO rows, and leaves MenuName alone' {
            $csv = New-Profile -Rows @(
                @{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = ' GroupA ' }
                @{ Order = 20; ScriptPath = '__AUTO_to_user01__'; Enabled = 1; HostGroup = 'GroupB' }
                @{ Order = 30; ScriptPath = 'standard/reg/reg.ps1'; Enabled = 1 }
            )
            $rows = (Resolve-ProfileModules -ProfileCsvPath $csv -AllModules $script:AllModules).ValidModules
            @($rows | ForEach-Object { $_._HostGroup }) | Should -Be @('GroupA', 'GroupB', '')
            @($rows | ForEach-Object { $_.MenuName })   | Should -Be @('App', '[AUTO:user01] AutoLogon', 'Reg')
        }

        It 'a profile without the column applies everywhere and passes the check' {
            $csv = New-Profile -Columns @('Order', 'ScriptPath', 'Enabled') -Rows @(
                @{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1 })
            $rows = @((Resolve-ProfileModules -ProfileCsvPath $csv -AllModules $script:AllModules).ValidModules)
            Get-FabriqHostGroupVerdict -Module $rows[0] | Should -BeExactly 'Applies'
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeTrue
        }
    }

    Context 'Refusing a profile before it starts' {

        It 'a value, but no HostGroup column in hostlist.csv (also on an Enabled=0 row)' -ForEach @(@{ On = 1 }, @{ On = 0 }) {
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = $On; HostGroup = 'GroupA' })
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeFalse
            Should -Invoke Show-Error -Exactly -Times 1
        }

        It 'an empty cell on the host is not a missing column' {
            Select-TestHost -HostGroup ''
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA' })
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeTrue
        }

        It 'several names in one row' {
            Select-TestHost -HostGroup 'GroupA'
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA;GroupB' })
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeFalse
        }

        It 'a value on <_>' -ForEach @('__RESTART__', '__REEXPLORER__', '__GATE__', '__AUTOPILOT__', '__ASYNC__') {
            Select-TestHost -HostGroup 'GroupA'
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = $_; Enabled = 1; HostGroup = 'GroupA' })
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeFalse
        }

        It 'accepts a value on an AUTO row' {
            Select-TestHost -HostGroup 'GroupA'
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = '__AUTO_to_user01__'; Enabled = 1; HostGroup = 'GroupA' })
            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeTrue
        }
    }

    Context 'Batch execution, restart and the dashboard loop' {

        BeforeEach {
            $script:tmpResume = Join-Path $env:TEMP ("fabriq-hg-{0}.json" -f ([guid]::NewGuid().ToString('N')))
            $script:tmpStatus = "$($script:tmpResume).status"
            Set-FabriqTestState -ResumeStatePath $script:tmpResume -SessionID 'hg-test' -StatusFilePath $script:tmpStatus
            $global:FabriqMasterPassphrase = $null
            $global:FabriqEvidenceBasePath = 'C:\test\evidence'
            $global:FabriqUniqueId = 'TEST-UID-001'
            $script:Ran = New-Object System.Collections.ArrayList
            $script:Recorded = New-Object System.Collections.ArrayList

            Mock Show-BatchConfirmation   { $true }
            Mock Restore-ExecutionHistory { }
            Mock Import-ExecutionHistory  { @() }
            Mock Invoke-SafeCommand {
                $null = $script:Ran.Add($OperationName)
                [PSCustomObject]@{ Status = 'Success'; Message = 'ok'; Verified = $null }
            }
            Mock Add-ExecutionResult { $null = $script:Recorded.Add("${Order}:${Status}") }
            Mock Write-ExecutionHistory    { }
            Mock Register-FabriqRunOnce    { $true }
            Mock Invoke-CountdownRestart   { }
            Mock Capture-ScreenEvidence    { }
            Mock Complete-ProfileExecution { }
            Mock Clear-FabriqAutoLogon     { }
            Mock Show-ExecutionSummary     { }
            Mock Start-Sleep               { }
            Mock Wait-KeyPress             { }
            Mock Clear-Host                { }
        }

        AfterEach {
            foreach ($f in $script:tmpResume, $script:tmpStatus, "$($script:tmpStatus).tmp") {
                if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
            }
            $global:AutoPilotMode    = $false
            $global:AutoPilotWaitSec = 3
        }

        It 'records a row for other hosts as Skipped, runs the rest, and a gate stays open' {
            Select-TestHost -HostGroup 'GroupA;GroupC'
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA' })
            Invoke-BatchExecution -ProfilePath $csv -ProfileName 'P' -SelectedModules @(
                (New-Row -Order 10 -HostGroup 'GroupA'), (New-Row -Order 20 -HostGroup 'GroupB'),
                (New-Row -Order 30 -Gate), (New-Row -Order 40), (New-Row -Order 50 -HostGroup 'GroupC'))

            $script:Ran      | Should -Be @('Module10', 'Module40', 'Module50')
            $script:Recorded | Should -Be @('10:Success', '20:Skipped', '40:Success', '50:Success')
        }

        It 'starts nothing when the check fails, and records an Error' {
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA' })
            Invoke-BatchExecution -ProfilePath $csv -ProfileName 'P' -SelectedModules @((New-Row -Order 10 -HostGroup 'GroupA'), (New-Row -Order 20))

            $script:Ran.Count | Should -Be 0
            $script:Recorded  | Should -Be @('0:Error')
            Should -Invoke Complete-ProfileExecution -Exactly -Times 0
        }

        It 'does not run a row it cannot judge when the profile CSV is unreadable' {
            Invoke-BatchExecution -ProfilePath 'C:\no\such\profile.csv' -ProfileName 'P' -SelectedModules @((New-Row -Order 10 -HostGroup 'GroupA'), (New-Row -Order 20))
            $script:Ran      | Should -Be @('Module20')
            $script:Recorded | Should -Be @('10:Error', '20:Success')
        }

        It 'judges the rows after a restart like before it (host value "<HostValue>")' -ForEach @(
            @{ HostValue = 'GroupA'; Expected = 'Applies' }
            @{ HostValue = 'GroupB'; Expected = 'NotApplicable' }
            @{ HostValue = '';       Expected = 'NotApplicable' }
        ) {
            Select-TestHost -HostGroup $HostValue
            $csv = New-Profile -Rows @(@{ Order = 20; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA' })
            Invoke-BatchExecution -ProfilePath $csv -ProfileName 'P' -SelectedModules @((New-Row -Order 10 -Restart), (New-Row -Order 20 -HostGroup 'GroupA'))
            Should -Invoke Invoke-CountdownRestart -Exactly -Times 1

            # The next process starts without the variables.
            $env:SELECTED_HOST_GROUP = $null
            $env:FABRIQ_HOST_GROUP_COLUMN = $null
            Restore-HostEnvironment -HostEnv (Load-ResumeState).HostEnvironment

            Test-FabriqProfileHostGroup -ProfilePath $csv | Should -BeTrue
            Get-FabriqHostGroupVerdict -Module (New-Row -Order 20 -HostGroup 'GroupA') | Should -BeExactly $Expected
        }

        It 'the dashboard does not open a refused profile, and keeps the resume file' {
            $csv = New-Profile -Rows @(@{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = 'GroupA' })
            Set-Content -LiteralPath $script:tmpResume -Value '{}'
            Mock Show-FlexDashboard { throw 'must not open' }
            Invoke-FlexProfileLoop -ProfilePath $csv -ProfileName 'P' -AllModules $script:AllModules
            Should -Invoke Show-FlexDashboard -Exactly -Times 0
            Should -Invoke Wait-KeyPress -Exactly -Times 1
            Test-Path -LiteralPath $script:tmpResume | Should -BeTrue
        }

        It '<Mode> resume from a 3.8.0 state file: usesHostGroup=<Uses> -> batches <Batches>' -ForEach @(
            @{ Mode = 'Linear'; Uses = $true;  Batches = 0 }
            @{ Mode = 'Linear'; Uses = $false; Batches = 1 }
            @{ Mode = 'Flex';   Uses = $true;  Batches = 0 }
            @{ Mode = 'Flex';   Uses = $false; Batches = 1 }
        ) {
            $group = if ($Uses) { 'GroupA' } else { '' }
            $csv = New-Profile -Rows @(@{ Order = 20; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = $group })
            @{
                ProfilePath = $csv; ProfileName = 'P'; ResumeAfterOrder = 10; AutoPilot = $true
                CompletedModules = @(); SelectedOrders = @(10, 20); ProfileStartTime = (Get-Date).ToString('o')
                HostEnvironment = @{ SELECTED_KANRI_NO = 'K-1'; SELECTED_NEW_PCNAME = 'TEST-PC' }
            } | ConvertTo-Json -Depth 5 | Out-File -FilePath $script:tmpResume -Encoding UTF8
            $resumeState = Load-ResumeState
            Restore-HostEnvironment -HostEnv $resumeState.HostEnvironment
            $isResuming = $true; $isFlexResuming = ($Mode -eq 'Flex'); $flexAutoContinue = $true
            $allModules = $script:AllModules
            Mock Invoke-BatchExecution { }
            Mock Invoke-FlexProfileLoop { }

            $tokens = $null; $parseErrors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot 'kernel\main.ps1'), [ref]$tokens, [ref]$parseErrors)
            $start = if ($Mode -eq 'Flex') { 'if ($isFlexResuming) {' } else { 'if ($isResuming -and -not $isFlexResuming) {' }
            $block = @($ast.EndBlock.Statements | Where-Object { $_.Extent.Text.StartsWith($start) })
            $block.Count | Should -Be 1
            . ([scriptblock]::Create($block[0].Extent.Text))

            Should -Invoke Invoke-BatchExecution -Exactly -Times $Batches
            if ($Uses) {
                Test-Path -LiteralPath $script:tmpResume | Should -BeTrue
                $script:Recorded | Should -Contain '10:Error'
                Should -Invoke Show-Warning -Exactly -Times 1 -ParameterFilter { $Message -like '*New Session*' }
                Should -Invoke Show-Warning -Exactly -Times 0 -ParameterFilter { $Message -like '*relaunch Fabriq to resume*' }
            }
        }

        It '<Mode> resume with several names in one row: stops, and a relaunch is the right advice' -ForEach @(
            @{ Mode = 'Linear' }
            @{ Mode = 'Flex' }
        ) {
            $group = 'GroupA;GroupB'
            $csv = New-Profile -Rows @(@{ Order = 20; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; HostGroup = $group })
            @{
                ProfilePath = $csv; ProfileName = 'P'; ResumeAfterOrder = 10; AutoPilot = $true
                CompletedModules = @(); SelectedOrders = @(10, 20); ProfileStartTime = (Get-Date).ToString('o')
                HostEnvironment = @{ SELECTED_KANRI_NO = 'K-1'; SELECTED_NEW_PCNAME = 'TEST-PC'; SELECTED_HOST_GROUP = 'GroupA'; FABRIQ_HOST_GROUP_COLUMN = '1' }
            } | ConvertTo-Json -Depth 5 | Out-File -FilePath $script:tmpResume -Encoding UTF8
            $resumeState = Load-ResumeState
            Restore-HostEnvironment -HostEnv $resumeState.HostEnvironment
            $isResuming = $true; $isFlexResuming = ($Mode -eq 'Flex'); $flexAutoContinue = $true
            $allModules = $script:AllModules
            Mock Invoke-BatchExecution { }
            Mock Invoke-FlexProfileLoop { }

            $tokens = $null; $parseErrors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot 'kernel\main.ps1'), [ref]$tokens, [ref]$parseErrors)
            $start = if ($Mode -eq 'Flex') { 'if ($isFlexResuming) {' } else { 'if ($isResuming -and -not $isFlexResuming) {' }
            $block = @($ast.EndBlock.Statements | Where-Object { $_.Extent.Text.StartsWith($start) })
            $block.Count | Should -Be 1
            . ([scriptblock]::Create($block[0].Extent.Text))

            Should -Invoke Invoke-BatchExecution -Exactly -Times 0
            Test-Path -LiteralPath $script:tmpResume | Should -BeTrue
            Should -Invoke Show-Warning -Exactly -Times 1 -ParameterFilter { $Message -like '*relaunch Fabriq to resume*' }
            Should -Invoke Show-Warning -Exactly -Times 0 -ParameterFilter { $Message -like '*New Session*' }
        }
    }

    Context 'Next host' {

        It 'selecting a host without the column clears the values of the previous one' {
            Select-TestHost -HostGroup 'GroupA'
            Select-TestHost -HostGroup $null
            $env:SELECTED_HOST_GROUP      | Should -BeNullOrEmpty
            $env:FABRIQ_HOST_GROUP_COLUMN | Should -BeNullOrEmpty
        }

        It 'Reset-FabriqState names both variables' {
            $body = (Get-Command Reset-FabriqState).Definition
            $body | Should -Match '"SELECTED_HOST_GROUP"'
            $body | Should -Match '"FABRIQ_HOST_GROUP_COLUMN"'
        }
    }

    Context 'Dashboard state' {

        BeforeEach {
            Mock Import-ExecutionHistory { @() }
            Select-TestHost -HostGroup 'GroupA'
        }

        It 'shows N/A for rows of other hosts, but not over a recorded outcome' {
            $rows = @((New-Row -Order 10), (New-Row -Order 20 -HostGroup 'GroupB'), (New-Row -Order 30 -HostGroup 'GroupB'), (New-Row -Order 40 -HostGroup 'GroupA'))
            $map = Get-FlexModuleStateMap -Rows $rows -ProfileName 'P' -LastBatchResults @(
                @{ ProfileName = 'P'; Order = 30; Status = 'Error'; Verified = $null; Message = 'x' })
            $map[10].Status | Should -Be 'Pending'
            $map[20].Status | Should -Be 'N/A'
            $map[30].Status | Should -Be 'Error'
            $map[40].Status | Should -Be 'Pending'
        }
    }

    Context 'HTML checklist' {

        BeforeEach {
            $script:tmpEvidence = Join-Path $env:TEMP ("fabriq-hg-evid-{0}" -f ([guid]::NewGuid().ToString('N')))
            $global:FabriqEvidenceBasePath = $script:tmpEvidence
            $global:FabriqUniqueId = 'TESTUID'
            $script:SessionInfo = $null
            Mock Get-CurrentPCInfo {
                @{ ComputerName = 'TEST-PC'; EthernetIP = ''; EthernetSubnet = ''; EthernetGateway = ''
                   WifiIP = ''; WifiSubnet = ''; WifiGateway = ''; DNS = @(); Printers = @() }
            }
            Mock Get-WmiObject { }
            Mock Get-BitLockerVolume { }

            function Get-TestChecklist {
                param([object[]]$Rows, [object[]]$Results = @(), [string]$ProfilePath = '')
                $path = Export-HtmlChecklist -ProfileName 'P' -ProfilePath $ProfilePath -DefinedModules $Rows -ExecutionResults $Results
                return (Get-Content $path -Raw -Encoding UTF8)
            }
            function New-Result {
                param([int]$Order, [string]$Status = 'Success', $Verified = $null, [string]$Message = '')
                [PSCustomObject]@{ Operation = "Module$Order"; Status = $Status; Message = $Message; Timestamp = Get-Date
                                   Verified = $Verified; Order = $Order; Profile = 'P'; IsRestored = $false }
            }
        }

        AfterEach {
            if ($script:tmpEvidence -like "$env:TEMP\fabriq-hg-evid-*" -and (Test-Path -LiteralPath $script:tmpEvidence)) {
                Remove-Item -LiteralPath $script:tmpEvidence -Recurse -Force -ErrorAction SilentlyContinue
            }
            $global:FabriqEvidenceBasePath = $null
        }

        It 'leaves rows of other hosts out of the counts and the verdict' {
            Select-TestHost -HostGroup 'GroupA'
            $html = Get-TestChecklist -Rows @((New-Row -Order 10), (New-Row -Order 20 -HostGroup 'GroupB'), (New-Row -Order 30 -HostGroup 'GroupB')) `
                -Results @((New-Result -Order 10), (New-Result -Order 30 -Status 'Skipped'))
            $html | Should -Match 'overall-badge overall-ok">\s*OK'
            $html | Should -Match 'chip-ok">OK 1<'
            $html | Should -Match 'chip-skip">Skip 0<'
            $html | Should -Match 'chip-notrun">Not Run 0<'
            $html | Should -Match 'Total: 1 items \(N/A: 2\)<'
        }

        It 'a recorded failure on such a row still makes the checklist NG (<Status>, Verified=<Verified>)' -ForEach @(
            @{ Status = 'Error';   Verified = $null }
            @{ Status = 'Partial'; Verified = $null }
            @{ Status = 'Success'; Verified = $false }
            @{ Status = 'Skipped'; Verified = $false }
        ) {
            Select-TestHost -HostGroup 'GroupA'
            $html = Get-TestChecklist -Rows @((New-Row -Order 10), (New-Row -Order 20 -HostGroup 'GroupB')) `
                -Results @((New-Result -Order 10), (New-Result -Order 20 -Status $Status -Verified $Verified))
            $html | Should -Match 'overall-badge overall-ng">\s*NG'
            $html | Should -Match 'Total: 2 items<'
        }

        It 'a row that cannot be judged stays Not Run (Incomplete)' {
            $html = Get-TestChecklist -Rows @((New-Row -Order 10), (New-Row -Order 20 -HostGroup 'GroupB')) -Results @((New-Result -Order 10))
            $html | Should -Match 'overall-badge overall-partial">\s*Incomplete'
            $html | Should -Match 'chip-notrun">Not Run 1<'
        }

        It 'shows each row its own description when one module is used in two rows' {
            Select-TestHost -HostGroup 'GroupA'
            $csv = New-Profile -Rows @(
                @{ Order = 10; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; Description = 'Apps for A'; HostGroup = 'GroupA' }
                @{ Order = 20; ScriptPath = 'standard/app/app.ps1'; Enabled = 1; Description = 'Apps for B'; HostGroup = 'GroupB' }
                @{ Order = 30; ScriptPath = 'standard/app/app.ps1'; Enabled = 1 }
            )
            $rows = (Resolve-ProfileModules -ProfileCsvPath $csv -AllModules $script:AllModules).ValidModules
            $html = Get-TestChecklist -Rows $rows -ProfilePath $csv
            [regex]::Matches($html, 'Apps for A').Count | Should -Be 1
            [regex]::Matches($html, 'Apps for B').Count | Should -Be 1
            $html | Should -Match '(?s)col-order">10<.*?Apps for A.*?col-order">20<.*?Apps for B.*?col-order">30<'
        }
    }
}
