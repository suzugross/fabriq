# ========================================
# Pester v5 unit tests for the elapsed time on the HTML checklist
# ========================================
# Code   : kernel/main.ps1 :: Invoke-BatchExecution, Invoke-FlexProfileLoop,
#          FlexProfile resume block, "RegenerateChecklist" action
#          kernel/common.ps1 :: Get-ProfileElapsedTime,
#          Complete-ProfileExecution, Export-HtmlChecklist, Save-ResumeState
# Run    : powershell.exe -File ./dev/run_tests.ps1
#
# Pins: the checklist shows the time from the first run of the profile to
# the end of its last run or restart. All of the code above is real; only
# the clock, the modules and the operator's clicks are simulated, so the
# expected minutes can be added up by hand from each scenario.
#
# SAFETY: the code under test can restart the machine, write RunOnce and
# clean up Winlogon. Throwing stubs sit under the mocks, so a dropped mock
# fails loudly instead of acting on the machine running the tests.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'kernel\common.ps1')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-BatchExecution')
    . (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-FlexProfileLoop')

    # ---- SAFETY STUBS (see header) ------------------------------------
    function Invoke-CountdownRestart   { throw 'SAFETY STUB: Invoke-CountdownRestart called without a Pester mock' }
    function Restart-Computer          { throw 'SAFETY STUB: Restart-Computer called without a Pester mock' }
    function Register-FabriqRunOnce    { throw 'SAFETY STUB: Register-FabriqRunOnce called without a Pester mock' }
    function Clear-FabriqAutoLogon     { param([switch]$ConsumedOnly) throw 'SAFETY STUB: Clear-FabriqAutoLogon called without a Pester mock' }
    function Show-AutoPilotErrorDialog { throw 'SAFETY STUB: Show-AutoPilotErrorDialog (blocking dialog) called without a Pester mock' }
    function Capture-ScreenEvidence    { throw 'SAFETY STUB: Capture-ScreenEvidence called without a Pester mock' }
    # Defined in apps/fabriq_operator, which is not loaded here.
    function Show-FlexDashboard        { throw 'SAFETY STUB: Show-FlexDashboard called without a Pester mock' }
    function Hide-ExecutionToolbar     { throw 'SAFETY STUB: Hide-ExecutionToolbar called without a Pester mock' }
    function Update-ExecutionToolbar   { throw 'SAFETY STUB: Update-ExecutionToolbar called without a Pester mock' }
    # --------------------------------------------------------------------

    # Pieces of main.ps1 that are not functions.
    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\main.ps1'), [ref]$tokens, [ref]$parseErrors)
    $script:ResumeBlocks = @($ast.EndBlock.Statements | Where-Object {
        $_.Extent.Text.StartsWith('if ($isFlexResuming) {')
    } | ForEach-Object { $_.Extent.Text })
    $script:ResumeCode = [scriptblock]::Create($script:ResumeBlocks -join "`n")

    $script:RegenBlocks = @($ast.FindAll({
        param($node) $node -is [System.Management.Automation.Language.SwitchStatementAst]
    }, $true) | ForEach-Object { $_.Clauses } | Where-Object {
        $_.Item1.Extent.Text -eq '"RegenerateChecklist"'
    } | ForEach-Object { $_.Item2.Extent.Text.Trim().TrimStart('{').TrimEnd('}') })
    $script:RegenCode = [scriptblock]::Create($script:RegenBlocks -join "`n")

    function New-Row {
        param([int]$Order, [switch]$Restart)
        [PSCustomObject]@{
            Order = $Order; MenuName = "Row$Order"; Category = 'Test'; Script = 'C:\fake\m.ps1'
            _IsRestart = [bool]$Restart; _IsGate = $false; _IsReexplorer = $false; _IsAsync = $false
            _ErrorMode = ''; _AutoLogonUser = $null; _Segment = $null
        }
    }

    # One visit to the dashboard. Each click is 'Action' or 'Action:orders',
    # and '+N' lets N minutes pass before the next click. A restart ends the
    # visit, as it ends the process on a real PC.
    function Invoke-Visit {
        param([string[]]$Clicks, [string]$ProfileName = 'P')
        foreach ($c in $Clicks) { $Sim.Clicks.Enqueue($c) }
        try {
            Invoke-FlexProfileLoop -ProfilePath $Sim.ProfilePath -ProfileName $ProfileName -AllModules $Sim.Rows
        }
        catch { if ("$_" -ne 'REBOOT') { throw } }
    }

    # The next start of Fabriq: empty memory, then the real resume block.
    function Invoke-Resume {
        param([int]$DownMinutes, [bool]$AutoContinue, [string[]]$Clicks)
        $Sim.Now = $Sim.Now.AddMinutes($DownMinutes)
        $script:ProfileRunTimes = @{}
        foreach ($c in $Clicks) { $Sim.Clicks.Enqueue($c) }
        $resumeState      = Load-ResumeState
        $isFlexResuming   = $true
        $flexAutoContinue = $AutoContinue
        $allModules       = $Sim.Rows
        try { . $script:ResumeCode }
        catch { if ("$_" -ne 'REBOOT') { throw } }
    }

    function Invoke-Linear {
        param([datetime]$StartTime)
        $p = @{ SelectedModules = @((New-Row -Order 10)); ProfilePath = $Sim.ProfilePath; ProfileName = 'P' }
        if ($PSBoundParameters.ContainsKey('StartTime')) { $p.ProfileStartTime = $StartTime }
        Invoke-BatchExecution @p
    }
}

Describe 'Elapsed time of a profile' {

    BeforeEach {
        $script:tmpRoot = Join-Path $env:TEMP ("fabriq-elapsed-{0}" -f ([guid]::NewGuid().ToString('N')))
        $null = New-Item -ItemType Directory -Path $script:tmpRoot -Force
        # No log_uploader and no viewer below this folder (both are looked
        # up relative to the current directory).
        Push-Location $script:tmpRoot

        # Shared object, so the mock bodies do not depend on a scope prefix.
        $Sim = @{
            Now         = [datetime]'2026-01-05T09:00:00'
            Clicks      = New-Object System.Collections.Queue
            Rows        = @((New-Row 10), (New-Row 20), (New-Row 30 -Restart), (New-Row 40))
            ProfilePath = Join-Path $script:tmpRoot 'p.csv'
            RowMinutes  = 5
            RowFails    = $false
            Confirm     = $true
            RunOnce     = $true
            Minutes     = @()     # what each checklist was given
        }
        Set-Content -LiteralPath $Sim.ProfilePath -Value 'Order,ScriptPath,Enabled' -Encoding ASCII
        Set-FabriqTestState -ResumeStatePath (Join-Path $script:tmpRoot 'resume_state.json') `
            -SessionID 'elapsed-test' -StatusFilePath (Join-Path $script:tmpRoot 'status.json')

        $script:ProfileRunTimes        = @{}
        $script:ExecutionResults       = @()
        $script:LastBatchResults       = @()
        $global:AutoPilotMode          = $false
        $global:AutoPilotWaitSec       = 0
        $global:FabriqMasterPassphrase = $null
        $global:FabriqEvidenceBasePath = $null
        $global:FabriqUniqueId         = 'TEST-UID-001'

        Mock Get-Date { if ($Format) { $Sim.Now.ToString($Format) } else { $Sim.Now } }
        Mock Start-Sleep { }
        Mock Write-KernelTelemetryEvent { }
        Mock Show-Info        { }
        Mock Show-Success     { }
        Mock Show-Warning     { }
        Mock Show-Error       { }
        Mock Show-Separator   { }
        Mock Show-BatchProgress    { }
        Mock Show-ExecutionSummary { }
        Mock Write-Host       { }
        Mock Clear-Host       { }
        Mock Wait-KeyPress    { }
        Mock Write-StatusFile { }
        Mock Hide-ConsoleWindow      { }
        Mock Show-ConsoleWindow      { }
        Mock Hide-ExecutionToolbar   { }
        Mock Update-ExecutionToolbar { }
        Mock Capture-ScreenEvidence  { }
        Mock Show-AutoPilotErrorDialog { 'Skip' }
        Mock Clear-FabriqAutoLogon   { }
        Mock Add-ExecutionResult     { }
        Mock Write-ExecutionHistory  { }
        Mock Restore-ExecutionHistory { }
        Mock Import-ExecutionHistory { @() }
        Mock Export-ExecutionHistory { }
        Mock Register-FabriqRunOnce  { $Sim.RunOnce }
        Mock Invoke-CountdownRestart { throw 'REBOOT' }
        Mock Show-BatchConfirmation  { $Sim.Confirm }
        Mock Resolve-ProfileModules  { @{ ValidModules = $Sim.Rows } }
        Mock Invoke-SafeCommand {
            $Sim.Now = $Sim.Now.AddMinutes($Sim.RowMinutes)
            if ($Sim.RowFails) { throw 'row failed' }
            [PSCustomObject]@{ Operation = 'x'; Success = $true; Status = 'Success'; Message = ''
                               Duration = [TimeSpan]::Zero; Error = $null; Verified = $null }
        }
        Mock Export-HtmlChecklist {
            $Sim.Minutes += $ElapsedTime.TotalMinutes
            # The viewer / upload time must not end up in the elapsed time.
            $Sim.Now = $Sim.Now.AddMinutes(100)
        }
        Mock Show-FlexDashboard {
            while ($Sim.Clicks.Count -gt 0 -and "$($Sim.Clicks.Peek())".StartsWith('+')) {
                $Sim.Now = $Sim.Now.AddMinutes([int]"$($Sim.Clicks.Dequeue())".Substring(1))
            }
            if ($Sim.Clicks.Count -eq 0) { return @{ Action = 'Close' } }
            $action, $orders = "$($Sim.Clicks.Dequeue())" -split ':'
            $list = @(if ($orders) { $orders -split ',' | ForEach-Object { [int]$_ } } else { 10 })
            @{ Action = $action; SelectedOrders = $list; TargetOrder = $list[0]; TargetGroup = 'G'
               ResetTargetOrder = $list[0]; AutoPilotWaitSec = 0 }
        }
    }

    AfterEach {
        Pop-Location
        if ($script:tmpRoot -and $script:tmpRoot.StartsWith((Join-Path $env:TEMP 'fabriq-elapsed-')) -and (Test-Path $script:tmpRoot)) {
            Remove-Item $script:tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
        $global:AutoPilotMode    = $false
        $global:AutoPilotWaitSec = 3
        $global:FabriqLastProfileName    = $null
        $global:FabriqLastProfilePath    = $null
        $global:FabriqLastProfileModules = $null
    }

    It 'finds the code taken from main.ps1 (collector sanity)' {
        $script:ResumeBlocks.Count | Should -Be 1
        $script:RegenBlocks.Count  | Should -Be 1
    }

    Context 'FlexProfile without a restart' {

        # Every row takes 5 minutes.
        It '<Case>: <Expected> min' -ForEach @(
            @{ Case = 'a batch of two rows, Complete 60 min later'
               Clicks = @('+30', 'RunBatch:10,20', '+60', 'Complete'); Expected = @(10) }
            @{ Case = 'a single row, then a group 7 min later'
               Clicks = @('RunSingle:10', '+7', 'RunGroup:20', '+60', 'Complete'); Expected = @(17) }
            @{ Case = 'Complete pressed twice'
               Clicks = @('RunBatch:10', '+60', 'Complete', '+60', 'Complete'); Expected = @(5, 5) }
            @{ Case = 'a row run again after Complete (the checklist takes 100 min)'
               Clicks = @('RunBatch:10', 'Complete', 'RunSingle:10', 'Complete'); Expected = @(5, 110) }
            @{ Case = 'a row reset does not count as a run'
               Clicks = @('RunBatch:10', '+60', 'ResetState:10', 'Complete'); Expected = @(5) }
            @{ Case = 'nothing run'
               Clicks = @('+30', 'ResetState:10', 'Complete'); Expected = @(0) }
        ) {
            Invoke-Visit $Clicks
            $Sim.Minutes | Should -Be $Expected
        }

        It 'keeps the time when the dashboard is left and opened again' {
            Invoke-Visit 'RunBatch:10', 'Close'
            Invoke-Visit '+20', 'RunSingle:20', 'Complete'
            $Sim.Minutes | Should -Be @(30)
        }

        It 'times two profiles separately' {
            Invoke-Visit 'RunBatch:10', 'Close' -ProfileName 'P'
            Invoke-Visit '+20', 'RunBatch:10,20', 'Complete', 'Close' -ProfileName 'Q'
            Invoke-Visit 'Complete' -ProfileName 'P'
            $Sim.Minutes | Should -Be @(10, 5)
        }

        It 'a canceled batch changes nothing' {
            $Sim.Confirm = $false
            Invoke-Visit 'RunBatch:10', 'Complete'
            $Sim.Confirm = $true
            Invoke-Visit 'RunBatch:10'
            $Sim.Confirm = $false
            Invoke-Visit '+60', 'RunBatch:10', 'Complete'
            $Sim.Minutes | Should -Be @(0, 5)
        }

        It 'a batch that ends in an exception counts up to the exception' {
            $Sim.RowFails = $true
            { Invoke-Visit 'RunBatch:10,20' } | Should -Throw 'row failed'
            $Sim.RowFails = $false
            Invoke-Visit '+60', 'Complete'
            $Sim.Minutes | Should -Be @(5)
        }
    }

    Context 'FlexProfile across a restart' {

        # Restart row = Order 30, row 40 follows it.
        It '<Case>: <Expected> min' -ForEach @(
            @{ Case = 'rows left, resumed automatically'
               Before = @('RunBatch:10,30,40'); Auto = $true;  After = @('+60', 'Complete'); Expected = 20 }
            @{ Case = 'the restart is the last row'
               Before = @('RunBatch:10,30');    Auto = $true;  After = @('+60', 'Complete'); Expected = 15 }
            @{ Case = 'countdown aborted'
               Before = @('RunBatch:10,30,40'); Auto = $false; After = @('+60', 'Complete'); Expected = 15 }
            @{ Case = 'countdown aborted, the rest run by hand 7 min later'
               Before = @('RunBatch:10,30,40'); Auto = $false; After = @('+7', 'RunBatch:40', 'Complete'); Expected = 27 }
            @{ Case = 'an earlier single row, then the restart'
               Before = @('RunSingle:10', '+7', 'RunBatch:20,30'); Auto = $true; After = @('Complete'); Expected = 27 }
            @{ Case = 'Restart Now after a row'
               Before = @('RunSingle:10', '+7', 'RestartNow'); Auto = $false; After = @('+60', 'Complete'); Expected = 22 }
            @{ Case = 'Restart Now after Complete, 100 min in the checklist'
               Before = @('RunSingle:10', 'Complete', 'RestartNow'); Auto = $false; After = @('Complete'); Expected = 115 }
            @{ Case = 'Restart Now with nothing run'
               Before = @('+30', 'RestartNow'); Auto = $false; After = @('RunSingle:10', 'Complete'); Expected = 15 }
        ) {
            Invoke-Visit $Before
            Invoke-Resume -DownMinutes 10 -AutoContinue $Auto -Clicks $After
            $Sim.Minutes[-1] | Should -Be $Expected
        }

        It 'two restarts count from the first start' {
            Invoke-Visit 'RunBatch:10,30,40'
            $Sim.Rows = @((New-Row 10), (New-Row 30 -Restart), (New-Row 40 -Restart))
            Invoke-Resume -DownMinutes 10 -AutoContinue $true -Clicks @()
            Invoke-Resume -DownMinutes 10 -AutoContinue $true -Clicks 'Complete'
            $Sim.Minutes | Should -Be @(25)
        }

        It 'start time <Case>: opens the dashboard and counts only what runs afterwards' -ForEach @(
            @{ Case = 'missing';    Value = $null }
            @{ Case = 'unreadable'; Value = 'not a date' }
        ) {
            Invoke-Visit 'RunBatch:10,30,40'
            $state = Get-Content $script:ResumeStatePath -Raw | ConvertFrom-Json
            $state.ProfileStartTime = $Value
            $state | ConvertTo-Json -Depth 5 | Out-File $script:ResumeStatePath -Encoding UTF8 -Force

            Invoke-Resume -DownMinutes 10 -AutoContinue $false -Clicks 'Complete', 'RunSingle:10', 'Complete'
            $Sim.Minutes | Should -Be @(0, 5)
        }

        It 'a restart that could not be armed leaves the time as it was' {
            $Sim.RunOnce = $false
            Invoke-Visit 'RestartNow', 'Complete', 'RunBatch:10', 'RestartNow', 'Complete'
            $Sim.Minutes | Should -Be @(0, 5)
        }
    }

    Context 'Linear profile and Regenerate Checklist' {

        It 'Regenerate Checklist gives the time of the automatic completion' {
            Invoke-Linear
            . $script:RegenCode
            $Sim.Minutes | Should -Be @(5, 5)
        }

        It 'each run is timed anew' {
            Invoke-Linear
            $Sim.RowMinutes = 8
            Invoke-Linear
            . $script:RegenCode
            $Sim.Minutes | Should -Be @(5, 8, 8)
        }

        It 'the leg after a restart counts from the saved start' {
            Invoke-Linear -StartTime $Sim.Now.AddMinutes(-30)
            . $script:RegenCode
            $Sim.Minutes | Should -Be @(35, 35)
        }

        It 'Regenerate Checklist gives the time of a FlexProfile' {
            Invoke-Visit 'RunBatch:10', '+60', 'Complete'
            . $script:RegenCode
            $Sim.Minutes | Should -Be @(5, 5)
        }

        It 'a Linear run after a FlexProfile of the same name starts the time anew' {
            Invoke-Visit 'RunBatch:10,20'
            $Sim.Now = $Sim.Now.AddMinutes(60)
            Invoke-Linear
            . $script:RegenCode
            $Sim.Minutes | Should -Be @(5, 5)
        }

        It 'a FlexProfile after a Linear run of the same name continues its time' {
            Invoke-Linear       # 5 min, then 100 min in the checklist
            Invoke-Visit 'RunSingle:20', 'Complete'
            $Sim.Minutes | Should -Be @(5, 110)
        }

        It 'a run outside a profile is not recorded' {
            Invoke-BatchExecution -SelectedModules @((New-Row -Order 10))
            $script:ProfileRunTimes.Count | Should -Be 0
        }
    }

    It 'New Session clears the times (AST contract)' {
        # Reset-FabriqState restarts the transcript, so it is not run here.
        (Get-Command Reset-FabriqState).ScriptBlock.ToString() |
            Should -Match '\$script:ProfileRunTimes\s*=\s*@\{\}'
    }
}

Describe 'Elapsed time as shown and recorded' {

    BeforeEach {
        $script:tmpRoot = Join-Path $env:TEMP ("fabriq-elapsed-{0}" -f ([guid]::NewGuid().ToString('N')))
        $null = New-Item -ItemType Directory -Path $script:tmpRoot -Force
        Push-Location $script:tmpRoot
        $global:FabriqEvidenceBasePath = $script:tmpRoot
        $global:FabriqUniqueId         = 'TEST-UID-001'
        $script:SessionInfo            = $null
        Mock Get-CurrentPCInfo {
            @{ ComputerName = 'TEST-PC'; EthernetIP = ''; EthernetSubnet = ''; EthernetGateway = ''
               WifiIP = ''; WifiSubnet = ''; WifiGateway = ''; DNS = @(); Printers = @() }
        }
        Mock Get-WmiObject { }
        Mock Get-BitLockerVolume { }
        Mock Write-Host { }
        Mock Show-Info { }
        Mock Show-Success { }
        Mock Clear-FabriqAutoLogon { }
        Mock Export-ExecutionHistory { }
    }

    AfterEach {
        Pop-Location
        if ($script:tmpRoot -and $script:tmpRoot.StartsWith((Join-Path $env:TEMP 'fabriq-elapsed-')) -and (Test-Path $script:tmpRoot)) {
            Remove-Item $script:tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
        $global:FabriqEvidenceBasePath   = $null
        $global:FabriqLastProfileName    = $null
        $global:FabriqLastProfilePath    = $null
        $global:FabriqLastProfileModules = $null
    }

    It '<Seconds> s is shown as <Shown>' -ForEach @(
        @{ Seconds = 0;      Shown = '-' }
        @{ Seconds = -1800;  Shown = '-' }
        @{ Seconds = 427;    Shown = '00:07:07' }
        @{ Seconds = 91800;  Shown = '25:30:00' }
        @{ Seconds = 432000; Shown = '120:00:00' }
    ) {
        $path = Export-HtmlChecklist -ProfileName 'P' -ProfilePath '' -DefinedModules @() `
            -ExecutionResults @() -ElapsedTime ([TimeSpan]::FromSeconds($Seconds))
        $html = Get-Content $path -Raw -Encoding UTF8
        [regex]::Match($html, 'Elapsed Time</div><div class="value">([^<]*)<').Groups[1].Value |
            Should -BeExactly $Shown
    }

    It 'finalize.start is still recorded after 25 days' {
        $Seen = @{ Ms = @() }
        Mock Export-HtmlChecklist { }
        Mock Write-KernelTelemetryEvent { if ($Type -eq 'finalize.start') { $Seen.Ms += $Data.elapsedMs } }

        $null = Complete-ProfileExecution -ProfileName 'P' -ProfilePath 'p.csv' -DefinedModules @() `
            -ElapsedTime ([TimeSpan]::FromDays(25))

        $Seen.Ms | Should -Be @(2160000000)
    }
}
