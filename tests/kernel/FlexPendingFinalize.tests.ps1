# ========================================
# Pester v5 unit tests for PENDING FINALIZE across a restart
# ========================================
# Code   : kernel/main.ps1 :: FlexProfile resume block, Invoke-FlexProfileLoop
#          kernel/common.ps1 :: Save-ResumeState / Load-ResumeState (real)
# Run    : powershell.exe -File ./dev/run_tests.ps1
#
# Pins: the "batch has run since the last [Complete]" flag is written to
# resume_state.json and is what the dashboard opens with after the restart,
# whether or not anything is left to run. [Complete] is never pressed on
# the operator's behalf.
#
# SAFETY: the code under test can restart the machine, write RunOnce and
# clean up Winlogon. Throwing stubs sit under the mocks, so a dropped mock
# fails loudly instead of acting on the machine running the tests.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'kernel\common.ps1')

    # ---- SAFETY STUBS (see header) ------------------------------------
    function Invoke-CountdownRestart    { throw 'SAFETY STUB: Invoke-CountdownRestart called without a Pester mock' }
    function Restart-Computer           { throw 'SAFETY STUB: Restart-Computer called without a Pester mock' }
    function Register-FabriqRunOnce     { throw 'SAFETY STUB: Register-FabriqRunOnce called without a Pester mock' }
    function Clear-FabriqAutoLogon      { param([switch]$ConsumedOnly) throw 'SAFETY STUB: Clear-FabriqAutoLogon called without a Pester mock' }
    function Invoke-BatchExecution      { throw 'SAFETY STUB: Invoke-BatchExecution called without a Pester mock' }
    function Complete-ProfileExecution  { throw 'SAFETY STUB: Complete-ProfileExecution called without a Pester mock' }
    function Show-FlexDashboard         { param([bool]$PendingFinalize) throw 'SAFETY STUB: Show-FlexDashboard called without a Pester mock' }
    # Defined in apps/fabriq_operator, which is not loaded here.
    function Hide-ExecutionToolbar      { throw 'SAFETY STUB: Hide-ExecutionToolbar called without a Pester mock' }
    # --------------------------------------------------------------------

    function New-ProfileRow {
        param([int]$Order, [string]$MenuName)
        [PSCustomObject]@{ Order = $Order; MenuName = $MenuName; Category = 'Test' }
    }
}

Describe 'PENDING FINALIZE across a restart' {

    BeforeEach {
        $script:tmpResume = Join-Path $env:TEMP `
            ("fabriq-pending-{0}.json" -f ([guid]::NewGuid().ToString('N')))
        Set-FabriqTestState -ResumeStatePath $script:tmpResume -SessionID 'pending-test'

        $global:AutoPilotMode          = $true
        $global:AutoPilotWaitSec       = 0
        $global:FabriqMasterPassphrase = $null
        $global:FabriqEvidenceBasePath = 'C:\test\evidence'
        $global:FabriqUniqueId         = 'TEST-UID-001'
        $script:ExecutionResults       = @()
        $script:LastBatchResults       = @()

        Mock Write-KernelTelemetryEvent { }
        Mock Show-Info        { }
        Mock Show-Warning     { }
        Mock Show-Error       { }
        Mock Show-Separator   { }
        Mock Write-Host       { }
        Mock Clear-Host       { }
        Mock Wait-KeyPress    { }
        Mock Add-ExecutionResult     { }
        Mock Write-ExecutionHistory  { }
        Mock Import-ExecutionHistory { @() }
        Mock Invoke-CountdownRestart { }
        Mock Register-FabriqRunOnce  { $true }
        Mock Clear-FabriqAutoLogon   { }
        Mock Invoke-BatchExecution   { }
        Mock Complete-ProfileExecution { }
        # Order 40 is the unchecked last row ("Collect Evidence").
        Mock Resolve-ProfileModules {
            @{ ValidModules = @(
                (New-ProfileRow -Order 10 -MenuName 'Some module')
                (New-ProfileRow -Order 20 -MenuName '[RESTART]')
                (New-ProfileRow -Order 30 -MenuName '[RESTART]')
                (New-ProfileRow -Order 40 -MenuName 'Collect Evidence')
            ) }
        }
    }

    AfterEach {
        if ($script:tmpResume -and (Test-Path $script:tmpResume)) {
            Remove-Item $script:tmpResume -Force -ErrorAction SilentlyContinue
        }
        $global:AutoPilotMode    = $false
        $global:AutoPilotWaitSec = 3
    }

    Context 'Resume block of main.ps1' {

        BeforeAll {
            function Invoke-FlexProfileLoop { param($ProfilePath, $ProfileName, $AllModules, [bool]$InitialPendingFinalize) throw 'SAFETY STUB: Invoke-FlexProfileLoop called without a Pester mock' }

            $tokens = $null
            $parseErrors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot 'kernel\main.ps1'), [ref]$tokens, [ref]$parseErrors)
            $script:ResumeBlocks = @($ast.EndBlock.Statements | Where-Object {
                $_.Extent.Text.StartsWith('if ($isFlexResuming) {')
            } | ForEach-Object { $_.Extent.Text })
            $script:ResumeCode = [scriptblock]::Create($script:ResumeBlocks -join "`n")
        }

        BeforeEach {
            $script:OpenedWith = 'dashboard-not-opened'
            Mock Invoke-FlexProfileLoop { $script:OpenedWith = $InitialPendingFinalize }
            $isFlexResuming = $true
            $allModules     = @()
        }

        It 'finds the resume block (collector sanity)' {
            $script:ResumeBlocks.Count | Should -Be 1
        }

        It '<Case>: opens with PendingFinalize=<Expected>' -ForEach @(
            @{ Case = 'last checked row was the restart, an unchecked row follows'
               After = 30; Orders = @(10, 20, 30); Auto = $true;  Saved = $true;  Batches = 0; Expected = $true }
            @{ Case = 'restart in the middle'
               After = 20; Orders = @(10, 20, 40); Auto = $true;  Saved = $true;  Batches = 1; Expected = $true }
            @{ Case = 'countdown aborted with rows left'
               After = 20; Orders = @(10, 20, 40); Auto = $false; Saved = $true;  Batches = 0; Expected = $true }
            @{ Case = 'Restart Now while pending'
               After = -1; Orders = @();           Auto = $false; Saved = $true;  Batches = 0; Expected = $true }
            @{ Case = 'Restart Now with nothing pending'
               After = -1; Orders = @(10);         Auto = $false; Saved = $false; Batches = 0; Expected = $false }
        ) {
            Save-ResumeState -ProfilePath 'p.csv' -ProfileName 'P' `
                -ResumeAfterOrder $After -CompletedModules @() `
                -ExecutionMode 'Flex' -SelectedOrders $Orders -PendingFinalize $Saved
            $resumeState      = Load-ResumeState
            $flexAutoContinue = $Auto

            . $script:ResumeCode

            $script:OpenedWith | Should -Be $Expected
            Should -Invoke Invoke-FlexProfileLoop -Exactly -Times 1
            Should -Invoke Invoke-BatchExecution -Exactly -Times $Batches
            Should -Invoke Complete-ProfileExecution -Exactly -Times 0
        }

        It 'state file of an older kernel, ResumeAfterOrder <After>: opens with PendingFinalize=<Expected>' -ForEach @(
            @{ After = 30; Expected = $true }
            @{ After = -1; Expected = $false }
        ) {
            @{
                ProfilePath = 'p.csv'; ProfileName = 'P'; ResumeAfterOrder = $After
                AutoPilot = $true; CompletedModules = @(); SelectedOrders = @(10, 20, 30)
                schemaVersion = 2; ExecutionMode = 'Flex'; ModuleStates = @{}
            } | ConvertTo-Json -Depth 5 | Out-File -FilePath $script:tmpResume -Encoding UTF8 -Force
            $resumeState      = Load-ResumeState
            $flexAutoContinue = ($After -ge 0)

            . $script:ResumeCode

            $script:OpenedWith | Should -Be $Expected
            Should -Invoke Complete-ProfileExecution -Exactly -Times 0
        }
    }

    Context '[Restart Now] in the dashboard loop' {

        BeforeAll {
            . (Get-FabriqMainFunctionScriptBlock -Name 'Invoke-FlexProfileLoop')
        }

        BeforeEach {
            Mock Write-StatusFile      { }
            Mock Hide-ConsoleWindow    { }
            Mock Show-ConsoleWindow    { }
            Mock Hide-ExecutionToolbar { }

            # A real file, because the loop returns at once when the profile
            # does not exist. Test-Path itself is not mocked: with only a
            # filtered mock, Pester 5 passes other calls on to the real
            # command but Pester 6 throws.
            $script:tmpProfile = Join-Path $env:TEMP `
                ("fabriq-pending-{0}.csv" -f ([guid]::NewGuid().ToString('N')))
            Set-Content -LiteralPath $script:tmpProfile -Value 'Order,ScriptPath,Enabled' -Encoding ASCII

            # The operator's clicks, one per dashboard. A shared object, so
            # the mock body does not depend on a scope prefix.
            $Clicks = @{ Queue = New-Object System.Collections.Queue; Badges = @() }
            Mock Show-FlexDashboard {
                $Clicks.Badges += $PendingFinalize
                if ($Clicks.Queue.Count -eq 0) { throw 'dashboard opened more often than expected' }
                @{ Action = $Clicks.Queue.Dequeue(); SelectedOrders = @(10); TargetOrder = 10
                   TargetGroup = 'G'; ResetTargetOrder = 10; AutoPilotWaitSec = 0 }
            }
        }

        AfterEach {
            if ($script:tmpProfile -and (Test-Path $script:tmpProfile)) {
                Remove-Item $script:tmpProfile -Force -ErrorAction SilentlyContinue
            }
        }

        It 'after <Before>: saves PendingFinalize=<Expected>' -ForEach @(
            @{ Before = 'nothing';               Actions = @();                       Initial = $false; Expected = $false }
            @{ Before = 'a batch';               Actions = @('RunBatch');             Initial = $false; Expected = $true }
            @{ Before = 'a single row';          Actions = @('RunSingle');            Initial = $false; Expected = $true }
            @{ Before = 'a group';               Actions = @('RunGroup');             Initial = $false; Expected = $true }
            @{ Before = 'a row reset';           Actions = @('ResetState');           Initial = $false; Expected = $true }
            @{ Before = 'a batch and Complete';  Actions = @('RunBatch', 'Complete'); Initial = $false; Expected = $false }
            @{ Before = 'a resume that was already pending'; Actions = @();           Initial = $true;  Expected = $true }
        ) {
            foreach ($a in @($Actions) + 'RestartNow') { $Clicks.Queue.Enqueue($a) }

            Invoke-FlexProfileLoop -ProfilePath $script:tmpProfile -ProfileName 'P' `
                -AllModules @((New-ProfileRow -Order 10 -MenuName 'Some module')) `
                -InitialPendingFinalize $Initial

            Should -Invoke Invoke-CountdownRestart -Exactly -Times 1
            $state = Get-Content $script:tmpResume -Raw | ConvertFrom-Json
            $state.ResumeAfterOrder | Should -Be -1
            $state.PendingFinalize  | Should -BeExactly $Expected
            # What is saved is what the operator last saw.
            $Clicks.Badges[-1] | Should -Be $Expected
            Should -Invoke Complete-ProfileExecution -Exactly -Times @($Actions -eq 'Complete').Count
        }

        It 'keeps the flag and drops the state file when RunOnce cannot be registered' {
            Mock Register-FabriqRunOnce { $false }
            foreach ($a in 'RunBatch', 'RestartNow', 'Close') { $Clicks.Queue.Enqueue($a) }

            Invoke-FlexProfileLoop -ProfilePath $script:tmpProfile -ProfileName 'P' `
                -AllModules @((New-ProfileRow -Order 10 -MenuName 'Some module'))

            Should -Invoke Invoke-CountdownRestart -Exactly -Times 0
            $Clicks.Badges | Should -Be @($false, $true, $true)
            Test-Path $script:tmpResume | Should -BeFalse
        }

        It 'opening and leaving without a run never shows the badge' {
            $Clicks.Queue.Enqueue('Close')

            Invoke-FlexProfileLoop -ProfilePath $script:tmpProfile -ProfileName 'P' `
                -AllModules @((New-ProfileRow -Order 10 -MenuName 'Some module'))

            $Clicks.Badges | Should -Be @($false)
        }
    }
}
