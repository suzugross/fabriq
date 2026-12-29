# ========================================
# Pester v5 tests: the BitLocker PIN is never shown in the operator UI
# ========================================
# Targets  : apps/fabriq_operator/lib/execution_toolbar.ps1
#            apps/fabriq_operator/lib/session_form.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The Status Monitor panel is captured in the auto_capture evidence, which is
# delivered. The panel text is built by the real Update-PCInfoDisplay, taken
# from the source by AST; only the RichTextBox writer is replaced.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $lib = Join-Path (Get-FabriqRepoRoot) 'apps\fabriq_operator\lib'
    . (Join-Path $lib 'execution_toolbar.ps1')
    . (Join-Path $lib 'session_form.ps1')

    $script:SessionFormText = [System.IO.File]::ReadAllText((Join-Path $lib 'session_form.ps1'))
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $lib 'execution_toolbar.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'Update-PCInfoDisplay', 'Format-StatusLine') {
        $def = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }.GetNewClosure(), $true)
        if ($null -eq $def) { throw "$name not found in execution_toolbar.ps1" }
        . ([scriptblock]::Create($def.Extent.Text))
    }

    function Set-ColorizedText { param($RichTextBox, $Text) $script:PanelText = $Text }

    function Get-PanelText {
        param($HostInfo)
        $script:PanelText = $null
        $script:lastPcInfoText = $null
        $script:cachedCurrent = @{ Hostname = 'PC-NOW'; EthIPs = @(); WifiIPs = @(); EthGateway = ''; WifiGateway = ''; DNS = @(); Printers = @() }
        $pcInfoRtb = $null
        $FabriqToolbarShared = @{ TargetHostInfo = $HostInfo }
        Update-PCInfoDisplay
        return $script:PanelText
    }

    $script:OrigPin = $env:SELECTED_PIN
    $script:OrigKanri = $env:SELECTED_KANRI_NO
}

AfterAll {
    $env:SELECTED_PIN = $script:OrigPin
    $env:SELECTED_KANRI_NO = $script:OrigKanri
}

Describe 'Status Monitor (PC Info Comparison)' {
    It 'shows that a PIN is set, without its value' {
        $env:SELECTED_KANRI_NO = 'A001'
        $env:SELECTED_PIN = '86420975'
        $text = Get-PanelText -HostInfo (Get-FabriqHostInfoFromEnv)
        $text | Should -Match 'ID:\s+A001'
        $text | Should -Match 'PIN:\s+\(set\)'
        $text | Should -Not -Match '86420975'
    }

    It 'does not hand the value over to the toolbar' {
        $env:SELECTED_PIN = '86420975'
        $info = Get-FabriqHostInfoFromEnv
        ($info | ConvertTo-Json -Depth 4) | Should -Not -Match '86420975'
    }

    It 'does not show a value that a caller pushes directly' {
        Get-PanelText -HostInfo @{ KanriNo = 'A001'; Pin = '86420975' } | Should -Not -Match '86420975'
    }

    It 'shows no PIN line when there is no PIN' {
        $env:SELECTED_KANRI_NO = 'A001'
        $env:SELECTED_PIN = $null
        $text = Get-PanelText -HostInfo (Get-FabriqHostInfoFromEnv)
        $text | Should -Match 'ID:\s+A001'
        $text | Should -Not -Match 'PIN:'
    }
}

Describe 'Session form host list' {
    It 'labels a PIN of <Pin> as "<Label>"' -TestCases @(
        @{ Pin = '86420975'; Label = '(set)' }
        @{ Pin = 'ENC:abcdef'; Label = '(set)' }
        @{ Pin = '__SELF__'; Label = '' }
        @{ Pin = ' '; Label = '' }
        @{ Pin = $null; Label = '' }
    ) {
        param($Pin, $Label)
        Get-SessionPinLabel -Pin $Pin | Should -BeExactly $Label
    }

    It 'uses the PIN column only through the label' {
        $uses = @([regex]::Matches($script:SessionFormText, '\$\w+\.Pin\b'))
        $uses.Count | Should -Be 1
        $script:SessionFormText | Should -Match 'Get-SessionPinLabel -Pin \$h\.Pin'
    }
}
