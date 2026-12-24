# ========================================
# Pester v5 unit tests for the session form host selection rules
# ========================================
# Functions: apps/fabriq_operator/lib/session_form.ps1 ::
#            Find-SessionAutoHost / Get-SessionHostCandidates /
#            Resolve-SessionHostSelection
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Pins TM t-0113: a target host is selected only by explicit input - the
# host auto-detected for this PC, or PC name input (matched against the
# END of NewPCName) that narrows the list to exactly one row or equals
# exactly one NewPCName. There is no default row: the old form pre-highlighted the first row, and Start
# Session accepted it, so kitting could start on a host nobody chose.
#
# Only the rule functions are unit-tested; the WinForms mirror that keeps
# the grid highlight equal to the resolved host (Show-SessionSetupForm) is
# verified manually.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    . (Join-Path $script:RepoRoot 'apps\fabriq_operator\lib\session_form.ps1')

    function New-HostRow {
        param([string]$AdminID, [string]$NewPCName, [string]$OldPCName = 'OLD-PC')
        [PSCustomObject]@{ AdminID = $AdminID; OldPCName = $OldPCName; NewPCName = $NewPCName }
    }

    # Sequential naming as used on site: PC + yyyyMM + 4-digit serial
    $script:Hosts = @(
        (New-HostRow -AdminID '1'  -NewPCName 'PC2026010001'),
        (New-HostRow -AdminID '2'  -NewPCName 'PC2026010002'),
        (New-HostRow -AdminID '10' -NewPCName 'PC2026010010'),
        (New-HostRow -AdminID '12' -NewPCName 'PC2026010012'),
        (New-HostRow -AdminID '51' -NewPCName 'PC2026010510')
    )
}

Describe 'Find-SessionAutoHost' {

    It 'picks the row whose NewPCName equals this PC (case-insensitive)' {
        $r = Find-SessionAutoHost -HostList $script:Hosts -CurrentPCName 'pc2026010002'
        [object]::ReferenceEquals($r, $script:Hosts[1]) | Should -BeTrue
    }

    It 'prefers an explicit NewPCName match over a __SELF__ row' {
        $self = New-HostRow -AdminID 'SELF' -NewPCName '__SELF__' -OldPCName '__SELF__'
        $list = @($self) + $script:Hosts
        $r = Find-SessionAutoHost -HostList $list -CurrentPCName 'PC2026010012'
        [object]::ReferenceEquals($r, $script:Hosts[3]) | Should -BeTrue
    }

    It 'falls back to a __SELF__ row' {
        $self = New-HostRow -AdminID 'SELF' -NewPCName '__SELF__' -OldPCName '__SELF__'
        $list = $script:Hosts + @($self)
        $r = Find-SessionAutoHost -HostList $list -CurrentPCName 'DESKTOP-FACTORY'
        [object]::ReferenceEquals($r, $self) | Should -BeTrue
    }

    It 'returns $null when nothing matches (no default row)' {
        Find-SessionAutoHost -HostList $script:Hosts -CurrentPCName 'DESKTOP-FACTORY' | Should -BeNullOrEmpty
    }

    It 'returns $null for an empty host list' {
        Find-SessionAutoHost -HostList @() -CurrentPCName 'PC2026010002' | Should -BeNullOrEmpty
    }
}

Describe 'Get-SessionHostCandidates' {

    It 'matches the end of NewPCName' {
        $c = @(Get-SessionHostCandidates -HostList $script:Hosts -SearchText '0002')
        $c.Count | Should -Be 1
        $c[0].NewPCName | Should -Be 'PC2026010002'
    }

    It 'does not match the middle of a name' {
        @(Get-SessionHostCandidates -HostList $script:Hosts -SearchText '2601').Count | Should -Be 0
    }

    It 'ignores case and surrounding blanks' {
        @(Get-SessionHostCandidates -HostList $script:Hosts -SearchText '  pc2026010002 ').Count | Should -Be 1
    }

    It 'returns every row for empty search text' {
        @(Get-SessionHostCandidates -HostList $script:Hosts -SearchText '').Count | Should -Be $script:Hosts.Count
    }

    It 'does not match AdminID' {
        # AdminID 51 belongs to PC2026010510; no NewPCName ends with "51"
        @(Get-SessionHostCandidates -HostList $script:Hosts -SearchText '51').Count | Should -Be 0
    }
}

Describe 'Resolve-SessionHostSelection' {

    Context 'empty input' {
        It 'selects nothing when there is no auto-detected host (no default row)' {
            Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '' -AutoHost $null | Should -BeNullOrEmpty
        }

        It 'selects the auto-detected host' {
            $r = Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '' -AutoHost $script:Hosts[2]
            [object]::ReferenceEquals($r, $script:Hosts[2]) | Should -BeTrue
        }

        It 'treats blank-only input as empty' {
            $r = Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '   ' -AutoHost $script:Hosts[2]
            [object]::ReferenceEquals($r, $script:Hosts[2]) | Should -BeTrue
        }
    }

    Context 'PC name input' {
        It 'selects the only host whose name ends with 4+ characters of input' {
            $r = Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '0002'
            [object]::ReferenceEquals($r, $script:Hosts[1]) | Should -BeTrue
        }

        It 'accepts the full PC name' {
            $r = Resolve-SessionHostSelection -HostList $script:Hosts -SearchText 'PC2026010012'
            [object]::ReferenceEquals($r, $script:Hosts[3]) | Should -BeTrue
        }

        It 'does not select on fewer than 4 characters even when one host remains' {
            # "002" ends only PC2026010002, but is too short to count as a choice
            Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '002' | Should -BeNullOrEmpty
        }

        It 'accepts a short PC name typed in full' {
            $list = @((New-HostRow -AdminID '1' -NewPCName 'A1'), (New-HostRow -AdminID '2' -NewPCName 'B2'))
            $r = Resolve-SessionHostSelection -HostList $list -SearchText 'a1'
            [object]::ReferenceEquals($r, $list[0]) | Should -BeTrue
        }

        It 'does not select while two or more hosts remain' {
            $list = $script:Hosts + @(New-HostRow -AdminID '99' -NewPCName 'PC2026020002')
            Resolve-SessionHostSelection -HostList $list -SearchText '0002' | Should -BeNullOrEmpty
        }

        It 'does not select duplicate NewPCName rows' {
            $list = $script:Hosts + @(New-HostRow -AdminID '98' -NewPCName 'PC2026010002')
            Resolve-SessionHostSelection -HostList $list -SearchText 'PC2026010002' | Should -BeNullOrEmpty
        }

        It 'does not select a host whose name only contains the input in the middle' {
            # PC2026010105 is missing from the list; "0105" occurs inside
            # PC2026010510 ("01|0510") but must not select it.
            Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '0105' | Should -BeNullOrEmpty
        }

        It 'overrides the auto-detected host when the input names another host' {
            $r = Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '0012' -AutoHost $script:Hosts[0]
            [object]::ReferenceEquals($r, $script:Hosts[3]) | Should -BeTrue
        }

        It 'selects nothing (not the auto-detected host) while input does not narrow to one' {
            Resolve-SessionHostSelection -HostList $script:Hosts -SearchText '00' -AutoHost $script:Hosts[0] | Should -BeNullOrEmpty
        }
    }

    Context 'full PC name that is also the end of a longer name' {
        BeforeAll {
            $script:Short = New-HostRow -AdminID '1' -NewPCName 'PC-001'
            $script:Long  = New-HostRow -AdminID '2' -NewPCName 'TKY-PC-001'
        }

        It 'selects the exact match (<Label>)' -TestCases @(
            @{ Label = 'short name listed first'; Reverse = $false; Text = 'PC-001' }
            @{ Label = 'long name listed first';  Reverse = $true;  Text = 'PC-001' }
            @{ Label = 'different case';          Reverse = $true;  Text = 'pc-001' }
            @{ Label = 'surrounding blanks';      Reverse = $true;  Text = '  PC-001 ' }
        ) {
            param($Label, $Reverse, $Text)
            $list = if ($Reverse) { @($script:Long, $script:Short) } else { @($script:Short, $script:Long) }
            $r = Resolve-SessionHostSelection -HostList $list -SearchText $Text
            [object]::ReferenceEquals($r, $script:Short) | Should -BeTrue
        }

        It 'selects the longer name when that one is typed in full' {
            $r = Resolve-SessionHostSelection -HostList @($script:Short, $script:Long) -SearchText 'TKY-PC-001'
            [object]::ReferenceEquals($r, $script:Long) | Should -BeTrue
        }

        It 'does not select while the input is only a common ending' {
            Resolve-SessionHostSelection -HostList @($script:Short, $script:Long) -SearchText '-001' | Should -BeNullOrEmpty
        }

        It 'does not select when the exact name is duplicated (case-insensitive)' {
            $list = @($script:Short, $script:Long, (New-HostRow -AdminID '3' -NewPCName 'pc-001'))
            Resolve-SessionHostSelection -HostList $list -SearchText 'PC-001' | Should -BeNullOrEmpty
        }

        It 'selects an exact match shorter than 4 characters' {
            $list = @((New-HostRow -AdminID '1' -NewPCName 'BA1'), (New-HostRow -AdminID '2' -NewPCName 'A1'))
            $r = Resolve-SessionHostSelection -HostList $list -SearchText 'A1'
            [object]::ReferenceEquals($r, $list[1]) | Should -BeTrue
        }
    }
}
