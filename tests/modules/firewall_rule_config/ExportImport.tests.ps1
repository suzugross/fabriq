# ========================================
# Pester v5 tests: firewall_rule_config keeps earlier snapshots, refuses a
# damaged file, and puts the old policy back when an import goes wrong
# ========================================
# Target   : modules/standard/firewall_rule_config
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The real firewall is never touched: a copy of the module is used, and the
# function that starts netsh.exe is replaced in that copy. The stand-in keeps
# the rules in a list. It behaves like the real netsh (seen on Windows 11):
#   - export does not overwrite a file
#   - import of a damaged file succeeds and leaves no rules or fewer rules
#   - import of something else (for example a text file) fails, no change
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real result functions, so that Status is decided as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'New-ModuleResult', 'New-BatchResult') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    # Read without a scope name: inside the module, "script:" is the module script.
    $script:Fw = @{}
    function Add-Log { param($Tag, $Message) $Fw.Log.Add("[$Tag] $Message") }
    function Show-Info    { param($Message) Add-Log INFO $Message }
    function Show-Success { param($Message) Add-Log SUCCESS $Message }
    function Show-Warning { param($Message) Add-Log WARNING $Message }
    function Show-Error   { param($Message) Add-Log ERROR $Message }
    function Show-Skip    { param($Message) Add-Log SKIP $Message }
    function Show-Separator { }
    function Test-AdminPrivilege { $true }
    function Resolve-ModuleDataPath { param($Path, [switch]$ForWrite) $Path }
    function Confirm-ModuleExecution { param($Message) & $Fw.OnConfirm }
    function Import-ModuleCsv {
        param($Path, [switch]$FilterEnabled, $RequiredColumns)
        ,@(Import-Csv -LiteralPath $Path -Encoding UTF8 | Where-Object { $_.Enabled -eq '1' })
    }
    function Get-CimInstance { [PSCustomObject]@{ Caption = 'Test OS' } }
    function Get-NetFirewallRule { $Fw.Rules | ForEach-Object { [PSCustomObject]@{ Name = $_; DisplayName = $_ } } }
    function Get-NetFirewallProfile { [PSCustomObject]@{ Name = 'Public'; Enabled = 'True' } }

    $script:FakeNetsh = @'

function Invoke-NetshCapture {
    param([string[]]$Arguments)
    $global:LASTEXITCODE = 0
    $Fw.Calls.Add($Arguments[1])
    if ($Arguments[1] -eq 'export') {
        if ($Fw.ExportFails -or [System.IO.File]::Exists($Arguments[2])) { $global:LASTEXITCODE = 1; return 'cannot create' }
        [System.IO.File]::WriteAllText($Arguments[2], (($Fw.Rules -join "`n") + "`n#" + ('x' * 2000)))
        if ($Fw.OnExport) { & $Fw.OnExport }
        return 'Ok.'
    }
    if ($Arguments[1] -eq 'import') {
        $text = [System.IO.File]::ReadAllText($Arguments[2])
        if ($Fw.ImportFails -gt 0 -or $text -eq 'hello') { $Fw.ImportFails--; $global:LASTEXITCODE = 1; return 'not a policy file' }
        $Fw.Rules = @($text -split "`n" | Where-Object { $_ -and $_ -notlike '#*' -and $_ -ne 'DAMAGED' })
        if ($Fw.OnImport) { & $Fw.OnImport }
        return 'Ok.'
    }
    return 'rules'
}
'@

    $script:Header = 'Enabled,Mode,SourcePath,DestinationPath,IAcknowledgeReplace,Description,Segment'
    function Invoke-Fw {
        # Rows: CSV lines. None = the CSV as it is now.
        param([string]$Script, [string[]]$Rows, [string]$Head = $script:Header)
        if ($Rows) {
            [System.IO.File]::WriteAllText($script:Csv, ((@($Head) + $Rows) -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding $true))
        }
        $Fw.Log.Clear(); $Fw.Calls.Clear()
        & (Join-Path $script:Module "firewall_rule_$Script.ps1") 6>$null | Select-Object -Last 1
    }
    function Get-Log { $Fw.Log -join "`n" }
    function Get-CsvRows { @(Import-Csv -LiteralPath $script:Csv -Encoding UTF8) }
    function Get-Kept { @(Get-ChildItem -LiteralPath (Join-Path $script:Module 'backup') -Filter 'before_import_*') }
    function New-Snapshot {
        # A saved snapshot with rules a,b,c. The computer then has x,y.
        param([string]$Name = 'snap')
        $Fw.Rules = @('a', 'b', 'c')
        (Invoke-Fw export "1,Export,,$($script:Case)\$Name,0,s,").Status | Should -Be 'Success'
        $Fw.Rules = @('x', 'y')
        "$($script:Case)\$Name"
    }
    $script:Number = 0
}

Describe 'firewall_rule_config' {

    BeforeEach {
        $script:Number++
        $script:Case = Join-Path $script:Work "c$($script:Number)"
        $script:Module = Join-Path $script:Case 'module'
        New-Item -ItemType Directory -Path $script:Case | Out-Null
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\firewall_rule_config') -Destination $script:Module -Recurse
        Get-ChildItem -LiteralPath (Join-Path $script:Module 'backup') -Directory | Should -BeNullOrEmpty
        Add-Content -LiteralPath (Join-Path $script:Module 'lib\FirewallPolicy.ps1') -Value $script:FakeNetsh -Encoding Ascii
        $script:Csv = Join-Path $script:Module 'firewall_rule_list.csv'
        $Fw.Rules = @('a', 'b', 'c'); $Fw.ExportFails = $false; $Fw.ImportFails = 0
        $Fw.OnExport = $null; $Fw.OnImport = $null; $Fw.OnConfirm = { }
        $Fw.Log = New-Object 'System.Collections.Generic.List[string]'
        $Fw.Calls = New-Object 'System.Collections.Generic.List[string]'
    }

    Context 'export' {
        It 'saves, and the added row restores the snapshot' {
            $r = Invoke-Fw export '1,Export,,,0,snap,'
            $r.Status | Should -Be 'Success'
            $r.Verified | Should -BeTrue
            $row = (Get-CsvRows)[-1]
            $row.Mode | Should -Be 'Import'
            $row.Enabled | Should -Be '0'

            $Fw.Rules = @('x')
            $r = Invoke-Fw import "1,Import,$($row.SourcePath),,1,back,"
            $r.Status | Should -Be 'Success'
            $r.Verified | Should -BeTrue
            $Fw.Rules -join ',' | Should -Be 'a,b,c'
            Get-Kept | Should -BeNullOrEmpty
        }

        It 'keeps the earlier snapshots in a fixed folder' {
            $folder = "$($script:Case)\fixed"
            (Invoke-Fw export "1,Export,,$folder,0,one,").Status | Should -Be 'Success'
            $hash = (Get-FileHash -LiteralPath "$folder\policy.wfw").Hash
            $Fw.Rules = @('n')
            1..2 | ForEach-Object { (Invoke-Fw export "1,Export,,$folder,0,again,").Status | Should -Be 'Success' }
            (Get-FileHash -LiteralPath "$folder\policy.wfw").Hash | Should -Be $hash
            $new = @(Get-ChildItem -LiteralPath $folder -Directory)
            $new.Count | Should -Be 2
            $new[0].Name | Should -Match "^$([regex]::Escape($env:COMPUTERNAME))_\d{8}_\d{6}"
            (Get-CsvRows)[-1].SourcePath | Should -Match ([regex]::Escape("$folder\$($env:COMPUTERNAME)_"))
        }

        It 'saves both rows that have no folder' {
            $r = Invoke-Fw export '1,Export,,,0,one,', '1,Export,,,0,two,'
            $r.Status | Should -Be 'Success'
            @(Get-ChildItem -LiteralPath "$($script:Module)\backup" -Recurse -Filter policy.wfw).Count | Should -Be 2
        }

        It 'counts a relative folder from the backup folder, like the import' {
            (Invoke-Fw export '1,Export,,pc1\base,0,x,').Status | Should -Be 'Success'
            Test-Path -LiteralPath "$($script:Module)\backup\pc1\base\policy.wfw" | Should -BeTrue
            (Invoke-Fw import '1,Import,pc1\base,,1,x,').Verified | Should -BeTrue
        }

        It 'handles brackets in the path' {
            (Invoke-Fw export "1,Export,,$($script:Case)\d[1],0,x,").Status | Should -Be 'Success'
            $Fw.Rules = @('x')
            (Invoke-Fw import "1,Import,$($script:Case)\d[1],,1,x,").Verified | Should -BeTrue
            $Fw.Rules -join ',' | Should -Be 'a,b,c'
        }

        It 'adds a complete row when the header is in quotes' {
            $head = '"' + ($script:Header -replace ',', '","') + '"'
            (Invoke-Fw export '"1","Export","","","0","q","S1"' -Head $head).Status | Should -Be 'Success'
            $row = (Get-CsvRows)[-1]
            $row.Mode | Should -Be 'Import'
            $row.Segment | Should -Be 'S1'
            $row.SourcePath | Should -Match 'policy\.wfw$'
        }

        It 'records only rules that were there before and after the save' {
            $Fw.OnExport = { $Fw.Rules = @('b', 'c', 'late') }
            (Invoke-Fw export "1,Export,,$($script:Case)\s,0,x,").Verified | Should -BeTrue
            (Get-Content -LiteralPath "$($script:Case)\s\rule_names.txt") -join ',' | Should -Be 'b,c'
        }

        It 'stops a row that cannot be used and still does the other row' {
            $r = Invoke-Fw export '1,Export,,\nodrive,0,bad,', '1,Export,,,0,good,', '1,Exprot,,,0,typo,'
            $r.Status | Should -Be 'Partial'
            $r.Message | Should -Match 'Success: 1, Skip: 0, Fail: 2'
        }
    }

    Context 'import' {
        It 'changes nothing when the file is not the one in the manifest' {
            $folder = New-Snapshot
            [System.IO.File]::WriteAllText("$folder\policy.wfw", 'DAMAGED')
            $r = Invoke-Fw import "1,Import,$folder,,1,x,"
            $r.Status | Should -Be 'Error'
            Get-Log | Should -Match 'SHA256 differs'
            $Fw.Calls | Should -BeNullOrEmpty
            $Fw.Rules -join ',' | Should -Be 'x,y'
        }

        It 'puts the old policy back when <What>' -ForEach @(
            @{ What = 'no rules are left'; Text = 'DAMAGED'; Sidecar = $false; Log = 'no rules present' }
            @{ What = 'rules are missing'; Text = "a`nb"; Sidecar = $true; Log = '1 of 3 expected rules missing.*: c' }
            @{ What = 'netsh refuses the file'; Text = 'hello'; Sidecar = $false; Log = 'exit=1' }
        ) {
            $folder = New-Snapshot
            [System.IO.File]::WriteAllText("$folder\policy.wfw", $Text)
            Remove-Item -LiteralPath "$folder\manifest.txt"
            if (-not $Sidecar) { Remove-Item -LiteralPath "$folder\rule_names.txt" }
            $r = Invoke-Fw import "1,Import,$folder,,1,x,"
            $r.Status | Should -Be 'Error'
            $r.Verified | Should -Not -BeTrue
            Get-Log | Should -Match $Log
            Get-Log | Should -Match 'The previous policy is back'
            $Fw.Rules -join ',' | Should -Be 'x,y'
            Get-Kept | Should -BeNullOrEmpty
        }

        It 'keeps the saved policy and says where when it cannot be put back' {
            $folder = New-Snapshot
            $Fw.ImportFails = 2
            $r = Invoke-Fw import "1,Import,$folder,,1,x,"
            $r.Status | Should -Be 'Error'
            $kept = Get-Kept
            $kept.Count | Should -Be 1
            Get-Log | Should -Match ([regex]::Escape($kept[0].FullName))
            Get-Content -LiteralPath $kept[0].FullName -TotalCount 1 | Should -Be 'x'
        }

        It 'does not import when the current policy cannot be saved' {
            $folder = New-Snapshot
            $Fw.ExportFails = $true
            (Invoke-Fw import "1,Import,$folder,,1,x,").Status | Should -Be 'Error'
            $Fw.Calls | Should -Not -Contain 'import'
            $Fw.Rules -join ',' | Should -Be 'x,y'
        }

        It 'does not call a file without any sidecar verified' {
            $folder = New-Snapshot
            Get-ChildItem -LiteralPath $folder | Where-Object Name -ne 'policy.wfw' | Remove-Item
            $r = Invoke-Fw import "1,Import,$folder,,1,x,"
            $r.Status | Should -Be 'Success'
            $r.Verified | Should -BeNullOrEmpty
            $r.Message | Should -Match 'could not be verified'
            $Fw.Rules -join ',' | Should -Be 'a,b,c'
        }

        It 'keeps an import whose rule count alone differs, and the old policy' {
            $folder = New-Snapshot
            Remove-Item -LiteralPath "$folder\rule_names.txt"
            $Fw.OnImport = { $Fw.Rules += 'added by Windows' }
            $r = Invoke-Fw import "1,Import,$folder,,1,x,"
            $r.Status | Should -Be 'Success'
            $r.Verified | Should -BeFalse
            $Fw.Rules -join ',' | Should -Be 'a,b,c,added by Windows'
            (Get-Kept).Count | Should -Be 1
        }

        It 'accepts rules that Windows adds after the import' {
            $folder = New-Snapshot
            $Fw.OnImport = { $Fw.Rules += 'added by Windows' }
            (Invoke-Fw import "1,Import,$folder,,1,x,").Verified | Should -BeTrue
        }

        It 'needs the acknowledgement' {
            $folder = New-Snapshot
            (Invoke-Fw import "1,Import,$folder,,0,x,").Status | Should -Be 'Error'
            $Fw.Calls | Should -BeNullOrEmpty
        }

        It 'fails for a wrong Mode, and skips when there is nothing to import' {
            (Invoke-Fw import '1,Improt,a,,1,x,').Status | Should -Be 'Error'
            (Invoke-Fw import '1,Export,,,0,x,').Status | Should -Be 'Skipped'
        }

        It 'changes nothing when the operator says no' {
            $folder = New-Snapshot
            $Fw.OnConfirm = { New-ModuleResult -Status 'Cancelled' -Message 'x' }
            (Invoke-Fw import "1,Import,$folder,,1,x,").Status | Should -Be 'Cancelled'
            $Fw.Calls | Should -BeNullOrEmpty
        }
    }
}
