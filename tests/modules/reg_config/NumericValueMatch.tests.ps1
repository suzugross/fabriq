# ========================================
# Pester v5 tests: reg_hkcu_config / reg_hklm_config compare large numbers
# ========================================
# Target   : modules/standard/reg_hkcu_config/reg_hkcu_config.ps1
#            modules/standard/reg_hklm_config/reg_hklm_config.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# Get-ItemProperty returns a REG_DWORD of 2147483648 or more as UInt32 and a
# REG_QWORD of 9223372036854775808 or more as UInt64. Verification used to
# cast them to the signed type, which throws, and reported a mismatch.
#
# SAFETY: everything is written to one temporary key under HKCU:\Software,
# which AfterAll removes. HKLM is never written: reg_hklm_config runs here
# with a list whose KeyPath is that temporary key. reg_hkcu_config is not run
# as a whole, because it also loads and changes the Default profile hive;
# only its functions are tested.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')
    $script:Leaf = 'FabriqRegTest_' + [guid]::NewGuid().ToString('N')
    $script:Key = "HKCU:\Software\$($script:Leaf)"
    $null = New-Item -Path $script:Key

    function Get-FunctionText {
        param([string]$Path, [string[]]$Name)
        $ast = [System.Management.Automation.Language.Parser]::ParseFile(
            (Join-Path $script:RepoRoot $Path), [ref]$null, [ref]$null)
        foreach ($n in $Name) {
            $fn = $ast.Find({
                param($node)
                $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $n
            }.GetNewClosure(), $true)
            if (-not $fn) { throw "$n not found in $Path" }
            $fn.Extent.Text
        }
    }
}

AfterAll {
    # Only the key made above: a fixed parent and a generated name.
    if ($script:Leaf -match '^FabriqRegTest_[0-9a-f]{32}$' -and $script:Key -eq "HKCU:\Software\$($script:Leaf)") {
        Remove-Item -LiteralPath $script:Key -Recurse -Force
    }
}

Describe '<Module> compares the number that was read back' -ForEach @(
    @{ Module = 'reg_hkcu_config' }
    @{ Module = 'reg_hklm_config' }
) {
    BeforeAll {
        $text = Get-FunctionText -Path "modules\standard\$Module\$Module.ps1" -Name @(
            'ConvertTo-RegistryDWordValue', 'ConvertTo-RegistryQWordValue', 'Test-RegistryValueMatch')
        . ([scriptblock]::Create($text -join "`n"))

        function Set-TestValue {
            param([string]$Type, $Value)
            $null = New-ItemProperty -Path $script:Key -Name 'v' -Value $Value -PropertyType $Type -Force -ErrorAction Stop
        }
        function Test-Match {
            param([string]$Type, [string]$Expected)
            Test-RegistryValueMatch -Path $script:Key -Name 'v' -ExpectedValue $Expected -Type $Type
        }
    }

    It 'DWord <Csv>: reads back as <ReadType> and matches' -ForEach @(
        @{ Csv = '0';           Stored = 0;          ReadType = 'Int32' }
        @{ Csv = '1';           Stored = 1;          ReadType = 'Int32' }
        @{ Csv = '2147483647';  Stored = 2147483647; ReadType = 'Int32' }
        @{ Csv = '2147483648';  Stored = 2147483648; ReadType = 'UInt32' }
        @{ Csv = '4294967295';  Stored = 4294967295; ReadType = 'UInt32' }
        @{ Csv = '0xFFFFFFFF';  Stored = 4294967295; ReadType = 'UInt32' }
        @{ Csv = '-1';          Stored = 4294967295; ReadType = 'UInt32' }
        @{ Csv = '-2147483648'; Stored = 2147483648; ReadType = 'UInt32' }
    ) {
        Set-TestValue DWord (ConvertTo-RegistryDWordValue $Csv)
        $read = (Get-ItemProperty -Path $script:Key -Name 'v').v
        $read.GetType().Name | Should -Be $ReadType
        $read | Should -Be $Stored
        Test-Match DWord $Csv | Should -BeTrue
    }

    It 'QWord <Csv>: reads back as <ReadType> and matches' -ForEach @(
        @{ Csv = '0';                    ReadType = 'Int64' }
        @{ Csv = '4294967295';           ReadType = 'Int64' }
        @{ Csv = '9223372036854775807';  ReadType = 'Int64' }
        @{ Csv = '9223372036854775808';  ReadType = 'UInt64' }
        @{ Csv = '18446744073709551615'; ReadType = 'UInt64' }
        @{ Csv = '0xFFFFFFFFFFFFFFFF';   ReadType = 'UInt64' }
        @{ Csv = '-1';                   ReadType = 'UInt64' }
    ) {
        Set-TestValue QWord (ConvertTo-RegistryQWordValue $Csv)
        (Get-ItemProperty -Path $script:Key -Name 'v').v.GetType().Name | Should -Be $ReadType
        Test-Match QWord $Csv | Should -BeTrue
    }

    It 'matches a value that was read back as a negative Int32' {
        Mock Get-ItemProperty { [PSCustomObject]@{ v = [int]-1 } }
        Test-Match DWord '4294967295' | Should -BeTrue
        Test-Match DWord '4294967294' | Should -BeFalse
    }

    It '<Type> <Stored> does not match <Csv>' -ForEach @(
        @{ Type = 'DWord'; Stored = '4294967295'; Csv = '4294967294' }
        @{ Type = 'DWord'; Stored = '4294967295'; Csv = '1' }
        @{ Type = 'DWord'; Stored = '2147483648'; Csv = '2147483647' }
        @{ Type = 'DWord'; Stored = '1';          Csv = '0' }
        @{ Type = 'DWord'; Stored = '1';          Csv = '-1' }
        @{ Type = 'DWord'; Stored = '1';          Csv = 'abc' }
        @{ Type = 'QWord'; Stored = '18446744073709551615'; Csv = '18446744073709551614' }
        @{ Type = 'QWord'; Stored = '4294967295'; Csv = '-1' }
    ) {
        Set-TestValue $Type (& "ConvertTo-Registry${Type}Value" $Stored)
        Test-Match $Type $Csv | Should -BeFalse
    }

    It 'does not match a one-byte REG_BINARY or a REG_MULTI_SZ with a number' {
        Set-TestValue Binary ([byte[]](1))
        Test-Match DWord '1' | Should -BeFalse
        Test-Match QWord '1' | Should -BeFalse
        Set-TestValue MultiString ([string[]]('1'))
        Test-Match DWord '1' | Should -BeFalse
    }

    It 'does not match a missing value or key' {
        Test-RegistryValueMatch -Path $script:Key -Name 'none' -ExpectedValue '0' -Type DWord | Should -BeFalse
        Test-RegistryValueMatch -Path "$($script:Key)\none" -Name 'v' -ExpectedValue '0' -Type DWord | Should -BeFalse
    }
}

Describe 'reg_hklm_config run as a whole, on the temporary HKCU key' {

    It 'writes large numbers and reports Verified=True' {
        $dir = Join-Path $script:Work 'run'
        $null = New-Item -ItemType Directory -Path $dir
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\reg_hklm_config\reg_hklm_config.ps1') -Destination $dir
        $keyPath = "HKEY_CURRENT_USER\Software\$($script:Leaf)\run"
        Set-Content -LiteralPath (Join-Path $dir 'reg_hklm_list.csv') -Encoding Ascii -Value @(
            'Enabled,AdminID,SettingTitle,KeyPath,KeyName,Type,Value,Segment'
            "1,1,max dword,$keyPath,Max,REG_DWORD,4294967295,"
            "1,2,hex dword,$keyPath,Hex,REG_DWORD,0x80000000,"
            "1,3,small dword,$keyPath,Small,REG_DWORD,1,"
            "1,4,max qword,$keyPath,MaxQ,REG_QWORD,18446744073709551615,"
        )

        # The real result functions, so that Status is decided as in production.
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (@(
            'param([string]$ModuleScript, [string]$ResultPath)'
        ) + @(Get-FunctionText -Path 'kernel\common.ps1' -Name 'New-ModuleResult', 'New-BatchResult') + @(@'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Confirm-ModuleExecution { param($Message) return $null }
function Get-ModuleDataFiles { param($Directory, $Filter) Get-ChildItem -LiteralPath $Directory -Filter $Filter }
function Import-ModuleCsv { param($Path) return ,@(Import-Csv -LiteralPath $Path) }
$out = @(& $ModuleScript)
$out[-1] | Select-Object Status, Message, Verified | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'reg_hklm_config.ps1') -ResultPath $resultPath 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json

        $r.Verified | Should -BeTrue -Because $screen
        $r.Status | Should -Be 'Success'
        $r.Message | Should -Be 'Success: 4, Skip: 0, Fail: 0'

        $written = Get-ItemProperty -Path "$($script:Key)\run"
        $written.Max | Should -Be 4294967295
        $written.Hex | Should -Be 2147483648
        $written.Small | Should -Be 1
        $written.MaxQ | Should -Be ([uint64]::MaxValue)
    }
}
