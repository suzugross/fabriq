# ========================================
# Pester v5 unit tests for printer_driver_install's INF models-section reading
# ========================================
# Functions: modules/standard/printer_driver_config/printer_driver_install.ps1 ::
#            ConvertFrom-InfDecoration / Test-InfDecorationApplies /
#            Test-InfIsPrinterClass / Get-InfModelNames / Get-ValidInfFiles
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# The module body runs on import, so the function definitions are lifted out
# with the AST and evaluated on their own. Nothing outside the function
# bodies is executed.
#
# What is covered is which model names the module offers for an INF on a
# given OS. Windows (setupapi) picks one models section per manufacturer
# from TargetOSVersion decorations ([EPSON.NTamd64.10.0] etc.); the module
# must offer exactly the names of that section. Offering names of a section
# Windows ignores lets auto mode pick an INF whose Add-PrinterDriver then
# fails; offering none blocks a valid driver ("No INF files found").
#
# The EPSON PX-S505 fixtures mirror the section layout of driver package
# PXS505_STD_JP_38005_W64 (DriverVer 3.80.05.00):
#   E1WF1CAJ.INF  x64, names only in [EPSON.NTamd64.10.0]
#   E2WF1CAJ.INF  x64, same name only in [EPSON.NTamd64.5.2]
#   E1BF1CAJ.INF  ARM64, names only in [EPSON.NTarm64]
#   E_WGENEP.INF  Class=USB utility INF, names in 5.2 / 6.1, 6.2 empty
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:ModuleScript = Join-Path $script:RepoRoot 'modules\standard\printer_driver_config\printer_driver_install.ps1'

    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        $script:ModuleScript, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) {
        throw "printer_driver_install.ps1 failed to parse: $($parseErrors[0].Message)"
    }

    $script:Functions = $ast.FindAll(
        { param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] },
        $false)
    foreach ($fn in $script:Functions) {
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    function New-OsInfo {
        param(
            [string]$Arch = 'NTamd64',
            [long]$Major = 10,
            [long]$Minor = 0,
            [long]$Build = 26100,
            $ProductType = 1,
            $SuiteMask = 256
        )
        return [PSCustomObject]@{
            Arch        = $Arch
            Major       = $Major
            Minor       = $Minor
            Build       = $Build
            ProductType = $ProductType
            SuiteMask   = $SuiteMask
        }
    }

    function ConvertTo-Lines {
        param([string]$Text)
        return @($Text -split "`r?`n")
    }

    $script:PrinterVersion = @'
[Version]
Signature       = "$Windows NT$"
ClassGUID       = {4D36E979-E325-11CE-BFC1-08002BE10318}
Class           = Printer
'@

    $script:InfE1WF = $script:PrinterVersion + @'

[Manufacturer]
%EPSON% = EPSON,NTarm64,NTamd64.5.2,NTamd64.10.0

[EPSON]

[EPSON.NTamd64.5.2]

[EPSON.NTamd64.10.0]
;-- Product:01 ----
"EPSON PX-S505 Series" = EPNDRV_Mdl_01,USBPRINT\EPSONPX-S505_Series0C34
"EPSON PX-S505 Series" = EPNDRV_Mdl_01,LPTENUM\EPSONPX-S505_Series0C34
"EPSON PX-S505 Series" = EPNDRV_Mdl_01,WSDPRINT\EPSONPX-S505_Series0C34

[EPSON.NTarm64]

[EPNDRV_Mdl_01.nt]
CopyINF=E_WGENEP.INF
'@

    $script:InfE2WF = $script:PrinterVersion + @'

[Manufacturer]
%EPSON% = EPSON,NTamd64.5.2,NTarm64,NTamd64.10.0

[EPSON]

[EPSON.NTamd64.5.2]
"EPSON PX-S505 Series" = EPNDRV_Mdl_01,USBPRINT\EPSONPX-S505_Series0C34

[EPSON.NTamd64.10.0]

[EPSON.NTarm64]

[EPNDRV_Mdl_01.nt]
CopyINF=E_WGENEP.INF
'@

    $script:InfE1BF = $script:PrinterVersion + @'

[Manufacturer]
%EPSON% = EPSON,NTamd64,NTarm64

[EPSON]

[EPSON.NTamd64]

[EPSON.NTarm64]
"EPSON PX-S505 Series" = EPNDRV_Mdl_01,USBPRINT\EPSONPX-S505_Series0C34

[EPNDRV_Mdl_01.nt]
CopyINF=E_WGENEP.INF
'@

    $script:InfWGenEp = @'
[Version]
Signature       = "$Windows NT$"
ClassGUID       = {36FC9E60-C465-11CF-8056-444553540000}
Class           = USB

[Manufacturer]
%EPSON% = EPSON,NTamd64.5.2,NTamd64.6.1,NTamd64.6.2

[EPSON]

[EPSON.NTamd64.5.2]
"EPSON Printer Utility 008B" =USB_Install_XP, USB\VID_04B8&PID_008B&MI_01

[EPSON.NTamd64.6.1]
"EPSON Printer Utility 008B" =USB_Install, USB\VID_04B8&PID_008B&MI_01

[EPSON.NTamd64.6.2]
; =================== Installation ===================

[USB_Install]
Include=winusb.inf
'@

    # Undecorated-only layout (e.g. FUJIFILM FFLKPJL.inf, Canon LIPS)
    $script:InfUndecorated = $script:PrinterVersion + @'

[Manufacturer]
%MFG% = MFG,NTamd64

[MFG.NTamd64]
"Vendor Model A" = InstallA, USBPRINT\VendorModelA
"Vendor Model B" = InstallB, USBPRINT\VendorModelB

[InstallA.NTamd64]
CopyFiles=FilesA
'@
}

Describe 'ConvertFrom-InfDecoration' {

    It 'treats an empty suffix as the undecorated section' {
        $d = ConvertFrom-InfDecoration -Suffix ''
        $d.Undecorated | Should -BeTrue
    }

    It 'parses Major.Minor' {
        $d = ConvertFrom-InfDecoration -Suffix '10.0'
        $d.Undecorated | Should -BeFalse
        $d.Major       | Should -Be 10
        $d.Minor       | Should -Be 0
        $d.ProductType | Should -BeNullOrEmpty
        $d.Build       | Should -BeNullOrEmpty
    }

    It 'parses Build as the fifth field with empty inner fields (10.0...19041)' {
        $d = ConvertFrom-InfDecoration -Suffix '10.0...19041'
        $d.Major       | Should -Be 10
        $d.ProductType | Should -BeNullOrEmpty
        $d.SuiteMask   | Should -BeNullOrEmpty
        $d.Build       | Should -Be 19041
    }

    It 'parses ProductType and a hexadecimal SuiteMask' {
        $d = ConvertFrom-InfDecoration -Suffix '6.1.3.0x10'
        $d.ProductType | Should -Be 3
        $d.SuiteMask   | Should -Be 16
    }

    It 'rejects a non-version suffix such as Services (DDInstall sections)' {
        ConvertFrom-InfDecoration -Suffix 'Services' | Should -BeNullOrEmpty
        ConvertFrom-InfDecoration -Suffix 'CoInstallers' | Should -BeNullOrEmpty
        ConvertFrom-InfDecoration -Suffix '10.0.Services' | Should -BeNullOrEmpty
    }

    It 'rejects more than five fields and a missing major version' {
        ConvertFrom-InfDecoration -Suffix '10.0.1.0.19041.7' | Should -BeNullOrEmpty
        ConvertFrom-InfDecoration -Suffix '.0' | Should -BeNullOrEmpty
    }
}

Describe 'Test-InfDecorationApplies' {

    It 'accepts versions up to the OS version and rejects newer ones' {
        $os = New-OsInfo -Major 10 -Minor 0 -Build 19045
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '5.2') -OsInfo $os | Should -BeTrue
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.0') -OsInfo $os | Should -BeTrue
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.1') -OsInfo $os | Should -BeFalse
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '11') -OsInfo $os | Should -BeFalse
    }

    It 'compares Build only when it is given' {
        $os = New-OsInfo -Build 19045
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.0...19041') -OsInfo $os | Should -BeTrue
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.0...22000') -OsInfo $os | Should -BeFalse
    }

    It 'requires an equal ProductType when it is given' {
        $client = New-OsInfo -ProductType 1
        $server = New-OsInfo -ProductType 3
        $unknown = New-OsInfo -ProductType $null
        $d = ConvertFrom-InfDecoration '10.0.3'
        Test-InfDecorationApplies -Decoration $d -OsInfo $server  | Should -BeTrue
        Test-InfDecorationApplies -Decoration $d -OsInfo $client  | Should -BeFalse
        Test-InfDecorationApplies -Decoration $d -OsInfo $unknown | Should -BeFalse
    }

    It 'requires the SuiteMask bits to be present in the OS when given' {
        $os = New-OsInfo -SuiteMask 0x110
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.0..0x10') -OsInfo $os | Should -BeTrue
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '10.0..0x2') -OsInfo $os  | Should -BeFalse
    }

    It 'never applies to the undecorated section' {
        Test-InfDecorationApplies -Decoration (ConvertFrom-InfDecoration '') -OsInfo (New-OsInfo) | Should -BeFalse
    }
}

Describe 'Test-InfIsPrinterClass' {

    It 'accepts the printer ClassGUID' {
        Test-InfIsPrinterClass -Lines (ConvertTo-Lines $script:InfE1WF) | Should -BeTrue
    }

    It 'rejects another ClassGUID (E_WGENEP.INF, Class=USB)' {
        Test-InfIsPrinterClass -Lines (ConvertTo-Lines $script:InfWGenEp) | Should -BeFalse
    }

    It 'compares the GUID case-insensitively' {
        $lines = ConvertTo-Lines "[Version]`nClassGUID = {4d36e979-e325-11ce-bfc1-08002be10318} ; printer"
        Test-InfIsPrinterClass -Lines $lines | Should -BeTrue
    }

    It 'falls back to the Class name when no GUID literal is given' {
        Test-InfIsPrinterClass -Lines (ConvertTo-Lines "[Version]`nClass = Printer`nClassGUID = %PrinterGuid%") | Should -BeTrue
        Test-InfIsPrinterClass -Lines (ConvertTo-Lines "[Version]`nClass = USB") | Should -BeFalse
    }

    It 'keeps an INF that declares no class (behaviour before the check existed)' {
        Test-InfIsPrinterClass -Lines (ConvertTo-Lines "[Version]`nSignature = `"`$Windows NT`$`"") | Should -BeTrue
    }

    It 'ignores Class entries outside [Version]' {
        $lines = ConvertTo-Lines "[Version]`nClassGUID = {4D36E979-E325-11CE-BFC1-08002BE10318}`n[Other]`nClass = USB"
        Test-InfIsPrinterClass -Lines $lines | Should -BeTrue
    }
}

Describe 'Get-InfModelNames' {

    Context 'EPSON PX-S505 package (3.80.05)' {

        It 'E1WF1CAJ.INF offers the 10.0 section name on Windows 10/11' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE1WF) -OsInfo (New-OsInfo)
            @($r.ModelNames) | Should -Be @('EPSON PX-S505 Series')
            @($r.SelectedSections) | Should -Be @('[EPSON.NTamd64.10.0]')
        }

        It 'E1WF1CAJ.INF offers the same name on Windows Server 2022' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE1WF) -OsInfo (New-OsInfo -Build 20348 -ProductType 3)
            @($r.ModelNames) | Should -Be @('EPSON PX-S505 Series')
        }

        It 'E2WF1CAJ.INF offers nothing on Windows 10/11 (its 10.0 section is empty)' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE2WF) -OsInfo (New-OsInfo)
            @($r.ModelNames).Count | Should -Be 0
            @($r.SelectedSections) | Should -Be @('[EPSON.NTamd64.10.0]')
        }

        It 'E1WF and E2WF swap roles below Windows 10 (no double offer)' {
            $os81 = New-OsInfo -Major 6 -Minor 3 -Build 9600
            @((Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE1WF) -OsInfo $os81).ModelNames).Count | Should -Be 0
            @((Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE2WF) -OsInfo $os81).ModelNames) | Should -Be @('EPSON PX-S505 Series')
        }

        It 'E1BF1CAJ.INF (ARM64) offers nothing on x64 and NTarm64 is not read' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfE1BF) -OsInfo (New-OsInfo)
            @($r.ModelNames).Count | Should -Be 0
        }

        It 'E_WGENEP.INF offers nothing on Windows 10/11 (6.2 section is empty)' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfWGenEp) -OsInfo (New-OsInfo)
            @($r.ModelNames).Count | Should -Be 0
        }

        It 'E_WGENEP.INF would offer utility names on Windows 7 (why the class check exists)' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfWGenEp) -OsInfo (New-OsInfo -Major 6 -Minor 1 -Build 7601)
            @($r.ModelNames) | Should -Be @('EPSON Printer Utility 008B')
        }
    }

    Context 'Undecorated and mixed layouts' {

        It 'reads an undecorated-only INF as before' {
            $r = Get-InfModelNames -Lines (ConvertTo-Lines $script:InfUndecorated) -OsInfo (New-OsInfo)
            @($r.ModelNames) | Should -Be @('Vendor Model A', 'Vendor Model B')
        }

        It 'uses only the 10.0 section when 6.0 and 10.0 carry different names' {
            $text = @'
[X.NTamd64.6.0]
"Old Name" = Inst, HWID1
[X.NTamd64.10.0]
"New Name" = Inst, HWID1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('New Name')
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo -Major 6 -Minor 1 -Build 7601)).ModelNames) | Should -Be @('Old Name')
        }

        It 'falls back to the undecorated section when no decorated one applies' {
            $text = @'
[X.NTamd64]
"Base Name" = Inst, HWID1
[X.NTamd64.10.0...99999]
"Future Name" = Inst, HWID1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('Base Name')
        }

        It 'does not fall back when the applicable decorated section is empty' {
            $text = @'
[X.NTamd64]
"Base Name" = Inst, HWID1
[X.NTamd64.10.0]
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames).Count | Should -Be 0
        }

        It 'selects per models-section name (two manufacturers)' {
            $text = @'
[A.NTamd64.6.1]
"A Old" = Inst, HWID1
[A.NTamd64.10.0]
"A New" = Inst, HWID1
[B.NTamd64]
"B Model" = Inst, HWID2
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('A New', 'B Model')
        }

        It 'ignores non-version decorated sections such as .Services' {
            $text = @'
[X.NTamd64]
"Real Model" = Inst, HWID1
[X.NTamd64.Services]
"Not A Model" = 1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('Real Model')
        }

        It 'prefers the higher Build within the same Major.Minor' {
            $text = @'
[X.NTamd64.10.0]
"Generic" = Inst, HWID1
[X.NTamd64.10.0...19041]
"Build 19041" = Inst, HWID1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo -Build 26100)).ModelNames) | Should -Be @('Build 19041')
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo -Build 17763)).ModelNames) | Should -Be @('Generic')
        }

        It 'picks the ProductType section matching the OS' {
            $text = @'
[X.NTamd64]
"Any" = Inst, HWID1
[X.NTamd64.10.0.1]
"Client" = Inst, HWID1
[X.NTamd64.10.0.3]
"Server" = Inst, HWID1
'@
            $lines = ConvertTo-Lines $text
            @((Get-InfModelNames -Lines $lines -OsInfo (New-OsInfo -ProductType 1)).ModelNames) | Should -Be @('Client')
            @((Get-InfModelNames -Lines $lines -OsInfo (New-OsInfo -ProductType 3)).ModelNames) | Should -Be @('Server')
            @((Get-InfModelNames -Lines $lines -OsInfo (New-OsInfo -ProductType $null)).ModelNames) | Should -Be @('Any')
        }

        It 'reads a header with a trailing comment and is case-insensitive' {
            $text = @'
[x.ntamd64.10.0]   ; models
"Model" = Inst, HWID1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('Model')
        }

        It 'merges a section that is split over two headers' {
            $text = @'
[X.NTamd64.10.0]
"Model 1" = Inst, HWID1
[Other]
"Unrelated" = 1
[X.NTamd64.10.0]
"Model 2" = Inst, HWID2
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo)).ModelNames) | Should -Be @('Model 1', 'Model 2')
        }

        It 'reads NTx86 sections on a 32-bit OS and ignores NTamd64 ones' {
            $text = @'
[X.NTamd64.10.0]
"x64 Model" = Inst, HWID1
[X.NTx86.10.0]
"x86 Model" = Inst, HWID1
'@
            @((Get-InfModelNames -Lines (ConvertTo-Lines $text) -OsInfo (New-OsInfo -Arch 'NTx86')).ModelNames) | Should -Be @('x86 Model')
        }
    }
}

Describe 'Get-ValidInfFiles' {

    BeforeAll {
        $script:PkgDir = Join-Path $TestDrive 'PXS505_STD_JP_38005_W64'
        New-Item -ItemType Directory -Path $script:PkgDir -Force | Out-Null

        # The EPSON printer INFs are UTF-16LE with BOM; E_WGENEP.INF is ANSI.
        $unicode = [System.Text.Encoding]::Unicode
        [System.IO.File]::WriteAllText((Join-Path $script:PkgDir 'e1wf1caj.inf'), ($script:InfE1WF -replace "`r?`n", "`r`n"), $unicode)
        [System.IO.File]::WriteAllText((Join-Path $script:PkgDir 'e2wf1caj.inf'), ($script:InfE2WF -replace "`r?`n", "`r`n"), $unicode)
        [System.IO.File]::WriteAllText((Join-Path $script:PkgDir 'e1bf1caj.inf'), ($script:InfE1BF -replace "`r?`n", "`r`n"), $unicode)
        [System.IO.File]::WriteAllText((Join-Path $script:PkgDir 'e_wgenep.inf'), ($script:InfWGenEp -replace "`r?`n", "`r`n"), [System.Text.Encoding]::ASCII)
    }

    It 'offers only E1WF1CAJ.INF with the PX-S505 name on Windows 10/11' {
        $r = @(Get-ValidInfFiles -FolderPath $script:PkgDir -BasePath $script:PkgDir -OsInfo (New-OsInfo))
        $r.Count | Should -Be 1
        $r[0].Name | Should -Be 'e1wf1caj.inf'
        @($r[0].ModelNames) | Should -Be @('EPSON PX-S505 Series')
    }

    It 'still reads an undecorated-only INF' {
        $dir = Join-Path $TestDrive 'Undecorated'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $dir 'fflkpjl.inf'), ($script:InfUndecorated -replace "`r?`n", "`r`n"), [System.Text.Encoding]::ASCII)
        $r = @(Get-ValidInfFiles -FolderPath $dir -BasePath $dir -OsInfo (New-OsInfo))
        $r.Count | Should -Be 1
        @($r[0].ModelNames) | Should -Be @('Vendor Model A', 'Vendor Model B')
    }
}
