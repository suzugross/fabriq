# ========================================
# Pester v5 tests: which profiles profile_delete deletes, and which it leaves
# ========================================
# Target   : modules/standard/profile_delete/profile_delete.ps1
# Run      : powershell.exe -File ./dev/run_tests.ps1
#
# SAFETY: a copy of the module runs in a child powershell.exe whose
# SystemDrive is a folder in TestDrive, so C:\Users of this PC is never the
# base. The profile records and the local accounts are stubs, the folders are
# real folders in TestDrive. The child has no module path and no module
# auto-loading, so the real CIM and account cmdlets cannot be reached. The
# first test checks that.
# ========================================

BeforeAll {
    . "$PSScriptRoot\..\..\_helpers\test_state.ps1"
    $script:RepoRoot = Get-FabriqRepoRoot
    $script:Work = (Get-Item -LiteralPath 'TestDrive:\').FullName.TrimEnd('\')

    # The real guard and result functions, so that they decide as in production.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile(
        (Join-Path $script:RepoRoot 'kernel\common.ps1'), [ref]$null, [ref]$null)
    $script:KernelText = @(foreach ($name in 'New-ModuleResult', 'New-BatchResult', 'Test-FabriqSafePathComponent') {
        $fn = $ast.Find({
            param($node)
            $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name
        }.GetNewClosure(), $true)
        if (-not $fn) { throw "$name not found in kernel/common.ps1" }
        $fn.Extent.Text
    })

    $script:Isolation = @'
param([string]$ModuleScript, [string]$ResultPath, [string]$Drive)
Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management
$env:PSModulePath = ''
$PSModuleAutoLoadingPreference = 'None'
'@

    $script:Stubs = @'
$env:SystemDrive = $Drive
$global:Base = Join-Path $Drive 'Users'
function Show-Info    { param($Message) Write-Host "[INFO] $Message" }
function Show-Success { param($Message) Write-Host "[SUCCESS] $Message" }
function Show-Warning { param($Message) Write-Host "[WARNING] $Message" }
function Show-Error   { param($Message) Write-Host "[ERROR] $Message" }
function Show-Skip    { param($Message) Write-Host "[SKIP] $Message" }
function Show-Separator { }
function Test-AdminPrivilege { $true }
$global:OnConfirm = { }
function Confirm-ModuleExecution { param($Message) & $global:OnConfirm; return $null }
function Import-ModuleCsv {
    param($Path, [switch]$FilterEnabled, $RequiredColumns)
    return ,@(Import-Csv -LiteralPath $Path | Where-Object { $_.Enabled -eq '1' })
}

$global:Records = New-Object System.Collections.ArrayList
$global:Accounts = New-Object System.Collections.ArrayList
$global:OnRemove = { param($Record) }
$global:OnQuery = { }
function Add-Folder { param([string]$Name)
    $null = New-Item -ItemType Directory -Force -Path (Join-Path $global:Base "$Name\Desktop")
    Set-Content -LiteralPath (Join-Path $global:Base "$Name\Desktop\note.txt") -Value 'x'
}
function Add-Record { param([string]$Sid, [string]$Folder, [bool]$Loaded, [bool]$Special)
    [void]$global:Records.Add([PSCustomObject]@{ SID = $Sid; LocalPath = (Join-Path $global:Base $Folder); Loaded = $Loaded; Special = $Special })
}
# A local account that has signed in: account, record and folder
function Add-User { param([string]$Name, [string]$Folder = $Name, [bool]$Loaded)
    [void]$global:Accounts.Add([PSCustomObject]@{ Name = $Name; SID = "S-$Name" })
    Add-Record "S-$Name" $Folder $Loaded
    Add-Folder $Folder
}
function Get-CimInstance { [CmdletBinding()] param([Parameter(Position = 0)]$ClassName)
    & $global:OnQuery
    @($global:Records)
}
function Remove-CimInstance {
    [CmdletBinding()] param([Parameter(ValueFromPipeline)]$InputObject)
    process {
        & $global:OnRemove $InputObject
        $global:Records.Remove($InputObject)
        if (Test-Path -LiteralPath $InputObject.LocalPath) { Remove-Item -LiteralPath $InputObject.LocalPath -Recurse -Force }
    }
}
function Get-LocalUser { [CmdletBinding()] param() @($global:Accounts) }
foreach ($name in 'Public', 'Default', 'Other') { Add-Folder $name }
Add-Record 'S-Service' 'Service' $true $true
'@

    $script:Run = @'
$out = @(& $ModuleScript)
[PSCustomObject]@{
    OutputCount = $out.Count
    Status      = $out[-1].Status
    Message     = $out[-1].Message
    Verified    = $out[-1].Verified
    Folders     = @(Get-ChildItem -LiteralPath $global:Base -Force | ForEach-Object { $_.Name })
    Records     = @($global:Records | Where-Object { -not $_.Special } | ForEach-Object { Split-Path $_.LocalPath -Leaf })
} | ConvertTo-Json | Set-Content -LiteralPath $ResultPath -Encoding UTF8
'@

    # Runs the module for the given user names on the PC described by $Setup.
    function Invoke-ProfileDelete {
        param([string[]]$Users, [scriptblock]$Setup = { }, [switch]$Twice)
        $dir = Join-Path $script:Work ([guid]::NewGuid().ToString('N'))
        $drive = Join-Path $dir 'drive'
        $null = New-Item -ItemType Directory -Path (Join-Path $drive 'Users')
        Copy-Item -LiteralPath (Join-Path $script:RepoRoot 'modules\standard\profile_delete\profile_delete.ps1') -Destination $dir
        Set-Content -LiteralPath (Join-Path $dir 'profile_list.csv') -Encoding Ascii -Value (
            @('Enabled,UserName,Description,Segment') + @($Users | ForEach-Object { "1,$_,," }))
        $first = if ($Twice) { '$null = & $ModuleScript' } else { '' }
        $harness = Join-Path $dir 'harness.ps1'
        Set-Content -LiteralPath $harness -Encoding Ascii -Value (
            @($script:Isolation) + $script:KernelText + @($script:Stubs, $Setup.ToString(), $first, $script:Run))
        $resultPath = Join-Path $dir 'result.json'
        $screen = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $harness `
            -ModuleScript (Join-Path $dir 'profile_delete.ps1') -ResultPath $resultPath -Drive $drive 2>&1 | Out-String -Width 500
        if (-not (Test-Path -LiteralPath $resultPath)) { throw "The module did not finish:`n$screen" }
        $r = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
        $r | Add-Member -NotePropertyName Screen -NotePropertyValue $screen
        return $r
    }

    function Assert-Blocked {
        param($Result, [string]$Reason, [string[]]$Kept)
        $Result.Status | Should -Be 'Error'
        $Result.Verified | Should -BeFalse
        $Result.Screen | Should -Match ([regex]::Escape($Reason))
        foreach ($name in $Kept) { $Result.Folders | Should -Contain $name }
    }
}

Describe 'profile_delete test isolation' {

    It 'cannot reach the real profile and account cmdlets, even by module name' {
        $probe = Join-Path $script:Work 'probe.ps1'
        Set-Content -LiteralPath $probe -Encoding Ascii -Value @($script:Isolation, @'
foreach ($name in 'Get-CimInstance', 'Remove-CimInstance', 'Get-LocalUser', 'CimCmdlets\Remove-CimInstance',
                  'Microsoft.PowerShell.LocalAccounts\Get-LocalUser') {
    if (Get-Command $name -ErrorAction SilentlyContinue) { Write-Output "FOUND $name" } else { Write-Output "none $name" }
}
'@)
        $found = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe)
        @($found -like 'none *').Count | Should -Be 5
        @($found -like 'FOUND *').Count | Should -Be 0
    }
}

Describe 'profile_delete: profiles that are deleted' {

    It 'removes the folder and the record, and nothing else' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro'; Add-User 'hanako' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.OutputCount | Should -Be 1
        ($r.Folders | Sort-Object) -join ',' | Should -Be 'Default,hanako,Other,Public'
        $r.Records | Should -Be @('hanako')
    }

    It 'is Skipped on the second run' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro' } -Twice
        $r.Status | Should -Be 'Skipped'
        $r.Verified | Should -BeTrue
    }

    It 'deletes the profile that Windows named USER.PC' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro' 'taro.PC01' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Folders | Should -Not -Contain 'taro.PC01'
        @($r.Records).Count | Should -Be 0
    }

    It 'deletes both USER (left behind) and USER.PC' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro' 'taro.PC01'; Add-Folder 'taro' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        @($r.Folders -like 'taro*').Count | Should -Be 0
    }

    It 'removes a record whose folder is already gone' {
        $r = Invoke-ProfileDelete 'taro' { Add-Record 'S-old' 'taro' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        @($r.Records).Count | Should -Be 0
    }

    It 'removes a folder that Windows has no record of' {
        $r = Invoke-ProfileDelete 'taro' { Add-Folder 'taro' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Folders | Should -Not -Contain 'taro'
    }

    It 'handles the same user in two rows' {
        $r = Invoke-ProfileDelete 'taro', 'taro' { Add-User 'taro' }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeTrue
        $r.Message | Should -Be 'Success: 1, Skip: 1, Fail: 0'
    }
}

Describe 'profile_delete: what is never deleted' {

    It 'the shared folder <_>' -ForEach 'Public', 'default', 'Default User', 'All Users' {
        $r = Invoke-ProfileDelete $_ { Add-Folder 'Default User'; Add-Folder 'All Users' }
        Assert-Blocked $r 'Shared Windows folder' 'Public', 'Default', 'Default User', 'All Users'
    }

    It 'a link to another folder, and what it points to' {
        $r = Invoke-ProfileDelete 'link' {
            $null = New-Item -ItemType Junction -Path (Join-Path $global:Base 'link') -Value (Join-Path $global:Base 'Other')
        }
        Assert-Blocked $r 'Link to another folder' 'link', 'Other'
    }

    It 'another user that the name matches as a wildcard' {
        $r = Invoke-ProfileDelete 'user[1]' { Add-User 'user1' }
        $r.Status | Should -Be 'Skipped'
        $r.Folders | Should -Contain 'user1'
        $r.Records | Should -Be @('user1')
    }

    It 'a profile in use' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro' 'taro' $true }
        Assert-Blocked $r 'The profile is in use' 'taro'
    }

    It 'a profile whose user signs in after the list was shown' {
        $r = Invoke-ProfileDelete 'taro' {
            Add-User 'taro'
            $global:OnConfirm = { $global:Records | Where-Object { $_.SID -eq 'S-taro' } | ForEach-Object { $_.Loaded = $true } }
        }
        Assert-Blocked $r 'The profile is in use' 'taro'
    }

    It 'either profile when the folder USER belongs to somebody else' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro' 'taro.PC01'; Add-Folder 'taro'; Add-Record 'S-domain-taro' 'taro' }
        Assert-Blocked $r 'belongs to another user' 'taro', 'taro.PC01'
        @($r.Records).Count | Should -Be 2
    }

    It 'a USER.SOMETHING folder without a known owner, which is reported' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro'; Add-Folder 'taro.LAB'; Add-Record 'S-domain-taro' 'taro.LAB'; Add-Folder 'taro2' }
        $r.Status | Should -Be 'Success'
        $r.Folders | Should -Contain 'taro.LAB'
        $r.Folders | Should -Contain 'taro2'
        $r.Message | Should -Be 'Success: 1, Skip: 0, Fail: 0 (not deleted, owner unknown: taro.LAB)'
        $r.Screen | Should -Match '\[WARNING\] Not deleted: .*taro\.LAB'
    }

    It 'the invalid name "<_>"' -ForEach '', '..', 'a\b', 'taro.' {
        $r = Invoke-ProfileDelete $_ { Add-User 'taro' }
        Assert-Blocked $r 'Invalid UserName' 'taro', 'Public', 'Default', 'Other'
    }

    It 'a system profile, or one outside C:\Users' {
        $r = Invoke-ProfileDelete 'Service', 'far' {
            Add-Folder 'Service'
            [void]$global:Accounts.Add([PSCustomObject]@{ Name = 'far'; SID = 'S-far' })
            $far = Join-Path $Drive 'Data\far'; $null = New-Item -ItemType Directory -Path $far
            [void]$global:Records.Add([PSCustomObject]@{ SID = 'S-far'; LocalPath = $far; Loaded = $false; Special = $false })
        }
        Assert-Blocked $r 'Windows system profile' 'Service'
        $r.Screen | Should -Match 'Not a user folder in'
        $r.Records | Should -Be @('far')
    }
}

Describe 'profile_delete: failures are reported' {

    It 'does not touch the folder when Windows refuses, and goes on with the next row' {
        $r = Invoke-ProfileDelete 'taro', 'hanako' {
            Add-User 'taro'; Add-User 'hanako'
            $global:OnRemove = { param($Record) if ($Record.SID -eq 'S-taro') { throw 'in use' } }
        }
        $r.Status | Should -Be 'Partial'
        $r.Verified | Should -BeFalse
        $r.Folders | Should -Contain 'taro'
        $r.Folders | Should -Not -Contain 'hanako'
    }

    It 'fails the verification when the record comes back' {
        $r = Invoke-ProfileDelete 'taro' {
            Add-User 'taro'
            $global:OnRemove = { param($Record) $global:Records.Insert(0, $Record.PSObject.Copy()) }
        }
        $r.Status | Should -Be 'Success'
        $r.Verified | Should -BeFalse
        $r.Screen | Should -Match 'WMI record still present'
    }

    It 'changes nothing when the profiles of the PC cannot be read' {
        $r = Invoke-ProfileDelete 'taro' { Add-User 'taro'; $global:OnQuery = { throw 'WMI is broken' } }
        $r.Status | Should -Be 'Error'
        $r.Message | Should -Match 'Cannot read the user profiles'
        $r.Folders | Should -Contain 'taro'
    }
}
