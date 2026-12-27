# ========================================
# Uninstall entries in the registry (used by bloatware_remove.ps1)
# ========================================
# Reads the keys one value at a time with .NET. Get-ItemProperty stops at the
# first damaged value on the PC, even one of an app nobody asked for, and
# reads brackets in a key name as a wildcard.
# ========================================

function Get-UninstallRoot {
    # Scope: Machine = this module can uninstall it, User = only reported
    [PSCustomObject]@{ Scope = 'Machine'; Arch = '64bit'; Hive = 'LocalMachine'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
    [PSCustomObject]@{ Scope = 'Machine'; Arch = '32bit'; Hive = 'LocalMachine'; Path = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall' }
    [PSCustomObject]@{ Scope = 'User';    Arch = 'user';  Hive = 'CurrentUser';  Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
}

function Get-RegistryText {
    param($Key, [string]$Name)
    try { return "$($Key.GetValue($Name))" } catch { return '' }
}

# True when a pattern names nothing, for example "*" or "?*": it would match
# every app on the PC.
function Test-WildcardOnly {
    param([string]$Pattern)
    return (($Pattern -replace '\[[^\]]*\]', '' -replace '[*?\s\[\]`]', '') -eq '')
}

# "App [x64]*" must also find the app that is really called "App [x64]".
function Test-AppNameMatch {
    param([string]$Name, [string]$Pattern, [switch]$ExactMatch)
    if ($ExactMatch) { return ($Name -eq $Pattern) }
    if ($Name -like ($Pattern -replace '([\[\]])', '`$1')) { return $true }
    try { return ($Name -like $Pattern) } catch { return $false }
}

# One object per entry. The same name in the 64-bit and the 32-bit part gives
# two, because each has its own uninstaller.
function Find-UninstallEntry {
    param([Parameter(Mandatory)][string]$Pattern, [switch]$ExactMatch)

    foreach ($root in Get-UninstallRoot) {
        $rootKey = $null
        try { $rootKey = [Microsoft.Win32.Registry]::($root.Hive).OpenSubKey($root.Path) } catch { }
        if ($null -eq $rootKey) { continue }
        try {
            foreach ($keyName in $rootKey.GetSubKeyNames()) {
                $key = $null
                try { $key = $rootKey.OpenSubKey($keyName) } catch { }
                if ($null -eq $key) { continue }
                try {
                    $name = Get-RegistryText $key 'DisplayName'
                    if ([string]::IsNullOrWhiteSpace($name)) { continue }
                    if (-not (Test-AppNameMatch -Name $name -Pattern $Pattern -ExactMatch:$ExactMatch)) { continue }

                    $protected = ''
                    foreach ($flag in 'NoRemove', 'SystemComponent') {
                        if (-not $protected -and (Get-RegistryText $key $flag) -eq '1') { $protected = "$flag=1" }
                    }
                    [PSCustomObject]@{
                        DisplayName          = $name
                        Publisher            = Get-RegistryText $key 'Publisher'
                        DisplayVersion       = Get-RegistryText $key 'DisplayVersion'
                        Scope                = $root.Scope
                        Architecture         = $root.Arch
                        WindowsInstaller     = Get-RegistryText $key 'WindowsInstaller'
                        QuietUninstallString = Get-RegistryText $key 'QuietUninstallString'
                        UninstallString      = Get-RegistryText $key 'UninstallString'
                        Protected            = $protected
                        Hive                 = $root.Hive
                        KeyPath              = "$($root.Path)\$keyName"
                    }
                }
                finally { $key.Close() }
            }
        }
        finally { $rootKey.Close() }
    }
}

# Is this entry still registered? A key that is being deleted counts as gone,
# a key that cannot be opened for another reason counts as still there.
function Test-UninstallEntry {
    param([Parameter(Mandatory)]$Entry)
    try { $key = [Microsoft.Win32.Registry]::($Entry.Hive).OpenSubKey($Entry.KeyPath) }
    catch [System.IO.IOException] { return $false }
    catch { return $true }
    if ($null -eq $key) { return $false }
    try { return ((Get-RegistryText $key 'DisplayName') -eq $Entry.DisplayName) }
    finally { $key.Close() }
}
