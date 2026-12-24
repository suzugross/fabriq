# ========================================
# Fabriq test rig - look at and operate the test VM's desktop
# ========================================
# WinRM runs in session 0 and cannot see the desktop. This script registers a
# one-time task for the signed-in user, runs a job script on that desktop,
# prints what the job reported and brings its screenshots back as PNG files.
# It can run while a module started by 'FabriqRigInteractive' waits at a dialog.
#
# Usage:
#   powershell.exe -File dev\test_rig\vm_screen.ps1 -Job dev\test_rig\screen_jobs\look.ps1
#   powershell.exe -File dev\test_rig\vm_screen.ps1 -Job <job.ps1> [-Seconds 90] [-OutDir <folder>] [-RunLevel Limited]
#   The password comes from FABRIQ_TESTVM_PW (process or user variable).
# Exit code: 0 = the job ran to its end, 1 = error, timeout or nobody signed in.
#
# In a job:
#   Say <text>                  report a line
#   List                        report the visible windows (handle|class|title)
#   Shot <name>                 screenshot -> <OutDir>\<name>.png
#   WaitWin <title> [<sec>]     wait for a window; $true / $false
#   Push <title> <regex>        click the button whose name matches
#   At <x> <y>                  click, relative to the window found last
#   Click <x> <y>               click, screen coordinates
#   Keys <keys>                 SendKeys to the window that has the focus
#   <title> is the exact title or a wildcard ('* 3.14').
#
# Limits:
#   - Only for the test VM. Never use it on the development PC or the host.
#   - The UAC prompt, the sign-in screen and a locked screen cannot be operated.
#   - 'exit' in a job skips its end mark, so the run is reported as a timeout.
#   - Take a Shot before and after a click, and look at both.
#   - A console window may need a click on its title bar before Keys.
#   - A job with non-ASCII text must be saved as UTF-8.
# Power-on and snapshots are not reachable from here: ask the user.
# ========================================
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Job,
    [int]$Seconds = 20,
    [string]$OutDir = (Join-Path $env:TEMP 'fabriq_vm_shots'),
    [ValidateSet('Highest', 'Limited')][string]$RunLevel = 'Highest',
    [string]$ComputerName = '10.1.10.8',
    [string]$User = 'FabriqTest'
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$id = "$PID"
$dir = 'C:\fabriq_test\screen'

# --- functions a job can use (runs on the VM's desktop) ---
$prelude = @'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public class RigScreen {
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc c, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    public struct Rect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out Rect r);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint x, uint y, uint d, IntPtr e);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int t, uint f);
    public static List<string> All() {
        var found = new List<string>();
        EnumWindows((h, l) => {
            if (IsWindowVisible(h)) {
                var title = new StringBuilder(300); GetWindowText(h, title, 300);
                var cls = new StringBuilder(100); GetClassName(h, cls, 100);
                if (title.Length > 0 || cls.ToString() == "ConsoleWindowClass") found.Add(h.ToInt64() + "|" + cls + "|" + title);
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
"@
function Say($Text) { Add-Content -LiteralPath '__DIR__\out___ID__.txt' -Value ([string]$Text) -Encoding UTF8 }
function List { [RigScreen]::All() | ForEach-Object { Say "  win $_" } }
function Shot($Name) {
    $area = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bitmap = New-Object System.Drawing.Bitmap $area.Width, $area.Height
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.CopyFromScreen($area.Left, $area.Top, 0, 0, $area.Size)
    $bitmap.Save("__DIR__\shot___ID___$Name.png")
    $graphics.Dispose(); $bitmap.Dispose()
}
function Find-Window($Title) {
    $match = @([RigScreen]::All() | Where-Object { $t = $_.Split('|', 3)[2]; $t -eq $Title -or $t -like $Title })
    if ($match.Count -eq 0) { return $false }
    $script:Handle = [IntPtr][long]$match[0].Split('|')[0]
    $rect = New-Object RigScreen+Rect
    [void][RigScreen]::GetWindowRect($script:Handle, [ref]$rect)
    $script:Window = $rect
    return $true
}
function WaitWin($Title, $Sec = 20) {
    foreach ($i in 1..($Sec * 2)) {
        if (Find-Window $Title) { Start-Sleep -Milliseconds 700; return (Find-Window $Title) }
        Start-Sleep -Milliseconds 500
    }
    Say "no window: $Title"
    return $false
}
function Click($X, $Y) {
    [void][RigScreen]::SetCursorPos($X, $Y); Start-Sleep -Milliseconds 250
    [RigScreen]::mouse_event(2, 0, 0, 0, [IntPtr]::Zero); [RigScreen]::mouse_event(4, 0, 0, 0, [IntPtr]::Zero)
    Start-Sleep -Milliseconds 400
}
function At($X, $Y) { Click ($script:Window.Left + $X) ($script:Window.Top + $Y) }
function Keys($Text) { [System.Windows.Forms.SendKeys]::SendWait($Text); Start-Sleep -Milliseconds 300 }
function Push($Title, $NamePattern) {
    if (-not (Find-Window $Title)) { Say "no window: $Title"; return $false }
    [void][RigScreen]::SetWindowPos($script:Handle, [IntPtr](-1), 0, 0, 0, 0, 3)
    Start-Sleep -Milliseconds 200
    # A classic dialog can show its buttons as panes of the class Button
    $element = [System.Windows.Automation.AutomationElement]
    $isButton = New-Object System.Windows.Automation.OrCondition(
        (New-Object System.Windows.Automation.PropertyCondition($element::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)),
        (New-Object System.Windows.Automation.PropertyCondition($element::ClassNameProperty, 'Button')))
    $button = $element::FromHandle($script:Handle).FindAll(
        [System.Windows.Automation.TreeScope]::Descendants, $isButton) |
        Where-Object { $_.Current.Name -match $NamePattern } | Select-Object -First 1
    if (-not $button) { Say "no button $NamePattern in $Title"; return $false }
    $name = $button.Current.Name
    $box = $button.Current.BoundingRectangle
    Click ([int]($box.X + $box.Width / 2)) ([int]($box.Y + $box.Height / 2))
    Say "pushed $name"
    return $true
}
'@.Replace('__DIR__', $dir).Replace('__ID__', $id)

$body = $prelude + "`r`ntry {`r`n" + (Get-Content -LiteralPath $Job -Raw -Encoding UTF8) +
    "`r`n} catch { Say `"ERROR `$_`" }`r`nSay '##end'`r`n"

$password = $env:FABRIQ_TESTVM_PW
if (-not $password) { $password = [Environment]::GetEnvironmentVariable('FABRIQ_TESTVM_PW', 'User') }
if (-not $password) { Write-Host '[ERROR] FABRIQ_TESTVM_PW is not set' -ForegroundColor Red; exit 1 }
# ".\" keeps working right after the VM leaves a domain
$credential = New-Object pscredential(".\$User", (ConvertTo-SecureString $password -AsPlainText -Force))

$finished = $false
$session = New-PSSession -ComputerName $ComputerName -Credential $credential
try {
    Invoke-Command -Session $session -ArgumentList $dir, $id, $body, $Seconds, $RunLevel -ScriptBlock {
        param($dir, $id, $body, $seconds, $level)
        if (-not (Test-Path -LiteralPath $dir)) {
            $null = New-Item -ItemType Directory -Path $dir -Force
            # A Limited job must be able to write its output here
            $null = icacls $dir /grant '*S-1-5-32-545:(OI)(CI)M'
        }
        $shell = Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" | Select-Object -First 1
        if (-not $shell) { '[ERROR] nobody is signed in on the VM'; return }
        $user = ($shell | Invoke-CimMethod -MethodName GetOwner).User
        "desktop of $user on $env:COMPUTERNAME"

        # With BOM: PowerShell 5.1 needs it for non-ASCII text
        [IO.File]::WriteAllText("$dir\job_$id.ps1", $body, (New-Object Text.UTF8Encoding $true))
        $task = "FabriqScreenJob$id"
        $action = New-ScheduledTaskAction -Execute conhost.exe -Argument "--headless powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File $dir\job_$id.ps1"
        $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel $level
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -MultipleInstances Parallel
        $null = Register-ScheduledTask -TaskName $task -Action $action -Principal $principal -Settings $settings -Force
        try {
            Start-ScheduledTask -TaskName $task
            $out = @()
            foreach ($i in 1..($seconds * 2)) {
                Start-Sleep -Milliseconds 500
                $out = @(Get-Content -LiteralPath "$dir\out_$id.txt" -Encoding UTF8 -ErrorAction SilentlyContinue)
                if ($out -contains '##end') { break }
            }
            $out
            if ($out -notcontains '##end') { "[ERROR] timeout after $seconds s (the job may still be running)" }
        }
        finally { Unregister-ScheduledTask -TaskName $task -Confirm:$false }
    } | ForEach-Object { if ($_ -eq '##end') { $finished = $true } else { Write-Host $_ } }

    $null = New-Item -ItemType Directory -Path $OutDir -Force
    $shots = @(Invoke-Command -Session $session -ArgumentList $dir, $id -ScriptBlock {
        param($dir, $id)
        Get-ChildItem -Path "$dir\shot_${id}_*.png" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
    })
    foreach ($shot in $shots) {
        $target = Join-Path $OutDir ((Split-Path $shot -Leaf) -replace "^shot_${id}_", '')
        Copy-Item -FromSession $session -Path $shot -Destination $target -Force
        Write-Host "shot $target"
    }
    Invoke-Command -Session $session -ArgumentList $dir, $id -ScriptBlock {
        param($dir, $id)
        Remove-Item -Path "$dir\job_$id.ps1", "$dir\out_$id.txt", "$dir\shot_${id}_*.png" -ErrorAction SilentlyContinue
    }
}
finally { Remove-PSSession $session }

if (-not $finished) { exit 1 }
exit 0
