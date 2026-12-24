# Job for vm_screen.ps1: press OK in the dialog Sysprep shows when its
# validation fails. Run with -Seconds 90. The title is localized, its version
# number is not (seen as 3.14 on Windows 11 26H2).
$title = '* 3.14'
if (WaitWin $title 60) {
    Shot 'sysprep_before'
    if (-not (Push $title '^OK')) { Say 'OK was not pushed: look at sysprep_before.png and use At <x> <y>' }
    Start-Sleep -Seconds 5
}
List
Shot 'sysprep_after'
