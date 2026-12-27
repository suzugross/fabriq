# Test descriptor (C2 contract, schema 1). Non-shipping test metadata (Deploy-excluded).
# Archetype: interactive context required (user32 SPI fails in Session-0/noninteractive WinRM).
@{
    schema   = 1
    module   = 'spi_config'
    category = 'A-interactive'
    scenarios = @(
        @{
            name      = 'apply'
            script    = 'spi_config.ps1'
            context   = 'interactive'                    # PROVEN: SystemParametersInfo returns false headless (Wave-1 2026-06-15)
            winrmSafe = $true
            reboot    = $false
            secrets   = $false
            envelope  = @{ autopilot = $true; selected = @{}; passphrase = '' }
            fixture   = @()
            expect    = @{ status = @('Success','Skipped'); verified = $true }   # Success on first apply, Skipped on an already-applied baseline; both read everything back
            # New users: the Windows defaults of the shipped eight rows are 0 and no Active Setup entry is left. Readable over WinRM (HKLM).
            oracle    = @{ type = 'command'; run = '$r = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects"; $v = foreach ($n in "ControlAnimations","DropShadow","ComboBoxAnimation","TooltipAnimation","CursorShadow","MenuAnimation","SelectionFade","ListBoxSmoothScrolling") { (Get-ItemProperty "$r\$n" -EA SilentlyContinue).DefaultValue }; (-join $v) + "/" + (Test-Path "HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{fabriq-spi-config}")'; equals = '00000000/False' }
            idempotent = @{ secondRun = 'Skipped' }
            cleanup   = 'none'                            # idempotent UI settings; harmless to leave (re-apply converges)
            notes     = 'Routes to the interactive session-(b) runner; headless WinRM => SystemParametersInfo fails. Idempotent => accepts Success or Skipped. The current-user values are covered by Verified (SPI GET).'
        }
    )
}
