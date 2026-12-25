# Test descriptor (C2 contract, schema 1). Non-shipping test metadata (Deploy-excluded). Category A (+fixture).
@{
    schema = 1
    module = 'dpi_config'
    category = 'A-interactive'
    scenarios = @(
        @{
            name = 'apply'; script = 'dpi_config.ps1'
            context = 'interactive'; winrmSafe = $true; reboot = $false; secrets = $false
            envelope = @{ autopilot = $true; selected = @{}; passphrase = '' }
            # Ships Enabled=0 -> stage AUTO + 125%. AUTO needs the connected display, which
            # only the console session can see (session 0 has none), hence 'interactive'.
            fixture = @(
                @{ type = 'stage-asset'; from = 'fixtures\dpi_list.test.csv'; to = 'dpi_list.csv' }
            )
            expect = @{ status = @('Success','Skipped'); verified = 'any' }
            oracle = @{ type = 'self-verified' }   # module re-reads DpiValue it just wrote (HKCU + Default hive); rig surfaces -Verified
            idempotent = @{ secondRun = 'Skipped' }
            cleanup = 'snapshot'
            teardown = @(
                @{ type = 'restore-asset'; path = 'dpi_list.csv' }
            )
            notes = 'Changes the scale of the real display key (HKCU + Default hive, effective after sign-out), so revert the snapshot afterwards. Fails with Error when 125% is not available at the VM resolution.'
        }
    )
}
