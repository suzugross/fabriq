# Test descriptor (C2 contract, schema 1). Non-shipping test metadata (Deploy-excluded). Category A (+fixture, backup variant).
@{
    schema = 1
    module = 'reg_template'
    category = 'A'
    scenarios = @(
        @{
            name = 'backup'; script = 'reg_backup.ps1'
            context = 'noninteractive'; winrmSafe = $true; reboot = $false; secrets = $false
            envelope = @{ autopilot = $true; selected = @{}; passphrase = ''; segment = '' }
            # Ships rows disabled -> stage an enabled row exporting an always-present key with data,
            # all of whose subkeys an administrator may read, so that the verification passes.
            fixture = @(
                @{ type = 'stage-asset'; from = 'fixtures\reg_list.test.csv'; to = 'reg_list.csv' }
            )
            expect = @{ status = @('Success'); verified = 'True' }   # every subkey is in the file -> Verified True
            oracle = @{ type = 'self-verified' }   # module compares the keys in the file with the registry
            idempotent = @{ secondRun = 'Success' }   # re-exports (new timestamp file) -> Success again
            cleanup = 'undo'
            teardown = @(
                @{ type = 'restore-asset'; path = 'reg_list.csv' }
                @{ type = 'expr'; run = 'Get-ChildItem (Join-Path $ModuleDirVM "backup") -Filter "*.reg*" -EA SilentlyContinue | Remove-Item -Force -EA SilentlyContinue' }
            )
            notes = 'Stages an enabled CSV row exporting HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects (always present, readable). Module exports to backup\; -Verified asserts that no subkey is missing in the file. Teardown restores CSV + clears exported files. reg_import is covered by tests/modules/reg_template.'
        }
        @{
            # Profile data overlay Phase 3 / -ForWrite (plan section 13): the
            # export must land in the profile data folder and NOT in the module
            # directory, so one job's capture can never be restored into another.
            name = 'overlay-backup'; script = 'reg_backup.ps1'
            context = 'noninteractive'; winrmSafe = $true; reboot = $false; secrets = $false
            envelope = @{ autopilot = $true; selected = @{}; passphrase = ''; segment = ''; profileDataDir = 'C:\fabriq\profiles\_test_p3' }
            fixture = @(
                @{ type = 'stage-asset'; from = 'fixtures\reg_list.test.csv'; to = 'reg_list.csv' }
                @{ type = 'expr'; run = 'Get-ChildItem (Join-Path $ModuleDirVM "backup") -Filter "*.reg*" -EA SilentlyContinue | Remove-Item -Force -EA SilentlyContinue; if (Test-Path "C:\fabriq\profiles\_test_p3") { Remove-Item "C:\fabriq\profiles\_test_p3" -Recurse -Force -EA SilentlyContinue }' }
            )
            expect = @{ status = @('Success'); verified = 'True' }
            oracle = @{ type = 'command'
                        run = '$p = @(Get-ChildItem "C:\fabriq\profiles\_test_p3\modules\reg_template\backup" -Filter "*.reg" -EA SilentlyContinue).Count; $m = @(Get-ChildItem (Join-Path $ModuleDirVM "backup") -Filter "*.reg" -EA SilentlyContinue).Count; "$($p -gt 0)/$($m -eq 0)"'
                        equals = 'True/True' }
            idempotent = @{ secondRun = 'Success' }
            cleanup = 'undo'
            teardown = @(
                @{ type = 'restore-asset'; path = 'reg_list.csv' }
                @{ type = 'expr'; run = 'if (Test-Path "C:\fabriq\profiles\_test_p3") { Remove-Item "C:\fabriq\profiles\_test_p3" -Recurse -Force -EA SilentlyContinue }' }
                @{ type = 'expr'; run = 'Get-ChildItem (Join-Path $ModuleDirVM "backup") -Filter "*.reg*" -EA SilentlyContinue | Remove-Item -Force -EA SilentlyContinue' }
            )
            notes = 'P3 write overlay: the .reg export lands in the PDF and the module backup\ stays empty.'
        }
    )
}
