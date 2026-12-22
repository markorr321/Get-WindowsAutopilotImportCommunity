# Pester tests for the progress parser.
#
# The sample lines below are the literal strings emitted by
# get-windowsautopilotinfocommunity.ps1 v5.0.17 (line numbers in comments). If upstream
# rewords them these tests fail, which is the intent -- it tells us the progress bar has
# gone blind before a tech notices in the field.

BeforeAll {
    $srcRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\Private'
    . (Join-Path $srcRoot 'ProgressParser.ps1')
}

Describe 'New-ApProgressState' {
    It 'starts at the Connect stage with nothing complete' {
        $s = New-ApProgressState

        $s.Stage | Should -Be 'Connect'
        $s.Percent | Should -Be 0
        $s.IsComplete | Should -BeFalse
        $s.IsError | Should -BeFalse
    }

    It 'defaults to v1 and records v2 when asked' {
        (New-ApProgressState).Mode | Should -Be 'v1'
        (New-ApProgressState -Mode v2).Mode | Should -Be 'v2'
    }
}

Describe 'Update-ApProgressState: unrecognised input' {
    It 'returns $null for a line it does not understand' {
        $s = New-ApProgressState

        Update-ApProgressState -State $s -Line 'Some unrelated verbose chatter' | Should -BeNullOrEmpty
    }

    It 'returns $null for blank lines' {
        $s = New-ApProgressState

        Update-ApProgressState -State $s -Line '' | Should -BeNullOrEmpty
        Update-ApProgressState -State $s -Line '   ' | Should -BeNullOrEmpty
    }

    It 'leaves the state untouched when nothing matches' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'noise' | Out-Null

        $s.Stage | Should -Be 'Connect'
        $s.Percent | Should -Be 0
    }
}

Describe 'Update-ApProgressState: sign-in and collection' {
    It 'advances to Collect once the tenant connection is reported' {
        # Line 2378: "Connected to Intune tenant <guid>"
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Connected to Intune tenant 00000000-1111-2222-3333-444444444444' | Out-Null

        $s.Stage | Should -Be 'Collect'
        $s.Percent | Should -BeGreaterOrEqual 10
    }

    It 'advances to Import once hardware details are gathered' {
        # Line 2521: "Gathered details for device with serial number: <serial>"
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Gathered details for device with serial number: 5CG1234ABC' | Out-Null

        $s.Stage | Should -Be 'Import'
        $s.StageLabel | Should -Match '5CG1234ABC'
    }

    It 'reports the existing-device lookup in plain language' {
        # Line 2706: "Checking for existing devices in Autopilot"
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Checking for existing devices in Autopilot' | Out-Null

        $s.Stage | Should -Be 'Import'
        $s.StageLabel | Should -Match 'already registered'
    }
}

Describe 'Update-ApProgressState: v1 existing device' {
    It 'does not treat an existing v1 registration as a finished v2 import' {
        # Regression. Line 2727 prints "... in Autopilot" on the v1 path; the v2 path prints
        # "... in AutoPilot". -match ignores case, so a v1 run used to jump to 100% here.
        $s = New-ApProgressState -Mode v1
        Update-ApProgressState -State $s -Line 'Device 5CG1234ABC already exists in Autopilot' | Out-Null

        $s.IsComplete | Should -BeFalse
        $s.Stage | Should -Be 'Import'
        $s.Percent | Should -BeLessThan 100
        $s.StageLabel | Should -Match 'already registered'
    }

    It 'labels each existing-device step' -ForEach @(
        @{ Line = "Updating group tag on existing device 5CG1234ABC to 'FINANCE'";                   Label = 'group tag' }       # 2763
        @{ Line = 'No -GroupTag specified, leaving existing group tag on 5CG1234ABC unchanged';     Label = 'Keeping' }         # 2768
        @{ Line = 'Deleting device 5CG1234ABC (11111111-2222) from Intune';                         Label = 'from Intune' }     # 2660
        @{ Line = 'Deleting device 5CG1234ABC from Autopilot';                                      Label = 'from Autopilot' }  # 2665
        @{ Line = 'Deleting device 5CG1234ABC (33333333-4444) from Entra ID';                       Label = 'from Entra ID' }   # 2692
        @{ Line = 'Waiting for Autopilot to remove device 5CG1234ABC';                              Label = 'remove the old' }  # 2676
        @{ Line = 'Adding device 5CG1234ABC back to Autopilot';                                     Label = 'Re-adding' }       # 2755
        @{ Line = 'Adding new device serial 5CG1234ABC';                                            Label = 'Adding device' }   # 2777
    ) {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line $Line | Should -Not -BeNullOrEmpty

        $s.Stage | Should -Be 'Import'
        $s.StageLabel | Should -Match $Label
        $s.IsError | Should -BeFalse
        $s.IsComplete | Should -BeFalse
    }
}

Describe 'Update-ApProgressState: "Waiting for N of M" lines' {
    It 'converts outstanding counts into completed counts' {
        # Line 2811 reports how many REMAIN, not how many are done.
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Waiting for 2 of 5 to be imported' | Out-Null

        $s.Stage | Should -Be 'Import'
        $s.Total | Should -Be 5
        $s.Current | Should -Be 3
    }

    It 'maps each verb to its stage' -ForEach @(
        @{ Line = 'Waiting for 1 of 1 to be imported'; Stage = 'Import' }
        @{ Line = 'Waiting for 1 of 1 to be synced';   Stage = 'Sync' }
        @{ Line = 'Waiting for 1 of 1 to be assigned'; Stage = 'Assign' }
    ) {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line $Line | Out-Null

        $s.Stage | Should -Be $Stage
    }

    It 'uses singular wording for a single device' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Waiting for 1 of 1 to be assigned' | Out-Null

        $s.StageLabel | Should -Be 'Waiting for deployment profile assignment'
    }

    It 'uses counted wording for a batch' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Waiting for 3 of 10 to be imported' | Out-Null

        $s.StageLabel | Should -Be 'Importing 7 of 10 devices'
    }

    It 'never reports a negative completed count' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Waiting for 5 of 2 to be imported' | Out-Null

        $s.Current | Should -Be 0
    }
}

Describe 'Update-ApProgressState: stage completion' {
    It 'moves Import -> Sync -> Assign -> Complete in order' {
        $s = New-ApProgressState

        Update-ApProgressState -State $s -Line '1 devices imported successfully. Elapsed time to complete import: 42 seconds' | Out-Null
        $s.Stage | Should -Be 'Sync'

        Update-ApProgressState -State $s -Line 'All devices synced. Elapsed time to complete sync: 30 seconds' | Out-Null
        $s.Stage | Should -Be 'Assign'

        Update-ApProgressState -State $s -Line 'Profiles assigned to all devices. Elapsed time to complete assignment: 90 seconds' | Out-Null
        $s.Stage | Should -Be 'Complete'
        $s.IsComplete | Should -BeTrue
        $s.Percent | Should -Be 100
    }

    It 'increases the percentage monotonically through a full run' {
        $s = New-ApProgressState
        $lines = @(
            'Connected to Intune tenant 00000000-1111-2222-3333-444444444444'
            'Gathered details for device with serial number: 5CG1234ABC'
            'Waiting for 1 of 1 to be imported'
            '1 devices imported successfully. Elapsed time to complete import: 42 seconds'
            'Waiting for 1 of 1 to be synced'
            'All devices synced. Elapsed time to complete sync: 30 seconds'
            'Waiting for 1 of 1 to be assigned'
            'Profiles assigned to all devices. Elapsed time to complete assignment: 90 seconds'
        )

        $last = -1
        foreach ($line in $lines) {
            Update-ApProgressState -State $s -Line $line | Out-Null
            $s.Percent | Should -BeGreaterOrEqual $last
            $last = $s.Percent
        }

        $s.Percent | Should -Be 100
    }
}

Describe 'Update-ApProgressState: Device Preparation (v2) identifier path' {
    It 'reports the existence check' {
        # Line 2596
        $s = New-ApProgressState -Mode v2
        Update-ApProgressState -State $s -Line 'Checking if device 5CG1234ABC exists in AutoPilot' | Out-Null

        $s.Stage | Should -Be 'Import'
        $s.StageLabel | Should -Match '5CG1234ABC'
    }

    It 'completes when the identifier is added' {
        # Line 2602
        $s = New-ApProgressState -Mode v2
        Update-ApProgressState -State $s -Line 'Device 5CG1234ABC added to AutoPilot' | Out-Null

        $s.IsComplete | Should -BeTrue
        $s.Percent | Should -Be 100
    }

    It 'completes when the identifier is already present' {
        # Line 2605 -- already registered is a success, not a failure.
        $s = New-ApProgressState -Mode v2
        Update-ApProgressState -State $s -Line 'Device 5CG1234ABC already exists in AutoPilot' | Out-Null

        $s.IsComplete | Should -BeTrue
        $s.IsError | Should -BeFalse
    }

    It 'keeps a serial that contains spaces' {
        # Some hypervisors report serials such as "VMware-56 4d 2b ...".
        $s = New-ApProgressState -Mode v2
        Update-ApProgressState -State $s -Line 'Device VMware-56 4d 2b added to AutoPilot' | Out-Null

        $s.StageLabel | Should -Match 'VMware-56 4d 2b'
    }

    It 'ignores the identifier lines on a v1 run' {
        $s = New-ApProgressState -Mode v1
        Update-ApProgressState -State $s -Line 'Device 5CG1234ABC added to AutoPilot' | Should -BeNullOrEmpty

        $s.IsComplete | Should -BeFalse
    }
}

Describe 'Update-ApProgressState: failures' {
    # Warnings reach the log without a "WARNING:" prefix: the launcher folds every stream
    # into Out-String, which renders a WarningRecord as its bare message.
    It 'flags each timeout as a failure' -ForEach @(
        # New in v5.0.17. The engine keeps going after these, so the GUI must say so.
        @{ Line = 'Timed out after 30 minutes waiting for 1 device(s) to be imported';           Expect = 'Importing into Autopilot did not finish within 30 minutes' }  # 2816
        @{ Line = 'Timed out after 60 minutes waiting for 1 device(s) to sync';                  Expect = 'Syncing to Intune did not finish within 60 minutes' }         # 2867
        @{ Line = 'Timed out after 60 minutes waiting for 1 device(s) to be assigned a profile'; Expect = 'assignment did not finish within 60 minutes' }             # 2989
        @{ Line = 'WARNING: Timed out after 60 minutes waiting for 1 device(s) to sync';         Expect = 'Syncing to Intune' }  # as a visible console shows it
    ) {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line $Line | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match $Expect
    }

    It 'flags a failed delete with the reason' {
        # Line 2699
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Failed to delete device 5CG1234ABC: Response status code does not indicate success: Forbidden (Forbidden).' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match '5CG1234ABC'
        $s.ErrorMessage | Should -Match 'Forbidden'
    }

    It 'flags an old registration that never went away' {
        # Line 2681
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Device 5CG1234ABC is still registered in Autopilot after 15 minutes, skipping re-import' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'not re-added'
    }

    It 'flags a rejected import with its error name and code' {
        # Line 2826: "<serial>: <status> <errorCode> <errorName>"
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line '5CG1234ABC: error 806 ZtdDeviceAlreadyAssigned' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Be 'Autopilot rejected the import for 5CG1234ABC (ZtdDeviceAlreadyAssigned, 806).'
    }

    It 'does not flag a successful import result line' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line '5CG1234ABC: complete 0 ' | Should -BeNullOrEmpty

        $s.IsError | Should -BeFalse
    }

    It 'keeps the first failure as the reason after the later stages report success' {
        # With nothing imported the engine still prints the sync and assignment summaries.
        $s = New-ApProgressState
        foreach ($line in @(
            '5CG1234ABC: error 806 ZtdDeviceAlreadyAssigned'
            '0 devices imported successfully. Elapsed time to complete import: 40 seconds'
            'Waiting for 0 of 0 to be synced'
            'All devices synced. Elapsed time to complete sync: 1 seconds'
            'Waiting for 0 of 0 to be assigned'
            'Profiles assigned to all devices. Elapsed time to complete assignment: 1 seconds'
        )) { Update-ApProgressState -State $s -Line $line | Out-Null }

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'ZtdDeviceAlreadyAssigned'
    }

    It 'flags a v1 run in which no device reached assignment' {
        # Covers failures nothing else recognises: one device is always registered in v1.
        $s = New-ApProgressState -Mode v1
        Update-ApProgressState -State $s -Line 'Waiting for 0 of 0 to be assigned' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'No device reached profile assignment'
    }

    It 'does not flag an empty sync list, which is normal when an existing device is updated' {
        $s = New-ApProgressState -Mode v1
        Update-ApProgressState -State $s -Line 'Waiting for 0 of 0 to be synced' | Out-Null

        $s.IsError | Should -BeFalse
    }

    It 'flags a failed import request from the engine helper' {
        # Rendered from Write-Error $_.Exception inside Add-AutopilotImportedDevice.
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Add-AutopilotImportedDevice : System.Net.Http.HttpRequestException: Response status code does not indicate success: 400 (Bad Request).' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Be 'Autopilot did not accept the import request: Response status code does not indicate success: 400 (Bad Request).'
    }

    It 'flags a failed registration update from the engine helper' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Set-AutopilotDevice : System.Exception: Response status code does not indicate success: 404 (Not Found).' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'Could not update the Autopilot registration'
    }

    It 'ignores read failures while the engine polls for a device that has not synced yet' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Get-AutopilotDevice : System.Net.Http.HttpRequestException: Response status code does not indicate success: 404 (Not Found).' | Should -BeNullOrEmpty

        $s.IsError | Should -BeFalse
    }

    It 'flags each group-membership failure' -ForEach @(
        @{ Line = "C:\Temp\engine.ps1 : Found 2 groups named 'Finance Laptops', skipping. Group names used with -AddToGroup must be unique."; Expect = "2 Entra groups are named 'Finance Laptops'" }  # 2912
        @{ Line = 'Device 5CG1234ABC has no Entra device yet, skipping group Finance Laptops';                                            Expect = "group 'Finance Laptops' because it has no Entra device" }  # 2922
        @{ Line = 'C:\Temp\engine.ps1 : Unable to find Entra device with ID 11111111-2222-3333-4444-555555555555';                          Expect = 'was not found' }  # 2929
        @{ Line = 'C:\Temp\engine.ps1 : Failed to add device DESKTOP-1 to group Finance Laptops: Insufficient privileges.';                Expect = "group 'Finance Laptops': Insufficient privileges" }  # 2947
    ) {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line $Line | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match ([regex]::Escape($Expect))
    }

    It 'flags a missing hardware hash with actionable advice' {
        # Line 2504
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Unable to retrieve device hardware data (hash) from computer localhost' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'administrator'
    }

    It 'flags a missing Entra group by name' {
        # Line 2907
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Unable to find group Finance Laptops' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'Finance Laptops'
    }

    It 'flags a Graph sign-in failure' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Connect-MgGraph : Authentication needed, call Connect-MgGraph.' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'Sign-in'
    }

    It 'reports any other Graph request failure as a request failure, not a sign-in failure' {
        # The group lookup and the v2 identifier calls surface errors this way.
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'Invoke-MgGraphRequest : POST https://graph.microsoft.com/beta/deviceManagement/importedDeviceIdentities/importDeviceIdentityList HTTP/1.1 403 Forbidden' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'Graph request failed: POST'
        $s.ErrorMessage | Should -Not -Match 'Sign-in'
    }

    It 'names the module when PowerShell cannot load one' {
        # Regression: this exact failure aborted a real run before sign-in, and the GUI only
        # reported "exit code 1" while the reason sat unread in the output pane.
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line "The 'Set-ExecutionPolicy' command was found in the module 'Microsoft.PowerShell.Security', but the module could not be loaded." | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Match 'Microsoft\.PowerShell\.Security'
        $s.ErrorMessage | Should -Match 'PSModulePath'
    }

    It 'surfaces a launcher ERROR line verbatim' {
        $s = New-ApProgressState
        Update-ApProgressState -State $s -Line 'ERROR: the engine script is missing: C:\nope\engine.ps1' | Out-Null

        $s.IsError | Should -BeTrue
        $s.ErrorMessage | Should -Be 'the engine script is missing: C:\nope\engine.ps1'
    }
}

Describe 'Test-ApStageReached' {
    It 'treats a stage as having reached itself' {
        Test-ApStageReached -Stage 'Sync' -Reference 'Sync' | Should -BeTrue
    }

    It 'compares stages in pipeline order' {
        Test-ApStageReached -Stage 'Assign' -Reference 'Import' | Should -BeTrue
        Test-ApStageReached -Stage 'Import' -Reference 'Assign' | Should -BeFalse
    }

    It 'returns false for unknown stage names' {
        Test-ApStageReached -Stage 'Nonsense' -Reference 'Import' | Should -BeFalse
    }
}
