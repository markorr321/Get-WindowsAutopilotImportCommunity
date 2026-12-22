# Pester tests for Build-ApEngineArguments.
#
# These lock in the three community-script constraints documented in ArgumentBuilder.ps1.
# All three produce runs that look fine but do the wrong thing, so they are exactly the
# kind of bug a unit test needs to catch -- none of them require a tenant to verify.

BeforeAll {
    $srcRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\Private'
    . (Join-Path $srcRoot 'Logging.ps1')
    . (Join-Path $srcRoot 'Config.ps1')
    . (Join-Path $srcRoot 'ArgumentBuilder.ps1')
}

Describe 'New-ApRegistrationRequest' {
    It 'defaults to an online v1 registration that updates an existing tag' {
        $r = New-ApRegistrationRequest
        $r.Operation | Should -Be 'Register'
        $r.Mode | Should -Be 'v1'
        $r.ExistingDevicePolicy | Should -Be 'update'
    }
}

Describe 'Build-ApEngineArguments: Autopilot v1 registration' {
    It 'emits -Online and an explicit existing-device policy' {
        $r = New-ApRegistrationRequest
        $p = (Build-ApEngineArguments $r).Parameters

        $p['Online'] | Should -BeTrue
        $p['updatetag'] | Should -BeTrue
        # -Force guarantees the run never blocks on the Read-Host at line 2737.
        $p['Force'] | Should -BeTrue
        $p.Contains('identifier') | Should -BeFalse
    }

    It 'passes the group tag, assigned user and computer name through' {
        $r = New-ApRegistrationRequest
        $r.GroupTag = '  FINANCE  '
        $r.AssignedUser = 'user@contoso.com'
        $r.AssignedComputerName = 'FIN-0042'

        $p = (Build-ApEngineArguments $r).Parameters

        # Whitespace is trimmed so a stray space cannot create a second distinct tag.
        $p['GroupTag'] | Should -Be 'FINANCE'
        $p['AssignedUser'] | Should -Be 'user@contoso.com'
        $p['AssignedComputerName'] | Should -Be 'FIN-0042'
    }

    It 'omits empty optional fields entirely' {
        $p = (Build-ApEngineArguments (New-ApRegistrationRequest)).Parameters

        $p.Contains('GroupTag') | Should -BeFalse
        $p.Contains('AssignedUser') | Should -BeFalse
        $p.Contains('AssignedComputerName') | Should -BeFalse
        $p.Contains('AddToGroup') | Should -BeFalse
    }

    It 'splits the add-to-group field on commas and semicolons' {
        $r = New-ApRegistrationRequest
        $r.AddToGroup = 'Autopilot Devices; Finance Laptops ,  Kiosks'

        $p = (Build-ApEngineArguments $r).Parameters

        $p['AddToGroup'] | Should -Be @('Autopilot Devices', 'Finance Laptops', 'Kiosks')
    }
}

Describe 'Build-ApEngineArguments: -Assign coercion (community script lines 2968 and 3062)' {
    It 'adds -Assign when the caller asks to wait for assignment' {
        $r = New-ApRegistrationRequest
        $r.WaitForAssignment = $true

        (Build-ApEngineArguments $r).Parameters['Assign'] | Should -BeTrue
    }

    It 'forces -Assign on when reboot is requested without waiting' {
        $r = New-ApRegistrationRequest
        $r.WaitForAssignment = $false
        $r.Reboot = $true

        $result = Build-ApEngineArguments $r

        # The restart waits for assignment, so the run must include the assignment wait.
        $result.Parameters['Assign'] | Should -BeTrue
        $result.Notes -join ' ' | Should -Match 'enabled automatically'
    }

    It 'never passes -Reboot: the GUI restarts after a successful run instead' {
        # v5.0.17's -Reboot also fires after timeouts and failed imports, restarting an
        # unregistered device at OOBE.
        $r = New-ApRegistrationRequest
        $r.WaitForAssignment = $true
        $r.Reboot = $true

        $result = Build-ApEngineArguments $r

        $result.Parameters.Contains('Reboot') | Should -BeFalse
        $result.RestartAfterRun | Should -BeTrue
        $result.Notes -join ' ' | Should -Match 'only if the run succeeded'
    }

    It 'does not ask for a restart unless one was requested' {
        $r = New-ApRegistrationRequest
        $r.WaitForAssignment = $true

        (Build-ApEngineArguments $r).RestartAfterRun | Should -BeFalse
    }

    It 'never asks for a v1 restart from a v2 run or an export' {
        $v2 = New-ApRegistrationRequest
        $v2.Mode = 'v2'
        $v2.Reboot = $true
        (Build-ApEngineArguments $v2).RestartAfterRun | Should -BeFalse

        $export = New-ApRegistrationRequest
        $export.Operation = 'Export'
        $export.OutputFile = 'C:\Temp\hash.csv'
        $export.Reboot = $true
        (Build-ApEngineArguments $export).RestartAfterRun | Should -BeFalse
    }

    It 'does not add -Assign for a plain registration' {
        (Build-ApEngineArguments (New-ApRegistrationRequest)).Parameters.Contains('Assign') | Should -BeFalse
    }
}

Describe 'Build-ApEngineArguments: existing-device policy' {
    It 'maps "update" to -updatetag' {
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = 'update'
        $p = (Build-ApEngineArguments $r).Parameters

        $p['updatetag'] | Should -BeTrue
        $p.Contains('delete') | Should -BeFalse
        $p.Contains('newdevice') | Should -BeFalse
    }

    It 'says the existing tag is kept when no group tag is given' {
        # v5.0.17 skips Set-AutopilotDevice when -GroupTag is empty (line 2761).
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = 'update'
        $notes = (Build-ApEngineArguments $r).Notes -join ' '

        $notes | Should -Match 'group tag unchanged'
    }

    It 'names the tag an existing registration will get' {
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = 'update'
        $r.GroupTag = 'FINANCE'
        $notes = (Build-ApEngineArguments $r).Notes -join ' '

        $notes | Should -Match "group tag set to 'FINANCE'"
    }

    It 'maps "delete" to -delete' {
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = 'delete'
        $p = (Build-ApEngineArguments $r).Parameters

        $p['delete'] | Should -BeTrue
        $p.Contains('updatetag') | Should -BeFalse
    }

    It 'maps "skipcheck" to -newdevice and explains the trade-off' {
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = 'skipcheck'
        $result = Build-ApEngineArguments $r

        $result.Parameters['newdevice'] | Should -BeTrue
        $result.Parameters.Contains('updatetag') | Should -BeFalse
        $result.Notes -join ' ' | Should -Match 'already registered, the import will fail'
    }

    It 'always includes -Force regardless of policy' -ForEach @(
        @{ Policy = 'update' }, @{ Policy = 'delete' }, @{ Policy = 'skipcheck' }
    ) {
        $r = New-ApRegistrationRequest
        $r.ExistingDevicePolicy = $Policy

        (Build-ApEngineArguments $r).Parameters['Force'] | Should -BeTrue
    }
}

Describe 'Build-ApEngineArguments: Device Preparation (v2)' {
    It 'emits -identifier and -Online only' {
        $r = New-ApRegistrationRequest
        $r.Mode = 'v2'

        $p = (Build-ApEngineArguments $r).Parameters

        $p['identifier'] | Should -BeTrue
        $p['Online'] | Should -BeTrue
        # The -identifier branch (lines 2587-2628) never consults these.
        $p.Contains('GroupTag') | Should -BeFalse
        $p.Contains('Assign') | Should -BeFalse
        $p.Contains('Reboot') | Should -BeFalse
        $p.Contains('updatetag') | Should -BeFalse
        $p.Contains('Force') | Should -BeFalse
    }

    It 'warns instead of silently dropping v1-only settings' {
        $r = New-ApRegistrationRequest
        $r.Mode = 'v2'
        $r.GroupTag = 'FINANCE'
        $r.AssignedUser = 'user@contoso.com'
        $r.AddToGroup = 'Autopilot Devices'
        $r.Reboot = $true

        $result = Build-ApEngineArguments $r
        $warnings = $result.Warnings -join ' '

        $warnings | Should -Match 'Group tag is ignored'
        $warnings | Should -Match 'Assigned user is ignored'
        $warnings | Should -Match 'Entra group'
        $result.Parameters.Contains('GroupTag') | Should -BeFalse
    }
}

Describe 'Build-ApEngineArguments: offline export' {
    It 'writes a CSV without connecting to the tenant' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'
        $r.OutputFile = 'C:\Temp\AutopilotHWID.csv'

        $p = (Build-ApEngineArguments $r).Parameters

        $p['OutputFile'] | Should -Be 'C:\Temp\AutopilotHWID.csv'
        $p.Contains('Online') | Should -BeFalse
    }

    It 'includes the group tag and assigned user columns when supplied' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'
        $r.OutputFile = 'C:\Temp\hwid.csv'
        $r.GroupTag = 'FINANCE'
        $r.AssignedUser = 'user@contoso.com'

        $p = (Build-ApEngineArguments $r).Parameters

        $p['GroupTag'] | Should -Be 'FINANCE'
        $p['AssignedUser'] | Should -Be 'user@contoso.com'
    }

    It 'exports a v2 identifier CSV with -identifier' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'
        $r.Mode = 'v2'
        $r.OutputFile = 'C:\Temp\identifiers.csv'

        $p = (Build-ApEngineArguments $r).Parameters

        $p['identifier'] | Should -BeTrue
        $p['OutputFile'] | Should -Be 'C:\Temp\identifiers.csv'
        $p.Contains('Online') | Should -BeFalse
    }

    It 'warns that the Partner format drops the group tag column' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'
        $r.OutputFile = 'C:\Temp\partner.csv'
        $r.Partner = $true
        $r.GroupTag = 'FINANCE'

        $result = Build-ApEngineArguments $r

        $result.Parameters['Partner'] | Should -BeTrue
        # Line 2554 picks the Partner column set before the GroupTag one.
        $result.Parameters.Contains('GroupTag') | Should -BeFalse
        $result.Warnings -join ' ' | Should -Match 'Partner CSV format'
    }

    It 'passes -Append through' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'
        $r.OutputFile = 'C:\Temp\hwid.csv'
        $r.Append = $true

        (Build-ApEngineArguments $r).Parameters['Append'] | Should -BeTrue
    }

    It 'requires an output file' {
        $r = New-ApRegistrationRequest
        $r.Operation = 'Export'

        { Build-ApEngineArguments $r } | Should -Throw '*output file is required*'
    }
}

Describe 'Build-ApEngineArguments: retired operations' {
    It 'rejects the removed Batch operation instead of silently building a no-op' {
        # -InputFile is only read on the engine's -identifier path, so a v1 batch import
        # collected nothing and reported success. The operation is gone; anything still asking
        # for it is a bug, so make it loud rather than emitting a command that does nothing.
        $r = New-ApRegistrationRequest
        $r.Operation = 'Batch'

        { Build-ApEngineArguments $r } | Should -Throw '*not a supported operation*'
    }

    It 'no longer carries an InputFile field' {
        (New-ApRegistrationRequest).Contains('InputFile') | Should -BeFalse
    }

    It 'no longer carries the post-assignment action fields' {
        $r = New-ApRegistrationRequest
        foreach ($field in 'Wipe', 'Sysprep', 'PreProvision', 'ChangePK') {
            $r.Contains($field) | Should -BeFalse
        }
    }

    It 'never emits -Wipe, -Sysprep, -preprov or -ChangePK, even if a caller asks' {
        # The engine still accepts these switches, so guard the builder: a stale config or
        # caller must not be able to send a wipe or download the pre-provisioning helper.
        $r = New-ApRegistrationRequest
        $r['Wipe'] = $true
        $r['Sysprep'] = $true
        $r['PreProvision'] = $true
        $r['ChangePK'] = 'XXXXX-XXXXX-XXXXX-XXXXX-XXXXX'

        $p = (Build-ApEngineArguments $r).Parameters

        foreach ($switch in 'Wipe', 'Sysprep', 'preprov', 'ChangePK') {
            $p.Contains($switch) | Should -BeFalse
        }
        # Nothing else asked for the assignment wait, so it must not be forced on either.
        $p.Contains('Assign') | Should -BeFalse
    }
}

Describe 'ConvertTo-ApArgumentArray' {
    It 'renders switches without a value and strings with one' {
        $p = [ordered]@{ Online = $true; GroupTag = 'FINANCE'; Force = $true }

        ConvertTo-ApArgumentArray $p | Should -Be @('-Online', '-GroupTag', 'FINANCE', '-Force')
    }

    It 'omits switches that are false' {
        ConvertTo-ApArgumentArray ([ordered]@{ Online = $true; Reboot = $false }) | Should -Be @('-Online')
    }

    It 'joins array values with commas for [String[]] parameters' {
        $p = [ordered]@{ AddToGroup = @('Group A', 'Group B') }

        ConvertTo-ApArgumentArray $p | Should -Be @('-AddToGroup', 'Group A,Group B')
    }
}

Describe 'Get-ApPreviewCommand' {
    It 'renders a copy-pasteable invocation' {
        $p = [ordered]@{ Online = $true; GroupTag = 'FINANCE'; Assign = $true; Reboot = $true }

        Get-ApPreviewCommand -Parameters $p -ScriptPath 'C:\vendor\engine.ps1' |
            Should -Be "& ""C:\vendor\engine.ps1"" -Online -GroupTag 'FINANCE' -Assign -Reboot"
    }

    It 'escapes single quotes in values' {
        $p = [ordered]@{ AssignedComputerName = "O'Brien-PC" }

        Get-ApPreviewCommand -Parameters $p -ScriptPath 'e.ps1' |
            Should -Be "& ""e.ps1"" -AssignedComputerName 'O''Brien-PC'"
    }
}
