# ArgumentBuilder.ps1 -- turns UI state into parameters for the community engine script.
#
# This is deliberately a pure function with no UI or Graph dependencies: it is the piece
# most likely to be wrong in a way that silently does nothing, so it is unit-tested
# (tests\ArgumentBuilder.Tests.ps1) and it also drives the "Preview command" dry-run.
#
# Three non-obvious constraints from get-windowsautopilotinfocommunity.ps1 v5.0.17 are
# encoded here. Getting any of them wrong produces a run that appears to succeed but
# doesn't do what the tech asked:
#
#   1. -Reboot is nested inside `if ($Assign)` (lines 2968 and 3062), and in v5.0.17 it fires
#      whatever happened before it: after the 60-minute assignment wait times out, and after
#      a failed import, a failed delete or a delete that timed out, because each of those
#      leaves an empty device list that "completes" assignment trivially. A device restarted
#      at OOBE without a registration loses the run's log and has to be started again.
#      So -Reboot is never emitted. "Restart once the profile is assigned" forces -Assign,
#      and the GUI restarts the device itself only after a run that succeeded
#      (RestartAfterRun on the result).
#   2. With neither -delete nor -updatetag, an already-registered serial hits
#      `Read-Host "Device <serial> exists. Do you want to delete or update?"` (line 2737)
#      and blocks forever behind a hidden console. -Force resolves it to "update" (line 2732).
#   3. -identifier takes a completely separate code path (lines 2587-2628) that ignores
#      GroupTag, AssignedUser, AssignedComputerName, AddToGroup, Assign and Reboot.
#
# The engine's other post-assignment switches (-Wipe, -Sysprep, -preprov, -ChangePK) are
# deliberately never emitted. They were removed from the GUI because none of them could be
# relied on from here: -Wipe lacks the Graph permission it needs and breaks on devices that
# are not Intune-enrolled, -Sysprep and -ChangePK never check their exit codes, and -preprov
# downloads an unsigned, unpinned executable from GitHub and runs it elevated.

function New-ApRegistrationRequest {
    <#
    .SYNOPSIS
    Default UI state for a registration request.

    .DESCRIPTION
    Returned as an ordered hashtable so callers can tweak fields before handing it to
    Build-ApEngineArguments. Keeping the default shape in one place stops the UI and the
    tests from drifting apart.
    #>
    [CmdletBinding()]
    param()

    return [ordered]@{
        # Register = push to tenant; Export = offline CSV only.
        Operation            = 'Register'

        # v1 = hardware hash (windowsAutopilotDeviceIdentities)
        # v2 = device identifier for Device Preparation (importedDeviceIdentities)
        Mode                 = 'v1'

        GroupTag             = ''
        AssignedUser         = ''
        AssignedComputerName = ''
        AddToGroup           = ''

        WaitForAssignment    = $false
        Reboot               = $false

        # Device Preparation (v2) restart. Deliberately NOT an engine switch: the engine's
        # -Reboot is nested inside its assignment wait, which the -identifier path never
        # reaches, so the GUI performs this restart itself once the import succeeds.
        RebootAfterImport    = $false

        # update | delete | skipcheck
        ExistingDevicePolicy = 'update'

        OutputFile           = ''
        Append               = $false
        Partner              = $false
    }
}

function Build-ApEngineArguments {
    <#
    .SYNOPSIS
    Maps a registration request to community-script parameters.

    .OUTPUTS
    PSCustomObject with:
      Parameters       ordered hashtable, ready to splat
      Notes            human-readable explanations of any coercion applied
      Warnings         settings that were dropped because the chosen mode ignores them
      RestartAfterRun  v1 only: the GUI should restart the device after a successful run
      Mode/Operation   echoed back for the caller

    .EXAMPLE
    $req = New-ApRegistrationRequest
    $req.GroupTag = 'FINANCE'
    $req.Reboot = $true
    (Build-ApEngineArguments $req).Parameters   # -Assign, but no -Reboot: see constraint 1
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Request
    )

    # Accept either a hashtable or a PSCustomObject from the caller.
    $r = if ($Request -is [System.Collections.IDictionary]) { $Request } else { ConvertTo-ApHashtable $Request }

    $p = [ordered]@{}
    $notes = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]

    $operation = Get-ApRequestValue $r 'Operation' 'Register'
    $mode      = Get-ApRequestValue $r 'Mode' 'v1'
    $isV2      = ($mode -eq 'v2')

    # 'Batch' was removed in 1.3.0. The engine only reads -InputFile on its -identifier path
    # (get-windowsautopilotinfocommunity.ps1:2589), and its Process block skips device
    # collection entirely when -InputFile is set (line 2400), so a v1 batch import collected nothing and
    # reported success having imported zero devices. Fail loudly rather than build that again.
    if ($operation -notin @('Register', 'Export')) {
        throw "'$operation' is not a supported operation. Use Register or Export."
    }

    $groupTag     = (Get-ApRequestValue $r 'GroupTag' '').Trim()
    $assignedUser = (Get-ApRequestValue $r 'AssignedUser' '').Trim()
    $computerName = (Get-ApRequestValue $r 'AssignedComputerName' '').Trim()
    $addToGroup   = (Get-ApRequestValue $r 'AddToGroup' '').Trim()
    $outputFile   = (Get-ApRequestValue $r 'OutputFile' '').Trim()

    $wait   = [bool](Get-ApRequestValue $r 'WaitForAssignment' $false)
    $reboot = [bool](Get-ApRequestValue $r 'Reboot' $false)
    $append = [bool](Get-ApRequestValue $r 'Append' $false)
    $partner = [bool](Get-ApRequestValue $r 'Partner' $false)
    $policy = Get-ApRequestValue $r 'ExistingDevicePolicy' 'update'

    if ($isV2) { $p['identifier'] = $true }

    # ---- offline export -------------------------------------------------------
    if ($operation -eq 'Export') {
        if (-not $outputFile) { throw 'An output file is required for an offline export.' }

        $p['OutputFile'] = $outputFile
        if ($append) { $p['Append'] = $true }

        if ($isV2) {
            # The -identifier branch writes Manufacturer,Model,Serial and ignores the rest.
            if ($groupTag) { $warnings.Add('Group tag is not used by a Device Preparation (v2) identifier export.') }
            if ($assignedUser) { $warnings.Add('Assigned user is not used by a Device Preparation (v2) identifier export.') }
        }
        else {
            if ($partner) {
                $p['Partner'] = $true
                # Line 2554 selects the Partner column set before the GroupTag one,
                # so a group tag supplied alongside -Partner never reaches the CSV.
                if ($groupTag) { $warnings.Add('Partner CSV format does not include a Group Tag column; the tag will be omitted.') }
                if ($assignedUser) { $warnings.Add('Partner CSV format does not include an Assigned User column; the user will be omitted.') }
            }
            else {
                if ($groupTag) { $p['GroupTag'] = $groupTag }
                if ($assignedUser) { $p['AssignedUser'] = $assignedUser }
            }
        }

        return [pscustomobject]@{
            Parameters      = $p
            Notes           = $notes.ToArray()
            Warnings        = $warnings.ToArray()
            RestartAfterRun = $false
            Mode            = $mode
            Operation       = $operation
        }
    }

    # ---- online: Register ----------------------------------------------------
    $p['Online'] = $true

    if ($isV2) {
        # Constraint 3: the -identifier path ignores all of these. Warn rather than
        # emit them, so the tech is told instead of quietly getting a different result.
        if ($groupTag)     { $warnings.Add('Group tag is ignored in Device Preparation (v2) mode. v2 assigns devices via the Entra group on the Device Preparation policy.') }
        if ($assignedUser) { $warnings.Add('Assigned user is ignored in Device Preparation (v2) mode.') }
        if ($computerName) { $warnings.Add('Computer name is ignored in Device Preparation (v2) mode.') }
        if ($addToGroup)   { $warnings.Add('Add-to-group is ignored in Device Preparation (v2) mode; add the device to the policy''s Entra group afterwards.') }
        if ($wait)         { $warnings.Add('Profile-assignment wait does not apply in Device Preparation (v2) mode.') }
        if ($reboot)       { $warnings.Add('Reboot-when-assigned does not apply in Device Preparation (v2) mode.') }

        return [pscustomobject]@{
            Parameters      = $p
            Notes           = $notes.ToArray()
            Warnings        = $warnings.ToArray()
            # The v2 restart is its own option, handled by the caller.
            RestartAfterRun = $false
            Mode            = $mode
            Operation       = $operation
        }
    }

    # ---- v1 online -----------------------------------------------------------
    if ($groupTag)     { $p['GroupTag'] = $groupTag }
    if ($assignedUser) { $p['AssignedUser'] = $assignedUser }
    if ($computerName) { $p['AssignedComputerName'] = $computerName }

    if ($addToGroup) {
        # -AddToGroup is [String[]]; accept a comma- or semicolon-separated UI field.
        $groups = @($addToGroup -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($groups.Count -gt 0) { $p['AddToGroup'] = $groups }
    }

    # Constraint 2: never leave the existing-device decision to a Read-Host prompt.
    switch ($policy) {
        'delete' {
            $p['delete'] = $true
            $notes.Add('An existing registration for this serial will be deleted from Autopilot, Intune and Entra ID, then re-added.')
        }
        'skipcheck' {
            $p['newdevice'] = $true
            # Up to v5.0.16 the lookup loaded every Autopilot device in the tenant, so skipping it
            # saved minutes on a large tenant. v5.0.17 looks the serial up directly (line 2721).
            $notes.Add('Skipping the existing-device lookup. If this serial is already registered, the import will fail.')
        }
        default {
            $p['updatetag'] = $true
            # v5.0.17 only touches the tag when one is given (line 2761); an empty -GroupTag
            # leaves the existing tag in place rather than clearing it.
            if ($groupTag) {
                $notes.Add("An existing registration for this serial will be kept and its group tag set to '$groupTag'.")
            }
            else {
                $notes.Add('An existing registration for this serial will be kept, with its group tag unchanged.')
            }
        }
    }
    # Belt and braces: -Force is only read in the existing-device decision (line 2732), after
    # -delete, so it is harmless alongside -updatetag/-delete and guarantees the run never blocks.
    $p['Force'] = $true

    # Constraint 1: the restart waits for assignment, and this tool performs it, not the engine.
    if ($wait -or $reboot) {
        $p['Assign'] = $true
        if ($reboot -and -not $wait) {
            $notes.Add('Waiting for profile assignment was enabled automatically: the device only restarts once the profile is assigned.')
        }
    }

    if ($reboot) {
        $notes.Add('This tool restarts the device once the profile is assigned, and only if the run succeeded.')
    }

    return [pscustomobject]@{
        Parameters      = $p
        Notes           = $notes.ToArray()
        Warnings        = $warnings.ToArray()
        RestartAfterRun = $reboot
        Mode            = $mode
        Operation       = $operation
    }
}

function Get-ApRequestValue {
    <#
    .SYNOPSIS
    Reads a key from the request with a default, tolerating hashtable or object input.
    #>
    param(
        [Parameter(Mandatory)]$Request,
        [Parameter(Mandatory)][string]$Name,
        $Default
    )

    if ($Request -is [System.Collections.IDictionary]) {
        if ($Request.Contains($Name) -and $null -ne $Request[$Name]) { return $Request[$Name] }
        return $Default
    }

    $prop = $Request.PSObject.Properties[$Name]
    if ($prop -and $null -ne $prop.Value) { return $prop.Value }
    return $Default
}

function ConvertTo-ApArgumentArray {
    <#
    .SYNOPSIS
    Parameter hashtable -> flat argument array for powershell.exe -File.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$Parameters
    )

    $argList = New-Object System.Collections.Generic.List[string]

    foreach ($key in $Parameters.Keys) {
        $value = $Parameters[$key]

        if ($value -is [bool] -or $value -is [switch]) {
            if ($value) { $argList.Add("-$key") }
            continue
        }

        $argList.Add("-$key")
        if ($value -is [Array]) {
            # A [String[]] parameter takes comma-separated values on a command line.
            $argList.Add(($value -join ','))
        }
        else {
            $argList.Add("$value")
        }
    }

    return $argList.ToArray()
}

function Get-ApPreviewCommand {
    <#
    .SYNOPSIS
    Renders the exact invocation for the "Preview command" dry-run.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$Parameters,
        [string]$ScriptPath = 'get-windowsautopilotinfocommunity.ps1'
    )

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append(('& "{0}"' -f $ScriptPath))

    foreach ($key in $Parameters.Keys) {
        $value = $Parameters[$key]

        if ($value -is [bool] -or $value -is [switch]) {
            if ($value) { [void]$sb.Append(" -$key") }
            continue
        }

        if ($value -is [Array]) {
            $quoted = @($value | ForEach-Object { "'{0}'" -f ($_ -replace "'", "''") })
            [void]$sb.Append((' -{0} {1}' -f $key, ($quoted -join ',')))
        }
        else {
            [void]$sb.Append((" -{0} '{1}'" -f $key, ("$value" -replace "'", "''")))
        }
    }

    return $sb.ToString()
}
