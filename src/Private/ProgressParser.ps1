# ProgressParser.ps1 -- turns community-script console output into UI progress state.
#
# Wrapping a console script means the only progress signal available is its stdout.
# Fortunately get-windowsautopilotinfocommunity.ps1 emits stable, greppable lines, so we
# can drive a real staged progress bar instead of the indeterminate spinner the original
# GUI never even had. Line references are to v5.0.17.
#
# The state carries the run's mode. v5.0.17 prints "Device <serial> already exists in
# Autopilot" on the v1 path and "Device <serial> already exists in AutoPilot" on the v2
# identifier path; -match is case-insensitive, so without the mode a v1 run that found an
# existing registration was marked complete before it had imported anything.
#
# Stages, in the order the script performs them:
#   Connect  -> Collect -> Import -> Sync -> Assign -> Complete
#
# Pure function, unit-tested in tests\ProgressParser.Tests.ps1. If upstream changes its
# wording the parser degrades to "no progress update" rather than breaking the run --
# Update-ApProgressState returns $null for unrecognised lines and the caller keeps the
# previous state.

$script:ApStageOrder = @('Connect', 'Collect', 'Import', 'Sync', 'Assign', 'Complete')

function New-ApProgressState {
    <#
    .SYNOPSIS
    Initial progress state for a run.

    .PARAMETER Mode
    v1 (hardware hash) or v2 (Device Preparation identifier). Decides which of the engine's
    look-alike lines count as completion.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet('v1', 'v2')][string]$Mode = 'v1'
    )

    return [ordered]@{
        Mode         = $Mode
        Stage        = 'Connect'
        StageLabel   = 'Signing in...'
        Current      = 0
        Total        = 0
        Percent      = 0
        IsComplete   = $false
        IsError      = $false
        ErrorMessage = ''
        LastMessage  = ''
    }
}

function Get-ApStageWeight {
    <#
    .SYNOPSIS
    Percentage floor for each stage, so the bar advances monotonically across stages.
    #>
    param([string]$Stage)

    switch ($Stage) {
        'Connect'  { return @{ Floor = 0;   Span = 10 } }
        'Collect'  { return @{ Floor = 10;  Span = 10 } }
        'Import'   { return @{ Floor = 20;  Span = 35 } }
        'Sync'     { return @{ Floor = 55;  Span = 20 } }
        'Assign'   { return @{ Floor = 75;  Span = 24 } }
        'Complete' { return @{ Floor = 100; Span = 0 } }
        default    { return @{ Floor = 0;   Span = 0 } }
    }
}

function Update-ApProgressState {
    <#
    .SYNOPSIS
    Folds one output line into the progress state.

    .DESCRIPTION
    Returns the updated state when the line was meaningful, otherwise $null so the caller
    knows nothing changed. Mutates and returns the same object for cheapness.

    .PARAMETER State
    State from New-ApProgressState.

    .PARAMETER Line
    A single line of script output.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$State,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Line
    )

    if ([string]::IsNullOrWhiteSpace($Line)) { return $null }

    $text = $Line.Trim()
    $changed = $false

    $isV2 = ($State.Contains('Mode') -and $State.Mode -eq 'v2')

    # The first failure is usually the cause; later ones are its consequences (a rejected
    # import leaves nothing to assign), so keep the first message.
    $firstError = if ($State.IsError) { $State.ErrorMessage } else { $null }

    # ---- "Waiting for N of M to be <imported|synced|assigned>" (2811 / 2862 / 2984) ----
    if ($text -match 'Waiting for\s+(\d+)\s+of\s+(\d+)\s+to be\s+(imported|synced|assigned)') {
        $remaining = [int]$Matches[1]
        $total     = [int]$Matches[2]
        $verb      = $Matches[3]

        $stage = switch ($verb) {
            'imported' { 'Import' }
            'synced'   { 'Sync' }
            'assigned' { 'Assign' }
        }

        # The script reports how many are still outstanding, not how many are done.
        $done = [Math]::Max(0, $total - $remaining)

        $State.Stage      = $stage
        $State.Current    = $done
        $State.Total      = $total
        $State.StageLabel = switch ($stage) {
            'Import' { if ($total -gt 1) { "Importing $done of $total devices" } else { 'Importing device into Autopilot' } }
            'Sync'   { if ($total -gt 1) { "Syncing $done of $total devices" }   else { 'Waiting for Intune sync' } }
            'Assign' { if ($total -gt 1) { "Assigning profile to $done of $total" } else { 'Waiting for deployment profile assignment' } }
        }

        # A v1 run registers this one device, so an empty assignment list means the import or
        # the existing-device step failed. v5.0.17 still goes on to print "Profiles assigned to
        # all devices" for an empty list, and that line must not read as success.
        if ($stage -eq 'Assign' -and $total -eq 0 -and -not $isV2) {
            $State.IsError = $true
            $State.ErrorMessage = 'No device reached profile assignment, so the registration did not complete. See the log for the step that failed.'
        }
        $changed = $true
    }
    # ---- stage completion markers ----
    elseif ($text -match 'devices imported successfully') {
        $State.Stage = 'Sync'
        $State.StageLabel = 'Import complete, waiting for Intune sync'
        $changed = $true
    }
    elseif ($text -match 'All devices synced') {
        $State.Stage = 'Assign'
        $State.StageLabel = 'Sync complete, waiting for profile assignment'
        $changed = $true
    }
    elseif ($text -match 'Profiles assigned to all devices') {
        $State.Stage = 'Complete'
        $State.StageLabel = 'Deployment profile assigned'
        $State.IsComplete = $true
        $changed = $true
    }
    # ---- connect / collect ----
    elseif ($text -match 'Connected to Intune tenant\s+(.+)$') {
        $State.Stage = 'Collect'
        $State.StageLabel = 'Signed in, collecting device details'
        $changed = $true
    }
    elseif ($text -match 'Gathered details for device with serial number:\s*(\S+)') {
        $State.Stage = 'Import'
        $State.StageLabel = "Collected hardware details for $($Matches[1])"
        $changed = $true
    }
    # ---- v1 existing-device handling (2706-2780) ----
    elseif ($text -match 'Checking for existing devices in Autopilot') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Checking whether this device is already registered'
        $changed = $true
    }
    elseif (-not $isV2 -and $text -match '^Device (.+) already exists in Autopilot$') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Device is already registered in Autopilot'
        $changed = $true
    }
    elseif ($text -match 'Updating group tag on existing device') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Updating the group tag on the existing registration'
        $changed = $true
    }
    elseif ($text -match 'leaving existing group tag on .+ unchanged') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Keeping the existing registration and its group tag'
        $changed = $true
    }
    elseif ($text -match '^Deleting device .+ from (Intune|Autopilot|Entra ID)$') {
        $State.Stage = 'Import'
        $State.StageLabel = "Removing the existing registration from $($Matches[1])"
        $changed = $true
    }
    elseif ($text -match 'Waiting for Autopilot to remove device') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Waiting for Autopilot to remove the old registration'
        $changed = $true
    }
    elseif ($text -match '^Adding device .+ back to Autopilot$') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Re-adding device to Autopilot'
        $changed = $true
    }
    elseif ($text -match 'Adding new device serial') {
        $State.Stage = 'Import'
        $State.StageLabel = 'Adding device to Autopilot'
        $changed = $true
    }
    # ---- Autopilot v2 / Device Preparation identifier path (2587-2628) ----
    elseif ($isV2 -and $text -match 'Checking if device (.+) exists in AutoPilot$') {
        $State.Stage = 'Import'
        $State.StageLabel = "Checking for an existing identifier for $($Matches[1])"
        $changed = $true
    }
    elseif ($isV2 -and $text -match '^Device (.+) added to AutoPilot$') {
        $State.Stage = 'Complete'
        $State.StageLabel = "Device identifier imported for $($Matches[1])"
        $State.IsComplete = $true
        $changed = $true
    }
    elseif ($isV2 -and $text -match '^Device (.+) already exists in AutoPilot$') {
        $State.Stage = 'Complete'
        $State.StageLabel = "Device identifier already present for $($Matches[1])"
        $State.IsComplete = $true
        $changed = $true
    }
    # ---- failures ----
    elseif ($text -match 'Timed out after (\d+) minutes waiting for \d+ device\(s\) to (be imported|sync|be assigned a profile)') {
        # New in v5.0.17 (2816 / 2867 / 2989). The engine carries on afterwards, and on the
        # assignment timeout it still honours -Reboot, so this has to be surfaced here.
        $what = switch ($Matches[2]) {
            'be imported'           { 'Importing into Autopilot' }
            'sync'                  { 'Syncing to Intune' }
            'be assigned a profile' { 'Deployment profile assignment' }
        }
        $State.IsError = $true
        $State.ErrorMessage = "$what did not finish within $($Matches[1]) minutes."
        $changed = $true
    }
    elseif ($text -match '^(?:WARNING:\s*)?Failed to delete device (.+?):\s*(.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "Could not delete the existing registration for $($Matches[1]): $($Matches[2])"
        $changed = $true
    }
    elseif ($text -match 'Device (.+) is still registered in Autopilot after (\d+) minutes') {
        $State.IsError = $true
        $State.ErrorMessage = "The old registration for $($Matches[1]) was still in Autopilot after $($Matches[2]) minutes, so the device was not re-added."
        $changed = $true
    }
    elseif ($text -match '^(.+?):\s+error(?:\s+(\S+))?(?:\s+(\S+))?\s*$') {
        # Per-device import result, "<serial>: <status> <errorCode> <errorName>" (2826; 2155
        # prefixes "Serial number "). Not new, but before this nothing flagged it, so a rejected
        # import (a serial registered to another tenant, say) still finished as "Completed".
        $serialText = $Matches[1] -replace '^Serial number\s+', ''
        $detail = (@($Matches[3], $Matches[2]) | Where-Object { $_ }) -join ', '
        $State.IsError = $true
        $State.ErrorMessage = "Autopilot rejected the import for $serialText" + $(if ($detail) { " ($detail)." } else { '.' })
        $changed = $true
    }
    elseif ($text -match 'Unable to retrieve device hardware data') {
        $State.IsError = $true
        $State.ErrorMessage = 'Could not read the hardware hash. Run as administrator, and note that virtual machines often cannot provide one.'
        $changed = $true
    }
    elseif ($text -match 'Unable to find group\s+(.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "Entra group '$($Matches[1])' was not found."
        $changed = $true
    }
    # Group membership (2896-2951). Script-level Write-Error lines arrive prefixed with the
    # engine's path ("C:\...\engine.ps1 : Failed to ..."), so these are not anchored.
    elseif ($text -match 'Found (\d+) groups named ''(.+?)'', skipping') {
        $State.IsError = $true
        $State.ErrorMessage = "$($Matches[1]) Entra groups are named '$($Matches[2])', so the device was not added to any of them. Group names must be unique."
        $changed = $true
    }
    elseif ($text -match 'Device (.+) has no Entra device yet, skipping group (.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "The device was not added to group '$($Matches[2])' because it has no Entra device yet."
        $changed = $true
    }
    elseif ($text -match 'Unable to find Entra device with ID\s*(\S*)') {
        $State.IsError = $true
        $State.ErrorMessage = "The device's Entra object ($($Matches[1])) was not found, so it was not added to the group."
        $changed = $true
    }
    elseif ($text -match 'Failed to add device (.+?) to group (.+?):\s*(.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "Could not add the device to group '$($Matches[2])': $($Matches[3])"
        $changed = $true
    }
    # Helper failures. v5.0.17 removed the `break` that used to end the run silently after
    # these, so the run now carries on (to "Profiles assigned to all devices" for an empty
    # list). Read failures (Get-AutopilotDevice and friends) are deliberately not matched:
    # they recur harmlessly while the engine polls for a device that has not synced yet.
    elseif ($text -match '^Add-AutopilotImportedDevice\s*:\s*(?:[\w\.]+Exception:\s*)?(.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "Autopilot did not accept the import request: $($Matches[1])"
        $changed = $true
    }
    elseif ($text -match '^Set-AutopilotDevice\s*:\s*(?:[\w\.]+Exception:\s*)?(.+)$') {
        $State.IsError = $true
        $State.ErrorMessage = "Could not update the Autopilot registration: $($Matches[1])"
        $changed = $true
    }
    elseif ($text -match '^\s*Connect-MgGraph\s*:' -or $text -match 'Authentication needed' -or $text -match 'InteractiveBrowserCredential authentication failed') {
        $State.IsError = $true
        $State.ErrorMessage = 'Sign-in to Microsoft Graph failed. Check network connectivity and try again.'
        $changed = $true
    }
    elseif ($text -match '^\s*Invoke-MgGraphRequest\s*:\s*(.+)$') {
        # Any Graph call, not only sign-in: the group lookup and the v2 identifier import both
        # surface failures this way.
        $State.IsError = $true
        $State.ErrorMessage = "A Microsoft Graph request failed: $($Matches[1].Trim())"
        $changed = $true
    }
    elseif ($text -match 'command was found in the module\s+''([^'']+)''.+could not be loaded') {
        # PowerShell raises this at command resolution, so it is not suppressible with
        # -ErrorAction and it aborts whatever was running.
        $State.IsError = $true
        $State.ErrorMessage = "PowerShell could not load the '$($Matches[1])' module in the engine process. This usually means PSModulePath is broken for that session."
        $changed = $true
    }
    elseif ($text -match '^ERROR:\s*(.+)$') {
        # Emitted by the launcher itself. Surfacing it means the status bar names the real
        # cause instead of only reporting a non-zero exit code.
        $State.IsError = $true
        $State.ErrorMessage = $Matches[1].Trim()
        $changed = $true
    }

    if (-not $changed) { return $null }

    if ($firstError) { $State.ErrorMessage = $firstError }
    $State.LastMessage = $text
    $State.Percent = Get-ApProgressPercent -State $State
    return $State
}

function Get-ApProgressPercent {
    <#
    .SYNOPSIS
    Percentage for the progress bar, monotonic across stages.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$State
    )

    if ($State.IsComplete) { return 100 }

    $weight = Get-ApStageWeight $State.Stage
    $percent = $weight.Floor

    if ($State.Total -gt 0 -and $weight.Span -gt 0) {
        $fraction = [Math]::Min(1.0, [double]$State.Current / [double]$State.Total)
        $percent = $weight.Floor + [int]([Math]::Floor($fraction * $weight.Span))
    }

    return [Math]::Max(0, [Math]::Min(100, $percent))
}

function Test-ApStageReached {
    <#
    .SYNOPSIS
    True when $Stage is at or beyond $Reference in the pipeline order.
    #>
    param(
        [Parameter(Mandatory)][string]$Stage,
        [Parameter(Mandatory)][string]$Reference
    )

    $a = [Array]::IndexOf($script:ApStageOrder, $Stage)
    $b = [Array]::IndexOf($script:ApStageOrder, $Reference)
    if ($a -lt 0 -or $b -lt 0) { return $false }
    return ($a -ge $b)
}
