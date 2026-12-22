# Autopilot Import GUI (Community)

[![PowerShell Gallery](https://img.shields.io/powershellgallery/v/Get-WindowsAutopilotImportGUICommunity?label=PowerShell%20Gallery&cacheSeconds=1800)](https://www.powershellgallery.com/packages/Get-WindowsAutopilotImportGUICommunity)
[![Downloads](https://img.shields.io/powershellgallery/dt/Get-WindowsAutopilotImportGUICommunity?label=downloads&cacheSeconds=1800)](https://www.powershellgallery.com/packages/Get-WindowsAutopilotImportGUICommunity)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

Register Windows devices with Autopilot from a window instead of the command line. It is a graphical front end for Andrew S Taylor's [Windows Autopilot Community script](https://github.com/andrew-s-taylor/WindowsAutopilotInfo), and supports both **Autopilot v1** (hardware hash) and **Autopilot v2** (Device Preparation).

By [Mark Orr](https://github.com/markorr321) · [orr365.tools](https://orr365.tools) · [apigc.orr365.tech](https://apigc.orr365.tech)

![Register page](assets/01-register-v1.png)

---

## Quick start

On a new device at the Windows setup screens (OOBE), press <kbd>Shift</kbd>+<kbd>F10</kbd> to open a command prompt, then run:

```powershell
powershell
Set-ExecutionPolicy Bypass -Force
Install-Script Get-WindowsAutopilotImportGUICommunity -Force
Get-WindowsAutopilotImportGUICommunity.ps1
```

If you are asked to install the NuGet provider, answer **Y**.

The app opens. Add a group tag if you use one, click **Register this device**, and sign in with an account that can import devices into Autopilot. By default the app uploads the device, waits for Intune to assign a deployment profile, then restarts the device so it can enroll.

On a device that is already set up, run the last three commands in an elevated Windows PowerShell window.

---

## What it does

- **Registers the device** with Autopilot v1 (uploads the hardware hash) or Autopilot v2 (imports the Device Preparation identifier). If the device cannot produce a hash, as most virtual machines cannot, it switches to v2 and says why.
- **Sets the details** you need: group tag (remembered between runs), assigned user, computer name and Entra group.
- **Waits for the profile** to be assigned and restarts the device once it is, but only after a run that succeeded.
- **Handles devices that are already registered:** update the group tag, delete and re-add, or treat it as new.
- **Shows progress in the window**, with the engine's output streamed live and a **Cancel** button.
- **Checks the network**: probes the Autopilot, Intune, Entra, activation and update endpoints and shows what is blocked.
- **Exports offline**: saves the hash or identifier to CSV without touching your tenant.
- **Runs Autopilot diagnostics and Windows Update** from the Advanced page.
- **Ships as one file.** The window, theme and engine are all embedded. Andrew Taylor's scripts are included unmodified, so their digital signatures stay valid, and you can check them from the Advanced page.

---

## Requirements

- Windows 10 or 11. It works at OOBE through <kbd>Shift</kbd>+<kbd>F10</kbd>, but not in WinPE, which has no WPF.
- **Windows PowerShell 5.1** (`powershell.exe`), not PowerShell 7. The engine runs in Windows PowerShell. If it has no working copy of `Microsoft.Graph.Authentication`, the app installs version 2.9.1 on first sign-in.
- Administrator rights, which are needed to read the hardware hash. The app asks once when it starts.
- An account that can import devices into Autopilot, such as an Intune Administrator.
- Internet access to sign in and upload the device.

<details>
<summary>Microsoft Graph permissions</summary>

The engine requests these delegated scopes when you sign in:

```
Device.ReadWrite.All
DeviceManagementManagedDevices.ReadWrite.All
DeviceManagementServiceConfig.ReadWrite.All
DeviceManagementScripts.ReadWrite.All
Group.ReadWrite.All            (only when adding the device to an Entra group)
GroupMember.ReadWrite.All      (only when adding the device to an Entra group)
```

Diagnostics run locally and need no sign-in. Only if you tick **Resolve app and policy names from Intune** does the diagnostics run sign in, and then read-only:

```
DeviceManagementApps.Read.All
DeviceManagementConfiguration.Read.All
```

</details>

---

## Other ways to run it

### From a USB stick

Everything is in one file, so you can skip the Gallery. Copy [`dist/Get-WindowsAutopilotImportGUICommunity.ps1`](dist/Get-WindowsAutopilotImportGUICommunity.ps1) to a USB stick, then at the <kbd>Shift</kbd>+<kbd>F10</kbd> prompt run:

```cmd
powershell -ExecutionPolicy Bypass -File D:\Get-WindowsAutopilotImportGUICommunity.ps1
```

Registering still needs internet access to sign in.

### Launch options

| Parameter | What it does |
|---|---|
| `-GroupTag <tag>` | Pre-fills the group tag |
| `-Mode v1` or `-Mode v2` | Starts in Autopilot v1 or v2 mode |
| `-AssignedUser <upn>` | Pre-fills the assigned user |
| `-NoElevate` | Skips the administrator prompt. The hardware hash is then unavailable. |

```powershell
Get-WindowsAutopilotImportGUICommunity.ps1 -GroupTag FINANCE -Mode v1
```

---

## Autopilot v1 or v2

The mode switch on the Register page chooses between two separate paths in the engine.

| | Autopilot v1 | Autopilot v2 (Device Preparation) |
|---|---|---|
| Uploads | The 4K hardware hash | Manufacturer, model and serial number |
| Devices are targeted by | Group tag and deployment profile | The Entra security group on your Device Preparation policy |
| Group tag, assigned user, computer name, Entra group | Available | Not used, so hidden |
| Virtual machines | Often cannot produce a hash | Work |
| Restart | Optional, once the profile is assigned | **Restart now** button, or restart after the import |

![Device Preparation mode](assets/02-register-v2.png)

For v2, restart only once the device is a member of the Entra group your Device Preparation policy targets. Otherwise it returns to OOBE before the policy can apply. That is why there are two options:

- **Restart now**, a button beside Register. Import the identifier, add the device to the group, then press it.
- **Restart this device after the identifier is imported**, a checkbox for when the device is already in the group. It only restarts after a run that succeeded.

---

## The pages

### Register

Choose the mode, then fill in the group tag, assigned user, computer name and Entra group as needed. **Preview command** shows the exact engine command without running it, which is useful for checking what will happen or for your own scripts. Deleting and re-adding an existing device asks for confirmation first.

**Restart this device once the profile is assigned** waits for the assignment, then the app restarts the device itself, and only after a successful run. It does not use the engine's own `-Reboot`, which also restarts after a timeout or a failed import and would leave the device at OOBE unregistered.

### Device

The device's full inventory, plus offline exports that never touch your tenant: hardware hash CSV (v1), device identifier CSV (v2), the partner CSV format, and copy to clipboard.

![Device page](assets/03-device.png)

### Network check

Tests the documented Autopilot, Intune, Entra, TPM attestation, activation and update endpoints on port 443, all at once. Failures sort to the top: required ones in red, optional ones in amber.

![Network check](assets/04-network.png)

### Advanced

- **Run Autopilot diagnostics** reads this device's enrollment status from its local event logs and registry. Tick **Resolve app and policy names from Intune** to show apps, policies and scripts by name instead of by ID. That option signs in to Graph read-only and is off by default, so diagnostics work at OOBE with no sign-in.
- **Install Windows updates** uses Windows' built-in update agent, so it works on a restricted OOBE network with no module download.
- **Verify engine integrity** checks the engine's digital signature and its checksum against the pinned version.
- **Repair sign-in module** reinstalls `Microsoft.Graph.Authentication` for all users.
- **Show the engine console window** helps if a run appears to stall.

![Advanced page](assets/05-advanced.png)

### Logs

The whole session, including the full output of each run, with the log file path and a copy button. Logs are saved to `%ProgramData%\AutopilotImportGUI\Logs\`.

![Logs page](assets/06-logs.png)

---

## Configuration

The app reads `config.json` from the folder it runs from first, then from `%ProgramData%\AutopilotImportGUI\`. Put one on your USB stick to pre-load your group tags and defaults:

```json
{
  "groupTagHistory": ["FINANCE", "KIOSK-EU", "LAB-VDI"],
  "lastMode": "v1",
  "waitForAssignment": true,
  "rebootWhenAssigned": true,
  "existingDevicePolicy": "update",
  "showConsoleWindow": false,
  "diagnosticsOnline": false,
  "connectivityEndpoints": null
}
```

- `existingDevicePolicy` is `update`, `delete` or `skipcheck`.
- `diagnosticsOnline: true` makes diagnostics resolve names from Intune by default.
- `connectivityEndpoints` replaces the built-in network check list. Give it an array of `{ Category, Name, Host, Port, Required }`.

---

## Compared with the original GUI

This is a ground-up rewrite of [ugurkocde/AutoPilot_Import_GUI](https://github.com/ugurkocde/AutoPilot_Import_GUI), which wrapped Michael Niehaus' original `Get-WindowsAutoPilotInfo` and so supported v1 only.

| | Original GUI | This tool |
|---|---|---|
| Engine | `Get-WindowsAutoPilotInfo` (v1 only) | `get-windowsautopilotinfocommunity.ps1` 5.0.17 (v1 and v2) |
| Window | Fixed size | Resizable, with sidebar navigation |
| Progress | Separate console windows | Live output in the window, with progress stages and Cancel |
| Network check | Present, but every check failed silently | 26 endpoints checked at once, with results in a colour-coded grid |
| Group tag | Typed every time | Drop-down that remembers previous tags |
| Already-registered device | The engine's hidden prompt hung the run | Update the tag, delete and re-add, or treat as new |
| Extras | None | Assigned user, computer name, Entra group, offline export, diagnostics |
| Windows Update | Downloads the `PSWindowsUpdate` module | Uses the built-in update agent |

---

## Contributing

Found a bug or have an idea? [Open an issue](https://github.com/markorr321/Get-WindowsAutopilotImportCommunity/issues/new/choose).

See [CONTRIBUTING.md](CONTRIBUTING.md) for building from source, the tests and the project layout. Changes between versions are in the [CHANGELOG](CHANGELOG.md).

---

## Credits

- **Author:** Mark Orr, [@markorr321](https://github.com/markorr321) · [orr365.tools](https://orr365.tools)
- **Engine:** [`get-windowsautopilotinfocommunity.ps1`](https://github.com/andrew-s-taylor/WindowsAutopilotInfo) and `Get-AutopilotDiagnosticsCommunity.ps1` © Andrew S Taylor, MIT. Included unmodified. See [`vendor/VERSION.json`](vendor/VERSION.json) for the pinned versions and checksums.
- **Original concept:** [AutoPilot_Import_GUI](https://github.com/ugurkocde/AutoPilot_Import_GUI) © 2023 Ugur Koc, MIT. No code from it is included here.
- The community script derives from Microsoft's `Get-WindowsAutoPilotInfo` by Michael Niehaus.

MIT licensed. See [LICENSE](LICENSE).
