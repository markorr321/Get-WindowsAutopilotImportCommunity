# Contributing

Notes for building, testing and releasing Autopilot Import GUI (Community). For using the tool, see the [README](README.md).

## Reporting bugs and requesting features

[Open an issue](https://github.com/markorr321/Get-WindowsAutopilotImportCommunity/issues/new/choose) and pick **Bug report** or **Feature request**. For a bug, include the versions from the bottom of the sidebar and the session log. Remove serial numbers, account names and tenant names first, because issues are public.

If the same error happens when you run `get-windowsautopilotinfocommunity.ps1` on its own, it's an engine bug: report it to [Andrew S Taylor's repository](https://github.com/andrew-s-taylor/WindowsAutopilotInfo/issues).

## Building from source

```powershell
.\build.ps1                        # runs the tests, then writes dist\Get-WindowsAutopilotImportGUICommunity.ps1
.\build.ps1 -SkipTests             # skips the Pester tests
.\build.ps1 -UpdateVendorManifest  # after refreshing vendor\ from upstream
```

To run the development copy without building, run `Get-WindowsAutopilotImportGUICommunity.ps1` in the repository root. It dot-sources `src\`.

The build inlines both XAML files and embeds each vendored script as base64 of its exact bytes, never re-encoded text, so Andrew Taylor's Authenticode signatures survive. The checksum is verified after the round trip at build time.

## Tests

```powershell
Invoke-Pester .\tests                                                          # unit tests
powershell.exe -STA -ExecutionPolicy Bypass -File tests\Test-Distribution.ps1  # checks on the built file
```

`build.ps1` runs the unit tests and refuses to produce a build if any fail. `Test-Distribution.ps1` also proves the embedded engine still reports a **Valid** Authenticode signature after the base64 round trip, signed by the publisher recorded in `vendor\VERSION.json`.

The unit tests pin down three engine behaviours that otherwise fail silently. See `src\Private\ArgumentBuilder.ps1` for the full reasoning.

1. `-Reboot` is nested inside `if ($Assign)`, and in engine 5.0.17 it also fires after a timeout or a failed import. The builder never emits it: a requested restart turns `-Assign` on, and the GUI restarts the device itself after a successful run.
2. An already-registered serial with neither `-delete` nor `-updatetag` hits a `Read-Host` prompt, which hangs behind a hidden console. The builder always emits an explicit policy plus `-Force`.
3. `-identifier` takes a separate code path that ignores group tag, assigned user, computer name, Entra group, assign and reboot.

## Project layout

```
Get-WindowsAutopilotImportGUICommunity.ps1   development entry point (dot-sources src\)
build.ps1                                    builds dist\, the single self-contained script
publish.ps1                                  publishes dist\ to the PowerShell Gallery
src\Views\MainWindow.xaml                    the window; the @THEME@ token receives the theme
src\Themes\Dark.xaml                         palette and control templates
src\Private\ArgumentBuilder.ps1              UI state -> engine parameters (pure, tested)
src\Private\ProgressParser.ps1               engine output -> progress state (pure, tested)
src\Private\ScriptRunner.ps1                 child process, live log tail, cancel
src\Private\Connectivity.ps1                 endpoint list and concurrent probes
src\Private\VendorScript.ps1                 checksum and signature checks for the engine
src\Public\Show-AutopilotImportGui.ps1       window construction and wiring
vendor\                                      pinned community scripts and VERSION.json
tests\                                       Pester tests and the distribution checks
docs\                                        the apigc.orr365.tech site (GitHub Pages)
```

## Releasing

1. Bump `$script:ApAppVersion` in [src\Public\Show-AutopilotImportGui.ps1](src/Public/Show-AutopilotImportGui.ps1). The build stamps it into `PSScriptInfo`, the About card and the sidebar.
2. Add the release to [CHANGELOG.md](CHANGELOG.md).
3. Build, then publish from Windows PowerShell 5.1 (`Publish-Script` is PowerShellGet v2):

```powershell
powershell.exe -File .\publish.ps1 -WhatIf                 # checks everything, uploads nothing
powershell.exe -File .\publish.ps1 -ApiKey '<your-api-key>'
```

`publish.ps1` refuses to upload unless the build is current. It re-runs the distribution checks, confirms `dist` is newer than everything in `src\` and `vendor\`, confirms the built version matches `$script:ApAppVersion`, and confirms the version is newer than the one on the Gallery. A published version can only be unlisted, never replaced, so these checks run before anything is sent.
