# UpdateEverything

One self-contained PowerShell script that fully updates a Windows PC: per-user apps, Microsoft Store apps, machine-wide apps and Windows Update (including drivers). It doesn't need any PowerShell modules.

## What it does

1. **Self-elevates** into Windows PowerShell 5.1. If you start it from PowerShell 7, it relaunches in 5.1.
2. **User and Store apps.** For every logged-on user, a temporary scheduled task runs `winget upgrade --all --scope user` *as that user, without elevation*. Store (MSIX) apps get updated through the `msstore` source. Each user's output streams live into the elevated window.
3. **Machine apps.** Runs `winget upgrade --all --scope machine` elevated.
4. **Store apps.** Asks the Store itself for updates (the same thing its "Get updates" button does). It catches apps that winget doesn't know about, waits for them to install and reports each one. If a policy blocks Store downloads (for example "Do not connect to any Windows Update Internet locations", which the Store goes through), the step is skipped and the policy is named.
5. **Windows Update.** Uses the Windows Update Agent COM API directly (`Microsoft.Update.Session`): search, download, then a quiet install, with a result for each update.

At the end it prints a summary table. If an update needs a restart, it can reboot for you.

### Why there's no module

`PSWindowsUpdate` can fail on some machines with `ArgumentException: Value does not fall within the expected range`. The COM API underneath works fine, so the script calls it directly.

### When winget is missing for the admin account

If App Installer was never registered for the elevated profile, the script registers it. If that fails too, it runs `winget.exe` straight from the package folder with its VC++ runtime on `PATH`.

## Quick start

Paste this into any PowerShell window. You don't need to open it as admin, because the script asks for elevation itself. It downloads the script to a file and runs it from there:

```powershell
irm https://raw.githubusercontent.com/Rev4N1/UpdateEverything/main/UpdateEverything.ps1 -OutFile "$env:TEMP\UpdateEverything.ps1"; & "$env:TEMP\UpdateEverything.ps1"
```

Parameters go at the end, for example `& "$env:TEMP\UpdateEverything.ps1" -Reboot`. To keep the script, download it to a fixed folder (for example `C:\Tools`) and run it from there.

### Running from memory (`irm | iex`)

The script can also run straight from memory:

```powershell
irm https://raw.githubusercontent.com/Rev4N1/UpdateEverything/main/UpdateEverything.ps1 | iex
```

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/Rev4N1/UpdateEverything/main/UpdateEverything.ps1))) -Reboot
```

In that case it saves itself to `%TEMP%`, elevates from that file, and deletes the file when it's done. Your window stays open, and `$LASTEXITCODE` holds the result.

> Endpoint protection such as SentinelOne flags `irm | iex`, because running downloaded code straight from memory is a common malware pattern. On managed PCs, use the download-and-run command above. With either command you're running code from the internet, so read the script first if you don't trust the source.

## Usage

```powershell
Unblock-File .\UpdateEverything.ps1
.\UpdateEverything.ps1
```

```powershell
# Skip some Windows updates by title, and reboot automatically if needed
.\UpdateEverything.ps1 -Exclude 'Silverlight','Apple, Inc.' -Reboot

# Only Windows Update, temporarily targeting a feature release
.\UpdateEverything.ps1 -TargetRelease 26H2 -SkipUserApps -SkipMachineApps -SkipStore
```

| Parameter | Description |
|---|---|
| `-Exclude` | Windows Update titles to skip. Matches any part of the title (literal, case-insensitive). |
| `-SkipUserApps` | Don't update per-user or Store apps for logged-on users. |
| `-SkipMachineApps` | Skip the machine-wide winget upgrade. |
| `-SkipStore` | Don't run the Store's own app update. |
| `-SkipWindowsUpdate` | Skip Windows Update. |
| `-SkipDrivers` | Windows Update installs software updates only, no drivers. This happens automatically when a policy ("Do not include drivers with Windows Updates", "Turn off Windows Update device driver searching", driver search order) or Device installation settings turn off drivers from Windows Update. |
| `-TargetRelease` | Temporarily set `TargetReleaseVersionInfo` (for example `26H2`) so that an optional or pinned feature update is offered. The previous policy values are restored afterwards. |
| `-IncludeUnknown` | Let winget upgrade packages whose installed version it can't determine. |
| `-UserTimeoutMinutes` | Maximum time for each user's app run. Default: 90. |
| `-StoreTimeoutMinutes` | Maximum time to wait for Store app updates to finish. Default: 30. |
| `-Reboot` | If a restart is needed, restart after a 60-second countdown (`shutdown /a` cancels it). |
| `-NoPause` | Don't wait for Enter at the end. Use this for unattended runs. |

### Exit codes

| Code | Meaning |
|---|---|
| `0` | Everything succeeded. |
| `1` | Something failed or only partly succeeded, or another run is already in progress. |
| `3010` | Succeeded, but a reboot is pending and `-Reboot` wasn't given. |

## Footprint

- Writes no logs.
- Uses a temporary folder, `%SystemRoot%\Temp\UpdateAll_<random>`, and temporary tasks under `\UpdateAll\` in Task Scheduler. Both are removed at the end, including after errors or Ctrl+C. If an earlier run was killed, its leftovers are cleaned up on the next run.
- Only one run at a time, enforced by a global mutex.

## Requirements

- Windows 10 or 11, Windows PowerShell 5.1, an administrator account.
- App Installer (winget) for the app phases.

## Notes

- A management agent (an RMM tool or Intune) may pin `TargetReleaseVersionInfo` or re-apply its own Windows Update settings. `-TargetRelease` only changes the pin for the duration of the run.
- MSIX apps provisioned machine-wide (for example an old `Microsoft.Teams.Free`) can fail in the machine phase with `0x80070005`. Update them per user, or exclude them with `winget pin add --id <id>`.

## License

[MIT](LICENSE)
