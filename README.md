# ClearStart 11 — Windows 11 optimization for everyday PCs

ClearStart 11 is a free, open-source Windows 11 optimizer for reviewing startup apps and cleanup options. It combines reversible desktop and sign-in tuning, WinGet app updates and a Microsoft Office installer in a single PowerShell utility. Start with a local report, then choose changes in the graphical interface or on the command line.

[Download the latest release](https://github.com/PauloFrenetik/ClearStart11/releases/latest) · [Quick start](Quick-Start.txt) · [Code signing policy](#code-signing-policy) · [Privacy](PRIVACY.md) · [MIT License](LICENSE)

![ClearStart 11 device profiles and performance selections](docs/performance.png)

## Get started

1. Download the **ClearStart11 ZIP** from [Releases](https://github.com/PauloFrenetik/ClearStart11/releases/latest) or use **Code → Download ZIP** for the source. Extract the entire folder to a local drive.
2. Review [the launcher](Start-Optimizer.cmd) and [the PowerShell script](Win11-Optimizer.ps1). Double-click **Start-Optimizer.cmd** from a standard Windows account.
3. Open **Overview** and review the report. If sign-in is slow, open Task Manager, select **Startup apps** and sort by **Startup impact**.
4. Choose a few changes and review them. Use quick picks as a starting point. You can save and reload selections for another session. Review them again on each PC.

Use **64-bit Windows PowerShell 5.1** or **PowerShell 7** on Windows 11. The launcher uses the built-in Windows PowerShell. To use PowerShell 7, run `pwsh.exe -NoProfile -STA -File .\Win11-Optimizer.ps1`. The admin window and older Appx modules can still use Windows PowerShell 5.1. The interface uses Windows Presentation Foundation. WinGet features require Microsoft's [App Installer](https://learn.microsoft.com/en-us/windows/package-manager/winget/). If script execution is blocked, follow your organization's [PowerShell policy](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_execution_policies?view=powershell-5.1).

### If Windows asks whether to run the script

The current release is unsigned. Compare the ZIP with the SHA-256 on the release page using `Get-FileHash .\ClearStart11-v1.0.1.zip -Algorithm SHA256`. Review the extracted files. If you trust them and your policy allows it, choose **Run once** at the initial PowerShell prompt. On v1.0.1 the app reuses that session's loaded code for background work. Opening an administrator window starts a separate session.

If PowerShell reports that the downloaded script is unsigned, check the [Microsoft guidance on reviewing downloaded scripts](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.security/unblock-file). On managed devices, follow IT policy. ClearStart never unblocks files, installs certificates or changes execution policy.

See [Quick Start](Quick-Start.txt) for detailed instructions and recovery options. To remove the portable tool, first restore any desired settings, close its windows and delete the extracted folder. Uninstall programs you chose to install separately in **Settings → Apps → Installed apps**. Deleting the tool leaves those programs, updates, backups and any Office downloads intact.

## Code signing policy

**v1.0.0 and v1.0.1 are unsigned.** ClearStart 11 is seeking free open-source signing through [SignPath.io](https://signpath.io/) and [SignPath Foundation](https://signpath.org/). The Foundation has not approved the project for signing. No existing release carries its signature.

The repository owner [PauloFrenetik](https://github.com/PauloFrenetik) is the author, reviewer of external changes and designated release approver. Signed releases require multi-factor authentication, a verified [GitHub Actions build](https://github.com/PauloFrenetik/ClearStart11/actions/workflows/build.yml) of reviewed source and manual approval of each signing request.

Only the project's own PowerShell script is in scope. Release notes will identify any signed script and publisher. A SHA-256 digest checks file integrity. To check a publisher, use `Get-AuthenticodeSignature .\Win11-Optimizer.ps1` and inspect the status and signing certificate. See the [privacy policy](PRIVACY.md) for data handling and external services.

## What you can do

| Area | Options and tradeoffs |
| --- | --- |
| Overview | Check disk space, memory, startup registrations and a short sample of process activity. Disabled startup entries can still appear in the report. |
| Performance | Adjust animations, transparency, window dragging, app and folder reopening, Game Mode and background recording. Some settings take effect at the next sign-in. |
| Remove apps | Uninstall selected Store apps for the current account. **Back up projects, game saves and settings first.** Removal can permanently erase local data. |
| Services | Review Fax, downloaded maps, media sharing and retail demo mode. Only stopped services without dependents qualify. Disabling them affects everyone and may provide little benefit. |
| Power plans | Switch between installed plans and restore the original from the same user account. Some PCs expose only Balanced. Use Windows power mode to adjust efficiency and performance. |
| Windows tools | Open built-in Windows controls to review system settings. Check the consequences of cleanup and power choices before changing them. |
| Get software | Select 7-Zip, Notepad++ or stable PowerShell, or search the WinGet catalog. Verify the exact ID, publisher, version and installer source. |
| Updates | Check Windows Update and WinGet separately. Review eligible application upgrades individually or as a batch. Optional drivers and preview updates can affect stability. |
| Office | Choose an Office 2024 or Microsoft 365 edition, language and setup architecture. Download the image alone or continue to Microsoft Setup. |

### Choose a device profile

- **Laptop** reduces animations, background recording and app reopening. Review energy recommendations when working on battery.
- **Workstation** limits sign-in work and folder size lookups while keeping thumbnails for creative applications. Measure CPU and memory during your actual workload.
- **Virtual machine** cuts redraws and thumbnail generation inside the Windows guest. Host hardware, guest drivers and virtualization services stay intact.

The presets select supported preferences for review. They leave the power plan alone. Save choices writes a small text list of preference names that you can load and review on another PC.

### Installation and updates

![Office installer with language, edition and setup architecture selectors](docs/office.png)

- Use the administrator window for service changes and Windows Update downloads or installations. Keep personal settings, package management and Office in the standard window. An installer may request elevation.
- WinGet uses the configured Microsoft community source after verification. An installer hash helps detect changed files. Review each publisher before trusting its software. Bulk upgrades may skip packages or succeed only in part.
- Windows Update uses the PC's configured source. Save your work and avoid simultaneous update sessions. Use Windows Settings for feature upgrades, firmware and updates requiring interaction. Windows policy may schedule a restart.
- Office media comes from Microsoft and can occupy several gigabytes under `%LOCALAPPDATA%\Win11Optimizer\Office`. Leave the image mounted until Setup finishes. A valid license or subscription for the selected edition is required. For managed deployments, follow [Microsoft's Office deployment guidance](https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/overview-office-deployment-tool).

## Command line

Run one command at a time from the extracted folder. These examples open the interface, inspect the PC or preview a change. Search, upgrade listings and Windows Update scans use the network.

```powershell
.\Win11-Optimizer.ps1
.\Win11-Optimizer.ps1 -Audit
.\Win11-Optimizer.ps1 -MeasureLoad
.\Win11-Optimizer.ps1 -Device Laptop
.\Win11-Optimizer.ps1 -Device Workstation
.\Win11-Optimizer.ps1 -Device VM
.\Win11-Optimizer.ps1 -PowerPlan List
.\Win11-Optimizer.ps1 -PowerPlan Balanced
.\Win11-Optimizer.ps1 -Tune Transparency,Taskbar,RestartApps,RestoreFolders
.\Win11-Optimizer.ps1 -RemoveApps News,Solitaire
.\Win11-Optimizer.ps1 -DisableService Fax
.\Win11-Optimizer.ps1 -Search 'video player'
.\Win11-Optimizer.ps1 -Install '7zip,Notepad++,PowerShell'
.\Win11-Optimizer.ps1 -Upgrade List
.\Win11-Optimizer.ps1 -Upgrade VideoLAN.VLC
.\Win11-Optimizer.ps1 -Upgrade All
.\Win11-Optimizer.ps1 -Updates Scan
.\Win11-Optimizer.ps1 -Office Home2024 -Language en-us -DownloadOnly
```

**Adding `-Apply` authorizes changes.** Tuning, device profiles, service changes and preference or service undo can proceed immediately. App removal, software installation, upgrades and Office downloads require further confirmation. Bulk upgrades require typing `UPGRADE ALL`. Use `-Updates Download -Apply` or `-Updates Install -Apply` in an administrator window to review Windows updates.

## Recovery and limits

Use `-PowerPlan Undo -Apply` to review restoring a power plan. Switching and undo require typing `POWER`.

Preview saved preferences with `-Undo` or service start modes with `-UndoServices`. Add `-Apply` to restore them in the appropriate session. ClearStart 11 saves original values under `Software\Win11Optimizer\V1` in the current-user or local-machine registry hive. It checks for conflicts before restoring them.

Undo does not recover app data, reinstall removed apps, reverse upgrades or roll back changes made directly in Windows settings. Keep a separate backup. Performance gains depend on hardware and workload. Compare the same task before and after each change.

## Development and references

Review the [test runner](tests/Run-Tests.ps1) before running it in Windows PowerShell.

```powershell
.\tests\Run-Tests.ps1
```

Reproduce the portable unsigned release on Windows with PowerShell 7 from a clean checkout of the matching tag. Run `pwsh -NoProfile -File .\build\New-PortableZip.ps1 -Destination .\dist` and compare the resulting checksum with the release.

Microsoft documents [PC performance tuning](https://support.microsoft.com/en-us/windows/experience/performance-optimization/tips-to-improve-pc-performance-in-windows), [WinGet upgrades](https://learn.microsoft.com/en-us/windows/package-manager/winget/upgrade), the [Windows Update Agent](https://learn.microsoft.com/en-us/windows/win32/wua_sdk/portal-client) and [offline Office installation](https://support.microsoft.com/en-us/office/lifecycle/officeinstall/use-the-office-offline-installer).

Project inspiration includes [TBOK Win11Optimizer](https://github.com/TheBeardofKnowledge/TBOK-Win11Optimizer), [ET-Optimizer](https://github.com/semazurek/ET-Optimizer), [Win11Debloat](https://github.com/Raphire/Win11Debloat), [WinUtil](https://github.com/ChrisTitusTech/winutil), [Perfect Windows 11](https://github.com/vacpp/windows11), [Winhance](https://github.com/memstechtips/Winhance), [Sophia Script](https://github.com/farag2/Sophia-Script-for-Windows) and [FluentTweaker](https://github.com/builtbybel/FluentTweaker).

## License

ClearStart 11 is [MIT licensed](LICENSE) and provided **without warranty**. Microsoft Office and other commercial or third-party applications remain subject to their own licenses. This project is independent of Microsoft.
