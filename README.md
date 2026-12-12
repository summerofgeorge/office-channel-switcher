# Office Channel Switcher

**[Download Office Channel Switcher.exe](https://github.com/summerofgeorge/office-channel-switcher/raw/refs/heads/main/Office%20Channel%20Switcher.exe)** and double-click it on your Windows PC. The executable is also in the file list above.

For the app, instructions, and source together, [download the portable ZIP](https://github.com/summerofgeorge/office-channel-switcher/releases/latest/download/Office-Channel-Switcher-win.zip).

![Office Channel Switcher showing an installed Beta build and the Switch to Current button](office-channel-switcher.png)

Double-click **Office Channel Switcher.exe** to see which channel Office reports, its build number, and the channel it will use for updates. **Setup details** shows the Office edition, update feed, and local channel setting. You can copy the same executable to another Windows laptop and pin it to Start for easy access. Opening it only reads settings.

## Switch channels

1. Save any open Office work. Choose **Switch to Current** for the regular release or **Switch to Beta** for early features. A change applies to every Office app and user on the PC. Microsoft considers Beta an unsupported testing channel.
2. Confirm your choice. If Windows asks for administrator approval, the program requesting it is Microsoft's **Registry Console Tool**. The switcher reads back the new setting and launches Microsoft's installed Office updater. Allow time for the download. Returning to Current can remove Beta-only features and use a larger download.
3. When the update finishes, reopen Excel and look under **File > Account**, beneath **About Excel**, for the channel and build. The switcher refreshes its own status while open. Wait for Office to finish before switching back.

If the target changes but the installed build stays the same, select **Check for updates**. You can also use **File > Account > Update Options > Update Now** in Excel. Office may ask you to close apps to finish installing.

## Which PCs can use it?

This version is for a Windows PC where you personally control updates for an existing Microsoft 365 Apps for business or enterprise Click-to-Run installation. It recognizes Current Channel and Beta Channel, including business installations with OneNote Free. Local administrator approval is required to change the channel. Office needs access to Microsoft's update service.

The app keeps the switch buttons disabled for unrecognized editions, other channels, conflicting update settings, and detected management such as Cloud Update, Active Directory domain membership or Windows MDM enrollment. Some organizations deploy settings that look exactly like a local choice. Use your organization's process if IT owns Office updates. Mac, Microsoft 365 Personal/Family, perpetual Office, and LTSC are outside this build's scope.

## Live test

On December 12, 2026, one Windows laptop running 64-bit Microsoft 365 Apps for business completed a round trip. Excel's Account page showed Current Channel, version 2611, build 20625.20206, then Beta Channel, version 2701, build 20808.20006. Excel and Word ended on the original build. The first leg used a separate launch of Microsoft's updater after a scheduled-task attempt failed. The finished switcher launched the updater itself on the return leg. A second physical device still needs testing before making broader compatibility claims.

## How the switch works

The only setting the app writes is the machine-wide `updatebranch` string under `HKLM\SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate`. Its value is either `Current` or `BetaChannel`. If your PC already has a local channel pin, confirming a switch replaces that pin. The choice persists after closing or deleting the app. Select Current to keep receiving the regular release.

The main window runs as the signed-in user. For the write it opens Windows' own `reg.exe` with administrator approval. It starts the installed `OfficeC2RClient.exe` with the normal user's permissions and asks Office to show its update window and preserve open apps. Settings and builds come from the local PC. While a switch is pending, the requested target can differ from the channel Office reports.

Microsoft documents the setting, update process and channel verification. [Switch a few Windows PCs using the registry](https://learn.microsoft.com/en-us/microsoft-365-apps/insider/deploy/registry) · [What happens when Office changes channels](https://learn.microsoft.com/en-us/microsoft-365-apps/updates/change-update-channels)

Office also has a built-in chooser under **File > Account > Update Channel** on PCs where an administrator has enabled it. [Microsoft's instructions for enabling the built-in chooser](https://learn.microsoft.com/en-us/microsoft-365-apps/insider/deploy/user-choice)

## Rebuild or adapt it

The ZIP includes the C# source. On Windows with .NET Framework 4.8, run **source\Build.cmd** to rebuild the executable in the parent folder. This is a locally built, unsigned application.

### Reusable build prompt

> I forget where to switch between Beta and Current Channel in Excel. Build a small portable Windows tool for my personally administered Microsoft 365 Apps laptop. First identify my Office edition, installed build, channel, and update policies without changing anything. Use Microsoft's documented channel setting. Show the installed channel and the requested channel separately, ask before changing anything, and let Microsoft's updater handle downloads and open apps. Include the source so I can see exactly what needs administrator approval.

### Reusable test prompt

> Test the two directions, an update still in progress, canceled approval, a managed PC, and a PC without a compatible Office installation. Ask before changing a real device. For an approved live test, record the starting channel and build, verify the destination in Excel after updating, and return the PC to its starting channel. Tell me which results were observed on hardware and which were simulated.
