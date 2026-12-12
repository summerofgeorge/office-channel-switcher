# Office Channel Switcher

**[Download Office Channel Switcher.exe](https://github.com/summerofgeorge/office-channel-switcher/raw/refs/heads/main/Office%20Channel%20Switcher.exe)** and double-click it on your Windows PC. The executable is also in the file list above.

For the same app, instructions, and source together, [download the repository ZIP](https://github.com/summerofgeorge/office-channel-switcher/archive/refs/heads/main.zip) and extract it first.

![Office Channel Switcher showing an installed Beta build and the Switch to Current button](office-channel-switcher.png)

Double-click **Office Channel Switcher.exe** to see which channel Office reports, its build number, and the channel it will use for updates. **Setup details** shows the Office edition, update feed, local preference, and Cloud Update settings. Opening the window only reads settings. If an older copy is open, close it before launching the new one.

**Version 1.1** fixes the greyed-out buttons on compatible PCs with Microsoft Cloud Update. When Beta is installed, **Switch to Current** is available. On Current, **Switch to Beta** is available. The installed channel says **In use**. Only switch if you administer Office updates for this PC.

## Switch channels

1. Save any open Office work. Choose **Switch to Current** for the regular release or **Switch to Beta** for early features. A change applies to every Office app and user on the PC. Microsoft considers Beta an unsupported testing channel.
2. Review the confirmation and approve the change in Windows. For a local preference, Windows asks about Microsoft's **Registry Console Tool**. For an experimental Cloud Update request, it asks about **Office Channel Switcher**. The app verifies the settings before launching Microsoft's installed Office updater. Returning to Current can remove Beta-only features and require a larger download.
3. When the update finishes, reopen Excel and look under **File > Account**, beneath **About Excel**, for the channel and build. The switcher refreshes its own status while open. Wait for Office to finish before switching back.

If the target changes but the installed build stays the same, select **Check for updates**. You can also use **File > Account > Update Options > Update Now** in Excel. Office may ask you to close apps to finish installing.

## Which PCs can use it?

This version is for a Windows PC where you personally control updates for an existing Microsoft 365 Apps for business or enterprise Click-to-Run installation. It recognizes Current Channel and Beta Channel, including business installations with OneNote Free. Local administrator approval is required to change the channel. Office needs access to Microsoft's update service.

The app keeps the switch buttons disabled for unrecognized editions, other channels, conflicting settings, disabled updates, Active Directory domain membership, Windows device management enrollment, and detected channel Group Policy. Use your organization's process if IT owns Office updates. Mac, Microsoft 365 Personal/Family, perpetual Office, and LTSC are outside this build's scope.

## Why are the buttons disabled?

**In use** marks the installed channel. If both channel buttons are disabled, read the message above **Check for updates** or open **Setup details**. During a pending switch, both channel buttons stay disabled until Office finishes.

### When Cloud Update is active

[Cloud Update](https://learn.microsoft.com/en-us/microsoft-365-apps/admin-center/cloud-update) takes priority over local channel choices, even on a personal PC signed in with a work account. Version 1.1 allows an **experimental, PC-only request** when the active Cloud Update channel and Microsoft CDN feed agree on Current or Beta, automatic updates are enabled, and no conflicting controls are detected. **Check for updates** runs the Office updater without changing the target.

The request leaves the cloud assignment in place. **The next sync may restore the assigned channel.** Microsoft documents [which settings take priority](https://learn.microsoft.com/en-us/microsoft-365-apps/updates/change-update-channels#policy-precedence). Editing the two local Cloud Update values is an experimental method and does not create a Microsoft-supported exclusion. An unfamiliar feed, an incomplete profile, or a second channel policy keeps the controls locked.

### Excluding a device from Cloud Update

To return just one PC to local control, ask your Microsoft 365 administrator to check its **Cloud Update Status** in **Inventory**. If you administer Microsoft 365 yourself, follow these steps.

1. In the Microsoft Entra admin center, open **Entra ID > Devices > All devices** and check the PC's **Join type**. [Cloud Update device exclusions](https://learn.microsoft.com/en-us/microsoft-365-apps/admin-center/cloud-update-requirements#microsoft-entra-groups-requirements) require **Microsoft Entra joined** or **Microsoft Entra hybrid joined**. **Microsoft Entra registered** alone doesn't qualify. [Windows Home doesn't support Entra join](https://learn.microsoft.com/en-us/entra/identity/devices/device-join-out-of-box). If the PC doesn't qualify, stop here. Excluding a user can affect their other PCs.
2. In the [Microsoft 365 Apps admin center](https://config.office.com/), open **Cloud Update > Settings > Exclude groups**. [Add an exclusion](https://learn.microsoft.com/en-us/microsoft-365-apps/admin-center/cloud-update-exclusions) for a group containing only that PC and save. Keep existing exclusions in place.
3. Allow up to 24 hours for **Inventory** to show **Excluded**. Reopen the switcher and check its message. The switcher treats an explicit `IgnoreGPO` value of zero as inactive even if old cloud values remain. If a warning persists, check the other settings with your administrator.

## Testing

On December 12, 2026, a Windows laptop running 64-bit Microsoft 365 Apps for business completed a round trip between Current build 20625.20206 and Beta build 20808.20006. The first leg used a separate updater launch. The original switcher launched the updater on the return leg.

On a laptop running Windows Home with Cloud Update, a manual two-value request followed by Microsoft's updater installed Beta build 20808.20006. Excel confirmed Beta and automatic updates stayed on. We then tested the 1.1 executable on that laptop through the **Switch to Current** confirmation and canceled it to keep Beta installed. The elevated two-value write from the app has not been tested on a live installation.

Run **tests\Run.cmd** on Windows to test both directions against a temporary registry key. The tests also check button states, failed writes, conflicting policies, pending switches, and inactive cloud settings. They never change Office settings or launch the updater.

## How the switch works

For a local preference, the app writes the machine-wide `updatebranch` string under `HKLM\SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate` using Windows' own `reg.exe`. Its value is either `Current` or `BetaChannel`. Confirming a switch replaces any existing local pin. The choice persists after closing or deleting the app.

For a compatible active cloud profile, a second, elevated instance of the app rechecks the PC and changes only `updatebranch` and `updatepath` under `HKLM\SOFTWARE\Policies\Microsoft\Cloud\Office\16.0\Common\OfficeUpdate`. It accepts only the two built-in channel names and matching Microsoft CDN addresses. It leaves automatic updates, deadlines, and the tenant configuration unchanged.

The main window runs as the signed-in user. It starts the installed `OfficeC2RClient.exe` with the normal user's permissions and asks Office to show its update window and preserve open apps. While a switch is pending, the requested target can differ from the channel Office reports.

Microsoft documents the setting, update process and channel verification. [Switch a few Windows PCs using the registry](https://learn.microsoft.com/en-us/microsoft-365-apps/insider/deploy/registry) · [What happens when Office changes channels](https://learn.microsoft.com/en-us/microsoft-365-apps/updates/change-update-channels)

Office also has a built-in chooser under **File > Account > Update Channel** on PCs where an administrator has enabled it. [Microsoft's instructions for enabling the built-in chooser](https://learn.microsoft.com/en-us/microsoft-365-apps/insider/deploy/user-choice)

## Rebuild or adapt it

The ZIP includes the C# source. On Windows with .NET Framework 4.8, run **source\Build.cmd** to rebuild the executable in the parent folder. This is a locally built, unsigned application.

### Reusable build prompt

> I forget where to switch between Beta and Current Channel in Excel. Build a small portable Windows tool for my personally administered Microsoft 365 Apps laptop. First identify my Office edition, installed build, channel, and update policies without changing anything. Use Microsoft's documented channel setting. Show the installed channel and the requested channel separately, ask before changing anything, and let Microsoft's updater handle downloads and open apps. Include the source so I can see exactly what needs administrator approval.

### Reusable test prompt

> Test the two directions, an update still in progress, canceled approval, a managed PC, and a PC without a compatible Office installation. Ask before changing a real device. For an approved live test, record the starting channel and build, verify the destination in Excel after updating, and return the PC to its starting channel. Tell me which results were observed on hardware and which were simulated.
