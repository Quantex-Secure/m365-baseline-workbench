# M365 Baseline Workbench

A Windows desktop tool for Microsoft 365 administrators. It does four things against a tenant, each for the whole tenant or only the parts you tick:

1. **Read tenant**: shows the tenant's configuration on screen without saving anything.
2. **Back up tenant**: saves the configuration to a folder of JSON files.
3. **Compare to SCuBA**: runs CISA's own [ScubaGear](https://github.com/cisagov/ScubaGear) and shows each baseline requirement as Pass, Fail, Warning or N/A.
4. **Restore to new tenant**: recreates the conditional access part of a backup in a *different* tenant. This is the only page that changes a tenant.

The app is not affiliated with or endorsed by Microsoft or CISA.

What changed in each version is in [CHANGELOG.md](CHANGELOG.md).

## Status of version 1.3.3

Read this before relying on the app.

| Area | Tested against a real tenant? |
| --- | --- |
| Sign-in, Read tenant (all Microsoft Graph parts) | Yes, once, on a tenant without premium licences |
| Back up tenant (Microsoft Graph parts) | Simulated only |
| Showing only what your licences, roles and consented permissions allow | Simulated only |
| Exchange and Defender part (PowerShell module) | Yes, once: sign-in and export worked on a tenant without Defender for Office 365 |
| Teams policies part (PowerShell module) | No |
| Compare to SCuBA, both sign-in methods | Simulated only |
| Restore to new tenant | Simulated only |
| Installer, including the permissions it sets on the install folder | Built, signed and its contents checked. Installed to Program Files on one Windows 11 PC and the permissions and file ownership confirmed; not yet installed on a clean PC or on a data drive |

Release installers, the app and the bundled scripts are code-signed. To check a download, open the MSI's **Properties → Digital Signatures**. A build made without signing (see [Building from source](#building-from-source)) triggers a Windows SmartScreen warning, and a PowerShell policy of `AllSigned` blocks its scripts.

Known limits: a throttled or very large tenant can leave a part marked "not read" (retries are short); a failed ScubaGear run that still wrote results is shown without a warning; and if the app is ended from Task Manager, ScubaGear's PowerShell window stays open until you close it.

## Requirements

- Windows 10 or 11, 64-bit. The installer includes .NET; nothing else is needed to start the app.
- An app registration in the tenant (created by a bundled script, see below).
- Only for the parts that use them:
  - **PowerShell 7**, installed in Program Files (the MSI or `winget install Microsoft.PowerShell`; the Microsoft Store version is not used), with `ExchangeOnlineManagement` (Exchange and Defender part) and `MicrosoftTeams` (Teams policies part), and to run the setup scripts.
  - **Windows PowerShell 5.1** with `ScubaGear` (Compare to SCuBA). ScubaGear does not support PowerShell 7.

## Install

Run `M365BaselineWorkbench-<version>-x64.msi` as an administrator. The wizard shows the licence agreement, then asks where to install. The default is `C:\Program Files\M365 Baseline Workbench`; choose another drive if your organisation does not allow applications on the operating system drive. It installs for all users and adds a Start menu entry. A newer installer replaces an older one and goes to the folder chosen the first time. To move an existing install, uninstall it first.

Whatever folder you choose, the installer sets its permissions so that only administrators can change it and other users can only read and run it. The app runs the PowerShell scripts in its `scripts` subfolder with your sign-in, so this matters most on a data drive, where new folders usually let every user write. Because those permissions replace the folder's own, the install folder must be the app's own folder and be named `M365 Baseline Workbench`, for example `D:\Apps\M365 Baseline Workbench`. A drive on its own or a shared folder such as `D:\Apps` is refused. A 1.3.2 install in a folder with another name must be uninstalled before installing this version. If the folder's permissions are loosened later, the app warns at start.

On a drive other than the system drive, the folder above the app's folder matters too. If ordinary users can create, rename or delete folders there, one of them could replace the app's folder with their own, so the installer checks before it writes anything and refuses:

- a folder that already exists and is not empty (other than the folder an earlier version of this app is installed in), is owned by an ordinary user, or is a junction or other link;
- a location where anyone other than administrators can create, rename or delete folders, or change permissions. New folders on a data drive usually allow this.

`C:\Program Files` always passes. A folder made in File Explorer on a data drive does not: it inherits the drive's permissions, which let every user create folders, and it may be owned by the person who made it. To prepare a parent folder on another drive, run these in an elevated PowerShell window, then install into `D:\Apps\M365 Baseline Workbench`:

```powershell
New-Item -ItemType Directory D:\Apps
```

```powershell
icacls D:\Apps /inheritance:r /grant:r "*S-1-5-18:(OI)(CI)F" "*S-1-5-32-544:(OI)(CI)F" "*S-1-5-32-545:(OI)(CI)RX"
```

```powershell
icacls D:\Apps /setowner "*S-1-5-32-544"
```

The same check applies when upgrading. An earlier version installed on a data drive, in a folder that ordinary users can change or under a parent folder they can change, is not upgraded in place: the installer says which folder is the problem and changes nothing. Uninstall the earlier version, prepare the parent folder as above, and install again. Saved connections, backups and logs are kept; they are not stored in the install folder.

Only SYSTEM, Administrators and TrustedInstaller count as administrators for this check. Permissions for any other group on that folder, including a domain administrators group, are treated as ordinary users and refused. The refusal message names the folder and the account or group concerned. After copying the files, the installer makes Administrators their owner.

Unattended install to a chosen folder:

```powershell
msiexec /i M365BaselineWorkbench-1.3.3-x64.msi INSTALLFOLDER="D:\Apps\M365 Baseline Workbench" /qn
```

The source code this installer was built from is in `M365BaselineWorkbench-<version>-source.zip`, for security review. To check the download, compare it with the `.sha256` file:

```powershell
Get-FileHash .\M365BaselineWorkbench-1.3.3-x64.msi -Algorithm SHA256
```

Uninstall from **Settings → Apps → Installed apps**. Uninstalling leaves each person's saved settings, logs and restore journals in place (see [Where things are kept](#where-things-are-kept)).

## One-time setup

### 1. App registration

The app signs in as you, through an app registration in your tenant. A bundled script creates it with 31 read-only delegated Microsoft Graph permissions. It needs PowerShell 7 and the `Microsoft.Graph.Authentication` module, and you sign in interactively. **The Connection page shows the exact command for your install, ready to copy.** In a default install it is:

```powershell
pwsh -File "C:\Program Files\M365 Baseline Workbench\scripts\New-AppRegistration.ps1" -TenantId <your-tenant-id> -WhatIf
```

`-WhatIf` previews without changing anything. Remove it to create the app (it asks for confirmation), and add `-GrantAdminConsent` to also grant tenant-wide consent. The script prints the tenant ID and client ID to enter on the Connection page.

- It creates no client secret and refuses any permission that is not one of the read permissions the app uses.
- It updates an existing app of the same name rather than creating a second one, but only if that app has no secrets or certificates, no web redirect URIs, and no owner other than you. Otherwise it stops and changes nothing, because consenting to an app someone else controls would hand them its permissions. `-TrustExistingOwners` allows other owners after listing them.
- `-Permission` requests a smaller set, `-DisplayName` changes the name, `-Environment` selects a US Government cloud.
- Creating the app needs a role such as Application Administrator. Granting consent needs Privileged Role Administrator or Global Administrator.

To do it by hand instead: create a single-tenant app registration, add the **Mobile and desktop applications** redirect URI `http://localhost`, add the delegated Microsoft Graph permissions listed on the Connection page, and grant admin consent.

A missing permission does not stop sign-in. The parts that need it are simply not offered.

### 2. PowerShell modules

Install for all users from an **elevated** window. This also avoids a failure seen where Windows Controlled Folder Access blocks PowerShell from writing to the Documents folder.

In **PowerShell 7**, for the Exchange and Teams parts:

```powershell
Install-Module ExchangeOnlineManagement -Scope AllUsers
```

```powershell
Install-Module MicrosoftTeams -Scope AllUsers
```

In **Windows PowerShell 5.1**, for Compare to SCuBA:

```powershell
Install-Module -Name ScubaGear -Scope AllUsers
```

```powershell
Install-ScubaDependencies -Scope AllUsers
```

The SCuBA page shows whether ScubaGear is installed and has a **Check again** button.

## Using it

### Connection

Enter the tenant ID and client ID, choose the cloud (Global, US Government, or US Government DoD), and choose **Save and sign in**. After sign-in the app reads three things and uses them to decide what to offer you:

- the tenant's **licences** (for example, no Entra ID P1 means no Identity Protection part),
- **your directory roles**,
- the **permissions consented** for the app registration.

Parts you cannot read are hidden on the other pages; each page has a **Show the parts that are not available to me** option that lists them with the reason. If any of the three cannot be determined, nothing is hidden on that account.

Several people can use the app on the same tenant with their own accounts; each sees their own portion.

### Read tenant

Tick the parts and choose **Read selected**. Browse the list, filter by part, and select a row to see its JSON. Nothing is written to disk. Anything that could not be read is listed with Microsoft's own reason and can be copied.

### Back up tenant

Tick the parts, choose **Back up selected…** and pick a folder. Each backup is a new folder `m365-backup-<tenant>-<time>` with one subfolder per part and a `manifest.json` that lists every file with its SHA-256 hash.

- If something could not be read, the part is marked `Incomplete` or `Failed`, the reason is shown, and the manifest has `"complete": false`.
- Parts skipped because of licensing are recorded as skipped, not as failures.
- A backup that collects nothing is not saved.
- The Exchange and Teams parts each open their own Microsoft sign-in in a console window.

**Treat backup folders as sensitive.** They are plain JSON and are not encrypted. Some parts hold user names, sign-in details and IP addresses (MFA registration, Identity Protection, logs); the tick list says which. Store them where only the right people can read them.

### Compare to SCuBA

Tick the products, choose **Compare to SCuBA…** and pick a folder for ScubaGear's reports. A run can take several minutes. The table shows each requirement, its result and what ScubaGear found. **Open CISA HTML report** opens ScubaGear's own report, and **Open existing results…** loads a `ScubaResults_*.json` from an earlier run. The comparison is done by ScubaGear itself, so results match CISA's report and stay current when you update ScubaGear.

Two ways to sign ScubaGear in:

- **Sign in as me.** ScubaGear prompts for each product on the first run. The app keeps that PowerShell session open, so later runs do not prompt again until you choose **Sign ScubaGear out** or close the app.
- **Certificate (no prompts).** ScubaGear signs in as its own service principal with a certificate. The page shows the command for a bundled script that creates the service principal and certificate with ScubaGear's own `New-ScubaGearServicePrincipal`. You then enter the application ID, certificate thumbprint and tenant domain.

### Restore to new tenant

Recreates a backup's conditional access (policies, named locations, custom authentication strengths and authentication contexts) in a different tenant.

1. Choose a backup folder that includes **Conditional access**.
2. Sign in to the target tenant with its **own** app registration (below).
3. **Build plan.** This only reads. It lists what would be created, skipped or blocked, and every user, group and app the policies refer to.
4. For each reference, choose a match in the new tenant or remove it from the policy.
5. Tick the acknowledgement and confirm.

Rules it never breaks:

- Every policy is created in **report-only** mode, whatever state it had in the source. After each create the app checks what Microsoft Graph reports and says so loudly if it is anything else.
- Every named location is created **not trusted**, even if it was trusted in the source. A location takes effect as soon as it exists, so the plan shows its IP ranges or countries and you mark it trusted yourself afterwards.
- Only known properties of a backed-up object are sent. Anything else in a backup file is ignored.
- Nothing that already exists in the target is changed. A same-named object is skipped, and a same-named location or strength is reused; the plan tells you to check it means the same thing.
- It will not restore a backup into the tenant it came from.
- A reference to a user, group or service principal is never chosen for you. Same-named objects in the new tenant are offered as suggestions, and a policy with an undecided reference stays blocked. Only an app with the identical application ID is kept automatically.
- Nothing is written until you have built the plan, ticked the acknowledgement and confirmed.

Things to know:

- **There is no undo.** What it creates is removed by hand in the Entra admin center. Every restore writes a journal that lists what was created.
- The manifest hashes catch a backup that was damaged or edited by accident. They do not prove who made it. Only restore a backup you took yourself or trust.
- Policies that require a terms of use agreement or a custom authentication factor are blocked, because those are not backed up.
- Backups taken with a version before 1.3.2 do not hold the names of referenced users, groups and apps. Take a new backup first.
- A brand-new tenant has security defaults on. Turn them off before you later enable any restored policy.

Create the restore app registration in the **new** tenant (the Restore page shows the exact command):

```powershell
pwsh -File "C:\Program Files\M365 Baseline Workbench\scripts\New-AppRegistration.ps1" -TenantId <new-tenant-id> -ForConditionalAccessRestore -WhatIf
```

That app has `Policy.ReadWrite.ConditionalAccess` and `AuthenticationContext.ReadWrite.All`, plus read permissions to look up users, groups and apps. The person signing in needs Conditional Access Administrator or Security Administrator, and the target needs Entra ID P1.

## What it can read and back up

29 parts. 27 are read through Microsoft Graph; two use PowerShell modules.

| Area | Parts |
| --- | --- |
| Entra ID | Conditional access · Tenant-wide identity policies · Token, claims and application policies · Directory roles · Privileged Identity Management · Applications and consent · Groups and group settings · Administrative units · Access reviews and entitlement management · Organization, domains and licenses · MFA registration by user · Identity Protection · Audit and sign-in logs (recent) |
| Intune | Device configuration and compliance · Settings Catalog and endpoint security · Administrative templates · Apps, app protection and app configuration · Enrollment · Scripts and remediations · Intune roles and scope tags |
| Security | Secure Score · Sensitivity labels · Defender alerts and incidents (recent) |
| SharePoint | Tenant settings · Sites |
| Service | Service health and message center |
| Teams | App settings and app catalog (Graph) · Policies and tenant configuration (`MicrosoftTeams` module) |
| Exchange and Defender | Exchange Online and Defender for Office 365 (`ExchangeOnlineManagement` module) |

Intune policies include the groups they are assigned to. Logs, alerts, risk detections and message center posts are capped at the most recent 1,000 items each. Several Intune parts use Microsoft Graph beta. Objects reference users, groups, roles and applications by ID, so a backup is meaningful for the tenant it came from.

## Where things are kept

Everything the app saves for itself is under the signed-in Windows user's `%LOCALAPPDATA%\M365Baseline`:

| Folder | Contents |
| --- | --- |
| `Connections` | Saved tenant and client IDs and the Connection page's sign-in token cache, protected with Windows DPAPI for that user. The Restore page's sign-in is never saved; it ends when the app closes |
| `Logs` | One text file per day: what was run, by which account, counts and every error in full. No tokens. It does hold tenant IDs, account names, folder paths, the names of objects a restore created and the output of the PowerShell scripts, so treat it as internal. Files older than 90 days are deleted |
| `RestoreJournals` | One file per restore, listing each object it tried to create and the result |

The sidebar has **Open today's log** and **Open log folder**. Backups and ScubaGear reports go only to the folders you pick.

## Security notes

- Reading uses GET requests only. Redirects are refused, and paging links are followed only on the configured Microsoft Graph host and path.
- The only code that changes a tenant is the restore, and it can only create conditional access policies, named locations and authentication strengths and define authentication contexts.
- The Graph sign-in, the Exchange sign-in, the Teams sign-in and ScubaGear's sign-ins are separate. Pick the same tenant in each. The SCuBA page warns when results are for a different tenant than the Connection page.
- Bundled scripts run with a process-scoped `RemoteSigned` execution policy from the install folder, which the installer limits to administrators. An organisation policy that blocks unsigned local scripts will block the Exchange, Teams and SCuBA features.
- PowerShell is started only by its full path under Windows or Program Files. PowerShell 7 installed anywhere else is not used.
- Each script writes one line to the log saying which copy of `ExchangeOnlineManagement`, `MicrosoftTeams` or `ScubaGear` it loaded, from which folder, and whether its signature is valid. `ExchangeOnlineManagement` and `MicrosoftTeams` are used only with a valid Microsoft signature. `ScubaGear` is not used if it was changed after it was signed, and a warning is shown if it is not signed. The check runs after the module is loaded, so it does not stop code in a replaced module from starting; install the modules for all users, as an administrator, so no user-writable copy can be picked up.
- The Connection page is for reading. It refuses an app registration that has been granted permission to change the tenant and does not save that sign-in; the Restore page is the only place such an app registration is used, and its sign-in is never saved.
- A restore is refused when the backup's tenant ID matches the target, and also when any policy, named location or custom authentication strength in the backup already exists in the target.
- Backups, logs and restore journals are plain files, not encrypted. Keep backups somewhere access-controlled. The hashes in a backup's manifest detect damage, not deliberate editing by someone who can write to the folder.
- The app registration can be narrowed. `New-AppRegistration.ps1 -Permission` takes a subset of the built-in read permissions; for conditional access alone, `Policy.Read.All`, `Policy.Read.ConditionalAccess` and `Directory.Read.All` are enough. Parts whose permission is missing show as not available.

## Accessibility

The app is built from standard Windows controls and is meant to be usable by keyboard and with a screen reader.

- **Keyboard:** every function can be reached with Tab, Shift+Tab, the arrow keys, Space and Enter. Tab order follows the layout: the sidebar first, then the page from top to bottom. While a read, backup, comparison or restore runs, focus moves to **Cancel**. After **Sign out**, focus moves to the sign-in button.
- **Screen readers:** fields, lists, grids and checkboxes have names, page and section titles are headings, and status messages, progress and errors are announced. An invalid entry names its field and moves focus to it.
- **Contrast and colour:** the app follows a Windows contrast theme when one is on. Results are never shown by colour alone; each has its word (Pass, Fail, Warning).
- **Text size:** the app follows **Settings → Accessibility → Text size** and Windows display scaling. The window can be made as small as 720 by 480 and scrolls when it is.
- **No time limits, sound or animation.**

Known limits:

- This version has been checked by automated tests of the interface, not yet by a person using Narrator, NVDA or JAWS, a contrast theme, or the keyboard alone.
- The font is fixed (Segoe UI); the Windows font setting is not followed.
- The installer is the standard Windows Installer wizard. To install without it, use the unattended command under [Install](#install).
- Microsoft's sign-in page, the PowerShell windows that Exchange, Teams and ScubaGear sign in through, and ScubaGear's HTML report are not part of this app.

The Section 508 conformance report (VPAT 2.5) and the security report for this version are in the [docs](docs) folder.

## Troubleshooting

| Symptom | What to do |
| --- | --- |
| A part is missing from the tick list | Tick **Show the parts that are not available to me** to see whether it is a licence, a role or a missing permission |
| "Not read. HTTP 403" with a reason from Graph | The reason names the missing role or permission. Grant it, then sign out and in again |
| ScubaGear is "not installed" but you installed it | It must be installed in Windows PowerShell 5.1, for all users. Choose **Check again** |
| ScubaGear fails on a Microsoft Graph module version | ScubaGear supports a limited range. Run `Reset-ScubaGearDependencies` in Windows PowerShell 5.1 |
| `Install-Module` fails writing to Documents | Controlled Folder Access is blocking it. Install with `-Scope AllUsers` from an elevated window |
| Anything else | Open today's log from the sidebar; it has the full error |

## Building from source

Requires the .NET 10 SDK on Windows.

```powershell
dotnet test M365Baseline.sln -c Release
```

```powershell
pwsh -File ./build/Build-Installer.ps1 -Manufacturer "Your company name"
```

The second command runs the tests, publishes a self-contained copy of the app and builds the MSI into `dist\`, with its SHA-256 hash. It also writes the source package (`…-source.zip`) for customers' security teams; that package leaves out build output and the signing account settings. The licence agreement shown by the installer is `installer\License.rtf`.

Release builds are signed with Azure Artifact Signing, using the account and certificate profile in `build\signing.json`. The bundled scripts, the app's own EXE and DLLs and the MSI are signed and timestamped:

```powershell
pwsh -File ./build/Build-Installer.ps1 -Manufacturer "Your company name" -ArtifactSigning
```

Sign in first with `az login` as an account that has the Artifact Signing Certificate Profile Signer role. It needs the Windows SDK's `signtool.exe` and the Artifact Signing Client Tools (`winget install -e --id Microsoft.Azure.ArtifactSigningClientTools`).

To sign with a certificate from the Windows certificate store instead, pass `-CertificateThumbprint <thumbprint>`. A certificate from an internal CA is only trusted on computers that trust that CA. The WiX Toolset is restored from NuGet; check its licence terms for your organisation. The version is set once, in `Directory.Build.props`. Close any running copy of the app first, or add `-SkipTests`.

The tests use fake Graph and fake PowerShell and contact nothing. Screenshots of each page are written to `artifacts/tests/screens`.

- `src/M365Baseline.Core`: Graph reader and writer, backup catalogue and runner, capabilities, PowerShell runner, ScubaGear runner, conditional access restore. No UI dependency.
- `src/M365Baseline.Desktop`: the WPF app and its five pages.
- `scripts`: `Export-Workload.ps1` (Exchange and Teams, `Get-` cmdlets only), `Invoke-Scuba.ps1`, `Scuba-Session.ps1`, `Get-ModuleVersion.ps1`, and the two setup scripts `New-AppRegistration.ps1` and `New-ScubaServicePrincipal.ps1`.
- `installer`: the WiX project for the MSI.
- `tests/M365Baseline.Tests`: xUnit tests.

To add a part to the backup, add a `BackupSection` to `BackupCatalog.cs`. A Graph-based part needs no other code.
