# Changelog

All notable changes to M365 Baseline Workbench, newest first.

## 1.3.2

### Added
- Windows installer (MSI). It shows the licence agreement and lets you choose the install folder, for organisations that do not allow applications on the operating system drive. Unattended installs can set `INSTALLFOLDER`. An upgrade goes to the folder chosen the first time.
- The installer, the app and every bundled PowerShell script are code-signed and timestamped.
- A source code package is published with each installer for security review.
- App icon, and the version number shown in the sidebar.
- The restore plan shows each named location's IP ranges or countries before anything is created.
- The Restore page warns when the chosen backup recorded conditional access as incomplete.

### Changed
- **Restore:** named locations are always created not trusted, even if they were trusted in the source. Mark them trusted yourself after checking the ranges.
- **Restore:** a same-named user, group or service principal in the new tenant is offered as a suggestion and is no longer selected for you. Only an app with the identical application ID is kept automatically.
- **Restore:** only known properties of a backed-up object are sent to the new tenant. Anything else in a backup file is ignored.
- **Restore:** after each policy is created, the app checks that Microsoft Graph reports it as report-only and says so prominently if not.
- **Restore:** an authentication context is checked again immediately before it is defined, so one that appeared after the plan was built is not overwritten.
- The restore app registration no longer requests `Policy.ReadWrite.AuthenticationMethod`. It is not needed.
- `New-AppRegistration.ps1` no longer updates an existing app of the same name if that app has client secrets or certificates, web redirect URIs, or an owner other than you. `-TrustExistingOwners` allows other owners after listing them.
- `New-AppRegistration.ps1 -Permission` can only narrow the built-in list of read permissions; it cannot add others.
- Reading and backing up run in the background, so the window stays responsive on large tenants.
- PowerShell is started by its full path rather than by name.
- Signed-in system proxy credentials are used for Microsoft Graph requests.
- Dates in file names, journals and logs no longer depend on the Windows regional calendar.

### Fixed
- A backup that was fully written is no longer discarded when Windows briefly refuses to rename its folder; the rename is retried, and if it still fails the finished folder is kept and its location shown.
- Exchange cmdlets the service does not offer to a tenant (for example Safe Links and Safe Attachments without Defender for Office 365) are reported as skipped instead of marking the backup incomplete.
- A restore that is canceled or times out part-way now reports what was and was not created instead of losing the list.
- A restore carries on, and still reports every outcome, if its journal file cannot be written.
- Searching the new tenant for a group or user whose name contains `&` or `#` no longer fails silently; a failed search is shown beside the reference.
- An unexpected error is logged and shown in a message instead of closing the app.
- Opening a report or backup folder that no longer exists shows a message instead of failing.
- Saved settings that cannot be read no longer stop the app from starting.

### Removed
- The China (21Vianet) cloud option.

## 1.3.0

### Added
- **Restore to new tenant:** recreates the conditional access part of a backup (policies, named locations, custom authentication strengths and authentication contexts) in a different tenant. Every policy is created in report-only mode, nothing that already exists is changed, a backup is never restored into the tenant it came from, and nothing is written until you have reviewed the plan and confirmed. Each restore writes a journal.
- `New-AppRegistration.ps1 -ForConditionalAccessRestore` creates the separate app registration the restore signs in with.
- Conditional access backups record the names of the users, groups and apps each policy refers to, so they can be matched in another tenant.
- Backups are verified against their manifest hashes before a restore.

### Changed
- New look: sidebar navigation, card layout, coloured status banners and result tiles on the SCuBA page.

### Fixed
- Truncated columns on the Read page and a squeezed results grid on the SCuBA page.
- The Connection page showed a successful sign-in as an error when licence details were unavailable.

## 1.2.1

### Added
- After sign-in the app reads the tenant's licences, your directory roles and the permissions consented for the app registration, and offers only the parts you can read. **Show the parts that are not available to me** lists the rest with the reason.
- Several people can use the app against the same tenant with their own accounts; each sees their own portion.
- **Compare to SCuBA:** two sign-in methods. *Sign in as me* keeps ScubaGear's session open so later runs do not prompt again. *Certificate* runs ScubaGear as its own service principal with no prompts.
- `New-ScubaServicePrincipal.ps1` creates the ScubaGear service principal and certificate.
- **Sign ScubaGear out** button.

### Fixed
- ScubaGear asked for credentials several times on every comparison.
- The Exchange and Teams sign-in windows failed to open ("A window handle must be configured").

## 1.1.0

### Added
- 29 parts to read and back up, up from the original set: added Privileged Identity Management, applications and consent, groups, administrative units, access reviews and entitlement management, MFA registration, Identity Protection, audit and sign-in logs, Intune Settings Catalog, administrative templates, enrollment, scripts and Intune roles, Secure Score, sensitivity labels, Defender alerts and incidents, SharePoint sites, and service health.
- `New-AppRegistration.ps1` creates the app registration and adds the read-only permissions, with `-WhatIf` and optional admin consent.
- Activity log: one file per day with every run and every error in full, with **Open today's log** and **Open log folder** in the sidebar.
- Features the tenant is not licensed for are skipped and recorded as skipped, rather than reported as errors.
- Issues on the Read page can be copied.

### Changed
- Logs, alerts, risk detections and message center posts are limited to the most recent 1,000 items each.

## 1.0.2

### Fixed
- A refused request now shows Microsoft Graph's own reason, instead of a generic permission message that could point at the wrong cause.
- Authentication strengths were read from the wrong path.
- Application management policies requested a permission that is not available as a delegated permission.
- Paging through results that Graph addresses in function form.
- Throttled requests are retried, honouring the wait time Graph asks for.

## 1.0.0

### Added
- **Connection:** sign in to a tenant with your own account through an app registration. Global and US Government clouds. Saved details and the sign-in cache are protected with Windows DPAPI.
- **Read tenant:** view tenant configuration on screen without saving anything, for the whole tenant or only the parts you tick.
- **Back up tenant:** save the same parts to a folder of JSON files with a manifest listing every file and its SHA-256 hash. A part that could not be read completely is marked as such.
- **Compare to SCuBA:** run CISA ScubaGear and show each baseline requirement as Pass, Fail, Warning or N/A, with a link to ScubaGear's own report.
- Parts covering Entra ID (conditional access, tenant-wide policies, directory roles, organization), Intune (configuration, compliance, apps), SharePoint and Teams settings, and Exchange Online and Defender for Office 365.
- Reading uses GET requests only, refuses redirects, and follows paging links only on the configured Microsoft Graph host.
