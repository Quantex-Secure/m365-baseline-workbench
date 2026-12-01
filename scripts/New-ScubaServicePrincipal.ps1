#requires -Version 5.1
<#
.SYNOPSIS
Creates the service principal that lets ScubaGear run with a certificate instead of sign-in prompts.

.DESCRIPTION
A thin wrapper around CISA ScubaGear's own New-ScubaGearServicePrincipal, so the permissions and roles are
exactly the ones ScubaGear documents and stay correct when ScubaGear is updated. That cmdlet creates:
  - an app registration,
  - a certificate in Cert:\CurrentUser\My (the private key stays on this computer, for this Windows account),
  - the application permissions and Entra directory roles ScubaGear needs for the chosen products,
  - the Power Platform registration when powerplatform is chosen.

THIS IS A PRIVILEGED IDENTITY. Depending on the products it holds Global Reader, Exchange.ManageAsApp and
SharePoint Sites.FullControl.All. Anyone who can use the certificate can read the tenant's configuration
without signing in. Create it only if unattended runs are worth that, and choose only the products you need.

Run it in Windows PowerShell 5.1 (ScubaGear does not support PowerShell 7). You sign in interactively.
Creating it needs Application Administrator or higher; Power Platform also needs Power Platform Administrator
or Global Administrator. Power BI cannot be set up by this script; ScubaGear documents a manual step for it.

.EXAMPLE
./New-ScubaServicePrincipal.ps1 -WhatIf
Shows what ScubaGear would create without changing anything.

.EXAMPLE
./New-ScubaServicePrincipal.ps1 -ProductNames aad, exo
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [ValidateSet('aad', 'exo', 'sharepoint', 'teams', 'securitysuite', 'powerplatform')]
    [string[]]$ProductNames = @('aad', 'exo', 'sharepoint', 'teams', 'securitysuite'),
    [ValidateSet('commercial', 'gcc', 'gcchigh', 'dod')][string]$M365Environment = 'commercial',
    [ValidateLength(1, 120)][string]$ServicePrincipalName = 'M365 Baseline - ScubaGear'
)
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -ne 5) { throw 'Run this in Windows PowerShell 5.1. ScubaGear does not support PowerShell 7.' }
if (-not (Get-Module -ListAvailable -Name ScubaGear)) { throw 'ScubaGear is not installed. Run: Install-Module -Name ScubaGear, then Install-ScubaDependencies' }
Import-Module ScubaGear
if (-not (Get-Command New-ScubaGearServicePrincipal -ErrorAction SilentlyContinue)) {
    throw 'This version of ScubaGear has no New-ScubaGearServicePrincipal. Update it with Update-ScubaGear, or follow the manual steps in ScubaGear docs/prerequisites/noninteractive.md.'
}

$arguments = @{ M365Environment = $M365Environment; ProductNames = $ProductNames; ServicePrincipalName = $ServicePrincipalName }
if ($WhatIfPreference) {
    New-ScubaGearServicePrincipal @arguments -WhatIf
    return
}
if (-not $PSCmdlet.ShouldProcess("the tenant you sign in to", "Create the privileged service principal '$ServicePrincipalName' for ScubaGear products: $($ProductNames -join ', ')")) { return }

$created = New-ScubaGearServicePrincipal @arguments
if (-not $created -or -not $created.AppID -or -not $created.CertThumbprint) { throw 'ScubaGear did not return an application ID and certificate thumbprint. Check its output above.' }

Write-Output ''
Write-Output 'On the Compare to SCuBA page of M365 Baseline Workbench choose "Use the ScubaGear certificate" and enter:'
Write-Output "  Application (client) ID:  $($created.AppID)"
Write-Output "  Certificate thumbprint:   $($created.CertThumbprint)"
Write-Output '  Organization:             the tenant''s initial domain, for example contoso.onmicrosoft.com (the app fills this in after you sign in)'
Write-Output ''
Write-Output "The certificate is in Cert:\CurrentUser\My for this Windows account only. Other people need their own certificate on the same app (New-ScubaGearAppCert -AppID $($created.AppID) -M365Environment $M365Environment)."
Write-Output 'It expires; ScubaGear''s default is 6 months. Check it with Get-ScubaGearAppCert and renew with New-ScubaGearAppCert.'
Write-Output "To check or correct its permissions later: Get-ScubaGearAppPermission -AppID $($created.AppID) -M365Environment $M365Environment -ProductNames $($ProductNames -join ', ')"
