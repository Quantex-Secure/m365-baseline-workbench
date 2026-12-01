#requires -Version 7.0
<#
.SYNOPSIS
Creates (or updates) the Entra app registration that M365 Baseline Workbench signs in with.

.DESCRIPTION
Creates a single-tenant public-client app registration with the redirect URI http://localhost and the
read-only delegated Microsoft Graph permissions the workbench uses. No client secret or certificate is created.

If an app registration with the same display name already exists, its permissions and redirect URI are
updated instead of creating a second one, but only when that app looks like one this script made: it must
have no client secrets or certificates, no web or single-page redirect URIs, and no owner other than you.
Otherwise the script stops and changes nothing, because granting consent to an app someone else controls
would hand them these permissions.

With -GrantAdminConsent the script also grants tenant-wide admin consent for those delegated permissions.
Without it, grant consent afterwards in the Entra admin center (API permissions > Grant admin consent).

You sign in interactively. Creating the app needs a role such as Application Administrator or Cloud
Application Administrator. Granting consent to Microsoft Graph permissions needs Privileged Role
Administrator or Global Administrator.

.EXAMPLE
./New-AppRegistration.ps1 -TenantId 00000000-0000-0000-0000-000000000000 -WhatIf
Shows what would be created without changing anything.

.EXAMPLE
./New-AppRegistration.ps1 -TenantId 00000000-0000-0000-0000-000000000000 -GrantAdminConsent
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory)][guid]$TenantId,
    [ValidateLength(1, 120)][string]$DisplayName = 'M365 Baseline Workbench',
    [ValidateSet('Global', 'USGov', 'USGovDoD')][string]$Environment = 'Global',
    [switch]$GrantAdminConsent,
    # Creates the SEPARATE app registration used only by the Restore page. It can create conditional access
    # policies, named locations, authentication strengths and authentication contexts. Run it against the NEW
    # tenant you are restoring into, not the tenant you back up from.
    [switch]$ForConditionalAccessRestore,
    # Update an existing app of the same name even though someone other than you is an owner of it. The owners
    # are listed first. An owner can add a secret to the app at any time, so only use this for owners you trust.
    [switch]$TrustExistingOwners,
    # Delegated Microsoft Graph permissions to request. All are read-only. Kept in step with BackupCatalog.cs by a test.
    [string[]]$Permission = @(
        'AccessReview.Read.All'
        'AdministrativeUnit.Read.All'
        'AppCatalog.Read.All'
        'Application.Read.All'
        'AuditLog.Read.All'
        'DeviceManagementApps.Read.All'
        'DeviceManagementConfiguration.Read.All'
        'DeviceManagementRBAC.Read.All'
        'DeviceManagementScripts.Read.All'
        'DeviceManagementServiceConfig.Read.All'
        'Directory.Read.All'
        'Domain.Read.All'
        'EntitlementManagement.Read.All'
        'Group.Read.All'
        'IdentityRiskEvent.Read.All'
        'IdentityRiskyUser.Read.All'
        'InformationProtectionPolicy.Read'
        'Organization.Read.All'
        'Policy.Read.All'
        'Policy.Read.ConditionalAccess'
        'Policy.Read.PermissionGrant'
        'RoleManagement.Read.Directory'
        'RoleManagementPolicy.Read.Directory'
        'SecurityAlert.Read.All'
        'SecurityEvents.Read.All'
        'SecurityIncident.Read.All'
        'ServiceHealth.Read.All'
        'ServiceMessage.Read.All'
        'SharePointTenantSettings.Read.All'
        'Sites.Read.All'
        'TeamworkAppSettings.Read.All'
    )
)
$ErrorActionPreference = 'Stop'
$graphAppId = '00000003-0000-0000-c000-000000000000' # Microsoft Graph
$redirectUri = 'http://localhost'

$kind = 'read-only'
if ($ForConditionalAccessRestore) {
    if ($PSBoundParameters.ContainsKey('Permission')) { throw '-Permission cannot be combined with -ForConditionalAccessRestore; the restore app uses a fixed set.' }
    if (-not $PSBoundParameters.ContainsKey('DisplayName')) { $DisplayName = 'M365 Baseline Workbench - Restore' }
    # The smallest set that can recreate conditional access: read what exists, look up users, groups and apps to
    # match references, and create the four kinds of conditional access object. Nothing else can be written.
    $Permission = @(
        'Policy.Read.All'
        'Directory.Read.All'
        'Application.Read.All'
        'Policy.ReadWrite.ConditionalAccess'
        'AuthenticationContext.ReadWrite.All'
    )
    $kind = 'conditional access restore (WRITE)'
} else {
    # Only read-only permissions are accepted, so the everyday app can never be handed a write permission.
    $notReadOnly = @($Permission | Where-Object { $_ -notmatch '\.Read(\.[A-Za-z]+)?$' })
    if ($notReadOnly.Count -gt 0) { throw "Only read permissions are allowed. Remove: $($notReadOnly -join ', ')" }
    # -Permission can only narrow the built-in list. It cannot add other read permissions such as mail or files.
    $builtIn = @(($MyInvocation.MyCommand.ScriptBlock.Ast.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq 'Permission' }).DefaultValue.SafeGetValue())
    $notUsed = @($Permission | Where-Object { $_ -cnotin $builtIn })
    if ($notUsed.Count -gt 0) { throw "The workbench does not use these permissions, so they are not requested: $($notUsed -join ', ')" }
}

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    throw 'Install the Microsoft Graph sign-in module first: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}
# Loading the module is not a tenant change; keep -WhatIf from printing a line for each of its type updates.
$requestedWhatIf = $WhatIfPreference
$WhatIfPreference = $false
Import-Module Microsoft.Graph.Authentication
$WhatIfPreference = $requestedWhatIf

$scopes = @('Application.ReadWrite.All')
if ($GrantAdminConsent) { $scopes += 'DelegatedPermissionGrant.ReadWrite.All' }
Connect-MgGraph -TenantId $TenantId.ToString() -Environment $Environment -Scopes $scopes -ContextScope Process -NoWelcome
try {
    $context = Get-MgContext
    if ($context.TenantId -ne $TenantId.ToString()) { throw "Signed in to tenant $($context.TenantId), not the requested tenant $TenantId." }

    # Resolve permission names to the IDs Microsoft Graph publishes in this tenant.
    $graph = Invoke-MgGraphRequest -Method GET -Uri "/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,oauth2PermissionScopes" -OutputType PSObject
    $resolved = @(); $unknown = @()
    foreach ($name in ($Permission | Sort-Object -Unique)) {
        $scope = $graph.oauth2PermissionScopes | Where-Object { $_.value -ceq $name -and $_.isEnabled } | Select-Object -First 1
        if ($scope) { $resolved += [pscustomobject]@{ Name = $name; Id = $scope.id } } else { $unknown += $name }
    }
    if ($unknown.Count -gt 0) { Write-Warning "Not offered by Microsoft Graph in this tenant, skipped: $($unknown -join ', '). The parts of the workbench that need them will report 'not read'." }
    if ($resolved.Count -eq 0) { throw 'None of the requested permissions could be resolved.' }
    $access = @(@{ resourceAppId = $graphAppId; resourceAccess = @($resolved | ForEach-Object { @{ id = $_.Id; type = 'Scope' } }) })

    $escapedName = $DisplayName.Replace("'", "''")
    $existing = @((Invoke-MgGraphRequest -Method GET -Uri "/v1.0/applications?`$filter=displayName eq '$escapedName'&`$select=id,appId,displayName,signInAudience,publicClient,web,spa,passwordCredentials,keyCredentials,requiredResourceAccess" -OutputType PSObject).value)
    if ($existing.Count -gt 1) { throw "More than one app registration is named '$DisplayName'. Rename or remove the extras, or pass a different -DisplayName." }

    if ($existing.Count -eq 1) {
        $app = $existing[0]
        if ($app.signInAudience -ne 'AzureADMyOrg') { throw "The existing app '$DisplayName' is not single-tenant ($($app.signInAudience)). It was left unchanged." }
        # Anyone in a tenant can usually register an app with any name. Before adding permissions and consent to one
        # found by name, make sure nobody else can sign in as it or redirect its sign-ins.
        $leftAlone = "It was left unchanged. Remove what is listed, or pass a different -DisplayName to create a new app."
        $credentialCount = @($app.passwordCredentials).Count + @($app.keyCredentials).Count
        if ($credentialCount -gt 0) { throw "The existing app '$DisplayName' ($($app.appId)) has $credentialCount client secret(s) or certificate(s). The workbench never uses one. $leftAlone" }
        $otherRedirects = @(@($app.web.redirectUris) + @($app.spa.redirectUris) | Where-Object { $_ })
        if ($otherRedirects.Count -gt 0) { throw "The existing app '$DisplayName' ($($app.appId)) has web or single-page redirect URIs: $($otherRedirects -join ', '). $leftAlone" }
        $owners = @((Invoke-MgGraphRequest -Method GET -Uri "/v1.0/applications/$($app.id)/owners?`$select=id,displayName,userPrincipalName,appId" -OutputType PSObject).value)
        $otherOwners = @($owners | Where-Object { $_.userPrincipalName -ne $context.Account } | ForEach-Object { if ($_.userPrincipalName) { $_.userPrincipalName } elseif ($_.displayName) { $_.displayName } else { $_.id } })
        if ($otherOwners.Count -gt 0) {
            if (-not $TrustExistingOwners) { throw "The existing app '$DisplayName' ($($app.appId)) is owned by: $($otherOwners -join ', '). An owner can add a secret to it at any time. $leftAlone If you trust these owners, run again with -TrustExistingOwners." }
            Write-Warning "Updating an app that is also owned by: $($otherOwners -join ', ')"
        }
        # Keep anything already configured for other APIs; replace only the Microsoft Graph entry.
        $otherApis = @($app.requiredResourceAccess | Where-Object { $_.resourceAppId -ne $graphAppId })
        $redirects = @(@($app.publicClient.redirectUris) + $redirectUri | Where-Object { $_ } | Sort-Object -Unique)
        if ($PSCmdlet.ShouldProcess("existing app registration '$DisplayName' ($($app.appId)) in tenant $TenantId", "Set $($resolved.Count) $kind Microsoft Graph delegated permissions and the redirect URI $redirectUri")) {
            $body = @{ requiredResourceAccess = @($otherApis) + $access; publicClient = @{ redirectUris = $redirects } }
            Invoke-MgGraphRequest -Method PATCH -Uri "/v1.0/applications/$($app.id)" -Body ($body | ConvertTo-Json -Depth 8) -ContentType 'application/json' | Out-Null
            Write-Output "Updated app registration '$DisplayName'."
        }
    } else {
        $app = $null
        if ($PSCmdlet.ShouldProcess("tenant $TenantId", "Create app registration '$DisplayName' with $($resolved.Count) $kind Microsoft Graph delegated permissions: $(($resolved.Name | Sort-Object) -join ', ')")) {
            $body = @{ displayName = $DisplayName; signInAudience = 'AzureADMyOrg'; publicClient = @{ redirectUris = @($redirectUri) }; requiredResourceAccess = $access }
            $app = Invoke-MgGraphRequest -Method POST -Uri '/v1.0/applications' -Body ($body | ConvertTo-Json -Depth 8) -ContentType 'application/json' -OutputType PSObject
            Write-Output "Created app registration '$DisplayName'."
        }
    }

    if ($GrantAdminConsent -and $app) {
        $scopeText = ($resolved.Name | Sort-Object) -join ' '
        if ($PSCmdlet.ShouldProcess("every user in tenant $TenantId", "Grant admin consent for '$DisplayName' to: $scopeText")) {
            # Consent is recorded against the app's service principal (its enterprise application).
            $principal = @((Invoke-MgGraphRequest -Method GET -Uri "/v1.0/servicePrincipals?`$filter=appId eq '$($app.appId)'&`$select=id" -OutputType PSObject).value) | Select-Object -First 1
            if (-not $principal) {
                $principal = Invoke-MgGraphRequest -Method POST -Uri '/v1.0/servicePrincipals' -Body (@{ appId = $app.appId } | ConvertTo-Json) -ContentType 'application/json' -OutputType PSObject
            }
            $grant = @((Invoke-MgGraphRequest -Method GET -Uri "/v1.0/oauth2PermissionGrants?`$filter=clientId eq '$($principal.id)' and resourceId eq '$($graph.id)' and consentType eq 'AllPrincipals'" -OutputType PSObject).value) | Select-Object -First 1
            if ($grant) {
                Invoke-MgGraphRequest -Method PATCH -Uri "/v1.0/oauth2PermissionGrants/$($grant.id)" -Body (@{ scope = $scopeText } | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            } else {
                $body = @{ clientId = $principal.id; consentType = 'AllPrincipals'; resourceId = $graph.id; scope = $scopeText }
                Invoke-MgGraphRequest -Method POST -Uri '/v1.0/oauth2PermissionGrants' -Body ($body | ConvertTo-Json) -ContentType 'application/json' | Out-Null
            }
            Write-Output 'Admin consent granted.'
        }
    }

    if ($app) {
        Write-Output ''
        Write-Output ("Enter these on the " + $(if ($ForConditionalAccessRestore) { 'Restore' } else { 'Connection' }) + " page of M365 Baseline Workbench:")
        Write-Output "  Directory (tenant) ID:   $TenantId"
        Write-Output "  Application (client) ID: $($app.appId)"
        if (-not $GrantAdminConsent) {
            Write-Output ''
            Write-Output 'Admin consent has NOT been granted. In the Entra admin center open App registrations > this app > API permissions and choose "Grant admin consent", or run this script again with -GrantAdminConsent.'
        }
    }
} finally {
    Disconnect-MgGraph | Out-Null
}
