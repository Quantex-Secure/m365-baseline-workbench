namespace M365Baseline.Core;

/// <summary>
/// One Graph path that is saved into its own folder.
/// <see cref="Children"/> are sub-collections read per item and embedded in it (one extra request each).
/// <see cref="Query"/> is an OData query some paths require. <see cref="Limit"/> caps logs and other open-ended lists.
/// </summary>
public sealed record GraphSource(string Folder, string Title, string Path, string Permission,
    string[]? Children = null, string? Query = null, int? Limit = null, License Requires = License.None);

/// <summary>
/// A part of Microsoft 365 that can be read or backed up on its own. A section reads Graph sources, or runs the
/// export script for a workload that Graph does not cover.
/// </summary>
public sealed record BackupSection(string Id, string Workload, string Title, string Description,
    IReadOnlyList<GraphSource> Sources, string? ScriptWorkload = null, string? RequiredModule = null, License Requires = License.None)
{
    public bool UsesScript => ScriptWorkload is not null;
}

public static class BackupCatalog
{
    public const string ExportScript = "Export-Workload.ps1";
    public const string SetupScript = "New-AppRegistration.ps1";
    private const int RecentItems = 1000;

    private const string Policy = "Policy.Read.All";
    private const string Directory = "Directory.Read.All";
    private const string Roles = "RoleManagement.Read.Directory";
    private const string IntuneConfig = "DeviceManagementConfiguration.Read.All";
    private const string IntuneApps = "DeviceManagementApps.Read.All";
    private const string IntuneService = "DeviceManagementServiceConfig.Read.All";
    private const string IntuneRbac = "DeviceManagementRBAC.Read.All";
    private const string IntuneScripts = "DeviceManagementScripts.Read.All";
    private const string Entitlement = "EntitlementManagement.Read.All";
    private const string AuditLog = "AuditLog.Read.All";

    private const string Ca = "/v1.0/identity/conditionalAccess/";
    private const string Policies = "/v1.0/policies/";
    private const string RoleManagement = "/v1.0/roleManagement/directory/";
    private const string Intune = "/v1.0/deviceManagement/";
    private const string IntuneBeta = "/beta/deviceManagement/";
    private const string Apps = "/v1.0/deviceAppManagement/";
    private const string Governance = "/v1.0/identityGovernance/";
    private const string DirectoryRoleScope = "$filter=scopeId eq '/' and scopeType eq 'DirectoryRole'";
    private static readonly string[] Assignments = ["assignments"];

    public static readonly IReadOnlyList<BackupSection> Sections = [
        // ---- Entra ID ----
        new("entra-conditional-access", "Entra ID", "Conditional access",
            "Policies, named locations, authentication strengths and authentication contexts.", [
                new("policies", "Conditional access policies", Ca + "policies", Policy),
                new("named-locations", "Named locations", Ca + "namedLocations", Policy),
                new("authentication-strengths", "Authentication strengths", Policies + "authenticationStrengthPolicies", Policy),
                new("authentication-contexts", "Authentication contexts", Ca + "authenticationContextClassReferences", "Policy.Read.ConditionalAccess")
            ]),
        new("entra-tenant-policies", "Entra ID", "Tenant-wide identity policies",
            "Authentication methods, authorization, security defaults, admin consent and cross-tenant access.", [
                new("authentication-methods", "Authentication methods policy", Policies + "authenticationMethodsPolicy", Policy),
                new("authorization", "Authorization policy", Policies + "authorizationPolicy", Policy),
                new("security-defaults", "Security defaults", Policies + "identitySecurityDefaultsEnforcementPolicy", Policy),
                new("admin-consent-requests", "Admin consent request policy", Policies + "adminConsentRequestPolicy", Policy),
                new("cross-tenant-default", "Cross-tenant access defaults", Policies + "crossTenantAccessPolicy/default", Policy),
                new("cross-tenant-partners", "Cross-tenant access partners", Policies + "crossTenantAccessPolicy/partners", Policy)
            ]),
        new("entra-app-policies", "Entra ID", "Token, claims and application policies",
            "Token lifetime, claims mapping, home realm discovery, permission grant, app management and feature rollout policies.", [
                new("token-lifetime", "Token lifetime policies", Policies + "tokenLifetimePolicies", Policy),
                new("token-issuance", "Token issuance policies", Policies + "tokenIssuancePolicies", Policy),
                new("claims-mapping", "Claims mapping policies", Policies + "claimsMappingPolicies", Policy),
                new("home-realm-discovery", "Home realm discovery policies", Policies + "homeRealmDiscoveryPolicies", Policy),
                new("activity-timeout", "Activity-based timeout policies", Policies + "activityBasedTimeoutPolicies", Policy),
                new("permission-grant", "Permission grant policies", Policies + "permissionGrantPolicies", "Policy.Read.PermissionGrant"),
                new("app-management", "App management policies", Policies + "appManagementPolicies", Policy),
                new("app-management-default", "Default app management policy", Policies + "defaultAppManagementPolicy", Policy),
                new("feature-rollout", "Feature rollout policies", Policies + "featureRolloutPolicies", Directory)
            ]),
        new("entra-roles", "Entra ID", "Directory roles",
            "Role definitions and who holds each role.", [
                new("role-definitions", "Role definitions", RoleManagement + "roleDefinitions", Roles),
                new("role-assignments", "Role assignments", RoleManagement + "roleAssignments", Roles)
            ]),
        new("entra-pim", "Entra ID", "Privileged Identity Management",
            "Eligible and time-bound role assignments, and the activation rules for each directory role. Needs Entra ID P2.", [
                new("eligibility-schedules", "Eligible role assignments", RoleManagement + "roleEligibilitySchedules", Roles),
                new("assignment-schedules", "Active role assignment schedules", RoleManagement + "roleAssignmentSchedules", Roles),
                new("role-settings", "Role settings and rules", Policies + "roleManagementPolicyAssignments", "RoleManagementPolicy.Read.Directory",
                    Query: DirectoryRoleScope + "&$expand=policy($expand=rules)")
            ], Requires: License.Governance),
        new("entra-applications", "Entra ID", "Applications and consent",
            "App registrations, enterprise applications and the delegated permissions granted to them. Can be large.", [
                new("applications", "App registrations", "/v1.0/applications", "Application.Read.All"),
                new("service-principals", "Enterprise applications", "/v1.0/servicePrincipals", "Application.Read.All"),
                new("consent-grants", "Delegated permission grants", "/v1.0/oauth2PermissionGrants", Directory)
            ]),
        new("entra-groups", "Entra ID", "Groups and group settings",
            "Groups with their membership rules, tenant group settings and expiry policy. Members are not listed. Can be large.", [
                new("groups", "Groups", "/v1.0/groups", "Group.Read.All"),
                new("group-settings", "Group settings", "/v1.0/groupSettings", Directory),
                new("lifecycle-policies", "Group expiry policies", "/v1.0/groupLifecyclePolicies", Directory)
            ]),
        new("entra-admin-units", "Entra ID", "Administrative units",
            "Scoped administration boundaries.", [
                new("administrative-units", "Administrative units", "/v1.0/directory/administrativeUnits", "AdministrativeUnit.Read.All")
            ]),
        new("entra-governance", "Entra ID", "Access reviews and entitlement management",
            "Access review definitions, access packages, catalogs, assignment policies and connected organizations.", [
                new("access-reviews", "Access review definitions", Governance + "accessReviews/definitions", "AccessReview.Read.All"),
                new("access-packages", "Access packages", Governance + "entitlementManagement/accessPackages", Entitlement),
                new("catalogs", "Catalogs", Governance + "entitlementManagement/catalogs", Entitlement),
                new("assignment-policies", "Assignment policies", Governance + "entitlementManagement/assignmentPolicies", Entitlement),
                new("connected-organizations", "Connected organizations", Governance + "entitlementManagement/connectedOrganizations", Entitlement)
            ], Requires: License.Governance),
        new("entra-organization", "Entra ID", "Organization, domains and licenses",
            "Tenant details, verified domains and subscribed license plans.", [
                new("organization", "Organization", "/v1.0/organization", "Organization.Read.All"),
                new("domains", "Domains", "/v1.0/domains", "Domain.Read.All"),
                new("licenses", "Subscribed licenses", "/v1.0/subscribedSkus", "Organization.Read.All")
            ]),
        new("entra-mfa-registration", "Entra ID", "MFA registration by user",
            "Which sign-in methods each user has registered. Contains user names.", [
                new("registration-details", "User registration details", "/v1.0/reports/authenticationMethods/userRegistrationDetails", AuditLog)
            ], Requires: License.EntraP1),
        new("entra-identity-protection", "Entra ID", "Identity Protection",
            $"Users currently flagged as risky and the most recent {RecentItems:N0} risk detections. Contains user names. Needs Entra ID P2.", [
                new("risky-users", "Risky users", "/v1.0/identityProtection/riskyUsers", "IdentityRiskyUser.Read.All", Limit: RecentItems),
                new("risk-detections", "Risk detections", "/v1.0/identityProtection/riskDetections", "IdentityRiskEvent.Read.All", Limit: RecentItems)
            ], Requires: License.EntraP2),
        new("entra-logs", "Entra ID", "Audit and sign-in logs (recent)",
            $"The most recent {RecentItems:N0} directory audit events and sign-ins. Activity data, not configuration. Contains user names and IP addresses.", [
                new("directory-audits", "Directory audit events", "/v1.0/auditLogs/directoryAudits", AuditLog, Limit: RecentItems),
                new("sign-ins", "Sign-ins", "/v1.0/auditLogs/signIns", AuditLog, Limit: RecentItems, Requires: License.EntraP1)
            ]),

        // ---- Intune ----
        new("intune-policies", "Intune", "Device configuration and compliance",
            "Device configuration profiles and compliance policies, with the groups they are assigned to.", [
                new("device-configurations", "Device configurations", Intune + "deviceConfigurations", IntuneConfig, Assignments),
                new("compliance-policies", "Compliance policies", Intune + "deviceCompliancePolicies", IntuneConfig, Assignments)
            ], Requires: License.Intune),
        new("intune-settings-catalog", "Intune", "Settings Catalog and endpoint security",
            "Settings Catalog, template and endpoint security policies with their settings and assignments (Graph beta).", [
                new("configuration-policies", "Settings Catalog policies", IntuneBeta + "configurationPolicies", IntuneConfig, ["settings", "assignments"]),
                new("security-baselines", "Endpoint security (legacy templates)", IntuneBeta + "intents", IntuneConfig, ["settings", "assignments"])
            ], Requires: License.Intune),
        new("intune-admin-templates", "Intune", "Administrative templates",
            "Group policy style configurations with their configured values (Graph beta).", [
                new("group-policy-configurations", "Administrative templates", IntuneBeta + "groupPolicyConfigurations", IntuneConfig, ["definitionValues", "assignments"])
            ], Requires: License.Intune),
        new("intune-apps", "Intune", "Apps, app protection and app configuration",
            "Deployed apps, app protection (MAM) policies and app configuration policies.", [
                new("apps", "Apps", Apps + "mobileApps", IntuneApps),
                new("app-protection", "App protection policies", Apps + "managedAppPolicies", IntuneApps),
                new("app-configuration-devices", "App configuration (managed devices)", Apps + "mobileAppConfigurations", IntuneApps),
                new("app-configuration-apps", "App configuration (managed apps)", Apps + "targetedManagedAppConfigurations", IntuneApps)
            ], Requires: License.Intune),
        new("intune-enrollment", "Intune", "Enrollment",
            "Enrollment restrictions and limits, and Windows Autopilot deployment profiles (beta).", [
                new("enrollment-configurations", "Enrollment configurations", Intune + "deviceEnrollmentConfigurations", IntuneService),
                new("autopilot-profiles", "Autopilot deployment profiles", IntuneBeta + "windowsAutopilotDeploymentProfiles", IntuneService)
            ], Requires: License.Intune),
        new("intune-scripts", "Intune", "Scripts and remediations",
            "PowerShell scripts, macOS shell scripts and remediation scripts (Graph beta). Script bodies are not included in the list response.", [
                new("powershell-scripts", "Windows PowerShell scripts", IntuneBeta + "deviceManagementScripts", IntuneScripts),
                new("shell-scripts", "macOS shell scripts", IntuneBeta + "deviceShellScripts", IntuneScripts),
                new("remediations", "Remediation scripts", IntuneBeta + "deviceHealthScripts", IntuneScripts)
            ], Requires: License.Intune),
        new("intune-rbac", "Intune", "Intune roles and scope tags",
            "Intune role definitions, role assignments and scope tags.", [
                new("role-definitions", "Intune role definitions", Intune + "roleDefinitions", IntuneRbac),
                new("role-assignments", "Intune role assignments", Intune + "roleAssignments", IntuneRbac),
                new("scope-tags", "Scope tags", IntuneBeta + "roleScopeTags", IntuneRbac)
            ], Requires: License.Intune),

        // ---- Security ----
        new("security-score", "Security", "Secure Score",
            "The latest tenant Secure Score and the state of each improvement action.", [
                new("secure-score", "Latest Secure Score", "/v1.0/security/secureScores", "SecurityEvents.Read.All", Query: "$top=1", Limit: 1),
                new("control-profiles", "Improvement actions", "/v1.0/security/secureScoreControlProfiles", "SecurityEvents.Read.All")
            ]),
        new("security-labels", "Security", "Sensitivity labels",
            "Sensitivity labels available to the signed-in user (Graph beta).", [
                new("sensitivity-labels", "Sensitivity labels", "/beta/security/informationProtection/sensitivityLabels", "InformationProtectionPolicy.Read")
            ], Requires: License.InformationProtection),
        new("security-alerts", "Security", "Defender alerts and incidents (recent)",
            $"The most recent {RecentItems:N0} alerts and incidents. Activity data, not configuration.", [
                new("alerts", "Alerts", "/v1.0/security/alerts_v2", "SecurityAlert.Read.All", Limit: RecentItems),
                new("incidents", "Incidents", "/v1.0/security/incidents", "SecurityIncident.Read.All", Limit: RecentItems)
            ], Requires: License.Defender),

        // ---- SharePoint ----
        new("sharepoint-settings", "SharePoint", "SharePoint and OneDrive tenant settings",
            "Tenant-level sharing and access settings.", [
                new("tenant-settings", "Tenant settings", "/v1.0/admin/sharepoint/settings", "SharePointTenantSettings.Read.All")
            ], Requires: License.SharePoint),
        new("sharepoint-sites", "SharePoint", "SharePoint sites",
            "The list of sites the signed-in account can find. Site contents are not read. Can be large.", [
                new("sites", "Sites", "/v1.0/sites", "Sites.Read.All", Query: "search=*")
            ], Requires: License.SharePoint),

        // ---- Service ----
        new("service-health", "Service", "Service health and message center",
            $"Current health of each service, and the most recent {RecentItems:N0} issues and message center posts.", [
                new("health-overviews", "Service health", "/v1.0/admin/serviceAnnouncement/healthOverviews", "ServiceHealth.Read.All"),
                new("issues", "Service issues", "/v1.0/admin/serviceAnnouncement/issues", "ServiceHealth.Read.All", Limit: RecentItems),
                new("messages", "Message center", "/v1.0/admin/serviceAnnouncement/messages", "ServiceMessage.Read.All", Limit: RecentItems)
            ]),

        // ---- Exchange and Teams ----
        new("exchange-defender", "Exchange and Defender", "Exchange Online and Defender for Office 365",
            "Transport rules, connectors, DKIM, anti-phishing, anti-spam, anti-malware, Safe Links and Safe Attachments. Signs in separately through the Exchange Online PowerShell module.",
            [], "Exchange", "ExchangeOnlineManagement", Requires: License.Exchange),
        new("teams-apps", "Teams", "Teams app settings and app catalog",
            "Tenant app settings and the apps published in the Teams catalog (Microsoft Graph).", [
                new("app-settings", "Teams app settings", "/v1.0/teamwork/teamsAppSettings", "TeamworkAppSettings.Read.All"),
                new("app-catalog", "Teams app catalog", "/v1.0/appCatalogs/teamsApps", "AppCatalog.Read.All")
            ], Requires: License.Teams),
        new("teams", "Teams", "Teams policies and tenant configuration",
            "Meeting, messaging, app, external access and guest settings. Signs in separately through the Microsoft Teams PowerShell module.",
            [], "Teams", "MicrosoftTeams", Requires: License.Teams)
    ];

    /// <summary>Every delegated Microsoft Graph permission the catalogue can use. The setup script requests exactly these.</summary>
    public static IReadOnlyList<string> Permissions { get; } =
        Sections.SelectMany(s => s.Sources).Select(s => s.Permission).Distinct(StringComparer.Ordinal).Order(StringComparer.Ordinal).ToArray();

    public static BackupSection Get(string id) =>
        Sections.SingleOrDefault(s => s.Id == id) ?? throw new InvalidDataException($"Unknown backup section: {id}.");
}
