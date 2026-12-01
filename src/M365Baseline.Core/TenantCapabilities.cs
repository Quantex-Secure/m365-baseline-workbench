using System.Text.Json.Nodes;

namespace M365Baseline.Core;

/// <summary>A license a part of the catalogue depends on. <see cref="None"/> means it works in any tenant.</summary>
public enum License { None, EntraP1, EntraP2, Governance, Intune, SharePoint, Exchange, Teams, Defender, InformationProtection }

/// <summary>
/// What this sign-in can read: the tenant's licenses, the signed-in person's directory roles, and the
/// permissions consented for the app. Each of the three is either known or unknown. An unknown one never
/// hides anything, so a failed lookup cannot take a part away.
/// </summary>
public sealed class TenantCapabilities
{
    public const string LicensePath = "/v1.0/subscribedSkus";
    /// <summary>The directory roles the signed-in person holds right now, including through groups.</summary>
    public const string RolesPath = "/v1.0/me/transitiveMemberOf/microsoft.graph.directoryRole";
    public const string RolesQuery = "$select=id,displayName,roleTemplateId";

    private readonly HashSet<License>? licenses;
    private readonly HashSet<string>? roleTemplateIds;
    private readonly IReadOnlyList<string> roleNames;
    private readonly IReadOnlySet<string>? scopes;

    private TenantCapabilities(HashSet<License>? licenses, HashSet<string>? roleTemplateIds, IReadOnlyList<string> roleNames, IReadOnlySet<string>? scopes, string note)
    {
        this.licenses = licenses; this.roleTemplateIds = roleTemplateIds; this.roleNames = roleNames; this.scopes = scopes; Note = note;
    }

    public bool Known => licenses is not null;
    public bool RolesKnown => roleTemplateIds is not null;
    public bool ScopesKnown => scopes is not null;
    /// <summary>Why something is unknown, or empty.</summary>
    public string Note { get; }
    public IReadOnlyCollection<License> Licenses => licenses ?? [];
    public IReadOnlyList<string> RoleNames => roleNames;

    public static TenantCapabilities Unknown(string note = "") => new(null, null, [], null, note);

    /// <summary>Builds the license state from the rows of GET /subscribedSkus.</summary>
    public static TenantCapabilities FromSubscribedSkus(IEnumerable<JsonObject> skus) => Unknown().WithLicenses(skus);

    public TenantCapabilities WithLicenses(IEnumerable<JsonObject> skus)
    {
        // A plan counts when its subscription is usable and the plan itself has not been switched off.
        var plans = skus.Where(sku => Text(sku["capabilityStatus"]) is "Enabled" or "Warning")
            .SelectMany(sku => (sku["servicePlans"] as JsonArray)?.OfType<JsonObject>() ?? [])
            .Where(plan => Text(plan["provisioningStatus"]) != "Disabled")
            .Select(plan => Text(plan["servicePlanName"]).ToUpperInvariant())
            .ToHashSet(StringComparer.Ordinal);
        var found = Enum.GetValues<License>().Where(license => license != License.None && plans.Any(plan => Grants(plan, license))).ToHashSet();
        if (found.Contains(License.EntraP2)) { found.Add(License.EntraP1); found.Add(License.Governance); }
        return new(found, roleTemplateIds, roleNames, scopes, Note);
    }

    /// <summary>Sets the signed-in person's roles from the rows of GET /me/transitiveMemberOf/microsoft.graph.directoryRole.</summary>
    public TenantCapabilities WithRoles(IEnumerable<JsonObject> directoryRoles)
    {
        var rows = directoryRoles.ToArray();
        var ids = rows.Select(r => Text(r["roleTemplateId"])).Where(id => id.Length > 0).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return new(licenses, ids, rows.Select(r => Text(r["displayName"])).Where(n => n.Length > 0).Order().ToArray(), scopes, Note);
    }

    /// <summary>Sets the permissions consented for the app. Null leaves them unknown.</summary>
    public TenantCapabilities WithScopes(IReadOnlySet<string>? granted) => new(licenses, roleTemplateIds, roleNames, granted, Note);

    public TenantCapabilities WithNote(string note) => new(licenses, roleTemplateIds, roleNames, scopes, string.Join(" ", new[] { Note, note }.Where(n => n.Length > 0)));

    // Service plan names as they appear in subscribedSkus. Prefix rules cover the regional, education and government variants.
    private static bool Grants(string plan, License license) => license switch
    {
        License.EntraP1 => plan == "AAD_PREMIUM",
        License.EntraP2 => plan == "AAD_PREMIUM_P2",
        License.Governance => plan.Contains("GOVERNANCE", StringComparison.Ordinal),
        License.Intune => plan.StartsWith("INTUNE_", StringComparison.Ordinal) && !plan.StartsWith("INTUNE_O365", StringComparison.Ordinal),
        License.SharePoint => plan.StartsWith("SHAREPOINT", StringComparison.Ordinal) && !plan.StartsWith("SHAREPOINTWAC", StringComparison.Ordinal),
        License.Exchange => plan.StartsWith("EXCHANGE_S_", StringComparison.Ordinal),
        License.Teams => plan.StartsWith("TEAMS", StringComparison.Ordinal),
        License.Defender => plan is "MTP" or "WINDEFATP" or "ATP_ENTERPRISE" or "THREAT_INTELLIGENCE" or "MDE_LITE" or "MDE_SMB" or "ADALLOM_S_STANDALONE" or "ATA",
        License.InformationProtection => plan.StartsWith("MIP_S_", StringComparison.Ordinal) || plan.StartsWith("RMS_S_", StringComparison.Ordinal),
        _ => false
    };

    public bool Has(License license) => licenses is null || license == License.None || licenses.Contains(license);

    /// <summary>True when the signed-in person holds a role that can read this part, or roles are unknown.</summary>
    public bool HasRoleFor(BackupSection section)
    {
        if (roleTemplateIds is null || !DirectoryRoles.Readers.TryGetValue(section.Id, out var readers) || readers.Length == 0) return true;
        return DirectoryRoles.ReadEverything.Concat(readers).Any(role => roleTemplateIds.Contains(role.TemplateId));
    }

    /// <summary>True when the app has consent for this permission (or its read-write form), or consent is unknown.</summary>
    public bool HasScope(string permission) =>
        scopes is null || scopes.Contains(permission) || scopes.Contains(permission.Replace(".Read", ".ReadWrite", StringComparison.Ordinal));

    /// <summary>Why a source cannot be read with this sign-in, or null when it can.</summary>
    public string? WhyNot(BackupSection section, GraphSource source)
    {
        var needed = source.Requires != License.None ? source.Requires : section.Requires;
        if (!Has(needed)) return $"the tenant has no {Name(needed)} license";
        if (!HasRoleFor(section)) return RoleReason(section);
        if (!HasScope(source.Permission)) return $"the app registration has no admin consent for {source.Permission}";
        return null;
    }

    /// <summary>Why a script-based part cannot be read with this sign-in, or null when it can.</summary>
    public string? WhyNot(BackupSection section) =>
        !Has(section.Requires) ? $"the tenant has no {Name(section.Requires)} license" : !HasRoleFor(section) ? RoleReason(section) : null;

    private static string RoleReason(BackupSection section) =>
        "your account holds none of the roles that can read it (" +
        string.Join(", ", DirectoryRoles.ReadEverything.Concat(DirectoryRoles.Readers[section.Id]).Select(r => r.Name)) + ")";

    public bool Allows(BackupSection section, GraphSource source) => WhyNot(section, source) is null;

    /// <summary>A part is offered when at least one thing in it can be read.</summary>
    public bool Allows(BackupSection section) => section.UsesScript ? WhyNot(section) is null : section.Sources.Any(source => Allows(section, source));

    public static string Name(License license) => license switch
    {
        License.EntraP1 => "Entra ID P1",
        License.EntraP2 => "Entra ID P2",
        License.Governance => "Entra ID Governance or P2",
        License.Intune => "Intune",
        License.SharePoint => "SharePoint Online",
        License.Exchange => "Exchange Online",
        License.Teams => "Teams",
        License.Defender => "Microsoft Defender",
        License.InformationProtection => "Information Protection",
        _ => ""
    };

    public string Summary => licenses is null ? "The tenant's licenses are unknown, so licensing hides nothing."
        : licenses.Count == 0 ? "Licenses found: none of Entra ID Premium, Intune, SharePoint, Exchange, Teams, Defender or Information Protection."
        : "Licenses found: " + string.Join(", ", licenses.Where(l => l != License.Governance || !licenses.Contains(License.EntraP2)).Order().Select(Name)) + ".";

    public string RoleSummary => roleTemplateIds is null ? "Your directory roles are unknown, so roles hide nothing."
        : roleNames.Count == 0 ? "Your account holds no active directory role. If you have an eligible role in Privileged Identity Management, activate it and sign in again."
        : "Your active directory roles: " + string.Join(", ", roleNames) + ".";

    public string ScopeSummary => scopes is null ? "The app's consented permissions are unknown, so permissions hide nothing."
        : $"{BackupCatalog.Permissions.Count(HasScope)} of the {BackupCatalog.Permissions.Count} permissions the app can use are consented.";

    private static string Text(JsonNode? node) => node is JsonValue value && value.TryGetValue<string>(out var text) ? text : "";
}
