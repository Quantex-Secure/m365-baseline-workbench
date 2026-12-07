using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace M365Baseline.Core;

/// <summary>A built-in Entra directory role. The template ID is the same in every tenant.</summary>
public sealed record DirectoryRole(string Name, string TemplateId);

public static class DirectoryRoles
{
    public static readonly DirectoryRole GlobalAdministrator = new("Global Administrator", "62e90394-69f5-4237-9190-012177145e10");
    public static readonly DirectoryRole GlobalReader = new("Global Reader", "f2ef992c-3afb-46b9-b7cf-a126ee74c451");
    public static readonly DirectoryRole SecurityAdministrator = new("Security Administrator", "194ae4cb-b126-40b2-bd5b-6091b380977d");
    public static readonly DirectoryRole SecurityReader = new("Security Reader", "5d6b6bb7-de71-4623-b4af-96380a352509");
    public static readonly DirectoryRole SecurityOperator = new("Security Operator", "5f2222b1-57c3-48ba-8ad5-d4759f1fde6f");
    public static readonly DirectoryRole ConditionalAccessAdministrator = new("Conditional Access Administrator", "b1be1c3e-b65d-4f19-8427-f6fa0d97feb9");
    public static readonly DirectoryRole AuthenticationPolicyAdministrator = new("Authentication Policy Administrator", "0526716b-113d-4c15-b2c8-68e3c22b9f80");
    public static readonly DirectoryRole ApplicationAdministrator = new("Application Administrator", "9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3");
    public static readonly DirectoryRole CloudApplicationAdministrator = new("Cloud Application Administrator", "158c047a-c907-4556-b7ef-446551a6b5f7");
    public static readonly DirectoryRole PrivilegedRoleAdministrator = new("Privileged Role Administrator", "e8611ab8-c189-46e8-94e1-60213ab1f814");
    public static readonly DirectoryRole IdentityGovernanceAdministrator = new("Identity Governance Administrator", "45d8d3c5-c802-45c6-b32a-1d70b5e1e86e");
    public static readonly DirectoryRole UserAdministrator = new("User Administrator", "fe930be7-5e62-47db-91af-98c3a49a38b1");
    public static readonly DirectoryRole ReportsReader = new("Reports Reader", "4a5d8f65-41da-4de4-8968-e035b65339cf");
    public static readonly DirectoryRole ComplianceAdministrator = new("Compliance Administrator", "17315797-102d-40b4-93e0-432062caca18");
    public static readonly DirectoryRole IntuneAdministrator = new("Intune Administrator", "3a2c62db-5318-420d-8d74-23affee5d9d5");
    public static readonly DirectoryRole ExchangeAdministrator = new("Exchange Administrator", "29232cdf-9323-42fd-ade2-1d097af3e4de");
    public static readonly DirectoryRole SharePointAdministrator = new("SharePoint Administrator", "f28a1f50-f6e7-4571-818b-6a12f2af6b6c");
    public static readonly DirectoryRole TeamsAdministrator = new("Teams Administrator", "69091246-20e8-4a56-aa4d-066075b2a7a8");
    public static readonly DirectoryRole TeamsCommunicationsAdministrator = new("Teams Communications Administrator", "baf37b3a-610e-45da-9e62-d9d1e5e8914b");
    public static readonly DirectoryRole ServiceSupportAdministrator = new("Service Support Administrator", "f023fd81-a637-4b56-95fd-791ac0226033");
    public static readonly DirectoryRole MessageCenterReader = new("Message Center Reader", "790c1fb9-7f7d-4f88-86a1-ef1f95c05c1b");

    /// <summary>These two can read every part, so they are never listed per part.</summary>
    public static readonly IReadOnlyList<DirectoryRole> ReadEverything = [GlobalAdministrator, GlobalReader];

    private static readonly DirectoryRole[] AnySignedInUser = [];
    private static readonly DirectoryRole[] Security = [SecurityReader, SecurityAdministrator];
    private static readonly DirectoryRole[] SecurityOperations = [SecurityReader, SecurityAdministrator, SecurityOperator];
    private static readonly DirectoryRole[] Intune = [IntuneAdministrator];

    /// <summary>
    /// The directory roles that can read each part, besides Global Administrator and Global Reader. An empty
    /// list means any signed-in member can read it. Workload-specific roles (Intune RBAC, Exchange role groups)
    /// are not visible here, which is why the tick list lets a user reveal hidden parts.
    /// </summary>
    public static readonly IReadOnlyDictionary<string, DirectoryRole[]> Readers = new Dictionary<string, DirectoryRole[]>
    {
        ["entra-conditional-access"] = [.. Security, ConditionalAccessAdministrator],
        ["entra-tenant-policies"] = [.. Security, ConditionalAccessAdministrator, AuthenticationPolicyAdministrator],
        ["entra-app-policies"] = [.. Security, ApplicationAdministrator, CloudApplicationAdministrator],
        ["entra-roles"] = AnySignedInUser,
        ["entra-pim"] = [.. Security, PrivilegedRoleAdministrator],
        ["entra-applications"] = AnySignedInUser,
        ["entra-groups"] = AnySignedInUser,
        ["entra-admin-units"] = AnySignedInUser,
        ["entra-governance"] = [.. Security, IdentityGovernanceAdministrator, UserAdministrator],
        ["entra-organization"] = AnySignedInUser,
        ["entra-mfa-registration"] = [.. Security, ReportsReader, AuthenticationPolicyAdministrator],
        ["entra-identity-protection"] = SecurityOperations,
        ["entra-logs"] = [.. SecurityOperations, ReportsReader],
        ["intune-policies"] = Intune,
        ["intune-settings-catalog"] = Intune,
        ["intune-admin-templates"] = Intune,
        ["intune-apps"] = Intune,
        ["intune-enrollment"] = Intune,
        ["intune-scripts"] = Intune,
        ["intune-rbac"] = Intune,
        ["security-score"] = SecurityOperations,
        ["security-labels"] = AnySignedInUser,
        ["security-alerts"] = SecurityOperations,
        ["sharepoint-settings"] = [SharePointAdministrator],
        ["sharepoint-sites"] = AnySignedInUser,
        ["service-health"] = [.. Security, ServiceSupportAdministrator, MessageCenterReader, ReportsReader, ExchangeAdministrator, SharePointAdministrator, TeamsAdministrator, IntuneAdministrator],
        ["exchange-defender"] = [.. Security, ExchangeAdministrator, ComplianceAdministrator],
        ["teams-apps"] = [TeamsAdministrator],
        ["teams"] = [TeamsAdministrator, TeamsCommunicationsAdministrator]
    };
}

public static class TokenScopes
{
    /// <summary>
    /// Reads the delegated permissions ("scp") carried by a Microsoft Graph access token. The token is only
    /// inspected, never validated or trusted for a decision that matters: Graph still enforces every request.
    /// Returns null when the token cannot be read, which leaves the permissions unknown.
    /// </summary>
    public static IReadOnlySet<string>? Read(string accessToken)
    {
        var parts = accessToken.Split('.');
        if (parts.Length != 3) return null;
        try
        {
            var payload = parts[1].Replace('-', '+').Replace('_', '/');
            payload = payload.PadRight(payload.Length + (4 - payload.Length % 4) % 4, '=');
            var claims = JsonNode.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(payload)));
            return claims?["scp"] is JsonValue scp && scp.TryGetValue<string>(out var text)
                ? text.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.OrdinalIgnoreCase)
                : null;
        }
        catch (Exception ex) when (ex is FormatException or JsonException) { return null; }
    }

    // Sign-in scopes that carry no Graph permission of their own.
    private static readonly string[] SignInOnly = ["openid", "profile", "email", "offline_access"];

    /// <summary>
    /// The scopes that are not read-only. Only the sign-in scopes and permissions named Resource.Read,
    /// Resource.Read.Qualifier, Resource.ReadBasic or Resource.ReadBasic.Qualifier count as read-only; anything else
    /// (ReadWrite, Write, Manage, FullControl, Send, Create, AccessAsUser and names not seen before) is treated as able to write.
    /// </summary>
    public static IReadOnlyList<string> Writable(IEnumerable<string> scopes) =>
        scopes.Where(scope => !SignInOnly.Contains(scope, StringComparer.OrdinalIgnoreCase) && !ReadOnly.IsMatch(scope)).Order(StringComparer.Ordinal).ToArray();

    private static readonly System.Text.RegularExpressions.Regex ReadOnly =
        new(@"\A(?!.*[Ww]rite)[A-Za-z0-9-]+\.(Read|ReadBasic)(\.[A-Za-z]+)?\z", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
}
