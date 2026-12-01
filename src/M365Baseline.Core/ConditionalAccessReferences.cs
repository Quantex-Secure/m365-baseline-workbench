using System.Text.Json.Nodes;

namespace M365Baseline.Core;

public enum ReferenceKind { User, Group, Application, ServicePrincipal }

/// <summary>Finds the tenant-specific object IDs inside a conditional access policy.</summary>
public static class ConditionalAccessReferences
{
    public const string SectionId = "entra-conditional-access";
    public const string PolicyFolder = "policies";
    public const string LocationFolder = "named-locations";
    public const string StrengthFolder = "authentication-strengths";
    public const string ContextFolder = "authentication-contexts";
    public const string FileName = "references.json";

    /// <summary>Where each kind of reference lives: the object under "conditions", then its include and exclude lists.</summary>
    public static readonly IReadOnlyList<(ReferenceKind Kind, string Parent, string Include, string Exclude)> Places = [
        (ReferenceKind.User, "users", "includeUsers", "excludeUsers"),
        (ReferenceKind.Group, "users", "includeGroups", "excludeGroups"),
        (ReferenceKind.Application, "applications", "includeApplications", "excludeApplications"),
        (ReferenceKind.ServicePrincipal, "clientApplications", "includeServicePrincipals", "excludeServicePrincipals")
    ];

    /// <summary>Every GUID reference in a policy. Keywords such as All, None or Office365 are not references.</summary>
    public static IEnumerable<(ReferenceKind Kind, string Id)> In(JsonObject policy)
    {
        foreach (var (kind, parent, include, exclude) in Places)
            foreach (var list in new[] { include, exclude })
                foreach (var id in Ids(policy["conditions"]?[parent]?[list]))
                    yield return (kind, id);
    }

    /// <summary>The GUID values of a JSON string array, lower-cased.</summary>
    public static IEnumerable<string> Ids(JsonNode? list) =>
        (list as JsonArray)?.Select(n => n is JsonValue v && v.TryGetValue<string>(out var text) ? text : null)
            .Where(text => Guid.TryParse(text, out _)).Select(text => text!.ToLowerInvariant()) ?? [];
}
