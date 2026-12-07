using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace M365Baseline.Core;

public enum RestoreAction { Create, AlreadyExists, BuiltIn, Blocked }

/// <summary>One object from the backup and what the restore would do with it in the target tenant.</summary>
public sealed record RestoreItem(string Kind, string SourceId, string Name, RestoreAction Action, string Note, JsonObject? Body)
{
    public string ActionText => Action switch
    {
        RestoreAction.Create => "Create",
        RestoreAction.AlreadyExists => "Skip: already exists",
        RestoreAction.BuiltIn => "Skip: built in",
        _ => "Blocked"
    };
}

/// <summary>
/// A user, group or app that policies refer to. <see cref="Decision"/> is a target object ID, or
/// <see cref="ConditionalAccessRestorer.Remove"/>, or <see cref="ConditionalAccessRestorer.Keep"/>, or empty when
/// a person still has to decide.
/// </summary>
public sealed record ReferenceChoice(ReferenceKind Kind, string SourceId, string SourceName, string UsedBy, bool InExclusion,
    string Decision, IReadOnlyList<KeyValuePair<string, string>> Candidates)
{
    public string Key => ConditionalAccessRestorer.DecisionKey(Kind, SourceId);
    public bool Decided => Decision.Length > 0;
}

public sealed record RestorePlan(string SourceTenantId, string TargetTenantId, IReadOnlyList<RestoreItem> Items, IReadOnlyList<ReferenceChoice> References)
{
    public int CreateCount => Items.Count(i => i.Action == RestoreAction.Create);
    public int BlockedCount => Items.Count(i => i.Action == RestoreAction.Blocked);
}

public sealed record RestoreOutcome(string Kind, string Name, bool Created, string NewId, string Message)
{
    public string Result => Created ? "Created" : "Not created";
}

/// <summary>
/// Recreates the conditional access part of a backup in a different tenant. Rules it never breaks:
/// every policy is created in report-only mode whatever state it had; nothing that already exists is changed;
/// a reference to a user, group or app is never guessed, so a policy with an undecided reference is blocked;
/// and a backup is never written back into the tenant it came from.
/// </summary>
public sealed class ConditionalAccessRestorer(GraphReader target, GraphWriter writer, string journalDirectory)
{
    public const string Remove = "remove";
    public const string Keep = "keep";
    public const string ReportOnly = "enabledForReportingButNotEnforced";
    private const string LocationKind = "Named location", StrengthKind = "Authentication strength", ContextKind = "Authentication context", PolicyKind = "Policy";
    private static readonly string[] ServerFields = ["id", "createdDateTime", "modifiedDateTime", "templateId"];
    // Only these top-level properties of a backed-up object are ever sent. Anything else in a backup file is ignored.
    private static readonly string[] PolicyFields = ["displayName", "conditions", "grantControls", "sessionControls"];
    private static readonly string[] LocationFields = ["@odata.type", "displayName", "ipRanges", "countriesAndRegions", "includeUnknownCountriesAndRegions", "countryLookupMethod"];
    private const int PreviewCount = 6;

    public static string DecisionKey(ReferenceKind kind, string id) => $"{kind}:{id.ToLowerInvariant()}";
    private static string Placeholder(string sourceId) => $"@@new:{sourceId.ToLowerInvariant()}@@";

    /// <summary>Works out what would be created. Only reads the target tenant.</summary>
    public async Task<RestorePlan> PlanAsync(ConditionalAccessBackupFile backup, IReadOnlyDictionary<string, string> decisions, CancellationToken ct)
    {
        var targetTenant = Guid.Parse(target.Connection.TenantId).ToString("D");
        if (targetTenant == backup.TenantId)
            throw new InvalidDataException("This backup was taken from the tenant you are signed in to. Restore is for a different, new tenant; it does not write a backup back over its own tenant.");
        if (writer.Connection != target.Connection) throw new InvalidDataException("The reader and writer are not signed in to the same target tenant.");

        var locationRows = await target.ReadAsync(GraphWriter.LocationsPath, ct);
        var existingStrengths = await target.ReadAsync(GraphWriter.StrengthsPath, ct);
        var existingContexts = (await target.ReadAsync(GraphWriter.ContextsPath, ct)).Select(c => Text(c["id"])).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var policyRows = await target.ReadAsync(GraphWriter.PoliciesPath, ct);
        RefuseOwnTenant(backup, policyRows, locationRows, existingStrengths);
        var existingLocations = Names(locationRows);
        var existingPolicies = Names(policyRows);
        var items = new List<RestoreItem>();
        // Source ID -> the ID to use in the target: an existing object's ID, or a placeholder filled in after the create.
        var ids = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        foreach (var context in backup.Contexts.GroupBy(c => Text(c["id"]), StringComparer.OrdinalIgnoreCase).Select(g => g.First()))
        {
            var id = Text(context["id"]);
            var body = new JsonObject { ["displayName"] = Text(context["displayName"]), ["description"] = Text(context["description"]), ["isAvailable"] = context["isAvailable"]?.DeepClone() ?? false };
            items.Add(!GraphWriter.IsContextId(id)
                ? new(ContextKind, id, Text(context["displayName"]), RestoreAction.Blocked, "Its ID is not one of c1 to c99, so it cannot be defined.", null)
                : existingContexts.Contains(id)
                ? new(ContextKind, id, Text(context["displayName"]), RestoreAction.AlreadyExists, $"The target already uses {id}; it is left as it is. Policies that require {id} will use the target's meaning of it.", null)
                : new(ContextKind, id, Text(context["displayName"]), RestoreAction.Create, $"Defined as {id}.", body));
        }
        foreach (var strength in backup.Strengths)
        {
            string id = Text(strength["id"]), name = Text(strength["displayName"]);
            var sameName = existingStrengths.FirstOrDefault(s => string.Equals(Text(s["displayName"]), name, StringComparison.OrdinalIgnoreCase));
            // "Built in" is believed only when the target itself has a built-in strength with that ID, not because the backup says so.
            var builtIn = existingStrengths.Any(s => string.Equals(Text(s["id"]), id, StringComparison.OrdinalIgnoreCase) && Text(s["policyType"]) == "builtIn");
            if (builtIn) { ids[id] = id; items.Add(new(StrengthKind, id, name, RestoreAction.BuiltIn, "Built-in strengths exist in every tenant with the same ID.", null)); }
            else if (sameName is not null) { ids[id] = Text(sameName["id"]); items.Add(new(StrengthKind, id, name, RestoreAction.AlreadyExists, "A strength with this name exists; policies will use it. Check that it means the same thing.", null)); }
            else
            {
                ids[id] = Placeholder(id);
                var body = new JsonObject { ["displayName"] = name, ["description"] = Text(strength["description"]), ["allowedCombinations"] = strength["allowedCombinations"]?.DeepClone() ?? new JsonArray() };
                items.Add(new(StrengthKind, id, name, RestoreAction.Create, "Combination settings such as specific FIDO2 key models are not copied.", body));
            }
        }
        foreach (var location in backup.Locations)
        {
            string id = Text(location["id"]), name = Text(location["displayName"]);
            if (existingLocations.TryGetValue(name, out var existing)) { ids[id] = existing; items.Add(new(LocationKind, id, name, RestoreAction.AlreadyExists, "A location with this name exists; policies will use it. Check that it covers the same places.", null)); }
            else { ids[id] = Placeholder(id); var (body, note) = Location(location); items.Add(new(LocationKind, id, name, RestoreAction.Create, note, body)); }
        }

        var references = await ChoicesAsync(backup, decisions, ct);
        var decided = references.ToDictionary(r => r.Key, r => r.Decision, StringComparer.OrdinalIgnoreCase);
        foreach (var policy in backup.Policies)
        {
            string id = Text(policy["id"]), name = Text(policy["displayName"]);
            if (existingPolicies.ContainsKey(name)) { items.Add(new(PolicyKind, id, name, RestoreAction.AlreadyExists, "A policy with this name exists; it is left as it is.", null)); continue; }
            var (body, blockers, notes) = Transform(policy, ids, decided);
            items.Add(blockers.Count > 0
                ? new(PolicyKind, id, name, RestoreAction.Blocked, string.Join(" ", blockers), null)
                : new(PolicyKind, id, name, RestoreAction.Create, string.Join(" ", notes.Prepend($"Created in report-only mode (it was '{Text(policy["state"])}').")), body));
        }
        return new(backup.TenantId, targetTenant, items, references);
    }

    /// <summary>
    /// A second check that does not rely on the backup's manifest, which anyone can edit: object IDs are unique to a
    /// tenant, so a policy, named location or custom authentication strength that already exists here under the same
    /// ID means the backup came from here. Built-in strengths have the same IDs in every tenant and are not counted.
    /// </summary>
    private static void RefuseOwnTenant(ConditionalAccessBackupFile backup, IEnumerable<JsonObject> policies, IEnumerable<JsonObject> locations, IEnumerable<JsonObject> strengths)
    {
        static IEnumerable<string> Ids(IEnumerable<JsonObject> rows) => rows.Select(r => Text(r["id"])).Where(id => id.Length > 0);
        var here = Ids(policies).Concat(Ids(locations)).Concat(Ids(strengths.Where(s => Text(s["policyType"]) != "builtIn")))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var shared = Ids(backup.Policies).Concat(Ids(backup.Locations)).Concat(Ids(backup.Strengths)).FirstOrDefault(here.Contains);
        if (shared is not null)
            throw new InvalidDataException($"This backup appears to come from the tenant you are signed in to: object {shared} in it already exists here, and object IDs are unique to a tenant. " +
                "Restore is for a different, new tenant; it does not write a backup back over its own tenant.");
    }

    private async Task<List<ReferenceChoice>> ChoicesAsync(ConditionalAccessBackupFile backup, IReadOnlyDictionary<string, string> decisions, CancellationToken ct)
    {
        var uses = backup.Policies.SelectMany(policy => ConditionalAccessReferences.Places.SelectMany(place => new[] { (place.Include, false), (place.Exclude, true) }
                .SelectMany(list => ConditionalAccessReferences.Ids(policy["conditions"]?[place.Parent]?[list.Item1])
                    .Select(id => (place.Kind, Id: id, Policy: Text(policy["displayName"]), Exclusion: list.Item2)))))
            .GroupBy(u => (u.Kind, u.Id));
        var choices = new List<ReferenceChoice>();
        foreach (var use in uses)
        {
            ct.ThrowIfCancellationRequested();
            var (kind, id) = use.Key;
            backup.References.TryGetValue(id, out var known);
            var (candidates, lookupIssue) = await CandidatesAsync(kind, id, known, ct);
            decisions.TryGetValue(DecisionKey(kind, id), out var decision);
            // An app that exists in the target under the same app ID is the same app, so it needs no decision.
            // Users, groups and service principals are only ever offered as suggestions: a same-named object is not proof.
            decision ??= kind == ReferenceKind.Application && candidates.Count == 1 ? Keep : "";
            var name = (known?.Label ?? "(name not recorded in this backup)") + (lookupIssue.Length > 0 ? $" — the new tenant could not be searched: {lookupIssue}" : "");
            choices.Add(new(kind, id, name, string.Join("; ", use.Select(u => u.Policy).Distinct()), use.Any(u => u.Exclusion), decision, candidates));
        }
        return choices;
    }

    private async Task<(IReadOnlyList<KeyValuePair<string, string>> Candidates, string Issue)> CandidatesAsync(ReferenceKind kind, string id, ReferencedObject? known, CancellationToken ct)
    {
        // Quotes are doubled for OData, then the value is URL-encoded so a name with & or # cannot split or cut the query.
        static string Quote(string value) => Uri.EscapeDataString(value.Replace("'", "''"));
        try
        {
            IReadOnlyList<JsonObject> rows = kind switch
            {
                ReferenceKind.Application => await target.ReadAsync("/v1.0/servicePrincipals", ct, $"$filter=appId eq '{Quote(id)}'&$select=id,appId,displayName"),
                ReferenceKind.Group when known?.DisplayName.Length > 0 => await target.ReadAsync("/v1.0/groups", ct, $"$filter=displayName eq '{Quote(known.DisplayName)}'&$select=id,displayName"),
                ReferenceKind.ServicePrincipal when known?.DisplayName.Length > 0 => await target.ReadAsync("/v1.0/servicePrincipals", ct, $"$filter=displayName eq '{Quote(known.DisplayName)}'&$select=id,displayName"),
                // Domains differ between tenants, so a user is matched on the part of the sign-in name before the @.
                ReferenceKind.User when known?.UserPrincipalName.Contains('@') == true => await target.ReadAsync("/v1.0/users", ct, $"$filter=startswith(userPrincipalName,'{Quote(known.UserPrincipalName.Split('@')[0])}@')&$select=id,displayName,userPrincipalName"),
                _ => []
            };
            return (rows.Select(r => new KeyValuePair<string, string>(Text(r["id"]), Text(r["userPrincipalName"]) is { Length: > 0 } upn ? $"{Text(r["displayName"])} ({upn})" : Text(r["displayName"])))
                .Where(c => c.Key.Length > 0).ToArray(), "");
        }
        // A failed search must not look like "no match": the reason is shown beside the reference.
        catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or JsonException or HttpRequestException) { return ([], ex.Message); }
    }

    /// <summary>A named location body built from known properties only. A location is live as soon as it exists, so it is never created trusted.</summary>
    private static (JsonObject Body, string Note) Location(JsonObject source)
    {
        var body = Only(Clean(source), LocationFields);
        var notes = new List<string>();
        if (body["ipRanges"] is JsonArray ranges)
        {
            body["isTrusted"] = false;
            notes.Add($"{ranges.Count} IP range(s): {Preview(ranges.Select(r => Text((r as JsonObject)?["cidrAddress"])))}.");
            if (source["isTrusted"] is JsonValue flag && flag.TryGetValue<bool>(out var trusted) && trusted)
                notes.Add("It was marked trusted in the source and is created NOT trusted. Check the ranges, then mark it trusted yourself if it should be.");
        }
        if (body["countriesAndRegions"] is JsonArray countries) notes.Add($"{countries.Count} country or region code(s): {Preview(countries.Select(Text))}.");
        return (body, string.Join(" ", notes));
    }

    private static string Preview(IEnumerable<string> values)
    {
        var all = values.Where(v => v.Length > 0).ToArray();
        return string.Join(", ", all.Take(PreviewCount)) + (all.Length > PreviewCount ? $" and {all.Length - PreviewCount} more" : "");
    }

    private static JsonObject Only(JsonObject source, IEnumerable<string> fields) =>
        new(fields.Where(source.ContainsKey).Select(field => new KeyValuePair<string, JsonNode?>(field, source[field]?.DeepClone())));

    /// <summary>Turns a backed-up policy into a body that can be created in the target, or says why it cannot be.</summary>
    private static (JsonObject Body, List<string> Blockers, List<string> Notes) Transform(JsonObject source, IReadOnlyDictionary<string, string> ids, IReadOnlyDictionary<string, string> decisions)
    {
        var blockers = new List<string>();
        var notes = new List<string>();
        var body = Only(Clean(source), PolicyFields);
        body["state"] = ReportOnly; // never enforced by a restore, whatever the source state was

        foreach (var (kind, parent, include, exclude) in ConditionalAccessReferences.Places)
            foreach (var listName in new[] { include, exclude })
            {
                if (body["conditions"]?[parent]?[listName] is not JsonArray list) continue;
                var kept = new JsonArray();
                foreach (var value in list.Select(Text))
                {
                    if (!Guid.TryParse(value, out _)) { kept.Add(value); continue; } // All, None, Office365 and similar keywords
                    decisions.TryGetValue(DecisionKey(kind, value), out var decision);
                    if (string.IsNullOrEmpty(decision)) blockers.Add($"Decide what to do with {kind.ToString().ToLowerInvariant()} {value}.");
                    else if (decision == Remove) notes.Add(listName.StartsWith("exclude", StringComparison.Ordinal) ? $"An excluded {kind.ToString().ToLowerInvariant()} was removed, so the policy now applies to it." : $"An included {kind.ToString().ToLowerInvariant()} was removed.");
                    else kept.Add(decision == Keep ? value : decision);
                }
                body["conditions"]![parent]![listName] = kept;
            }
        // A policy must still target someone. If every included user, group and role was removed, it targets no one rather than everyone.
        if (body["conditions"]?["users"] is JsonObject users && !Any(users["includeUsers"]) && !Any(users["includeGroups"]) && !Any(users["includeRoles"]) && users["includeGuestsOrExternalUsers"] is null)
        {
            users["includeUsers"] = new JsonArray("None");
            notes.Add("Nobody is left in scope, so it targets no users until you edit it.");
        }
        foreach (var listName in new[] { "includeLocations", "excludeLocations" })
        {
            if (body["conditions"]?["locations"]?[listName] is not JsonArray list) continue;
            var mapped = new JsonArray();
            foreach (var value in list.Select(Text))
            {
                if (!Guid.TryParse(value, out _)) mapped.Add(value); // All, AllTrusted
                else if (ids.TryGetValue(value, out var replacement)) mapped.Add(replacement);
                else blockers.Add($"It uses named location {value}, which is not in this backup.");
            }
            body["conditions"]!["locations"]![listName] = mapped;
        }
        if (body["grantControls"] is JsonObject grant)
        {
            if (Any(grant["termsOfUse"])) blockers.Add("It requires a terms of use agreement, and those are not backed up.");
            if (Any(grant["customAuthenticationFactors"])) blockers.Add("It uses a custom authentication factor, and those are not backed up.");
            if (grant["authenticationStrength"] is JsonObject strength)
            {
                if (ids.TryGetValue(Text(strength["id"]), out var replacement)) grant["authenticationStrength"] = new JsonObject { ["id"] = replacement };
                else blockers.Add($"It uses authentication strength {Text(strength["id"])}, which is not in this backup.");
            }
        }
        return (body, blockers, notes);
    }

    /// <summary>Creates what the plan says to create, dependencies first. Stops nothing on a failure; each result is reported.</summary>
    public async Task<IReadOnlyList<RestoreOutcome>> ApplyAsync(RestorePlan plan, IProgress<string>? progress, CancellationToken ct)
    {
        if (plan.TargetTenantId != Guid.Parse(writer.Connection.TenantId).ToString("D")) throw new InvalidDataException("The plan was made for a different tenant. Build the plan again.");
        if (plan.CreateCount == 0) throw new InvalidDataException("The plan has nothing to create.");
        Directory.CreateDirectory(journalDirectory);
        JournalPath = Path.Combine(journalDirectory, $"restore-{plan.TargetTenantId}-{DateTime.UtcNow.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)}.jsonl");
        JournalIssue = "";
        var created = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // placeholder -> new ID
        var outcomes = new List<RestoreOutcome>();
        var order = new[] { ContextKind, StrengthKind, LocationKind, PolicyKind };
        var stopped = "";
        foreach (var item in plan.Items.Where(i => i.Action == RestoreAction.Create).OrderBy(i => Array.IndexOf(order, i.Kind)))
        {
            // Once stopped, the rest are reported as not attempted rather than lost, because earlier ones were already created.
            if (stopped.Length == 0 && ct.IsCancellationRequested) stopped = "Not attempted: the restore was canceled.";
            if (stopped.Length > 0) { outcomes.Add(Record(new(item.Kind, item.Name, false, "", stopped))); continue; }
            var json = item.Body!.ToJsonString();
            foreach (var (placeholder, newId) in created) json = json.Replace(placeholder, newId, StringComparison.Ordinal);
            if (json.Contains("@@new:", StringComparison.Ordinal))
            {
                outcomes.Add(Record(new(item.Kind, item.Name, false, "", "Not attempted: something it depends on was not created.")));
                continue;
            }
            Journal(item, "pending", "", "");
            try
            {
                var body = JsonNode.Parse(json)!.AsObject();
                // A context is defined by PATCH, which would overwrite. The plan may be minutes old, so look again first.
                if (item.Kind == ContextKind && (await target.ReadAsync(GraphWriter.ContextsPath, ct)).Any(c => string.Equals(Text(c["id"]), item.SourceId, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidDataException($"The target now uses {item.SourceId}, so it was left as it is. Build the plan again.");
                var result = item.Kind == ContextKind
                    ? await writer.DefineContextAsync(item.SourceId, body, ct)
                    : await writer.CreateAsync(item.Kind switch { StrengthKind => GraphWriter.StrengthsPath, LocationKind => GraphWriter.LocationsPath, _ => GraphWriter.PoliciesPath }, body, ct);
                var newId = item.Kind == ContextKind ? item.SourceId : Text(result["id"]);
                if (newId.Length == 0) throw new InvalidDataException("Graph did not return the new object's ID.");
                created[Placeholder(item.SourceId)] = newId;
                // Report what Graph says it created, not what was asked for.
                var state = Text(result["state"]);
                var message = item.Kind != PolicyKind ? "Created."
                    : state == ReportOnly ? "Created in report-only mode."
                    : $"CREATED, BUT GRAPH REPORTS ITS STATE AS '{state}', NOT REPORT-ONLY. Open this policy in the target tenant now and check it.";
                outcomes.Add(Record(new(item.Kind, item.Name, true, newId, message)));
            }
            catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or InvalidOperationException or JsonException or HttpRequestException)
            {
                // The request may have reached Graph even when the answer did not; say so rather than retry.
                var uncertain = ex is HttpRequestException ? " The outcome is uncertain: check the target tenant before trying again." : "";
                outcomes.Add(Record(new(item.Kind, item.Name, false, "", ex.Message + uncertain)));
            }
            catch (OperationCanceledException)
            {
                outcomes.Add(Record(new(item.Kind, item.Name, false, "", "Canceled while this was being created. The outcome is uncertain: check the target tenant before trying again.")));
                stopped = "Not attempted: the restore was canceled.";
            }
            progress?.Report($"{item.Kind}: {item.Name} — {(outcomes[^1].Created ? "" : "NOT CREATED. ")}{outcomes[^1].Message}");

            RestoreOutcome Record(RestoreOutcome outcome) { Journal(item, outcome.Created ? "created" : "failed", outcome.NewId, outcome.Message); return outcome; }
        }
        return outcomes;
    }

    /// <summary>Where the last <see cref="ApplyAsync"/> recorded what it attempted and created.</summary>
    public string JournalPath { get; private set; } = "";

    /// <summary>Empty, or why the journal could not be written. The restore carries on and still reports every outcome.</summary>
    public string JournalIssue { get; private set; } = "";

    private void Journal(RestoreItem item, string state, string newId, string message)
    {
        // A journal that cannot be written must not abort a restore half-way and lose the list of what was created.
        try { File.AppendAllText(JournalPath, JsonSerializer.Serialize(new { timeUtc = DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture), state, kind = item.Kind, name = item.Name, sourceId = item.SourceId, newId, message }) + Environment.NewLine); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { JournalIssue = ex.Message; }
    }

    /// <summary>A copy without the fields the service sets itself, without OData annotations and without nulls.</summary>
    private static JsonObject Clean(JsonObject source)
    {
        static JsonNode? Strip(JsonNode? node) => node switch
        {
            JsonObject o => new JsonObject(o.Where(p => p.Value is not null && !p.Key.Contains("@odata.context", StringComparison.Ordinal))
                .Select(p => new KeyValuePair<string, JsonNode?>(p.Key, Strip(p.Value)))),
            JsonArray a => new JsonArray(a.Select(Strip).ToArray()),
            _ => node?.DeepClone()
        };
        var clean = (JsonObject)Strip(source)!;
        foreach (var field in ServerFields) clean.Remove(field);
        return clean;
    }

    private static Dictionary<string, string> Names(IEnumerable<JsonObject> rows) =>
        rows.GroupBy(r => Text(r["displayName"]), StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => Text(g.First()["id"]), StringComparer.OrdinalIgnoreCase);
    private static bool Any(JsonNode? list) => list is JsonArray { Count: > 0 };
    private static string Text(JsonNode? node) => ConditionalAccessBackupFile.Text(node);
}
