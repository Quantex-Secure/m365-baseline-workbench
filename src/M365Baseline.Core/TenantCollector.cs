using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace M365Baseline.Core;

public enum SectionStatus { Complete, Incomplete, Failed, NotLicensed }

/// <summary>Which tenant is being read. The script-based exports use it to sign in to the same tenant and cloud.</summary>
/// <param name="Account">Who is reading. Recorded in a backup, because what was saved depends on that person's roles.</param>
public sealed record BackupTarget(string TenantId, GraphCloud Cloud, string Account = "");

/// <summary>One object read from the tenant. <see cref="Json"/> is exactly what the service returned.</summary>
public sealed record TenantItem(string Part, string Type, string Folder, string FileName, string Name, string Id, string Json);

/// <summary>
/// <see cref="Issues"/> are real failures. <see cref="Skipped"/> are things this sign-in was never going to be
/// able to read (no license in the tenant, no role on the account, or no consent on the app), so they do not
/// make the section incomplete.
/// </summary>
public sealed record SectionSnapshot(BackupSection Section, IReadOnlyList<TenantItem> Items, IReadOnlyList<string> Issues, IReadOnlyList<string> Skipped)
{
    public SectionStatus Status =>
        Issues.Count > 0 ? (Items.Count > 0 ? SectionStatus.Incomplete : SectionStatus.Failed)
        : Items.Count == 0 && Skipped.Count > 0 ? SectionStatus.NotLicensed
        : SectionStatus.Complete;
}

/// <summary>What was read from the tenant, held in memory. Nothing is written to disk until a backup saves it.</summary>
public sealed record TenantSnapshot(BackupTarget Target, DateTimeOffset CollectedAt, IReadOnlyList<SectionSnapshot> Sections)
{
    public string Account => Target.Account;
    public IEnumerable<TenantItem> Items => Sections.SelectMany(s => s.Items);
    public IEnumerable<string> Issues => Sections.SelectMany(s => s.Issues);
    public IEnumerable<string> Skipped => Sections.SelectMany(s => s.Skipped);
    /// <summary>Everything that exists in this tenant was read. Unlicensed features do not count against this.</summary>
    public bool Complete => !Issues.Any();
}

/// <summary>Reads the selected parts of a tenant. Graph parts are GET requests; Exchange and Teams run Get- cmdlets only.</summary>
public sealed class TenantCollector(GraphReader? graph, IScriptRunner scripts, string scriptDirectory, TenantCapabilities? capabilities = null)
{
    private readonly TenantCapabilities capabilities = capabilities ?? TenantCapabilities.Unknown();

    public const string IssuesFile = "_export-issues.json";
    public const string SkippedFile = "_export-skipped.json";
    private const int MaxNameLength = 60;
    private static readonly JsonSerializerOptions Indented = new() { WriteIndented = true };

    public async Task<TenantSnapshot> CollectAsync(IReadOnlyList<BackupSection> sections, BackupTarget target, IProgress<string>? progress, CancellationToken ct)
    {
        if (sections.Count == 0) throw new InvalidDataException("Select at least one part of Microsoft 365.");
        if (!Guid.TryParse(target.TenantId, out _)) throw new InvalidDataException("A tenant ID is required.");
        var collected = DateTimeOffset.UtcNow;
        var results = new List<SectionSnapshot>();
        foreach (var section in sections)
        {
            ct.ThrowIfCancellationRequested();
            progress?.Report($"Reading {section.Title}…");
            var items = new List<TenantItem>();
            var skipped = new List<string>();
            List<string> issues;
            if (section.UsesScript && capabilities.WhyNot(section) is { } unavailable)
            {
                // No sign-in window is opened for a workload this tenant or account cannot read.
                skipped.Add($"{section.Title} ({section.Title}): skipped, {unavailable}.");
                issues = [];
            }
            else issues = section.UsesScript
                ? await RunScriptAsync(section, target, items, skipped, progress, ct)
                : await ReadGraphAsync(section, items, skipped, progress, ct);
            var snapshot = new SectionSnapshot(section, items, issues, skipped);
            results.Add(snapshot);
            progress?.Report($"{section.Title}: {snapshot.Status}, {items.Count} item(s).");
        }
        return new(target, collected, results);
    }

    private async Task<List<string>> ReadGraphAsync(BackupSection section, List<TenantItem> items, List<string> skipped, IProgress<string>? progress, CancellationToken ct)
    {
        var issues = new List<string>();
        if (graph is null) { issues.Add("Not read. Sign in to Microsoft Graph on the Connection page first."); return issues; }
        foreach (var source in section.Sources)
        {
            ct.ThrowIfCancellationRequested();
            if (capabilities.WhyNot(section, source) is { } unavailable)
            {
                skipped.Add($"{source.Title} ({section.Title}): skipped, {unavailable}.");
                progress?.Report($"  {source.Title}: skipped, {unavailable}");
                continue;
            }
            try
            {
                var rows = await graph.ReadAsync(source.Path, ct, source.Query, source.Limit);
                var fromSource = new List<TenantItem>();
                for (var index = 0; index < rows.Count; index++)
                {
                    var row = rows[index];
                    var id = Identifier(row);
                    foreach (var child in source.Children ?? [])
                    {
                        if (id is null) throw new InvalidDataException("An item had no usable ID, so its details could not be read.");
                        var children = await graph.ReadAsync($"{source.Path}/{id}/{child}", ct);
                        row[child] = new JsonArray(children.Select(c => (JsonNode)c.DeepClone()).ToArray());
                    }
                    var fileId = id ?? $"item-{index + 1:D3}";
                    var name = Text(row["displayName"]) ?? Text(row["name"]) ?? source.Title;
                    fromSource.Add(new(section.Title, source.Title, source.Folder, FileName(row, fileId), name, id ?? "", row.ToJsonString(Indented)));
                }
                if (fromSource.Select(i => i.FileName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != fromSource.Count)
                    throw new InvalidDataException("Duplicate IDs were returned; read again.");
                items.AddRange(fromSource);
                progress?.Report($"  {source.Title}: {rows.Count}" + (source.Limit is { } limit && rows.Count >= limit ? $" (stopped at the limit of {limit})" : ""));
            }
            catch (GraphRequestException ex) when (ex.NotLicensed)
            {
                skipped.Add($"{source.Title} ({section.Title}): skipped, not licensed in this tenant. {ex.Reason}");
                progress?.Report($"  {source.Title}: skipped, not licensed in this tenant");
            }
            catch (GraphRequestException ex) when (ex.Status == HttpStatusCode.Forbidden)
            {
                issues.Add($"{source.Title}: not read. HTTP 403. " + (ex.Reason is null ? "" : ex.Reason + " ") +
                    $"Possible causes: the tenant lacks the license this feature needs, the signed-in account lacks a role that can read it, or the app registration lacks admin consent for {source.Permission} (sign out and in again after granting it).");
            }
            catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or JsonException or HttpRequestException)
            {
                issues.Add($"{source.Title}: not read. {ex.Message}");
            }
        }
        if (section.Id == ConditionalAccessReferences.SectionId) await AddReferencesAsync(section, items, ct);
        return issues;
    }

    /// <summary>
    /// Conditional access policies name users, groups and apps only by ID. This looks each ID up once and saves
    /// the names beside the policies, so the backup still makes sense in a tenant where those IDs mean nothing.
    /// </summary>
    private async Task AddReferencesAsync(BackupSection section, List<TenantItem> items, CancellationToken ct)
    {
        var references = items.Where(i => i.Folder == ConditionalAccessReferences.PolicyFolder)
            .SelectMany(i => ConditionalAccessReferences.In(JsonNode.Parse(i.Json)!.AsObject()))
            .DistinctBy(r => (r.Kind, r.Id)).ToArray();
        if (references.Length == 0 || graph is null) return;
        var resolved = new JsonArray();
        foreach (var (kind, id) in references)
        {
            ct.ThrowIfCancellationRequested();
            JsonObject? found = null;
            try
            {
                found = kind == ReferenceKind.Application
                    ? (await graph.ReadAsync("/v1.0/servicePrincipals", ct, $"$filter=appId eq '{id}'&$select=id,appId,displayName")).FirstOrDefault()
                    : (await graph.ReadAsync($"/v1.0/directoryObjects/{id}", ct, "$select=id,displayName,userPrincipalName,appId")).FirstOrDefault();
            }
            catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or JsonException or HttpRequestException)
            {
                // A deleted or unreadable object keeps its ID with no name; the restore then shows it as unknown.
            }
            resolved.Add(new JsonObject
            {
                ["kind"] = kind.ToString(), ["id"] = id,
                ["displayName"] = Text(found?["displayName"]) ?? "", ["userPrincipalName"] = Text(found?["userPrincipalName"]) ?? ""
            });
        }
        items.Add(new(section.Title, "Referenced objects", "", ConditionalAccessReferences.FileName, "Names of referenced users, groups and apps", "", resolved.ToJsonString(Indented)));
    }

    private async Task<List<string>> RunScriptAsync(BackupSection section, BackupTarget target, List<TenantItem> items, List<string> skipped, IProgress<string>? progress, CancellationToken ct)
    {
        var issues = new List<string>();
        // The export script writes files; they are loaded into memory and the working folder is removed again.
        var folder = Path.Combine(Path.GetTempPath(), "m365baseline-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var request = new ScriptRequest(Path.Combine(scriptDirectory, BackupCatalog.ExportScript),
                [new("Workload", section.ScriptWorkload!), new("OutPath", folder), new("Cloud", target.Cloud.ToString()), new("TenantId", Guid.Parse(target.TenantId).ToString("D"))], Interactive: true);
            try
            {
                var exit = await scripts.RunAsync(request, line => progress?.Report("  " + line), ct);
                if (exit != 0) issues.Add($"The {section.ScriptWorkload} export stopped with exit code {exit}. See the log for the reason. The {section.RequiredModule} PowerShell module must be installed for PowerShell 7.");
            }
            catch (Exception ex) when (ex is InvalidOperationException or FileNotFoundException)
            {
                issues.Add($"The {section.ScriptWorkload} export could not start. {ex.Message}");
            }
            foreach (var file in Directory.EnumerateFiles(folder, "*.json").Order(StringComparer.OrdinalIgnoreCase))
            {
                var name = Path.GetFileName(file);
                var text = await File.ReadAllTextAsync(file, ct);
                if (name == IssuesFile) issues.AddRange(ReportedIssues(text));
                // Cmdlets the service does not offer this tenant (an unlicensed feature) are skips, not failures.
                else if (name == SkippedFile) skipped.AddRange(ReportedIssues(text));
                else items.Add(new(section.Title, "Get-" + Path.GetFileNameWithoutExtension(file), "", name, Path.GetFileNameWithoutExtension(file), "", text));
            }
        }
        finally { await Folders.DeleteAsync(folder); }
        return issues;
    }

    private static IEnumerable<string> ReportedIssues(string json)
    {
        try
        {
            return JsonNode.Parse(json) is JsonArray list
                ? list.Select(n => n is JsonValue v && v.TryGetValue<string>(out var text) ? text : null).OfType<string>().ToArray()
                : [];
        }
        catch (JsonException) { return ["The export's own issue list could not be read."]; }
    }

    private static string? Text(JsonNode? node) => node is JsonValue value && value.TryGetValue<string>(out var text) && text.Length > 0 ? text : null;

    // The ID becomes part of a file name and of a request path, so anything but a plain identifier is refused.
    private static string? Identifier(JsonObject row) =>
        (Text(row["id"]) ?? Text(row["tenantId"])) is { } id && Regex.IsMatch(id, @"\A[A-Za-z0-9_-]{1,128}\z") ? id : null;

    private static string FileName(JsonObject row, string id)
    {
        var name = Text(row["displayName"]) ?? Text(row["name"]) ?? "";
        var slug = new string(name.Select(c => char.IsAsciiLetterOrDigit(c) ? c : '-').ToArray()).Trim('-');
        while (slug.Contains("--", StringComparison.Ordinal)) slug = slug.Replace("--", "-", StringComparison.Ordinal);
        if (slug.Length > MaxNameLength) slug = slug[..MaxNameLength].TrimEnd('-');
        return (slug.Length == 0 ? "" : slug + "__") + id + ".json";
    }
}

internal static class Folders
{
    private const int MoveAttempts = 60; // about 15 seconds: sync clients and antivirus can hold new files for a while
    private static readonly TimeSpan MoveDelay = TimeSpan.FromMilliseconds(250);

    /// <summary>
    /// Renames a folder. Antivirus or the search indexer can hold a just-written file open for a moment, which makes
    /// Windows refuse the rename, so this retries briefly and then lets the real error through.
    /// </summary>
    public static async Task MoveAsync(string from, string to)
    {
        for (var attempt = 1; ; attempt++)
        {
            try { Directory.Move(from, to); return; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < MoveAttempts && Directory.Exists(from) && !Directory.Exists(to))
            {
                await Task.Delay(MoveDelay).ConfigureAwait(false);
            }
        }
    }

    /// <summary>Deletes a working folder. A script that was just ended can hold its files open for a moment, so this retries briefly.</summary>
    public static async Task DeleteAsync(string folder)
    {
        for (var attempt = 1; Directory.Exists(folder); attempt++)
        {
            try { Directory.Delete(folder, true); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                if (attempt >= 5) return; // Leave it rather than hide the original error.
                await Task.Delay(300).ConfigureAwait(false);
            }
        }
    }
}
