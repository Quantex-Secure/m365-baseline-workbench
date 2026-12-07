using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace M365Baseline.Core;

/// <summary>The name a backup recorded for a user, group or app that a policy refers to by ID.</summary>
public sealed record ReferencedObject(ReferenceKind Kind, string Id, string DisplayName, string UserPrincipalName)
{
    public string Label => DisplayName.Length > 0 ? (UserPrincipalName.Length > 0 ? $"{DisplayName} ({UserPrincipalName})" : DisplayName) : "(name not recorded)";
}

/// <summary>The conditional access part of a backup folder, loaded and checked against the manifest's file hashes.</summary>
public sealed record ConditionalAccessBackupFile(string Folder, string TenantId, string CreatedUtc,
    IReadOnlyList<JsonObject> Policies, IReadOnlyList<JsonObject> Locations, IReadOnlyList<JsonObject> Strengths, IReadOnlyList<JsonObject> Contexts,
    IReadOnlyDictionary<string, ReferencedObject> References, string Status, IReadOnlyList<string> Issues)
{
    public const int MaxFiles = 5000;
    private const long MaxFileBytes = 5 * 1024 * 1024;
    /// <summary>All the conditional access files together. Far more than a real tenant's policies, locations and strengths take.</summary>
    public const long MaxTotalBytes = 200L * 1024 * 1024;

    /// <summary>True when the backup itself recorded that conditional access was not read completely.</summary>
    public bool Incomplete => Status.Length > 0 && Status != nameof(SectionStatus.Complete);

    /// <summary>
    /// Loads the conditional access part of a backup. The hashes are an integrity check: they catch damage and
    /// accidental edits. They do not prove who made the backup, so everything in it is still treated as untrusted.
    /// </summary>
    public static ConditionalAccessBackupFile Load(string folder) => Load(folder, MaxTotalBytes);

    /// <param name="maxTotalBytes">The cap on all the conditional access files together; <see cref="MaxTotalBytes"/> unless testing.</param>
    public static ConditionalAccessBackupFile Load(string folder, long maxTotalBytes)
    {
        var root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        var manifestPath = Path.Combine(root, "manifest.json");
        var checkedFolders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        RefuseLinks(root, manifestPath, checkedFolders);
        if (!File.Exists(manifestPath)) throw new InvalidDataException("This folder has no manifest.json. Choose a folder created by Back up tenant.");
        JsonObject manifest;
        try { manifest = JsonNode.Parse(BoundedFile.ReadAllText(manifestPath)) as JsonObject ?? throw new JsonException(); }
        catch (JsonException) { throw new InvalidDataException("The backup's manifest.json could not be read."); }
        if (Text(manifest["kind"]) != "m365-backup" || !Guid.TryParse(Text(manifest["tenantId"]), out _))
            throw new InvalidDataException("This is not a backup made by this app.");
        var section = (manifest["sections"] as JsonArray)?.OfType<JsonObject>().FirstOrDefault(s => Text(s["id"]) == ConditionalAccessReferences.SectionId)
            ?? throw new InvalidDataException("This backup does not contain Conditional access. Back up that part first.");

        var byFolder = new Dictionary<string, List<JsonObject>>(StringComparer.Ordinal);
        JsonArray? references = null;
        var files = (section["files"] as JsonArray)?.OfType<JsonObject>().ToArray() ?? [];
        if (files.Length > MaxFiles) throw new InvalidDataException($"The backup lists more than {MaxFiles} conditional access files, which is not a backup this app made.");
        long total = 0;
        foreach (var file in files)
        {
            var relative = Text(file["file"]);
            var path = Path.GetFullPath(Path.Combine(root, relative.Replace('/', Path.DirectorySeparatorChar)));
            if (!path.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("The manifest points outside the backup folder.");
            RefuseLinks(root, path, checkedFolders);
            if (!File.Exists(path)) throw new InvalidDataException($"A file listed in the manifest is missing: {relative}");
            var bytes = ReadBounded(path, relative, maxTotalBytes, ref total);
            // The hash catches a file that was edited or damaged after the backup was taken.
            if (!string.Equals(Convert.ToHexString(SHA256.HashData(bytes)), Text(file["sha256"]), StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException($"A backup file does not match the manifest (damaged or edited): {relative}. Take the backup again.");
            var parts = relative.Split('/');
            JsonNode? content;
            try { content = JsonNode.Parse(bytes); }
            catch (JsonException) { throw new InvalidDataException($"A backup file is not valid JSON: {relative}"); }
            if (parts.Length == 2 && parts[1] == ConditionalAccessReferences.FileName) references = content as JsonArray;
            else if (parts.Length == 3 && content is JsonObject item)
            {
                if (!byFolder.TryGetValue(parts[1], out var list)) byFolder[parts[1]] = list = [];
                list.Add(item);
            }
        }
        IReadOnlyList<JsonObject> In(string name) => byFolder.TryGetValue(name, out var list) ? list : [];
        var names = (references?.OfType<JsonObject>() ?? [])
            .Where(r => Enum.TryParse<ReferenceKind>(Text(r["kind"]), out _) && Text(r["id"]).Length > 0)
            .Select(r => new ReferencedObject(Enum.Parse<ReferenceKind>(Text(r["kind"])), Text(r["id"]).ToLowerInvariant(), Text(r["displayName"]), Text(r["userPrincipalName"])))
            .GroupBy(r => r.Id).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        return new(root, Guid.Parse(Text(manifest["tenantId"])).ToString("D"), Text(manifest["createdUtc"]),
            In(ConditionalAccessReferences.PolicyFolder), In(ConditionalAccessReferences.LocationFolder),
            In(ConditionalAccessReferences.StrengthFolder), In(ConditionalAccessReferences.ContextFolder), names,
            Text(section["status"]), (section["issues"] as JsonArray)?.Select(Text).Where(i => i.Length > 0).ToArray() ?? []);
    }

    /// <summary>
    /// The folder check above only compares paths. A junction or symbolic link inside the backup could still lead
    /// elsewhere, even to a network share, so the backup folder, the file and every folder between them must not be one.
    /// They are checked from the backup folder down, before anything is opened, so no link is ever followed.
    /// </summary>
    private static void RefuseLinks(string root, string file, HashSet<string> checkedFolders)
    {
        var folders = new List<string>();
        for (var folder = Path.GetDirectoryName(file); folder is not null && folder.Length >= root.Length; folder = Path.GetDirectoryName(folder)) folders.Add(folder);
        foreach (var folder in Enumerable.Reverse(folders))
        {
            if (!checkedFolders.Add(folder)) continue;
            if (IsLink(folder)) throw new InvalidDataException($"The backup folder is, or contains, a link to another location, which this app never writes: {folder}");
        }
        if (IsLink(file)) throw new InvalidDataException($"The backup contains a link to another location, which this app never writes: {Path.GetRelativePath(root, file)}");
    }

    // Only real links count: a backup saved in a OneDrive folder is made of cloud placeholders, which are reparse points too.
    private static bool IsLink(string path) => FileLinks.IsLink(path);

    /// <summary>Reads one file, refusing it, or the backup as a whole, when too large. The size is taken from the open file.</summary>
    private static byte[] ReadBounded(string path, string relative, long maxTotalBytes, ref long total)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (stream.Length > MaxFileBytes) throw new InvalidDataException($"A backup file is too large to be a conditional access object: {relative}");
        total += stream.Length;
        if (total > maxTotalBytes) throw new InvalidDataException($"The conditional access files in this backup add up to more than {maxTotalBytes / (1024 * 1024)} MB, which is not a backup this app made.");
        var bytes = new byte[stream.Length];
        stream.ReadExactly(bytes);
        return bytes;
    }

    internal static string Text(JsonNode? node) => node is JsonValue value && value.TryGetValue<string>(out var text) ? text : "";
}
