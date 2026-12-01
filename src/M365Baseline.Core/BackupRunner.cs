using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace M365Baseline.Core;

public sealed record SectionResult(string Id, string Title, SectionStatus Status, int Files, IReadOnlyList<string> Issues, IReadOnlyList<string> Skipped)
{
    public string StatusText => Status == SectionStatus.NotLicensed ? "Not available" : Status.ToString();
    public string IssueText => string.Join("\n", Issues.Concat(Skipped.Select(s => s.Split(". ")[0] + ".")));
}

public sealed record BackupResult(string Folder, IReadOnlyList<SectionResult> Sections)
{
    /// <summary>Everything that exists in the tenant was saved. Unlicensed features do not count against this.</summary>
    public bool Complete => Sections.All(s => s.Issues.Count == 0);
    public int SkippedCount => Sections.Sum(s => s.Skipped.Count);
}

/// <summary>
/// Reads the selected parts of the tenant and saves them as a new backup folder. Everything is written to a
/// staging folder first; the final folder name appears only when the manifest is complete.
/// </summary>
public sealed class BackupRunner(TenantCollector collector)
{
    private static readonly JsonSerializerOptions Indented = new() { WriteIndented = true };
    private static readonly UTF8Encoding Utf8 = new(false);

    public async Task<BackupResult> RunAsync(IReadOnlyList<BackupSection> sections, BackupTarget target, string parent, IProgress<string>? progress, CancellationToken ct)
    {
        var snapshot = await collector.CollectAsync(sections, target, progress, ct);
        ct.ThrowIfCancellationRequested();
        return await SaveAsync(snapshot, parent);
    }

    /// <summary>Writes a snapshot that has already been read. One JSON file per object plus manifest.json.</summary>
    public static async Task<BackupResult> SaveAsync(TenantSnapshot snapshot, string parent)
    {
        if (!snapshot.Items.Any())
            throw new InvalidDataException(!snapshot.Issues.Any() && snapshot.Skipped.Any()
                ? "Nothing to back up: none of the selected parts is available. The tenant is not licensed for any of the selected parts, or your account cannot read them."
                : "Nothing could be backed up.\n" + string.Join("\n", snapshot.Issues));
        var name = $"m365-backup-{Guid.Parse(snapshot.Target.TenantId):D}-{snapshot.CollectedAt.UtcDateTime.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)}";
        var final = Path.Combine(parent, name);
        for (var copy = 2; Directory.Exists(final); copy++) final = Path.Combine(parent, $"{name}-{copy}");
        var staging = final + ".partial";
        await Folders.DeleteAsync(staging);
        Directory.CreateDirectory(staging);
        try
        {
            var sections = snapshot.Sections.Select(section => new
            {
                id = section.Section.Id,
                title = section.Section.Title,
                status = section.Status.ToString(),
                issues = section.Issues,
                notLicensed = section.Skipped,
                files = section.Items.Select(item =>
                {
                    var relative = string.Join('/', new[] { section.Section.Id, item.Folder, item.FileName }.Where(p => p.Length > 0));
                    var path = Path.Combine(staging, relative.Replace('/', Path.DirectorySeparatorChar));
                    var bytes = Utf8.GetBytes(item.Json);
                    Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                    File.WriteAllBytes(path, bytes);
                    return new { file = relative, sha256 = Convert.ToHexString(SHA256.HashData(bytes)) };
                }).ToArray()
            }).ToArray();
            var manifest = new
            {
                schemaVersion = 1,
                kind = "m365-backup",
                tenantId = snapshot.Target.TenantId,
                cloud = snapshot.Target.Cloud.ToString(),
                createdUtc = snapshot.CollectedAt.UtcDateTime.ToString("O", CultureInfo.InvariantCulture),
                createdBy = snapshot.Account,
                complete = snapshot.Complete,
                completeMeans = "Everything this sign-in could read was saved. Things it could never read (no license in the tenant, no role on the account, or no consent on the app) are listed under notLicensed with the reason, and do not make a backup incomplete. A backup taken by someone with fewer roles holds less.",
                note = "Read-only backup. Graph files hold each object exactly as Microsoft Graph returned it; Exchange and Teams files hold the output of the named Get- cmdlet. Objects reference users, groups, roles and applications by ID, which is only meaningful in this tenant. Not encrypted: some parts hold user names, sign-in details and IP addresses, so store this folder where only the right people can read it. The file hashes detect damage and accidental edits; they do not prove who made the backup.",
                sections
            };
            File.WriteAllText(Path.Combine(staging, "manifest.json"), JsonSerializer.Serialize(manifest, Indented), Utf8);
        }
        catch
        {
            await Folders.DeleteAsync(staging).ConfigureAwait(false);
            throw;
        }
        // Everything is written. If only the final rename fails, the finished folder is kept under its working name rather than thrown away.
        try { await Folders.MoveAsync(staging, final).ConfigureAwait(false); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new IOException($"The backup was written, but Windows would not rename the folder to its final name ({ex.Message}). It is complete and was kept as: {staging}", ex);
        }
        return new(final, snapshot.Sections.Select(s => new SectionResult(s.Section.Id, s.Section.Title, s.Status, s.Items.Count, s.Issues, s.Skipped)).ToArray());
    }
}
