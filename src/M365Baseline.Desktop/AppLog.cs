using System.IO;
using System.Text;

namespace M365Baseline.Desktop;

/// <summary>
/// Appends what the app did, and every error in full, to one text file per day. Tokens are never written.
/// It does hold tenant IDs, account names, folder paths, the names of objects a restore created, ScubaGear's
/// own output lines and Microsoft's error messages, so treat the log as internal.
/// </summary>
public sealed class AppLog(string? folder = null)
{
    private readonly object gate = new();

    public string Folder { get; } = folder ?? Path.Combine(AppFolders.Root, "Logs");
    public string CurrentFile => Path.Combine(Folder, $"m365baseline-{DateTime.Now.ToString("yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture)}.log");

    public void Write(string area, string message)
    {
        var line = $"{DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss zzz", System.Globalization.CultureInfo.InvariantCulture)} [{area}] {message.ReplaceLineEndings(" | ")}{Environment.NewLine}";
        try
        {
            lock (gate)
            {
                Directory.CreateDirectory(Folder);
                File.AppendAllText(CurrentFile, line, Encoding.UTF8);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // A log that cannot be written must not stop a read or a backup; the page still shows the outcome.
        }
    }

    public const int KeepDays = 90;

    /// <summary>Deletes this app's daily log files older than <see cref="KeepDays"/> days. Returns how many were removed.</summary>
    public int RemoveOld(DateTime today)
    {
        var removed = 0;
        try
        {
            if (!Directory.Exists(Folder)) return 0;
            foreach (var file in Directory.EnumerateFiles(Folder, "m365baseline-????????.log"))
            {
                var stamp = Path.GetFileNameWithoutExtension(file)["m365baseline-".Length..];
                if (!DateTime.TryParseExact(stamp, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var day)) continue;
                if ((today.Date - day).TotalDays <= KeepDays) continue;
                if (TryDelete(file)) removed++;
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { Write("App", $"Old logs could not be listed for removal: {ex.Message}"); }
        return removed;
    }

    /// <summary>One old log that is open elsewhere or protected does not stop the others being removed; it is tried again at the next start.</summary>
    private bool TryDelete(string file)
    {
        try { File.Delete(file); return true; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Write("App", $"Old log {Path.GetFileName(file)} could not be removed yet: {ex.Message}");
            return false;
        }
    }

    public void Error(string area, Exception error) => Write(area, $"ERROR {error.GetType().Name}: {error.Message}");
}
