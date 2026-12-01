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

    public void Error(string area, Exception error) => Write(area, $"ERROR {error.GetType().Name}: {error.Message}");
}
