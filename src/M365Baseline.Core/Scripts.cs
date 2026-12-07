using System.Diagnostics;

namespace M365Baseline.Core;

/// <summary>A bundled PowerShell script to run. Arguments are passed as named parameters, never as script text.</summary>
/// <param name="Interactive">
/// The script signs in. Microsoft's sign-in broker attaches its window to the script's console window and fails
/// without one ("A window handle must be configured"), so an interactive script gets a visible console.
/// </param>
public sealed record ScriptRequest(string ScriptPath, IReadOnlyList<KeyValuePair<string, string>> Arguments, bool WindowsPowerShell = false, bool Interactive = false);

public interface IScriptRunner
{
    /// <summary>Runs the script, reporting each output line, and returns its exit code.</summary>
    Task<int> RunAsync(ScriptRequest request, Action<string> onOutput, CancellationToken ct);
}

/// <summary>
/// Where the PowerShell programs are. Full paths are used so a same-named program in the working folder or
/// earlier on PATH is never started instead.
/// </summary>
public static class PowerShellPaths
{
    public static string Windows { get; } = Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe");

    /// <summary>
    /// PowerShell 7 in its standard install folder. A copy anywhere else is not used, because looking a program up
    /// by name lets whatever is first on the search path run with the administrator's sign-in.
    /// </summary>
    public static string Seven => FindSeven(ProgramFolders(), File.Exists)
        ?? throw new InvalidOperationException("PowerShell 7 was not found in Program Files. Install it with: winget install Microsoft.PowerShell");

    /// <summary>Only a folder on a drive letter is used: a network share or device path could serve someone else's pwsh.exe.</summary>
    public static string? FindSeven(IEnumerable<string> programFolders, Func<string, bool> exists) =>
        programFolders.Where(FolderSafety.IsLocalDrivePath).Select(folder => Path.Combine(folder, "PowerShell", "7", "pwsh.exe")).FirstOrDefault(exists);

    /// <summary>
    /// Program Files as Windows records it, not from an environment variable, which the person starting the app can
    /// set. The app ships for x64 only, so this is the 64-bit folder; it must be on a local fixed drive.
    /// </summary>
    public static IReadOnlyList<string> ProgramFolders() =>
        new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) }
            .Where(folder => FolderSafety.IsLocalDrivePath(folder) && new DriveInfo(Path.GetPathRoot(folder)!).DriveType == DriveType.Fixed).ToArray();

    /// <summary>Every PowerShell the app starts runs in the system folder, so nothing is picked up from wherever the app was started.</summary>
    public static string WorkingDirectory => Environment.SystemDirectory;
}

/// <summary>Files that are read whole into memory are size-checked first, so a huge or wrong file cannot exhaust it.</summary>
public static class BoundedFile
{
    public const long MaxJsonBytes = 64 * 1024 * 1024;

    public static string ReadAllText(string path, long maxBytes = MaxJsonBytes)
    {
        var length = new FileInfo(path).Length;
        if (length > maxBytes) throw new InvalidDataException($"{Path.GetFileName(path)} is {length / (1024 * 1024)} MB, which is too large to be a file this app reads.");
        return File.ReadAllText(path);
    }
}

/// <summary>The working folders an Exchange or Teams export uses under the temp folder.</summary>
public static class WorkingFolders
{
    public const string Prefix = "m365baseline-";
    private static readonly TimeSpan Abandoned = TimeSpan.FromDays(1);

    public static string Create()
    {
        var folder = Path.Combine(Path.GetTempPath(), Prefix + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        return folder;
    }

    /// <summary>
    /// Removes working folders an earlier run could not delete. Only folders this app named and that are over a day
    /// old are touched, so an export that is running now is left alone. Returns how many were removed.
    /// </summary>
    public static int RemoveAbandoned(string tempFolder, DateTime utcNow)
    {
        var removed = 0;
        try
        {
            foreach (var folder in Directory.EnumerateDirectories(tempFolder, Prefix + "*"))
            {
                var name = Path.GetFileName(folder)[Prefix.Length..];
                if (name.Length != 32 || !name.All(char.IsAsciiHexDigit)) continue;
                if (utcNow - Directory.GetLastWriteTimeUtc(folder) < Abandoned) continue;
                try { Directory.Delete(folder, true); removed++; }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* still held; the next start tries again */ }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* the temp folder itself cannot be listed */ }
        return removed;
    }
}

/// <summary>
/// Runs a script in a child PowerShell process. PowerShell 7 (pwsh) is the default; ScubaGear needs
/// Windows PowerShell 5.1. Canceling ends the whole process tree.
/// </summary>
public sealed class PowerShellRunner : IScriptRunner
{
    public async Task<int> RunAsync(ScriptRequest request, Action<string> onOutput, CancellationToken ct)
    {
        if (!File.Exists(request.ScriptPath)) throw new FileNotFoundException("A bundled script is missing from the installation.", request.ScriptPath);
        var start = StartInfo(request);
        using var process = new Process { StartInfo = start };
        void Forward(object _, DataReceivedEventArgs e) { if (!string.IsNullOrWhiteSpace(e.Data)) onOutput(e.Data); }
        process.OutputDataReceived += Forward;
        process.ErrorDataReceived += Forward;
        try { process.Start(); }
        catch (System.ComponentModel.Win32Exception ex)
        {
            throw new InvalidOperationException($"{start.FileName} could not be started. " +
                (request.WindowsPowerShell ? "Windows PowerShell 5.1 is required." : "Install PowerShell 7 (pwsh)."), ex);
        }
        process.StandardInput.Close(); // Nothing can answer a console prompt, so make one fail fast instead of hanging.
        process.BeginOutputReadLine();
        process.BeginErrorReadLine();
        try { await process.WaitForExitAsync(ct); }
        catch (OperationCanceledException)
        {
            try
            {
                process.Kill(entireProcessTree: true);
                await process.WaitForExitAsync(CancellationToken.None); // so its files are released before cleanup
            }
            catch (InvalidOperationException) { /* already exited */ }
            throw;
        }
        return process.ExitCode;
    }

    public static ProcessStartInfo StartInfo(ScriptRequest request)
    {
        var start = new ProcessStartInfo(request.WindowsPowerShell ? PowerShellPaths.Windows : PowerShellPaths.Seven)
        {
            UseShellExecute = false, CreateNoWindow = !request.Interactive, WorkingDirectory = PowerShellPaths.WorkingDirectory,
            RedirectStandardOutput = true, RedirectStandardError = true, RedirectStandardInput = true
        };
        foreach (var argument in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", request.ScriptPath }) start.ArgumentList.Add(argument);
        foreach (var (name, value) in request.Arguments)
        {
            start.ArgumentList.Add("-" + name);
            start.ArgumentList.Add(value);
        }
        return start;
    }
}

public static class ScriptModules
{
    public const string VersionScript = "Get-ModuleVersion.ps1";

    /// <summary>Returns the installed version of a PowerShell module, or null when it is not installed.</summary>
    public static async Task<string?> InstalledVersionAsync(IScriptRunner runner, string scriptDirectory, string module, bool windowsPowerShell, CancellationToken ct)
    {
        string? version = null;
        var request = new ScriptRequest(Path.Combine(scriptDirectory, VersionScript), [new("Name", module)], windowsPowerShell);
        var exit = await runner.RunAsync(request, line => { if (Version.TryParse(line.Trim(), out _)) version = line.Trim(); }, ct);
        return exit == 0 ? version : null;
    }
}
