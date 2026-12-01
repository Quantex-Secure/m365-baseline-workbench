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

    /// <summary>PowerShell 7 in its standard install folder, or the bare name when it was installed some other way.</summary>
    public static string Seven
    {
        get
        {
            var standard = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "PowerShell", "7", "pwsh.exe");
            return File.Exists(standard) ? standard : "pwsh.exe";
        }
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
        var start = new ProcessStartInfo(request.WindowsPowerShell ? PowerShellPaths.Windows : PowerShellPaths.Seven)
        {
            UseShellExecute = false, CreateNoWindow = !request.Interactive,
            RedirectStandardOutput = true, RedirectStandardError = true, RedirectStandardInput = true
        };
        foreach (var argument in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", request.ScriptPath }) start.ArgumentList.Add(argument);
        foreach (var (name, value) in request.Arguments)
        {
            start.ArgumentList.Add("-" + name);
            start.ArgumentList.Add(value);
        }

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
