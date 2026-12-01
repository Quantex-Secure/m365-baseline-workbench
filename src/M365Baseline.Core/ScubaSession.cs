using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace M365Baseline.Core;

/// <summary>
/// Keeps one Windows PowerShell process running the bundled session script. Each run is sent to it as one line
/// of JSON; the script answers with ScubaGear's output and then a marker line carrying the exit code. Because
/// the process stays alive, ScubaGear's sign-ins survive from one run to the next.
/// </summary>
public sealed class PowerShellScubaSession(string scriptDirectory) : IScubaSession
{
    private static readonly Regex Done = new(@"\A##M365BASELINE-DONE (-?\d+)##\z", RegexOptions.Compiled);
    private Process? process;
    private Action<string>? output;

    public bool Open => process is { HasExited: false };

    public async Task<int> RunAsync(IReadOnlyCollection<string> products, string environment, string outPath, Action<string> onOutput, CancellationToken ct)
    {
        var host = Start();
        output = onOutput;
        try
        {
            // Values were validated by the caller and are validated again by the script; they travel as data, never as script text.
            await host.StandardInput.WriteLineAsync(JsonSerializer.Serialize(new { products, environment, outPath }).AsMemory(), ct);
            await host.StandardInput.FlushAsync(ct);
            while (await host.StandardOutput.ReadLineAsync(ct) is { } line)
            {
                if (Done.Match(line) is { Success: true } done) return int.Parse(done.Groups[1].Value);
                if (!string.IsNullOrWhiteSpace(line)) onOutput(line);
            }
            Close(); // The script ended without answering, so its sign-ins are gone too.
            return -1;
        }
        catch (OperationCanceledException)
        {
            Close(); // A run cannot be stopped halfway without ending the session.
            throw;
        }
        catch (IOException)
        {
            Close();
            return -1;
        }
        finally { output = null; }
    }

    private Process Start()
    {
        if (process is { HasExited: false }) return process;
        Close();
        var script = Path.Combine(scriptDirectory, ScubaCatalog.SessionScript);
        if (!File.Exists(script)) throw new FileNotFoundException("A bundled script is missing from the installation.", script);
        // A visible console is required: Microsoft's sign-in windows attach to it.
        var start = new ProcessStartInfo(PowerShellPaths.Windows)
        {
            UseShellExecute = false, CreateNoWindow = false,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true
        };
        foreach (var argument in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", script }) start.ArgumentList.Add(argument);
        var started = new Process { StartInfo = start };
        started.ErrorDataReceived += (_, e) => { if (!string.IsNullOrWhiteSpace(e.Data)) output?.Invoke(e.Data); };
        try { started.Start(); }
        catch (System.ComponentModel.Win32Exception ex)
        {
            started.Dispose();
            throw new InvalidOperationException("Windows PowerShell 5.1 could not be started. ScubaGear requires it.", ex);
        }
        started.BeginErrorReadLine();
        return process = started;
    }

    public void Close()
    {
        if (process is null) return;
        try { if (!process.HasExited) process.Kill(entireProcessTree: true); }
        catch (InvalidOperationException) { /* already exited */ }
        process.Dispose();
        process = null;
    }

    public void Dispose() => Close();
}
