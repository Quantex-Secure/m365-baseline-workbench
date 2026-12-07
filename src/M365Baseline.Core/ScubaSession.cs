using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;

namespace M365Baseline.Core;

/// <summary>
/// Keeps one Windows PowerShell process running the bundled session script. Each run is sent to it as one line
/// of JSON; the script answers with ScubaGear's output and then a marker line carrying the exit code. Because
/// the process stays alive, ScubaGear's sign-ins survive from one run to the next.
/// </summary>
public sealed class PowerShellScubaSession(string scriptDirectory) : IScubaSession
{
    private const string DonePrefix = "##M365BASELINE-DONE ";
    private Process? process;
    private Action<string>? output;
    // Chosen anew for each process and given only to the script, so a line in ScubaGear's output cannot end a run early.
    private string marker = "";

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
                if (TryReadDone(line, marker, out var code)) return code;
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

    /// <summary>A new random marker: 32 hexadecimal characters.</summary>
    public static string NewMarker() => Convert.ToHexString(RandomNumberGenerator.GetBytes(16));

    /// <summary>True when the line is the end-of-run line for this session's marker, with the run's exit code.</summary>
    public static bool TryReadDone(string line, string marker, out int code)
    {
        code = 0;
        var prefix = DonePrefix + marker + " ";
        if (marker.Length == 0 || !line.StartsWith(prefix, StringComparison.Ordinal) || !line.EndsWith("##", StringComparison.Ordinal) || line.Length < prefix.Length + 3) return false;
        return int.TryParse(line.AsSpan(prefix.Length, line.Length - prefix.Length - 2), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out code);
    }

    public static ProcessStartInfo StartInfo(string script, string marker)
    {
        // A visible console is required: Microsoft's sign-in windows attach to it.
        var start = new ProcessStartInfo(PowerShellPaths.Windows)
        {
            UseShellExecute = false, CreateNoWindow = false, WorkingDirectory = PowerShellPaths.WorkingDirectory,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true
        };
        foreach (var argument in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", script, "-Marker", marker }) start.ArgumentList.Add(argument);
        return start;
    }

    private Process Start()
    {
        if (process is { HasExited: false }) return process;
        Close();
        var script = Path.Combine(scriptDirectory, ScubaCatalog.SessionScript);
        if (!File.Exists(script)) throw new FileNotFoundException("A bundled script is missing from the installation.", script);
        var chosen = NewMarker();
        var started = new Process { StartInfo = StartInfo(script, chosen) };
        started.ErrorDataReceived += (_, e) => { if (!string.IsNullOrWhiteSpace(e.Data)) output?.Invoke(e.Data); };
        try { started.Start(); }
        catch (System.ComponentModel.Win32Exception ex)
        {
            started.Dispose();
            throw new InvalidOperationException("Windows PowerShell 5.1 could not be started. ScubaGear requires it.", ex);
        }
        started.BeginErrorReadLine();
        marker = chosen;
        return process = started;
    }

    public void Close()
    {
        if (process is null) return;
        try { if (!process.HasExited) process.Kill(entireProcessTree: true); }
        catch (InvalidOperationException) { /* already exited */ }
        process.Dispose();
        process = null;
        marker = "";
    }

    public void Dispose() => Close();
}
