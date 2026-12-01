using System.IO;
using System.Security.Cryptography;
using System.Text.Json;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

/// <summary>How the Compare page signs ScubaGear in. The thumbprint identifies a certificate; it is not the key.</summary>
public sealed record ScubaSignIn(bool UseCertificate, string AppId, string Thumbprint, string Organization);

/// <summary>Small per-user choices that are not connection details.</summary>
public sealed record Preferences(bool MysteryMode);

/// <summary>Saves connection details for the current Windows user, protected with DPAPI. No secrets are stored here.</summary>
public sealed class ConnectionStore(string? directory = null)
{
    public string DirectoryPath { get; } = directory ?? Path.Combine(AppFolders.Root, "Connections");

    public GraphConnection? Load() => Read<GraphConnection>("graph.dat");
    public void Save(GraphConnection connection) => Write("graph.dat", connection);
    /// <summary>The target tenant and write app registration used only by the Restore page.</summary>
    public GraphConnection? LoadRestore() => Read<GraphConnection>("restore.dat");
    public void SaveRestore(GraphConnection connection) => Write("restore.dat", connection);
    public ScubaSignIn? LoadScuba() => Read<ScubaSignIn>("scuba.dat");
    public void Save(ScubaSignIn signIn) => Write("scuba.dat", signIn);
    public Preferences? LoadPreferences() => Read<Preferences>("preferences.dat");
    public void Save(Preferences preferences) => Write("preferences.dat", preferences);

    private T? Read<T>(string name) where T : class
    {
        var path = Path.Combine(DirectoryPath, name);
        if (!File.Exists(path)) return null;
        byte[]? clear = null;
        try
        {
            clear = ProtectedData.Unprotect(File.ReadAllBytes(path), null, DataProtectionScope.CurrentUser);
            return JsonSerializer.Deserialize<T>(clear) ?? throw new InvalidDataException("Saved details are empty.");
        }
        catch (Exception ex) when (ex is CryptographicException or JsonException or IOException or UnauthorizedAccessException)
        {
            throw new InvalidDataException("The saved details could not be read for this Windows user. Enter them again and save.", ex);
        }
        finally { if (clear is not null) CryptographicOperations.ZeroMemory(clear); }
    }

    private void Write<T>(string name, T value)
    {
        var path = Path.Combine(DirectoryPath, name);
        Directory.CreateDirectory(DirectoryPath);
        var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllBytes(temporary, ProtectedData.Protect(JsonSerializer.SerializeToUtf8Bytes(value), null, DataProtectionScope.CurrentUser));
            File.Move(temporary, path, true);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }
}

public static class AppFolders
{
    public static string Root => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "M365Baseline");

    /// <summary>Default place offered for backups and ScubaGear output. Created on demand.</summary>
    public static string Output(string name)
    {
        var folder = Path.Combine(Root, name);
        Directory.CreateDirectory(folder);
        return folder;
    }
}
