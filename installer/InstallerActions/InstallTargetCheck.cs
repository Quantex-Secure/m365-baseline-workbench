using System.IO;
using M365Baseline.Core;
using M365Baseline.Desktop;

namespace M365Baseline.InstallerActions;

/// <summary>Reads the install folder and every folder above it, and decides with <see cref="FolderSafety"/> whether to install there.</summary>
public static class InstallTargetCheck
{
    /// <summary>Why not to install into <paramref name="installFolder"/>, or null when it is safe. Throws when it cannot be checked.</summary>
    public static string? Refusal(string installFolder, string previousFolder)
    {
        var path = Path.GetFullPath(installFolder);
        var root = Path.GetPathRoot(path) ?? "";
        if (path.Length > root.Length) path = path.TrimEnd(Path.DirectorySeparatorChar);
        var fixedDrive = FolderSafety.IsLocalDrivePath(path) && new DriveInfo(root).DriveType == DriveType.Fixed;
        if (!fixedDrive) return FolderSafety.InstallRefusal(new InstallTarget(FolderFacts.Missing(path), true, previousFolder, false, new FolderFacts[0]), FolderFactsReader.Name);
        // From the drive root down; nothing below a missing folder or a link is read, so no link is ever followed.
        var paths = Ancestors(path).ToArray();
        var ancestors = new FolderFacts[paths.Length];
        var blocked = false;
        for (var i = paths.Length - 1; i >= 0; i--)
        {
            ancestors[i] = blocked ? FolderFacts.Missing(paths[i]) : FolderFactsReader.ReadOrMissing(paths[i]);
            blocked |= !ancestors[i].Exists || !ancestors[i].IsDirectory || ancestors[i].IsLink;
        }
        var folder = blocked ? FolderFacts.Missing(path) : FolderFactsReader.ReadOrMissing(path);
        var empty = !folder.Exists || !folder.IsDirectory || folder.IsLink || !Directory.EnumerateFileSystemEntries(path).Any();
        return FolderSafety.InstallRefusal(new InstallTarget(folder, empty, previousFolder, fixedDrive, ancestors), FolderFactsReader.Name);
    }

    /// <summary>The refusal when the check itself failed: an install that cannot be checked does not go ahead.</summary>
    public static string Unchecked(string installFolder, Exception error) =>
        $"The permissions of {installFolder} and the folders above it could not be checked ({error.Message}), so nothing was installed. " +
        "Run the installer as an administrator, or choose another folder, and try again.";

    /// <summary>
    /// The text as a Windows Installer formatted string that shows it unchanged: the error action formats its message,
    /// so a [ ] { } in a folder or account name would otherwise be read as a property reference or a group.
    /// </summary>
    public static string Formatted(string text)
    {
        var escaped = new System.Text.StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (c is '[' or ']' or '{' or '}') escaped.Append("[\\").Append(c).Append(']');
            else escaped.Append(c);
        }
        return escaped.ToString();
    }

    private static IEnumerable<string> Ancestors(string path)
    {
        for (var parent = Directory.GetParent(path); parent is not null; parent = parent.Parent) yield return parent.FullName;
    }
}
