namespace M365Baseline.Core;

// This file is also compiled into the installer's custom action (.NET Framework), so it uses nothing beyond the BCL
// and no language feature that needs a newer runtime.

/// <summary>One entry of a permission list, reduced to what decides who can change a file or folder.</summary>
public sealed class AccessEntry
{
    public AccessEntry(string sid, bool allow, int mask, bool inheritOnly)
    {
        Sid = sid; Allow = allow; Mask = mask; InheritOnly = inheritOnly;
    }

    public string Sid { get; }
    public bool Allow { get; }
    public int Mask { get; }
    /// <summary>Applies only to what is created inside the folder, not to the folder itself.</summary>
    public bool InheritOnly { get; }
}

/// <summary>What was read about one file or folder: whether it exists, whether it is a link, its owner and its permissions.</summary>
public sealed class FolderFacts
{
    private FolderFacts(string path, bool exists, bool isDirectory, bool isLink, string ownerSid, IReadOnlyList<AccessEntry> entries)
    {
        Path = path; Exists = exists; IsDirectory = isDirectory; IsLink = isLink; OwnerSid = ownerSid; Entries = entries;
    }

    public string Path { get; }
    public bool Exists { get; }
    public bool IsDirectory { get; }
    /// <summary>A junction, symbolic link or mount point: the path leads somewhere else.</summary>
    public bool IsLink { get; }
    public string OwnerSid { get; }
    public IReadOnlyList<AccessEntry> Entries { get; }

    public static FolderFacts Missing(string path) => new(path, false, false, false, "", new AccessEntry[0]);

    public static FolderFacts Existing(string path, bool isDirectory, bool isLink, string ownerSid, IReadOnlyList<AccessEntry> entries) =>
        new(path, true, isDirectory, isLink, ownerSid, entries);
}

/// <summary>The install folder as the installer finds it, with every folder above it.</summary>
public sealed class InstallTarget
{
    public InstallTarget(FolderFacts folder, bool folderEmpty, string previousFolder, bool fixedDrive, IReadOnlyList<FolderFacts> ancestors)
    {
        Folder = folder; FolderEmpty = folderEmpty; PreviousFolder = previousFolder; FixedDrive = fixedDrive; Ancestors = ancestors;
    }

    public FolderFacts Folder { get; }
    public bool FolderEmpty { get; }
    /// <summary>Where this app was installed before, or empty. Only that folder may already hold files.</summary>
    public string PreviousFolder { get; }
    public bool FixedDrive { get; }
    /// <summary>The parent first, the drive root last.</summary>
    public IReadOnlyList<FolderFacts> Ancestors { get; }
}

/// <summary>
/// Decides whether someone other than an administrator can change, replace or redirect the folder the app runs from.
/// The app starts the scripts in that folder with an administrator's sign-in, so anyone who can change them can act
/// as that administrator. Only SYSTEM, Administrators and TrustedInstaller are trusted.
/// </summary>
public static class FolderSafety
{
    public const string SystemSid = "S-1-5-18";
    public const string AdministratorsSid = "S-1-5-32-544";
    public const string TrustedInstallerSid = "S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464";
    public const string EveryoneSid = "S-1-1-0";

    // CREATOR OWNER and CREATOR GROUP are replaced when inherited; OWNER RIGHTS stands for the owner, who is checked separately.
    private static readonly string[] Placeholders = { "S-1-3-0", "S-1-3-1", "S-1-3-4" };

    // Access mask bits as Windows defines them. On a folder, WriteData adds files and AppendData adds subfolders.
    public const int WriteData = 0x2, AddSubfolder = 0x4, DeleteChild = 0x40, Delete = 0x10000, ChangePermissions = 0x40000, TakeOwnership = 0x80000;
    private const int GenericAll = 0x10000000, GenericWrite = 0x40000000;

    /// <summary>Rights that let the holder change, replace or remove a file or folder, or what is in it.</summary>
    public const int ChangeRights = WriteData | AddSubfolder | DeleteChild | Delete | ChangePermissions | TakeOwnership;

    public static bool IsTrusted(string sid) =>
        string.Equals(sid, SystemSid, StringComparison.OrdinalIgnoreCase) || string.Equals(sid, AdministratorsSid, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(sid, TrustedInstallerSid, StringComparison.OrdinalIgnoreCase);

    /// <summary>A full path on a drive letter (D:\...). UNC paths, device paths (\\?\, \\.\) and relative paths are not.</summary>
    public static bool IsLocalDrivePath(string path) =>
        path.Length >= 3 && ((path[0] >= 'A' && path[0] <= 'Z') || (path[0] >= 'a' && path[0] <= 'z')) && path[1] == ':' && path[2] == '\\';

    /// <summary>
    /// The principals other than SYSTEM, Administrators and TrustedInstaller that hold any of <paramref name="rights"/>
    /// on the object itself. Deny entries are not subtracted, so a grant is reported even where a deny may cancel it.
    /// </summary>
    public static IReadOnlyList<string> Holders(FolderFacts facts, int rights) =>
        facts.Entries.Where(entry => entry.Allow && !entry.InheritOnly && (Expand(entry.Mask) & rights) != 0 && !IsTrusted(entry.Sid) && !IsPlaceholder(entry.Sid))
            .Select(entry => entry.Sid).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

    /// <summary>Why a file or folder is not limited to administrators: its owner, and who else can change it. Empty when it is.</summary>
    public static IReadOnlyList<string> ChangeProblems(FolderFacts facts, Func<string, string> name)
    {
        var problems = new List<string>();
        if (!IsTrusted(facts.OwnerSid)) problems.Add($"owned by {OwnerName(facts, name)}");
        problems.AddRange(Holders(facts, ChangeRights).Select(sid => $"{name(sid)} can change it"));
        return problems;
    }

    /// <summary>
    /// Why the installer must not install into this folder, or null when it may. Checked before anything is written,
    /// at a fresh install, an upgrade and a repair alike.
    /// </summary>
    public static string? InstallRefusal(InstallTarget target, Func<string, string> name)
    {
        var folder = target.Folder;
        if (!IsLocalDrivePath(folder.Path) || !target.FixedDrive)
            return $"{folder.Path} is not on a local drive. Choose a folder on a drive of this computer (for example D:\\Apps\\<app name>) and run the installer again.";
        if (target.Ancestors.Count == 0) return $"{folder.Path} is a drive, not a folder. Choose a folder of its own and run the installer again.";
        return PathRefusal(target) ?? FolderRefusal(target, name) ?? AncestorRefusals(target, name);
    }

    /// <summary>A missing folder, a file or a link on the way down from the drive root; the highest is reported.</summary>
    private static string? PathRefusal(InstallTarget target)
    {
        foreach (var above in target.Ancestors.Reverse())
        {
            if (!above.Exists) return $"{above.Path} does not exist. Create it, limit changes to it to administrators, and run the installer again.";
            if (!above.IsDirectory) return $"{above.Path} is a file, not a folder. Choose another folder and run the installer again.";
            if (above.IsLink) return Link(above.Path);
        }
        return null;
    }

    private static string? FolderRefusal(InstallTarget target, Func<string, string> name)
    {
        var folder = target.Folder;
        if (!folder.Exists) return null;
        if (!folder.IsDirectory) return $"{folder.Path} is a file, not a folder. Choose another folder and run the installer again.";
        if (folder.IsLink) return Link(folder.Path);
        if (!IsTrusted(folder.OwnerSid))
            return $"{folder.Path} already exists and is owned by {OwnerName(folder, name)}, not by Administrators or SYSTEM. Its owner could change its permissions after installation. " +
                "Delete the folder, or choose another, and run the installer again.";
        var writers = Holders(folder, ChangeRights);
        if (writers.Count > 0)
            return $"{folder.Path} already exists and {Names(writers, name)} can change what is in it, so they could add their own files before installation finishes. " +
                "Delete the folder, or choose another, and run the installer again.";
        if (!target.FolderEmpty && !SamePath(folder.Path, target.PreviousFolder))
            return $"{folder.Path} already exists and is not empty. Choose a new or empty folder and run the installer again.";
        return null;
    }

    /// <summary>
    /// Whoever can create and remove folders in the parent could rename the app's folder away and put their own in
    /// its place; further up, the same holds for each folder on the way down. Changing permissions or owning a folder
    /// gives any of that.
    /// </summary>
    private static string? AncestorRefusals(InstallTarget target, Func<string, string> name)
    {
        for (var i = 0; i < target.Ancestors.Count; i++)
        {
            var above = target.Ancestors[i];
            var below = i == 0 ? target.Folder : target.Ancestors[i - 1];
            var refusal = AncestorRefusal(above, below, i == 0, name);
            if (refusal is not null) return refusal;
        }
        return null;
    }

    private static string? AncestorRefusal(FolderFacts above, FolderFacts below, bool isParent, Func<string, string> name)
    {
        if (!IsTrusted(above.OwnerSid))
            return $"{above.Path} is owned by {OwnerName(above, name)}, who could change its permissions and replace the app's folder with their own. " + Remedy(above.Path);
        var managers = Holders(above, ChangePermissions | TakeOwnership);
        if (managers.Count > 0)
            return $"{Names(managers, name)} can change the permissions of {above.Path}, and with that replace the app's folder with their own. " + Remedy(above.Path);
        var swappers = isParent ? Holders(above, AddSubfolder | DeleteChild) : Swappers(above, below);
        if (swappers.Count > 0)
            return $"{Names(swappers, name)} can create, rename or delete folders in {above.Path}, so they could replace the app's folder with their own. " + Remedy(above.Path);
        return null;
    }

    /// <summary>Above the parent, a folder can be swapped only by someone who can both remove it and create one in its place.</summary>
    private static IReadOnlyList<string> Swappers(FolderFacts above, FolderFacts below)
    {
        var create = Holders(above, AddSubfolder);
        if (create.Count == 0) return create;
        var remove = Holders(above, DeleteChild).Concat(below.Exists ? Holders(below, Delete) : new string[0]).ToArray();
        return remove.Length == 0 ? new string[0] : create.Concat(remove).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    private static string Remedy(string path) =>
        $"Choose a folder where only administrators can do that (Program Files is one), or limit {path} to administrators, and run the installer again.";

    private static string Link(string path) =>
        $"{path} is a link to another location (a junction, symbolic link or mounted folder). Choose a folder whose path has no links and run the installer again.";

    /// <summary>GENERIC_ALL and GENERIC_WRITE in an entry mean what the file system maps them to.</summary>
    private static int Expand(int mask) =>
        (mask & GenericAll) != 0 ? ~0 : (mask & GenericWrite) != 0 ? mask | WriteData | AddSubfolder : mask;

    private static bool IsPlaceholder(string sid) => Placeholders.Contains(sid, StringComparer.OrdinalIgnoreCase);

    private static string OwnerName(FolderFacts facts, Func<string, string> name) => facts.OwnerSid.Length == 0 ? "an unknown account" : name(facts.OwnerSid);

    private static string Names(IEnumerable<string> sids, Func<string, string> name) => string.Join(", ", sids.Select(name));

    private static bool SamePath(string a, string b) =>
        b.Length > 0 && string.Equals(a.TrimEnd('\\'), b.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);
}
