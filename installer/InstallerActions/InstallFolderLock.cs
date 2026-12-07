using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;

namespace M365Baseline.InstallerActions;

/// <summary>
/// After the files are installed: gives the install folder and everything in it one owner, and makes everything in it
/// take its permissions only from the folder's own. Nothing then keeps an owner or permissions from before the
/// install, such as those of someone who created the folder or a subfolder first.
/// </summary>
public static class InstallFolderLock
{
    private const int FileObject = 1;
    private const int OwnerInformation = 0x1, DaclInformation = 0x4, UnprotectedDacl = 0x20000000;

    /// <summary>Applies the owner and inheritance. Returns how many files and folders inside were reset. Changes nothing if it finds a link.</summary>
    public static int Apply(string folder, string ownerSid)
    {
        var root = Path.GetFullPath(folder).TrimEnd(Path.DirectorySeparatorChar);
        if (IsLink(root)) throw new IOException($"{root} is a link to another location, so its permissions were not changed.");
        var items = Contents(root);
        var owner = Binary(new SecurityIdentifier(ownerSid));
        var inheritedOnly = Binary(new RawAcl(GenericAcl.AclRevision, 0));
        Set(root, OwnerInformation, owner, null);
        // Parents before children; an empty list that is not protected leaves only what the parent passes down.
        foreach (var item in items) Set(item, OwnerInformation | DaclInformation | UnprotectedDacl, owner, inheritedOnly);
        return items.Count;
    }

    /// <summary>Every file and folder below <paramref name="root"/>, parents first. The app installs no links, so one found here is refused.</summary>
    private static List<string> Contents(string root)
    {
        var items = new List<string>();
        var pending = new Queue<string>(new[] { root });
        while (pending.Count > 0)
        {
            foreach (var entry in new DirectoryInfo(pending.Dequeue()).EnumerateFileSystemInfos())
            {
                if ((entry.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new IOException($"{entry.FullName} is a link to another location. The app installs no links, so the folder's permissions were not changed.");
                items.Add(entry.FullName);
                if ((entry.Attributes & FileAttributes.Directory) != 0) pending.Enqueue(entry.FullName);
            }
        }
        return items;
    }

    private static bool IsLink(string path) => (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0;

    private static void Set(string path, int information, byte[] owner, byte[]? dacl)
    {
        var error = SetNamedSecurityInfoW(path, FileObject, information, owner, null, dacl, null);
        if (error != 0) throw new IOException($"The owner and permissions of {path} could not be set: {new Win32Exception(error).Message}");
    }

    private static byte[] Binary(SecurityIdentifier sid)
    {
        var bytes = new byte[sid.BinaryLength];
        sid.GetBinaryForm(bytes, 0);
        return bytes;
    }

    private static byte[] Binary(RawAcl acl)
    {
        var bytes = new byte[acl.BinaryLength];
        acl.GetBinaryForm(bytes, 0);
        return bytes;
    }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int SetNamedSecurityInfoW(string objectName, int objectType, int securityInfo, byte[]? owner, byte[]? group, byte[]? dacl, byte[]? sacl);
}
