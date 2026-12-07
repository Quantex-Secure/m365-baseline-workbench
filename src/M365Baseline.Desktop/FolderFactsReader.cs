using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

// This file is also compiled into the installer's custom action (.NET Framework), so it uses nothing beyond the BCL.

/// <summary>Reads the owner and permissions of a file or folder into <see cref="FolderFacts"/>.</summary>
public static class FolderFactsReader
{
    /// <summary>Reads one file or folder. Throws when it does not exist or its permissions cannot be read.</summary>
    public static FolderFacts Read(string path)
    {
        // Attributes are read from the path itself, so a link is seen as a link rather than as what it points to.
        var attributes = File.GetAttributes(path);
        var isDirectory = (attributes & FileAttributes.Directory) != 0;
        if ((attributes & FileAttributes.ReparsePoint) != 0) return FolderFacts.Existing(path, isDirectory, true, "", new AccessEntry[0]);
        const AccessControlSections sections = AccessControlSections.Owner | AccessControlSections.Access;
        FileSystemSecurity security = isDirectory ? new DirectoryInfo(path).GetAccessControl(sections) : new FileInfo(path).GetAccessControl(sections);
        var descriptor = new RawSecurityDescriptor(security.GetSecurityDescriptorBinaryForm(), 0);
        return FolderFacts.Existing(path, isDirectory, false, descriptor.Owner?.Value ?? "", Entries(descriptor.DiscretionaryAcl));
    }

    /// <summary>The same, but a path that does not exist is reported as missing instead of throwing.</summary>
    public static FolderFacts ReadOrMissing(string path)
    {
        try { return Read(path); }
        catch (Exception ex) when (ex is FileNotFoundException or DirectoryNotFoundException) { return FolderFacts.Missing(path); }
    }

    /// <summary>The account name for a SID, or the SID itself when it has no name here.</summary>
    public static string Name(string sid)
    {
        try { return new SecurityIdentifier(sid).Translate(typeof(NTAccount)).Value; }
        catch (Exception ex) when (ex is IdentityNotMappedException or ArgumentException or SystemException) { return sid; }
    }

    // No permission list at all lets everyone do everything.
    private static IReadOnlyList<AccessEntry> Entries(RawAcl? acl) =>
        acl is null
            ? new[] { new AccessEntry(FolderSafety.EveryoneSid, true, 0x10000000, false) }
            : acl.Cast<GenericAce>().Select(Entry).ToArray();

    private static AccessEntry Entry(GenericAce ace) => ace is QualifiedAce qualified
        ? new AccessEntry(qualified.SecurityIdentifier.Value, qualified.AceQualifier == AceQualifier.AccessAllowed, qualified.AccessMask,
            (qualified.AceFlags & AceFlags.InheritOnly) != 0)
        : throw new InvalidOperationException($"A permission entry of type {ace.AceType} could not be read.");
}
