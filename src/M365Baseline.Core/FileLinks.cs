using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace M365Baseline.Core;

/// <summary>
/// Tells a link apart from other reparse points. Junctions, symbolic links and mount points lead to another location
/// (their tag is a "name surrogate"); a OneDrive or other cloud placeholder is a reparse point too, but is the file
/// itself, and must not be refused.
/// </summary>
public static class FileLinks
{
    private const uint NameSurrogate = 0x20000000;

    /// <summary>True for a reparse tag that names another location: junctions, mount points and symbolic links of any kind.</summary>
    public static bool IsRedirectTag(uint tag) => (tag & NameSurrogate) != 0;

    /// <summary>True when the path itself is a link. A path that does not exist is not one. Throws when the tag cannot be read.</summary>
    public static bool IsLink(string path)
    {
        FileAttributes attributes;
        try { attributes = File.GetAttributes(path); }
        catch (Exception ex) when (ex is FileNotFoundException or DirectoryNotFoundException) { return false; }
        return (attributes & FileAttributes.ReparsePoint) != 0 && IsRedirectTag(ReparseTag(path));
    }

    // The directory entry is read, not the file, so the link is never followed and a placeholder is never downloaded.
    private static uint ReparseTag(string path)
    {
        using var handle = FindFirstFileW(Path.TrimEndingDirectorySeparator(path), out var data);
        if (handle.IsInvalid) throw new IOException($"{path} could not be examined: {new Win32Exception(Marshal.GetLastWin32Error()).Message}");
        return data.Reserved0;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct FindData
    {
        public uint Attributes;
        public uint CreatedLow, CreatedHigh, AccessedLow, AccessedHigh, WrittenLow, WrittenHigh; // FILETIMEs, 4-byte aligned
        public uint SizeHigh, SizeLow, Reserved0, Reserved1;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string FileName;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string AlternateName;
    }

    private sealed class FindHandle() : SafeHandleZeroOrMinusOneIsInvalid(true)
    {
        protected override bool ReleaseHandle() => FindClose(handle);
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
    private static extern FindHandle FindFirstFileW(string fileName, out FindData data);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool FindClose(IntPtr handle);
}
