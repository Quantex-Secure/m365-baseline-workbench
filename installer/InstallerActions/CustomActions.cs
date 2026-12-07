using System.ComponentModel;
using System.IO;
using M365Baseline.Core;
using WixToolset.Dtf.WindowsInstaller;

namespace M365Baseline.InstallerActions;

/// <summary>The installer's custom actions. Package.wxs says when each runs.</summary>
public static class CustomActions
{
    /// <summary>
    /// Immediate, before anything is written. Sets InstallFolderSafe when the install folder may be used, or
    /// InstallFolderRefusal to the reason it may not. The RefuseUnsafeFolder action that follows stops the install
    /// unless InstallFolderSafe is set, so a check that fails in an unexpected way stops it too.
    /// </summary>
    [CustomAction]
    public static ActionResult CheckInstallFolder(Session session)
    {
        // Nothing set before this point may answer for the check.
        session["InstallFolderSafe"] = "";
        session["InstallFolderRefusal"] = "";
        var folder = session["INSTALLFOLDER"];
        string? refusal;
        try { refusal = InstallTargetCheck.Refusal(folder, PreviousFolder()); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException or InvalidOperationException or Win32Exception
            or System.Security.SecurityException)
        {
            refusal = InstallTargetCheck.Unchecked(folder, ex);
        }
        if (refusal is null)
        {
            session["InstallFolderSafe"] = "1";
            session.Log($"Install folder check: {folder} may be used.");
        }
        else
        {
            // RefuseUnsafeFolder shows this through a formatted string, so it is escaped to appear exactly as written.
            session["InstallFolderRefusal"] = InstallTargetCheck.Formatted(refusal);
            session.Log($"Install folder check: {folder} refused. {refusal}");
        }
        return ActionResult.Success;
    }

    /// <summary>
    /// Where this app is installed now, read from the registry value only administrators can write. Not taken from a
    /// property: one given on the command line would stand whenever the registry has no value, as at a first install.
    /// </summary>
    private static string PreviousFolder()
    {
        using var machine = Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, Microsoft.Win32.RegistryView.Registry64);
        using var key = machine.OpenSubKey(@"Software\M365BaselineWorkbench");
        return key?.GetValue("InstallFolder") as string ?? "";
    }

    /// <summary>
    /// Deferred, as SYSTEM, after the files are installed. Makes Administrators the owner of the install folder and
    /// everything in it, and makes everything in it inherit only the folder's own permissions.
    /// </summary>
    [CustomAction]
    public static ActionResult SecureInstallFolder(Session session)
    {
        var folder = session["CustomActionData"];
        try
        {
            var count = InstallFolderLock.Apply(folder, FolderSafety.AdministratorsSid);
            session.Log($"Install folder lock: {folder} and {count} file(s) and folder(s) in it are owned by Administrators and inherit only its permissions.");
            return ActionResult.Success;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException or Win32Exception)
        {
            var message = $"The permissions of {folder} could not be limited to administrators, so the installation was undone. {ex.Message}";
            session.Log("Install folder lock: " + message);
            using var record = new Record(1) { FormatString = "[1]" };
            record.SetString(1, message);
            session.Message(InstallMessage.Error, record);
            return ActionResult.Failure;
        }
    }
}
