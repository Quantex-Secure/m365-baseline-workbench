using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;
using M365Baseline.Core;
using M365Baseline.Desktop;
using M365Baseline.InstallerActions;
using Xunit;

namespace M365Baseline.Tests;

/// <summary>The install folder: the installer's check and lock, and the app's own start-up check.</summary>
public sealed class InstallFolderTests
{
    private const string Users = "S-1-5-32-545", AuthenticatedUsers = "S-1-5-11", CreatorOwner = "S-1-3-0", AppPackages = "S-1-15-2-1", SomeUser = "S-1-5-21-1-2-3-1001";
    private const int FullControl = 0x1F01FF, Modify = 0x1301BF, ReadAndExecute = 0x1200A9, CreateFolders = 0x4, GenericWrite = 0x40000000;
    private const string Target = @"D:\Apps\M365 Baseline Workbench";

    private static AccessEntry Allow(string sid, int mask, bool inheritOnly = false) => new(sid, true, mask, inheritOnly);
    private static FolderFacts Folder(string path, string owner, params AccessEntry[] entries) => FolderFacts.Existing(path, true, false, owner, entries);
    private static string Name(string sid) => sid;

    private static readonly AccessEntry[] AdminsOnly =
        [Allow(FolderSafety.SystemSid, FullControl), Allow(FolderSafety.AdministratorsSid, FullControl), Allow(Users, ReadAndExecute)];

    // A data drive as Windows formats it: everyone may create folders in the root, and gets Modify on what they create.
    private static FolderFacts DataDriveRoot() => Folder(@"D:\", FolderSafety.AdministratorsSid,
        [.. AdminsOnly, Allow(AuthenticatedUsers, CreateFolders), Allow(AuthenticatedUsers, Modify, inheritOnly: true), Allow(CreatorOwner, FullControl, inheritOnly: true)]);

    private static string? Refusal(FolderFacts folder, params FolderFacts[] ancestors) =>
        FolderSafety.InstallRefusal(new InstallTarget(folder, folderEmpty: true, previousFolder: "", fixedDrive: true, ancestors), Name);

    [Fact]
    public void Installer_AcceptsProgramFiles_AndAnAdministratorOnlyFolderOnADataDrive()
    {
        var driveC = Folder(@"C:\", FolderSafety.TrustedInstallerSid,
            [.. AdminsOnly, Allow(AuthenticatedUsers, CreateFolders), Allow(AuthenticatedUsers, Modify, inheritOnly: true), Allow(CreatorOwner, FullControl, inheritOnly: true)]);
        var programFiles = Folder(@"C:\Program Files", FolderSafety.TrustedInstallerSid,
            Allow(FolderSafety.TrustedInstallerSid, FullControl), Allow(FolderSafety.SystemSid, Modify), Allow(FolderSafety.AdministratorsSid, Modify),
            Allow(Users, ReadAndExecute), Allow(CreatorOwner, FullControl, inheritOnly: true), Allow(AppPackages, ReadAndExecute));

        Assert.Null(Refusal(FolderFacts.Missing(@"C:\Program Files\M365 Baseline Workbench"), programFiles, driveC));
        // D:\Apps made by an administrator and limited to administrators; the root still lets everyone create folders.
        Assert.Null(Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", FolderSafety.AdministratorsSid, AdminsOnly), DataDriveRoot()));
    }

    [Fact]
    public void Installer_RefusesAParentOrdinaryUsersCanCreateRenameOrDeleteFoldersIn()
    {
        // D:\Apps inherits the root's Modify for Authenticated Users: they could rename the app's folder away and make their own.
        var inherited = Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(AuthenticatedUsers, Modify)]);
        Assert.Contains(@"can create, rename or delete folders in D:\Apps", Refusal(FolderFacts.Missing(Target), inherited, DataDriveRoot()));
        // Delete-child alone is enough in the parent; so is GENERIC_WRITE (create folders), and so is installing straight into the root.
        Assert.NotNull(Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, 0x40)]), DataDriveRoot()));
        Assert.NotNull(Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, GenericWrite)]), DataDriveRoot()));
        Assert.Contains(@"in D:\", Refusal(FolderFacts.Missing(@"D:\M365 Baseline Workbench"), DataDriveRoot()));
        // Rights only passed down to what is created inside (inherit-only) and CREATOR OWNER do not count.
        Assert.Null(Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, Modify, inheritOnly: true), Allow(CreatorOwner, FullControl)]), DataDriveRoot()));
    }

    [Fact]
    public void Installer_RefusesAFolderHigherUpThatCanBeSwapped_OrWhosePermissionsOrOwnerOrdinaryUsersControl()
    {
        var apps = Folder(@"D:\Apps", FolderSafety.AdministratorsSid, AdminsOnly);
        // Users may delete D:\Apps itself, and the root lets them create a new one in its place.
        var deletable = Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, 0x10000)]);
        Assert.Contains(@"folders in D:\", Refusal(FolderFacts.Missing(Target), deletable, DataDriveRoot()));
        Assert.Contains("can change the permissions of D:\\Apps", Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(SomeUser, 0x40000)]), DataDriveRoot()));
        Assert.Contains($@"D:\Apps is owned by {SomeUser}", Refusal(FolderFacts.Missing(Target), Folder(@"D:\Apps", SomeUser, AdminsOnly), DataDriveRoot()));
        Assert.Contains("does not exist", Refusal(FolderFacts.Missing(Target), FolderFacts.Missing(@"D:\Apps"), DataDriveRoot()));
        Assert.Contains("is a link", Refusal(FolderFacts.Missing(Target), FolderFacts.Existing(@"D:\Apps", true, true, "", []), DataDriveRoot()));
        Assert.Null(Refusal(FolderFacts.Missing(Target), apps, DataDriveRoot()));
    }

    [Fact]
    public void Installer_RefusesAnExistingFolderThatIsALink_OwnedOrChangeableByAUser_OrHoldsFilesOfAnotherInstall()
    {
        var apps = Folder(@"D:\Apps", FolderSafety.AdministratorsSid, AdminsOnly);
        string? With(FolderFacts folder, bool empty = true, string previous = "") =>
            FolderSafety.InstallRefusal(new InstallTarget(folder, empty, previous, true, [apps, DataDriveRoot()]), Name);

        Assert.Contains("is a link", With(FolderFacts.Existing(Target, true, true, "", [])));
        Assert.Contains($"owned by {SomeUser}", With(Folder(Target, SomeUser, AdminsOnly)));
        Assert.Contains($"{Users} can change what is in it", With(Folder(Target, FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, Modify)])));
        Assert.Contains("is not empty", With(Folder(Target, FolderSafety.AdministratorsSid, AdminsOnly), empty: false));
        Assert.Null(With(Folder(Target, FolderSafety.AdministratorsSid, AdminsOnly), empty: false, previous: Target + "\\")); // an upgrade or repair
        Assert.Null(With(Folder(Target, FolderSafety.SystemSid, AdminsOnly)));
        Assert.Contains("not on a local drive", FolderSafety.InstallRefusal(new InstallTarget(FolderFacts.Missing(Target), true, "", false, [apps]), Name));
        Assert.Contains("not on a local drive", FolderSafety.InstallRefusal(new InstallTarget(FolderFacts.Missing(@"\\server\share\M365 Baseline Workbench"), true, "", true, []), Name));
    }

    [Fact]
    public void InstallerCheck_OnThisComputer_AcceptsProgramFiles_AndRefusesAFolderTheCurrentUserOwns()
    {
        var programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);

        Assert.Null(InstallTargetCheck.Refusal(Path.Combine(programFiles, "M365 Baseline Workbench " + Guid.NewGuid().ToString("N")), ""));
        Assert.NotNull(InstallTargetCheck.Refusal(Path.Combine(TestFolders.New("install-target"), "M365 Baseline Workbench"), ""));
    }

    [Theory]
    [InlineData("D:\\Apps\\M365 Baseline Workbench is a link.", "D:\\Apps\\M365 Baseline Workbench is a link.")]
    [InlineData("D:\\[ProductName]\\x", "D:\\[\\[]ProductName[\\]]\\x")]
    [InlineData("{[%TEMP]}", "[\\{][\\[]%TEMP[\\]][\\}]")]
    [InlineData("CONTOSO\\{Admins} owns [1]", "CONTOSO\\[\\{]Admins[\\}] owns [\\[]1[\\]]")]
    [InlineData("", "")]
    public void InstallerCheck_RefusalIsEscapedForTheErrorAction_SoBracketsAndBracesShowAsWritten(string refusal, string formatted)
    {
        Assert.Equal(formatted, InstallTargetCheck.Formatted(refusal));
    }

    [Fact]
    public void InstallerCheck_RefusesAJunctionInPlaceOfTheInstallFolder()
    {
        var parent = TestFolders.New("install-junction");
        var junction = Path.Combine(parent, "M365 Baseline Workbench");
        TestFolders.Junction(junction, Directory.CreateDirectory(Path.Combine(parent, "elsewhere")).FullName);

        Assert.Contains("is a link", InstallTargetCheck.Refusal(junction, ""));
    }

    [Fact]
    public void InstallerLock_MakesEverythingInsideInheritOnlyTheFoldersPermissions_AndChangesNothingWhenItFindsALink()
    {
        var me = WindowsIdentity.GetCurrent().User!;
        var root = Directory.CreateDirectory(Path.Combine(TestFolders.New("install-lock"), "M365 Baseline Workbench")).FullName;
        var protectedRoot = new DirectorySecurity();
        protectedRoot.SetAccessRuleProtection(true, false);
        protectedRoot.AddAccessRule(new FileSystemAccessRule(me, FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
        new DirectoryInfo(root).SetAccessControl(protectedRoot);
        var planted = Directory.CreateDirectory(Path.Combine(root, "scripts")).FullName;
        var file = Path.Combine(planted, "Export-Workload.ps1");
        File.WriteAllText(file, "#");
        var everyoneWrites = new FileSecurity();
        everyoneWrites.SetAccessRuleProtection(true, false);
        everyoneWrites.AddAccessRule(new FileSystemAccessRule(me, FileSystemRights.FullControl, AccessControlType.Allow));
        everyoneWrites.AddAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.WorldSid, null), FileSystemRights.Modify, AccessControlType.Allow));
        new FileInfo(file).SetAccessControl(everyoneWrites);

        var link = Path.Combine(root, "link");
        TestFolders.Junction(link, TestFolders.New("install-lock-target"));
        Assert.Throws<IOException>(() => InstallFolderLock.Apply(root, me.Value));
        Assert.True(new FileInfo(file).GetAccessControl().AreAccessRulesProtected); // nothing was changed
        Directory.Delete(link);

        Assert.Equal(2, InstallFolderLock.Apply(root, me.Value));

        foreach (var item in new FileSystemSecurity[] { new DirectoryInfo(planted).GetAccessControl(), new FileInfo(file).GetAccessControl() })
        {
            Assert.False(item.AreAccessRulesProtected);
            Assert.DoesNotContain(item.GetAccessRules(true, false, typeof(SecurityIdentifier)).Cast<FileSystemAccessRule>(), r => !r.IsInherited);
            Assert.Equal(me, item.GetOwner(typeof(SecurityIdentifier)));
        }
        Assert.DoesNotContain(new FileInfo(file).GetAccessControl().GetAccessRules(true, true, typeof(SecurityIdentifier)).Cast<FileSystemAccessRule>(),
            r => r.IdentityReference.Value == "S-1-1-0");
    }

    [Fact]
    public void AppCheck_LooksAtEveryFileAndFolder_TheOwner_AndTreatsUnreadablePermissionsAsAProblem()
    {
        var root = Path.Combine(TestFolders.New("app-check"), "app");
        Directory.CreateDirectory(Path.Combine(root, "scripts", "deep"));
        File.WriteAllText(Path.Combine(root, "scripts", "deep", "open.ps1"), "#");
        File.WriteAllText(Path.Combine(root, "scripts", "owned.ps1"), "#");
        File.WriteAllText(Path.Combine(root, "scripts", "unreadable.ps1"), "#");
        File.WriteAllText(Path.Combine(root, "packaged.dll"), "#");
        FolderFacts Read(string path) => Path.GetFileName(path) switch
        {
            "open.ps1" => FolderFacts.Existing(path, false, false, FolderSafety.AdministratorsSid, [.. AdminsOnly, Allow(Users, Modify)]),
            "owned.ps1" => FolderFacts.Existing(path, false, false, SomeUser, AdminsOnly),
            "unreadable.ps1" => throw new UnauthorizedAccessException("denied"),
            "packaged.dll" => FolderFacts.Existing(path, false, false, FolderSafety.TrustedInstallerSid, [.. AdminsOnly, Allow(AppPackages, ReadAndExecute)]),
            _ => FolderFacts.Existing(path, Directory.Exists(path), false, FolderSafety.AdministratorsSid, AdminsOnly)
        };

        var problems = InstallFolder.Check(root, Read, Name);

        Assert.Equal(3, problems.Count);
        Assert.Contains(new InstallFolder.Problem($"{Users} can change it", Path.Combine("scripts", "deep", "open.ps1")), problems);
        Assert.Contains(new InstallFolder.Problem($"owned by {SomeUser}", Path.Combine("scripts", "owned.ps1")), problems);
        Assert.Contains(new InstallFolder.Problem("its permissions could not be read", Path.Combine("scripts", "unreadable.ps1")), problems);
        Assert.Contains("open.ps1", InstallFolder.Warning(root, problems));
    }

    [Fact]
    public void AppCheck_OnAFolderTheCurrentUserOwns_ReportsIt()
    {
        var folder = TestFolders.New("app-check-real");
        File.WriteAllText(Path.Combine(folder, "file.txt"), "x");

        var problems = InstallFolder.Check(folder);

        // Owned by, or at least changeable by, the account running the tests.
        Assert.Contains(problems, p => p.Item == ".");
        Assert.Contains(problems, p => p.Item == "file.txt");
    }
}
