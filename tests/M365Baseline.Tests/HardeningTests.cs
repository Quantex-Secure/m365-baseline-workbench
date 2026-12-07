using System.IO;
using M365Baseline.Core;
using M365Baseline.Desktop;
using Xunit;

namespace M365Baseline.Tests;

public sealed class HardeningTests
{
    private static readonly GraphConnection Connection = new("11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222");

    [Fact]
    public async Task RestoreSignIn_IsNeverSavedToDisk_RemovesACacheAnEarlierVersionLeft_AndLeavesTheConnectionPagesOwn()
    {
        var folder = TestFolders.New("restore-cache");
        var earlier = Path.Combine(folder, GraphAuthentication.LegacyCacheFileName(Connection));
        var connectionPage = Path.Combine(folder, GraphAuthentication.CacheFileName(Connection));
        File.WriteAllText(earlier, "left by 1.3.2");
        File.WriteAllText(connectionPage, "saved by the Connection page");

        using var signIn = await GraphAuthentication.CreateAsync(Connection, folder, persist: false);

        Assert.False(File.Exists(earlier));
        Assert.Equal([connectionPage], Directory.EnumerateFileSystemEntries(folder));
    }

    [Fact]
    public async Task ConnectionSignIn_WithAnAppThatCanWrite_IsSignedOut_ItsSavedSignInDeleted_AndRefused()
    {
        var folder = TestFolders.New("connection-cache");
        var signIn = await GraphAuthentication.CreateAsync(Connection, folder);
        var saved = Path.Combine(folder, GraphAuthentication.CacheFileName(Connection));
        File.WriteAllBytes(saved, []);
        var session = new AppSession(new ConnectionStore(folder)) { Log = new AppLog(TestFolders.New("connection-log")) };

        await session.RefuseWritableAsync(signIn, Connection, new HashSet<string> { "Policy.Read.All", "openid" }); // read-only: accepted
        Assert.True(File.Exists(saved));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => session.RefuseWritableAsync(signIn, Connection, new HashSet<string> { "Policy.Read.All", "Policy.ReadWrite.ConditionalAccess" }));

        Assert.Contains("Policy.ReadWrite.ConditionalAccess", error.Message);
        Assert.Contains("Restore page", error.Message);
        Assert.False(File.Exists(saved));
    }

    [Fact]
    public void TokenScopes_OnlyReadPermissionsAndSignInScopesCountAsReadOnly()
    {
        string[] readOnly = ["openid", "profile", "email", "offline_access", "User.Read", "User.ReadBasic.All", "Policy.Read.All", "Policy.Read.ConditionalAccess", "Member.Read.Hidden", "User-LifeCycleInfo.Read.All"];
        string[] writable = ["Policy.ReadWrite.ConditionalAccess", "Directory.AccessAsUser.All", "Sites.FullControl.All", "Sites.Manage.All", "Mail.Send", "Group.Create",
            "UserAuthenticationMethod.ReadWrite", "Something.Read.Write", "Device.Command", "Policy.Read.All.Extra"];

        Assert.Empty(TokenScopes.Writable(readOnly));
        Assert.Equal(writable.Order(StringComparer.Ordinal), TokenScopes.Writable(readOnly.Concat(writable)));
    }

    [Fact]
    public void PowerShell7_IsOnlyEverAFullPathOnALocalDriveUnderProgramFiles()
    {
        var installed = Path.Combine(@"C:\Program Files", "PowerShell", "7", "pwsh.exe");

        Assert.Equal(installed, PowerShellPaths.FindSeven([@"C:\Program Files"], path => path == installed));
        Assert.Null(PowerShellPaths.FindSeven([@"C:\Program Files"], _ => false)); // never falls back to a name search
        Assert.Null(PowerShellPaths.FindSeven(["", "Program Files"], _ => true)); // a relative folder is not trusted
        Assert.Null(PowerShellPaths.FindSeven([@"\\server\share", @"\\?\C:\Program Files", @"\\.\C:\Program Files", @"C:Program Files", "C:/Program Files"], _ => true));
    }

    [Fact]
    public void ProgramFiles_IsNotTakenFromAnEnvironmentVariable()
    {
        var before = Environment.GetEnvironmentVariable("ProgramW6432");
        try
        {
            Environment.SetEnvironmentVariable("ProgramW6432", @"\\attacker\share");
            Assert.Equal([Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)], PowerShellPaths.ProgramFolders());
        }
        finally { Environment.SetEnvironmentVariable("ProgramW6432", before); }
    }

    [Fact]
    public void PowerShellProcesses_StartInTheSystemFolder()
    {
        var script = Path.Combine(TestFolders.Scripts, ScriptModules.VersionScript);

        Assert.Equal(Environment.SystemDirectory, PowerShellRunner.StartInfo(new ScriptRequest(script, [], WindowsPowerShell: true)).WorkingDirectory);
        Assert.Equal(Environment.SystemDirectory, PowerShellScubaSession.StartInfo(script, PowerShellScubaSession.NewMarker()).WorkingDirectory);
    }

    [Fact]
    public void ScubaSession_EndOfRunLine_MustCarryThisSessionsRandomMarker()
    {
        var marker = PowerShellScubaSession.NewMarker();
        var start = PowerShellScubaSession.StartInfo("Scuba-Session.ps1", marker);

        Assert.Matches("^[0-9A-F]{32}$", marker);
        Assert.NotEqual(marker, PowerShellScubaSession.NewMarker());
        Assert.Equal(["-Marker", marker], start.ArgumentList.TakeLast(2));
        Assert.True(PowerShellScubaSession.TryReadDone($"##M365BASELINE-DONE {marker} -1##", marker, out var code));
        Assert.Equal(-1, code);
        Assert.False(PowerShellScubaSession.TryReadDone("##M365BASELINE-DONE 0##", marker, out _)); // the old fixed line
        Assert.False(PowerShellScubaSession.TryReadDone($"##M365BASELINE-DONE {PowerShellScubaSession.NewMarker()} 0##", marker, out _));
        Assert.False(PowerShellScubaSession.TryReadDone("##M365BASELINE-DONE  0##", "", out _));
        var script = File.ReadAllText(Path.Combine(TestFolders.Scripts, "Scuba-Session.ps1"));
        Assert.Contains("[ValidatePattern('^[0-9A-F]{32}$')][string]$Marker", script);
        Assert.Contains("\"##M365BASELINE-DONE $Marker $code##\"", script);
    }

    [Fact]
    public void ScubaResults_RefusesAFileTooLargeToBeAResultsFile()
    {
        var file = Path.Combine(TestFolders.New("big-results"), "ScubaResults_big.json");
        File.WriteAllText(file, TestFolders.SampleResults);

        Assert.Equal("Contoso Test", ScubaResults.Load(file).TenantName);
        var error = Assert.Throws<InvalidDataException>(() => BoundedFile.ReadAllText(file, maxBytes: 16));
        Assert.Contains("too large", error.Message);
    }

    [Fact]
    public void LeftoverExportFolders_AreRemovedOnlyWhenOldAndNamedByThisApp()
    {
        var temp = TestFolders.New("temp");
        var now = DateTime.UtcNow;
        string Folder(string name, int ageHours)
        {
            var path = Path.Combine(temp, name);
            Directory.CreateDirectory(path);
            File.WriteAllText(Path.Combine(path, "Get-TransportRule.json"), "[]");
            Directory.SetLastWriteTimeUtc(path, now.AddHours(-ageHours));
            return path;
        }
        var abandoned = Folder(WorkingFolders.Prefix + new string('a', 32), 30);
        var running = Folder(WorkingFolders.Prefix + new string('b', 32), 1);
        var someoneElses = Folder(WorkingFolders.Prefix + "notes", 30);

        var removed = WorkingFolders.RemoveAbandoned(temp, now);

        Assert.Equal(1, removed);
        Assert.False(Directory.Exists(abandoned));
        Assert.True(Directory.Exists(running));
        Assert.True(Directory.Exists(someoneElses));
    }

    [Fact]
    public void Logs_OlderThanTheRetentionPeriod_AreRemoved_AndOtherFilesAreLeftAlone()
    {
        var log = new AppLog(TestFolders.New("log-retention"));
        var today = new DateTime(2026, 12, 7);
        string File_(string name) { var path = Path.Combine(log.Folder, name); File.WriteAllText(path, "x"); return path; }
        var old = File_("m365baseline-20260801.log");
        var recent = File_("m365baseline-20261201.log");
        var notOurs = File_("m365baseline-notadate.log");
        var other = File_("notes-20200101.log");

        Assert.Equal(1, log.RemoveOld(today));

        Assert.False(File.Exists(old));
        Assert.All(new[] { recent, notOurs, other }, path => Assert.True(File.Exists(path)));
    }

    [Fact]
    public void Logs_OneOldLogThatIsInUse_DoesNotStopTheOthersBeingRemoved()
    {
        var log = new AppLog(TestFolders.New("log-locked"));
        string Old(string name) { var path = Path.Combine(log.Folder, name); File.WriteAllText(path, "x"); return path; }
        var locked = Old("m365baseline-20260101.log");
        var others = new[] { Old("m365baseline-20260102.log"), Old("m365baseline-20260103.log") };

        int removed;
        using (new FileStream(locked, FileMode.Open, FileAccess.Read, FileShare.None)) removed = log.RemoveOld(new DateTime(2026, 12, 7));

        Assert.Equal(2, removed);
        Assert.True(File.Exists(locked));
        Assert.All(others, path => Assert.False(File.Exists(path)));
    }

    [Fact]
    public void Installer_ChecksTheFolderBeforeWriting_LocksItAfterwards_AndKeepsTheNameCheckAndPermissions()
    {
        var wxs = File.ReadAllText(Path.Combine(TestFolders.Repo, "installer", "Package.wxs"));
        var project = File.ReadAllText(Path.Combine(TestFolders.Repo, "installer", "M365Baseline.Installer.wixproj"));

        // Protected (no inheritance), SYSTEM and Administrators full control, Users read and run only.
        Assert.Contains("""Sddl="D:PAI(A;OICI;FA;;;SY)(A;OICI;FA;;;BA)(A;OICI;0x1200a9;;;BU)" """.TrimEnd(), wxs);
        // Those permissions replace the folder's own, so they may only ever land on a folder named after the app.
        Assert.Contains("""Condition="NOT (INSTALLFOLDER ~&gt;&gt; &quot;\$(var.ProductName)\&quot;) AND NOT Installed" """.TrimEnd(), wxs);
        // The check runs immediately after the folder is known, before InstallValidate, and only a "yes" lets the install go on.
        Assert.Contains("""<CustomAction Id="CheckInstallFolder" BinaryRef="InstallerActions" DllEntry="CheckInstallFolder" Execute="immediate" Return="check" />""", wxs);
        Assert.Contains("""<Custom Action="CheckInstallFolder" After="RefuseSharedFolder" Condition="NOT (REMOVE~=&quot;ALL&quot;)" />""", wxs);
        Assert.Contains("""<CustomAction Id="RefuseUnsafeFolder" Error="[InstallFolderRefusal]" />""", wxs);
        Assert.Contains("""<Custom Action="RefuseUnsafeFolder" After="CheckInstallFolder" Condition="NOT InstallFolderSafe AND NOT (REMOVE~=&quot;ALL&quot;)" />""", wxs);
        // The lock runs as SYSTEM, inside the installation, after the files are in place.
        Assert.Contains("""<CustomAction Id="SecureInstallFolder" BinaryRef="InstallerActions" DllEntry="SecureInstallFolder" Execute="deferred" Impersonate="no" Return="check" />""", wxs);
        Assert.Contains("""<Custom Action="SecureInstallFolder" Before="InstallFinalize" Condition="NOT (REMOVE~=&quot;ALL&quot;)" />""", wxs);
        Assert.Contains("""<SetProperty Id="SecureInstallFolder" Value="[INSTALLFOLDER]" Before="SecureInstallFolder" Sequence="execute" """.TrimEnd(), wxs);
        Assert.Contains("""<ProjectReference Include="InstallerActions\InstallerActions.csproj" GlobalPropertiesToRemove="OutputPath;PublishDir" />""", project);
    }

    [Fact]
    public void InstallFolderCheck_ClearsItsAnswerFirst_ReadsThePreviousFolderFromTheRegistry_AndEscapesTheRefusal()
    {
        var wxs = File.ReadAllText(Path.Combine(TestFolders.Repo, "installer", "Package.wxs"));
        var actions = File.ReadAllText(Path.Combine(TestFolders.Repo, "installer", "InstallerActions", "CustomActions.cs")).ReplaceLineEndings("\n");
        var check = actions[actions.IndexOf("public static ActionResult CheckInstallFolder", StringComparison.Ordinal)..];
        var body = check[(check.IndexOf('{') + 1)..].TrimStart();

        // Nothing set before the check, on the command line or by an earlier action, can answer for it.
        Assert.StartsWith("// Nothing set before this point may answer for the check.\n        session[\"InstallFolderSafe\"] = \"\";\n        session[\"InstallFolderRefusal\"] = \"\";\n", body);
        // A public property would keep a command-line value whenever the registry has none, as at a first install.
        Assert.DoesNotContain("PREVIOUSINSTALLFOLDER", wxs);
        Assert.DoesNotContain("PREVIOUSINSTALLFOLDER", actions);
        Assert.Contains("RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, Microsoft.Win32.RegistryView.Registry64)", actions);
        Assert.Contains("""OpenSubKey(@"Software\M365BaselineWorkbench")""", actions);
        Assert.Contains("""GetValue("InstallFolder")""", actions);
        Assert.Contains("""<RegistryValue Root="HKLM" Key="Software\M365BaselineWorkbench" Name="InstallFolder" Type="string" Value="[INSTALLFOLDER]" """.TrimEnd(), wxs);
        // The refusal is shown through Error="[InstallFolderRefusal]", which formats it again.
        Assert.Contains("session[\"InstallFolderRefusal\"] = InstallTargetCheck.Formatted(refusal);", actions);
    }

    [Theory]
    [InlineData("Export-Workload.ps1", "Assert-ModuleSignature -Name $module -Microsoft")]
    [InlineData("Invoke-Scuba.ps1", "Assert-ModuleSignature -Name ScubaGear\n")]
    [InlineData("Scuba-Session.ps1", "Assert-ModuleSignature -Name ScubaGear\n")]
    public void Scripts_CheckTheLoadedModulesSignature_MicrosoftModulesMustBeSignedByMicrosoft(string script, string call)
    {
        var text = File.ReadAllText(Path.Combine(TestFolders.Scripts, script)).ReplaceLineEndings("\n");

        Assert.Contains(". (Join-Path $PSScriptRoot 'ModuleSignature.ps1')", text);
        Assert.Contains(call, text);
        Assert.True(text.IndexOf("Import-Module", StringComparison.Ordinal) < text.IndexOf(call, StringComparison.Ordinal));
    }

    [Fact]
    public void ModuleSignature_RefusesAChangedModule_RequiresMicrosoftsSignatureWhenAsked_AndWarnsOtherwise()
    {
        var text = File.ReadAllText(Path.Combine(TestFolders.Scripts, "ModuleSignature.ps1")).ReplaceLineEndings("\n");

        Assert.Contains("Get-AuthenticodeSignature -LiteralPath $loaded.Path", text);
        Assert.Contains("if ($status -eq 'HashMismatch') {", text);
        Assert.Contains("if ($status -ne 'Valid' -or $signer -notmatch '(^|,\\s*)O=Microsoft Corporation(\\s*,|$)') {", text);
        Assert.Contains("} elseif ($status -ne 'Valid') {\n        Write-Output \"WARNING: The $Name module at $($loaded.Path)", text);
    }

    [Fact]
    public void BuildScript_PackagesSourceByAllowList_AndShipsTheModuleSignatureScript()
    {
        var text = File.ReadAllText(Path.Combine(TestFolders.Repo, "build", "Build-Installer.ps1"));

        Assert.Contains("$sourceExtensions = '.cs', '.csproj', '.wixproj', '.wxs', '.xaml', '.ps1', '.rtf', '.ico', '.config'", text);
        Assert.Contains("$_.Extension -in $sourceExtensions", text);
        Assert.Contains("@(Get-Item (Join-Path $PSScriptRoot 'Build-Installer.ps1'))", text);
        Assert.DoesNotContain("'installer', 'build'", text); // build\ is not taken whole
        Assert.Contains("'scripts\\ModuleSignature.ps1'", text);
    }
}
