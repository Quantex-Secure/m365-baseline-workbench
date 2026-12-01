using System.IO;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using M365Baseline.Core;
using M365Baseline.Desktop;
using Xunit;

namespace M365Baseline.Tests;

public sealed class UiTests
{
    /// <summary>
    /// One walk through the real window on an STA thread with fake Graph and fake PowerShell.
    /// Screenshots of each page are saved under artifacts/tests/screens.
    /// </summary>
    [Fact]
    public void Window_BacksUpSelectedParts_AndShowsScubaResults()
    {
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(() =>
        {
            try { Walk(); }
            catch (Exception ex) { failure = ExceptionDispatchInfo.Capture(ex); }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        failure?.Throw();
    }

    private static void Walk()
    {
        // A running WPF app installs this itself; without it, awaits in the pages would resume off the UI thread.
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(Dispatcher.CurrentDispatcher));
        // Load the styles only. Initialising the real App would also open the real main window with the real saved settings.
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.Resources = (ResourceDictionary)Application.LoadComponent(new Uri("/M365Baseline.Desktop;component/Theme.xaml", UriKind.Relative));
        var screens = Path.Combine(TestFolders.Repo, "artifacts", "tests", "screens");
        Directory.CreateDirectory(screens);
        var scripts = new FakeScripts((request, output) =>
        {
            if (request.ScriptPath.EndsWith(ScriptModules.VersionScript, StringComparison.Ordinal)) { output("2.0.0"); return 0; }
            var folder = Directory.CreateDirectory(Path.Combine(FakeScripts.Argument(request, "OutPath"), "M365BaselineConformance_test")).FullName;
            File.WriteAllText(Path.Combine(folder, "ScubaResults_test.json"), TestFolders.SampleResults);
            return 0;
        });
        var log = new AppLog(TestFolders.New("logs"));
        var scuba = new FakeScubaSession();
        var session = new AppSession(new ConnectionStore(TestFolders.New("store"))) { Scripts = scripts, ScriptDirectory = TestFolders.Scripts, Log = log, ScubaSession = scuba };
        var window = new MainWindow(session) { Left = -10000, Top = -10000, ShowActivated = false };
        window.Show();
        Capture(window, Path.Combine(screens, "1-connection.png"));

        window.ShowPage(Find<RadioButton>(window, "ReadNav"));
        Assert.False(Find<Button>(window.Read, "ReadButton").IsEnabled); // not signed in yet
        session.Use(new FakeGraph().Reader(), "admin@contoso.example");
        window.Read.Select("entra-conditional-access", "entra-tenant-policies");
        var read = window.Read.RunAsync();
        Pump(window.Dispatcher, () => !read.IsCompleted);
        read.GetAwaiter().GetResult();
        var items = Find<DataGrid>(window.Read, "ItemGrid");
        Assert.Equal(9, items.Items.Count);
        Assert.Contains("9 items in 2 part(s)", Find<TextBlock>(window.Read, "StatusText").Text);
        Find<ComboBox>(window.Read, "PartFilter").SelectedItem = "Conditional access";
        Assert.Equal(3, items.Items.Count);
        items.SelectedIndex = 0;
        Assert.Contains("displayName", Find<TextBox>(window.Read, "JsonBox").Text);
        Capture(window, Path.Combine(screens, "2-read.png"));

        window.ShowPage(Find<RadioButton>(window, "BackupNav"));
        window.Backup.Select("entra-conditional-access");
        Assert.True(Find<Button>(window.Backup, "BackupButton").IsEnabled);
        var backup = window.Backup.RunAsync(TestFolders.New("ui-backup"));
        Pump(window.Dispatcher, () => !backup.IsCompleted);
        backup.GetAwaiter().GetResult();
        Assert.StartsWith("Backup complete.", Find<TextBlock>(window.Backup, "StatusText").Text);
        Assert.Single(Find<DataGrid>(window.Backup, "ResultGrid").Items);
        Assert.Contains("admin@contoso.example", Find<TextBlock>(window, "AccountText").Text);
        Capture(window, Path.Combine(screens, "3-backup.png"));

        window.ShowPage(Find<RadioButton>(window, "ScubaNav"));
        Pump(window.Dispatcher, () => window.Scuba.Busy); // the page checks for ScubaGear when first shown
        var check = window.Scuba.CheckInstallAsync();
        Pump(window.Dispatcher, () => !check.IsCompleted);
        Assert.Contains("ScubaGear 2.0.0 is installed", Find<TextBox>(window.Scuba, "InstallText").Text);
        var run = window.Scuba.RunAsync(TestFolders.New("ui-scuba"));
        Pump(window.Dispatcher, () => !run.IsCompleted);
        run.GetAwaiter().GetResult();
        var grid = Find<DataGrid>(window.Scuba, "ControlGrid");
        Assert.Equal(3, grid.Items.Count);
        Assert.Contains("1 fail", Find<TextBlock>(window.Scuba, "StatusText").Text);
        Find<ComboBox>(window.Scuba, "ResultFilter").SelectedItem = "Fail";
        Assert.Single(grid.Items);
        Find<ComboBox>(window.Scuba, "ResultFilter").SelectedIndex = 0;
        Assert.True(Find<Button>(window.Scuba, "SignOutButton").IsEnabled); // the session is being kept
        Assert.Equal(Visibility.Collapsed, Find<StackPanel>(window.Scuba, "CertificatePanel").Visibility);
        Find<RadioButton>(window.Scuba, "CertificateChoice").IsChecked = true;
        Assert.Equal(Visibility.Visible, Find<StackPanel>(window.Scuba, "CertificatePanel").Visibility);
        var refusedRun = window.Scuba.RunAsync(TestFolders.New("ui-scuba-cert"));
        Pump(window.Dispatcher, () => !refusedRun.IsCompleted);
        Assert.Contains("application (client) ID", Find<TextBlock>(window.Scuba, "StatusText").Text); // details are required before anything runs
        Assert.Single(scuba.Runs);
        Find<RadioButton>(window.Scuba, "InteractiveChoice").IsChecked = true;
        Find<Button>(window.Scuba, "SignOutButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.False(scuba.Open);
        var again = window.Scuba.RunAsync(TestFolders.New("ui-scuba-again"));
        Pump(window.Dispatcher, () => !again.IsCompleted);
        Capture(window, Path.Combine(screens, "4-scuba.png"));

        // A second read with one source refused shows a copyable issue and records it in the log in full.
        var refused = new FakeGraph();
        refused.Forbidden.Add("/v1.0/identity/conditionalAccess/namedLocations");
        refused.Unlicensed.Add("/v1.0/directory/administrativeUnits");
        session.Use(refused.Reader(), "admin@contoso.example");
        window.ShowPage(Find<RadioButton>(window, "ReadNav"));
        window.Read.Select("entra-conditional-access", "entra-admin-units");
        var partial = window.Read.RunAsync();
        Pump(window.Dispatcher, () => !partial.IsCompleted);
        partial.GetAwaiter().GetResult();
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle); // let queued progress lines reach the log
        Assert.Equal(Visibility.Visible, Find<DockPanel>(window.Read, "IssuesPanel").Visibility);
        Assert.Contains("Insufficient privileges", Find<TextBox>(window.Read, "IssuesBox").Text);
        Assert.DoesNotContain("Administrative units", Find<TextBox>(window.Read, "IssuesBox").Text); // unlicensed is a skip, not an issue
        Assert.Contains("Skipped, not available to this tenant or account (1): Administrative units", Find<TextBlock>(window.Read, "StatusText").Text);
        Capture(window, Path.Combine(screens, "5-read-issues.png"));
        // Signing in to a tenant with few licenses narrows what is offered, and unticks what is no longer offered.
        window.Read.Select("intune-policies", "entra-conditional-access");
        session.Use(new FakeGraph().Reader(), "admin@contoso.example", CapabilityTests.From("AAD_PREMIUM", "EXCHANGE_S_STANDARD"));
        Assert.DoesNotContain("intune-policies", window.Read.Picker.Offered);
        Assert.DoesNotContain("sharepoint-settings", window.Backup.Picker.Offered);
        Assert.Contains("exchange-defender", window.Read.Picker.Offered);
        Assert.Contains("entra-mfa-registration", window.Read.Picker.Offered);
        Assert.Equal(["entra-conditional-access"], window.Read.Picker.Selected.Select(s => s.Id));
        Capture(window, Path.Combine(screens, "6-read-licensed-only.png"));
        window.ShowPage(Find<RadioButton>(window, "ConnectionNav"));
        Assert.Contains("Licenses found: Entra ID P1, Exchange Online.", Find<TextBlock>(window.Connection, "StatusText").Text);
        Capture(window, Path.Combine(screens, "7-connection-licenses.png"));

        // A second person with only the Teams Administrator role sees a different, smaller list in the same tenant.
        var everything = CapabilityTests.From("AAD_PREMIUM_P2", "INTUNE_A", "SHAREPOINTENTERPRISE", "EXCHANGE_S_ENTERPRISE", "TEAMS1", "MTP", "MIP_S_CLP1");
        session.Use(new FakeGraph().Reader(), "teams.admin@contoso.example", everything.WithRoles([CapabilityTests.Role(DirectoryRoles.TeamsAdministrator)]));
        Assert.Contains("teams", window.Read.Picker.Offered);
        Assert.Contains("entra-groups", window.Read.Picker.Offered);          // any signed-in member can read these
        Assert.DoesNotContain("entra-conditional-access", window.Read.Picker.Offered);
        Assert.DoesNotContain("intune-policies", window.Backup.Picker.Offered);
        Assert.Contains("Your active directory roles: Teams Administrator.", Find<TextBlock>(window.Connection, "StatusText").Text);
        session.Use(new FakeGraph().Reader(), "reader@contoso.example", everything.WithRoles([CapabilityTests.Role(DirectoryRoles.GlobalReader)]));
        Assert.Equal(BackupCatalog.Sections.Count, window.Read.Picker.Offered.Count);
        Capture(window, Path.Combine(screens, "8-connection-roles.png"));

        // Restore: plan first, decide every reference, acknowledge, then create. Nothing is written before that.
        var target = new FakeTarget();
        window.ShowPage(Find<RadioButton>(window, "RestoreNav"));
        var fixture = RestoreFixture.BackupAsync("ui-restore"); // pumped, never blocked on: its awaits resume on this thread
        Pump(window.Dispatcher, () => !fixture.IsCompleted);
        window.Restore.LoadBackup(fixture.GetAwaiter().GetResult());
        window.Restore.UseTarget(target.Reader(), target.Writer(), "admin@newtenant.example");
        var planning = window.Restore.BuildPlanAsync();
        Pump(window.Dispatcher, () => !planning.IsCompleted);
        Assert.Contains("3 reference(s) still need a decision", Find<TextBlock>(window.Restore, "StatusText").Text);
        Assert.False(Find<Button>(window.Restore, "ApplyButton").IsEnabled);
        Capture(window, Path.Combine(screens, "10-restore-plan.png"));
        foreach (RestorePage.ReferenceRow row in Find<DataGrid>(window.Restore, "ReferenceGrid").ItemsSource)
            row.Decision = row.Kind == "Application" ? ConditionalAccessRestorer.Keep : ConditionalAccessRestorer.Remove;
        Assert.False(Find<Button>(window.Restore, "ApplyButton").IsEnabled); // decisions make the plan stale
        planning = window.Restore.BuildPlanAsync();
        Pump(window.Dispatcher, () => !planning.IsCompleted);
        Assert.Contains("5 to create", Find<TextBlock>(window.Restore, "StatusText").Text);
        Assert.Empty(target.Writes);
        Assert.False(Find<Button>(window.Restore, "ApplyButton").IsEnabled); // not acknowledged yet
        Find<CheckBox>(window.Restore, "AcknowledgeBox").IsChecked = true;
        Assert.True(Find<Button>(window.Restore, "ApplyButton").IsEnabled);
        var applying = window.Restore.ApplyAsync();
        Pump(window.Dispatcher, () => !applying.IsCompleted);
        Assert.Contains("Restore complete: 5 object(s) created", Find<TextBlock>(window.Restore, "StatusText").Text);
        Assert.Equal(5, target.Writes.Count);
        Assert.False(Find<Button>(window.Restore, "ApplyButton").IsEnabled); // a plan is used once
        Capture(window, Path.Combine(screens, "11-restore-done.png"));

        // Easter egg: Mystery mode adds a line above status messages without changing the messages themselves.
        var statusBefore = Find<TextBlock>(window.Connection, "StatusText").Text;
        Assert.False(Mystery.Enabled); // off unless a person switches it on
        window.ToggleMysteryMode();
        Assert.True(Mystery.Enabled);
        Assert.Equal(Mystery.TaglineOn, Find<TextBlock>(window, "Tagline").Text);
        Assert.Equal(statusBefore, Find<TextBlock>(window.Connection, "StatusText").Text);
        Assert.Equal("Jinkies! Another mystery solved.", Mystery.Flavor("Success", statusBefore));
        Assert.Equal("1 culprit(s) unmasked.", Mystery.Flavor("Info", "1 fail · 1 warning"));
        Assert.Equal("Ruh-roh!", Mystery.Flavor("Error", "Backup was not saved."));
        Capture(window, Path.Combine(screens, "9-mystery-mode.png"));
        window.ToggleMysteryMode();
        Assert.False(Mystery.Enabled);
        Assert.Null(Mystery.Flavor("Error", "Backup was not saved."));

        var logged = File.ReadAllText(log.CurrentFile);
        Assert.Contains("[Read] Started by admin@contoso.example for tenant " + FakeGraph.Connection.TenantId, logged);
        Assert.Contains("[Read] ISSUE Named locations: not read. HTTP 403. Graph said: Authorization_RequestDenied", logged);
        Assert.Contains("[Read] SKIPPED Administrative units (Administrative units): skipped, not licensed in this tenant.", logged);
        Assert.Contains("[Backup] Saved 3 file(s)", logged);
        Assert.Contains("[SCuBA] Finished: 1 fail", logged);
        Assert.DoesNotContain(FakeGraph.Token, logged);

        window.Close();
        app.Shutdown();
    }

    private static T Find<T>(FrameworkElement root, string name) where T : class =>
        root.FindName(name) as T ?? throw new InvalidOperationException($"{name} was not found.");

    private static void Pump(Dispatcher dispatcher, Func<bool> waiting)
    {
        var deadline = DateTime.UtcNow.AddSeconds(10);
        do { dispatcher.Invoke(() => { }, DispatcherPriority.Background); }
        while (waiting() && DateTime.UtcNow < deadline);
        Assert.False(waiting(), "The UI action did not finish.");
    }

    private static void Capture(Window window, string path)
    {
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        window.UpdateLayout();
        var bitmap = new RenderTargetBitmap((int)window.ActualWidth, (int)window.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(window);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using var file = File.Create(path);
        encoder.Save(file);
    }
}
