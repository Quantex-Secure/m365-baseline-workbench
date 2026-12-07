using System.IO;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Input;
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
        // Merged into the app's resources, exactly as App.xaml does it.
        app.Resources.MergedDictionaries.Add((ResourceDictionary)Application.LoadComponent(new Uri("/M365Baseline.Desktop;component/Theme.xaml", UriKind.Relative)));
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

        // A mistyped ID is named field by field, shown as a warning, and focus goes to the field.
        var tenantBox = Find<TextBox>(window.Connection, "TenantBox");
        var connectionStatus = Find<TextBlock>(window.Connection, "StatusText");
        // The banner starts collapsed, so its text has no automation peer yet. Announcing must not depend on one existing.
        Assert.Equal(Visibility.Collapsed, Find<Border>(window.Connection, "StatusBanner").Visibility);
        Assert.Null(UIElementAutomationPeer.FromElement(connectionStatus));
        tenantBox.Text = "not-an-id";
        Find<Button>(window.Connection, "SaveButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.StartsWith("Enter the directory (tenant) ID", connectionStatus.Text);
        Assert.Equal("Warning", Banners.Kind(connectionStatus.Text));
        Assert.Equal(AutomationLiveSetting.Assertive, AutomationProperties.GetLiveSetting(connectionStatus)); // not talked over by the move to the field
        Assert.Same(tenantBox, FocusManager.GetFocusedElement(window));
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle); // the announcement waits for layout
        Assert.Equal(Visibility.Visible, Find<Border>(window.Connection, "StatusBanner").Visibility);
        Assert.NotNull(UIElementAutomationPeer.FromElement(connectionStatus)); // created to raise the announcement
        tenantBox.Text = FakeGraph.Connection.TenantId;
        Find<Button>(window.Connection, "SaveButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert.StartsWith("Enter the application (client) ID", connectionStatus.Text);
        Assert.Same(Find<TextBox>(window.Connection, "ClientBox"), FocusManager.GetFocusedElement(window));
        tenantBox.Text = "";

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
        // Buttons that disable themselves hand keyboard focus on instead of dropping it.
        var scubaSignOut = Find<Button>(window.Scuba, "SignOutButton");
        Assert.True(scubaSignOut.Focus());
        scubaSignOut.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.False(scubaSignOut.IsEnabled);
        Assert.Same(Find<Button>(window.Scuba, "RunButton"), Keyboard.FocusedElement);
        var checkButton = Find<Button>(window.Scuba, "CheckButton");
        Assert.True(checkButton.Focus());
        var recheck = window.Scuba.CheckInstallAsync();
        Pump(window.Dispatcher, () => !recheck.IsCompleted);
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Same(checkButton, Keyboard.FocusedElement); // back on Check again once it is enabled again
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
        // Tab follows what is seen: the issues, Copy issues to their right, then the filters below.
        var issuesBox = Find<TextBox>(window.Read, "IssuesBox");
        Assert.True(issuesBox.Focus());
        issuesBox.MoveFocus(new TraversalRequest(FocusNavigationDirection.Next));
        Assert.Same(Find<Button>(window.Read, "CopyIssuesButton"), Keyboard.FocusedElement);
        ((UIElement)Keyboard.FocusedElement).MoveFocus(new TraversalRequest(FocusNavigationDirection.Next));
        Assert.Same(Find<ComboBox>(window.Read, "PartFilter"), Keyboard.FocusedElement);
        Capture(window, Path.Combine(screens, "5-read-issues.png"));
        // Signing in to a tenant with few licenses narrows what is offered, and unticks what is no longer offered.
        window.Read.Select("intune-policies", "entra-conditional-access");
        session.Use(new FakeGraph().Reader(), "admin@contoso.example", CapabilityTests.From("AAD_PREMIUM", "EXCHANGE_S_STANDARD"));
        Assert.DoesNotContain("intune-policies", window.Read.Picker.Offered);
        Assert.DoesNotContain("sharepoint-settings", window.Backup.Picker.Offered);
        Assert.Contains("exchange-defender", window.Read.Picker.Offered);
        Assert.Contains("entra-mfa-registration", window.Read.Picker.Offered);
        Assert.Equal(["entra-conditional-access"], window.Read.Picker.Selected.Select(s => s.Id));
        // A part that is shown although it is not available says so in words, in its name and in its help text.
        var readPeers = Peers(UIElementAutomationPeer.CreatePeerForElement(window.Read)).ToArray();
        var showAll = (CheckBox)((FrameworkElementAutomationPeer)readPeers.Single(p => p.GetName() == "Show the parts that are not available to me")).Owner;
        showAll.IsChecked = true;
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        var unavailable = Peers(UIElementAutomationPeer.CreatePeerForElement(window.Read)).Where(p => p is CheckBoxAutomationPeer && p.GetName().EndsWith("(not available)", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(unavailable);
        Assert.All(unavailable, p => Assert.Contains("Not available:", p.GetHelpText()));
        showAll.IsChecked = false;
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
        var restoreSignOut = Find<Button>(window.Restore, "SignOutButton");
        Assert.True(restoreSignOut.Focus());
        restoreSignOut.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.False(restoreSignOut.IsEnabled);
        Assert.Same(Find<Button>(window.Restore, "SignInButton"), Keyboard.FocusedElement);

        CheckAccessibility(window, app, screens);

        window.ShowPage(Find<RadioButton>(window, "ConnectionNav"));
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        var signOut = Find<Button>(window.Connection, "SignOutButton");
        Assert.True(signOut.Focus());
        signOut.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.False(session.SignedIn);
        Assert.Same(Find<Button>(window.Connection, "SignInButton"), Keyboard.FocusedElement);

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

    /// <summary>
    /// What assistive technology is given: names, headings, announcements, contrast, and the Windows contrast theme
    /// and text size settings. It cannot show how a screen reader sounds; that needs a person and a running app.
    /// </summary>
    private static void CheckAccessibility(MainWindow window, Application app, string screens)
    {
        foreach (var (nav, page) in new (string, UserControl)[] { ("ConnectionNav", window.Connection), ("ReadNav", window.Read), ("BackupNav", window.Backup), ("ScubaNav", window.Scuba), ("RestoreNav", window.Restore) })
        {
            var button = Find<RadioButton>(window, nav);
            window.ShowPage(button);
            window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            window.UpdateLayout();
            Assert.StartsWith((string)button.Content, window.Title); // the title says which page is showing
            var peers = Peers(UIElementAutomationPeer.CreatePeerForElement(window)).ToArray();
            var read = peers.Where(p => p.IsControlElement() || p.IsContentElement()).ToArray();
            Assert.All(read.Where(p => p.IsKeyboardFocusable()), p => Assert.False(string.IsNullOrWhiteSpace(p.GetName()), $"{nav}: a {p.GetClassName()} '{p.GetAutomationId()}' that takes keyboard focus has no name."));
            // A name must be words for a person: never a type name, a printed record or an icon font glyph.
            Assert.All(read, p => Assert.False(p.GetName() is var name && (name.Contains("M365Baseline.", StringComparison.Ordinal) || name.Contains("System.", StringComparison.Ordinal)
                || name.Contains(" { ", StringComparison.Ordinal) || name.StartsWith('[') || name.Any(c => c is >= '\uE000' and <= '\uF8FF')), $"{nav}: a {p.GetClassName()} is named '{p.GetName()}'."));
            Assert.Single(peers, p => p.GetHeadingLevel() == AutomationHeadingLevel.Level1);
            Assert.Contains(peers, p => p.GetHeadingLevel() == AutomationHeadingLevel.Level2);
            Assert.NotEqual(AutomationLiveSetting.Off, AutomationProperties.GetLiveSetting(Find<TextBlock>(page, "StatusText"))); // status changes are announced
        }
        Assert.Equal(AutomationLiveSetting.Assertive, LiveSettingFor(window.Backup, "Backup was not saved. The disk is full."));
        Assert.Equal(AutomationLiveSetting.Polite, LiveSettingFor(window.Backup, "Backing up…"));

        // Each search box and filter list has a visible label, which is also what names it.
        foreach (var (nav, page, names) in new (string, UserControl, string[])[] { ("ReadNav", window.Read, ["PartFilter", "SearchBox"]), ("ScubaNav", window.Scuba, ["ProductFilter", "ResultFilter", "SearchBox"]) })
        {
            window.ShowPage(Find<RadioButton>(window, nav));
            window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            foreach (var name in names)
            {
                var control = Find<Control>(page, name);
                var label = Assert.IsType<TextBlock>(AutomationProperties.GetLabeledBy(control));
                Assert.True(label.IsVisible && label.Text.Length > 0, $"{nav}: {name} has no visible label.");
                Assert.Equal("", AutomationProperties.GetName(control));
                Assert.Equal(label.Text, UIElementAutomationPeer.CreatePeerForElement(control).GetName());
            }
        }

        // Text colours against the backgrounds they are used on: WCAG 2.0 asks for 4.5:1.
        foreach (var (text, background) in new[] { ("Ink", "AppBackground"), ("Ink", "CardBackground"), ("InkSoft", "AppBackground"), ("InkSoft", "CardBackground"), ("InkSoft", "SubtleFill"), ("InkSoft", "NeutralFill"),
            ("InkSoft", "ErrorFill"), ("InkSoft", "WarningFill"), ("InkSoft", "SuccessFill"), ("Ink", "InfoFill"), ("Ink", "WarningFill"), ("Ink", "ErrorFill"), ("Ink", "SuccessFill"),
            ("ErrorStroke", "ErrorFill"), ("WarningStroke", "WarningFill"), ("SuccessStroke", "SuccessFill"), ("Accent", "CardBackground"), ("ButtonText", "ButtonFill"),
            ("SidebarText", "SidebarBackground"), ("SidebarText", "SidebarHover"), ("SidebarMuted", "SidebarBackground"), ("SidebarMuted", "SidebarHover"), ("SidebarStrong", "SidebarHover"), ("SidebarSelectedText", "SidebarSelected") })
            Assert.True(Contrast(app, text, background) >= 4.5, $"{text} on {background} is {Contrast(app, text, background):0.00}:1.");
        Assert.True(Contrast(app, "SidebarFocus", "SidebarBackground") >= 3 && Contrast(app, "SidebarFocus", "SidebarSelected") >= 3); // the keyboard focus outline

        // A Windows contrast theme replaces the whole palette with that theme's colours, and leaving it puts the palette back.
        // The theme here is a made-up dark one, so the picture shows anything that kept a light colour of its own.
        var palette = ContrastPalette.Keys.ToDictionary(key => key, app.FindResource);
        Color back = Colors.Black, fore = Colors.White, select = Color.FromRgb(0x1A, 0xEB, 0xFF), selectText = Color.FromRgb(0x37, 0x00, 0x6E), link = Colors.Yellow, dim = Color.FromRgb(0x3F, 0xF2, 0x3F);
        var theme = new[] { (SystemColors.WindowColorKey, SystemColors.WindowBrushKey, back), (SystemColors.WindowTextColorKey, SystemColors.WindowTextBrushKey, fore),
            (SystemColors.ControlColorKey, SystemColors.ControlBrushKey, back), (SystemColors.ControlTextColorKey, SystemColors.ControlTextBrushKey, fore),
            (SystemColors.HighlightColorKey, SystemColors.HighlightBrushKey, select), (SystemColors.HighlightTextColorKey, SystemColors.HighlightTextBrushKey, selectText),
            (SystemColors.HotTrackColorKey, SystemColors.HotTrackBrushKey, link), (SystemColors.GrayTextColorKey, SystemColors.GrayTextBrushKey, dim) };
        foreach (var (colorKey, brushKey, color) in theme)
        {
            app.Resources[colorKey] = color;
            app.Resources[brushKey] = new SolidColorBrush(color);
        }
        ContrastPalette.Apply(true);
        Assert.True(ContrastPalette.Active);
        Assert.Equal(back, ((SolidColorBrush)app.FindResource("CardBackground")).Color);
        Assert.Equal(fore, ((SolidColorBrush)app.FindResource("Ink")).Color);
        Assert.Equal(select, ((SolidColorBrush)app.FindResource("SidebarSelected")).Color);
        Assert.Equal(selectText, ((SolidColorBrush)app.FindResource("SidebarSelectedText")).Color);
        foreach (var nav in new[] { "ScubaNav", "ReadNav", "RestoreNav" })
        {
            window.ShowPage(Find<RadioButton>(window, nav));
            Capture(window, Path.Combine(screens, $"12-contrast-theme-{nav[..^3].ToLowerInvariant()}.png"));
        }
        foreach (var (colorKey, brushKey, _) in theme) { app.Resources.Remove(colorKey); app.Resources.Remove(brushKey); }
        ContrastPalette.Apply(false);
        Assert.False(ContrastPalette.Active);
        Assert.All(palette, entry => Assert.Same(entry.Value, app.FindResource(entry.Key)));
        Capture(window, Path.Combine(screens, "13-after-contrast-theme.png"));

        // The Windows text size setting scales the whole window.
        window.ShowPage(Find<RadioButton>(window, "ScubaNav"));
        window.ApplyTextScale(1.5);
        Assert.Equal(1.5, Assert.IsType<ScaleTransform>(Find<Grid>(window, "Root").LayoutTransform).ScaleX);
        Capture(window, Path.Combine(screens, "14-text-size-150.png"));
        window.ApplyTextScale(1);
        Assert.Same(Transform.Identity, Find<Grid>(window, "Root").LayoutTransform);

        // A window as small as a 1920x1080 screen at 200% allows scrolls the page instead of squeezing it.
        var (width, height) = (window.Width, window.Height);
        (window.Width, window.Height) = (960, 500);
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        var scroller = Find<ScrollViewer>(window, "PageScroller");
        Assert.Equal(ScrollBarVisibility.Auto, scroller.HorizontalScrollBarVisibility);
        Assert.Equal(ScrollBarVisibility.Auto, scroller.VerticalScrollBarVisibility);
        Assert.True(scroller.ScrollableWidth > 0 && scroller.ScrollableHeight > 0);
        Capture(window, Path.Combine(screens, "15-small-window.png"));
        (window.Width, window.Height) = (width, height);
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        Assert.Equal(ScrollBarVisibility.Disabled, scroller.VerticalScrollBarVisibility);
    }

    private static IEnumerable<AutomationPeer> Peers(AutomationPeer peer) => new[] { peer }.Concat((peer.GetChildren() ?? []).SelectMany(Peers));

    private static AutomationLiveSetting LiveSettingFor(BackupPage page, string message)
    {
        var status = Find<TextBlock>(page, "StatusText");
        var before = status.Text;
        status.Text = message;
        var setting = AutomationProperties.GetLiveSetting(status);
        status.Text = before;
        return setting;
    }

    /// <summary>The WCAG 2.0 contrast ratio of two palette brushes.</summary>
    private static double Contrast(Application app, string text, string background)
    {
        static double Luminance(Color c)
        {
            static double Channel(byte v) => v / 255.0 is var s && s <= 0.03928 ? s / 12.92 : Math.Pow((v / 255.0 + 0.055) / 1.055, 2.4);
            return 0.2126 * Channel(c.R) + 0.7152 * Channel(c.G) + 0.0722 * Channel(c.B);
        }
        double a = Luminance(((SolidColorBrush)app.FindResource(text)).Color), b = Luminance(((SolidColorBrush)app.FindResource(background)).Color);
        return (Math.Max(a, b) + 0.05) / (Math.Min(a, b) + 0.05);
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
