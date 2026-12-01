using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace M365Baseline.Desktop;

public partial class MainWindow : Window
{
    private static readonly Brush SignedInDot = new SolidColorBrush(Color.FromRgb(0x3F, 0xB9, 0x50));
    private static readonly Brush SignedOutDot = new SolidColorBrush(Color.FromRgb(0x7F, 0x93, 0xA3));
    private readonly AppSession session;
    private readonly Dictionary<RadioButton, UserControl> pages;

    public MainWindow() : this(new AppSession()) { }

    public MainWindow(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Connection = new ConnectionPage(session);
        Read = new ReadPage(session);
        Backup = new BackupPage(session);
        Scuba = new ScubaPage(session);
        Restore = new RestorePage(session);
        pages = new() { [ConnectionNav] = Connection, [ReadNav] = Read, [BackupNav] = Backup, [ScubaNav] = Scuba, [RestoreNav] = Restore };
        session.Changed += ShowAccount;
        Closing += (_, e) =>
        {
            if (!Read.Busy && !Backup.Busy && !Scuba.Busy && !Restore.Busy) return;
            e.Cancel = true;
            MessageBox.Show(this, "A read, backup, comparison or restore is still running. Cancel it or wait for it to finish before closing.", Title, MessageBoxButton.OK, MessageBoxImage.Information);
        };
        Closed += (_, _) => { session.Changed -= ShowAccount; session.Dispose(); };
        VersionText.Text = "Version " + AppVersion;
        ShowAccount();
        ShowPage(ConnectionNav);
        try { Mystery.Set(session.Store.LoadPreferences()?.MysteryMode == true); }
        catch (InvalidDataException) { /* unreadable preferences just mean the default look */ }
        Tagline.Text = Mystery.Enabled ? Mystery.TaglineOn : Mystery.TaglineOff;
    }

    /// <summary>The version set in Directory.Build.props, as three numbers.</summary>
    public static string AppVersion => typeof(MainWindow).Assembly.GetName().Version?.ToString(3) ?? "unknown";

    private int logoClicks;

    // Easter egg: five clicks on the logo switch Mystery mode. See Mystery.cs.
    private void Logo_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
    {
        if (++logoClicks < Mystery.ClicksToToggle) return;
        logoClicks = 0;
        ToggleMysteryMode();
    }

    public void ToggleMysteryMode()
    {
        Mystery.Set(!Mystery.Enabled);
        Tagline.Text = Mystery.Enabled ? Mystery.TaglineOn : Mystery.TaglineOff;
        try { session.Store.Save(new Preferences(Mystery.Enabled)); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.Cryptography.CryptographicException) { session.Log.Error("App", ex); }
    }

    public ConnectionPage Connection { get; }
    public ReadPage Read { get; }
    public BackupPage Backup { get; }
    public ScubaPage Scuba { get; }
    public RestorePage Restore { get; }

    public void ShowPage(RadioButton nav)
    {
        nav.IsChecked = true; // raises Nav_Checked when it was not already selected
        PageHost.Content = pages[nav];
    }

    private void Nav_Checked(object sender, RoutedEventArgs e)
    {
        if (pages is not null && sender is RadioButton nav) PageHost.Content = pages[nav]; // pages is null while the window is loading
    }

    private void OpenLog_Click(object sender, RoutedEventArgs e)
    {
        session.Log.Write("App", "Log opened."); // also makes sure today's file exists
        Open(File.Exists(session.Log.CurrentFile) ? session.Log.CurrentFile : session.Log.Folder);
    }

    private void OpenLogFolder_Click(object sender, RoutedEventArgs e) => Open(session.Log.Folder);

    private void Open(string path)
    {
        try
        {
            Directory.CreateDirectory(session.Log.Folder);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            MessageBox.Show(this, "The log could not be opened. " + ex.Message, Title, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void ShowAccount()
    {
        var signedIn = session is { SignedIn: true, Connection: not null };
        AccountDot.Background = signedIn ? SignedInDot : SignedOutDot;
        AccountText.Text = signedIn ? session.AccountName : "Not signed in";
        AccountText.ToolTip = signedIn ? session.AccountName : null;
        TenantText.Text = signedIn ? "Tenant " + session.Connection!.TenantId : "";
        TenantText.ToolTip = signedIn ? session.Connection!.TenantId : null;
        TenantText.Visibility = signedIn ? Visibility.Visible : Visibility.Collapsed;
    }
}
