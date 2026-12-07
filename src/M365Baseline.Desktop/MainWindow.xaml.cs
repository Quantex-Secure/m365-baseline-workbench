using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;

namespace M365Baseline.Desktop;

public partial class MainWindow : Window
{
    private const string AppTitle = "M365 Baseline Workbench";
    // The smallest space a page lays out well in. A smaller window scrolls the page instead of squeezing it.
    private const double PageMinWidth = 884, PageMinHeight = 700;
    private readonly AppSession session;
    private readonly Dictionary<RadioButton, UserControl> pages;

    public MainWindow() : this(new AppSession()) { }

    public MainWindow(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Width = Math.Min(Width, SystemParameters.WorkArea.Width); Height = Math.Min(Height, SystemParameters.WorkArea.Height);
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
            MessageBox.Show(this, "A read, backup, comparison or restore is still running. Cancel it or wait for it to finish before closing.", AppTitle, MessageBoxButton.OK, MessageBoxImage.Information);
        };
        Closed += (_, _) => { session.Changed -= ShowAccount; session.Dispose(); };
        VersionText.Text = "Version " + AppVersion;
        ShowAccount();
        ShowPage(ConnectionNav);
        FollowWindowsSettings();
    }

    /// <summary>The version set in Directory.Build.props, as three numbers.</summary>
    public static string AppVersion => typeof(MainWindow).Assembly.GetName().Version?.ToString(3) ?? "unknown";

    /// <summary>Applies the Windows contrast theme and text size now, and again whenever the person changes them.</summary>
    private void FollowWindowsSettings()
    {
        void Sync() { ContrastPalette.Apply(SystemParameters.HighContrast); ApplyTextScale(TextScale.FromWindows); }
        UserPreferenceChangedEventHandler changed = (_, _) => Dispatcher.BeginInvoke(Sync);
        SystemEvents.UserPreferenceChanged += changed;
        Closed += (_, _) => SystemEvents.UserPreferenceChanged -= changed;
        Sync();
    }

    /// <summary>Scales everything in the window, as the Windows text size setting asks. 1 is normal size.</summary>
    public void ApplyTextScale(double scale)
    {
        scale = TextScale.Clamp(scale);
        Root.LayoutTransform = scale == 1 ? Transform.Identity : new ScaleTransform(scale, scale);
    }

    private void PageScroller_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        bool narrow = e.NewSize.Width < PageMinWidth, low = e.NewSize.Height < PageMinHeight;
        PageScroller.HorizontalScrollBarVisibility = narrow ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled;
        PageScroller.VerticalScrollBarVisibility = low ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled;
        PageHost.Width = narrow ? PageMinWidth - PageHost.Margin.Left - PageHost.Margin.Right : double.NaN;
        PageHost.Height = low ? PageMinHeight - PageHost.Margin.Top - PageHost.Margin.Bottom : double.NaN;
    }

    public ConnectionPage Connection { get; }
    public ReadPage Read { get; }
    public BackupPage Backup { get; }
    public ScubaPage Scuba { get; }
    public RestorePage Restore { get; }

    public void ShowPage(RadioButton nav)
    {
        nav.IsChecked = true; // raises Nav_Checked when it was not already selected
        Show(nav);
    }

    private void Show(RadioButton nav)
    {
        PageHost.Content = pages[nav];
        Title = $"{nav.Content} - {AppTitle}";
    }

    private void Nav_Checked(object sender, RoutedEventArgs e)
    {
        if (pages is not null && sender is RadioButton nav) Show(nav); // pages is null while the window is loading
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
            MessageBox.Show(this, "The log could not be opened. " + ex.Message, AppTitle, MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void ShowAccount()
    {
        var signedIn = session is { SignedIn: true, Connection: not null };
        AccountDot.SetResourceReference(Border.BackgroundProperty, signedIn ? "SignedInDot" : "SidebarMuted");
        AccountText.Text = signedIn ? session.AccountName : "Not signed in";
        AccountText.ToolTip = signedIn ? session.AccountName : null;
        TenantText.Text = signedIn ? "Tenant " + session.Connection!.TenantId : "";
        TenantText.ToolTip = signedIn ? session.Connection!.TenantId : null;
        TenantText.Visibility = signedIn ? Visibility.Visible : Visibility.Collapsed;
    }
}
