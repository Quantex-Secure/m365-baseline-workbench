using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using M365Baseline.Core;
using Microsoft.Win32;

namespace M365Baseline.Desktop;

public partial class ScubaPage : UserControl
{
    private const string AllProducts = "All products", AllResults = "All results";
    private const string InstallHelp = "ScubaGear is not installed for Windows PowerShell 5.1. Open a Windows PowerShell window and run:\n    Install-Module -Name ScubaGear -Scope CurrentUser\n    Install-ScubaDependencies\nThen choose Check again.";
    private readonly AppSession session;
    private readonly List<CheckBox> products = [];
    private CancellationTokenSource? operation;
    private ScubaReport? report;
    private bool installed;

    public ScubaPage(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Banners.Attach(StatusBanner, StatusText);
        Live.Follow(ShownText);
        foreach (var (key, title, isDefault) in ScubaCatalog.Products)
        {
            var choice = new CheckBox { Content = title, Tag = key, IsChecked = isDefault };
            choice.Checked += (_, _) => UpdateButtons(); choice.Unchecked += (_, _) => UpdateButtons();
            products.Add(choice); ProductList.Children.Add(choice);
        }
        EnvironmentBox.ItemsSource = ScubaCatalog.Environments;
        EnvironmentBox.SelectedItem = ScubaCatalog.DefaultEnvironment(session.Connection?.Cloud ?? GraphCloud.Global);
        CertificateHelp.Text = "Create the service principal once with the bundled script, in Windows PowerShell 5.1 (add -WhatIf to preview):\n" +
            $"    & \"{Path.Combine(session.ScriptDirectory, ScubaCatalog.ServicePrincipalScript)}\"\n" +
            "It is a privileged identity: anyone who can use its certificate can read the tenant's configuration without signing in. " +
            "The certificate must be in this Windows account's personal certificate store.";
        try
        {
            if (session.Store.LoadScuba() is { } saved)
            {
                ScubaAppIdBox.Text = saved.AppId; ThumbprintBox.Text = saved.Thumbprint; OrganizationBox.Text = saved.Organization;
                CertificateChoice.IsChecked = saved.UseCertificate;
            }
        }
        catch (InvalidDataException ex) { StatusText.Text = ex.Message; }
        session.Changed += () =>
        {
            if (Busy) return;
            if (session.Connection is { } c) EnvironmentBox.SelectedItem = ScubaCatalog.DefaultEnvironment(c.Cloud);
            if (OrganizationBox.Text.Length == 0 && session.InitialDomain.Length > 0) OrganizationBox.Text = session.InitialDomain;
        };
        ResetFilters();
        UpdateButtons();
        Loaded += async (_, _) => { if (!installed && !Busy) await CheckInstallAsync(); };
    }

    public bool Busy => operation is not null;

    private IReadOnlyCollection<string> SelectedProducts => products.Where(c => c.IsChecked == true).Select(c => (string)c.Tag).ToArray();

    private bool UseCertificate => CertificateChoice.IsChecked == true;

    /// <summary>The certificate details as entered. Validated when a comparison starts.</summary>
    private ScubaCertificate Certificate => new(ScubaAppIdBox.Text.Trim(), ThumbprintBox.Text.Replace(" ", "").Trim(), OrganizationBox.Text.Trim());

    private void UpdateButtons()
    {
        if (RunButton is null || SignOutButton is null) return; // Raised while the page is still loading.
        RunButton.IsEnabled = !Busy && installed && products.Any(c => c.IsChecked == true);
        CancelButton.IsEnabled = Busy;
        CheckButton.IsEnabled = OpenResultsButton.IsEnabled = ProductList.IsEnabled = EnvironmentBox.IsEnabled = !Busy;
        InteractiveChoice.IsEnabled = CertificateChoice.IsEnabled = CertificatePanel.IsEnabled = !Busy;
        CertificatePanel.Visibility = UseCertificate ? Visibility.Visible : Visibility.Collapsed;
        OpenReportButton.IsEnabled = report?.HtmlReportPath is not null;
        SignOutButton.IsEnabled = !Busy && session.ScubaSession.Open;
    }

    private void SignInMode_Changed(object sender, RoutedEventArgs e) => UpdateButtons();
    private void Certificate_Changed(object sender, RoutedEventArgs e) => UpdateButtons();

    private void SignOut_Click(object sender, RoutedEventArgs e)
    {
        var focus = new FocusHandOff(SignOutButton); // signing out disables Sign ScubaGear out
        session.ScubaSession.Close();
        session.Log.Write("SCuBA", "ScubaGear session closed; the next comparison signs in again.");
        StatusText.Text = "ScubaGear is signed out. The next comparison as you will prompt for each product again.";
        UpdateButtons();
        focus.Settle(RunButton, OpenResultsButton);
    }

    private async void Check_Click(object sender, RoutedEventArgs e) => await CheckInstallAsync();

    /// <summary>Looks for the ScubaGear module in Windows PowerShell 5.1 and shows what to do when it is missing.</summary>
    public async Task CheckInstallAsync()
    {
        if (Busy) return;
        operation = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons); // Check again is disabled while it runs
        InstallText.Text = "Checking for ScubaGear…";
        try
        {
            var version = await ScriptModules.InstalledVersionAsync(session.Scripts, session.ScriptDirectory, ScubaCatalog.Module, windowsPowerShell: true, operation.Token);
            installed = version is not null;
            InstallText.Text = installed ? $"ScubaGear {version} is installed. If this is its first use, run Install-ScubaDependencies once in Windows PowerShell." : InstallHelp;
        }
        catch (Exception ex) when (ex is OperationCanceledException or InvalidOperationException or FileNotFoundException)
        {
            installed = false;
            InstallText.Text = "Could not check for ScubaGear. " + (ex is OperationCanceledException ? "The check timed out." : ex.Message);
        }
        finally
        {
            operation?.Dispose(); operation = null; focus.End(UpdateButtons, CheckButton);
            Banners.Colour(InstallBanner, Banners.Kind(InstallText.Text));
            Live.Announce(InstallText);
        }
    }

    private async void Run_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog { Title = "Choose where ScubaGear saves its reports", InitialDirectory = AppFolders.Output("ScubaReports") };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true) await RunAsync(dialog.FolderName);
    }

    /// <summary>Runs ScubaGear, writing its reports under <paramref name="outPath"/>, then shows the results.</summary>
    public async Task RunAsync(string outPath)
    {
        if (Busy) return;
        ScubaCertificate? certificate = null;
        if (UseCertificate)
        {
            certificate = Certificate;
            try { certificate.Validate(); }
            catch (InvalidDataException ex)
            {
                // Validation stops at the first field that is wrong and names it; put focus there.
                Fields.Reject(ex.Message.Contains("thumbprint", StringComparison.Ordinal) ? ThumbprintBox : ex.Message.Contains("domain", StringComparison.Ordinal) ? OrganizationBox : ScubaAppIdBox, StatusText, ex.Message);
                return;
            }
        }
        try { session.Store.Save(new ScubaSignIn(UseCertificate, ScubaAppIdBox.Text.Trim(), ThumbprintBox.Text.Replace(" ", "").Trim(), OrganizationBox.Text.Trim())); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.Cryptography.CryptographicException) { session.Log.Error("SCuBA", ex); }
        var reusing = certificate is null && session.ScubaSession.Open;
        operation = new CancellationTokenSource();
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        LogBox.Clear(); LogExpander.IsExpanded = true;
        StatusText.Text = certificate is not null ? "ScubaGear is running with its certificate. No sign-in prompts are expected. This can take several minutes."
            : reusing ? "ScubaGear is running. Products you already signed in for should not prompt again. This can take several minutes."
            : "ScubaGear is running. Complete each Microsoft sign-in window that opens: one per product, this first time. This can take several minutes.";
        session.Log.Write("SCuBA", $"Started: {string.Join(", ", SelectedProducts)} ({EnvironmentBox.SelectedItem}), output {outPath}, sign-in: " +
            (certificate is null ? (reusing ? "interactive, session reused" : "interactive") : $"certificate, app {certificate.AppId}, {certificate.Organization}"));
        try
        {
            var runner = new ScubaRunner(session.Scripts, session.ScriptDirectory, session.ScubaSession);
            var result = await runner.RunAsync(SelectedProducts, (string)EnvironmentBox.SelectedItem, outPath,
                line => { session.Log.Write("SCuBA", line); Dispatcher.BeginInvoke(() => { LogBox.AppendText(line + Environment.NewLine); LogBox.ScrollToEnd(); }); }, operation.Token, certificate);
            LogExpander.IsExpanded = false;
            LoadReport(result);
            session.Log.Write("SCuBA", $"Finished: {result.Count("Fail")} fail, {result.Count("Warning")} warning, {result.Count("Pass")} pass. Results: {result.ResultsPath}");
        }
        catch (OperationCanceledException) { StatusText.Text = "Comparison canceled."; session.Log.Write("SCuBA", "Canceled."); }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            StatusText.Text = "Comparison did not complete. " + ex.Message + (certificate is null ? "" :
                " With certificate sign-in, check that the certificate is in this Windows account's personal store, has not expired, and that the service principal has the permissions for the ticked products.");
            session.Log.Error("SCuBA", ex);
        }
        finally { operation?.Dispose(); operation = null; focus.End(UpdateButtons, RunButton); }
    }

    private void OpenResults_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Title = "Open ScubaGear results", Filter = "ScubaGear results (ScubaResults*.json)|ScubaResults*.json|JSON (*.json)|*.json" };
        if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
        try { LoadReport(ScubaResults.Load(dialog.FileName)); }
        catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException) { StatusText.Text = "Results could not be opened. " + ex.Message; }
    }

    public void LoadReport(ScubaReport loaded)
    {
        report = loaded;
        var mismatch = session.Connection is { } connection && Guid.TryParse(loaded.TenantId, out var tenant) && tenant != Guid.Parse(connection.TenantId)
            ? "\nNOTE: these results are for a different tenant than the one on the Connection page." : "";
        StatusText.Text = $"{loaded.TenantName} · tenant {loaded.TenantId} · ScubaGear {loaded.ToolVersion} · {loaded.Timestamp}\n" +
            $"{loaded.Count("Fail")} fail · {loaded.Count("Warning")} warning · {loaded.Count("Pass")} pass · {loaded.Count("N/A")} not applicable · {loaded.Controls.Count} controls" + mismatch;
        int fail = loaded.Count("Fail") + loaded.Count("Error"), warning = loaded.Count("Warning"), pass = loaded.Count("Pass");
        FailCount.Text = fail.ToString(); WarningCount.Text = warning.ToString(); PassCount.Text = pass.ToString();
        OtherCount.Text = (loaded.Controls.Count - fail - warning - pass).ToString();
        TilePanel.Visibility = Visibility.Visible;
        ResetFilters();
        UpdateButtons();
    }

    private void ResetFilters()
    {
        IReadOnlyList<ScubaControl> controls = report?.Controls ?? [];
        ProductFilter.ItemsSource = new[] { AllProducts }.Concat(controls.Select(c => c.Product).Distinct().Order()).ToArray();
        ResultFilter.ItemsSource = new[] { AllResults }.Concat(controls.Select(c => c.Result).Distinct().Order()).ToArray();
        ProductFilter.SelectedIndex = 0; ResultFilter.SelectedIndex = 0;
        Filter();
    }

    private void Filter_Changed(object sender, RoutedEventArgs e) => Filter();

    private void Filter()
    {
        if (ControlGrid is null || SearchBox is null) return; // Raised while the page is still loading.
        var product = ProductFilter.SelectedIndex <= 0 ? null : ProductFilter.SelectedItem as string;
        var result = ResultFilter.SelectedIndex <= 0 ? null : ResultFilter.SelectedItem as string;
        var text = SearchBox.Text.Trim();
        var shown = report?.Controls.Where(c => (product is null || c.Product == product) && (result is null || c.Result == result) &&
            (c.ControlId + " " + c.Requirement + " " + c.Details).Contains(text, StringComparison.OrdinalIgnoreCase)).ToArray() ?? [];
        ControlGrid.ItemsSource = shown;
        ShownText.Text = report is null ? "Run an assessment or open existing results." : $"Showing {shown.Length} of {report.Controls.Count}";
    }

    private void OpenReport_Click(object sender, RoutedEventArgs e)
    {
        if (report?.HtmlReportPath is not { } path) return;
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception) { StatusText.Text = $"The report could not be opened. {ex.Message}\n{path}"; }
    }

    private void Cancel_Click(object sender, RoutedEventArgs e) => operation?.Cancel();
}
