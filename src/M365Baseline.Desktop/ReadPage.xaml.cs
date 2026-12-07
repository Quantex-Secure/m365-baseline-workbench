using System.IO;
using System.Windows;
using System.Windows.Controls;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

/// <summary>Reads the ticked parts of the tenant and shows them on screen. Nothing is written to disk.</summary>
public partial class ReadPage : UserControl
{
    private const string AllParts = "All parts read";
    private readonly AppSession session;
    private readonly SectionPicker picker = new();
    private CancellationTokenSource? operation;
    private TenantSnapshot? snapshot;

    public ReadPage(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Banners.Attach(StatusBanner, StatusText);
        Live.Follow(ShownText);
        PickerHost.Content = picker;
        picker.SelectionChanged += UpdateButtons;
        session.Changed += OnSessionChanged;
        picker.Apply(session.Capabilities);
        ShowSnapshot();
        ShowIdleStatus();
        UpdateButtons();
    }

    public bool Busy => operation is not null;

    public SectionPicker Picker => picker;

    public void Select(params string[] sectionIds) => picker.Select(sectionIds);

    // What is on screen belongs to the tenant it was read from; drop it when the connection changes.
    private void OnSessionChanged()
    {
        picker.Apply(session.Capabilities);
        if (!Busy && snapshot is not null && snapshot.Target.TenantId != session.Connection?.TenantId) { snapshot = null; ShowSnapshot(); }
        ShowIdleStatus();
        UpdateButtons();
    }

    private void UpdateButtons()
    {
        ReadButton.IsEnabled = !Busy && session.SignedIn && picker.Selected.Count > 0;
        CancelButton.IsEnabled = Busy;
        picker.IsEnabled = !Busy;
    }

    private void ShowIdleStatus()
    {
        if (!Busy && snapshot is null)
            StatusText.Text = session.SignedIn ? "Choose what to read." : "Sign in on the Connection page to read the tenant.";
    }

    private async void Read_Click(object sender, RoutedEventArgs e) => await RunAsync();

    private void Cancel_Click(object sender, RoutedEventArgs e) => operation?.Cancel();

    /// <summary>Reads the ticked parts and shows them. Outcomes are shown on the page.</summary>
    public async Task RunAsync()
    {
        if (Busy) return;
        if (session is not { Reader: { } reader, Connection: { } connection }) { StatusText.Text = "Sign in on the Connection page first."; return; }
        var sections = picker.Selected;
        operation = new CancellationTokenSource();
        LogBox.Clear();
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        StatusText.Text = sections.Any(s => s.UsesScript) ? "Reading… A separate sign-in window opens for Exchange and for Teams." : "Reading…";
        session.Log.Write("Read", $"Started by {session.AccountName} for tenant {connection.TenantId}:{string.Join(", ", sections.Select(s => s.Id))}");
        try
        {
            var collector = new TenantCollector(reader, session.Scripts, session.ScriptDirectory, session.Capabilities);
            var progress = new Progress<string>(line => { LogBox.AppendText(line + Environment.NewLine); LogBox.ScrollToEnd(); session.Log.Write("Read", line.Trim()); });
            // Off the UI thread, so formatting thousands of objects does not freeze the window.
            var (target, token) = (new BackupTarget(connection.TenantId, connection.Cloud, session.AccountName), operation.Token);
            snapshot = await Task.Run(() => collector.CollectAsync(sections, target, progress, token));
            foreach (var issue in snapshot.Issues) session.Log.Write("Read", "ISSUE " + issue);
            foreach (var skip in snapshot.Skipped) session.Log.Write("Read", "SKIPPED " + skip);
            session.Log.Write("Read", $"Finished: {snapshot.Items.Count()} items, {snapshot.Issues.Count()} issue(s), {snapshot.Skipped.Count()} skipped as not licensed.");
            ShowSnapshot();
        }
        catch (OperationCanceledException) { StatusText.Text = "Reading canceled. Anything read earlier is still shown."; session.Log.Write("Read", "Canceled."); }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            StatusText.Text = "The tenant could not be read. " + ex.Message;
            session.Log.Error("Read", ex);
        }
        finally { operation?.Dispose(); operation = null; focus.End(UpdateButtons, ReadButton); }
    }

    private void ShowSnapshot()
    {
        PartFilter.ItemsSource = new[] { AllParts }.Concat(snapshot?.Sections.Select(s => s.Section.Title) ?? []).ToArray();
        PartFilter.SelectedIndex = 0;
        var issues = snapshot?.Issues.ToArray() ?? [];
        var skipped = snapshot?.Skipped.ToArray() ?? [];
        IssuesBox.Text = string.Join(Environment.NewLine + Environment.NewLine, issues);
        IssuesPanel.Visibility = issues.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        if (snapshot is not null)
        {
            // Unlicensed features are named but not treated as errors: there is nothing in the tenant to read.
            var skippedNames = string.Join(", ", skipped.Select(s => s.Split(" (")[0]));
            StatusText.Text = $"Tenant {snapshot.Target.TenantId} · read {snapshot.CollectedAt.ToLocalTime():g} · {snapshot.Items.Count()} items in {snapshot.Sections.Count} part(s)" +
                (issues.Length == 0 ? "" : $"\nINCOMPLETE — {issues.Length} thing(s) could not be read. Details are below and in the log.") +
                (skipped.Length == 0 ? "" : $"\nSkipped, not available to this tenant or account ({skipped.Length}): {skippedNames}");
        }
        Filter();
    }

    private void CopyIssues_Click(object sender, RoutedEventArgs e)
    {
        try { Clipboard.SetText(IssuesBox.Text); CopyIssuesButton.Content = "Copied"; }
        catch (System.Runtime.InteropServices.ExternalException) { CopyIssuesButton.Content = "Copy failed — select the text instead"; }
        Live.Announce(CopyIssuesButton);
    }

    private void Filter_Changed(object sender, RoutedEventArgs e) => Filter();

    private void Filter()
    {
        if (ItemGrid is null || SearchBox is null || PartFilter is null) return; // Raised while the page is still loading.
        var part = PartFilter.SelectedIndex <= 0 ? null : PartFilter.SelectedItem as string;
        var text = SearchBox.Text.Trim();
        var shown = snapshot?.Items.Where(i => (part is null || i.Part == part) &&
            (i.Name + " " + i.Type + " " + i.Id).Contains(text, StringComparison.OrdinalIgnoreCase)).ToArray() ?? [];
        ItemGrid.ItemsSource = shown;
        JsonBox.Text = "";
        ShownText.Text = snapshot is null ? "" : $"Showing {shown.Length} of {snapshot.Items.Count()}";
    }

    private void Item_Changed(object sender, SelectionChangedEventArgs e) => JsonBox.Text = ItemGrid.SelectedItem is TenantItem item ? item.Json : "";
}
