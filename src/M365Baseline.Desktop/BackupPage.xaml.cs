using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using M365Baseline.Core;
using Microsoft.Win32;

namespace M365Baseline.Desktop;

public partial class BackupPage : UserControl
{
    private readonly AppSession session;
    private readonly SectionPicker picker = new();
    private CancellationTokenSource? operation;
    private string? lastFolder;

    public BackupPage(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Banners.Attach(StatusBanner, StatusText);
        PickerHost.Content = picker;
        picker.SelectionChanged += UpdateButtons;
        session.Changed += () => { picker.Apply(session.Capabilities); UpdateButtons(); };
        picker.Apply(session.Capabilities);
        UpdateButtons();
    }

    public SectionPicker Picker => picker;

    public bool Busy => operation is not null;

    public void Select(params string[] sectionIds) => picker.Select(sectionIds);

    private void Cancel_Click(object sender, RoutedEventArgs e) => operation?.Cancel();

    private void UpdateButtons()
    {
        BackupButton.IsEnabled = !Busy && session.SignedIn && picker.Selected.Count > 0;
        CancelButton.IsEnabled = Busy;
        OpenFolderButton.IsEnabled = !Busy && lastFolder is not null;
        picker.IsEnabled = !Busy;
        if (!Busy && !session.SignedIn) StatusText.Text = "Sign in on the Connection page to enable backups.";
        else if (!Busy && StatusText.Text.StartsWith("Sign in", StringComparison.Ordinal)) StatusText.Text = "Choose what to back up.";
    }

    private async void Backup_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog { Title = "Choose where to save the backup", InitialDirectory = AppFolders.Output("Backups") };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true) await RunAsync(dialog.FolderName);
    }

    /// <summary>Backs up the ticked parts under <paramref name="parent"/>. Outcomes are shown on the page.</summary>
    public async Task RunAsync(string parent)
    {
        if (Busy) return;
        if (session is not { Reader: { } reader, Connection: { } connection }) { StatusText.Text = "Sign in on the Connection page first."; return; }
        var sections = picker.Selected;
        operation = new CancellationTokenSource();
        lastFolder = null; LogBox.Clear(); ResultGrid.ItemsSource = null;
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        StatusText.Text = sections.Any(s => s.UsesScript) ? "Backing up… A separate sign-in window opens for Exchange and for Teams." : "Backing up…";
        session.Log.Write("Backup", $"Started by {session.AccountName} for tenant {connection.TenantId}:{string.Join(", ", sections.Select(s => s.Id))}");
        try
        {
            var runner = new BackupRunner(new TenantCollector(reader, session.Scripts, session.ScriptDirectory, session.Capabilities));
            var progress = new Progress<string>(line => { LogBox.AppendText(line + Environment.NewLine); LogBox.ScrollToEnd(); session.Log.Write("Backup", line.Trim()); });
            // Off the UI thread: a large tenant means thousands of files to format, hash and write, and the window must stay usable.
            var (target, token) = (new BackupTarget(connection.TenantId, connection.Cloud, session.AccountName), operation.Token);
            var result = await Task.Run(() => runner.RunAsync(sections, target, parent, progress, token));
            lastFolder = result.Folder; ResultGrid.ItemsSource = result.Sections;
            StatusText.Text = (result.Complete ? "Backup complete." : "Backup saved, but INCOMPLETE. See what was not collected below and in the log.") +
                (result.SkippedCount == 0 ? "" : $" {result.SkippedCount} feature(s) skipped because they are not available to this tenant or to your account.") + $"\n{result.Folder}";
            foreach (var issue in result.Sections.SelectMany(s => s.Issues)) session.Log.Write("Backup", "ISSUE " + issue);
            foreach (var skip in result.Sections.SelectMany(s => s.Skipped)) session.Log.Write("Backup", "SKIPPED " + skip);
            session.Log.Write("Backup", $"Saved {result.Sections.Sum(s => s.Files)} file(s) to {result.Folder}. Complete: {result.Complete}.");
        }
        catch (OperationCanceledException) { StatusText.Text = "Backup canceled. Nothing was saved."; session.Log.Write("Backup", "Canceled."); }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            StatusText.Text = "Backup was not saved. " + ex.Message;
            session.Log.Error("Backup", ex);
        }
        finally { operation?.Dispose(); operation = null; focus.End(UpdateButtons, BackupButton); }
    }

    private void OpenFolder_Click(object sender, RoutedEventArgs e)
    {
        if (lastFolder is null || !Directory.Exists(lastFolder)) { StatusText.Text = "The backup folder no longer exists."; return; }
        try { Process.Start(new ProcessStartInfo(lastFolder) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception) { StatusText.Text = $"The backup folder could not be opened. {ex.Message}\n{lastFolder}"; }
    }
}
