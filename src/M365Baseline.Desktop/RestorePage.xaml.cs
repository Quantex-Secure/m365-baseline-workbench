using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Security.Cryptography;
using System.Windows;
using System.Windows.Controls;
using M365Baseline.Core;
using Microsoft.Identity.Client;
using Microsoft.Win32;

namespace M365Baseline.Desktop;

/// <summary>
/// Restores the conditional access part of a backup into a different tenant. It signs in to the target with its
/// own app registration, separate from the read-only sign-in the rest of the app uses.
/// </summary>
public partial class RestorePage : UserControl
{
    private readonly AppSession session;
    private readonly Dictionary<string, string> decisions = new(StringComparer.OrdinalIgnoreCase);
    private ConditionalAccessBackupFile? backup;
    private GraphAuthentication? authentication;
    private HttpClient? http;
    private GraphReader? reader;
    private GraphWriter? writer;
    private RestorePlan? plan;
    private CancellationTokenSource? operation;

    public RestorePage(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Banners.Attach(StatusBanner, StatusText);
        Live.Follow(BackupText); Live.Follow(TargetText); Live.Follow(PlanTitle);
        CloudBox.ItemsSource = Enum.GetValues<GraphCloud>();
        CloudBox.SelectedItem = GraphCloud.Global;
        SetupCommand.Text = $"pwsh -File \"{Path.Combine(session.ScriptDirectory, BackupCatalog.SetupScript)}\" -TenantId <new-tenant-id> -ForConditionalAccessRestore -GrantAdminConsent";
        var savedIssue = "";
        try { if (session.Store.LoadRestore() is { } saved) { TenantBox.Text = saved.TenantId; ClientBox.Text = saved.ClientId; CloudBox.SelectedItem = saved.Cloud; } }
        catch (InvalidDataException ex) { savedIssue = "The saved target details could not be read, so enter them again. " + ex.Message + "\n"; session.Log.Error("Restore", ex); }
        StatusText.Text = savedIssue + "Choose a backup, sign in to the new tenant, then build the plan. Building the plan only reads.";
        UpdateButtons();
    }

    public bool Busy => operation is not null;
    private string JournalDirectory => Path.Combine(Path.GetDirectoryName(session.Log.Folder) ?? session.Log.Folder, "RestoreJournals");

    /// <summary>One choice for a reference. It prints as its text, which is what a screen reader reads for a list item.</summary>
    public sealed record ReferenceOption(string Key, string Value)
    {
        public override string ToString() => Value;
    }

    /// <summary>One row of the reference table. Changing the decision makes the plan stale.</summary>
    public sealed class ReferenceRow(ReferenceChoice choice, Action<ReferenceRow> changed) : INotifyPropertyChanged
    {
        private string decision = choice.Decision;
        public string Key => choice.Key;
        public string Kind => choice.Kind == ReferenceKind.ServicePrincipal ? "Service principal" : choice.Kind.ToString();
        public string Name => choice.SourceName + (choice.InExclusion ? "  · excluded from a policy" : "");
        public string UsedBy => choice.UsedBy;
        public IReadOnlyList<ReferenceOption> Options { get; } =
        [
            new("", "— decide —"),
            .. choice.Kind == ReferenceKind.Application ? new[] { new ReferenceOption(ConditionalAccessRestorer.Keep, "Keep the same app ID") } : [],
            .. choice.Candidates.Select(c => new ReferenceOption(c.Key, "Match: " + c.Value)),
            new(ConditionalAccessRestorer.Remove, "Remove from the policy")
        ];
        public string Decision
        {
            get => decision;
            set { if (decision == (value ?? "")) return; decision = value ?? ""; PropertyChanged?.Invoke(this, new(nameof(Decision))); changed(this); }
        }
        public event PropertyChangedEventHandler? PropertyChanged;
    }

    private void UpdateButtons()
    {
        var signedIn = reader is not null && writer is not null;
        BrowseButton.IsEnabled = SignInButton.IsEnabled = TenantBox.IsEnabled = ClientBox.IsEnabled = CloudBox.IsEnabled = !Busy;
        SignOutButton.IsEnabled = !Busy && signedIn;
        PlanButton.IsEnabled = !Busy && signedIn && backup is not null;
        CancelButton.IsEnabled = Busy;
        ReferenceGrid.IsEnabled = !Busy;
        AcknowledgeBox.IsEnabled = !Busy;
        ApplyButton.IsEnabled = !Busy && plan is { CreateCount: > 0 } && AcknowledgeBox.IsChecked == true;
    }

    private void Browse_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog { Title = "Choose a backup folder (m365-backup-…)", InitialDirectory = AppFolders.Output("Backups") };
        if (dialog.ShowDialog(Window.GetWindow(this)) == true) LoadBackup(dialog.FolderName);
    }

    /// <summary>Loads and verifies a backup folder. Outcomes are shown on the page.</summary>
    public void LoadBackup(string folder)
    {
        try
        {
            backup = ConditionalAccessBackupFile.Load(folder);
            decisions.Clear();
            BackupText.Text = $"{Path.GetFileName(backup.Folder)}\nFrom tenant {backup.TenantId}, taken {backup.CreatedUtc}\n" +
                $"{backup.Policies.Count} policies · {backup.Locations.Count} named locations · {backup.Strengths.Count} authentication strengths · {backup.Contexts.Count} authentication contexts" +
                (backup.References.Count == 0 && backup.Policies.Count > 0 ? "\nThis backup has no recorded names for referenced users, groups and apps. Take a new backup with this version to get them." : "") +
                (backup.Incomplete ? $"\nWARNING: when this backup was taken, Conditional access was marked {backup.Status} and may be missing objects. {string.Join(" ", backup.Issues.Take(3))}" : "");
            session.Log.Write("Restore", $"Backup loaded: {backup.Folder} (tenant {backup.TenantId}).");
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            backup = null; BackupText.Text = "No backup chosen."; StatusText.Text = "The backup could not be used. " + ex.Message;
            session.Log.Error("Restore", ex);
        }
        ClearPlan(); UpdateButtons();
    }

    private async void SignIn_Click(object sender, RoutedEventArgs e)
    {
        if (Busy) return;
        if (!Fields.IsId(TenantBox, "directory (tenant) ID of the new tenant", StatusText) || !Fields.IsId(ClientBox, "restore application (client) ID", StatusText)) return;
        GraphConnection connection;
        try
        {
            connection = new GraphConnection(TenantBox.Text.Trim(), ClientBox.Text.Trim(), (GraphCloud)(CloudBox.SelectedItem ?? GraphCloud.Global));
            connection.Validate();
            connection = connection with { TenantId = Guid.Parse(connection.TenantId).ToString(), ClientId = Guid.Parse(connection.ClientId).ToString() };
            session.Store.SaveRestore(connection);
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException or CryptographicException) { StatusText.Text = ex.Message; return; }
        operation = new CancellationTokenSource();
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        StatusText.Text = "Complete sign-in to the target tenant in your browser…";
        try
        {
            ClearTarget();
            // This sign-in can write to the tenant, so it is never saved: it ends when the app closes.
            var signIn = await GraphAuthentication.CreateAsync(connection, session.Store.DirectoryPath, persist: false);
            try { await signIn.SignInAsync(operation.Token); } catch { signIn.Dispose(); throw; }
            authentication = signIn;
            http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, DefaultProxyCredentials = System.Net.CredentialCache.DefaultCredentials }) { Timeout = TimeSpan.FromSeconds(90) };
            UseTarget(new GraphReader(http, connection, signIn.GetTokenAsync), new GraphWriter(http, connection, signIn.GetTokenAsync), signIn.AccountName);
            StatusText.Text = "Signed in to the target tenant. Build the plan to see what would be created; that step only reads.";
        }
        catch (OperationCanceledException) { StatusText.Text = "Sign-in canceled."; }
        catch (MsalException ex)
        {
            StatusText.Text = $"Microsoft sign-in failed ({ex.ErrorCode}). Check the target tenant ID, the restore app's client ID, its http://localhost redirect URI and admin consent.";
            session.Log.Write("Restore", $"ERROR target sign-in failed ({ex.ErrorCode}): {ex.Message}");
        }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException or CryptographicException or HttpRequestException
            or Microsoft.Identity.Client.Extensions.Msal.MsalCachePersistenceException)
        {
            StatusText.Text = "Sign-in to the target tenant failed. " + ex.Message; session.Log.Error("Restore", ex);
        }
        finally { operation?.Dispose(); operation = null; focus.End(UpdateButtons, SignInButton); }
    }

    /// <summary>Sets the target tenant connection directly. Used by sign-in and by automated checks.</summary>
    public void UseTarget(GraphReader targetReader, GraphWriter targetWriter, string account)
    {
        reader = targetReader; writer = targetWriter;
        TargetText.Text = $"Target: {account}\nTenant {targetReader.Connection.TenantId}";
        session.Log.Write("Restore", $"Signed in to target tenant {targetReader.Connection.TenantId} as {account}.");
        ClearPlan(); UpdateButtons();
    }

    private async void SignOut_Click(object sender, RoutedEventArgs e)
    {
        var focus = new FocusHandOff(SignOutButton); // signing out disables Sign out
        try { if (authentication is not null) await authentication.SignOutAsync(); }
        catch (Exception ex) when (ex is MsalException or IOException or UnauthorizedAccessException or CryptographicException or InvalidOperationException) { session.Log.Error("Restore", ex); }
        ClearTarget(); ClearPlan();
        StatusText.Text = "Signed out of the target tenant.";
        UpdateButtons();
        focus.Settle(SignInButton, TenantBox);
    }

    private void ClearTarget()
    {
        authentication?.Dispose(); http?.Dispose();
        authentication = null; http = null; reader = null; writer = null;
        TargetText.Text = "Not signed in to a target tenant.";
    }

    private void ClearPlan()
    {
        plan = null;
        PlanGrid.ItemsSource = null; ReferenceGrid.ItemsSource = null;
        ReferencePanel.Visibility = Visibility.Collapsed;
        AcknowledgeBox.IsChecked = false; AcknowledgeBox.Visibility = Visibility.Collapsed;
        PlanTitle.Text = "Plan";
    }

    private async void Plan_Click(object sender, RoutedEventArgs e) => await BuildPlanAsync();

    /// <summary>Reads the target tenant and shows what a restore would create. Nothing is written.</summary>
    public async Task BuildPlanAsync()
    {
        if (Busy || backup is null || reader is null || writer is null) return;
        operation = new CancellationTokenSource();
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        StatusText.Text = "Reading the target tenant and building the plan…";
        try
        {
            var restorer = new ConditionalAccessRestorer(reader, writer, JournalDirectory);
            var built = await restorer.PlanAsync(backup, decisions, operation.Token);
            ShowPlan(built);
        }
        catch (OperationCanceledException) { StatusText.Text = "Planning canceled."; }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or GraphRequestException or HttpRequestException or IOException)
        {
            ClearPlan();
            StatusText.Text = "The plan could not be built. " + ex.Message;
            session.Log.Error("Restore", ex);
        }
        finally { operation?.Dispose(); operation = null; focus.End(UpdateButtons, PlanButton); }
    }

    private void ShowPlan(RestorePlan built)
    {
        plan = built;
        // Remember pre-selected matches, so a rebuild keeps them and they are visible in the log.
        foreach (var reference in built.References.Where(r => r.Decided)) decisions[reference.Key] = reference.Decision;
        ReferenceGrid.ItemsSource = built.References.Select(r => new ReferenceRow(r, DecisionChanged)).ToArray();
        ReferencePanel.Visibility = built.References.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        PlanGrid.ItemsSource = built.Items.Select(i => new { i.Kind, i.Name, Action = i.ActionText, i.Note }).ToArray();
        PlanTitle.Text = "Plan";
        var undecided = built.References.Count(r => !r.Decided);
        AcknowledgeBox.IsChecked = false;
        AcknowledgeBox.Visibility = built.CreateCount > 0 ? Visibility.Visible : Visibility.Collapsed;
        AcknowledgeText.Text = $"I have reviewed the plan. Create {built.CreateCount} object(s) in tenant {built.TargetTenantId}. Policies are created in report-only mode.";
        StatusText.Text = $"Plan for tenant {built.TargetTenantId}: {built.CreateCount} to create, {built.Items.Count(i => i.Action is RestoreAction.AlreadyExists or RestoreAction.BuiltIn)} skipped, {built.BlockedCount} blocked. Nothing has been written." +
            (undecided == 0 ? "" : $"\n{undecided} reference(s) still need a decision in the table below. Decide them, then build the plan again.");
        session.Log.Write("Restore", $"Plan for target {built.TargetTenantId} from backup of {built.SourceTenantId}: {built.CreateCount} create, {built.BlockedCount} blocked, {undecided} undecided reference(s).");
    }

    private void DecisionChanged(ReferenceRow row)
    {
        if (row.Decision.Length == 0) decisions.Remove(row.Key); else decisions[row.Key] = row.Decision;
        // The plan on screen no longer matches the decisions, so it cannot be applied until it is rebuilt.
        plan = null;
        AcknowledgeBox.IsChecked = false; AcknowledgeBox.Visibility = Visibility.Collapsed;
        PlanTitle.Text = "Plan (out of date: build the plan again)";
        UpdateButtons();
    }

    private void Acknowledge_Changed(object sender, RoutedEventArgs e) => UpdateButtons();

    private async void Apply_Click(object sender, RoutedEventArgs e)
    {
        if (plan is null) return;
        var answer = MessageBox.Show(Window.GetWindow(this),
            $"Create {plan.CreateCount} object(s) in tenant {plan.TargetTenantId}?\n\nThis changes that tenant. Policies are created in report-only mode and nothing existing is changed. This app has no undo: anything created must be removed by hand in the Entra admin center.",
            "Restore conditional access", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No);
        if (answer == MessageBoxResult.Yes) await ApplyAsync();
    }

    /// <summary>Creates what the current plan says. Called after the user has acknowledged and confirmed.</summary>
    public async Task ApplyAsync()
    {
        if (Busy || plan is null || reader is null || writer is null || AcknowledgeBox.IsChecked != true) return;
        var applying = plan;
        plan = null; // a plan is used once
        operation = new CancellationTokenSource();
        var focus = WorkFocus.Begin(this, CancelButton, UpdateButtons);
        LogBox.Clear();
        StatusText.Text = "Creating in the target tenant…";
        session.Log.Write("Restore", $"Applying to target {applying.TargetTenantId}: {applying.CreateCount} object(s).");
        var restorer = new ConditionalAccessRestorer(reader, writer, JournalDirectory);
        try
        {
            var progress = new Progress<string>(line => { LogBox.AppendText(line + Environment.NewLine); LogBox.ScrollToEnd(); session.Log.Write("Restore", line); });
            var outcomes = await restorer.ApplyAsync(applying, progress, operation.Token);
            PlanGrid.ItemsSource = outcomes.Select(o => new { o.Kind, o.Name, Action = o.Result, Note = o.Created ? $"{o.Message} New ID {o.NewId}" : o.Message }).ToArray();
            PlanTitle.Text = "What was created";
            var failed = outcomes.Count(o => !o.Created);
            var notReportOnly = outcomes.Count(o => o.Created && o.Message.StartsWith("CREATED, BUT", StringComparison.Ordinal));
            var canceled = operation.IsCancellationRequested;
            var journal = restorer.JournalIssue.Length == 0 ? $"Journal: {restorer.JournalPath}"
                : $"NOTE: the journal could not be written ({restorer.JournalIssue}). The table below and today's log are the record of this restore.";
            StatusText.Text =
                (notReportOnly > 0 ? $"Restore INCOMPLETE: {notReportOnly} policy(ies) were created but are NOT in report-only mode. Check them in the target tenant now.\n" : "") +
                (canceled ? $"Restore canceled part-way: {outcomes.Count - failed} created, {failed} not created. Nothing created was removed."
                    : failed == 0 ? $"Restore complete: {outcomes.Count} object(s) created in tenant {applying.TargetTenantId}."
                    : $"Restore INCOMPLETE: {outcomes.Count - failed} created, {failed} not created. See the reasons below.") +
                $"\nPolicies are in report-only mode. Named locations are created not trusted. Review each one in the Entra admin center before enabling it.\n{journal}";
            session.Log.Write("Restore", $"Finished{(canceled ? " (canceled)" : "")}: {outcomes.Count - failed} created, {failed} not created, {notReportOnly} not report-only. {journal}");
        }
        catch (OperationCanceledException)
        {
            StatusText.Text = $"Restore canceled part-way. Some objects may have been created; the journal lists them: {restorer.JournalPath}";
            session.Log.Write("Restore", "Canceled part-way. Journal " + restorer.JournalPath);
        }
        catch (Exception ex) when (ex is GraphRequestException or HttpRequestException)
        {
            StatusText.Text = $"Restore stopped part-way and did not complete. {ex.Message}\nSome objects may have been created; the journal lists them: {restorer.JournalPath}";
            session.Log.Error("Restore", ex);
        }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            StatusText.Text = "Restore could not start. " + ex.Message;
            session.Log.Error("Restore", ex);
        }
        finally
        {
            AcknowledgeBox.IsChecked = false; AcknowledgeBox.Visibility = Visibility.Collapsed;
            operation?.Dispose(); operation = null; focus.End(UpdateButtons, PlanButton);
        }
    }

    private void Cancel_Click(object sender, RoutedEventArgs e) => operation?.Cancel();

    private void Journal_Click(object sender, RoutedEventArgs e)
    {
        try { Directory.CreateDirectory(JournalDirectory); Process.Start(new ProcessStartInfo(JournalDirectory) { UseShellExecute = true }); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or Win32Exception) { StatusText.Text = "The journal folder could not be opened. " + ex.Message; }
    }
}
