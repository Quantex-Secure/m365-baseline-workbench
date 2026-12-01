using System.IO;
using System.Security.Cryptography;
using System.Windows;
using System.Windows.Controls;
using M365Baseline.Core;
using Microsoft.Identity.Client;
using Microsoft.Identity.Client.Extensions.Msal;

namespace M365Baseline.Desktop;

public partial class ConnectionPage : UserControl
{
    private readonly AppSession session;
    private CancellationTokenSource? signIn;

    public ConnectionPage(AppSession session)
    {
        this.session = session;
        InitializeComponent();
        Banners.Attach(StatusBanner, StatusText);
        CloudBox.ItemsSource = Enum.GetValues<GraphCloud>();
        CloudBox.SelectedItem = GraphCloud.Global;
        PermissionText.Text = string.Join("\n", BackupCatalog.Sections.SelectMany(s => s.Sources.Select(source => (source.Permission, s.Title)))
            .GroupBy(p => p.Permission).OrderBy(g => g.Key, StringComparer.Ordinal).Select(g => $"{g.Key,-40} {string.Join("; ", g.Select(p => p.Title).Distinct())}"));
        SetupCommand.Text = $"pwsh -File \"{Path.Combine(session.ScriptDirectory, BackupCatalog.SetupScript)}\" -TenantId <your-tenant-id>";
        try
        {
            if (session.Connection is { } active) Fill(active);
            else if (session.Store.Load() is { } saved) { Fill(saved); StatusText.Text = "Saved connection loaded. Sign in to continue."; }
        }
        catch (InvalidDataException ex) { StatusText.Text = ex.Message; }
        session.Changed += UpdateButtons;
        UpdateButtons();
    }

    private void Fill(GraphConnection connection)
    {
        TenantBox.Text = connection.TenantId; ClientBox.Text = connection.ClientId; CloudBox.SelectedItem = connection.Cloud;
    }

    private GraphConnection Read()
    {
        var connection = new GraphConnection(TenantBox.Text.Trim(), ClientBox.Text.Trim(), (GraphCloud)(CloudBox.SelectedItem ?? GraphCloud.Global));
        connection.Validate();
        return connection with { TenantId = Guid.Parse(connection.TenantId).ToString(), ClientId = Guid.Parse(connection.ClientId).ToString() };
    }

    private void UpdateButtons()
    {
        var busy = signIn is not null;
        SignInButton.IsEnabled = SaveButton.IsEnabled = !busy;
        SignOutButton.IsEnabled = !busy && session.SignedIn;
        CancelButton.IsEnabled = busy;
        TenantBox.IsEnabled = ClientBox.IsEnabled = CloudBox.IsEnabled = !busy;
        if (!busy && session.SignedIn)
        {
            var offered = BackupCatalog.Sections.Count(session.Capabilities.Allows);
            var can = session.Capabilities;
            StatusText.Text = $"Signed in as {session.AccountName}.\n{can.Summary}\n{can.RoleSummary}\n{can.ScopeSummary}\n" +
                $"{offered} of {BackupCatalog.Sections.Count} parts are offered to you on the Read and Back up pages." + (can.Note.Length == 0 ? "" : "\n" + can.Note);
        }
    }

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        try { session.Store.Save(Read()); StatusText.Text = "Connection saved for your Windows account."; }
        catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException or CryptographicException) { StatusText.Text = ex.Message; }
    }

    private async void SignIn_Click(object sender, RoutedEventArgs e)
    {
        if (signIn is not null) return;
        try
        {
            var connection = Read();
            session.Store.Save(connection);
            signIn = new CancellationTokenSource();
            UpdateButtons();
            StatusText.Text = "Complete sign-in in your browser…";
            await session.SignInAsync(connection, signIn.Token);
            session.Log.Write("Connection", $"Signed in as {session.AccountName} to tenant {connection.TenantId} ({connection.Cloud}), client {connection.ClientId}.");
        }
        catch (OperationCanceledException) { StatusText.Text = "Sign-in canceled."; session.Log.Write("Connection", "Sign-in canceled."); }
        catch (MsalException ex)
        {
            StatusText.Text = $"Microsoft sign-in failed ({ex.ErrorCode}). Check the tenant and client IDs, the http://localhost redirect URI, admin consent and any Conditional Access requirement. Details are in the log.";
            session.Log.Write("Connection", $"ERROR sign-in failed ({ex.ErrorCode}): {ex.Message}");
        }
        catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or IOException or UnauthorizedAccessException or CryptographicException or MsalCachePersistenceException)
        {
            StatusText.Text = ex is CryptographicException or MsalCachePersistenceException ? "The connection or sign-in cache could not be saved securely for this Windows user. " + ex.Message : ex.Message;
            session.Log.Error("Connection", ex);
        }
        finally { signIn?.Dispose(); signIn = null; UpdateButtons(); }
    }

    private async void SignOut_Click(object sender, RoutedEventArgs e)
    {
        try { await session.SignOutAsync(); StatusText.Text = "Signed out. The saved connection is kept. Your browser's Microsoft session may still be signed in."; }
        catch (MsalException ex) { StatusText.Text = $"Sign-out failed ({ex.ErrorCode})."; }
    }

    private void Cancel_Click(object sender, RoutedEventArgs e) => signIn?.Cancel();
}
