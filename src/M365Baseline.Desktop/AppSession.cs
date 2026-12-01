using System.IO;
using System.Net.Http;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

/// <summary>The signed-in tenant, shared by every page. Raises <see cref="Changed"/> when it changes.</summary>
public sealed class AppSession(ConnectionStore? store = null) : IDisposable
{
    private static readonly TimeSpan RequestTimeout = TimeSpan.FromSeconds(90);
    private GraphAuthentication? authentication;
    private HttpClient? http;

    public ConnectionStore Store { get; } = store ?? new ConnectionStore();
    public IScriptRunner Scripts { get; init; } = new PowerShellRunner();
    public AppLog Log { get; init; } = new();
    private IScubaSession? scubaSession;
    /// <summary>ScubaGear's sign-ins, kept for as long as the app is open so later comparisons do not prompt again.</summary>
    public IScubaSession ScubaSession { get => scubaSession ??= new PowerShellScubaSession(ScriptDirectory); init => scubaSession = value; }
    /// <summary>The tenant's initial onmicrosoft.com domain, which ScubaGear's certificate sign-in needs. Empty when unknown.</summary>
    public string InitialDomain { get; private set; } = "";
    public string ScriptDirectory { get; init; } = Path.Combine(AppContext.BaseDirectory, "scripts");
    public GraphConnection? Connection { get; private set; }
    public GraphReader? Reader { get; private set; }
    public string AccountName { get; private set; } = "";
    /// <summary>What the signed-in tenant is licensed for. Unknown until sign-in, which offers every part.</summary>
    public TenantCapabilities Capabilities { get; private set; } = TenantCapabilities.Unknown();
    public bool SignedIn => Reader is not null;
    public event Action? Changed;

    public async Task SignInAsync(GraphConnection connection, CancellationToken ct)
    {
        Clear();
        var signIn = await GraphAuthentication.CreateAsync(connection, Store.DirectoryPath);
        try { await signIn.SignInAsync(ct); }
        catch { signIn.Dispose(); throw; }
        authentication = signIn;
        // Redirects are refused so a bearer token is never forwarded to another host.
        http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, DefaultProxyCredentials = System.Net.CredentialCache.DefaultCredentials }) { Timeout = RequestTimeout };
        var reader = new GraphReader(http, connection, signIn.GetTokenAsync);
        var token = await signIn.GetTokenAsync(ct);
        var capabilities = await ReadCapabilitiesAsync(reader, TokenScopes.Read(token.AccessToken), ct);
        InitialDomain = await ReadInitialDomainAsync(reader, ct);
        Use(reader, signIn.AccountName, capabilities);
    }

    private async Task<string> ReadInitialDomainAsync(GraphReader reader, CancellationToken ct)
    {
        try
        {
            var domains = (await reader.ReadAsync("/v1.0/organization", ct, "$select=verifiedDomains"))
                .SelectMany(o => (o["verifiedDomains"] as System.Text.Json.Nodes.JsonArray)?.OfType<System.Text.Json.Nodes.JsonObject>() ?? []);
            return domains.Where(d => d["isInitial"]?.GetValue<bool>() == true).Select(d => d["name"]?.GetValue<string>()).FirstOrDefault() ?? "";
        }
        catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or InvalidOperationException or HttpRequestException or System.Text.Json.JsonException)
        {
            Log.Write("Connection", "Could not read the tenant's initial domain: " + ex.Message);
            return "";
        }
    }

    /// <summary>
    /// Works out what this sign-in can read: the tenant's licenses, this person's directory roles and the app's
    /// consented permissions. Each lookup stands alone; one that fails stays unknown and hides nothing.
    /// </summary>
    public async Task<TenantCapabilities> ReadCapabilitiesAsync(GraphReader reader, IReadOnlySet<string>? scopes, CancellationToken ct)
    {
        var found = TenantCapabilities.Unknown().WithScopes(scopes);
        found = await TryAsync("licenses", found, async () => found.WithLicenses(await reader.ReadAsync(TenantCapabilities.LicensePath, ct)));
        found = await TryAsync("your roles", found, async () => found.WithRoles(await reader.ReadAsync(TenantCapabilities.RolesPath, ct, TenantCapabilities.RolesQuery)));
        Log.Write("Connection", $"{found.Summary} {found.RoleSummary} {found.ScopeSummary}");
        return found;
    }

    private async Task<TenantCapabilities> TryAsync(string what, TenantCapabilities current, Func<Task<TenantCapabilities>> read)
    {
        try { return await read(); }
        catch (Exception ex) when (ex is GraphRequestException or InvalidDataException or InvalidOperationException or HttpRequestException or System.Text.Json.JsonException)
        {
            Log.Write("Connection", $"ERROR reading {what}: {ex.Message}");
            return current.WithNote($"Could not read {what}: {ex.Message}");
        }
    }

    /// <summary>Sets the reader directly. Used by sign-in and by automated checks.</summary>
    public void Use(GraphReader reader, string accountName, TenantCapabilities? capabilities = null)
    {
        Connection = reader.Connection; Reader = reader; AccountName = accountName;
        Capabilities = capabilities ?? TenantCapabilities.Unknown();
        Changed?.Invoke();
    }

    public async Task SignOutAsync()
    {
        if (authentication is not null) await authentication.SignOutAsync();
        Clear();
    }

    private void Clear()
    {
        authentication?.Dispose(); http?.Dispose();
        authentication = null; http = null; Reader = null; Connection = null; AccountName = ""; Capabilities = TenantCapabilities.Unknown(); InitialDomain = "";
        Changed?.Invoke();
    }

    public void Dispose()
    {
        scubaSession?.Dispose(); // ends ScubaGear's PowerShell process and with it every ScubaGear sign-in
        Clear();
    }
}
