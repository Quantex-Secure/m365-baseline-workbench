using System.IO;
using M365Baseline.Core;
using Microsoft.Identity.Client;
using Microsoft.Identity.Client.Extensions.Msal;

namespace M365Baseline.Desktop;

/// <summary>
/// Interactive Microsoft sign-in for a public client. Tokens use the ".default" scope, which carries exactly the
/// delegated permissions an administrator has consented to on the app registration. No client secret is used.
/// </summary>
public sealed class GraphAuthentication : IDisposable
{
    private readonly GraphConnection connection;
    private readonly IPublicClientApplication app;
    private MsalCacheHelper? cache;
    private string cacheFile = "";
    private IAccount? account;

    public string AccountName => account?.Username ?? "";
    private string[] Scopes => [connection.GraphRoot + "/.default"];

    private GraphAuthentication(GraphConnection connection)
    {
        connection.Validate();
        this.connection = connection;
        app = PublicClientApplicationBuilder.Create(connection.ClientId).WithAuthority(connection.Authority).WithRedirectUri("http://localhost").Build();
    }

    /// <summary>The Connection page's saved sign-in. Only that page saves one, and only for a read-only app registration.</summary>
    public static string CacheFileName(GraphConnection connection) =>
        $"msal-read-{connection.Cloud}-{Guid.Parse(connection.TenantId):N}-{Guid.Parse(connection.ClientId):N}.cache";

    /// <summary>
    /// The name earlier versions used for both pages, so such a file may hold a sign-in that can write. It is
    /// removed by either page, and never written again.
    /// </summary>
    public static string LegacyCacheFileName(GraphConnection connection) =>
        $"msal-{connection.Cloud}-{Guid.Parse(connection.TenantId):N}-{Guid.Parse(connection.ClientId):N}.cache";

    /// <param name="persist">
    /// False keeps the sign-in in memory only, so nothing that can act on the tenant is left on disk when the app
    /// closes. The Restore sign-in uses this because its token can write.
    /// </param>
    public static async Task<GraphAuthentication> CreateAsync(GraphConnection connection, string cacheDirectory, bool persist = true)
    {
        var result = new GraphAuthentication(connection);
        RemoveSavedCache(Path.Combine(cacheDirectory, LegacyCacheFileName(connection)));
        if (!persist) return result;
        Directory.CreateDirectory(cacheDirectory);
        // The MSAL extension protects the cache with DPAPI on Windows. There is no plaintext fallback.
        result.cache = await MsalCacheHelper.CreateAsync(new StorageCreationPropertiesBuilder(CacheFileName(connection), cacheDirectory).Build());
        result.cache.VerifyPersistence();
        result.cache.RegisterCache(result.app.UserTokenCache);
        result.cacheFile = Path.Combine(cacheDirectory, CacheFileName(connection));
        return result;
    }

    private static void RemoveSavedCache(string path)
    {
        try { File.Delete(path); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new InvalidOperationException($"A saved sign-in could not be removed: {path}. Delete it, then sign in again.", ex);
        }
    }

    /// <summary>Signs out, stops saving and deletes the saved sign-in, so no token from this sign-in stays on disk.</summary>
    public async Task ForgetAsync()
    {
        await SignOutAsync();
        Dispose();
        if (cacheFile.Length > 0) RemoveSavedCache(cacheFile);
    }

    public async Task SignInAsync(CancellationToken ct)
    {
        var accounts = (await app.GetAccountsAsync()).ToArray();
        if (accounts.Length == 1)
        {
            try { Accept(await app.AcquireTokenSilent(Scopes, accounts[0]).ExecuteAsync(ct)); return; }
            catch (MsalUiRequiredException) { /* fall through to the browser */ }
        }
        Accept(await app.AcquireTokenInteractive(Scopes).WithUseEmbeddedWebView(false).WithPrompt(Prompt.SelectAccount).ExecuteAsync(ct));
    }

    public async Task<GraphToken> GetTokenAsync(CancellationToken ct)
    {
        if (account is null) throw new InvalidOperationException("Sign in on the Connection page first.");
        try { return Accept(await app.AcquireTokenSilent(Scopes, account).ExecuteAsync(ct)); }
        catch (MsalUiRequiredException) { throw new InvalidOperationException("Microsoft requires sign-in again. Sign in again, then repeat this step."); }
        catch (MsalException ex) { throw new InvalidOperationException($"A Microsoft sign-in token could not be refreshed ({ex.ErrorCode}). Check the network connection and try again.", ex); }
    }

    private GraphToken Accept(AuthenticationResult result)
    {
        if (!Guid.TryParse(result.TenantId, out var tenant) || tenant != Guid.Parse(connection.TenantId))
            throw new InvalidOperationException("The signed-in tenant does not match the tenant ID you entered.");
        account = result.Account;
        return new(result.AccessToken, result.TenantId);
    }

    public async Task SignOutAsync()
    {
        foreach (var saved in await app.GetAccountsAsync()) await app.RemoveAsync(saved);
        account = null;
    }

    public void Dispose()
    {
        cache?.UnregisterCache(app.UserTokenCache);
        cache = null;
    }
}
