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
    private IAccount? account;

    public string AccountName => account?.Username ?? "";
    private string[] Scopes => [connection.GraphRoot + "/.default"];

    private GraphAuthentication(GraphConnection connection)
    {
        connection.Validate();
        this.connection = connection;
        app = PublicClientApplicationBuilder.Create(connection.ClientId).WithAuthority(connection.Authority).WithRedirectUri("http://localhost").Build();
    }

    public static async Task<GraphAuthentication> CreateAsync(GraphConnection connection, string cacheDirectory)
    {
        var result = new GraphAuthentication(connection);
        Directory.CreateDirectory(cacheDirectory);
        var file = $"msal-{connection.Cloud}-{Guid.Parse(connection.TenantId):N}-{Guid.Parse(connection.ClientId):N}.cache";
        // The MSAL extension protects the cache with DPAPI on Windows. There is no plaintext fallback.
        result.cache = await MsalCacheHelper.CreateAsync(new StorageCreationPropertiesBuilder(file, cacheDirectory).Build());
        result.cache.VerifyPersistence();
        result.cache.RegisterCache(result.app.UserTokenCache);
        return result;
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

    public void Dispose() => cache?.UnregisterCache(app.UserTokenCache);
}
