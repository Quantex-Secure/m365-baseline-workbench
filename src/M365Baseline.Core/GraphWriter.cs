using System.Net.Http.Headers;
using System.Text;
using System.Text.Json.Nodes;

namespace M365Baseline.Core;

/// <summary>
/// The only class in the app that changes a tenant. It can create objects under a fixed list of conditional
/// access paths and nothing else: there is no delete, no overwrite of existing policies, and a path that is not
/// on the list is refused before any request is sent. A create is never retried, because a lost response can
/// follow a successful create.
/// </summary>
public sealed class GraphWriter(HttpClient http, GraphConnection connection, Func<CancellationToken, Task<GraphToken>> getToken)
{
    public const string PoliciesPath = "/v1.0/identity/conditionalAccess/policies";
    public const string LocationsPath = "/v1.0/identity/conditionalAccess/namedLocations";
    public const string StrengthsPath = "/v1.0/policies/authenticationStrengthPolicies";
    public const string ContextsPath = "/v1.0/identity/conditionalAccess/authenticationContextClassReferences";
    private static readonly string[] CreatePaths = [PoliciesPath, LocationsPath, StrengthsPath];

    public GraphConnection Connection => connection;

    /// <summary>Creates one object and returns what Graph created.</summary>
    public Task<JsonObject> CreateAsync(string path, JsonObject body, CancellationToken ct)
    {
        if (!CreatePaths.Contains(path, StringComparer.Ordinal)) throw new InvalidOperationException("This path is not one the app is allowed to create under.");
        return SendAsync(HttpMethod.Post, path, body, ct);
    }

    /// <summary>
    /// Defines an authentication context. Graph has no create for these: a context is one of the fixed IDs
    /// c1 to c99, set by PATCH. The caller only does this for an ID the target tenant does not use yet.
    /// </summary>
    public Task<JsonObject> DefineContextAsync(string id, JsonObject body, CancellationToken ct)
    {
        if (!IsContextId(id)) throw new InvalidOperationException("Not a valid authentication context ID.");
        return SendAsync(HttpMethod.Patch, $"{ContextsPath}/{id}", body, ct);
    }

    /// <summary>True for c1 to c99, exactly as Graph spells them.</summary>
    public static bool IsContextId(string id) => System.Text.RegularExpressions.Regex.IsMatch(id, @"\Ac([1-9]|[1-9][0-9])\z");

    private async Task<JsonObject> SendAsync(HttpMethod method, string path, JsonObject body, CancellationToken ct)
    {
        connection.Validate();
        var token = await getToken(ct);
        if (!Guid.TryParse(token.TenantId, out var tenant) || tenant != Guid.Parse(connection.TenantId) || string.IsNullOrWhiteSpace(token.AccessToken))
            throw new InvalidDataException("Microsoft sign-in did not match the target tenant.");
        using var request = new HttpRequestMessage(method, connection.GraphRoot + path);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.AccessToken);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        request.Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json");
        string text;
        HttpResponseMessage response;
        try
        {
            response = await http.SendAsync(request, ct);
            text = await response.Content.ReadAsStringAsync(ct);
        }
        // A timeout arrives as a cancellation nobody asked for. Report it as a network failure with an uncertain outcome.
        catch (OperationCanceledException) when (!ct.IsCancellationRequested)
        {
            throw new HttpRequestException("Microsoft Graph did not answer in time.");
        }
        using var disposeResponse = response;
        if (!response.IsSuccessStatusCode) throw GraphRequestException.From(response.StatusCode, text);
        // PATCH answers 204 with no body; return what was sent so the caller still has the ID.
        return text.Length == 0 ? body : JsonNode.Parse(text) as JsonObject ?? throw new InvalidDataException("Graph returned an invalid response.");
    }
}
