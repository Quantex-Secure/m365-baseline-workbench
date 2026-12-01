using System.Net;
using System.Net.Http.Headers;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace M365Baseline.Core;

public enum GraphCloud { Global, USGov, USGovDoD }

public sealed record GraphConnection(string TenantId, string ClientId, GraphCloud Cloud = GraphCloud.Global)
{
    public void Validate()
    {
        if (!Guid.TryParse(TenantId, out var tenant) || tenant == Guid.Empty ||
            !Guid.TryParse(ClientId, out var client) || client == Guid.Empty || !Enum.IsDefined(Cloud))
            throw new InvalidDataException("Enter valid directory (tenant) and application (client) GUIDs, and select a cloud.");
    }

    public string GraphRoot => Cloud switch
    {
        GraphCloud.Global => "https://graph.microsoft.com",
        GraphCloud.USGov => "https://graph.microsoft.us",
        GraphCloud.USGovDoD => "https://dod-graph.microsoft.us",
        _ => throw new InvalidDataException("Unknown cloud.")
    };

    public string Authority => (Cloud switch
    {
        GraphCloud.Global => "https://login.microsoftonline.com/",
        _ => "https://login.microsoftonline.us/"
    }) + Guid.Parse(TenantId);
}

public sealed record GraphToken(string AccessToken, string TenantId);

/// <summary>A refused Graph request. <see cref="Reason"/> is Graph's own error code and message when it sent one.</summary>
public sealed class GraphRequestException(HttpStatusCode status, string? reason = null)
    : Exception($"Microsoft Graph returned HTTP {(int)status}." + (reason is null ? "" : " " + reason))
{
    private const int MaxReasonLength = 1200; // long enough to keep the trace and correlation IDs Microsoft support asks for
    // What Graph says when the tenant has no license for a feature. AADSTS500014 is the workload's own service
    // principal being disabled, which is how a tenant without an Intune subscription answers.
    // "Account Mode is not Active" is Microsoft Defender XDR when it was never provisioned or its subscription ended.
    private static readonly string[] LicenseMarkers = ["AadPremiumLicenseRequired", "NonPremiumTenant", "premium license", "not licensed",
        "AADSTS500014", "does not have a SPO license", "Account Mode is not Active"];

    public HttpStatusCode Status { get; } = status;
    public string? Reason { get; } = reason;

    /// <summary>True when Graph refused because the tenant lacks the license, rather than because of a permission, role or request problem.</summary>
    public bool NotLicensed => Reason is not null && LicenseMarkers.Any(marker => Reason.Contains(marker, StringComparison.OrdinalIgnoreCase));

    /// <summary>Reads the standard Graph error body: { "error": { "code": "...", "message": "..." } }.</summary>
    public static GraphRequestException From(HttpStatusCode status, string body)
    {
        try
        {
            if (JsonNode.Parse(body)?["error"] is JsonObject error)
            {
                var code = error["code"] is JsonValue c && c.TryGetValue<string>(out var codeText) ? codeText : "";
                var message = error["message"] is JsonValue m && m.TryGetValue<string>(out var messageText) ? messageText : "";
                var reason = string.Join(": ", new[] { code, message }.Where(part => part.Length > 0)).ReplaceLineEndings(" ");
                if (reason.Length > MaxReasonLength) reason = reason[..MaxReasonLength] + "…";
                if (reason.Length > 0) return new(status, $"Graph said: {reason}");
            }
        }
        catch (System.Text.Json.JsonException) { /* not a Graph error body; report the status alone */ }
        return new(status);
    }
}

/// <summary>Read-only Microsoft Graph access. This class only ever sends GET requests.</summary>
public sealed class GraphReader(HttpClient http, GraphConnection connection, Func<CancellationToken, Task<GraphToken>> getToken)
{
    private const int MaxAttempts = 4;
    private static readonly TimeSpan MaxRetryWait = TimeSpan.FromSeconds(30);

    public GraphConnection Connection => connection;

    /// <summary>
    /// Reads a Graph path. A collection is returned with every page followed; a single resource is returned as one row.
    /// Pagination links are followed only while they stay on the configured Graph host and the requested path,
    /// so the token is never sent anywhere else.
    /// </summary>
    /// <param name="query">Optional OData query for the first request, without the leading question mark.</param>
    /// <param name="limit">Stop after this many rows. Used for logs, where the whole history is not wanted.</param>
    public async Task<IReadOnlyList<JsonObject>> ReadAsync(string path, CancellationToken ct, string? query = null, int? limit = null)
    {
        connection.Validate();
        var authority = new Uri(connection.GraphRoot).Authority;
        var rows = new List<JsonObject>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        string? next = connection.GraphRoot + path + (string.IsNullOrEmpty(query) ? "" : "?" + query);
        while (next is not null && (limit is null || rows.Count < limit))
        {
            if (!Uri.TryCreate(next, UriKind.Absolute, out var uri) || uri.Scheme != "https" || uri.Authority != authority ||
                !string.Equals(SlashForm(uri.AbsolutePath), SlashForm(path), StringComparison.OrdinalIgnoreCase) || uri.UserInfo.Length > 0 || uri.Fragment.Length > 0)
                throw new InvalidDataException("Graph pagination link was outside the requested collection.");
            if (!visited.Add(uri.AbsoluteUri)) throw new InvalidDataException("Graph returned a repeated pagination link.");
            var page = await GetAsync(uri, ct);
            if (page["value"] is not JsonArray items)
            {
                if (rows.Count > 0 || visited.Count > 1) throw new InvalidDataException("Graph returned an invalid collection page.");
                return [page];
            }
            if (items.Any(i => i is not JsonObject)) throw new InvalidDataException("Graph returned an invalid collection.");
            rows.AddRange(items.OfType<JsonObject>());
            next = page["@odata.nextLink"] is JsonValue link && link.TryGetValue<string>(out var text) ? text : null;
        }
        if (limit is { } max && rows.Count > max) rows.RemoveRange(max, rows.Count - max);
        return rows;
    }

    // Graph may return a pagination link as .../policies('id')/settings for a request made as .../policies/id/settings.
    private static string SlashForm(string path) => Regex.Replace(Uri.UnescapeDataString(path), @"\('([^'()/]+)'\)", "/$1");

    private async Task<JsonObject> GetAsync(Uri uri, CancellationToken ct)
    {
        for (var attempt = 1; ; attempt++)
        {
            var token = await getToken(ct);
            if (!Guid.TryParse(token.TenantId, out var tenant) || tenant != Guid.Parse(connection.TenantId) || string.IsNullOrWhiteSpace(token.AccessToken))
                throw new InvalidDataException("Microsoft sign-in did not match the selected tenant.");
            using var request = new HttpRequestMessage(HttpMethod.Get, uri);
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token.AccessToken);
            request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            try
            {
                using var response = await http.SendAsync(request, ct);
                // Only GET requests are sent, so repeating one after throttling is safe.
                if (response.StatusCode is HttpStatusCode.TooManyRequests or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout && attempt < MaxAttempts)
                {
                    var wait = response.Headers.RetryAfter?.Delta ?? TimeSpan.FromSeconds(2 * attempt);
                    await Task.Delay(wait < MaxRetryWait ? wait : MaxRetryWait, ct);
                    continue;
                }
                if (!response.IsSuccessStatusCode) throw GraphRequestException.From(response.StatusCode, await response.Content.ReadAsStringAsync(ct));
                return JsonNode.Parse(await response.Content.ReadAsStringAsync(ct)) as JsonObject
                    ?? throw new InvalidDataException("Graph returned an invalid response.");
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested)
            {
                // HttpClient reports its own timeout as a cancellation; the user did not cancel.
                throw new HttpRequestException("The request to Microsoft Graph timed out.");
            }
        }
    }
}
