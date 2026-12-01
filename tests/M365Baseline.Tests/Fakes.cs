using System.IO;
using System.Net;
using System.Net.Http;
using System.Text.Json.Nodes;
using M365Baseline.Core;

namespace M365Baseline.Tests;

/// <summary>Serves canned Graph responses by path and records every request. No network is used.</summary>
internal sealed class FakeGraph : HttpMessageHandler
{
    public const string Token = "fake-graph-token";
    public static readonly GraphConnection Connection = new("11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222");
    private const string Ca = "/v1.0/identity/conditionalAccess/";

    public List<HttpRequestMessage> Requests { get; } = [];
    public HashSet<string> Forbidden { get; } = [];
    public HashSet<string> Unlicensed { get; } = [];
    public string PolicyId { get; set; } = "aaaaaaaa-0000-0000-0000-000000000001";
    public int ThrottleNext { get; set; }
    public bool FunctionFormLinks { get; set; }

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
    {
        if (request.Headers.Authorization?.ToString() != "Bearer " + Token) throw new InvalidOperationException("Wrong token");
        Requests.Add(request);
        var uri = request.RequestUri!;
        var path = uri.AbsolutePath;
        if (Forbidden.Contains(path))
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.Forbidden)
                { Content = new StringContent("""{"error":{"code":"Authorization_RequestDenied","message":"Insufficient privileges to complete the operation."}}""") });
        if (Unlicensed.Contains(path))
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.BadRequest)
                { Content = new StringContent("""{"error":{"code":"AadPremiumLicenseRequired","message":"The tenant needs to have Microsoft Entra ID P2 or Microsoft Entra ID Governance license."}}""") });
        if (ThrottleNext > 0)
        {
            ThrottleNext--;
            var throttled = new HttpResponseMessage(HttpStatusCode.TooManyRequests);
            throttled.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(TimeSpan.Zero);
            return Task.FromResult(throttled);
        }
        var body = path switch
        {
            Ca + "policies" when !uri.Query.Contains("skiptoken", StringComparison.Ordinal) => new JsonObject
            {
                ["value"] = new JsonArray(new JsonObject { ["id"] = PolicyId, ["displayName"] = "Require MFA: admins / ..\\..\\evil", ["state"] = "enabled" }),
                ["@odata.nextLink"] = "https://graph.microsoft.com" + Ca + "policies?$skiptoken=2"
            }.ToJsonString(),
            Ca + "policies" => """{"value":[{"id":"aaaaaaaa-0000-0000-0000-000000000002","displayName":"Block legacy authentication","state":"enabled"}]}""",
            Ca + "namedLocations" => """{"value":[{"id":"bbbbbbbb-0000-0000-0000-000000000001","displayName":"Head office"}]}""",
            "/v1.0/policies/authenticationStrengthPolicies" => """{"value":[]}""",
            Ca + "authenticationContextClassReferences" => """{"value":[]}""",
            "/v1.0/policies/authorizationPolicy" => """{"id":"authorizationPolicy","displayName":"Authorization Policy","allowInvitesFrom":"adminsAndGuestInviters"}""",
            "/v1.0/admin/sharepoint/settings" => """{"sharingCapability":"externalUserSharingOnly"}""",
            "/beta/deviceManagement/configurationPolicies" => """{"value":[{"id":"cccccccc-0000-0000-0000-000000000001","name":"Baseline catalog"}]}""",
            "/beta/deviceManagement/configurationPolicies/cccccccc-0000-0000-0000-000000000001/settings" when FunctionFormLinks =>
                """{"value":[{"id":"0","settingInstance":{"settingDefinitionId":"example"}}],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/configurationPolicies('cccccccc-0000-0000-0000-000000000001')/settings?$skip=1"}""",
            "/beta/deviceManagement/configurationPolicies('cccccccc-0000-0000-0000-000000000001')/settings" => """{"value":[{"id":"1","settingInstance":{"settingDefinitionId":"second"}}]}""",
            "/beta/deviceManagement/configurationPolicies/cccccccc-0000-0000-0000-000000000001/settings" => """{"value":[{"id":"0","settingInstance":{"settingDefinitionId":"example"}}]}""",
            _ when path.StartsWith("/v1.0/policies/", StringComparison.Ordinal) => new JsonObject { ["id"] = path.Split('/')[^1] }.ToJsonString(),
            _ => """{"value":[]}"""
        };
        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(body) });
    }

    public GraphReader Reader(string? tokenTenant = null) =>
        new(new HttpClient(this), Connection, _ => Task.FromResult(new GraphToken(Token, tokenTenant ?? Connection.TenantId)));
}

/// <summary>Stands in for PowerShell: records what would have run and optionally writes the files a script would write.</summary>
internal sealed class FakeScripts(Func<ScriptRequest, Action<string>, int>? behavior = null) : IScriptRunner
{
    public List<ScriptRequest> Requests { get; } = [];

    public Task<int> RunAsync(ScriptRequest request, Action<string> onOutput, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        Requests.Add(request);
        return Task.FromResult(behavior?.Invoke(request, onOutput) ?? 0);
    }

    public static string Argument(ScriptRequest request, string name) => request.Arguments.Single(a => a.Key == name).Value;
}

/// <summary>Stands in for the kept-open ScubaGear session: records runs and writes a results file like ScubaGear would.</summary>
internal sealed class FakeScubaSession : IScubaSession
{
    public List<(IReadOnlyCollection<string> Products, string Environment)> Runs { get; } = [];
    public bool Open { get; private set; }

    public Task<int> RunAsync(IReadOnlyCollection<string> products, string environment, string outPath, Action<string> onOutput, CancellationToken ct)
    {
        Runs.Add((products, environment));
        onOutput(Open ? "Reusing the earlier sign-in." : "Signing in.");
        Open = true;
        var folder = Directory.CreateDirectory(Path.Combine(outPath, "M365BaselineConformance_test")).FullName;
        File.WriteAllText(Path.Combine(folder, "ScubaResults_test.json"), TestFolders.SampleResults);
        return Task.FromResult(0);
    }

    public void Close() => Open = false;
    public void Dispose() => Close();
}

internal static class TestFolders
{
    public static string Repo { get; } = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../"));
    public static string Scripts => Path.Combine(Repo, "scripts");

    public static string New(string name)
    {
        var folder = Path.Combine(Repo, "artifacts", "tests", name + "-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(folder);
        return folder;
    }

    public const string SampleResults = """
        {"MetaData":{"TenantId":"11111111-1111-1111-1111-111111111111","DisplayName":"Contoso Test","ToolVersion":"2.0.0","TimestampZulu":"2026-11-27T15:00:00Z"},
         "Summary":{"AAD":{"Passes":1,"Failures":1}},
         "Results":{
           "AAD":[{"GroupName":"Legacy Authentication","GroupNumber":"1","Controls":[
             {"Control ID":"MS.AAD.1.1v1","Requirement":"Legacy authentication <b>SHALL</b> be blocked.","Result":"Fail","Criticality":"Shall","Details":"0 conditional access policy(s) found that meet(s) all requirements. <a href=\"https://example.invalid\">View</a>"},
             {"Control ID":"MS.AAD.2.1v1","Requirement":"Users detected as high risk SHALL be blocked.","Result":"Pass","Criticality":"Shall","Details":"1 policy found: Block high risk &amp; more"}]}],
           "EXO":[{"GroupName":"Automatic Forwarding","GroupNumber":"1","Controls":[
             {"Control ID":"MS.EXO.1.1v2","Requirement":"Automatic forwarding SHALL be disabled.","Result":"Warning","Criticality":"Shall","Details":"Requirement not met"}]}]}}
        """;
}
