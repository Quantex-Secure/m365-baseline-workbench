using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace M365Baseline.Core;

/// <summary>One baseline requirement and how the tenant measured against it, as reported by CISA ScubaGear.</summary>
public sealed record ScubaControl(string Product, string Group, string ControlId, string Requirement, string Result, string Criticality, string Details);

public sealed record ScubaReport(string ResultsPath, string TenantName, string TenantId, string ToolVersion, string Timestamp, IReadOnlyList<ScubaControl> Controls)
{
    /// <summary>CISA's own HTML report sits beside the results file when ScubaGear wrote both.</summary>
    public string? HtmlReportPath => Path.GetDirectoryName(ResultsPath) is { } folder && File.Exists(Path.Combine(folder, "BaselineReports.html"))
        ? Path.Combine(folder, "BaselineReports.html") : null;
    public int Count(string result) => Controls.Count(c => string.Equals(c.Result, result, StringComparison.OrdinalIgnoreCase));
}

public static class ScubaCatalog
{
    public const string Module = "ScubaGear";
    public const string RunScript = "Invoke-Scuba.ps1";
    public const string SessionScript = "Scuba-Session.ps1";
    public const string ServicePrincipalScript = "New-ScubaServicePrincipal.ps1";

    /// <summary>ScubaGear's -ProductNames values. The last two are not in ScubaGear's own default run.</summary>
    public static readonly IReadOnlyList<(string Key, string Title, bool Default)> Products = [
        ("aad", "Entra ID", true),
        ("securitysuite", "Security Suite (Defender and Purview)", true),
        ("exo", "Exchange Online", true),
        ("sharepoint", "SharePoint and OneDrive", true),
        ("teams", "Teams", true),
        ("powerplatform", "Power Platform", false),
        ("powerbi", "Power BI", false)
    ];

    public static readonly IReadOnlyList<string> Environments = ["commercial", "gcc", "gcchigh", "dod"];

    public static string DefaultEnvironment(GraphCloud cloud) => cloud switch
    {
        GraphCloud.USGov => "gcchigh",
        GraphCloud.USGovDoD => "dod",
        _ => "commercial"
    };
}

public static class ScubaResults
{
    public static ScubaReport Load(string path) => Parse(BoundedFile.ReadAllText(path), path);

    /// <summary>Reads ScubaGear's consolidated ScubaResults JSON (MetaData plus Results keyed by product).</summary>
    public static ScubaReport Parse(string json, string path)
    {
        JsonObject root;
        try { root = JsonNode.Parse(json) as JsonObject ?? throw new JsonException(); }
        catch (JsonException) { throw new InvalidDataException("This file is not a ScubaGear results file."); }
        if (root["Results"] is not JsonObject results)
            throw new InvalidDataException("This file has no Results section. Open the ScubaResults_*.json file that ScubaGear writes.");
        var meta = root["MetaData"] as JsonObject;
        var controls = new List<ScubaControl>();
        foreach (var (product, groups) in results)
        {
            if (groups is not JsonArray groupList) continue;
            foreach (var group in groupList.OfType<JsonObject>())
            {
                var groupName = Text(group["GroupName"]);
                if (group["Controls"] is not JsonArray controlList) continue;
                controls.AddRange(controlList.OfType<JsonObject>().Select(c => new ScubaControl(product, groupName,
                    Text(c["Control ID"]), Plain(Text(c["Requirement"])), Text(c["Result"]), Text(c["Criticality"]), Plain(Text(c["Details"])))));
            }
        }
        if (controls.Count == 0) throw new InvalidDataException("The results file contains no assessed controls.");
        return new(path, Text(meta?["DisplayName"]), Text(meta?["TenantId"]), Text(meta?["ToolVersion"]), Text(meta?["TimestampZulu"]), controls);
    }

    /// <summary>Finds the newest consolidated results file under a ScubaGear output folder.</summary>
    public static string? FindLatest(string folder, DateTime notBeforeUtc) =>
        Directory.Exists(folder)
            ? Directory.EnumerateFiles(folder, "ScubaResults*.json", SearchOption.AllDirectories)
                .Select(f => new FileInfo(f)).Where(f => f.LastWriteTimeUtc >= notBeforeUtc)
                .OrderByDescending(f => f.LastWriteTimeUtc).FirstOrDefault()?.FullName
            : null;

    private static string Text(JsonNode? node) => node switch
    {
        JsonValue value when value.TryGetValue<string>(out var text) => text,
        null => "",
        _ => node.ToJsonString()
    };

    // ScubaGear embeds links and line breaks as HTML in requirement and detail text.
    private static string Plain(string html) =>
        WebUtility.HtmlDecode(Regex.Replace(Regex.Replace(html, @"<br\s*/?>", " ", RegexOptions.IgnoreCase), "<[^>]+>", "")).Trim();
}

/// <summary>
/// ScubaGear's own service principal: an app registration that signs in with a certificate from the current
/// user's certificate store, so a run needs no sign-in prompts. Nothing here is a secret; the private key
/// never leaves the certificate store.
/// </summary>
public sealed record ScubaCertificate(string AppId, string Thumbprint, string Organization)
{
    public void Validate()
    {
        if (!Guid.TryParse(AppId, out var app) || app == Guid.Empty) throw new InvalidDataException("Enter the application (client) ID of the ScubaGear service principal.");
        if (!Regex.IsMatch(Thumbprint, @"\A[0-9A-Fa-f]{40}\z")) throw new InvalidDataException("Enter the certificate thumbprint: 40 characters, 0-9 and A-F, no spaces.");
        if (!Regex.IsMatch(Organization, @"\A[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+\z")) throw new InvalidDataException("Enter the tenant's initial domain, for example contoso.onmicrosoft.com.");
    }
}

/// <summary>
/// A ScubaGear PowerShell session that stays open between runs, so the sign-ins from one comparison are
/// reused by the next instead of prompting again.
/// </summary>
public interface IScubaSession : IDisposable
{
    /// <summary>True while sign-ins from an earlier run are being held.</summary>
    bool Open { get; }
    Task<int> RunAsync(IReadOnlyCollection<string> products, string environment, string outPath, Action<string> onOutput, CancellationToken ct);
    /// <summary>Ends the session and with it every ScubaGear sign-in.</summary>
    void Close();
}

/// <summary>Runs CISA ScubaGear in Windows PowerShell 5.1 and reads the results it writes.</summary>
public sealed class ScubaRunner(IScriptRunner scripts, string scriptDirectory, IScubaSession? session = null)
{
    /// <param name="certificate">Sign in as ScubaGear's service principal, with no prompts. Null signs in interactively.</param>
    public async Task<ScubaReport> RunAsync(IReadOnlyCollection<string> products, string environment, string outPath, Action<string> onOutput, CancellationToken ct, ScubaCertificate? certificate = null)
    {
        if (products.Count == 0) throw new InvalidDataException("Select at least one product to assess.");
        if (products.Any(p => ScubaCatalog.Products.All(known => known.Key != p))) throw new InvalidDataException("Unknown ScubaGear product name.");
        if (!ScubaCatalog.Environments.Contains(environment)) throw new InvalidDataException("Unknown ScubaGear environment.");
        certificate?.Validate();
        Directory.CreateDirectory(outPath);
        var started = DateTime.UtcNow.AddSeconds(-2);
        int exit;
        if (certificate is null && session is not null) exit = await session.RunAsync(products, environment, outPath, onOutput, ct);
        else
        {
            var arguments = new List<KeyValuePair<string, string>> { new("OutPath", outPath), new("ProductNames", string.Join(',', products)), new("M365Environment", environment) };
            if (certificate is not null)
            {
                arguments.Add(new("AppId", Guid.Parse(certificate.AppId).ToString("D")));
                arguments.Add(new("CertificateThumbprint", certificate.Thumbprint.ToUpperInvariant()));
                arguments.Add(new("Organization", certificate.Organization));
            }
            // A certificate run shows no sign-in window, so it needs no console.
            var request = new ScriptRequest(Path.Combine(scriptDirectory, ScubaCatalog.RunScript), arguments, WindowsPowerShell: true, Interactive: certificate is null);
            exit = await scripts.RunAsync(request, onOutput, ct);
        }
        var results = ScubaResults.FindLatest(outPath, started);
        if (results is null)
            throw new InvalidOperationException(exit == 0
                ? "ScubaGear finished but wrote no ScubaResults file. Check the log above."
                : $"ScubaGear stopped with exit code {exit} and wrote no results. Check the log above.");
        return ScubaResults.Load(results);
    }
}
