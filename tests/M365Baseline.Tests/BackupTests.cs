using System.IO;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.Json.Nodes;
using M365Baseline.Core;
using Xunit;

namespace M365Baseline.Tests;

public sealed class BackupTests
{
    private static readonly BackupTarget Target = new(FakeGraph.Connection.TenantId, GraphCloud.Global);

    private static Task<BackupResult> RunAsync(FakeGraph graph, IScriptRunner scripts, string parent, params string[] sectionIds) =>
        new BackupRunner(new TenantCollector(graph.Reader(), scripts, TestFolders.Scripts)).RunAsync(sectionIds.Select(BackupCatalog.Get).ToArray(), Target, parent, null, CancellationToken.None);

    private static JsonObject Manifest(BackupResult result) => JsonNode.Parse(File.ReadAllText(Path.Combine(result.Folder, "manifest.json")))!.AsObject();

    [Fact]
    public async Task ReadAsync_FollowsPagination_AndReturnsSingleResourceAsOneRow()
    {
        var graph = new FakeGraph();

        var policies = await graph.Reader().ReadAsync("/v1.0/identity/conditionalAccess/policies", CancellationToken.None);
        var single = await graph.Reader().ReadAsync("/v1.0/policies/authorizationPolicy", CancellationToken.None);

        Assert.Equal(2, policies.Count);
        Assert.Equal("authorizationPolicy", single.Single()["id"]!.GetValue<string>());
        Assert.All(graph.Requests, r => Assert.Equal(HttpMethod.Get, r.Method));
    }

    [Fact]
    public async Task ReadAsync_RejectsTokenForAnotherTenant_BeforeSendingIt()
    {
        var graph = new FakeGraph();

        await Assert.ThrowsAsync<InvalidDataException>(() =>
            graph.Reader("33333333-3333-3333-3333-333333333333").ReadAsync("/v1.0/policies/authorizationPolicy", CancellationToken.None));

        Assert.Empty(graph.Requests);
    }

    [Fact]
    public async Task ReadAsync_NeverFollowsPaginationLinkToAnotherHost()
    {
        var calls = 0;
        var handler = new DelegateHandler(_ => { calls++; return """{"value":[],"@odata.nextLink":"https://attacker.invalid/v1.0/identity/conditionalAccess/policies"}"""; });
        var reader = new GraphReader(new HttpClient(handler), FakeGraph.Connection, _ => Task.FromResult(new GraphToken(FakeGraph.Token, FakeGraph.Connection.TenantId)));

        await Assert.ThrowsAsync<InvalidDataException>(() => reader.ReadAsync("/v1.0/identity/conditionalAccess/policies", CancellationToken.None));

        Assert.Equal(1, calls);
    }

    [Fact]
    public async Task Backup_OfConditionalAccessOnly_WritesOnlyThatSection()
    {
        var graph = new FakeGraph();
        var parent = TestFolders.New("ca-only");

        var result = await RunAsync(graph, new FakeScripts(), parent, "entra-conditional-access");

        Assert.True(result.Complete);
        Assert.Equal(["entra-conditional-access"], Directory.GetDirectories(result.Folder).Select(Path.GetFileName));
        Assert.Equal(2, Directory.GetFiles(Path.Combine(result.Folder, "entra-conditional-access", "policies")).Length);
        Assert.Single(Directory.GetFiles(Path.Combine(result.Folder, "entra-conditional-access", "named-locations")));
        Assert.All(graph.Requests, r => Assert.True(r.RequestUri!.AbsolutePath.StartsWith("/v1.0/identity/conditionalAccess/", StringComparison.Ordinal) ||
            r.RequestUri.AbsolutePath == "/v1.0/policies/authenticationStrengthPolicies"));
        Assert.Empty(Directory.GetDirectories(parent, "*.partial"));
    }

    [Fact]
    public async Task Backup_Manifest_ListsEveryFileWithMatchingHash_InsideTheBackupFolder()
    {
        var result = await RunAsync(new FakeGraph(), new FakeScripts(), TestFolders.New("manifest"), "entra-conditional-access", "entra-tenant-policies", "sharepoint-settings");

        var manifest = Manifest(result);
        var files = manifest["sections"]!.AsArray().SelectMany(s => s!["files"]!.AsArray()).ToArray();

        Assert.True(manifest["complete"]!.GetValue<bool>());
        Assert.Equal(FakeGraph.Connection.TenantId, manifest["tenantId"]!.GetValue<string>());
        Assert.Equal(10, files.Length); // 3 conditional access + 6 tenant policies + 1 SharePoint
        Assert.All(files, f =>
        {
            var path = Path.GetFullPath(Path.Combine(result.Folder, f!["file"]!.GetValue<string>()));
            Assert.StartsWith(result.Folder + Path.DirectorySeparatorChar, path);
            Assert.DoesNotContain("..", Path.GetFileName(path));
            Assert.Equal(f["sha256"]!.GetValue<string>(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))));
        });
    }

    [Fact]
    public async Task Backup_WhenOneSourceIsForbidden_KeepsTheRestAndNamesThePermission()
    {
        var graph = new FakeGraph();
        graph.Forbidden.Add("/v1.0/identity/conditionalAccess/namedLocations");

        var result = await RunAsync(graph, new FakeScripts(), TestFolders.New("forbidden"), "entra-conditional-access");

        var section = result.Sections.Single();
        Assert.Equal(SectionStatus.Incomplete, section.Status);
        Assert.Equal(2, section.Files);
        Assert.Contains("Policy.Read.All", section.Issues.Single());
        Assert.Contains("Graph said: Authorization_RequestDenied: Insufficient privileges", section.Issues.Single());
        Assert.False(Manifest(result)["complete"]!.GetValue<bool>());
    }

    [Fact]
    public async Task Backup_SkipsFeaturesTheTenantIsNotLicensedFor_WithoutCallingItIncomplete()
    {
        var graph = new FakeGraph();
        graph.Unlicensed.Add("/v1.0/roleManagement/directory/roleEligibilitySchedules");
        graph.Unlicensed.Add("/v1.0/roleManagement/directory/roleAssignmentSchedules");
        graph.Unlicensed.Add("/v1.0/policies/roleManagementPolicyAssignments");

        var result = await RunAsync(graph, new FakeScripts(), TestFolders.New("unlicensed"), "entra-conditional-access", "entra-pim");

        var pim = result.Sections.Single(s => s.Id == "entra-pim");
        Assert.True(result.Complete);
        Assert.Equal(SectionStatus.NotLicensed, pim.Status);
        Assert.Empty(pim.Issues);
        Assert.Equal(3, pim.Skipped.Count);
        Assert.Equal(3, result.SkippedCount);
        var manifest = Manifest(result);
        Assert.True(manifest["complete"]!.GetValue<bool>());
        Assert.Equal(3, manifest["sections"]!.AsArray().Single(s => s!["id"]!.GetValue<string>() == "entra-pim")!["notLicensed"]!.AsArray().Count);
    }

    [Fact]
    public async Task Backup_OfOnlyUnlicensedParts_SaysSoAndLeavesNoFolder()
    {
        var graph = new FakeGraph();
        graph.Unlicensed.Add("/v1.0/directory/administrativeUnits");
        var parent = TestFolders.New("all-unlicensed");

        var error = await Assert.ThrowsAsync<InvalidDataException>(() => RunAsync(graph, new FakeScripts(), parent, "entra-admin-units"));

        Assert.Contains("not licensed for any of the selected parts", error.Message);
        Assert.Empty(Directory.GetFileSystemEntries(parent));
    }

    [Theory]
    [InlineData("Graph said: Authentication_RequestFromNonPremiumTenantOrB2CTenant: Tenant is not a B2C tenant and doesn't have premium license", true)]
    [InlineData("Graph said: Forbidden: Your tenant is not licensed for this feature.", true)]
    [InlineData("Graph said: AuthenticationError: AADSTS500014: The service principal for resource '0000000a-0000-0000-c000-000000000000' is disabled.", true)]
    [InlineData("Graph said: Authorization_RequestDenied: Insufficient privileges to complete the operation.", false)]
    [InlineData(null, false)]
    public void GraphError_IsRecognisedAsNotLicensed_OnlyForLicenseReasons(string? reason, bool expected) =>
        Assert.Equal(expected, new GraphRequestException(System.Net.HttpStatusCode.Forbidden, reason).NotLicensed);

    [Fact]
    public async Task Backup_EmbedsChildSettings_ForSettingsCatalog()
    {
        var result = await RunAsync(new FakeGraph(), new FakeScripts(), TestFolders.New("catalog"), "intune-settings-catalog");

        var file = Directory.GetFiles(Path.Combine(result.Folder, "intune-settings-catalog", "configuration-policies")).Single();
        Assert.Equal("example", JsonNode.Parse(File.ReadAllText(file))!["settings"]![0]!["settingInstance"]!["settingDefinitionId"]!.GetValue<string>());
    }

    [Fact]
    public async Task Backup_FollowsFunctionFormPaginationLinks_ForSettingsCatalog()
    {
        var result = await RunAsync(new FakeGraph { FunctionFormLinks = true }, new FakeScripts(), TestFolders.New("catalog-paged"), "intune-settings-catalog");

        var file = Directory.GetFiles(Path.Combine(result.Folder, "intune-settings-catalog", "configuration-policies")).Single();
        Assert.True(result.Complete);
        Assert.Equal(2, JsonNode.Parse(File.ReadAllText(file))!["settings"]!.AsArray().Count);
    }

    [Fact]
    public async Task ReadAsync_RetriesAfterThrottling()
    {
        var graph = new FakeGraph { ThrottleNext = 2 };

        var rows = await graph.Reader().ReadAsync("/v1.0/policies/authorizationPolicy", CancellationToken.None);

        Assert.Single(rows);
        Assert.Equal(3, graph.Requests.Count);
    }

    [Fact]
    public async Task Backup_RefusesObjectIdsThatAreNotPlainIdentifiers_ForChildRequests()
    {
        var graph = new FakeGraph { PolicyId = "../../outside" };

        var result = await RunAsync(graph, new FakeScripts(), TestFolders.New("hostile"), "entra-conditional-access");

        var written = Directory.GetFiles(result.Folder, "*.json", SearchOption.AllDirectories);
        Assert.All(written, f => Assert.StartsWith(result.Folder + Path.DirectorySeparatorChar, Path.GetFullPath(f)));
        Assert.Contains(written, f => Path.GetFileName(f).EndsWith("__item-001.json", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Backup_RunsExportScript_WithWorkloadCloudAndFolder_AndReportsItsIssues()
    {
        var scripts = new FakeScripts((request, output) =>
        {
            var folder = FakeScripts.Argument(request, "OutPath");
            File.WriteAllText(Path.Combine(folder, "TransportRule.json"), "[]");
            File.WriteAllText(Path.Combine(folder, TenantCollector.IssuesFile), """["Get-SafeLinksPolicy: not exported. Not licensed."]""");
            output("Exported Get-TransportRule (0)");
            return 0;
        });

        var result = await RunAsync(new FakeGraph(), scripts, TestFolders.New("exchange"), "exchange-defender");

        var request = scripts.Requests.Single();
        Assert.EndsWith(BackupCatalog.ExportScript, request.ScriptPath);
        Assert.Equal("Exchange", FakeScripts.Argument(request, "Workload"));
        Assert.Equal("Global", FakeScripts.Argument(request, "Cloud"));
        Assert.Equal(FakeGraph.Connection.TenantId, FakeScripts.Argument(request, "TenantId"));
        Assert.False(request.WindowsPowerShell);
        Assert.Equal(SectionStatus.Incomplete, result.Sections.Single().Status);
        Assert.Equal(1, result.Sections.Single().Files);
        Assert.Contains("Get-SafeLinksPolicy", result.Sections.Single().IssueText);
    }

    [Fact]
    public async Task Backup_TreatsCmdletsTheServiceDoesNotOffer_AsSkipped_NotAsFailures()
    {
        var scripts = new FakeScripts((request, output) =>
        {
            var folder = FakeScripts.Argument(request, "OutPath");
            File.WriteAllText(Path.Combine(folder, "TransportRule.json"), "[]");
            File.WriteAllText(Path.Combine(folder, TenantCollector.IssuesFile), "[]");
            File.WriteAllText(Path.Combine(folder, TenantCollector.SkippedFile), """["Get-SafeLinksPolicy: skipped, not available in this tenant."]""");
            return 0;
        });

        var result = await RunAsync(new FakeGraph(), scripts, TestFolders.New("exchange-unlicensed"), "exchange-defender");

        var section = result.Sections.Single();
        Assert.Equal(SectionStatus.Complete, section.Status); // no Defender for Office 365 is not a failed backup
        Assert.Empty(section.Issues);
        Assert.Contains("Get-SafeLinksPolicy", Assert.Single(section.Skipped));
        Assert.Equal(1, section.Files);                        // the skip list itself is not saved as tenant data
        Assert.True(result.Complete);
    }

    [Fact]
    public async Task Collect_ReadsIntoMemory_AndWritesNothingToDisk()
    {
        string? working = null;
        var scripts = new FakeScripts((request, _) =>
        {
            working = FakeScripts.Argument(request, "OutPath");
            File.WriteAllText(Path.Combine(working, "TransportRule.json"), """[{"Name":"Block forwarding"}]""");
            return 0;
        });
        var collector = new TenantCollector(new FakeGraph().Reader(), scripts, TestFolders.Scripts);

        var snapshot = await collector.CollectAsync([BackupCatalog.Get("entra-conditional-access"), BackupCatalog.Get("exchange-defender")], Target, null, CancellationToken.None);

        Assert.True(snapshot.Complete);
        Assert.Equal(4, snapshot.Items.Count());
        Assert.Contains(snapshot.Items, i => i.Type == "Conditional access policies" && i.Name == "Block legacy authentication");
        Assert.Contains(snapshot.Items, i => i.Type == "Get-TransportRule" && i.Json.Contains("Block forwarding"));
        Assert.False(Directory.Exists(working)); // the script's working folder is removed once loaded
    }

    [Fact]
    public async Task Backup_ThatCollectsNothing_ThrowsAndLeavesNoFolder()
    {
        var parent = TestFolders.New("nothing");
        var scripts = new FakeScripts((_, _) => 3);

        var error = await Assert.ThrowsAsync<InvalidDataException>(() => RunAsync(new FakeGraph(), scripts, parent, "teams"));

        Assert.Contains("MicrosoftTeams", error.Message);
        Assert.Empty(Directory.GetFileSystemEntries(parent));
    }

    [Fact]
    public async Task Backup_WhenCanceled_LeavesNoFolder()
    {
        var parent = TestFolders.New("canceled");
        using var canceled = new CancellationTokenSource();
        canceled.Cancel();
        var runner = new BackupRunner(new TenantCollector(new FakeGraph().Reader(), new FakeScripts(), TestFolders.Scripts));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => runner.RunAsync([BackupCatalog.Get("entra-conditional-access")], Target, parent, null, canceled.Token));

        Assert.Empty(Directory.GetFileSystemEntries(parent));
    }

    [Fact]
    public void Catalog_SectionIdsAndFoldersAreUnique_AndScriptsExist()
    {
        Assert.Equal(BackupCatalog.Sections.Count, BackupCatalog.Sections.Select(s => s.Id).Distinct().Count());
        Assert.All(BackupCatalog.Sections, s => Assert.Equal(s.Sources.Count, s.Sources.Select(x => x.Folder).Distinct().Count()));
        Assert.All(new[] { BackupCatalog.ExportScript, ScubaCatalog.RunScript, ScriptModules.VersionScript }, f => Assert.True(File.Exists(Path.Combine(TestFolders.Scripts, f))));
    }

    [Fact]
    public void SetupScript_RequestsExactlyThePermissionsTheCatalogueUses_AndOnlyReadOnes()
    {
        var script = File.ReadAllText(Path.Combine(TestFolders.Scripts, BackupCatalog.SetupScript));
        var block = System.Text.RegularExpressions.Regex.Match(script, @"\$Permission = @\((.*?)\n    \)", System.Text.RegularExpressions.RegexOptions.Singleline).Groups[1].Value;
        var requested = System.Text.RegularExpressions.Regex.Matches(block, "'([^']+)'").Select(m => m.Groups[1].Value).Order(StringComparer.Ordinal).ToArray();

        Assert.Equal(BackupCatalog.Permissions, requested);
        Assert.All(requested, p => Assert.Matches(@"\.Read(\.[A-Za-z]+)?$", p));
    }

    [Fact]
    public async Task ReadAsync_StopsAtTheLimit_AndSendsTheQuery()
    {
        var graph = new FakeGraph();

        var rows = await graph.Reader().ReadAsync("/v1.0/identity/conditionalAccess/policies", CancellationToken.None, "$top=1", limit: 1);

        Assert.Single(rows);
        Assert.Single(graph.Requests);
        Assert.Contains("top=1", graph.Requests[0].RequestUri!.Query);
    }

    private sealed class DelegateHandler(Func<HttpRequestMessage, string> body) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct) =>
            Task.FromResult(new HttpResponseMessage(System.Net.HttpStatusCode.OK) { Content = new StringContent(body(request)) });
    }
}
