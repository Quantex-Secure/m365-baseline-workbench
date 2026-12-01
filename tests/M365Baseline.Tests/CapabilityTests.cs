using System.Text.Json.Nodes;
using M365Baseline.Core;
using Xunit;

namespace M365Baseline.Tests;

public sealed class CapabilityTests
{
    private static readonly BackupTarget Target = new(FakeGraph.Connection.TenantId, GraphCloud.Global);

    internal static TenantCapabilities From(params string[] activePlans) => TenantCapabilities.FromSubscribedSkus([Sku("Enabled", activePlans.Select(p => (p, "Success")).ToArray())]);

    internal static JsonObject Role(DirectoryRole role) => new() { ["displayName"] = role.Name, ["roleTemplateId"] = role.TemplateId };

    [Fact]
    public void EveryPart_HasAReaderRoleEntry_AndRoleTemplateIdsAreDistinctGuids()
    {
        Assert.Equal(BackupCatalog.Sections.Select(s => s.Id).Order(), DirectoryRoles.Readers.Keys.Order());
        var roles = DirectoryRoles.Readers.Values.SelectMany(r => r).Concat(DirectoryRoles.ReadEverything).Distinct().ToArray();
        Assert.All(roles, r => Assert.True(Guid.TryParse(r.TemplateId, out _)));
        Assert.Equal(roles.Length, roles.Select(r => r.TemplateId).Distinct().Count());
    }

    [Fact]
    public void Roles_DecideWhichPartsAPersonIsOffered()
    {
        var teamsAdmin = TenantCapabilities.Unknown().WithRoles([Role(DirectoryRoles.TeamsAdministrator)]);
        var securityReader = TenantCapabilities.Unknown().WithRoles([Role(DirectoryRoles.SecurityReader)]);
        var noRole = TenantCapabilities.Unknown().WithRoles([]);

        Assert.True(teamsAdmin.Allows(BackupCatalog.Get("teams")));
        Assert.True(teamsAdmin.Allows(BackupCatalog.Get("service-health")));
        Assert.False(teamsAdmin.Allows(BackupCatalog.Get("entra-conditional-access")));
        Assert.False(teamsAdmin.Allows(BackupCatalog.Get("exchange-defender")));
        Assert.True(securityReader.Allows(BackupCatalog.Get("entra-conditional-access")));
        Assert.True(securityReader.Allows(BackupCatalog.Get("exchange-defender")));
        Assert.False(securityReader.Allows(BackupCatalog.Get("intune-policies")));
        Assert.True(noRole.Allows(BackupCatalog.Get("entra-groups")));   // readable by any signed-in member
        Assert.False(noRole.Allows(BackupCatalog.Get("entra-logs")));
        Assert.Contains("Security Reader", noRole.WhyNot(BackupCatalog.Get("exchange-defender")));
        Assert.Contains("Privileged Identity Management", noRole.RoleSummary);
    }

    [Theory]
    [InlineData("Global Administrator")]
    [InlineData("Global Reader")]
    public void GlobalRoles_AreOfferedEveryPart(string roleName)
    {
        var role = DirectoryRoles.ReadEverything.Single(r => r.Name == roleName);
        var person = TenantCapabilities.Unknown().WithRoles([Role(role)]);

        Assert.All(BackupCatalog.Sections, section => Assert.True(person.Allows(section)));
    }

    [Fact]
    public void MissingConsent_HidesOnlyTheSourcesThatNeedIt()
    {
        var consented = TenantCapabilities.Unknown().WithScopes(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Policy.Read.All", "Directory.ReadWrite.All" });
        var conditionalAccess = BackupCatalog.Get("entra-conditional-access");

        Assert.True(consented.Allows(conditionalAccess));
        Assert.Contains("no admin consent for Policy.Read.ConditionalAccess", consented.WhyNot(conditionalAccess, conditionalAccess.Sources.Single(s => s.Folder == "authentication-contexts")));
        Assert.False(consented.Allows(BackupCatalog.Get("intune-policies")));
        Assert.True(consented.HasScope("Directory.Read.All")); // the read-write form covers it
    }

    [Fact]
    public void TokenScopes_AreReadFromTheTokenPayload_AndUnknownWhenItIsNotReadable()
    {
        static string Encode(string json) => Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(json)).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        var token = $"{Encode("""{"alg":"none"}""")}.{Encode("""{"scp":"Policy.Read.All Group.Read.All","tid":"x"}""")}.signature";

        Assert.Equal(["Group.Read.All", "Policy.Read.All"], TokenScopes.Read(token)!.Order());
        Assert.Null(TokenScopes.Read("opaque-token"));
        Assert.Null(TokenScopes.Read("a.b.c"));
    }

    [Fact]
    public async Task Collector_SkipsWhatTheAccountCannotRead_WithoutAskingGraph()
    {
        var graph = new FakeGraph();
        var teamsAdmin = TenantCapabilities.Unknown().WithRoles([Role(DirectoryRoles.TeamsAdministrator)]);
        var collector = new TenantCollector(graph.Reader(), new FakeScripts(), TestFolders.Scripts, teamsAdmin);

        var snapshot = await collector.CollectAsync([BackupCatalog.Get("entra-conditional-access"), BackupCatalog.Get("entra-organization")], Target, null, CancellationToken.None);

        Assert.True(snapshot.Complete);
        Assert.DoesNotContain(graph.Requests, r => r.RequestUri!.AbsolutePath.Contains("conditionalAccess", StringComparison.Ordinal));
        Assert.Contains(graph.Requests, r => r.RequestUri!.AbsolutePath == "/v1.0/organization");
        Assert.Contains(snapshot.Skipped, s => s.Contains("your account holds none of the roles", StringComparison.Ordinal));
    }

    private static JsonObject Sku(string capabilityStatus, params (string Name, string Status)[] plans) => new()
    {
        ["capabilityStatus"] = capabilityStatus,
        ["servicePlans"] = new JsonArray(plans.Select(p => (JsonNode)new JsonObject { ["servicePlanName"] = p.Name, ["provisioningStatus"] = p.Status }).ToArray())
    };

    [Fact]
    public void Licenses_CountOnlyUsableSubscriptionsAndEnabledPlans()
    {
        var tenant = TenantCapabilities.FromSubscribedSkus([
            Sku("Enabled", ("AAD_PREMIUM", "Success"), ("EXCHANGE_S_STANDARD", "Success"), ("SHAREPOINTSTANDARD", "Disabled"), ("SHAREPOINTWAC", "Success")),
            Sku("Suspended", ("INTUNE_A", "Success"), ("MTP", "Success"))
        ]);

        Assert.True(tenant.Known);
        Assert.True(tenant.Has(License.EntraP1));
        Assert.True(tenant.Has(License.Exchange));
        Assert.False(tenant.Has(License.EntraP2));
        Assert.False(tenant.Has(License.SharePoint)); // the plan is switched off, and Office for the web is not SharePoint
        Assert.False(tenant.Has(License.Intune));     // the subscription is suspended
        Assert.False(tenant.Has(License.Defender));
        Assert.Contains("Entra ID P1", tenant.Summary);
    }

    [Fact]
    public void EntraP2_IncludesP1AndGovernanceFeatures()
    {
        var tenant = From("AAD_PREMIUM_P2");

        Assert.True(tenant.Has(License.EntraP1));
        Assert.True(tenant.Has(License.Governance));
        Assert.True(tenant.Allows(BackupCatalog.Get("entra-pim")));
        Assert.True(tenant.Allows(BackupCatalog.Get("entra-identity-protection")));
    }

    [Fact]
    public void Parts_AreOfferedOnlyWhenTheTenantCanReadSomethingInThem()
    {
        var free = From("EXCHANGE_S_FOUNDATION");

        Assert.True(free.Allows(BackupCatalog.Get("entra-conditional-access")));
        Assert.True(free.Allows(BackupCatalog.Get("entra-logs")));           // audit events need no license; sign-ins do
        Assert.True(free.Allows(BackupCatalog.Get("exchange-defender")));
        Assert.False(free.Allows(BackupCatalog.Get("entra-pim")));
        Assert.False(free.Allows(BackupCatalog.Get("entra-mfa-registration")));
        Assert.False(free.Allows(BackupCatalog.Get("intune-policies")));
        Assert.False(free.Allows(BackupCatalog.Get("sharepoint-settings")));
        Assert.False(free.Allows(BackupCatalog.Get("security-alerts")));
        Assert.False(free.Allows(BackupCatalog.Get("teams")));
    }

    [Fact]
    public void UnknownLicenseState_OffersEverything()
    {
        var unknown = TenantCapabilities.Unknown("HTTP 403");

        Assert.All(BackupCatalog.Sections, section => Assert.True(unknown.Allows(section)));
        Assert.Contains("are unknown", unknown.Summary);
    }

    [Fact]
    public async Task Collector_DoesNotRequestOrSignInForUnlicensedParts()
    {
        var graph = new FakeGraph();
        var scripts = new FakeScripts();
        var collector = new TenantCollector(graph.Reader(), scripts, TestFolders.Scripts, From("AAD_PREMIUM"));

        var snapshot = await collector.CollectAsync(
            [BackupCatalog.Get("intune-policies"), BackupCatalog.Get("entra-logs"), BackupCatalog.Get("exchange-defender")], Target, null, CancellationToken.None);

        Assert.True(snapshot.Complete);
        Assert.Empty(scripts.Requests); // no Exchange sign-in window for a tenant without Exchange
        Assert.DoesNotContain(graph.Requests, r => r.RequestUri!.AbsolutePath.Contains("deviceManagement", StringComparison.Ordinal));
        Assert.Contains(graph.Requests, r => r.RequestUri!.AbsolutePath.EndsWith("/signIns", StringComparison.Ordinal)); // P1 is present
        Assert.Equal(SectionStatus.NotLicensed, snapshot.Sections[0].Status);
        Assert.Contains(snapshot.Skipped, s => s.Contains("no Intune license", StringComparison.Ordinal));
        Assert.Contains(snapshot.Skipped, s => s.Contains("no Exchange Online license", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("Graph said: Unauthorized: Unauthorized request - Account Mode is not Active. MTP status: Suspended, MDE account mode: Deleted.")]
    [InlineData("Graph said: BadRequest: Tenant does not have a SPO license.")]
    public void MoreLicenseAnswers_AreRecognised(string reason) =>
        Assert.True(new GraphRequestException(System.Net.HttpStatusCode.Forbidden, reason).NotLicensed);
}
