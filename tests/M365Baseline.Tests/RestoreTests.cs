using System.IO;
using System.Net;
using System.Net.Http;
using System.Text.Json.Nodes;
using M365Baseline.Core;
using Xunit;

namespace M365Baseline.Tests;

/// <summary>A new, mostly empty tenant: answers the reads a restore makes and records every write.</summary>
internal sealed class FakeTarget : HttpMessageHandler
{
    public static readonly GraphConnection Connection = new("99999999-9999-9999-9999-999999999999", "88888888-8888-8888-8888-888888888888");
    public List<(HttpMethod Method, string Path, JsonObject Body)> Writes { get; } = [];
    public List<JsonObject> Policies { get; } = [];
    public List<JsonObject> Locations { get; } = [];
    public List<JsonObject> Strengths { get; } = [];
    public List<JsonObject> Groups { get; } = [];
    public HashSet<string> AppIds { get; } = [];
    public HashSet<string> ContextIds { get; } = [];
    public string? FailCreateNamed { get; set; }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
    {
        if (request.Headers.Authorization?.ToString() != "Bearer " + FakeGraph.Token) throw new InvalidOperationException("Wrong token");
        var uri = request.RequestUri!;
        var path = uri.AbsolutePath;
        var query = Uri.UnescapeDataString(uri.Query);
        if (request.Method != HttpMethod.Get)
        {
            var body = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!.AsObject();
            Writes.Add((request.Method, path, body));
            if (FailCreateNamed is not null && body["displayName"]?.GetValue<string>() == FailCreateNamed)
                return Json(HttpStatusCode.BadRequest, """{"error":{"code":"BadRequest","message":"The target rejected this object."} }""");
            if (request.Method == HttpMethod.Patch) return new HttpResponseMessage(HttpStatusCode.NoContent);
            var created = body.DeepClone().AsObject();
            created["id"] = Guid.NewGuid().ToString();
            return Json(HttpStatusCode.Created, created.ToJsonString());
        }
        JsonArray rows = path switch
        {
            GraphWriter.PoliciesPath => new(Policies.Select(p => (JsonNode)p.DeepClone()).ToArray()),
            GraphWriter.LocationsPath => new(Locations.Select(p => (JsonNode)p.DeepClone()).ToArray()),
            GraphWriter.StrengthsPath => new(Strengths.Select(s => (JsonNode)s.DeepClone())
                .Prepend(new JsonObject { ["id"] = RestoreFixture.BuiltInStrength, ["displayName"] = "Multifactor authentication", ["policyType"] = "builtIn" }).ToArray()),
            GraphWriter.ContextsPath => new(ContextIds.Select(id => (JsonNode)new JsonObject { ["id"] = id }).ToArray()),
            "/v1.0/servicePrincipals" => new(AppIds.Where(id => query.Contains($"appId eq '{id}'")).Select(id => (JsonNode)new JsonObject { ["id"] = Guid.NewGuid().ToString(), ["appId"] = id, ["displayName"] = "App" }).ToArray()),
            "/v1.0/groups" => new(Groups.Where(g => query.Contains($"displayName eq '{g["displayName"]}'")).Select(g => (JsonNode)g.DeepClone()).ToArray()),
            _ => []
        };
        return Json(HttpStatusCode.OK, new JsonObject { ["value"] = rows }.ToJsonString());
    }

    private static HttpResponseMessage Json(HttpStatusCode status, string body) => new(status) { Content = new StringContent(body) };

    public GraphReader Reader() => new(new HttpClient(this), Connection, _ => Task.FromResult(new GraphToken(FakeGraph.Token, Connection.TenantId)));
    public GraphWriter Writer() => new(new HttpClient(this), Connection, _ => Task.FromResult(new GraphToken(FakeGraph.Token, Connection.TenantId)));
}

/// <summary>Builds a real backup folder holding a small conditional access configuration.</summary>
internal static class RestoreFixture
{
    public const string Role = "62e90394-69f5-4237-9190-012177145e10";
    public const string Group = "a0000000-0000-0000-0000-000000000001";
    public const string User = "b0000000-0000-0000-0000-000000000001";
    public const string App = "c0000000-0000-0000-0000-000000000001";
    public const string Location = "d0000000-0000-0000-0000-000000000001";
    public const string CustomStrength = "e0000000-0000-0000-0000-000000000001";
    public const string BuiltInStrength = "00000000-0000-0000-0000-000000000002";

    public static async Task<string> BackupAsync(string name)
    {
        var section = BackupCatalog.Get(ConditionalAccessReferences.SectionId);
        TenantItem Item(string folder, string file, string json) => new(section.Title, folder, folder, file, file, "", json);
        var items = new[]
        {
            Item("policies", "admins.json", $$"""
                {"id":"f0000000-0000-0000-0000-000000000001","displayName":"Require MFA for admins","state":"enabled","templateId":null,"createdDateTime":"2026-01-01T00:00:00Z","sessionControls":null,
                 "conditions":{"users":{"includeUsers":[],"includeRoles":["{{Role}}"],"excludeGroups":["{{Group}}"],"excludeUsers":["{{User}}"]},
                               "applications":{"includeApplications":["All"]},"locations":{"includeLocations":["All"],"excludeLocations":["{{Location}}"]} },
                 "grantControls":{"operator":"OR","builtInControls":[],"termsOfUse":[],"authenticationStrength@odata.context":"https://graph.microsoft.com/x",
                                  "authenticationStrength":{"id":"{{CustomStrength}}","displayName":"Phishing resistant (custom)","allowedCombinations":["fido2"]} } }
                """),
            Item("policies", "legacy.json", $$"""
                {"id":"f0000000-0000-0000-0000-000000000002","displayName":"Block legacy authentication","state":"enabled","State":"enabled","surprise":{"anything":true},
                 "conditions":{"users":{"includeUsers":["All"]},"applications":{"includeApplications":["{{App}}"]},"clientAppTypes":["other"]},
                 "grantControls":{"operator":"OR","builtInControls":["block"]} }
                """),
            Item("policies", "terms.json", """
                {"id":"f0000000-0000-0000-0000-000000000003","displayName":"Accept terms","state":"enabled",
                 "conditions":{"users":{"includeUsers":["All"]},"applications":{"includeApplications":["All"]} },
                 "grantControls":{"operator":"OR","builtInControls":[],"termsOfUse":["11111111-2222-3333-4444-555555555555"]} }
                """),
            Item("named-locations", "office.json", $$"""{"@odata.type":"#microsoft.graph.ipNamedLocation","id":"{{Location}}","displayName":"Head office","isTrusted":true,"ipRanges":[{"@odata.type":"#microsoft.graph.iPv4CidrRange","cidrAddress":"203.0.113.0/24"}]}"""),
            Item("authentication-strengths", "custom.json", $$"""{"id":"{{CustomStrength}}","displayName":"Phishing resistant (custom)","description":"","policyType":"custom","allowedCombinations":["fido2"]}"""),
            Item("authentication-strengths", "builtin.json", $$"""{"id":"{{BuiltInStrength}}","displayName":"Multifactor authentication","policyType":"builtIn","allowedCombinations":["password,sms"]}"""),
            Item("authentication-contexts", "c1.json", """{"id":"c1","displayName":"Sensitive data","description":"","isAvailable":true}"""),
            new TenantItem(section.Title, "Referenced objects", "", ConditionalAccessReferences.FileName, "names", "", $$"""
                [{"kind":"Group","id":"{{Group}}","displayName":"CA-Exclusions","userPrincipalName":""},
                 {"kind":"User","id":"{{User}}","displayName":"Break Glass","userPrincipalName":"breakglass@source.onmicrosoft.com"},
                 {"kind":"Application","id":"{{App}}","displayName":"Custom app","userPrincipalName":""}]
                """)
        };
        var snapshot = new TenantSnapshot(new BackupTarget(FakeGraph.Connection.TenantId, GraphCloud.Global, "admin@source.example"), DateTimeOffset.UtcNow,
            [new SectionSnapshot(section, items, [], [])]);
        return (await BackupRunner.SaveAsync(snapshot, TestFolders.New(name))).Folder;
    }

    public static Dictionary<string, string> RemoveEverything() => new(StringComparer.OrdinalIgnoreCase)
    {
        [ConditionalAccessRestorer.DecisionKey(ReferenceKind.Group, Group)] = ConditionalAccessRestorer.Remove,
        [ConditionalAccessRestorer.DecisionKey(ReferenceKind.User, User)] = ConditionalAccessRestorer.Remove,
        [ConditionalAccessRestorer.DecisionKey(ReferenceKind.Application, App)] = ConditionalAccessRestorer.Keep
    };
}

public sealed class RestoreTests
{
    private static ConditionalAccessRestorer Restorer(FakeTarget target, string? journal = null) => new(target.Reader(), target.Writer(), journal ?? TestFolders.New("journal"));
    private static RestoreItem Policy(RestorePlan plan, string name) => plan.Items.Single(i => i.Kind == "Policy" && i.Name == name);

    [Fact]
    public async Task Load_ReadsTheConditionalAccessPart_AndRefusesAnEditedBackup()
    {
        var folder = await RestoreFixture.BackupAsync("load");

        var backup = ConditionalAccessBackupFile.Load(folder);

        Assert.Equal((3, 1, 2, 1), (backup.Policies.Count, backup.Locations.Count, backup.Strengths.Count, backup.Contexts.Count));
        Assert.Equal("Break Glass (breakglass@source.onmicrosoft.com)", backup.References[RestoreFixture.User].Label);
        Assert.False(backup.Incomplete);
        Assert.Equal(backup.Folder, ConditionalAccessBackupFile.Load(folder + Path.DirectorySeparatorChar).Folder); // a trailing separator is fine
        var policyFile = Directory.GetFiles(Path.Combine(folder, ConditionalAccessReferences.SectionId, "policies")).First();
        File.WriteAllText(policyFile, File.ReadAllText(policyFile).Replace("enabled", "disabled"));
        Assert.Contains("does not match the manifest", Assert.Throws<InvalidDataException>(() => ConditionalAccessBackupFile.Load(folder)).Message);
    }

    [Fact]
    public async Task Plan_NeverCreatesATrustedLocation_AndSendsOnlyKnownProperties()
    {
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("untrusted"));

        var plan = await Restorer(new FakeTarget()).PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        var location = plan.Items.Single(i => i.Kind == "Named location");
        Assert.False(location.Body!["isTrusted"]!.GetValue<bool>()); // it was trusted in the source
        Assert.Contains("203.0.113.0/24", location.Note);            // the ranges are shown before anything is created
        Assert.Contains("NOT trusted", location.Note);
        // A backup file is untrusted input: a second, differently-cased state and unknown properties never reach Graph.
        var legacy = Policy(plan, "Block legacy authentication").Body!;
        Assert.Equal(["conditions", "displayName", "grantControls", "state"], legacy.Select(p => p.Key).Order(StringComparer.Ordinal));
        Assert.Equal(ConditionalAccessRestorer.ReportOnly, legacy["state"]!.GetValue<string>());
    }

    [Fact]
    public async Task Apply_WhenCanceled_ReportsEverythingAsNotAttempted_InsteadOfLosingTheList()
    {
        var target = new FakeTarget();
        var restorer = Restorer(target);
        var plan = await restorer.PlanAsync(ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("canceled")), RestoreFixture.RemoveEverything(), CancellationToken.None);

        var outcomes = await restorer.ApplyAsync(plan, null, new CancellationToken(canceled: true));

        Assert.Equal(5, outcomes.Count);
        Assert.All(outcomes, o => Assert.Contains("Not attempted", o.Message));
        Assert.Empty(target.Writes);
    }

    [Fact]
    public async Task Apply_DoesNotOverwriteAContextThatAppearedAfterThePlanWasBuilt()
    {
        var target = new FakeTarget();
        var restorer = Restorer(target);
        var plan = await restorer.PlanAsync(ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("stale-context")), RestoreFixture.RemoveEverything(), CancellationToken.None);
        target.ContextIds.Add("c1"); // someone defined it in the target in the meantime

        var outcomes = await restorer.ApplyAsync(plan, null, CancellationToken.None);

        Assert.Contains("left as it is", outcomes.Single(o => o.Kind == "Authentication context").Message);
        Assert.DoesNotContain(target.Writes, w => w.Method == HttpMethod.Patch);
    }

    [Fact]
    public async Task Plan_BlocksPoliciesWithUndecidedReferences_AndWritesNothing()
    {
        var target = new FakeTarget();
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("undecided"));

        var plan = await Restorer(target).PlanAsync(backup, new Dictionary<string, string>(), CancellationToken.None);

        Assert.Equal(RestoreAction.Blocked, Policy(plan, "Require MFA for admins").Action);
        Assert.Equal(RestoreAction.Blocked, Policy(plan, "Block legacy authentication").Action); // the app does not exist in the new tenant
        Assert.Contains("terms of use", Policy(plan, "Accept terms").Note);
        Assert.Equal(3, plan.CreateCount); // context, custom strength, location
        Assert.Equal(RestoreAction.BuiltIn, plan.Items.Single(i => i.SourceId == RestoreFixture.BuiltInStrength).Action);
        Assert.Equal(3, plan.References.Count);
        Assert.All(plan.References, r => Assert.False(r.Decided));
        Assert.True(plan.References.Single(r => r.Kind == ReferenceKind.User).InExclusion);
        Assert.Empty(target.Writes);
    }

    [Fact]
    public async Task Plan_WithDecisions_ProducesReportOnlyBodies_WithoutServerFieldsOrTenantSpecificIds()
    {
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("decided"));

        var plan = await Restorer(new FakeTarget()).PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        var admins = Policy(plan, "Require MFA for admins");
        var body = admins.Body!;
        Assert.Equal(RestoreAction.Create, admins.Action);
        Assert.Equal(ConditionalAccessRestorer.ReportOnly, body["state"]!.GetValue<string>());
        Assert.Contains("it was 'enabled'", admins.Note);
        Assert.Contains("now applies to it", admins.Note); // removing an exclusion is called out
        Assert.False(body.ContainsKey("id") || body.ContainsKey("templateId") || body.ContainsKey("createdDateTime") || body.ContainsKey("sessionControls"));
        Assert.Empty(body["conditions"]!["users"]!["excludeGroups"]!.AsArray());
        Assert.Empty(body["conditions"]!["users"]!["excludeUsers"]!.AsArray());
        Assert.Equal(RestoreFixture.Role, body["conditions"]!["users"]!["includeRoles"]![0]!.GetValue<string>()); // role IDs are the same in every tenant
        // IDs created during the restore are placeholders in the plan and are filled in when their object exists.
        Assert.StartsWith("@@new:", body["conditions"]!["locations"]!["excludeLocations"]![0]!.GetValue<string>());
        Assert.StartsWith("@@new:", body["grantControls"]!["authenticationStrength"]!["id"]!.GetValue<string>());
        Assert.DoesNotContain("@odata.context", body.ToJsonString());
        Assert.Single(body["grantControls"]!["authenticationStrength"]!.AsObject()); // only the ID is sent
        Assert.Equal(RestoreFixture.App, Policy(plan, "Block legacy authentication").Body!["conditions"]!["applications"]!["includeApplications"]![0]!.GetValue<string>());
    }

    [Fact]
    public async Task Plan_OffersASameNamedGroupButNeverChoosesIt_AndUsesTheIdOnceAPersonDoes()
    {
        var target = new FakeTarget();
        var targetGroup = "a9999999-0000-0000-0000-000000000009";
        target.Groups.Add(new JsonObject { ["id"] = targetGroup, ["displayName"] = "CA-Exclusions" });
        target.AppIds.Add(RestoreFixture.App);
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("matched"));
        var decisions = new Dictionary<string, string> { [ConditionalAccessRestorer.DecisionKey(ReferenceKind.User, RestoreFixture.User)] = ConditionalAccessRestorer.Remove };

        var offered = await Restorer(target).PlanAsync(backup, decisions, CancellationToken.None);

        // A same-named group is a suggestion, not a decision: the policy stays blocked until a person picks it.
        var group = offered.References.Single(r => r.Kind == ReferenceKind.Group);
        Assert.False(group.Decided);
        Assert.Equal(targetGroup, Assert.Single(group.Candidates).Key);
        Assert.Equal(RestoreAction.Blocked, Policy(offered, "Require MFA for admins").Action);
        // The same app ID is the same app, so that one needs no decision.
        Assert.Equal(ConditionalAccessRestorer.Keep, offered.References.Single(r => r.Kind == ReferenceKind.Application).Decision);

        decisions[group.Key] = targetGroup;
        var plan = await Restorer(target).PlanAsync(backup, decisions, CancellationToken.None);

        Assert.Equal(targetGroup, Policy(plan, "Require MFA for admins").Body!["conditions"]!["users"]!["excludeGroups"]![0]!.GetValue<string>());
        Assert.Equal(RestoreAction.Create, Policy(plan, "Block legacy authentication").Action);
    }

    [Fact]
    public async Task Apply_CreatesDependenciesFirst_ThenPoliciesPointingAtTheNewIds()
    {
        var target = new FakeTarget();
        var journal = TestFolders.New("restore-journal");
        var restorer = Restorer(target, journal);
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("apply"));
        var plan = await restorer.PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        var outcomes = await restorer.ApplyAsync(plan, null, CancellationToken.None);

        Assert.Equal(5, outcomes.Count);
        Assert.All(outcomes, o => Assert.True(o.Created, o.Message));
        Assert.Equal([GraphWriter.ContextsPath + "/c1", GraphWriter.StrengthsPath, GraphWriter.LocationsPath, GraphWriter.PoliciesPath, GraphWriter.PoliciesPath], target.Writes.Select(w => w.Path));
        Assert.Equal(HttpMethod.Patch, target.Writes[0].Method);
        var newLocation = outcomes.Single(o => o.Kind == "Named location").NewId;
        var newStrength = outcomes.Single(o => o.Kind == "Authentication strength").NewId;
        var sent = target.Writes.Single(w => w.Body["displayName"]!.GetValue<string>() == "Require MFA for admins").Body;
        Assert.Equal(newLocation, sent["conditions"]!["locations"]!["excludeLocations"]![0]!.GetValue<string>());
        Assert.Equal(newStrength, sent["grantControls"]!["authenticationStrength"]!["id"]!.GetValue<string>());
        Assert.All(target.Writes.Where(w => w.Path == GraphWriter.PoliciesPath), w => Assert.Equal(ConditionalAccessRestorer.ReportOnly, w.Body["state"]!.GetValue<string>()));
        Assert.All(target.Writes, w => Assert.DoesNotContain("@@new:", w.Body.ToJsonString()));
        var journalText = File.ReadAllText(restorer.JournalPath);
        Assert.Contains("\"state\":\"created\"", journalText);
        Assert.DoesNotContain(FakeGraph.Token, journalText);
    }

    [Fact]
    public async Task Apply_WhenADependencyFails_DoesNotAttemptWhatNeedsIt_ButStillCreatesTheRest()
    {
        var target = new FakeTarget { FailCreateNamed = "Head office" };
        var restorer = Restorer(target);
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("dependency"));
        var plan = await restorer.PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        var outcomes = await restorer.ApplyAsync(plan, null, CancellationToken.None);

        Assert.Contains("The target rejected this object.", outcomes.Single(o => o.Name == "Head office").Message);
        Assert.Contains("depends on", outcomes.Single(o => o.Name == "Require MFA for admins").Message);
        Assert.True(outcomes.Single(o => o.Name == "Block legacy authentication").Created);
        Assert.DoesNotContain(target.Writes, w => w.Body["displayName"]?.GetValue<string>() == "Require MFA for admins");
        Assert.Equal(1, target.Writes.Count(w => w.Body["displayName"]?.GetValue<string>() == "Head office")); // never retried
    }

    [Fact]
    public async Task Plan_LeavesExistingObjectsAlone_AndReusesAnExistingLocation()
    {
        var target = new FakeTarget();
        target.Policies.Add(new JsonObject { ["id"] = "existing-policy", ["displayName"] = "Block legacy authentication" });
        target.Locations.Add(new JsonObject { ["id"] = "existing-location", ["displayName"] = "Head office" });
        target.ContextIds.Add("c1");
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("existing"));

        var plan = await Restorer(target).PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        Assert.Equal(RestoreAction.AlreadyExists, Policy(plan, "Block legacy authentication").Action);
        Assert.Equal(RestoreAction.AlreadyExists, plan.Items.Single(i => i.Kind == "Named location").Action);
        Assert.Equal(RestoreAction.AlreadyExists, plan.Items.Single(i => i.Kind == "Authentication context").Action);
        Assert.Equal("existing-location", Policy(plan, "Require MFA for admins").Body!["conditions"]!["locations"]!["excludeLocations"]![0]!.GetValue<string>());
    }

    [Fact]
    public async Task Plan_RefusesToRestoreIntoTheTenantTheBackupCameFrom()
    {
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("same-tenant"));
        var source = new FakeGraph();
        var restorer = new ConditionalAccessRestorer(source.Reader(), new GraphWriter(new HttpClient(source), FakeGraph.Connection, _ => Task.FromResult(new GraphToken(FakeGraph.Token, FakeGraph.Connection.TenantId))), TestFolders.New("journal"));

        var error = await Assert.ThrowsAsync<InvalidDataException>(() => restorer.PlanAsync(backup, new Dictionary<string, string>(), CancellationToken.None));

        Assert.Contains("taken from the tenant you are signed in to", error.Message);
        Assert.Empty(source.Requests);
    }

    [Theory]
    [InlineData("policy")]
    [InlineData("location")]
    [InlineData("strength")]
    public async Task Plan_RefusesABackupWhoseObjectsExistHereUnderTheSameId_WhateverTenantItsManifestNames(string kind)
    {
        var target = new FakeTarget();
        if (kind == "policy") target.Policies.Add(new JsonObject { ["id"] = "f0000000-0000-0000-0000-000000000002", ["displayName"] = "Renamed since" });
        if (kind == "location") target.Locations.Add(new JsonObject { ["id"] = RestoreFixture.Location, ["displayName"] = "Renamed since" });
        if (kind == "strength") target.Strengths.Add(new JsonObject { ["id"] = RestoreFixture.CustomStrength, ["displayName"] = "Renamed since", ["policyType"] = "custom" });
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("own-" + kind));

        var error = await Assert.ThrowsAsync<InvalidDataException>(() => Restorer(target).PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None));

        Assert.Contains("appears to come from the tenant you are signed in to", error.Message);
        Assert.Empty(target.Writes);
    }

    [Fact]
    public async Task Plan_BuiltInStrengthsSharingTheirIdWithEveryTenant_DoNotLookLikeTheSourceTenant()
    {
        var backup = ConditionalAccessBackupFile.Load(await RestoreFixture.BackupAsync("builtin-shared"));
        Assert.Contains(backup.Strengths, s => s["id"]!.GetValue<string>() == RestoreFixture.BuiltInStrength); // backed up, and present in the target too

        var plan = await Restorer(new FakeTarget()).PlanAsync(backup, RestoreFixture.RemoveEverything(), CancellationToken.None);

        Assert.Equal(RestoreAction.BuiltIn, plan.Items.Single(i => i.SourceId == RestoreFixture.BuiltInStrength).Action);
    }

    [Fact]
    public async Task Load_RefusesABackupLargerInTotalThanTheCap()
    {
        var folder = await RestoreFixture.BackupAsync("total-cap");

        Assert.Equal(200L * 1024 * 1024, ConditionalAccessBackupFile.MaxTotalBytes);
        Assert.Contains("add up to more than", Assert.Throws<InvalidDataException>(() => ConditionalAccessBackupFile.Load(folder, maxTotalBytes: 100)).Message);
    }

    [Fact]
    public async Task Load_RefusesALinkForTheBackupOrInsideIt_EvenWhenItLeadsToIdenticalFiles()
    {
        var folder = await RestoreFixture.BackupAsync("link");
        var linkedBackup = Path.Combine(TestFolders.New("link-to-backup"), "backup");
        TestFolders.Junction(linkedBackup, folder);
        Assert.Contains("link", Assert.Throws<InvalidDataException>(() => ConditionalAccessBackupFile.Load(linkedBackup)).Message);

        var policies = Path.Combine(folder, ConditionalAccessReferences.SectionId, "policies");
        var elsewhere = TestFolders.New("link-target");
        foreach (var file in Directory.GetFiles(policies)) File.Copy(file, Path.Combine(elsewhere, Path.GetFileName(file)));
        Directory.Delete(policies, recursive: true);
        TestFolders.Junction(policies, elsewhere);

        Assert.Contains("link to another location", Assert.Throws<InvalidDataException>(() => ConditionalAccessBackupFile.Load(folder)).Message);
    }

    [Fact]
    public void Links_AreJunctionsMountPointsAndSymbolicLinks_NotCloudPlaceholdersOrOtherReparsePoints()
    {
        Assert.True(FileLinks.IsRedirectTag(0xA0000003));  // junction or volume mount point
        Assert.True(FileLinks.IsRedirectTag(0xA000000C));  // symbolic link
        Assert.True(FileLinks.IsRedirectTag(0xA000001D));  // WSL symbolic link
        Assert.False(FileLinks.IsRedirectTag(0x9000001A)); // OneDrive cloud file or folder
        Assert.False(FileLinks.IsRedirectTag(0x9000601A)); // OneDrive placeholder variant
        Assert.False(FileLinks.IsRedirectTag(0x80000013)); // deduplicated file

        var folder = TestFolders.New("reparse");
        var junction = Path.Combine(folder, "junction");
        TestFolders.Junction(junction, TestFolders.New("reparse-target"));
        var placeholder = Directory.CreateDirectory(Path.Combine(folder, "placeholder")).FullName;
        using (TestFolders.NonLinkReparsePoint(placeholder))
        {
            Assert.True((File.GetAttributes(placeholder) & FileAttributes.ReparsePoint) != 0);
            Assert.False(FileLinks.IsLink(placeholder));
        }
        Assert.True(FileLinks.IsLink(junction));
        Assert.False(FileLinks.IsLink(folder));
        Assert.False(FileLinks.IsLink(Path.Combine(folder, "missing")));
        // Documents redirected to OneDrive, where it is on this computer.
        var documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (documents.Length > 0 && (File.GetAttributes(documents) & FileAttributes.ReparsePoint) != 0) Assert.False(FileLinks.IsLink(documents));
    }

    [Fact]
    public async Task Writer_OnlyCreatesUnderConditionalAccessPaths()
    {
        var target = new FakeTarget();
        var writer = target.Writer();

        await Assert.ThrowsAsync<InvalidOperationException>(() => writer.CreateAsync("/v1.0/users", new JsonObject(), CancellationToken.None));
        await Assert.ThrowsAsync<InvalidOperationException>(() => writer.CreateAsync(GraphWriter.PoliciesPath + "/some-id", new JsonObject(), CancellationToken.None));
        await Assert.ThrowsAsync<InvalidOperationException>(() => writer.DefineContextAsync("c1/../../users", new JsonObject(), CancellationToken.None));

        Assert.Empty(target.Writes);
    }

    [Fact]
    public async Task Backup_RecordsTheNamesOfReferencedObjects_BesideThePolicies()
    {
        var handler = new NamesHandler();
        var reader = new GraphReader(new HttpClient(handler), FakeGraph.Connection, _ => Task.FromResult(new GraphToken(FakeGraph.Token, FakeGraph.Connection.TenantId)));
        var collector = new TenantCollector(reader, new FakeScripts(), TestFolders.Scripts);

        var snapshot = await collector.CollectAsync([BackupCatalog.Get(ConditionalAccessReferences.SectionId)], new BackupTarget(FakeGraph.Connection.TenantId, GraphCloud.Global), null, CancellationToken.None);

        var names = JsonNode.Parse(snapshot.Items.Single(i => i.FileName == ConditionalAccessReferences.FileName).Json)!.AsArray();
        Assert.Equal("CA-Exclusions", names.Single(n => n!["id"]!.GetValue<string>() == RestoreFixture.Group)!["displayName"]!.GetValue<string>());
        Assert.All(handler.Methods, m => Assert.Equal(HttpMethod.Get, m));
    }

    private sealed class NamesHandler : HttpMessageHandler
    {
        public List<HttpMethod> Methods { get; } = [];
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Methods.Add(request.Method);
            var path = request.RequestUri!.AbsolutePath;
            var body = path == GraphWriter.PoliciesPath
                ? $$"""{"value":[{"id":"f0000000-0000-0000-0000-000000000001","displayName":"P","conditions":{"users":{"includeUsers":["All"],"excludeGroups":["{{RestoreFixture.Group}}"]} } }]}"""
                : path == "/v1.0/directoryObjects/" + RestoreFixture.Group ? $$"""{"id":"{{RestoreFixture.Group}}","displayName":"CA-Exclusions"}"""
                : """{"value":[]}""";
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(body) });
        }
    }
}
