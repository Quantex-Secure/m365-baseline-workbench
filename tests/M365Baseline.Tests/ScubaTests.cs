using System.IO;
using M365Baseline.Core;
using Xunit;

namespace M365Baseline.Tests;

public sealed class ScubaTests
{
    [Fact]
    public void Parse_ReadsControlsPerProduct_AndStripsHtml()
    {
        var report = ScubaResults.Parse(TestFolders.SampleResults, "ScubaResults_test.json");

        Assert.Equal("Contoso Test", report.TenantName);
        Assert.Equal("2.0.0", report.ToolVersion);
        Assert.Equal(3, report.Controls.Count);
        Assert.Equal(1, report.Count("Fail"));
        Assert.Equal(1, report.Count("Warning"));
        var first = report.Controls[0];
        Assert.Equal(("AAD", "Legacy Authentication", "MS.AAD.1.1v1"), (first.Product, first.Group, first.ControlId));
        Assert.Equal("Legacy authentication SHALL be blocked.", first.Requirement);
        Assert.DoesNotContain("<", first.Details);
        Assert.Equal("1 policy found: Block high risk & more", report.Controls[1].Details);
    }

    [Theory]
    [InlineData("not json")]
    [InlineData("""{"MetaData":{}}""")]
    [InlineData("""{"Results":{"AAD":[]}}""")]
    public void Parse_RejectsFilesThatAreNotScubaResults(string json) =>
        Assert.Throws<InvalidDataException>(() => ScubaResults.Parse(json, "x.json"));

    [Fact]
    public async Task Run_StartsScubaGearInWindowsPowerShell_AndLoadsTheResultsItWrote()
    {
        var outPath = TestFolders.New("scuba");
        var scripts = new FakeScripts((request, output) =>
        {
            var folder = Directory.CreateDirectory(Path.Combine(FakeScripts.Argument(request, "OutPath"), "M365BaselineConformance_2026_11_27_10_00_00")).FullName;
            File.WriteAllText(Path.Combine(folder, "ScubaResults_df678ddd-66c2-4097.json"), TestFolders.SampleResults);
            File.WriteAllText(Path.Combine(folder, "BaselineReports.html"), "<html></html>");
            output("ScubaGear finished.");
            return 0;
        });

        var report = await new ScubaRunner(scripts, TestFolders.Scripts).RunAsync(["aad", "exo"], "commercial", outPath, _ => { }, CancellationToken.None);

        var request = scripts.Requests.Single();
        Assert.True(request.WindowsPowerShell);
        Assert.Equal("aad,exo", FakeScripts.Argument(request, "ProductNames"));
        Assert.Equal("commercial", FakeScripts.Argument(request, "M365Environment"));
        Assert.Equal(3, report.Controls.Count);
        Assert.NotNull(report.HtmlReportPath);
    }

    [Fact]
    public async Task Run_AsMe_UsesTheKeptSession_SoLaterRunsReuseTheSignIn()
    {
        var scripts = new FakeScripts();
        var kept = new FakeScubaSession();
        var runner = new ScubaRunner(scripts, TestFolders.Scripts, kept);
        var output = new List<string>();

        await runner.RunAsync(["aad"], "commercial", TestFolders.New("scuba-session-1"), output.Add, CancellationToken.None);
        await runner.RunAsync(["aad"], "commercial", TestFolders.New("scuba-session-2"), output.Add, CancellationToken.None);

        Assert.Empty(scripts.Requests); // no fresh PowerShell process per run
        Assert.Equal(2, kept.Runs.Count);
        Assert.Equal(["Signing in.", "Reusing the earlier sign-in."], output);
    }

    [Fact]
    public async Task Run_WithCertificate_PassesAllThreeValues_AndNeedsNoSignInWindow()
    {
        var kept = new FakeScubaSession();
        var scripts = new FakeScripts((request, _) =>
        {
            var folder = Directory.CreateDirectory(Path.Combine(FakeScripts.Argument(request, "OutPath"), "M365BaselineConformance_x")).FullName;
            File.WriteAllText(Path.Combine(folder, "ScubaResults_x.json"), TestFolders.SampleResults);
            return 0;
        });
        var certificate = new ScubaCertificate("22222222-2222-2222-2222-222222222222", "fedcba9876543210fedcba9876543210fedcba98", "contoso.onmicrosoft.com");

        await new ScubaRunner(scripts, TestFolders.Scripts, kept).RunAsync(["aad"], "commercial", TestFolders.New("scuba-cert"), _ => { }, CancellationToken.None, certificate);

        var request = scripts.Requests.Single();
        Assert.Empty(kept.Runs); // the interactive session is not used
        Assert.False(request.Interactive);
        Assert.True(request.WindowsPowerShell);
        Assert.Equal(certificate.AppId, FakeScripts.Argument(request, "AppId"));
        Assert.Equal("FEDCBA9876543210FEDCBA9876543210FEDCBA98", FakeScripts.Argument(request, "CertificateThumbprint"));
        Assert.Equal("contoso.onmicrosoft.com", FakeScripts.Argument(request, "Organization"));
    }

    [Theory]
    [InlineData("not-a-guid", "fedcba9876543210fedcba9876543210fedcba98", "contoso.onmicrosoft.com")]
    [InlineData("22222222-2222-2222-2222-222222222222", "too-short", "contoso.onmicrosoft.com")]
    [InlineData("22222222-2222-2222-2222-222222222222", "fedcba9876543210fedcba9876543210fedcba98", "contoso; Remove-Item")]
    public async Task Run_RejectsBadCertificateDetails_WithoutStartingAnything(string appId, string thumbprint, string organization)
    {
        var scripts = new FakeScripts();

        await Assert.ThrowsAsync<InvalidDataException>(() => new ScubaRunner(scripts, TestFolders.Scripts)
            .RunAsync(["aad"], "commercial", TestFolders.New("scuba-badcert"), _ => { }, CancellationToken.None, new ScubaCertificate(appId, thumbprint, organization)));

        Assert.Empty(scripts.Requests);
    }

    [Fact]
    public async Task RealSession_AnswersAnInvalidRequest_AndStaysOpenForTheNext()
    {
        // Runs the real bundled script in Windows PowerShell with a product name it must refuse; nothing signs in.
        using var kept = new PowerShellScubaSession(TestFolders.Scripts);
        var output = new List<string>();

        var first = await kept.RunAsync(["not-a-product"], "commercial", TestFolders.New("scuba-real"), output.Add, CancellationToken.None);
        var second = await kept.RunAsync(["aad"], "moon", TestFolders.New("scuba-real"), output.Add, CancellationToken.None);

        Assert.Equal(2, first);
        Assert.Equal(2, second);
        Assert.True(kept.Open);
        Assert.Equal(2, output.Count(line => line.Contains("not valid", StringComparison.Ordinal)));
        kept.Close();
        Assert.False(kept.Open);
    }

    [Fact]
    public async Task Run_RejectsUnknownProductOrEnvironment_WithoutStartingAnything()
    {
        var scripts = new FakeScripts();
        var runner = new ScubaRunner(scripts, TestFolders.Scripts);
        var outPath = TestFolders.New("scuba-invalid");

        await Assert.ThrowsAsync<InvalidDataException>(() => runner.RunAsync(["aad; Remove-Item"], "commercial", outPath, _ => { }, CancellationToken.None));
        await Assert.ThrowsAsync<InvalidDataException>(() => runner.RunAsync(["aad"], "moon", outPath, _ => { }, CancellationToken.None));
        await Assert.ThrowsAsync<InvalidDataException>(() => runner.RunAsync([], "commercial", outPath, _ => { }, CancellationToken.None));

        Assert.Empty(scripts.Requests);
    }

    [Fact]
    public async Task Run_WhenScubaGearWritesNoResults_ReportsTheExitCode()
    {
        var runner = new ScubaRunner(new FakeScripts((_, _) => 3), TestFolders.Scripts);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => runner.RunAsync(["aad"], "commercial", TestFolders.New("scuba-none"), _ => { }, CancellationToken.None));

        Assert.Contains("exit code 3", error.Message);
    }

    [Fact]
    public async Task InstalledVersion_IsNullWhenModuleIsMissing_AndParsedWhenPresent()
    {
        var missing = await ScriptModules.InstalledVersionAsync(new FakeScripts((_, _) => 1), TestFolders.Scripts, ScubaCatalog.Module, true, CancellationToken.None);
        var present = await ScriptModules.InstalledVersionAsync(new FakeScripts((_, output) => { output("2.0.0"); return 0; }), TestFolders.Scripts, ScubaCatalog.Module, true, CancellationToken.None);

        Assert.Null(missing);
        Assert.Equal("2.0.0", present);
    }

    [Fact]
    public async Task PowerShellRunner_RunsTheBundledVersionScript_ForAMissingModule()
    {
        var version = await ScriptModules.InstalledVersionAsync(new PowerShellRunner(), TestFolders.Scripts, "NoSuchModule.For.Tests", windowsPowerShell: true, CancellationToken.None);

        Assert.Null(version);
    }
}
