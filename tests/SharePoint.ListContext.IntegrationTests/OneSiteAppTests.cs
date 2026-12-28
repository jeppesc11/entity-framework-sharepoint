using SharePoint.Lists.Tool;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A test of an app registration that has access to one Site, so it is skipped unless that is named, also when the other tests against a tenant run.</summary>
public sealed class OneSiteAppFactAttribute : FactAttribute
{
    public const string Variable = "LISTCONTEXT_ONE_SITE_APP";

    public OneSiteAppFactAttribute()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1" || App.Count != 3)
        {
            Skip = $"It needs an app that has access to one Site; set {TenantFactAttribute.Variable}=1, and {Variable} to its client id, the thumbprint of its certificate " +
                "and the address of the Site, with commas between them, to run it.";
        }
    }

    public static IReadOnlyList<string> App =>
        (Environment.GetEnvironmentVariable(Variable) ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
}

/// <summary>What the two commands of the guide to signing in with a certificate give, once an administrator has run them. README.md says what it takes. It only reads.</summary>
public sealed class OneSiteAppTests(ITestOutputHelper log) : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-it-{Guid.NewGuid():N}");

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [OneSiteAppFact]
    public async Task An_app_that_the_guides_commands_gave_one_Site_reads_that_one_and_no_other()
    {
        await using var tenant = new Tenant(output: null);
        var given = new Uri(OneSiteAppFactAttribute.App[2]);
        var other = new Uri(tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!);
        Assert.NotEqual(given, other);

        var (exitCode, error) = await ScaffoldAsync(given, "given", tenant.Configuration["SignIn:TenantId"]!);
        Assert.True(exitCode == 0, error);
        Assert.Contains("ScaffoldedContext.cs", Directory.GetFiles(Path.Combine(_folder, "given")).Select(Path.GetFileName));

        (exitCode, error) = await ScaffoldAsync(other, "other", tenant.Configuration["SignIn:TenantId"]!);
        Assert.NotEqual(0, exitCode);
        Assert.Contains($"Site {other} is not accessible: SharePoint answered ", error);
        Assert.False(Directory.Exists(Path.Combine(_folder, "other")));
    }

    private async Task<(int ExitCode, string Error)> ScaffoldAsync(Uri site, string folder, string tenantId)
    {
        var error = new StringWriter();
        var exitCode = await ScaffoldCommand.RunAsync(
            [
                "scaffold",
                "--site", $"Site={site}",
                "--context", "ScaffoldedContext",
                "--namespace", "Scaffolded",
                "--output", Path.Combine(_folder, folder),
                "--tenant-id", tenantId,
                "--client-id", OneSiteAppFactAttribute.App[0],
                "--certificate-thumbprint", OneSiteAppFactAttribute.App[1],
            ],
            TextWriter.Null,
            error,
            _ => null,
            SharePointSignIn.With);
        log.WriteLine(error.ToString());
        return (exitCode, error.ToString());
    }
}
