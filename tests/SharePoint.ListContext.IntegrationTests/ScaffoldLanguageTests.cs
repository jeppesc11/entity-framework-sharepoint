using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>The same Lists give the same files, whoever scaffolds them. On Project Alpha, a Danish Site, which is only read.</summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class ScaffoldLanguageTests(ITestOutputHelper output)
{
    [TenantFact]
    public async Task The_files_are_the_same_whatever_the_language_of_the_one_who_signs_in()
    {
        await using var asTheSite = new Tenant(output);
        await using var asAnEnglishUser = new Tenant(output, services => services
            .ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new InEnglish())));
        Assert.Equal("Titel", await TitleAsync(asTheSite));
        Assert.Equal("Title", await TitleAsync(asAnEnglishUser));

        var (danish, english) = (await ScaffoldAsync(asTheSite), await ScaffoldAsync(asAnEnglishUser));

        Assert.Equal(danish.Files, english.Files);
        Assert.Equal(danish.Warnings, english.Warnings);
        Assert.Contains("/// <summary>Titel</summary>", english.Files.Single(f => f.Name == "ProjectTasks.cs").Content);
    }

    /// <summary>What SharePoint calls the Title column to the one who asks.</summary>
    private static async Task<string> TitleAsync(Tenant tenant)
    {
        using var context = await tenant.PnPContextAsync(SiteOf(tenant));
        var list = await context.Web.Lists.GetByTitleAsync("ProjectTasks", l => l.Fields.QueryProperties(f => f.InternalName, f => f.Title));
        return list.Fields.AsRequested().Single(f => f.InternalName == "Title").Title;
    }

    /// <summary>Scaffolds every List of the Site that users see, with its system columns, whose names are translated too.</summary>
    private static async Task<ScaffoldedCode> ScaffoldAsync(Tenant tenant)
    {
        await using var scope = tenant.Scope();
        return await new Scaffolder(scope.ServiceProvider.GetRequiredService<IPnPContextFactory>()).ScaffoldAsync(
            [new RequestedSite("Project", SiteOf(tenant), [])], new ScaffoldOptions("ProjectContext", "Scaffolded") { SystemColumns = true });
    }

    private static Uri SiteOf(Tenant tenant) => new(tenant.Configuration["ProjectAlpha:SiteRoles:Project"]!);

    /// <summary>Has SharePoint answer as it does a user whose language is English (verified on a tenant).</summary>
    private sealed class InEnglish : DelegatingHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            request.Headers.AcceptLanguage.ParseAdd("en-US");
            return base.SendAsync(request, cancellationToken);
        }
    }
}
