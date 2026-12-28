using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of a List whose title has characters that mean something in a URL. Each List has a class for it by title, and one by address.</summary>
public abstract class ItNamed
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class ItNextByTitle : ItNamed;

public sealed class ItNextByAddress : ItNamed;

public sealed class ItMixByTitle : ItNamed;

public sealed class ItMixByAddress : ItNamed;

public sealed class ItNamedContext(ListContextOptions options) : ListContext(options)
{
    public const string Next = "C# and what's next?";
    public const string Mix = "100% A/B & C";

    /// <summary>The addresses that SharePoint gave the Lists, by title. The model is made once, so they are set before the first List Context is.</summary>
    public static Dictionary<string, string> Addresses { get; } = [];

    public ListSet<ItNextByTitle> NextByTitle { get; set; } = null!;
    public ListSet<ItNextByAddress> NextByAddress { get; set; } = null!;
    public ListSet<ItMixByTitle> MixByTitle { get; set; } = null!;
    public ListSet<ItMixByAddress> MixByAddress { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItNextByTitle>().ToListWithTitle(Next).InSiteRole("CustomerSite");
        model.Entity<ItNextByAddress>().ToList(Addresses[Next]).InSiteRole("CustomerSite");
        model.Entity<ItMixByTitle>().ToListWithTitle(Mix).InSiteRole("CustomerSite");
        model.Entity<ItMixByAddress>().ToList(Addresses[Mix]).InSiteRole("CustomerSite");
    }
}

/// <summary>Lists whose names have to be encoded in the request that finds them.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ListNameTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItNamedContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_List_is_found_by_its_title_and_by_the_address_that_SharePoint_gave_it_whatever_characters_they_have()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer2))
        {
            foreach (var title in new[] { ItNamedContext.Next, ItNamedContext.Mix })
            {
                var list = await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
                await list.LoadAsync(l => l.RootFolder);
                ItNamedContext.Addresses[title] = list.RootFolder.ServerRelativeUrl[(Uri.UnescapeDataString(sites.Customer2.AbsolutePath).TrimEnd('/').Length + 1)..];
                output.WriteLine($"{title}: {ItNamedContext.Addresses[title]}");
            }
        }

        await using var context = _tenant.Context<ItNamedContext>(s => s.BindSiteRole("CustomerSite", sites.Customer2));
        await context.ValidateModelAsync();
        context.NextByTitle.Add(new ItNextByTitle { Title = "next" });
        context.MixByTitle.Add(new ItMixByTitle { Title = "mix" });
        await context.SaveChangesAsync();

        Assert.Equal("next", (await context.NextByTitle.SingleAsync()).Title);
        Assert.Equal("next", (await context.NextByAddress.SingleAsync()).Title);
        Assert.Equal("mix", (await context.MixByTitle.SingleAsync()).Title);
        Assert.Equal("mix", (await context.MixByAddress.SingleAsync()).Title);
    }
}
