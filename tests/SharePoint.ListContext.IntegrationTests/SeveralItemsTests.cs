using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItTyped, as a bundle of several engagements, each of which leads on to its client on the hub.</summary>
public sealed class ItBundle
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IReadOnlyList<int>? EngagementIds { get; set; }
    public IReadOnlyList<ItEngagement>? Engagements { get; set; }
}

public sealed class ItBundlesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItBundle> Bundles { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItClient>().ToList("Lists/ItClients").InSiteRole("Hub");
        model.Entity<ItEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite")
            .HasVersion(e => e.Version)
            .HasOne(e => e.Client).ViaKey(e => e.ClientNumber, c => c.ClientNumber);
        model.Entity<ItBundle>().ToList("Lists/ItTyped").InSiteRole("CustomerSite").HasMany(b => b.Engagements).ViaLookup("itEngagements");
    }
}

/// <summary>Queries through a lookup with several values, on customer Site 1, whose first two engagements have a client on the hub.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class SeveralItemsTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItBundlesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1).BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Includes_Selects_and_filters_go_on_from_each_of_several_items()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = _tenant.Context<ItBundlesContext>();
        context.Bundles.AddRange(
        [
            new ItBundle { Title = $"{run} both", EngagementIds = [2, 1] },
            new ItBundle { Title = $"{run} orphan", EngagementIds = [3] },
            new ItBundle { Title = $"{run} none" },
        ]);
        await context.SaveChangesAsync();
        var ours = context.Bundles.Where(b => b.Title!.StartsWith(run));

        var included = await ours.Include(b => b.Engagements).ThenInclude(e => e.Client).ToListAsync();
        var selected = await ours.Select(b => new { Clients = b.Engagements!.Select(e => e.Client!.Title).ToList(), First = b.Engagements!.FirstOrDefault()!.Client!.Title }).ToListAsync();
        var audits = await ours.Where(b => b.Engagements!.Any(e => e.ClientNumber == "C-001" && e.Title == "Contoso audit")).ToListAsync();

        Assert.Equal([["Fabrikam", "Contoso"], [null], []], included.Select(b => b.Engagements!.Select(e => e.Client?.Title)));
        Assert.Equal([["Fabrikam", "Contoso"], [null], []], selected.Select(b => b.Clients));
        Assert.Equal(["Fabrikam", null, null], selected.Select(b => b.First));
        Assert.Equal($"{run} both", Assert.Single(audits).Title);
    }

    /// <summary>
    /// Each bundle holds two of the engagements asked for. SharePoint would give it twice for two Ins, or, since the query reads its engagements, only the
    /// first page of the bundles.
    /// </summary>
    [TenantFact]
    public async Task Two_conditions_on_one_lookup_find_every_item_once_to_the_last_page()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = _tenant.Context<ItBundlesContext>();
        context.Bundles.AddRange(Enumerable.Range(1, 30).Select(i => new ItBundle { Title = $"{run} {i}", EngagementIds = [1, 2, 3] }));
        await context.SaveChangesAsync();
        int[] some = [1, 2], others = [2, 3];
        var ours = context.Bundles.Where(b => b.EngagementIds!.Any(id => some.Contains(id)) && b.EngagementIds!.Any(id => others.Contains(id)) && b.Title!.StartsWith(run));

        var all = await ours.ToListAsync();
        var most = await ours.OrderBy(b => b.Id).Take(25).ToListAsync();

        Assert.Equal(30, all.Select(b => b.Id).Distinct().Count());
        Assert.Equal(30, all.Count);
        Assert.Equal(all.Select(b => b.Id).Order().Take(25), most.Select(b => b.Id));
    }
}
