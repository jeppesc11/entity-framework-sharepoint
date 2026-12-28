using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item whose calculated columns fail where its count is 0.</summary>
public sealed class ItRate
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public double? Count { get; set; }
    public double? Share { get; set; }
    public string? Label { get; set; }
}

/// <summary>An item that points at a rate.</summary>
public sealed class ItRated
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? RateId { get; set; }
    public ItRate? Rate { get; set; }
}

public sealed class ItRatesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItRate> Rates { get; set; } = null!;
    public ListSet<ItRated> Rated { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItRate>().ToList("Lists/ItRates").InSiteRole("CustomerSite").HasReadOnlyColumn(r => r.Share).HasReadOnlyColumn(r => r.Label);
        model.Entity<ItRated>().ToList("Lists/ItRated").InSiteRole("CustomerSite").HasOne(r => r.Rate).ViaLookup("Rate", r => r.RateId);
    }
}

/// <summary>Calculated columns whose formula fails for an item, on Lists of their own on customer Site 1: a number and a text, read, filtered, and through a lookup.</summary>
/// <remarks>The guide to scaffolding counts on them.</remarks>
[Collection(CrossSitesCollection.Name)]
public sealed class FailedFormulaTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private static Task? _lists;

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItRatesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    /// <summary>Makes the Lists for the first of the tests. If it cannot, every one of them says why.</summary>
    public Task InitializeAsync() => _lists ??= AddListsAsync();

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_item_whose_formula_fails_is_read_with_null_and_found_as_one_that_is_not_empty_and_that_differs_from_a_text()
    {
        await using var context = _tenant.Context<ItRatesContext>();
        await context.ValidateModelAsync();

        var rates = await context.Rates.OrderBy(r => r.Id).ToListAsync();
        foreach (var rate in rates)
        {
            output.WriteLine($"{rate.Title}: share {Shown(rate.Share)}, label {Shown(rate.Label)}");
        }

        Assert.Equal([("works", 0.5, "Half"), ("fails", null, null)], rates.Select(r => (r.Title, r.Share, r.Label)));
        Assert.Equal(["works", "fails"], await FindAsync("share != null", context.Rates.Where(r => r.Share != null)));
        Assert.Equal(["works", "fails"], await FindAsync("label != null", context.Rates.Where(r => r.Label != null)));
        Assert.Empty(await FindAsync("share == null", context.Rates.Where(r => r.Share == null)));
        Assert.Empty(await FindAsync("label == null", context.Rates.Where(r => r.Label == null)));
        Assert.Equal(["works"], await FindAsync("share != 5", context.Rates.Where(r => r.Share != 5)));
        Assert.Equal(["works"], await FindAsync("label != \"5\"", context.Rates.Where(r => r.Label != "5")));
        Assert.Equal(["works", "fails"], await FindAsync("label != \"Other\"", context.Rates.Where(r => r.Label != "Other")));
    }

    /// <summary>Through a join SharePoint gives the text <c>0</c> for one that fails, as for a formula that gives 0. So both are fetched by the id.</summary>
    [TenantFact]
    public async Task A_related_item_whose_formula_fails_is_read_with_null()
    {
        await using var context = _tenant.Context<ItRatesContext>();

        output.WriteLine((await context.Rated.Include(r => r.Rate).ToQueryPlanAsync()).ToString());
        var shares = await context.Rated.OrderBy(r => r.Id).Select(r => r.Rate!.Share).ToListAsync();
        output.WriteLine($"Shares: {string.Join(", ", shares.Select(share => Shown(share)))}");
        Assert.Equal([0.5, null], shares);

        var labels = await context.Rated.OrderBy(r => r.Id).Select(r => r.Rate!.Label).ToListAsync();
        output.WriteLine($"Labels: {string.Join(", ", labels.Select(Shown))}");
        Assert.Equal<string?>(["Half", null], labels);

        var rated = await context.Rated.Include(r => r.Rate).OrderBy(r => r.Id).ToListAsync();
        Assert.Equal([(0.5, "Half"), (null, null)], rated.Select(r => (r.Rate!.Share, r.Rate.Label)));
    }

    private async Task<IReadOnlyList<string?>> FindAsync(string filter, IListQueryable<ItRate> query)
    {
        var titles = await query.OrderBy(r => r.Id).Select(r => r.Title).ToListAsync();
        output.WriteLine($"{filter}: {string.Join(", ", titles)}");
        return titles;
    }

    private static string Shown(object? value) => value is null ? "null" : FormattableString.Invariant($"'{value}'");

    private async Task AddListsAsync()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var rates = await site.Web.Lists.AddAsync("ItRates", ListTemplateType.GenericList);
            await rates.Fields.AddNumberAsync("Count", new FieldNumberOptions());
            await rates.Fields.AddCalculatedAsync("Share", new FieldCalculatedOptions { Formula = "=1/[Count]", OutputType = FieldType.Number });
            await rates.Fields.AddCalculatedAsync("Label", new FieldCalculatedOptions { Formula = "=IF(1/[Count]=0.5,\"Half\",\"Other\")", OutputType = FieldType.Text });
            var rated = await site.Web.Lists.AddAsync("ItRated", ListTemplateType.GenericList);
            await rated.Fields.AddLookupAsync("Rate", new FieldLookupOptions { LookupListId = rates.Id, LookupFieldName = "Title" });
        }

        await using var context = _tenant.Context<ItRatesContext>();
        ItRate works = new() { Title = "works", Count = 2 }, fails = new() { Title = "fails", Count = 0 };
        context.Rates.AddRange([works, fails]);
        await context.SaveChangesAsync();
        context.Rated.AddRange([new() { Title = "of the one that works", RateId = works.Id }, new() { Title = "of the one that fails", RateId = fails.Id }]);
        await context.SaveChangesAsync();
    }
}
