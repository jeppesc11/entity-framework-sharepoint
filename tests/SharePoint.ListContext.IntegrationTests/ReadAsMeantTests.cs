using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of the hub's ItPeople, its Reviewers as person values.</summary>
public sealed class ItReviewed
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldValueCollection? Reviewers { get; set; }
}

public sealed class ItReviewedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItReviewed> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItReviewed>().ToList("Lists/ItPeople").InSiteRole("Hub");
}

/// <summary>An item of ItColumns, with columns mapped to types that cannot hold their values, and a navigation over what a lookup shows.</summary>
public sealed class ItMistyped
{
    public int Id { get; set; }
    public string? Department { get; set; }
    public string? Topics { get; set; }
    public string? Place { get; set; }
    public IFieldTaxonomyValue? Picture { get; set; }
    public ItTypedEngagement? Engagement { get; set; }
}

public sealed class ItMistypedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItMistyped> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItMistyped>().ToList("Lists/ItColumns").InSiteRole("CustomerSite").HasOne(i => i.Engagement).ViaLookup("Engagement_x003a_Client");
    }
}

/// <summary>What the library counts on SharePoint for when it reads empty people, judges a model and compares instants.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ReadAsMeantTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItReviewedContext>(options => options.BindSiteRole("Hub", sites.Hub))
        .AddListContext<ItMistypedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItTypedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_multi_person_column_is_read_into_person_values_also_when_it_is_empty_and_saved_as_it_was_read()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var (first, second) = (sites.People[0], sites.People[1]);
        await using var context = _tenant.Context<ItReviewedContext>();
        await context.ValidateModelAsync();
        context.Items.AddRange([
            new() { Title = $"{run} both", Reviewers = new FieldValueCollection([new FieldUserValue(first), new FieldUserValue(second)]) },
            new() { Title = $"{run} nobody" }]);
        await context.SaveChangesAsync();

        var read = await ReadAsync();
        Assert.Equal([[first, second], []], read.Select(Ids));

        read.ForEach(i => i.Title += " again");
        context.Items.UpdateRange(read);
        await context.SaveChangesAsync();
        Assert.Equal([[first, second], []], (await ReadAsync()).Select(Ids));

        async Task<List<ItReviewed>> ReadAsync() => await context.Items.Where(i => i.Title!.StartsWith(run)).OrderBy(i => i.Id).ToListAsync();
        static int[] Ids(ItReviewed item) => [.. item.Reviewers!.Values.Cast<IFieldUserValue>().Select(p => p.LookupId)];
    }

    [TenantFact]
    public async Task Validating_the_model_refuses_properties_that_cannot_hold_terms_a_location_or_an_image_and_a_navigation_over_a_dependent_lookup()
    {
        await using var context = _tenant.Context<ItMistypedContext>();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("(5 deviations)", error.Message);
        Assert.All(["Department", "Topics", "Place", "Picture"], name => Assert.Contains($"property '{nameof(ItMistyped)}.{name}'", error.Message));
        Assert.Contains("follows lookup column 'Engagement_x003a_Client' of List Lists/ItColumns", error.Message);
    }

    [TenantFact]
    public async Task A_filter_on_an_instant_between_two_seconds_finds_the_items_CSharp_does()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var noon = new DateTime(2026, 6, 15, 12, 0, 0, DateTimeKind.Utc);
        await using var context = _tenant.Context<ItTypedContext>();
        context.Items.AddRange(Enumerable.Range(-1, 4).Select(s => new ItTypedItem { Title = run, Due = noon.AddSeconds(s) }));
        await context.SaveChangesAsync();
        var all = await context.Items.Where(i => i.Title == run).ToListAsync();
        Assert.Equal(4, all.Count);

        foreach (var instant in new[] { noon, noon.AddMilliseconds(1), noon.AddMilliseconds(500), noon.AddMilliseconds(999) })
        {
            await SameAsync(i => i.Title == run && i.Due < instant, i => i.Due < instant);
            await SameAsync(i => i.Title == run && i.Due <= instant, i => i.Due <= instant);
            await SameAsync(i => i.Title == run && i.Due > instant, i => i.Due > instant);
            await SameAsync(i => i.Title == run && i.Due >= instant, i => i.Due >= instant);
        }

        // A save drops the fraction, so an item is found by the instant it was saved with.
        var saved = new ItTypedItem { Title = run, Due = noon.AddMinutes(1).AddMilliseconds(500) };
        context.Items.Add(saved);
        await context.SaveChangesAsync();
        Assert.Equal(saved.Id, (await context.Items.SingleAsync(i => i.Title == run && i.Due == saved.Due)).Id);

        async Task SameAsync(System.Linq.Expressions.Expression<Func<ItTypedItem, bool>> inSharePoint, Func<ItTypedItem, bool> inMemory) =>
            Assert.Equal(
                all.Where(inMemory).Select(i => i.Id).Order(),
                (await context.Items.Where(inSharePoint).ToListAsync()).Select(i => i.Id).Order());
    }
}
