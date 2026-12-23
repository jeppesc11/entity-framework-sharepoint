using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of SpikeTargets, its DateTime columns as <see cref="DateTimeOffset"/>s.</summary>
public sealed class SpikeOffsetTarget
{
    public int Id { get; set; }
    public DateTimeOffset? Due { get; set; }

    /// <summary>A date-only column.</summary>
    public DateTimeOffset? Day { get; set; }
}

public sealed class SpikeOffsetSource
{
    public int Id { get; set; }
    public SpikeOffsetTarget? Target { get; set; }
}

public sealed class SpikeOffsetContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<SpikeOffsetSource> Sources { get; set; } = null!;
    public ListSet<SpikeOffsetTarget> Targets { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<SpikeOffsetTarget>().ToList("Lists/SpikeTargets").InSiteRole("Project")
            .HasColumnName(t => t.Due, "spikeDue").HasColumnName(t => t.Day, "spikeDay");
        model.Entity<SpikeOffsetSource>().ToList("Lists/SpikeSources").InSiteRole("Project").HasOne(s => s.Target).ViaLookup("spikeTarget");
    }
}

/// <summary>An item of a customer Site's ItTyped, its Due as a <see cref="DateTimeOffset"/>.</summary>
public sealed class ItOffsetItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public DateTimeOffset? Due { get; set; }
}

public sealed class ItOffsetContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItOffsetItem> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItOffsetItem>().ToList("Lists/ItTyped").InSiteRole("CustomerSite");
}

/// <summary>
/// DateTime columns as <see cref="DateTimeOffset"/>s: compared with the same columns read as DateTimes from the spike
/// Lists, which are only read, and saved to customer Site 2, whose time zone is Auckland's.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class DateTimeOffsetTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<SpikeOffsetContext>()
        .AddListContext<ItOffsetContext>(options => options.BindSiteRole("CustomerSite", sites.Customer2)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    [Trait(TenantTests.Category, TenantTests.ExistingLists)]
    public async Task Direct_and_projected_reads_filters_and_ordering_agree_with_the_same_columns_as_DateTimes()
    {
        await using var asDateTimes = _tenant.Spike();
        await using var context = _tenant.Context<SpikeOffsetContext>(
            options => options.BindSiteRole("Project", new Uri(_tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!)));
        await context.ValidateModelAsync();
        var expected = (await asDateTimes.Targets.ToListAsync()).ToDictionary(t => t.Id);

        var direct = await context.Targets.ToListAsync();
        var projected = (await context.Sources.Include(s => s.Target).ToListAsync()).Where(s => s.Target is not null).ToList();

        Assert.Equal(expected.Keys.Order(), direct.Select(t => t.Id).Order());
        Assert.NotEmpty(projected);
        Assert.All(direct.Concat(projected.Select(s => s.Target!)), target =>
        {
            Same(expected[target.Id].Due, target.Due);
            Same(expected[target.Id].Day, target.Day);
        });
        Assert.Contains(direct, t => t.Due is null);
        Assert.Contains(direct, t => t.Day is not null);

        // March 15 13:45 UTC, by a clock two hours ahead.
        var instant = new DateTimeOffset(2026, 3, 15, 15, 45, 0, TimeSpan.FromHours(2));
        Assert.Equal(Ids(direct.Where(t => t.Due == instant)), Ids(await context.Targets.Where(t => t.Due == instant).ToListAsync()));
        Assert.Equal(Ids(direct.Where(t => t.Due > instant)), Ids(await context.Targets.Where(t => t.Due > instant).ToListAsync()));
        Assert.Equal(
            projected.Where(s => s.Target!.Due >= instant).Select(s => s.Id).Order(),
            (await context.Sources.Where(s => s.Target!.Due >= instant).ToListAsync()).Select(s => s.Id).Order());
        Assert.Equal(
            (await asDateTimes.Targets.OrderBy(t => t.Due).ThenBy(t => t.Id).ToListAsync()).Select(t => t.Id),
            (await context.Targets.OrderBy(t => t.Due).ThenBy(t => t.Id).ToListAsync()).Select(t => t.Id));

        static void Same(DateTime? asDateTime, DateTimeOffset? asOffset)
        {
            Assert.Equal(asDateTime, asOffset?.UtcDateTime);
            Assert.True(asOffset is null || asOffset.Value.Offset == TimeSpan.Zero);
        }

        static IEnumerable<int> Ids(IEnumerable<SpikeOffsetTarget> targets) => targets.Select(t => t.Id).Order();
    }

    [TenantFact]
    public async Task It_is_saved_as_its_instant_and_emptied_on_a_Site_in_another_time_zone()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = _tenant.Context<ItOffsetContext>();
        var item = new ItOffsetItem { Title = run, Due = new DateTimeOffset(2026, 12, 21, 23, 30, 0, TimeSpan.FromHours(-8)) };
        context.Items.Add(item);
        await context.SaveChangesAsync();

        var read = await context.Items.SingleAsync(i => i.Title == run && i.Due == item.Due);
        Assert.Equal(new DateTime(2026, 12, 22, 7, 30, 0, DateTimeKind.Utc), read.Due!.Value.UtcDateTime);
        Assert.Equal(TimeSpan.Zero, read.Due.Value.Offset);

        read.Due = null;
        context.Items.Update(read);
        await context.SaveChangesAsync();
        Assert.Equal(item.Id, (await context.Items.SingleAsync(i => i.Title == run && i.Due == null)).Id);
    }
}
