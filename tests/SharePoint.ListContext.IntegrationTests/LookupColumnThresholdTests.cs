namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// SharePoint's lookup column threshold, against SpikeSources: fifteen single-value lookups, more than the twelve columns
/// SharePoint looks up for one query. Item S1 has every lookup set.
/// </summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class LookupColumnThresholdTests(ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output);

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_query_reading_fifteen_lookups_for_their_ids_is_one_request_and_gives_those_that_reading_what_they_show_does()
    {
        await using var spike = _tenant.SpikeWide();
        await spike.ValidateModelAsync();

        var (plan, shownPlan) = (await spike.Sources.ToQueryPlanAsync(), await spike.ShownSources.ToQueryPlanAsync());
        output.WriteLine($"{plan}{shownPlan}");
        var sources = await spike.Sources.ToListAsync();
        var shown = (await spike.ShownSources.ToListAsync()).ToDictionary(s => s.Id);

        Assert.Equal(1, plan.ExpectedRequests);
        Assert.Contains("SharePoint would look up as many as 15 columns for the step, more than its limit of 12, so spikeL12, spikeL13, spikeL14 are fetched by ID", shownPlan.ToString());
        Assert.True(sources.Count >= 6, $"expected the six seeded sources, found {sources.Count}");
        Assert.Equal(sources.Count, shown.Count);
        Assert.All(sources, source => Assert.Equal(shown[source.Id].Lookups.Select(l => l!.LookupId > 0 ? l.LookupId : (int?)null), source.LookupIds));

        var s1 = Assert.Single(sources, s => s.Title == "S1");
        Assert.All(s1.LookupIds, id => Assert.Equal(s1.TargetId, id));
        Assert.All(shown[s1.Id].Lookups, lookup => Assert.Equal("T1", lookup!.LookupValue));
    }

    [TenantFact]
    public async Task A_query_joining_through_one_lookup_and_comparing_another_by_its_id_reads_what_eleven_more_show()
    {
        // The main request has SharePoint look up exactly twelve columns, one of them the join's: it refuses it if a join counted as more
        // than the lookup column it follows, or a condition on an id counted too.
        await using var spike = _tenant.SpikeWide();
        var query = spike.ShownSources.Include(s => s.Target).Where(s => s.L13 != null);

        var plan = await query.ToQueryPlanAsync();
        output.WriteLine(plan.ToString());
        var source = Assert.Single(await query.ToListAsync(), s => s.Title == "S1");

        Assert.Contains("SharePoint would look up as many as 15 columns for the step, more than its limit of 12, so spikeL12, spikeL13, spikeL14 are fetched by ID", plan.ToString());
        Assert.Equal("T1", source.Target?.Title);
        Assert.All(source.Lookups, lookup => Assert.Equal("T1", lookup!.LookupValue));
    }

    [TenantFact]
    public async Task A_query_comparing_thirteen_lookups_by_their_ids_is_one_request()
    {
        await using var spike = _tenant.SpikeWide();

        var source = await spike.Sources
            .Where(s => s.TargetId == 1 && s.L01Id == 1 && s.L02Id == 1 && s.L03Id == 1 && s.L04Id == 1 && s.L05Id == 1 && s.L06Id == 1 &&
                        s.L07Id == 1 && s.L08Id == 1 && s.L09Id == 1 && s.L10Id == 1 && s.L11Id == 1 && s.L12Id == 1)
            .SingleAsync();

        Assert.Equal("S1", source.Title);
    }

    [TenantFact]
    public async Task A_query_joining_through_twelve_lookups_reads_the_ids_of_them_all_and_through_thirteen_fails_before_it_is_sent()
    {
        await using var spike = _tenant.SpikeWide();
        var twelve = spike.Sources.Where(s => s.Title == "S1")
            .Include(s => s.L01).Include(s => s.L02).Include(s => s.L03).Include(s => s.L04).Include(s => s.L05).Include(s => s.L06)
            .Include(s => s.L07).Include(s => s.L08).Include(s => s.L09).Include(s => s.L10).Include(s => s.L11).Include(s => s.L12);

        var source = await twelve.SingleAsync();
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => twelve.Include(s => s.L13).ToListAsync());

        output.WriteLine(error.Message);
        Assert.All([source.L01, source.L12], target => Assert.Equal("T1", target?.Title));
        Assert.All(source.LookupIds, id => Assert.Equal(1, id));
        Assert.Contains("Lists/SpikeSources", error.Message);
        Assert.Contains("more than 12", error.Message);
    }
}
