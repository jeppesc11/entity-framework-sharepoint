namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Number, Currency and DateTime columns through a Server Join, against the spike Lists: the projected values
/// must equal a direct read, and filters on them, which SharePoint gets wrong on projected fields, must equal the same
/// filter evaluated in memory over a direct read.
/// </summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class ProjectedColumnTypesTests(ITestOutputHelper output) : IAsyncLifetime
{
    private static readonly DateTime March15 = new(2026, 3, 15, 13, 45, 0, DateTimeKind.Utc);
    private static readonly DateTime June1 = new(2026, 6, 1, 0, 0, 0, DateTimeKind.Utc);

    private readonly Tenant _tenant = new(output);

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Projected_Number_DateTime_and_Currency_values_equal_a_direct_read_in_one_request()
    {
        await using var spike = _tenant.Spike();
        await spike.ValidateModelAsync();
        var direct = (await spike.Targets.ToListAsync()).ToDictionary(t => t.Id);

        var query = spike.Sources.Include(s => s.Target);
        var plan = await query.ToQueryPlanAsync();
        var sources = await query.ToListAsync();

        Assert.Single(plan.Steps);
        Assert.True(sources.Count >= 6, $"expected the six seeded sources, found {sources.Count}");
        foreach (var source in sources.Where(s => s.Target is not null))
        {
            var expected = direct[source.Target!.Id];
            Assert.Equal(
                (expected.Title, expected.Amount, expected.Due, expected.Price, expected.Day, expected.Percent),
                (source.Target.Title, source.Target.Amount, source.Target.Due, source.Target.Price, source.Target.Day, source.Target.Percent));
            Assert.True(source.Target.Due is null || source.Target.Due.Value.Kind == DateTimeKind.Utc);
        }

        // The awkward values, read independently of the library's conversion.
        Assert.Contains(sources, s => s.Target is { Amount: -0.25, Price: 1000000m });
        Assert.Contains(sources, s => s.Target is { Amount: 1e20, Price: 5m });
        Assert.Contains(sources, s => s.Target is { Amount: null, Due: null, Price: null });
        Assert.Contains(sources, s => s.Target?.Due == new DateTime(2026, 12, 31, 23, 30, 0, DateTimeKind.Utc));
        Assert.Contains(sources, s => s.Target is { Amount: 1e-7, Percent: 0.00125 } && s.Target.Day == new DateTime(2026, 3, 15, 0, 0, 0, DateTimeKind.Utc));
    }

    [TenantFact]
    public async Task Filters_on_included_Number_DateTime_and_Currency_columns_match_the_same_filter_in_memory()
    {
        await using var spike = _tenant.Spike();
        var all = await spike.Sources.Include(s => s.Target).ToListAsync();
        var cases = new (string Name, System.Linq.Expressions.Expression<Func<SpikeSource, bool>> Filter)[]
        {
            ("Amount == 1234.5", s => s.Target!.Amount == 1234.5),
            ("Amount > 1000", s => s.Target!.Amount > 1000),
            ("Amount < 0", s => s.Target!.Amount < 0),
            ("Price > 1000", s => s.Target!.Price > 1000),
            ("Price < 1", s => s.Target!.Price < 1),
            ("Due == March 15 13:45 UTC", s => s.Target!.Due == March15),
            ("Due > June 1 00:00 UTC", s => s.Target!.Due > June1),
            ("Due >= June 1 00:00 UTC", s => s.Target!.Due >= June1),
            ("Amount == null", s => s.Target!.Amount == null),
        };

        foreach (var (name, filter) in cases)
        {
            var expected = all.Where(s => s.Target is not null).Where(filter.Compile()).Select(s => s.Id).Order().ToList();
            var actual = (await spike.Sources.Include(s => s.Target).Where(filter).ToListAsync()).Select(s => s.Id).Order().ToList();
            Assert.True(expected.SequenceEqual(actual), $"{name}: expected [{string.Join(",", expected)}], got [{string.Join(",", actual)}]");
            Assert.NotEmpty(expected);
        }
    }
}
