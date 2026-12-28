namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Random queries on random items, held against the same query run in memory. They find what nobody thought of writing a test for:
/// what happens where paths through a model meet, lead back to where they came from, or are cut into pages.
/// </summary>
/// <remarks>
/// A failure names the number of the query it is of, which makes the same query, on the same items, every time. After a change to how
/// queries are planned or run, set <c>LISTCONTEXT_RANDOM_QUERIES</c> to try more of them than every test run does, e.g. 20000.
/// </remarks>
public sealed class RandomQueryTests
{
    private const int Queries = 500;

    [Fact]
    public Task A_query_returns_what_it_does_in_memory() => RandomTrial.ForManyAsync(Queries, OnItemsOfItsOwn, trial => trial.QueryAsync());

    [Fact]
    public Task A_Select_reads_what_it_does_in_memory() => RandomTrial.ForManyAsync(Queries, OnItemsOfItsOwn, trial => trial.SelectAsync());

    [Fact]
    public Task An_Entity_changed_while_its_query_streams_stays_as_changed() =>
        RandomTrial.ForManyAsync(Queries, OnItemsOfItsOwn, trial => trial.StreamAsync());

    /// <summary>
    /// A trial on items that no other has, some of which are gone or none, on two Sites or on one, which come in pages of a few or all at once, and which
    /// SharePoint looks through a few or all at a time.
    /// </summary>
    private static RandomTrial OnItemsOfItsOwn(int seed)
    {
        // Not made from the numbers its query is made from, or a kind of query would only ever meet the same kind of items.
        var random = new Random(seed + 1_000_000);
        var sharePoint = new SimulatedSharePoint
        {
            PageSize = random.Next(2) == 0 ? null : random.Next(1, 6),
            LooksThrough = random.Next(2) == 0 ? null : random.Next(1, 8),
        };
        var log = new LoggedRequests(sharePoint);
        var context = new AgencyContext(new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency"))
            .BindSiteRole("Hub", new Uri($"https://contoso.sharepoint.com/sites/{(random.Next(4) == 0 ? "agency" : "hub")}"))
            .UseGateway(sharePoint)
            .UseLoggerFactory(log));
        var items = new RandomItems(
            context.Model, random, versionOf: (_, entity, original) => 10 * entity.IdOf(original), someAreGone: random.Next(2) == 0, someKeysEndInSpaces: random.Next(2) == 0);
        sharePoint.Hold(items, context.Model, context.SiteFor);
        return new RandomTrial(seed, context, items) { CheckLog = log.Check };
    }
}
