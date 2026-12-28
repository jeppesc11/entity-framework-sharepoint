using Microsoft.Extensions.Logging;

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

    /// <summary>SharePoint's ids of time zones: of Copenhagen, one that is not put forward, one half an hour off, and UTC.</summary>
    private static readonly int[] TimeZones = [3, 17, 88, 93];

    [Fact]
    public Task A_query_returns_what_it_does_in_memory() => RandomTrial.ForManyAsync(Queries, seed => OnItemsOfItsOwn(seed), trial => trial.QueryAsync());

    [Fact]
    public Task A_Select_reads_what_it_does_in_memory() => RandomTrial.ForManyAsync(Queries, seed => OnItemsOfItsOwn(seed), trial => trial.SelectAsync());

    [Fact]
    public Task An_Entity_changed_while_its_query_streams_stays_as_changed() =>
        RandomTrial.ForManyAsync(Queries, seed => OnItemsOfItsOwn(seed), trial => trial.StreamAsync());

    [Fact]
    public Task A_filter_finds_what_it_does_in_memory_also_where_a_column_is_empty_whose_property_cannot_be_null() =>
        RandomTrial.ForManyAsync(Queries, seed => OnItemsOfItsOwn(seed, someAreEmpty: true), trial => trial.FindAsync());

    [Fact]
    public Task AnyAsync_tells_whether_there_is_an_item_in_memory() =>
        RandomTrial.ForManyAsync(Queries, seed => OnItemsOfItsOwn(seed, someAreEmpty: true), trial => trial.AnyAsync());

    /// <summary>
    /// The library finds the related items first, and asks for the items that lead to 500 of them at a time. Only with more of them does a query pass that.
    /// </summary>
    [Fact]
    public Task A_filter_finds_what_it_does_in_memory_also_with_over_500_related_items()
    {
        // It takes a while to make so many items, so some trials share them.
        var (made, sharePoint, items) = (-1, new SimulatedSharePoint(), (RandomItems?)null);
        return RandomTrial.ForManyAsync(
            Queries,
            seed =>
            {
                if (seed / 25 != made)
                {
                    made = seed / 25;
                    var random = new Random(made + 2_000_000);
                    sharePoint = new SimulatedSharePoint { PageSize = random.Next(2) == 0 ? null : 100 };
                    using var context = ContextOf(sharePoint, hub: "hub");
                    items = new RandomItems(
                        context.Model,
                        random,
                        versionOf: (_, _, _) => 1,
                        someAreGone: true,
                        manyLeadNowhere: true,
                        countOf: entity => entity.Name is nameof(Colleague) ? 60 : 640);
                    sharePoint.Hold(items, context.Model, context.SiteFor);
                }

                return new RandomTrial(seed, ContextOf(sharePoint, hub: "hub"), items!);
            },
            trial => trial.FindOnOneLookupAsync());
    }

    private static AgencyContext ContextOf(SimulatedSharePoint sharePoint, string hub, ILoggerFactory? log = null)
    {
        var options = new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency"))
            .BindSiteRole("Hub", new Uri($"https://contoso.sharepoint.com/sites/{hub}"))
            .UseGateway(sharePoint);
        return new AgencyContext(log is null ? options : options.UseLoggerFactory(log));
    }

    /// <summary>
    /// A trial on items that no other has, some of which are gone or none, on two Sites or on one, which come in pages of a few or all at once, and which
    /// SharePoint looks through a few or all at a time. The Sites are English or Danish, which compare text otherwise.
    /// </summary>
    private static RandomTrial OnItemsOfItsOwn(int seed, bool someAreEmpty = false)
    {
        // Not made from the numbers its query is made from, or a kind of query would only ever meet the same kind of items.
        var random = new Random(seed + 1_000_000);
        var sharePoint = new SimulatedSharePoint
        {
            PageSize = random.Next(2) == 0 ? null : random.Next(1, 6),
            LooksThrough = random.Next(2) == 0 ? null : random.Next(1, 8),
            Language = random.Next(2) == 0 ? SharePointText.English : SharePointText.Danish,
            TimeZone = random.Pick(TimeZones),
        };
        var log = new LoggedRequests(sharePoint);
        var context = ContextOf(sharePoint, hub: random.Next(4) == 0 ? "agency" : "hub", log);
        var items = new RandomItems(
            context.Model,
            random,
            versionOf: (_, entity, original) => 10 * entity.IdOf(original),
            someAreGone: random.Next(2) == 0,
            someKeysAreWrittenOtherwise: random.Next(2) == 0,
            someAreEmpty: someAreEmpty,
            language: sharePoint.Language);
        sharePoint.Hold(items, context.Model, context.SiteFor);
        return new RandomTrial(seed, context, items) { CheckLog = log.Check };
    }
}
