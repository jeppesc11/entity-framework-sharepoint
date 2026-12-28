using Microsoft.Extensions.Logging;
using static SharePoint.Lists.Tests.Engagements;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Keys of a Logical Relationship that no request can carry, such as a number with the line break U+000B that Word makes. One item with such a key does not stop the others: it leads
/// to nothing, as an empty key does, and the log says so.
/// </summary>
public sealed class UnsendableKeyTests
{
    private const string Unsendable = "C-\u000B2";

    private readonly RecordingLoggerProvider _log = new();
    private readonly FakeSharePointGateway _gateway;
    private readonly FakeSharePointGateway.FakeList _engagements;

    public UnsendableKeyTests()
    {
        (_gateway, _engagements, var clients, _) = Fake();
        _engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-1"));
        _engagements.Row(2, ("Title", "E2"), ("ClientNumber", Unsendable));
        _engagements.Row(3, ("Title", "E3"), ("ClientNumber", "C-3"));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("Revenue", 5d));
        clients.Row(71, ("Title", "Fabrikam"), ("ClientNumber", Unsendable), ("Revenue", 5d));
        clients.Row(72, ("Title", "Tailspin"), ("ClientNumber", "C-3"), ("Revenue", 5d));
    }

    private IEnumerable<string> Warnings =>
        _log.Entries.Where(entry => entry is { Level: LogLevel.Warning, Category: "SharePoint.Lists.Query" }).Select(entry => entry.Message);

    [Fact]
    public async Task Include_gives_the_other_items_what_they_point_at_and_this_one_null()
    {
        await using var context = Create();

        var found = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal(["Contoso", null, "Tailspin"], found.Select(e => e.Client?.Title));
        Assert.Equal(Unsendable, found[1].ClientNumber);
        Assert.Equal(WarningOf(2, "Lists/Engagements", CustomerSiteUrl), Assert.Single(Warnings));
    }

    [Fact]
    public async Task So_does_Select()
    {
        await using var context = Create();

        var found = await context.Engagements.Select(e => new { e.Title, Client = e.Client!.Title }).ToListAsync();

        Assert.Equal([("E1", "Contoso"), ("E2", null), ("E3", "Tailspin")], found.Select(e => (e.Title, (string?)e.Client)));
        Assert.Equal(WarningOf(2, "Lists/Engagements", CustomerSiteUrl), Assert.Single(Warnings));
    }

    [Fact]
    public async Task A_filter_that_meets_an_item_with_such_a_key_gives_what_points_at_the_others()
    {
        await using var context = Create();

        var found = await context.Engagements.Where(e => e.Client!.Revenue == 5).ToListAsync();

        Assert.Equal(["E1", "E3"], found.Select(e => e.Title));
        Assert.Equal(WarningOf(71, "Lists/Clients", HubUrl), Assert.Single(Warnings));
    }

    /// <summary>Visits on different pages lead to one project, whose client no request can ask for.</summary>
    [Fact]
    public async Task An_item_that_a_query_meets_again_and_again_is_warned_of_once()
    {
        var (gateway, lists) = MixedChains.Fake();
        lists.Visits.PageSize = 1;
        foreach (var visit in new[] { 1, 2, 3 })
        {
            lists.Visits.Row(visit,
                ("Title", $"V{visit}"),
                ("ClientNumber", null),
                ("VisitProject", Relations.Lookup(10)),
                ("Project_Title", new Projected(10, "Alpha")),
                ("Project_ClientNumber", new Projected(10, Unsendable)));
        }

        lists.Projects.Row(10, ("LedgerNumber", null));
        await using var context = new MixedContext(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(MixedChains.HubUrl))
            .BindSiteRole("CustomerSite", new Uri(MixedChains.CustomerSiteUrl))
            .UseGateway(gateway)
            .UseLoggerFactory(CreateLoggerFactory()));

        var found = await context.Visits.Include(v => v.Project).ThenInclude(p => p!.Client).ToListAsync();

        Assert.Equal(["Alpha", "Alpha", "Alpha"], found.Select(v => v.Project!.Title));
        Assert.All(found, visit => Assert.Null(visit.Project!.Client));
        Assert.Equal(WarningOf(10, "Lists/Projects", MixedChains.CustomerSiteUrl), Assert.Single(Warnings));
    }

    /// <summary>Half an emoji, as a text has that was cut after so many characters. A whole one can be sent, as can a tab.</summary>
    [Theory]
    [InlineData(new[] { '\uD83D' }, "U+D83D")]
    [InlineData(new[] { '\uFFFF' }, "U+FFFF")]
    [InlineData(new[] { '\uD83D', '\uDE00' }, null)]
    [InlineData(new[] { '\t' }, null)]
    public async Task Only_a_key_with_a_character_that_no_request_can_carry_is_left_out(char[] characters, string? named)
    {
        _engagements.Rows.Clear();
        _engagements.Row(4, ("Title", "E4"), ("ClientNumber", $"C-{new string(characters)}4"));
        await using var context = Create();

        await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal(named is null ? 2 : 1, _gateway.CamlRequests.Count());
        if (named is null)
        {
            Assert.Empty(Warnings);
        }
        else
        {
            Assert.Contains($"the character {named},", Assert.Single(Warnings));
        }
    }

    private static string WarningOf(int item, string list, string site) =>
        $"Item {item} of List {list} on Site {new Uri(site)} counts as one without a key: the text in its column 'ClientNumber' has the character U+000B, " +
        "which no request to SharePoint can carry. Take that character out of the item.";

    private EngagementsContext Create() => Context(_gateway, new ListContextOptions().UseLoggerFactory(CreateLoggerFactory()));

    private ILoggerFactory CreateLoggerFactory() => LoggerFactory.Create(logging => logging.AddProvider(_log).SetMinimumLevel(LogLevel.Debug));
}
