using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

/// <summary>AnyAsync asks what decides whether there is an item, and nothing else that the query says.</summary>
public sealed class AnyAsyncTests
{
    private const string OnlyId = """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /></ViewFields><RowLimit Paged="TRUE">1</RowLimit>""";

    /// <summary>SharePoint refuses most orders of a large List, and the answer does not depend on them.</summary>
    [Fact]
    public async Task The_order_is_not_asked_for()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 3);
        await using var context = Projects.Context(gateway);

        Assert.True(await context.ProjectRequests.OrderBy(r => r.Title).ThenByDescending(r => r.Budget).AnyAsync());

        Assert.Equal($"""<View Scope="Recursive">{OnlyId}</View>""", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    /// <summary>The items of several requests have no common order, but there is one or there is not.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Over_500_related_items_may_match_the_filter_of_an_ordered_query(bool isThereOne)
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        for (var id = 1; id <= 501; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        if (isThereOne)
        {
            engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-501"), ("LedgerNumber", null));
        }

        await using var context = Engagements.Context(gateway);

        Assert.Equal(isThereOne, await context.Engagements.Where(e => e.Client!.Title == "Contoso").OrderBy(e => e.Title).AnyAsync());
    }

    [Fact]
    public async Task An_Include_and_a_ThenInclude_are_neither_fetched_nor_logged()
    {
        var (gateway, offers, _, _) = Offers.Fake();
        var log = new RecordingLoggerProvider();
        using var loggers = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = new OffersContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Catalog.CustomerSiteUrl))
            .UseGateway(gateway)
            .UseLoggerFactory(loggers));

        Assert.True(await context.Offers.Include(o => o.MainProduct).Include(o => o.Products).ThenInclude(p => p.Supplier).AnyAsync());

        var request = Assert.Single(gateway.CamlRequests);
        Assert.Equal((offers.Id, $"""<View Scope="Recursive">{OnlyId}</View>"""), (request.ListId, request.ViewXml));
        Assert.EndsWith("Requests sent: 1. Items: 1.", Assert.Single(log.Entries, entry => entry.Level == LogLevel.Information).Message);
    }

    [Fact]
    public async Task A_Select_that_throws_for_the_item_does_not_run()
    {
        var (gateway, list) = Projects.Fake();
        OrderingAndRowLimitTests.AddRows(list, 1);
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.Select(r => int.Parse(r.Title!));

        await Assert.ThrowsAsync<FormatException>(() => query.ToListAsync());
        Assert.True(await query.AnyAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_filter_on_a_related_text_is_joined_and_the_Include_beside_it_reads_nothing(bool inAnyAsync)
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("Title", "R1"), ("RelationCustomer", Relations.Lookup(3)), ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Include(r => r.Customer).Include(r => r.User);

        Assert.True(await (inAnyAsync ? query.AnyAsync(r => r.Customer!.Title == "Contoso") : query.Where(r => r.Customer!.Title == "Contoso").AnyAsync()));

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="Customer_Title" /><Value Type="Lookup">Contoso</Value></Eq></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">1</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_filter_on_a_related_choice_takes_its_own_request_first(bool inAnyAsync)
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts.Row(3, ("Title", "Contoso"), ("Tier", "Gold"));
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(3)));
        await using var context = Accounts.Context(gateway);
        var query = context.Orders.Include(o => o.Account);

        Assert.True(await (inAnyAsync ? query.AnyAsync(o => o.Account!.Tier == AccountTier.Gold) : query.Where(o => o.Account!.Tier == AccountTier.Gold).AnyAsync()));

        Assert.Equal([accounts.Id, orders.Id], gateway.CamlRequests.Select(r => r.ListId));
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><Value Type="Integer">3</Value></Values></In></Where></Query>""" +
            $"{OnlyId}</View>",
            gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task It_gives_false_where_nothing_matches_and_for_a_Take_of_none_which_sends_nothing()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Include(r => r.Customer).OrderBy(r => r.Title);

        Assert.False(await query.Take(0).Select(r => r.Title).AnyAsync());
        Assert.Empty(gateway.Requests);
        Assert.False(await query.AnyAsync(r => r.Title == "R1"));
    }

    /// <summary>Otherwise a query would pass here, and fail with ToListAsync.</summary>
    [Fact]
    public async Task What_cannot_be_translated_is_refused_also_in_a_part_that_is_left_out()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        await AssertRefusedAsync(context.Relations.OrderBy(r => r.Customer!.City));
        await AssertRefusedAsync(context.Relations.OrderBy(r => r.Title).ThenBy(r => r.CustomerId));
        await AssertRefusedAsync(context.Relations.Include(r => r.Title));
        await AssertRefusedAsync(context.Relations.Select(r => r.Title).Select(title => title!.Length));

        Assert.Empty(gateway.Requests);
    }

    private static async Task AssertRefusedAsync<T>(IListQueryable<T> query)
    {
        var refused = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Equal(refused.Message, (await Assert.ThrowsAsync<NotSupportedException>(() => query.AnyAsync())).Message);
    }
}
