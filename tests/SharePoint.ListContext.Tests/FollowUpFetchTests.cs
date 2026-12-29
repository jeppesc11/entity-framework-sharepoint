using System.Globalization;
using System.Xml.Linq;
using Microsoft.Extensions.Logging;
using static SharePoint.Lists.Tests.Accounts;

namespace SharePoint.Lists.Tests;

public sealed class FollowUpFetchTests
{
    private const string OrdersWithAccountJoinCaml =
        """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Account_owshiddenversion" /><FieldRef Name="Account_Title" />""" +
        """<FieldRef Name="Account_Revenue" /><FieldRef Name="Account_Since" /><FieldRef Name="Account_Balance" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
        """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join></Joins>""" +
        """<ProjectedFields><Field Name="Account_owshiddenversion" Type="Lookup" List="Account" ShowField="owshiddenversion" /><Field Name="Account_Title" Type="Lookup" List="Account" ShowField="Title" />""" +
        """<Field Name="Account_Revenue" Type="Lookup" List="Account" ShowField="Revenue" />""" +
        """<Field Name="Account_Since" Type="Lookup" List="Account" ShowField="Since" />""" +
        """<Field Name="Account_Balance" Type="Lookup" List="Account" ShowField="Balance" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";

    [Fact]
    public async Task Including_an_Entity_plans_a_Server_Join_for_its_Projectable_Columns_and_a_follow_up_fetch_for_the_rest()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Orders.Include(o => o.Account).ToQueryPlanAsync();

        Assert.Equal(2, plan.Steps.Count);
        var join = plan.Steps[0];
        Assert.Equal(QueryPlanStepKind.Query, join.Kind);
        Assert.Equal(["Account"], join.ServerJoins);
        Assert.Equal(OrdersWithAccountJoinCaml, join.Caml);

        var followUp = plan.Steps[1];
        Assert.Equal(QueryPlanStepKind.FollowUpFetch, followUp.Kind);
        Assert.Equal("Lists/Accounts", followUp.List);
        Assert.Equal(new Uri(CustomerSiteUrl), followUp.Site);
        Assert.Equal("Account", followUp.Navigation);
        Assert.Equal("ID", followUp.KeyField);
        Assert.Equal(500, followUp.ChunkSize);
        Assert.Null(followUp.Chunks);
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Notes" /><FieldRef Name="Tier" /><FieldRef Name="AccountRegion" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            followUp.Caml);
        Assert.Contains("determined at run time", plan.ToString());

        // Planning reads the Referenced List's schema to classify its columns, but never fetches items.
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Follow_up_values_land_on_the_same_navigation_instances_as_the_Server_Join_values()
    {
        var (gateway, orders, accounts) = Fake();
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
                ("Account_Revenue", new Projected(7, "1250.50000000000")), ("Account_Since", new Projected(7, "2019-04-01T00:00:00Z")), ("Account_Balance", new Projected(7, "")))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
                ("Account_Revenue", new Projected(7, "1250.50000000000")), ("Account_Since", new Projected(7, "2019-04-01T00:00:00Z")), ("Account_Balance", new Projected(7, "")))
            .Row(3, ("Title", "O3"), ("OrderAccount", Relations.Lookup(8)), ("Account_Title", new Projected(8, "Fabrikam")),
                ("Account_Revenue", new Projected(8, "")), ("Account_Since", new Projected(8, "")), ("Account_Balance", new Projected(8, "")))
            .Row(4, ("Title", "O4"), ("OrderAccount", Relations.NoLookup()), ("Account_Title", null), ("Account_Revenue", null), ("Account_Since", null), ("Account_Balance", null));
        var since = new DateTime(2019, 4, 1, 0, 0, 0, DateTimeKind.Utc);
        accounts
            .Row(7, ("Title", "Contoso"), ("Notes", "Key account"), ("Revenue", 1250.5d), ("Since", since), ("Tier", "Gold"), ("AccountRegion", Relations.Lookup(2)))
            .Row(8, ("Title", "Fabrikam"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Bronze"), ("AccountRegion", Relations.NoLookup()))
            .Row(9, ("Title", "Not referenced"), ("Notes", "x"), ("Revenue", 1d), ("Since", since), ("Tier", "Silver"), ("AccountRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var result = await context.Orders.Include(o => o.Account).ToListAsync();

        Assert.Same(result[0].Account, result[1].Account);
        var contoso = result[0].Account!;
        Assert.Equal(7, contoso.Id);
        Assert.Equal("Contoso", contoso.Title);
        Assert.Equal("Key account", contoso.Notes);
        Assert.Equal(1250.5d, contoso.Revenue);
        Assert.Equal(since, contoso.Since);
        Assert.Equal(AccountTier.Gold, contoso.Tier);
        Assert.Equal(2, contoso.RegionId);
        var fabrikam = result[2].Account!;
        Assert.Equal("Fabrikam", fabrikam.Title);
        Assert.Null(fabrikam.Notes);
        Assert.Null(fabrikam.Revenue);
        Assert.Equal(AccountTier.Bronze, fabrikam.Tier);
        Assert.Null(fabrikam.RegionId);
        Assert.Null(result[3].Account);

        Assert.Equal(2, gateway.CamlRequests.Count());
        var followUp = gateway.CamlRequests.Last();
        Assert.Equal(accounts.Id, followUp.ListId);
        Assert.Equal([7, 8], KeysIn(followUp.ViewXml));
    }

    [Fact]
    public async Task Twelve_hundred_related_ids_are_fetched_in_three_chunks_of_at_most_500_and_the_logged_plan_reports_three_chunks()
    {
        var (gateway, orders, accounts) = Fake();
        for (var id = 1; id <= 1200; id++)
        {
            orders.Row(id, ("Title", $"O{id}"), ("OrderAccount", Relations.Lookup(id)), ("Account_Title", new Projected(id, $"A{id}")));
            accounts.Row(id, ("Notes", $"Notes {id}"), ("Revenue", null), ("Since", null), ("Tier", "Silver"), ("AccountRegion", Relations.NoLookup()));
        }

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        var result = await context.Orders.Include(o => o.Account).ToListAsync();

        Assert.All(result, order => Assert.Equal($"Notes {order.Id}", order.Account!.Notes));
        var chunks = gateway.CamlRequests.Where(r => r.ListId == accounts.Id).Select(r => KeysIn(r.ViewXml)).ToList();
        Assert.Equal(3, chunks.Count);
        Assert.All(chunks, chunk => Assert.InRange(chunk.Count, 1, 500));
        Assert.Equal(Enumerable.Range(1, 1200), chunks.SelectMany(c => c).Order());

        var logged = log.QueryPlan;
        Assert.Contains("Follow-up fetch of Account for Account from List Lists/Accounts", logged);
        Assert.Contains("by ID, in chunks of at most 500 keys: 3 chunks", logged);
    }

    [Fact]
    public async Task No_follow_up_step_is_planned_when_every_included_column_is_a_Projectable_Column()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Include(r => r.Customer);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var relation = Assert.Single(await query.ToListAsync());

        Assert.Equal(QueryPlanStepKind.Query, step.Kind);
        Assert.Null(step.KeyField);
        Assert.Null(step.Chunks);
        Assert.Equal("Aarhus", relation.Customer!.City);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task While_streaming_each_page_is_filled_before_it_is_yielded_and_a_related_item_is_fetched_once()
    {
        var (gateway, orders, accounts) = Fake();
        orders.PageSize = 2;
        foreach (var (id, account) in new[] { (1, 7), (2, 8), (3, 7), (4, 8), (5, 9) })
        {
            orders.Row(id, ("Title", $"O{id}"), ("OrderAccount", Relations.Lookup(account)), ("Account_Title", new Projected(account, $"A{account}")));
        }

        foreach (var id in new[] { 7, 8, 9 })
        {
            accounts.Row(id, ("Notes", $"Notes {id}"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        }

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        var result = new List<SalesOrder>();
        await foreach (var order in context.Orders.Include(o => o.Account).AsAsyncEnumerable())
        {
            Assert.Equal($"Notes {order.AccountId}", order.Account!.Notes);
            result.Add(order);
        }

        Assert.Same(result[0].Account, result[2].Account);
        Assert.Equal(
            [[7, 8], [9]],
            gateway.CamlRequests.Where(r => r.ListId == accounts.Id).Select(r => KeysIn(r.ViewXml)));
        Assert.Contains("in chunks of at most 500 keys: 2 chunks", log.QueryPlan);
    }

    [Fact]
    public async Task A_row_limit_fetches_follow_up_values_only_for_the_rows_returned()
    {
        var (gateway, orders, accounts) = Fake();
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "A7")))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.Lookup(8)), ("Account_Title", new Projected(8, "A8")));
        accounts.Row(7, ("Notes", "Notes 7"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var order = await context.Orders.Include(o => o.Account).FirstAsync();

        Assert.Equal("Notes 7", order.Account!.Notes);
        Assert.Equal([7], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task No_follow_up_request_is_sent_when_no_row_references_an_item()
    {
        var (gateway, orders, _) = Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.NoLookup()), ("Account_Title", null));
        await using var context = Context(gateway);

        var order = Assert.Single(await context.Orders.Include(o => o.Account).ToListAsync());

        Assert.Null(order.Account);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_referenced_item_the_follow_up_fetch_does_not_return_fails_naming_item_and_List()
    {
        var (gateway, orders, _) = Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "A7")));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Include(o => o.Account).ToListAsync());

        Assert.Contains("item 7", error.Message);
        Assert.Contains("Lists/Accounts", error.Message);
        Assert.Contains("SalesOrder.Account", error.Message);
    }

    [Fact]
    public async Task The_follow_up_step_carries_the_incremental_results_flag_and_its_threshold_failure_names_its_List()
    {
        var (gateway, orders, accounts) = Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "A7")));
        accounts.FailsOverThreshold = request => !request.AllowIncrementalResults;
        await using var context = Context(gateway);

        var plan = await context.Orders.Include(o => o.Account).ToQueryPlanAsync();
        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.Orders.WithoutIncrementalResults().Include(o => o.Account).ToListAsync());

        Assert.All(plan.Steps, step => Assert.True(step.AllowIncrementalResults));
        Assert.Equal("Lists/Accounts", error.List);
    }

    [Fact]
    public async Task Planning_fails_naming_the_property_when_an_included_Entitys_column_is_missing_from_its_List()
    {
        var (gateway, _, accounts) = Fake();
        accounts.Columns.RemoveAll(c => c.InternalName == "Revenue");
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Include(o => o.Account).ToQueryPlanAsync());

        Assert.Contains("Account.Revenue", error.Message);
        Assert.Contains("Lists/Accounts", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>The ids a follow-up request's <c>In</c> asks for.</summary>
    private static List<int> KeysIn(string caml) =>
        XElement.Parse(caml).Descendants("In").Single().Element("Values")!.Elements("Value")
            .Select(v =>
            {
                Assert.Equal("Counter", v.Attribute("Type")!.Value);
                return int.Parse(v.Value, CultureInfo.InvariantCulture);
            })
            .ToList();
}
