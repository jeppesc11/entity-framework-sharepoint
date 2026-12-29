using System.Linq.Expressions;
using System.Xml.Linq;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Engagements;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters SharePoint cannot run inside one query on the Referencing List: across a Logical Relationship, or on a related
/// column that is not a Projectable Column. Of a filter the fake heeds only the keys it asks for, so each test seeds only the items
/// the rest of it would match, and asserts the CAML sent.
/// </summary>
public sealed class ReverseWalkTests
{
    private const string EngagementViewFields =
        """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /><FieldRef Name="LedgerNumber" /></ViewFields>""";

    [Fact]
    public async Task A_filter_across_a_Logical_Relationship_walks_the_Referenced_List_first_and_queries_the_Referencing_List_by_key()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null))
            .Row(71, ("Title", "Contoso"), ("ClientNumber", "C-200"), ("Revenue", null));
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-200"), ("LedgerNumber", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Where(e => e.Client!.Title == "Contoso");

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
        var walk = plan.Steps[0];
        Assert.Equal("Lists/Clients", walk.List);
        Assert.Equal(new Uri(HubUrl), walk.Site);
        Assert.Equal("Client", walk.Navigation);
        const string walkCaml =
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="Title" /><Value Type="Text">Contoso</Value></Eq></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="ClientNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(walkCaml, walk.Caml);

        var keyed = plan.Steps[1];
        Assert.Equal("Lists/Engagements", keyed.List);
        Assert.Equal(new Uri(CustomerSiteUrl), keyed.Site);
        Assert.Equal("ClientNumber", keyed.KeyField);
        Assert.Equal(500, keyed.ChunkSize);
        Assert.Null(keyed.Chunks);
        Assert.Equal(
            $"""<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values><!--at most 500 ClientNumber values per chunk--></Values></In></Where></Query>{EngagementViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""",
            keyed.Caml);

        var text = plan.ToString();
        Assert.Contains($"1. Reverse Walk for Client: query List Lists/Clients (HubClient) on Site {new Uri(HubUrl)} (Hub) for the ClientNumber of each matching item", text);
        Assert.Contains($"2. Query List Lists/Engagements (Engagement) on Site {new Uri(CustomerSiteUrl)} (CustomerSite)", text);
        Assert.Contains("keeping items whose ClientNumber holds a key the Reverse Walk found, in chunks of at most 500 keys: number of chunks determined at run time", text);

        // Planning a Reverse Walk across a Logical Relationship needs no schema; running it sends the walk, then the keyed query.
        var requests = gateway.CamlRequests.ToList();
        Assert.Equal(2, requests.Count);
        Assert.Equal((new Uri(HubUrl), clients.Id, walkCaml), (requests[0].Site, requests[0].ListId, requests[0].ViewXml));
        Assert.Equal((new Uri(CustomerSiteUrl), engagements.Id), (requests[1].Site, requests[1].ListId));
        Assert.Equal(
            $"""<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values><Value Type="Text">C-100</Value><Value Type="Text">C-200</Value></Values></In></Where></Query>{EngagementViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""",
            requests[1].ViewXml);
        Assert.Equal(["E1", "E2"], result.Select(e => e.Title));

        // Filtering on a navigation does not load it.
        Assert.All(result, e => Assert.Null(e.Client));
    }

    [Theory]
    [InlineData("Notes", """<Eq><FieldRef Name="Notes" /><Value Type="Text">VIP</Value></Eq>""")]
    [InlineData("Revenue", """<Gt><FieldRef Name="Revenue" /><Value Type="Number">1000</Value></Gt>""")]
    [InlineData("RegionId", """<Eq><FieldRef Name="AccountRegion" LookupId="TRUE" /><Value Type="Lookup">2</Value></Eq>""")]
    public async Task A_filter_on_a_related_column_that_is_not_a_Projectable_Column_walks_the_Referenced_List_and_passes_lookup_ids(
        string property,
        string walkWhere)
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts
            .Row(3, ("Title", "Contoso"), ("Notes", "VIP"), ("Revenue", 2000d), ("AccountRegion", null))
            .Row(4, ("Title", "Fabrikam"), ("Notes", "VIP"), ("Revenue", 3000d), ("AccountRegion", null));
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(3)))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.Lookup(4)));
        await using var context = Accounts.Context(gateway);
        var query = property switch
        {
            "Notes" => context.Orders.Where(o => o.Account!.Notes == "VIP"),
            "Revenue" => context.Orders.Where(o => o.Account!.Revenue > 1000),
            _ => context.Orders.Where(o => o.Account!.RegionId == 2),
        };

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
        var walk = plan.Steps[0];
        Assert.Equal("Lists/Accounts", walk.List);
        Assert.Equal("Account", walk.Navigation);
        var walkCaml = $"""<View Scope="RecursiveAll"><Query><Where>{walkWhere}</Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(walkCaml, walk.Caml);
        Assert.Equal("OrderAccount", plan.Steps[1].KeyField);
        Assert.Empty(plan.Steps[1].ServerJoins);
        Assert.Contains($"1. Reverse Walk for Account: query List Lists/Accounts (Account) on Site {new Uri(Accounts.CustomerSiteUrl)} (CustomerSite) for the ID of each matching item", plan.ToString());

        var requests = gateway.CamlRequests.ToList();
        Assert.Equal(2, requests.Count);
        Assert.Equal((accounts.Id, walkCaml), (requests[0].ListId, requests[0].ViewXml));
        Assert.Equal(orders.Id, requests[1].ListId);
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><Value Type="Integer">3</Value><Value Type="Integer">4</Value></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            requests[1].ViewXml);
        Assert.Equal([3, 4], result.Select(o => o.AccountId));
    }

    [Fact]
    public async Task Twelve_hundred_matching_keys_are_passed_in_three_chunks_of_at_most_500_and_the_logged_plan_reports_three_chunks()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients.PageSize = 400;
        for (var id = 1; id <= 1200; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", null));
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        await context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync();

        // The walk follows every page of the Referenced List's matches before the Referencing List is queried.
        Assert.Equal(3, gateway.CamlRequests.Count(r => r.ListId == clients.Id));
        var chunks = gateway.CamlRequests.Where(r => r.ListId == engagements.Id).Select(r => KeysIn(r.ViewXml, "Text")).ToList();
        Assert.Equal([500, 500, 200], chunks.Select(c => c.Count));
        Assert.Equal(1200, chunks.SelectMany(c => c).Distinct().Count());

        var logged = log.QueryPlan;
        Assert.Contains("1. Reverse Walk for Client", logged);
        Assert.Contains("2. Query List Lists/Engagements", logged);
        Assert.Contains("keeping items whose ClientNumber holds a key the Reverse Walk found, in chunks of at most 500 keys: 3 chunks", logged);
    }

    [Fact]
    public async Task No_match_on_the_Referenced_List_returns_no_items_without_querying_the_Referencing_List()
    {
        var (gateway, engagements, _, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null));
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        var result = await context.Engagements.Include(e => e.Ledger).Where(e => e.Client!.Title == "Nobody").ToListAsync();

        Assert.Empty(result);
        Assert.Equal(new Uri(HubUrl), Assert.Single(gateway.CamlRequests).Site);
        Assert.Contains("in chunks of at most 500 keys: 0 chunks", log.QueryPlan);
    }

    [Fact]
    public async Task A_walk_of_a_List_that_lacks_the_referenced_key_fails_before_it_is_queried()
    {
        var (gateway, _, clients, _) = Fake();
        clients.Columns.RemoveAll(c => c.InternalName == "ClientNumber");
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(
            () => context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync());

        Assert.Contains("'HubClient.ClientNumber' maps to column 'ClientNumber'", error.Message);
        Assert.Contains($"List Lists/Clients on Site {new Uri(HubUrl)}", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>SharePoint would refuse it with an error that names no column.</summary>
    [Fact]
    public async Task A_walk_of_a_List_that_lacks_a_column_it_filters_on_fails_before_it_is_queried_and_one_that_does_not_need_the_column_runs()
    {
        var (gateway, _, clients, _) = Fake();
        clients.Columns.RemoveAll(c => c.InternalName == "Revenue");
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(
            () => context.Engagements.Where(e => e.Client!.Title == "Contoso" && e.Client.Revenue > 1000).ToListAsync());

        Assert.Contains($"'HubClient.Revenue' maps to column 'Revenue', but List Lists/Clients on Site {new Uri(HubUrl)}", error.Message);
        Assert.Empty(gateway.CamlRequests);

        await context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync();
        Assert.Equal(clients.Id, Assert.Single(gateway.CamlRequests).ListId);
    }

    [Fact]
    public async Task So_does_a_walk_that_filters_on_the_id_of_a_lookup_its_List_lacks()
    {
        var (gateway, _, accounts) = Accounts.Fake();
        accounts.Columns.RemoveAll(c => c.InternalName == "AccountRegion");
        await using var context = Accounts.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Where(o => o.Account!.RegionId == 2).ToListAsync());

        Assert.Contains($"'Account.Region' follows lookup column 'AccountRegion', but List Lists/Accounts on Site {new Uri(Accounts.CustomerSiteUrl)}", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Empty_and_case_variant_keys_found_by_the_walk_are_passed_once()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null))
            .Row(71, ("Title", "Contoso"), ("ClientNumber", "c-100"), ("Revenue", null))
            .Row(72, ("Title", "Contoso"), ("ClientNumber", null), ("Revenue", null))
            .Row(73, ("Title", "Contoso"), ("ClientNumber", ""), ("Revenue", null))
            .Row(74, ("Title", "Contoso"), ("ClientNumber", "  "), ("Revenue", null));
        await using var context = Context(gateway);

        await context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync();

        Assert.Equal(["C-100"], KeysIn(gateway.CamlRequests.Last().ViewXml, "Text"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Each_way_a_key_is_written_that_the_walk_finds_is_passed_whether_SharePoint_tells_them_apart_or_not(bool tellsThemApart)
    {
        var (gateway, engagements, clients, _) = Fake();
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "Kærby"), ("Revenue", null))
            .Row(71, ("Title", "Contoso"), ("ClientNumber", "Kaerby"), ("Revenue", null));
        engagements.AreOneText = tellsThemApart ? StringComparer.OrdinalIgnoreCase.Equals : engagements.AreOneText;
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Kærby"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Kaerby"), ("LedgerNumber", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync();

        Assert.Equal(["E1", "E2"], result.Select(e => e.Title));
    }

    /// <summary>It is a filter on the key, and SharePoint has no way to ask for the one alone. <c>Include</c> tells the two apart, so the client of the second is not given.</summary>
    [Fact]
    public async Task A_filter_on_a_navigation_by_key_finds_an_item_too_whose_key_SharePoint_does_not_tell_from_the_one_meant()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "Mureș"), ("Revenue", null));
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Mureș"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Mureț"), ("LedgerNumber", null))
            .Row(3, ("Title", "E3"), ("ClientNumber", "Cluj"), ("LedgerNumber", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Where(e => e.Client!.Title == "Contoso").Include(e => e.Client).ToListAsync();

        Assert.Equal([("E1", 70), ("E2", null)], result.Select(e => (e.Title, e.Client?.Id)));
    }

    [Fact]
    public async Task An_item_that_two_chunks_ask_for_by_one_key_is_returned_once()
    {
        var (gateway, engagements, clients, _) = Fake();
        for (var id = 1; id <= 500; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        clients.Row(501, ("Title", "Contoso"), ("ClientNumber", "C-1 "), ("Revenue", null));
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Where(e => e.Client!.Title == "Contoso").ToListAsync();

        Assert.Equal("E1", Assert.Single(result).Title);
    }

    [Fact]
    public async Task The_keyed_query_keeps_the_rest_of_the_filter_its_Server_Joins_ordering_and_row_limit_and_follow_ups_come_after_it()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts.Row(3, ("Title", "Contoso"), ("Notes", "VIP"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", null));
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(3)), ("Account_Title", new Projected(3, "Contoso")),
            ("Account_Revenue", new Projected(3, "")), ("Account_Since", new Projected(3, "")), ("Account_Balance", new Projected(3, "")));
        await using var context = Accounts.Context(gateway);
        var query = context.Orders
            .Include(o => o.Account)
            .Where(o => o.Account!.Notes == "VIP" && o.Title != "O9" && o.Account.Title == "Contoso")
            .OrderBy(o => o.Title)
            .Take(5);

        var plan = await query.ToQueryPlanAsync();
        var order = Assert.Single(await query.ToListAsync());

        Assert.Equal(
            [QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><Eq><FieldRef Name="Notes" /><Value Type="Text">VIP</Value></Eq></Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        const string view =
            """<View Scope="Recursive"><Query><Where><And><And>""" +
            """<Or><Neq><FieldRef Name="Title" /><Value Type="Text">O9</Value></Neq><IsNull><FieldRef Name="Title" /></IsNull></Or>""" +
            """<Eq><FieldRef Name="Account_Title" /><Value Type="Lookup">Contoso</Value></Eq>""" +
            """</And><In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values>{0}</Values></In></And></Where>""" +
            """<OrderBy><FieldRef Name="Title" /></OrderBy></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Account_owshiddenversion" /><FieldRef Name="Account_Title" /><FieldRef Name="Account_Revenue" /><FieldRef Name="Account_Since" /><FieldRef Name="Account_Balance" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Account_owshiddenversion" Type="Lookup" List="Account" ShowField="owshiddenversion" /><Field Name="Account_Title" Type="Lookup" List="Account" ShowField="Title" /><Field Name="Account_Revenue" Type="Lookup" List="Account" ShowField="Revenue" />""" +
            """<Field Name="Account_Since" Type="Lookup" List="Account" ShowField="Since" /><Field Name="Account_Balance" Type="Lookup" List="Account" ShowField="Balance" /></ProjectedFields><RowLimit Paged="TRUE">5</RowLimit></View>""";
        Assert.Equal(string.Format(view, "<!--at most 1500 OrderAccount values per chunk, in an In for each 500-->"), plan.Steps[1].Caml);
        Assert.Equal(["Account"], plan.Steps[1].ServerJoins);
        Assert.Equal("Account", plan.Steps[2].Navigation);

        var requests = gateway.CamlRequests.ToList();
        Assert.Equal([accounts.Id, orders.Id, accounts.Id], requests.Select(r => r.ListId));
        Assert.Equal(string.Format(view, """<Value Type="Integer">3</Value>"""), requests[1].ViewXml);
        Assert.Equal("Contoso", order.Account!.Title);
        Assert.Equal("VIP", order.Account.Notes);
        Assert.Equal(AccountTier.Gold, order.Account.Tier);
    }

    [Fact]
    public async Task A_row_limit_spans_the_chunks_and_no_chunk_is_sent_once_it_is_met()
    {
        var (gateway, engagements, clients, _) = Fake();
        for (var id = 1; id <= 1200; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        // Two are of clients in the first chunk, and one of a client in each of the others.
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-2"), ("LedgerNumber", null))
            .Row(3, ("Title", "E3"), ("ClientNumber", "C-600"), ("LedgerNumber", null))
            .Row(4, ("Title", "E4"), ("ClientNumber", "C-1200"), ("LedgerNumber", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Where(e => e.Client!.Title == "Contoso").Take(3).ToListAsync();

        Assert.Equal(["E1", "E2", "E3"], result.Select(e => e.Title));
        Assert.Equal(2, gateway.CamlRequests.Count(r => r.ListId == engagements.Id));
    }

    [Fact]
    public async Task An_ordered_query_whose_walk_finds_more_keys_than_one_request_carries_fails_before_querying_the_Referencing_List()
    {
        var (gateway, engagements, clients, _) = Fake();
        for (var id = 1; id <= 1500; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        await using var context = Context(gateway);
        var query = context.Engagements.Where(e => e.Client!.Title == "Contoso").OrderBy(e => e.Title);

        await query.ToListAsync();
        AssertOneOrderedRequest(gateway, engagements, "Title", 500, 500, 500);

        clients.Row(1501, ("Title", "Contoso"), ("ClientNumber", "C-1501"), ("Revenue", null));
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Contains("ordered", error.Message);
        Assert.Contains("found at least 1501 keys in List Lists/Clients", error.Message);
        Assert.Contains("more than the 1500 one request carries", error.Message);
        Assert.Contains("Engagement.Client", error.Message);
        Assert.Contains("Narrow the filter so it matches fewer related items, or remove OrderBy and order the items in memory", error.Message);
        Assert.Single(gateway.CamlRequests, r => r.ListId == engagements.Id);
    }

    [Fact]
    public async Task An_ordered_query_that_names_the_keys_itself_is_one_request_too()
    {
        var (gateway, engagements, clients, _) = Fake();
        for (var id = 1; id <= 501; id++)
        {
            clients.Row(id, ("Title", "Contoso"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-501"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-1"), ("LedgerNumber", null));
        await using var context = Context(gateway);

        var keys = await context.Clients.Where(c => c.Title == "Contoso" && c.ClientNumber != null).Select(c => c.ClientNumber).ToListAsync();
        var found = await context.Engagements.Where(i => keys.Contains(i.ClientNumber)).OrderBy(i => i.Title).Take(10).ToListAsync();

        Assert.Equal(["E1", "E2"], found.Select(e => e.Title));
        AssertOneOrderedRequest(gateway, engagements, "Title", 500, 1);
    }

    [Fact]
    public async Task Over_a_lookup_an_ordered_query_is_one_request_with_the_items_that_lead_to_none()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        for (var id = 1; id <= 501; id++)
        {
            accounts.Row(id, ("Title", $"A{id}"), ("Notes", null));
        }

        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(501)));
        await using var context = Accounts.Context(gateway);

        var found = await context.Orders.Where(o => o.Account!.Notes != "VIP").OrderBy(o => o.Title).Take(10).ToListAsync();

        Assert.Equal(["O1"], found.Select(o => o.Title));
        AssertOneOrderedRequest(gateway, orders, "Title", 500, 1);
        Assert.Contains("""<IsNull><FieldRef Name="Account_owshiddenversion" /></IsNull>""", gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task The_Query_Plan_says_of_an_ordered_query_only_that_it_is_refused_past_1500_related_items()
    {
        const string limit = "the query is ordered, so it is refused if there are more than 1500 keys, since SharePoint orders the items of each request on its own";
        var (gateway, _, _, _) = Fake();
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));
        var query = context.Engagements.Where(e => e.Client!.Title == "Contoso");

        var ordered = (await query.OrderBy(e => e.Title).ToQueryPlanAsync()).ToString();
        var plain = (await query.ToQueryPlanAsync()).ToString();
        await query.OrderBy(e => e.Title).ToListAsync();

        Assert.Contains($"keeping items whose ClientNumber holds a key the Reverse Walk found, in chunks of at most 1500 keys: number of chunks determined at run time; {limit}", ordered);
        Assert.Contains("<!--at most 1500 ClientNumber values per chunk, in an In for each 500-->", ordered);
        Assert.DoesNotContain(limit, plain);
        Assert.Contains(limit, log.QueryPlan);
    }

    [Fact]
    public async Task Over_a_Lookup_Relationship_a_filter_that_matches_a_missing_related_item_also_keeps_items_that_lead_to_none_in_the_first_chunk_only()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        for (var id = 1; id <= 600; id++)
        {
            accounts.Row(id, ("Title", $"A{id}"), ("Notes", null));
        }

        await using var context = Accounts.Context(gateway);
        var query = context.Orders.Where(o => o.Account!.Notes != "VIP");

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();

        // Like the Server Join's LEFT join, an order with no account has no Notes, so 'Notes != "VIP"' holds for it.
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><Or><Neq><FieldRef Name="Notes" /><Value Type="Text">VIP</Value></Neq><IsNull><FieldRef Name="Notes" /></IsNull></Or></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        const string unreferenced = """<IsNull><FieldRef Name="Account_owshiddenversion" /></IsNull>""";
        Assert.Contains(
            $"""<Where><Or><In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><!--at most 500 OrderAccount values per chunk--></Values></In>{unreferenced}</Or></Where>""",
            plan.Steps[1].Caml);
        var chunks = gateway.CamlRequests.Where(r => r.ListId == orders.Id).Select(r => r.ViewXml).ToList();
        Assert.Equal(2, chunks.Count);
        Assert.Contains(unreferenced, chunks[0]);
        Assert.DoesNotContain(unreferenced, chunks[1]);

        // With no keys at all, the items that lead to none are still asked for, in one request.
        accounts.Rows.Clear();
        await query.ToListAsync();
        Assert.Equal(
            $"""<View Scope="Recursive"><Query><Where>{unreferenced}</Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Account_owshiddenversion" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Account_owshiddenversion" Type="Lookup" List="Account" ShowField="owshiddenversion" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            gateway.CamlRequests.Last().ViewXml);
        Assert.Equal(3, gateway.CamlRequests.Count(r => r.ListId == orders.Id));
    }

    [Fact]
    public async Task Across_a_Logical_Relationship_a_filter_that_matches_a_missing_related_item_throws_before_any_request()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var notContoso = await Assert.ThrowsAsync<NotSupportedException>(() => context.Engagements.Where(e => e.Client!.Title != "Contoso").ToQueryPlanAsync());
        var noTitle = await Assert.ThrowsAsync<NotSupportedException>(() => context.Engagements.Where(e => e.Client!.Title == null).ToListAsync());

        Assert.Contains("Logical Relationship 'Engagement.Client'", notContoso.Message);
        Assert.Contains("reference no HubClient", notContoso.Message);
        Assert.Contains("Logical Relationship 'Engagement.Client'", noTitle.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_walk_across_Sites_that_finds_nothing_asks_nothing_of_the_Site_of_the_query()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        Assert.Empty(await context.Engagements.Where(e => e.Client!.Title == "Nobody").ToListAsync());

        Assert.Equal([new Uri(HubUrl)], gateway.Connections.Select(connection => connection.Site));
    }

    [Fact]
    public async Task Conditions_across_one_Relationship_are_walked_together_in_one_request()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Engagements
            .Where(e => e.Client!.Title == "Contoso" && e.Title == "E1")
            .Where(e => e.Client!.Revenue > 5 || e.Client!.Revenue < 1)
            .ToQueryPlanAsync();

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><And>""" +
            """<Eq><FieldRef Name="Title" /><Value Type="Text">Contoso</Value></Eq>""" +
            """<Or><Gt><FieldRef Name="Revenue" /><Value Type="Number">5</Value></Gt><Lt><FieldRef Name="Revenue" /><Value Type="Number">1</Value></Lt></Or>""" +
            """</And></Where></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="ClientNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        Assert.Contains(
            """<Where><And><Eq><FieldRef Name="Title" /><Value Type="Text">E1</Value></Eq><In><FieldRef Name="ClientNumber" />""",
            plan.Steps[1].Caml);
    }

    [Fact]
    public async Task A_walked_condition_combined_with_other_columns_by_Or_throws_naming_it()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Engagements.Where(e => e.Client!.Title == "Contoso" || e.Title == "E1").ToQueryPlanAsync());

        Assert.Contains("column 'Title' of List Lists/Clients across 'Engagement.Client'", error.Message);
        Assert.Contains("&&", error.Message);
        Assert.Empty(gateway.Requests);
    }

    /// <summary>
    /// The walk asks for the id as the item's own. It does not find an item that is gone, so an id that is enough by itself is a key whatever the walk finds,
    /// and one that is not is asked of the items whose lookup leads to none.
    /// </summary>
    [Fact]
    public async Task A_walked_condition_may_be_joined_by_Or_to_one_on_the_id_that_the_lookup_holds()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts.Row(3, ("Title", "Contoso"), ("Revenue", 2000d));
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(3)));
        await using var context = Accounts.Context(gateway);
        long[] ids = [3, 9];

        await context.Orders.Where(o => o.Account!.Revenue > 1000 || ids.Contains(o.AccountId!.Value)).ToListAsync();
        await context.Orders.Where(o => (o.Account!.Revenue == null && o.Account.Id == 9) || o.Account!.Tier == AccountTier.Gold).ToListAsync();

        var sent = gateway.CamlRequests.Select(request => XElement.Parse(request.ViewXml).Element("Query")!.Element("Where")!.Elements().Single().ToString(SaveOptions.DisableFormatting)).ToList();
        Assert.Equal(
            [
                """<Or><Gt><FieldRef Name="Revenue" /><Value Type="Number">1000</Value></Gt><In><FieldRef Name="ID" /><Values><Value Type="Counter">3</Value><Value Type="Counter">9</Value></Values></In></Or>""",
                """<In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><Value Type="Integer">3</Value><Value Type="Integer">9</Value></Values></In>""",
                """<Or><And><IsNull><FieldRef Name="Revenue" /></IsNull><Eq><FieldRef Name="ID" /><Value Type="Counter">9</Value></Eq></And><Eq><FieldRef Name="Tier" /><Value Type="Choice">Gold</Value></Eq></Or>""",
                """<Or><In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><Value Type="Integer">3</Value></Values></In>""" +
                """<And><IsNull><FieldRef Name="Account_owshiddenversion" /></IsNull><Eq><FieldRef Name="OrderAccount" LookupId="TRUE" /><Value Type="Lookup">9</Value></Eq></And></Or>""",
            ],
            sent);
    }

    /// <summary>SharePoint tells whether a lookup is empty only of a view that reads it by its id.</summary>
    [Fact]
    public async Task A_walked_condition_joined_by_Or_to_whether_the_lookup_is_empty_throws()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        await AssertRefusedAsync(o => o.Account!.Revenue > 1000 || o.AccountId == null, "== null");
        await AssertRefusedAsync(o => o.AccountId == null || o.Account!.Tier == AccountTier.Gold, "== null");
        await AssertRefusedAsync(o => o.AccountId != null || o.Account!.Tier == AccountTier.Gold, "!= null");
        Assert.Empty(gateway.CamlRequests);

        await context.Orders.Where(o => o.Account == null || o.Account.Tier == AccountTier.Gold).ToQueryPlanAsync();
        await context.Orders.Where(o => o.Account != null || o.Account!.Tier == AccountTier.Gold).ToQueryPlanAsync();

        async Task AssertRefusedAsync(Expression<Func<SalesOrder, bool>> filter, string asked)
        {
            var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(filter).ToQueryPlanAsync());

            Assert.Contains($"write i.Account {asked} in place of i.AccountId {asked}", error.Message);
            Assert.DoesNotContain("must stand alone", error.Message);
        }
    }

    [Fact]
    public async Task An_empty_collection_of_values_leaves_a_walked_filter_as_it_is()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);
        double?[] none = [];

        var either = await context.Orders.Where(o => none.Contains(o.Account!.Revenue) || o.Account!.Revenue > 5).ToQueryPlanAsync();
        var both = await context.Orders.Where(o => o.Account!.Revenue > 5 && none.Contains(o.Account!.Revenue)).ToQueryPlanAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], either.Steps.Select(s => s.Kind));
        Assert.Contains("""<Where><Gt><FieldRef Name="Revenue" /><Value Type="Number">5</Value></Gt></Where>""", either.Steps[0].Caml);
        Assert.Contains("""<Where><IsNull><FieldRef Name="ID" /></IsNull></Where>""", Assert.Single(both.Steps).Caml);
    }

    [Fact]
    public async Task Filters_needing_Reverse_Walks_across_two_Relationships_throw_naming_both()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Engagements.Where(e => e.Client!.Title == "Contoso" && e.Ledger!.Title == "Sales").ToQueryPlanAsync());

        Assert.Contains("'Engagement.Client'", error.Message);
        Assert.Contains("'Engagement.Ledger'", error.Message);
        Assert.Contains("the library finds the related items first, but it does so across one relationship in a query", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_filter_on_the_id_of_an_item_across_a_Logical_Relationship_walks_by_ID()
    {
        var (gateway, _, clients, _) = Fake();
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        await using var context = Context(gateway);

        await context.Engagements.Where(e => e.Client!.Id == 70).ToListAsync();

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="ID" /><Value Type="Counter">70</Value></Eq></Where></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="ClientNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            gateway.CamlRequests.First().ViewXml);
        Assert.Equal(["C-100"], KeysIn(gateway.CamlRequests.Last().ViewXml, "Text"));
    }

    [Fact]
    public async Task Both_steps_carry_the_incremental_results_flag_and_a_threshold_failure_of_the_walk_names_the_Referenced_List()
    {
        var (gateway, _, clients, _) = Fake();
        clients.FailsOverThreshold = request => !request.AllowIncrementalResults;
        await using var context = Context(gateway);
        var query = context.Engagements.Where(e => e.Client!.Title == "Contoso");

        var plan = await query.ToQueryPlanAsync();
        var error = await Assert.ThrowsAsync<ListViewThresholdException>(() => query.WithoutIncrementalResults().ToListAsync());

        Assert.All(plan.Steps, step => Assert.True(step.AllowIncrementalResults));
        Assert.Equal("Lists/Clients", error.List);
        await query.ToListAsync();
    }

    [Fact]
    public async Task Number_keys_the_walk_finds_are_passed_as_values_of_the_key_property()
    {
        var (gateway, _, _, ledger) = Fake();
        ledger
            .Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d))
            .Row(6, ("Title", "Sales"), ("LedgerNumber", 1234567890d));
        await using var context = Context(gateway);

        await context.Engagements.Where(e => e.Ledger!.Title == "Sales").ToListAsync();

        Assert.Equal(["4100", "1234567890"], KeysIn(gateway.CamlRequests.Last().ViewXml, "Number"));
    }

    [Fact]
    public async Task The_keyed_query_still_reads_the_multi_value_lookup_an_included_collection_needs()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Categories")
            .Column("Title", FieldType.Text).Column("Notes", FieldType.Note).Column("Rank", FieldType.Number);
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Suppliers").Column("Title", FieldType.Note);
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Products")
            .Column("Title", FieldType.Text)
            .Column("ProductCategories", FieldType.Lookup, allowsMultipleValues: true)
            .Column("ProductSupplier", FieldType.Lookup);
        await using var context = Catalog.Context(gateway);

        var plan = await context.Products.Include(p => p.Categories).Where(p => p.Supplier!.Title == "Acme").ToQueryPlanAsync();

        Assert.Equal(
            [QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.EndsWith(
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ProductCategories" /><FieldRef Name="ProductSupplier" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[1].Caml);
    }

    [Fact]
    public async Task A_Select_after_a_walked_filter_narrows_the_keyed_query_and_projects_its_items()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", 4100d));
        await using var context = Context(gateway);
        var query = context.Engagements.Where(e => e.Client!.Title == "Contoso").Select(e => new { e.Title, e.LedgerNumber });

        var plan = await query.ToQueryPlanAsync();
        var result = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
        const string keyed =
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values>{0}</Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="LedgerNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(string.Format(keyed, "<!--at most 500 ClientNumber values per chunk-->"), plan.Steps[1].Caml);
        Assert.Equal(string.Format(keyed, """<Value Type="Text">C-100</Value>"""), gateway.CamlRequests.Last().ViewXml);
        Assert.Equal(("E1", (int?)4100), (result.Title, result.LedgerNumber));
    }

    /// <summary>Checks that a List was asked once, in order, with an <c>In</c> of so many values each.</summary>
    private static void AssertOneOrderedRequest(FakeSharePointGateway gateway, FakeSharePointGateway.FakeList list, string orderedBy, params int[] values)
    {
        var view = XElement.Parse(Assert.Single(gateway.CamlRequests, r => r.ListId == list.Id).ViewXml);
        Assert.Equal(values, view.Descendants("In").Select(one => one.Descendants("Value").Count()));
        Assert.Equal(orderedBy, view.Descendants("OrderBy").Single().Element("FieldRef")!.Attribute("Name")!.Value);
    }

    /// <summary>The keys a keyed request's <c>In</c> asks for, with the CAML type they are sent as.</summary>
    private static List<string> KeysIn(string caml, string type) =>
        XElement.Parse(caml).Descendants("In").Single().Element("Values")!.Elements("Value")
            .Select(v =>
            {
                Assert.Equal(type, v.Attribute("Type")!.Value);
                return v.Value;
            })
            .ToList();
}
