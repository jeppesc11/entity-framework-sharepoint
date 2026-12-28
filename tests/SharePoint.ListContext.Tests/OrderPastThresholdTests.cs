using System.Net;
using System.Text.Json.Nodes;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Past 5,000 items SharePoint orders by the id or by one indexed column that is no lookup or person, and by anything else only beside a condition on an indexed column. A developer is told of
/// a query that it will refuse while the List is still small: by its Query Plan at once, and by a warning in the log once the List is half-way there.
/// </summary>
public sealed class OrderPastThresholdTests
{
    private const string Denmark = "https://contoso.sharepoint.com/sites/denmark";
    private const string Sweden = "https://contoso.sharepoint.com/sites/sweden";

    [Fact]
    public async Task The_Query_Plan_says_that_an_order_by_a_column_without_an_index_will_be_refused_and_what_helps()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Orders.Where(o => o.Stage == "Planned").OrderBy(o => o.DueDate).ToQueryPlanAsync();

        Assert.Contains(
            "Order: SharePoint refuses it once the List has more than 5,000 items, since column 'Due_x0020_Date' (DueDate) has no index. " +
            "Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items.",
            plan.ToString());
    }

    [Fact]
    public async Task Nothing_is_said_of_an_order_that_SharePoint_carries_out_on_a_List_of_any_size()
    {
        await AssertSaysAsync(
            null,
            orders => orders,
            orders => orders.OrderBy(o => o.Id),
            orders => orders.OrderByDescending(o => o.Modified),
            orders => orders.Where(o => o.Stage == "Planned").OrderBy(o => o.Modified),
            orders => orders.OrderBy(o => o.DueDate).Take(0));
    }

    [Fact]
    public async Task Nothing_is_said_of_any_order_beside_a_condition_on_an_indexed_column_that_every_item_meets()
    {
        List<int> ids = [1, 2];
        await AssertSaysAsync(
            null,
            orders => orders.Where(o => o.CustomerId == 1).OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.Stage == "Planned" && o.CustomerId == 1).OrderBy(o => o.DueDate).ThenBy(o => o.Id),
            orders => orders.Where(o => o.CustomerId == 1).OrderBy(o => o.Region),
            orders => orders.Where(o => o.CustomerId == 1 || o.CustomerId == 2).OrderBy(o => o.DueDate),
            orders => orders.Where(o => ids.Contains(o.Id)).OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.ProductIds!.Contains(1)).OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.Customer!.Notes == "VIP").OrderBy(o => o.DueDate));
    }

    [Fact]
    public async Task An_index_does_not_help_where_items_that_do_not_meet_its_condition_are_found_too()
    {
        List<int> none = [];
        await AssertSaysAsync(
            "column 'Due_x0020_Date' (DueDate) has no index.",
            orders => orders.Where(o => o.CustomerId == 1 || o.Stage == "Planned").OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.CustomerId == 1 || o.Modified > DateTime.UnixEpoch).OrderBy(o => o.DueDate),
            orders => orders.Where(o => !none.Contains(o.Id)).OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.ProductIds!.Contains(1) || o.Stage == "Planned").OrderBy(o => o.DueDate),
            orders => orders.Where(o => !o.ProductIds!.Contains(1)).OrderBy(o => o.DueDate));
    }

    [Fact]
    public async Task An_index_of_a_related_List_does_not_help_nor_one_that_finds_only_some_of_the_items()
    {
        await AssertSaysAsync(
            "column 'Due_x0020_Date' (DueDate) has no index.",
            orders => orders.Where(o => o.Customer!.Title == "Contoso").OrderBy(o => o.DueDate),
            orders => orders.Where(o => o.Customer!.Notes != "VIP").OrderBy(o => o.DueDate)); // Those without a customer too, which no index finds.
    }

    [Fact]
    public async Task It_is_said_of_an_order_by_two_columns_also_if_both_have_an_index()
    {
        await AssertSaysAsync(
            "it is by 2 columns. Order by one column alone, which has an index, or start the filter with a condition on an indexed column",
            orders => orders.OrderBy(o => o.Modified).ThenBy(o => o.Id),
            orders => orders.OrderBy(o => o.Modified).ThenByDescending(o => o.Created));
    }

    [Fact]
    public async Task It_is_said_of_an_order_by_a_lookup_or_a_person_with_an_index_or_without()
    {
        await AssertSaysAsync(
            "holds a lookup, a person or a term, whether it has an index or not. Order by the id or by an indexed column of another kind, or start the filter with",
            orders => orders.OrderBy(o => o.Region),
            orders => orders.OrderBy(o => o.Seller));
    }

    [Fact]
    public async Task No_index_is_advised_for_a_column_that_cannot_have_one()
    {
        await AssertSaysAsync(
            "column 'Doubled' (Doubled) has no index, which a column of type Calculated cannot have. Order by the id or by an indexed column, or start the filter with",
            orders => orders.OrderBy(o => o.Doubled));
    }

    [Fact]
    public async Task Without_a_connection_an_ordered_query_has_a_plan_that_does_not_say()
    {
        await using var context = new SalesContext(new ListContextOptions().BindSiteRole("Sales", new Uri(Denmark)));

        Assert.DoesNotContain("Order: ", (await context.Orders.OrderBy(o => o.DueDate).ToQueryPlanAsync()).ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public async Task The_log_warns_once_of_an_order_that_a_List_of_more_than_2500_items_will_not_take_much_longer()
    {
        var (gateway, orders) = Fake();
        orders.ItemCount = 2_501;
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));

        for (var run = 0; run < 2; run++)
        {
            await using var context = Context(gateway.ForAnotherListContext(), loggerFactory);
            await context.Orders.Where(o => o.Stage == "Planned").OrderBy(o => o.DueDate).ToListAsync();
        }

        var warning = Assert.Single(log.Entries, entry => entry.Level == LogLevel.Warning);
        Assert.Equal("SharePoint.Lists.Query", warning.Category);
        Assert.Equal(
            $"A query on List Lists/Orders on Site {Denmark} is ordered by DueDate. SharePoint refuses that once the List has more than 5,000 items, since " +
            "column 'Due_x0020_Date' (DueDate) has no index. The List has 2501. Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items. " +
            "See https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/querying.md#large-lists",
            warning.Message);
        Assert.Equal(2, log.Entries.Count(entry => entry.Level == LogLevel.Information));
    }

    /// <summary>An application may go through thousands of Sites. What it was warned of first may then come once more, which does no harm.</summary>
    [Fact]
    public async Task The_log_remembers_the_last_1000_orders_that_it_has_warned_of()
    {
        var gateway = new FakeSharePointGateway();
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        var sites = Enumerable.Range(0, 1_001).Select(number => $"https://contoso.sharepoint.com/sites/{number}").ToList();
        foreach (var site in sites)
        {
            AddLists(gateway, site, isDueDateIndexed: false).ItemCount = 2_501;
            await AskAsync(site);
        }

        Assert.Equal(1_001, Warnings());
        await AskAsync(sites[1]);
        Assert.Equal(1_001, Warnings());
        await AskAsync(sites[0]);
        Assert.Equal(1_002, Warnings());

        async Task AskAsync(string site)
        {
            await using var context = Context(gateway.ForAnotherListContext(), loggerFactory, site);
            await context.Orders.OrderBy(o => o.DueDate).ToListAsync();
        }

        int Warnings() => log.Entries.Count(entry => entry.Level == LogLevel.Warning);
    }

    [Fact]
    public async Task A_List_of_2500_items_gives_no_warning()
    {
        var (gateway, orders) = Fake();
        orders.ItemCount = 2_500;

        Assert.Empty(await WarningsOfAsync(gateway, Denmark, orders => orders.OrderBy(o => o.DueDate)));
    }

    /// <summary>The guide to querying says so to those who turn incremental results off: SharePoint refuses such a filter on a List of this size, and only that tells them.</summary>
    [Fact]
    public async Task Nothing_is_said_of_a_filter_without_an_index_also_where_incremental_results_are_not_allowed()
    {
        var (gateway, orders) = Fake();
        orders.ItemCount = 5_001;
        await using var context = Context(gateway);

        Assert.DoesNotContain("index", (await context.Orders.Where(o => o.Stage == "Planned").WithoutIncrementalResults().ToQueryPlanAsync()).ToString());
        Assert.Empty(await WarningsOfAsync(gateway, Denmark, orders => orders.Where(o => o.Stage == "Planned").WithoutIncrementalResults()));
    }

    [Fact]
    public async Task Another_order_of_the_same_List_has_a_warning_of_its_own_and_one_that_SharePoint_carries_out_has_none()
    {
        var (gateway, orders) = Fake();
        orders.ItemCount = 6_000;

        var warnings = await WarningsOfAsync(
            gateway,
            Denmark,
            orders => orders.OrderBy(o => o.DueDate),
            orders => orders.OrderByDescending(o => o.DueDate).Take(5), // The same column, and the same index helps.
            orders => orders.OrderBy(o => o.Modified),
            orders => orders.OrderBy(o => o.Modified).ThenBy(o => o.Id));

        Assert.Collection(
            warnings,
            warning => Assert.Contains("is ordered by DueDate.", warning),
            warning => Assert.Contains("is ordered by Modified, Id.", warning));
    }

    [Fact]
    public async Task Of_two_Sites_where_one_has_the_index_only_the_other_is_warned_of()
    {
        var gateway = new FakeSharePointGateway();
        AddLists(gateway, Denmark, isDueDateIndexed: true).ItemCount = 3_000;
        AddLists(gateway, Sweden, isDueDateIndexed: false).ItemCount = 3_000;

        Assert.Empty(await WarningsOfAsync(gateway, Denmark, orders => orders.OrderBy(o => o.DueDate)));
        Assert.Contains($"on Site {Sweden} is ordered by DueDate.", Assert.Single(await WarningsOfAsync(gateway, Sweden, orders => orders.OrderBy(o => o.DueDate))));
    }

    [Fact]
    public async Task One_who_only_asks_for_the_Query_Plan_or_logs_no_warnings_does_not_use_up_the_warning_of_another()
    {
        var (gateway, orders) = Fake();
        orders.ItemCount = 3_000;
        await using (var silent = Context(gateway.ForAnotherListContext()))
        {
            await silent.Orders.OrderBy(o => o.DueDate).ToListAsync();
            await silent.Orders.OrderBy(o => o.DueDate).ToQueryPlanAsync();
        }

        Assert.Single(await WarningsOfAsync(gateway, Denmark, orders => orders.OrderBy(o => o.DueDate)));
    }

    /// <summary>With PnP.Core over a stubbed connection: both come with the request that finds the List.</summary>
    [Theory]
    [InlineData(2_501, false, 1)]
    [InlineData(2_501, true, 0)]
    [InlineData(2_500, false, 0)]
    public async Task Whether_a_column_has_an_index_and_how_many_items_the_List_has_come_along_with_the_List(int items, bool isIndexed, int warnings)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var notes = JsonNode.Parse(HttpSharePoint.ListOf(
            ReusedConnectionTests.NotesId, new("Title", FieldType.Text), new("Amount", FieldType.Number) { Indexed = isIndexed }))!;
        notes["ItemCount"] = items;
        sharePoint.Answer = request => (
            HttpStatusCode.OK, request.Url.Contains("NoteComments", StringComparison.Ordinal) ? ReusedConnectionTests.Comments : notes.ToJsonString());
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = sharePoint.CreateListContext(options => options.UseLoggerFactory(loggerFactory));

        await context.Notes.OrderBy(n => n.Amount).ToListAsync();

        Assert.Equal(warnings, log.Entries.Count(entry => entry.Level == LogLevel.Warning));
        Assert.Equal(["_api/Web", "_api/Site", "_api/$batch", "_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);
        Assert.All(sharePoint.Batched, request =>
        {
            Assert.Contains("ItemCount", request.Url);
            Assert.Contains("Indexed", request.Url);
        });
    }

    /// <summary>What the log warns of while a List Context runs some queries.</summary>
    private static async Task<IReadOnlyList<string>> WarningsOfAsync(
        FakeSharePointGateway gateway, string site, params Func<IListQueryable<Order>, IListQueryable<Order>>[] queries)
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = Context(gateway.ForAnotherListContext(), loggerFactory, site);
        foreach (var query in queries)
        {
            await query(context.Orders).ToListAsync();
        }

        return log.Entries.Where(entry => entry.Level == LogLevel.Warning).Select(entry => entry.Message).ToList();
    }

    /// <summary>Asserts what the plan of each query says of its order; <c>null</c> for nothing.</summary>
    private static async Task AssertSaysAsync(string? why, params Func<IListQueryable<Order>, IListQueryable<Order>>[] queries)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        foreach (var query in queries)
        {
            var plan = (await query(context.Orders).ToQueryPlanAsync()).ToString();
            if (why is null)
            {
                Assert.DoesNotContain("Order: ", plan, StringComparison.Ordinal);
            }
            else
            {
                Assert.Contains("Order: SharePoint refuses it once the List has more than 5,000 items, since ", plan);
                Assert.Contains(why, plan);
            }
        }
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders) Fake()
    {
        var gateway = new FakeSharePointGateway();
        AddLists(gateway, Sweden, isDueDateIndexed: false);
        return (gateway, AddLists(gateway, Denmark, isDueDateIndexed: false));
    }

    private static FakeSharePointGateway.FakeList AddLists(FakeSharePointGateway gateway, string site, bool isDueDateIndexed)
    {
        gateway.AddList(site, "Lists/Customers").Column("Title", FieldType.Text, indexed: true).Column("Notes", FieldType.Note);
        gateway.AddList(site, "Lists/Products").Column("Title", FieldType.Text);
        return gateway.AddList(site, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Stage", FieldType.Text)
            .Column("Due_x0020_Date", FieldType.DateTime, indexed: isDueDateIndexed)
            .Column("Modified", FieldType.DateTime, indexed: true)
            .Column("Created", FieldType.DateTime, indexed: true)
            .Column("Doubled", FieldType.Calculated, resultType: FieldType.Number)
            .Column("Customer", FieldType.Lookup, indexed: true)
            .Column("Region", FieldType.Lookup, indexed: true)
            .Column("Seller", FieldType.User)
            .Column("Products", FieldType.Lookup, allowsMultipleValues: true, typeAsString: "LookupMulti");
    }

    private static SalesContext Context(FakeSharePointGateway gateway, ILoggerFactory? loggerFactory = null, string site = Denmark)
    {
        var options = new ListContextOptions().BindSiteRole("Sales", new Uri(site)).UseGateway(gateway);
        return new SalesContext(loggerFactory is null ? options : options.UseLoggerFactory(loggerFactory));
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Notes { get; set; }
    }

    public sealed class Product
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public DateTime? DueDate { get; set; }
        public DateTime? Modified { get; set; }
        public DateTime? Created { get; set; }
        public double? Doubled { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public LookupItemValue? Region { get; set; }
        public IFieldUserValue? Seller { get; set; }
        public List<int>? ProductIds { get; set; }
        public List<Product>? Products { get; set; }
    }

    public sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            model.Entity<Product>().ToList("Lists/Products").InSiteRole("Sales");
            var order = model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales");
            order.HasColumnName(o => o.DueDate, "Due_x0020_Date");
            order.HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId);
            order.HasMany(o => o.Products).ViaLookup("Products", o => o.ProductIds);
        }
    }
}
