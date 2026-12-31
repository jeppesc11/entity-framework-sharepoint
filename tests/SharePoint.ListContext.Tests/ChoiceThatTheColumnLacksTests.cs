using System.Net;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// One model serves many Sites, and on one of them a choice may be called something else. SharePoint then finds nothing for it, without an error. So a query that found nothing, and asks a
/// choice column for none of the choices that it has, is warned of in the log, and its Query Plan says it. Where it may be otherwise, nothing is said.
/// </summary>
public sealed class ChoiceThatTheColumnLacksTests
{
    private const string Denmark = "https://contoso.sharepoint.com/sites/denmark";
    private const string Norway = "https://contoso.sharepoint.com/sites/norway";

    private static readonly string[] Danish = ["Planlagt", "Lukket", "Straße", "Bælg"];

    public enum Step
    {
        New = 1,
        Planned = 1,
        Closed = 2,
        Planlagt = 3,
        Åben = 4,
        Aaben = 4,
    }

    [Fact]
    public async Task The_log_warns_once_with_the_choices_that_the_column_has_and_without_the_value_asked_for()
    {
        var gateway = Fake();
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));

        for (var run = 0; run < 2; run++)
        {
            await using var context = Context(gateway.ForAnotherListContext(), loggerFactory);
            Assert.Null(await context.Orders.FirstOrDefaultAsync(o => o.Stage == "Planned"));
        }

        var warning = Assert.Single(log.Entries, entry => entry.Level == LogLevel.Warning);
        Assert.Equal("SharePoint.Lists.Query", warning.Category);
        Assert.Equal(
            $"A query found nothing. Its filter on Stage asks for no choice that column 'Order_x0020_Stage' of List Lists/Orders on Site {Denmark} has. " +
            "Those are: Planlagt, Lukket, Straße, Bælg. See https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/sites.md#one-model-many-sites",
            warning.Message);
        Assert.Equal(2, log.Entries.Count(entry => entry.Level == LogLevel.Information));
    }

    [Fact]
    public async Task It_is_said_however_the_filter_asks_for_the_choice()
    {
        string[] asked = ["Planned", "Closed"];
        Step?[] steps = [Step.New, null];
        await AssertSaysAsync(
            "Order_x0020_Stage",
            orders => orders.Where(o => o.Stage == "Planned"),
            orders => orders.Where(o => o.Stage == "Planned" || o.Stage == "Closed"),
            orders => orders.Where(o => asked.Contains(o.Stage)),
            orders => orders.Where(o => o.Title == "Chairs" && o.Stage == "Planned").OrderBy(o => o.Stage),
            orders => orders.Where(o => o.Stage == "Planned" && o.Stage != "Lukket"),
            orders => orders.Where(o => o.Stage == "Planlag"));
        await AssertSaysAsync(
            "Step",
            orders => orders.Where(o => o.Step == Step.Planned),
            orders => orders.Where(o => steps.Contains(o.Step)));
        await AssertSaysAsync(
            "Tags",
            orders => orders.Where(o => o.Tags!.Contains("Red")),
            orders => orders.Where(o => o.Tags!.Any(tag => asked.Contains(tag))));
    }

    [Fact]
    public async Task Nothing_is_said_where_one_of_the_choices_asked_for_is_there()
    {
        string[] asked = ["Planned", "Planlagt"];
        await AssertSaysAsync(
            null,
            orders => orders.Where(o => o.Stage == "Planlagt"),
            orders => orders.Where(o => o.Stage == "Planned" || o.Stage == "Planlagt"),
            orders => orders.Where(o => asked.Contains(o.Stage)),
            orders => orders.Where(o => o.Step == Step.Aaben), // The column has the other name of the member.
            orders => orders.Where(o => o.Tags!.Contains("Rød")));
    }

    /// <summary>SharePoint compares texts regardless of case, and which more it takes for one depends on the language of the Site.</summary>
    [Fact]
    public async Task Nothing_is_said_where_SharePoint_may_take_the_text_for_a_choice()
    {
        await AssertSaysAsync(
            null,
            orders => orders.Where(o => o.Stage == "planlagt"),
            orders => orders.Where(o => o.Stage == "Planlagt "),
            orders => orders.Where(o => o.Stage == "Strasse"),
            orders => orders.Where(o => o.Stage == "Baelg"));
    }

    [Fact]
    public async Task Nothing_is_said_of_a_condition_that_names_no_choice_or_leaves_one_out()
    {
        string[] asked = ["Planned", "Closed"];
        string[] none = [];
        string? unknown = null;
        await AssertSaysAsync(
            null,
            orders => orders,
            orders => orders.Where(o => o.Stage != "Planned"),
            orders => orders.Where(o => !(o.Stage == "Planned")),
            orders => orders.Where(o => !asked.Contains(o.Stage)),
            orders => orders.Where(o => !o.Tags!.Contains("Red")),
            orders => orders.Where(o => o.Step != Step.New),
            orders => orders.Where(o => o.Stage!.StartsWith("Planned")),
            orders => orders.Where(o => o.Stage!.Contains("Planned")),
            orders => orders.Where(o => o.Stage == unknown),
            orders => orders.Where(o => o.Stage == ""),
            orders => orders.Where(o => none.Contains(o.Stage)),
            orders => orders.Where(o => o.Stage == "Planned").Take(0));
    }

    [Fact]
    public async Task Nothing_is_said_of_a_column_that_takes_other_values_or_whose_choices_are_not_known()
    {
        await AssertSaysAsync(
            null,
            orders => orders.Where(o => o.Title == "Planned"),
            orders => orders.Where(o => o.FillIn == "Planned"),
            orders => orders.Where(o => o.Unknown == "Planned"),
            orders => orders.Where(o => o.TextStep == Step.New));
    }

    /// <summary>An item keeps a choice that is taken off the column, and it is right to ask for it.</summary>
    [Fact]
    public async Task The_log_does_not_warn_of_a_query_that_finds_items()
    {
        var gateway = Fake();
        gateway.ListAt("Lists/Orders").Row(1, ("Order_x0020_Stage", "Planned"));

        Assert.Empty(await WarningsOfAsync(gateway, Denmark, orders => orders.Where(o => o.Stage == "Planned")));

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = Context(gateway.ForAnotherListContext(), loggerFactory);
        Assert.True(await context.Orders.AnyAsync(o => o.Stage == "Planned"));
        Assert.NotNull(await context.Orders.FirstOrDefaultAsync(o => o.Stage == "Planned"));
        Assert.DoesNotContain(log.Entries, entry => entry.Level == LogLevel.Warning);
    }

    /// <summary>With PnP.Core over a stubbed connection: they come with the request that finds the List.</summary>
    [Theory]
    [InlineData("Planned", false, 1)]
    [InlineData("Planned", true, 0)]
    [InlineData("Planlagt", false, 0)]
    public async Task The_choices_of_a_column_and_whether_it_takes_others_come_along_with_the_List(string asked, bool fillIn, int warnings)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items = "";
        var notes = HttpSharePoint.ListOf(
            ReusedConnectionTests.NotesId, new("Title", FieldType.Choice) { Choices = Danish, FillInChoice = fillIn }, new("Amount", FieldType.Number));
        sharePoint.Answer = request => (
            HttpStatusCode.OK, request.Url.Contains("NoteComments", StringComparison.Ordinal) ? ReusedConnectionTests.Comments : notes);
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = sharePoint.CreateListContext(options => options.UseLoggerFactory(loggerFactory));

        Assert.Empty(await context.Notes.Where(n => n.Title == asked).ToListAsync());

        Assert.Equal(warnings, log.Entries.Count(entry => entry.Level == LogLevel.Warning));
        Assert.Equal(["_api/Web", "_api/Site", "_api/$batch", "_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);
        Assert.All(sharePoint.Batched, request =>
        {
            Assert.Contains("Choices", request.Url);
            Assert.Contains("FillInChoice", request.Url);
        });
    }

    [Fact]
    public async Task Of_a_related_item_the_List_that_has_the_column_is_named()
    {
        var gateway = Fake();
        await using var context = Context(gateway.ForAnotherListContext());

        var plan = await context.Orders.Where(o => o.Customer!.Segment == "Private").ToQueryPlanAsync();
        var warning = Assert.Single(await WarningsOfAsync(gateway, Denmark, orders => orders.Where(o => o.Customer!.Segment == "Private")));

        Assert.Contains("Filter: Segment is compared with no choice that column 'Segment' has. Those are: Privat, Erhverv", plan.Steps[0].ToString());
        Assert.DoesNotContain("Filter: ", plan.Steps[1].ToString(), StringComparison.Ordinal);
        Assert.Contains($"Its filter on Segment asks for no choice that column 'Segment' of List Lists/Customers on Site {Denmark} has. Those are: Privat, Erhverv.", warning);
    }

    [Fact]
    public async Task Each_column_and_each_Site_has_a_warning_of_its_own()
    {
        var gateway = Fake();
        AddLists(gateway, Norway, ["Planned", "Closed"]);

        var warnings = await WarningsOfAsync(
            gateway,
            Denmark,
            orders => orders.Where(o => o.Stage == "Planned" && o.Tags!.Contains("Red")),
            orders => orders.Where(o => o.Stage == "Closed"));

        Assert.Collection(warnings, warning => Assert.Contains("filter on Stage", warning), warning => Assert.Contains("filter on Tags", warning));
        Assert.Empty(await WarningsOfAsync(gateway, Norway, orders => orders.Where(o => o.Stage == "Planned")));
        Assert.Contains($"on Site {Norway} has. Those are: Planned, Closed.", Assert.Single(await WarningsOfAsync(gateway, Norway, orders => orders.Where(o => o.Stage == "Planlagt"))));
    }

    /// <summary>Both are about the property Stage, and are remembered in the same place.</summary>
    [Fact]
    public async Task A_warning_of_the_order_does_not_use_up_that_of_the_choice()
    {
        var gateway = Fake();
        gateway.ListAt("Lists/Orders").ItemCount = 3_000;

        var warnings = await WarningsOfAsync(gateway, Denmark, orders => orders.Where(o => o.Stage == "Planned").OrderBy(o => o.Stage));

        Assert.Collection(warnings, warning => Assert.Contains("is ordered by Stage.", warning), warning => Assert.Contains("A query found nothing.", warning));
    }

    [Fact]
    public async Task One_who_only_asks_for_the_Query_Plan_or_logs_no_warnings_does_not_use_up_the_warning_of_another()
    {
        var gateway = Fake();
        await using (var silent = Context(gateway.ForAnotherListContext()))
        {
            await silent.Orders.Where(o => o.Stage == "Planned").ToListAsync();
            await silent.Orders.Where(o => o.Stage == "Planned").ToQueryPlanAsync();
        }

        Assert.Single(await WarningsOfAsync(gateway, Denmark, orders => orders.Where(o => o.Stage == "Planned")));
    }

    [Fact]
    public async Task It_takes_no_request_more_to_tell()
    {
        Assert.Equal(await RequestsAsync(orders => orders), await RequestsAsync(orders => orders.Where(o => o.Stage == "Planned")));
        Assert.Equal(await RequestsAsync(orders => orders), await RequestsAsync(orders => orders.Where(o => o.Tags!.Contains("Red"))));

        static async Task<int> RequestsAsync(Func<IListQueryable<Order>, IListQueryable<Order>> query)
        {
            var gateway = Fake();
            await using var context = Context(gateway);
            await query(context.Orders).ToListAsync();
            return gateway.Requests.Count;
        }
    }

    [Fact]
    public async Task Without_a_connection_the_query_has_a_plan_that_does_not_say()
    {
        await using var context = new SalesContext(new ListContextOptions().BindSiteRole("Sales", new Uri(Denmark)));

        Assert.DoesNotContain("Filter: ", (await context.Orders.Where(o => o.Stage == "Planned").ToQueryPlanAsync()).ToString(), StringComparison.Ordinal);
        Assert.DoesNotContain("Filter: ", (await context.Orders.Where(o => o.Tags!.Contains("Red")).ToQueryPlanAsync()).ToString(), StringComparison.Ordinal);
    }

    /// <summary>Asserts that the plan and the log say of each query that it asks a column for no choice of its own; <c>null</c> for that they say nothing.</summary>
    private static async Task AssertSaysAsync(string? column, params Func<IListQueryable<Order>, IListQueryable<Order>>[] queries)
    {
        foreach (var query in queries)
        {
            var gateway = Fake();
            await using var context = Context(gateway.ForAnotherListContext());
            var plan = (await query(context.Orders).ToQueryPlanAsync()).ToString();
            var warnings = await WarningsOfAsync(gateway, Denmark, query);
            if (column is null)
            {
                Assert.DoesNotContain("Filter: ", plan, StringComparison.Ordinal);
                Assert.Empty(warnings);
            }
            else
            {
                Assert.Contains($"with no choice that column '{column}' has. Those are: ", plan);
                Assert.Contains($"asks for no choice that column '{column}' of List Lists/Orders", Assert.Single(warnings));
            }
        }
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

    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        AddLists(gateway, Denmark, Danish);
        return gateway;
    }

    private static void AddLists(FakeSharePointGateway gateway, string site, string[] stages)
    {
        gateway.AddList(site, "Lists/Customers").Column("Title", FieldType.Text).Column("Segment", FieldType.Choice, choices: ["Privat", "Erhverv"]);
        gateway.AddList(site, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Order_x0020_Stage", FieldType.Choice, choices: stages)
            .Column("Step", FieldType.Choice, choices: ["Planlagt", "Åben"])
            .Column("TextStep", FieldType.Text)
            .Column("Tags", FieldType.MultiChoice, allowsMultipleValues: true, choices: ["Rød", "Blå"])
            .Column("FillIn", FieldType.Choice, choices: ["Planlagt"], fillInChoice: true)
            .Column("Unknown", FieldType.Choice)
            .Column("Customer", FieldType.Lookup, indexed: true);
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
        public string? Segment { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public Step? Step { get; set; }
        public Step? TextStep { get; set; }
        public IReadOnlyList<string>? Tags { get; set; }
        public string? FillIn { get; set; }
        public string? Unknown { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Customer> Customers { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            var order = model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales");
            order.HasColumnName(o => o.Stage, "Order_x0020_Stage");
            order.HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId);
        }
    }
}
