using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

public sealed class QueryLoggingTests
{
    private const string SeveralValues = "SharePoint cannot join through a lookup with several values";
    private const string OwnRelationship = "SharePoint joins only across lookups";
    private const string OtherColumns = "a join brings only lines of text, numbers, amounts, dates and calculated text";

    [Fact]
    public async Task Executing_a_query_logs_its_Query_Plan_at_Debug_level()
    {
        var log = new RecordingLoggerProvider();
        await using var services = Services(log);
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();
        var query = context.ProjectRequests.OrderBy(r => r.Title).Take(5);

        await query.ToListAsync();

        Assert.Equal([LogLevel.Information, LogLevel.Debug], log.Entries.Select(entry => entry.Level));
        Assert.All(log.Entries, entry => Assert.Equal("SharePoint.Lists.Query", entry.Category));
        Assert.Contains((await query.ToQueryPlanAsync()).ToString(), log.QueryPlan);
        Assert.Contains(Projects.CustomerSiteUrl, log.QueryPlan);
        Assert.Contains("Lists/ProjectRequests", log.QueryPlan);
    }

    [Fact]
    public async Task A_query_that_fails_before_it_sends_anything_logs_only_its_Query_Plan()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, list) = Projects.Fake();
        list.Columns.RemoveAll(c => c.InternalName == "Budget");
        await using var context = new ProjectsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway)
            .UseLoggerFactory(loggerFactory));

        await Assert.ThrowsAsync<InvalidOperationException>(() => context.ProjectRequests.ToListAsync());

        Assert.Contains("Lists/ProjectRequests", log.QueryPlan);
        Assert.Single(log.Entries);
    }

    [Fact]
    public async Task Streaming_a_query_logs_it_once_when_its_run_ends()
    {
        var log = new RecordingLoggerProvider();
        await using var services = Services(log);
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();

        var stream = context.ProjectRequests.AsAsyncEnumerable();
        Assert.Empty(log.Entries);
        await foreach (var _ in stream)
        {
            Assert.Empty(log.Entries);
        }

        Assert.Contains("<View Scope=\"Recursive\"><ViewFields>", log.QueryPlan);
        Assert.Equal(2, log.Entries.Count);
    }

    [Fact]
    public async Task Inspecting_a_Query_Plan_without_running_it_logs_nothing()
    {
        var log = new RecordingLoggerProvider();
        await using var services = Services(log);
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();

        await context.ProjectRequests.ToQueryPlanAsync();

        Assert.Empty(log.Entries);
    }

    [Theory]
    [InlineData(LogLevel.Information, 1)]
    [InlineData(LogLevel.Warning, 0)]
    public async Task An_application_that_logs_no_Debug_gets_one_line_for_each_query_and_none_above_Information(LogLevel minimum, int lines)
    {
        var log = new RecordingLoggerProvider();
        await using var services = Services(log, minimum);
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();

        await context.ProjectRequests.ToListAsync();

        Assert.Equal(Enumerable.Repeat("Ran a query on List Lists/ProjectRequests. Requests sent: 1.", lines), log.Entries.Select(entry => entry.Message));
        Assert.All(log.Entries, entry => Assert.Equal((LogLevel.Information, "SharePoint.Lists.Query"), (entry.Level, entry.Category)));
    }

    [Fact]
    public async Task An_Include_of_a_lookup_of_one_item_is_joined_by_SharePoint()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("Title", "R1"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.Lookup(3)), ("Customer_Title", new Projected(3, "Contoso")));

        await LogsAsync(gateway, AtCustomer<RelationsContext>(), context => context.Relations.Include(r => r.Customer),
            "Ran a query on List Lists/UsersCustomerRelations. Requests sent: 1. Joined by SharePoint: Customer.");
    }

    [Fact]
    public async Task An_Include_of_a_lookup_with_several_values_is_fetched_separately_and_a_ThenInclude_from_there_joined_by_SharePoint()
    {
        var (gateway, _, _, _) = Offers.Fake();

        await LogsAsync(gateway, AtCustomer<OffersContext>(), context => context.Offers.Include(o => o.Products).ThenInclude(p => p.Supplier),
            $"Ran a query on List Lists/Offers. Requests sent: 2. Joined by SharePoint: Products.Supplier. Fetched separately: Products ({SeveralValues}).");
    }

    [Fact]
    public async Task What_a_join_does_not_bring_of_the_item_is_fetched_separately_and_named_by_property()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "A7")));
        accounts.Row(7, ("Notes", "Notes 7"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));

        await LogsAsync(gateway, AtCustomer<AccountsContext>(), context => context.Orders.Include(o => o.Account),
            $"Ran a query on List Lists/Orders. Requests sent: 2. Joined by SharePoint: Account. Fetched separately: Account.Notes, Account.Tier, Account.RegionId ({OtherColumns}).");
        await LogsAsync(gateway, AtCustomer<AccountsContext>(), context => context.Orders.Select(o => new { o.Title, o.Account!.Tier }),
            $"Ran a query on List Lists/Orders. Requests sent: 2. Joined by SharePoint: Account. Fetched separately: Account.Tier ({OtherColumns}).");
    }

    [Fact]
    public async Task Relationships_of_your_own_are_fetched_separately_and_named_together_since_the_reason_is_the_same()
    {
        var (gateway, engagements, clients, ledger) = Engagements.Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", 5d));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("Revenue", null));
        ledger.Row(80, ("Title", "Sales"), ("LedgerNumber", 5d));

        await LogsAsync(gateway, AtHubAndCustomer, context => context.Engagements.Include(e => e.Client).Include(e => e.Ledger),
            $"Ran a query on List Lists/Engagements. Requests sent: 3. Fetched separately: Client, Ledger ({OwnRelationship}).");
    }

    [Fact]
    public async Task Each_thing_fetched_separately_has_its_own_reason()
    {
        var (gateway, _, _, _) = Offers.Fake();

        await LogsAsync(gateway, AtCustomer<OffersContext>(), context => context.Offers.Include(o => o.MainProduct).ThenInclude(p => p!.Categories),
            "Ran a query on List Lists/Offers. Requests sent: 3. Joined by SharePoint: MainProduct. " +
            $"Fetched separately: MainProduct.SupplierId, MainProduct.CategoryIds ({OtherColumns}); MainProduct.Categories ({SeveralValues}).");
    }

    [Fact]
    public async Task A_filter_is_joined_by_SharePoint_or_filtered_separately()
    {
        var (relations, _) = Relations.Fake();
        await LogsAsync(relations, AtCustomer<RelationsContext>(), context => context.Relations.Where(r => r.Customer!.City == "Aarhus"),
            "Ran a query on List Lists/UsersCustomerRelations. Requests sent: 1. Joined by SharePoint: Customer.");

        var (offers, _, _, _) = Offers.Fake();
        await LogsAsync(offers, AtCustomer<OffersContext>(), context => context.Offers.Where(o => o.Products!.Any(p => p.Title == "Saw")),
            $"Ran a query on List Lists/Offers. Requests sent: 2. Filtered separately: Products ({SeveralValues}).");

        var (engagements, _, clients, _) = Engagements.Fake();
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("Revenue", null));
        await LogsAsync(engagements, AtHubAndCustomer, context => context.Engagements.Where(e => e.Client!.Title == "Contoso"),
            $"Ran a query on List Lists/Engagements. Requests sent: 2. Filtered separately: Client ({OwnRelationship}).");

        var (orders, _, accounts) = Accounts.Fake();
        accounts.Row(7, ("Notes", null), ("Revenue", 9d), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        await LogsAsync(orders, AtCustomer<AccountsContext>(), context => context.Orders.Where(o => o.Account!.Revenue > 5),
            "Ran a query on List Lists/Orders. Requests sent: 2. Filtered separately: Account (SharePoint filters through a join only by a line of text, or the whole of a calculated one).");
    }

    [Fact]
    public async Task What_a_query_reads_past_the_lookup_column_threshold_is_fetched_separately()
    {
        var (gateway, hubs, _) = Wide.Fake();

        await LogsAsync(gateway, AtCustomer<WideContext>(), context => context.ShownHubs,
            "Ran a query on List Lists/Hubs. Requests sent: 2. Fetched separately: HubL13, HubL14 (SharePoint looks up at most 12 columns for one query).");

        hubs.Rows.Clear();
        await LogsAsync(gateway, AtCustomer<WideContext>(), context => context.ShownHubs, "Ran a query on List Lists/Hubs. Requests sent: 1.");
    }

    [Fact]
    public async Task What_took_no_request_since_there_was_nothing_to_ask_for_is_not_told()
    {
        var (gateway, engagements, _, _) = Engagements.Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", null), ("LedgerNumber", null));
        await LogsAsync(gateway, AtHubAndCustomer, context => context.Engagements.Include(e => e.Client),
            "Ran a query on List Lists/Engagements. Requests sent: 1.");

        // No client is called so, and then no engagement is asked for, nor its account in the ledger.
        await LogsAsync(gateway, AtHubAndCustomer, context => context.Engagements.Include(e => e.Ledger).Where(e => e.Client!.Title == "Nobody"),
            $"Ran a query on List Lists/Engagements. Requests sent: 1. Filtered separately: Client ({OwnRelationship}).");

        var log = new RecordingLoggerProvider();
        await using var services = Services(log, LogLevel.Information);
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();
        Assert.Empty(await context.ProjectRequests.Take(0).ToListAsync());
        Assert.Empty(log.Entries);
    }

    [Fact]
    public async Task A_query_that_SharePoint_refuses_or_the_caller_leaves_tells_what_it_had_sent_by_then()
    {
        var (gateway, list) = Projects.Fake();
        list.PageSize = 1;
        foreach (var id in new[] { 1, 2, 3 })
        {
            list.Row(id, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        }

        list.FailsOverThreshold = request => request.PagingInfo is not null;
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = AtCustomer<ProjectsContext>()(new ListContextOptions().UseGateway(gateway).UseLoggerFactory(loggerFactory));

        await Assert.ThrowsAsync<ListViewThresholdException>(() => context.ProjectRequests.ToListAsync());
        await foreach (var _ in context.ProjectRequests.AsAsyncEnumerable())
        {
            break;
        }

        Assert.Equal(
            ["Ran a query on List Lists/ProjectRequests. Requests sent: 2.", "Ran a query on List Lists/ProjectRequests. Requests sent: 1."],
            log.Entries.Select(entry => entry.Message));
    }

    [Fact]
    public async Task The_line_never_has_a_value_that_the_query_filters_on()
    {
        var (gateway, _) = Relations.Fake();
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = AtCustomer<RelationsContext>()(new ListContextOptions().UseGateway(gateway).UseLoggerFactory(loggerFactory));

        await context.Relations.Where(r => r.Title == "Secret" || r.Customer!.City == "Secret").ToListAsync();

        Assert.Contains("Secret", log.QueryPlan);
        Assert.DoesNotContain("Secret", Assert.Single(log.Entries, entry => entry.Level == LogLevel.Information).Message);
    }

    /// <summary>Runs a query, and checks the one line that an application which logs no Debug gets of it.</summary>
    private static async Task LogsAsync<TContext, T>(
        FakeSharePointGateway gateway, Func<ListContextOptions, TContext> at, Func<TContext, IListQueryable<T>> query, string line)
        where TContext : ListContext
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Information));
        await using var context = at(new ListContextOptions().UseGateway(gateway).UseLoggerFactory(loggerFactory));

        await query(context).ToListAsync();

        Assert.Equal(line, Assert.Single(log.Entries).Message);
    }

    private static Func<ListContextOptions, TContext> AtCustomer<TContext>() where TContext : ListContext =>
        options => (TContext)Activator.CreateInstance(typeof(TContext), options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)))!;

    private static EngagementsContext AtHubAndCustomer(ListContextOptions options) =>
        new(options.BindSiteRole("Hub", new Uri(Engagements.HubUrl)).BindSiteRole("CustomerSite", new Uri(Engagements.CustomerSiteUrl)));

    private static ServiceProvider Services(RecordingLoggerProvider log, LogLevel minimumLevel = LogLevel.Debug)
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        var collection = new ServiceCollection();
        collection.AddLogging(logging => logging.AddProvider(log).SetMinimumLevel(minimumLevel));
        collection.AddListContext<ProjectsContext>(options => options
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway));
        return collection.BuildServiceProvider();
    }
}
