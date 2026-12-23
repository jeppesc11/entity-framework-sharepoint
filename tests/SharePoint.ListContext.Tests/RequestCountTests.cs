using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

public sealed class RequestCountTests
{
    [Fact]
    public async Task A_query_whose_steps_need_no_keys_expects_one_request_per_step()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.Where(r => r.Approved).OrderBy(r => r.Title).ToQueryPlanAsync();

        Assert.Equal(1, plan.ExpectedRequests);
        Assert.Contains("Expected requests: 1", plan.ToString());
    }

    [Fact]
    public async Task A_query_with_a_row_limit_of_zero_expects_no_request()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.Take(0).ToQueryPlanAsync();

        Assert.Equal(0, plan.ExpectedRequests);
        Assert.Contains("Expected requests: 0", plan.ToString());
    }

    [Fact]
    public async Task A_query_with_a_step_fetched_by_key_leaves_its_request_count_to_run_time()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var plan = await context.Orders.Include(o => o.Account).ToQueryPlanAsync();

        Assert.Null(plan.ExpectedRequests);
        Assert.Contains("Expected requests: determined at run time", plan.ToString());
    }

    [Fact]
    public async Task The_logged_plan_reports_every_item_request_the_query_sent_including_pages_and_chunks()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders.PageSize = 400;
        for (var id = 1; id <= 1200; id++)
        {
            orders.Row(id, ("Title", $"O{id}"), ("OrderAccount", Relations.Lookup(id)), ("Account_Title", new Projected(id, $"A{id}")));
            accounts.Row(id, ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Silver"), ("AccountRegion", Relations.NoLookup()));
        }

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Accounts.Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        await context.Orders.Include(o => o.Account).ToListAsync();

        // Three pages of orders, and for each page its 400 accounts in one chunk.
        Assert.Equal(6, gateway.CamlRequests.Count());
        var logged = log.QueryPlan;
        Assert.Contains("Requests sent: 6", logged);
        Assert.DoesNotContain("determined at run time", logged);
    }

    [Fact]
    public async Task The_logged_plan_of_a_query_on_one_List_reports_its_expected_and_sent_requests()
    {
        var (gateway, list) = Projects.Fake();
        list.PageSize = 1;
        list.Row(1, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true))
            .Row(2, ("Title", "B"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = new ProjectsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway)
            .UseLoggerFactory(loggerFactory));

        await context.ProjectRequests.ToListAsync();

        var logged = log.QueryPlan;
        Assert.Contains("Expected requests: 1", logged);
        Assert.Contains("Requests sent: 2", logged);
    }
}
