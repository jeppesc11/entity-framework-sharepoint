using System.Xml.Linq;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>Whether SharePoint may answer a query in parts, for each of which it looks through 5,000 items, so that a List may have more than those.</summary>
public sealed class IncrementalResultsTests
{
    [Fact]
    public async Task Every_page_of_a_query_allows_incremental_results()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => r.Approved).ToListAsync();

        Assert.Equal([true, true], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    /// <summary>SharePoint heeds the flag only there (verified on a tenant). Without it a filter on a List of more than 5,000 items is refused.</summary>
    [Fact]
    public async Task The_query_goes_first_in_the_view_of_every_step()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var plan = await context.Orders.Include(o => o.Account).Where(o => o.Account!.Notes == "VIP").OrderBy(o => o.Title).ToQueryPlanAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch], plan.Steps.Select(s => s.Kind));
        Assert.All(plan.Steps, step => Assert.Equal("Query", XElement.Parse(step.Caml).Elements().First().Name.LocalName));
    }

    /// <summary>An answer in parts has nothing in one where SharePoint finds nothing among the items it looks through for it.</summary>
    [Fact]
    public async Task A_part_with_no_items_is_not_the_last()
    {
        var (gateway, list) = Projects.Fake();
        list.EmptyPagesFirst = 2;
        list.Row(1, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        await using var context = Projects.Context(gateway);

        Assert.Equal(1, (await context.ProjectRequests.FirstAsync(r => r.Approved)).Id);
        Assert.True(await context.ProjectRequests.AnyAsync(r => r.Approved));
        Assert.Equal(6, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task A_List_Context_can_do_without_incremental_results()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = WithoutIncrementalResultsByDefault(gateway);

        await context.ProjectRequests.Where(r => r.Approved).ToListAsync();

        Assert.Equal([false, false], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    [Fact]
    public async Task AllowIncrementalResults_overrides_the_default_for_one_query()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = WithoutIncrementalResultsByDefault(gateway);

        await context.ProjectRequests.Where(r => r.Approved).AllowIncrementalResults().ToListAsync();

        Assert.Equal([true, true], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    [Fact]
    public async Task WithoutIncrementalResults_overrides_the_default_for_one_query()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => r.Approved).WithoutIncrementalResults().ToListAsync();
        var withoutCount = gateway.CamlRequests.Count();
        await context.ProjectRequests.Where(r => r.Approved).ToListAsync();

        Assert.Equal([false, false, true, true], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
        Assert.Equal(2, withoutCount);
    }

    [Fact]
    public async Task The_last_incremental_results_operator_in_a_query_wins()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var allowed = await context.ProjectRequests.WithoutIncrementalResults().Where(r => r.Approved).AllowIncrementalResults().ToQueryPlanAsync();
        var withheld = await context.ProjectRequests.AllowIncrementalResults().Where(r => r.Approved).WithoutIncrementalResults().ToQueryPlanAsync();

        Assert.True(Assert.Single(allowed.Steps).AllowIncrementalResults);
        Assert.False(Assert.Single(withheld.Steps).AllowIncrementalResults);
    }

    [Fact]
    public async Task WithoutIncrementalResults_may_follow_Take_and_survives_terminal_operators()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var afterTake = await context.ProjectRequests.Where(r => r.Approved).Take(5).WithoutIncrementalResults().ToQueryPlanAsync();
        await context.ProjectRequests.WithoutIncrementalResults().FirstOrDefaultAsync(r => r.Approved);

        Assert.False(Assert.Single(afterTake.Steps).AllowIncrementalResults);
        Assert.False(Assert.Single(gateway.CamlRequests).AllowIncrementalResults);
    }

    [Fact]
    public async Task The_Query_Plan_text_tells_whether_each_step_allows_incremental_results()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var withheld = (await context.ProjectRequests.WithoutIncrementalResults().ToQueryPlanAsync()).ToString();
        var allowed = (await context.ProjectRequests.ToQueryPlanAsync()).ToString();

        Assert.Contains("Incremental results: not allowed", withheld);
        Assert.EndsWith("one per further page of a step's items)", withheld.TrimEnd());
        Assert.Contains("Incremental results: allowed", allowed);
        Assert.EndsWith("one per further page of a step's items, or 5,000 items to look through)", allowed.TrimEnd());
    }

    [Fact]
    public async Task A_threshold_failure_surfaces_as_one_exception_naming_the_List_and_Site_and_saying_what_SharePoint_orders_by()
    {
        var (gateway, list) = Projects.Fake();
        list.FailsOverThreshold = _ => true;
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.ProjectRequests.Where(r => r.Approved).OrderBy(r => r.Title).ToListAsync());

        Assert.Equal("Lists/ProjectRequests", error.List);
        Assert.Equal(new Uri(Projects.CustomerSiteUrl), error.Site);
        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
        Assert.Contains("only in the order of their id or of one indexed column", error.Message);
        Assert.Contains("start the filter with a condition on an indexed column", error.Message);
        Assert.NotNull(error.InnerException);

        // They are allowed, so it is no advice.
        Assert.DoesNotContain("AllowIncrementalResults", error.Message);
    }

    [Fact]
    public async Task A_threshold_failure_on_a_later_page_surfaces_the_same_way_when_streaming()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2, failsOverThreshold: request => request.PagingInfo is not null);
        await using var context = Projects.Context(gateway);

        var ids = new List<int>();
        var error = await Assert.ThrowsAsync<ListViewThresholdException>(async () =>
        {
            await foreach (var request in context.ProjectRequests.Where(r => r.Approved).AsAsyncEnumerable())
            {
                ids.Add(request.Id);
            }
        });

        Assert.Equal([1, 2], ids);
        Assert.Equal("Lists/ProjectRequests", error.List);
    }

    [Fact]
    public async Task A_threshold_failure_without_incremental_results_says_to_allow_them_which_lets_the_query_run()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2, failsOverThreshold: request => !request.AllowIncrementalResults);
        await using var context = WithoutIncrementalResultsByDefault(gateway);
        var approved = context.ProjectRequests.Where(r => r.Approved);

        var error = await Assert.ThrowsAsync<ListViewThresholdException>(() => approved.ToListAsync());

        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains("AllowIncrementalResults()", error.Message);
        Assert.Contains("start the filter with a condition on an indexed column", error.Message);
        Assert.Equal([1, 2, 3], (await approved.AllowIncrementalResults().ToListAsync()).Select(r => r.Id));
    }

    [Fact]
    public async Task A_Server_Join_step_carries_the_incremental_results_flag()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var plan = await context.Relations.WithoutIncrementalResults().Include(r => r.Customer).ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.False(step.AllowIncrementalResults);
    }

    private static ProjectsContext WithoutIncrementalResultsByDefault(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .AllowIncrementalResultsByDefault(false)
            .UseGateway(gateway));

    private static FakeSharePointGateway PagedProjects(int rows, int pageSize, Func<CamlQueryRequest, bool>? failsOverThreshold = null)
    {
        var (gateway, list) = Projects.Fake();
        list.PageSize = pageSize;
        list.FailsOverThreshold = failsOverThreshold;
        for (var id = 1; id <= rows; id++)
        {
            list.Row(id, ("Title", $"R{id}"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        }

        return gateway;
    }
}
