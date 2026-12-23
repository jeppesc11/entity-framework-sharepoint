using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

public sealed class IncrementalResultsTests
{
    [Fact]
    public async Task Incremental_results_are_off_by_default()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => r.Approved).ToListAsync();

        Assert.Equal([false, false], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    [Fact]
    public async Task AllowIncrementalResults_sends_the_flag_with_every_page_of_the_query()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Where(r => r.Approved).AllowIncrementalResults().ToListAsync();

        Assert.Equal([true, true], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    [Fact]
    public async Task The_List_Context_can_allow_incremental_results_by_default()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = AllowingIncrementalResultsByDefault(gateway);

        await context.ProjectRequests.Where(r => r.Approved).ToListAsync();

        Assert.Equal([true, true], gateway.CamlRequests.Select(r => r.AllowIncrementalResults));
    }

    [Fact]
    public async Task WithoutIncrementalResults_overrides_the_default_for_one_query()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = AllowingIncrementalResultsByDefault(gateway);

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
    public async Task AllowIncrementalResults_may_follow_Take_and_survives_terminal_operators()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var afterTake = await context.ProjectRequests.Where(r => r.Approved).Take(5).AllowIncrementalResults().ToQueryPlanAsync();
        await context.ProjectRequests.AllowIncrementalResults().FirstOrDefaultAsync(r => r.Approved);

        Assert.True(Assert.Single(afterTake.Steps).AllowIncrementalResults);
        Assert.True(Assert.Single(gateway.CamlRequests).AllowIncrementalResults);
    }

    [Fact]
    public async Task The_Query_Plan_text_tells_whether_each_step_allows_incremental_results()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var withheld = (await context.ProjectRequests.ToQueryPlanAsync()).ToString();
        var allowed = (await context.ProjectRequests.AllowIncrementalResults().ToQueryPlanAsync()).ToString();

        Assert.Contains("Incremental results: not allowed", withheld);
        Assert.Contains("Incremental results: allowed", allowed);
        Assert.DoesNotContain("not allowed", allowed);
    }

    [Fact]
    public async Task A_threshold_failure_surfaces_as_one_exception_naming_the_List_and_Site_and_saying_what_SharePoint_takes()
    {
        var (gateway, list) = Projects.Fake();
        list.FailsOverThreshold = request => !request.AllowIncrementalResults;
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.ProjectRequests.Where(r => r.Approved).ToListAsync());

        Assert.Equal("Lists/ProjectRequests", error.List);
        Assert.Equal(new Uri(Projects.CustomerSiteUrl), error.Site);
        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
        Assert.Contains("goes by the first indexed column in the filter, or by a lookup or person column asked whether it holds one of several ids", error.Message);
        Assert.Contains("order by the id", error.Message);

        // It does not help (verified on a tenant), so it is no advice.
        Assert.DoesNotContain("AllowIncrementalResults", error.Message);
        Assert.NotNull(error.InnerException);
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
    public async Task A_threshold_failure_with_incremental_results_allowed_does_not_suggest_allowing_them()
    {
        var (gateway, list) = Projects.Fake();
        list.FailsOverThreshold = _ => true;
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.ProjectRequests.OrderBy(r => r.Title).AllowIncrementalResults().ToListAsync());

        Assert.Contains("Lists/ProjectRequests", error.Message);
        Assert.Contains("incremental results allowed", error.Message);
        Assert.Contains("index", error.Message);
        Assert.DoesNotContain("AllowIncrementalResults()", error.Message);
    }

    [Fact]
    public async Task Allowing_incremental_results_lets_a_query_over_the_threshold_run()
    {
        var gateway = PagedProjects(rows: 3, pageSize: 2, failsOverThreshold: request => !request.AllowIncrementalResults);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Where(r => r.Approved).AllowIncrementalResults().ToListAsync();

        Assert.Equal([1, 2, 3], requests.Select(r => r.Id));
    }

    [Fact]
    public async Task A_Server_Join_step_carries_the_incremental_results_flag()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var plan = await context.Relations.AllowIncrementalResults().Include(r => r.Customer).ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.True(step.AllowIncrementalResults);
    }

    private static ProjectsContext AllowingIncrementalResultsByDefault(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .AllowIncrementalResultsByDefault()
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
