using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class MetadataCacheTests
{
    private const string HubUrl = "https://contoso.sharepoint.com/sites/hub";

    [Fact]
    public async Task Querying_one_List_on_many_Sites_of_a_Site_Role_costs_one_schema_request_for_each_Site()
    {
        var gateway = new FakeSharePointGateway();
        var clock = new FakeTimeProvider();
        var sites = Enumerable.Range(1, 10).Select(CustomerSiteUrl).ToList();
        foreach (var site in sites)
        {
            AddCustomerSiteLists(gateway, site);
        }

        await QueryEachTwiceAsync();
        Assert.Equal(sites, gateway.SchemaRequests.Select(r => r.Site.ToString()));

        // One more for each, once what is kept is too old.
        clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        await QueryEachTwiceAsync();
        Assert.Equal([.. sites, .. sites], gateway.SchemaRequests.Select(r => r.Site.ToString()));
        Assert.All(gateway.SchemaRequests, r => Assert.Equal("Lists/ProjectRequests", r.List.Identity.Value));
        Assert.Equal(40, gateway.CamlRequests.Count());

        async Task QueryEachTwiceAsync()
        {
            foreach (var site in sites.Concat(sites))
            {
                await using var context = Context(gateway, site, clock);
                await context.ProjectRequests.ToListAsync();
            }
        }
    }

    /// <summary>Every minute another Site is read, which drops the schema of the one from ten minutes ago. Then those since then are read once more.</summary>
    [Fact]
    public async Task No_schema_is_read_again_before_its_time_has_passed_however_many_others_are_read_and_dropped_in_the_meantime()
    {
        var gateway = new FakeSharePointGateway();
        var clock = new FakeTimeProvider();
        var sites = Enumerable.Range(1, 40).Select(CustomerSiteUrl).ToList();
        foreach (var site in sites)
        {
            AddCustomerSiteLists(gateway, site);
        }

        for (var minute = 0; minute < sites.Count; minute++)
        {
            foreach (var site in sites.Take(minute + 1).TakeLast(10).Reverse())
            {
                await using var context = Context(gateway, site, clock);
                await context.ProjectRequests.ToListAsync();
            }

            clock.Advance(TimeSpan.FromMinutes(1));
        }

        Assert.Equal(sites, gateway.SchemaRequests.Select(r => r.Site.ToString()));
    }

    [Fact]
    public async Task The_first_query_on_a_new_Site_resolves_every_List_of_its_Site_Role_in_one_batched_request()
    {
        var gateway = new FakeSharePointGateway();
        AddCustomerSiteLists(gateway, CustomerSiteUrl(1));
        await using var context = Context(gateway, CustomerSiteUrl(1));

        await context.ProjectRequests.ToListAsync();

        var resolve = Assert.Single(gateway.ResolveRequests);
        Assert.Equal(new Uri(CustomerSiteUrl(1)), resolve.Site);
        Assert.Equal(["Lists/ProjectRequests", "Lists/Tasks"], resolve.Lists.Select(l => l.Value).Order());
    }

    [Fact]
    public async Task Later_queries_on_a_Site_resolve_no_Lists()
    {
        var gateway = new FakeSharePointGateway();
        AddCustomerSiteLists(gateway, CustomerSiteUrl(1));
        await using var context = Context(gateway, CustomerSiteUrl(1));

        await context.ProjectRequests.ToListAsync();
        await context.Tasks.ToListAsync();
        await context.ProjectRequests.ToListAsync();

        Assert.Single(gateway.ResolveRequests);
        Assert.Equal(3, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task List_Contexts_share_the_cache_and_disposing_one_does_not_clear_it()
    {
        var gateway = new FakeSharePointGateway();
        AddCustomerSiteLists(gateway, CustomerSiteUrl(1));

        await using (var first = Context(gateway, CustomerSiteUrl(1)))
        {
            await first.ProjectRequests.ToListAsync();
        }

        await using var second = Context(gateway, CustomerSiteUrl(1));
        await second.ProjectRequests.ToListAsync();

        Assert.Single(gateway.ResolveRequests);
        Assert.Single(gateway.SchemaRequests);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task List_Contexts_with_their_own_gateway_instances_share_the_cache()
    {
        var gateway = new FakeSharePointGateway();
        AddCustomerSiteLists(gateway, CustomerSiteUrl(1));
        AddCustomerSiteLists(gateway, CustomerSiteUrl(2));

        await using (var first = Context(gateway, CustomerSiteUrl(1)))
        {
            await first.ProjectRequests.ToListAsync();
        }

        await using (var second = Context(gateway.ForAnotherListContext(), CustomerSiteUrl(1)))
        {
            await second.ProjectRequests.ToListAsync();
        }

        await using (var third = Context(gateway.ForAnotherListContext(), CustomerSiteUrl(2)))
        {
            await third.ProjectRequests.ToListAsync();
        }

        Assert.Equal([CustomerSiteUrl(1), CustomerSiteUrl(2)], gateway.ResolveRequests.Select(r => r.Site.ToString()));
        Assert.Equal([CustomerSiteUrl(1), CustomerSiteUrl(2)], gateway.SchemaRequests.Select(r => r.Site.ToString()));
    }

    [Fact]
    public async Task List_Contexts_of_different_classes_share_the_cache()
    {
        var gateway = Portal.Fake(1);
        await using var portal = Portal.Context(gateway);
        await using var portfolio = Context(gateway.ForAnotherListContext(), CustomerSiteUrl(1));

        await portal.ProjectRequests.ToListAsync();
        await portfolio.ProjectRequests.ToListAsync();

        Assert.Single(gateway.SchemaRequests);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task A_List_missing_from_the_Site_fails_only_when_queried_naming_the_List_and_Site()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl(1), "Lists/ProjectRequests").Column("Title", FieldType.Text);
        await using var context = Context(gateway, CustomerSiteUrl(1));

        await context.ProjectRequests.ToListAsync();
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Tasks.ToListAsync());

        Assert.Contains("Lists/Tasks", error.Message);
        Assert.Contains(CustomerSiteUrl(1), error.Message);
        Assert.Contains("CustomerSite", error.Message);
    }

    [Fact]
    public async Task A_List_provisioned_after_a_query_found_it_missing_is_found_by_the_next_query()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl(1), "Lists/ProjectRequests").Column("Title", FieldType.Text);
        await using var context = Context(gateway, CustomerSiteUrl(1));
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.Tasks.ToListAsync());

        gateway.AddList(CustomerSiteUrl(1), "Lists/Tasks").Column("Title", FieldType.Text).Row(4, ("Title", "B"));
        var tasks = await context.Tasks.ToListAsync();

        Assert.Equal(4, Assert.Single(tasks).Id);
    }

    [Fact]
    public async Task A_List_missing_when_its_Site_was_first_resolved_is_found_once_provisioned()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl(1), "Lists/ProjectRequests").Column("Title", FieldType.Text);
        await using var context = Context(gateway, CustomerSiteUrl(1));
        await context.ProjectRequests.ToListAsync();

        gateway.AddList(CustomerSiteUrl(1), "Lists/Tasks").Column("Title", FieldType.Text).Row(4, ("Title", "B"));
        var tasks = await context.Tasks.ToListAsync();

        Assert.Equal(4, Assert.Single(tasks).Id);
    }

    /// <summary>What the cache shares is read over the connections of the List Context that asked first, which may be gone since.</summary>
    [Fact]
    public async Task A_query_cancelled_before_it_starts_leaves_nothing_the_next_List_Context_trips_over()
    {
        var gateway = Portal.Fake(1);
        await using (var given = Portal.Context(gateway.ForAnotherListContext()))
        {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => given.Customers.ToListAsync(new CancellationToken(canceled: true)));
        }

        await using var next = Portal.Context(gateway.ForAnotherListContext());

        Assert.Equal("Contoso", Assert.Single(await next.Customers.ToListAsync()).Title);
    }

    /// <summary>On the other Site one after the other is refused, whether both Sites are new or what was kept of them has just become too old.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_query_and_a_save_neither_fail_nor_wait_because_others_are_refused_on_another_Site(bool wereReadBefore)
    {
        var gateway = Portal.Fake(1, 2);
        var clock = new FakeTimeProvider();
        if (wereReadBefore)
        {
            await ReadAsync(1);
            await ReadAsync(2);
            clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        }

        var (first, second) = (new TaskCompletionSource(), new TaskCompletionSource());
        Task[] refused = [ReadAsync(1, first.Task), ReadAsync(1, second.Task)];
        var query = ReadAsync(2);
        var save = SaveAsync();
        first.SetException(new HttpRequestException("Access denied to Site 1."));

        Assert.Equal("Request 2", Assert.Single(await query.WaitAsync(TimeSpan.FromSeconds(60))).Title);
        Assert.Equal(1, await save.WaitAsync(TimeSpan.FromSeconds(60)));

        second.SetException(new HttpRequestException("Access denied to Site 1."));
        await Assert.ThrowsAsync<HttpRequestException>(() => refused[0]);
        await Assert.ThrowsAsync<HttpRequestException>(() => refused[1]);

        async Task<List<ProjectRequest>> ReadAsync(int customerSite, Task? schemaAfter = null)
        {
            var own = gateway.ForAnotherListContext();
            own.LoadsSchemaAfter = schemaAfter;
            await using var context = Portal.Context(own, customerSite, clock);
            return await context.ProjectRequests.ToListAsync();
        }

        async Task<int> SaveAsync()
        {
            await using var context = Portal.Context(gateway.ForAnotherListContext(), customerSite: 2, clock);
            context.ProjectRequests.Add(new ProjectRequest { Title = "Added" }, r => r.Title);
            return await context.SaveChangesAsync();
        }
    }

    /// <summary>To a user who may not see a List, SharePoint says that there is none.</summary>
    [Fact]
    public async Task A_query_does_not_miss_a_List_because_the_one_that_resolves_it_for_both_may_not_see_it()
    {
        var gateway = Portal.Fake(1);
        var answer = new TaskCompletionSource();
        var hidden = gateway.ForAnotherListContext();
        hidden.HiddenList = "Lists/Customers";
        hidden.ResolvesListsAfter = answer.Task;
        await using var ann = Portal.Context(hidden);
        await using var bo = Portal.Context(gateway.ForAnotherListContext());
        var failing = ann.Customers.ToListAsync();
        var waiting = bo.Customers.ToListAsync();

        answer.SetResult();

        Assert.Contains("does not exist", (await Assert.ThrowsAsync<InvalidOperationException>(() => failing)).Message);
        Assert.Equal("Contoso", Assert.Single(await waiting).Title);
    }

    [Fact]
    public async Task A_query_does_not_fail_because_the_List_Context_reading_the_shared_schema_was_disposed()
    {
        var gateway = Portal.Fake(1);
        var answer = new TaskCompletionSource();
        var slow = gateway.ForAnotherListContext();
        slow.LoadsSchemaAfter = answer.Task;
        var disposed = Portal.Context(slow);
        using var cancellation = new CancellationTokenSource();
        var givenUp = disposed.Customers.ToListAsync(cancellation.Token);
        await using var context = Portal.Context(gateway.ForAnotherListContext());
        var waiting = context.Customers.ToListAsync();

        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => givenUp);
        await disposed.DisposeAsync();
        answer.SetResult();

        Assert.Equal("Contoso", Assert.Single(await waiting).Title);
    }

    /// <summary>SharePoint may have failed for everybody, and then hundreds would send requests at once.</summary>
    [Fact]
    public async Task When_the_schema_could_not_be_read_for_one_all_who_wait_share_the_second_answer()
    {
        var gateway = Portal.Fake(1);
        var answer = new TaskCompletionSource();
        var refused = gateway.ForAnotherListContext();
        refused.LoadsSchemaAfter = answer.Task;
        refused.FailNextSchema = true;
        await using var ann = Portal.Context(refused);
        var failing = ann.Customers.ToListAsync();
        var contexts = Enumerable.Range(0, 10).Select(_ => Portal.Context(gateway.ForAnotherListContext())).ToList();
        var waiting = contexts.Select(context => context.Customers.ToListAsync()).ToList();

        answer.SetResult();

        await Assert.ThrowsAsync<HttpRequestException>(() => failing);
        Assert.All(await Task.WhenAll(waiting), found => Assert.Equal("Contoso", Assert.Single(found).Title));
        Assert.Equal(2, gateway.SchemaRequests.Count());
        foreach (var context in contexts)
        {
            await context.DisposeAsync();
        }
    }

    [Fact]
    public async Task A_failed_resolution_is_not_cached()
    {
        var gateway = new FakeSharePointGateway();
        AddCustomerSiteLists(gateway, CustomerSiteUrl(1));
        gateway.FailNextResolve = true;
        await using var context = Context(gateway, CustomerSiteUrl(1));
        await Assert.ThrowsAsync<HttpRequestException>(() => context.ProjectRequests.ToListAsync());

        var requests = await context.ProjectRequests.ToListAsync();

        Assert.Single(requests);
        Assert.Equal(2, gateway.ResolveRequests.Count());
    }

    private static string CustomerSiteUrl(int number) => $"https://contoso.sharepoint.com/sites/customer-{number}";

    private static void AddCustomerSiteLists(FakeSharePointGateway gateway, string siteUrl)
    {
        gateway.AddList(siteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Row(1, ("Title", "A"));
        gateway.AddList(siteUrl, "Lists/Tasks")
            .Column("Title", FieldType.Text)
            .Row(1, ("Title", "B"));
    }

    private static PortfolioContext Context(FakeSharePointGateway gateway, string customerSiteUrl, TimeProvider? clock = null) =>
        new(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(customerSiteUrl))
            .UseGateway(gateway)
            .UseClock(clock ?? TimeProvider.System));

    public sealed class Request
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class ProjectTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    private sealed class PortfolioContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Request> ProjectRequests { get; set; } = null!;

        public ListSet<ProjectTask> Tasks { get; set; } = null!;

        public ListSet<Customer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Request>().ToList("Lists/ProjectRequests").InSiteRole("CustomerSite");
            model.Entity<ProjectTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Hub");
        }
    }
}
