namespace SharePoint.Lists.Tests;

public sealed class SiteConnectionTests
{
    [Fact]
    public async Task A_query_connects_only_to_the_Site_it_touches()
    {
        var gateway = Portal.Fake(1);
        await using var context = Portal.Context(gateway);

        await context.ProjectRequests.ToListAsync();

        var connection = Assert.Single(gateway.Connections);
        Assert.Equal(new Uri(Portal.CustomerSiteUrl(1)), connection.Site);
    }

    [Fact]
    public async Task A_List_Context_connects_to_each_Site_at_most_once()
    {
        var gateway = Portal.Fake(1);
        await using var context = Portal.Context(gateway);

        await context.ProjectRequests.ToListAsync();
        await context.ProjectRequests.FirstAsync();
        await context.Customers.ToListAsync();
        await context.Customers.ToListAsync();

        Assert.Equal(
            [new Uri(Portal.CustomerSiteUrl(1)), new Uri(Portal.HubUrl)],
            gateway.Connections.Select(c => c.Site));
    }

    [Fact]
    public async Task Building_a_query_does_not_connect_nor_does_inspecting_one_on_one_List_unless_its_order_or_a_text_that_it_filters_by_takes_the_columns_of_the_List()
    {
        var gateway = Portal.Fake(1);
        await using var context = Portal.Context(gateway);

        await context.ProjectRequests.Where(r => r.Id > 7).OrderBy(r => r.Id).ToQueryPlanAsync();
        context.Customers.OrderBy(c => c.Title).AsAsyncEnumerable();

        Assert.Empty(gateway.Connections);

        await context.ProjectRequests.OrderBy(r => r.Title).ToQueryPlanAsync(); // Whether SharePoint refuses it on a large List goes by the index of the column.

        Assert.Single(gateway.Connections);

        await context.Customers.Where(c => c.Title == "A").ToQueryPlanAsync(); // A formula may give the text, and then a number too.

        Assert.Equal(2, gateway.Connections.Count);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Disposing_the_List_Context_disposes_every_connection_it_opened_once()
    {
        var gateway = Portal.Fake(1);
        var context = Portal.Context(gateway);
        await context.ProjectRequests.ToListAsync();
        await context.Customers.ToListAsync();

        await context.DisposeAsync();
        context.Dispose();

        Assert.Equal(2, gateway.Connections.Count);
        Assert.All(gateway.Connections, c => Assert.Equal(1, c.DisposeCount));
    }

    [Fact]
    public async Task A_disposed_List_Context_cannot_query()
    {
        var gateway = Portal.Fake(1);
        var context = Portal.Context(gateway);
        context.Dispose();

        await Assert.ThrowsAsync<ObjectDisposedException>(() => context.Customers.ToListAsync());
        Assert.Empty(gateway.Connections);
    }

    [Fact]
    public async Task Each_List_Context_has_its_own_connection_to_a_shared_Site()
    {
        var gateway = Portal.Fake(1, 2);
        await using var first = Portal.Context(gateway, customerSite: 1);
        await using (var second = Portal.Context(gateway.ForAnotherListContext(), customerSite: 2))
        {
            await first.Customers.ToListAsync();
            await second.Customers.ToListAsync();
        }

        Assert.Equal(2, gateway.Connections.Count(c => c.Site == new Uri(Portal.HubUrl)));
        Assert.Single(gateway.Connections, c => c.Disposed);
        Assert.Equal("Contoso", Assert.Single(await first.Customers.ToListAsync()).Title);
    }

    [Fact]
    public async Task A_query_cancelled_while_its_Site_opens_stops_waiting_and_leaves_the_connection_to_the_others()
    {
        var gateway = await FakeWithKnownSchemas();
        var opened = new TaskCompletionSource();
        gateway.OpensAfter = opened.Task;
        await using var context = Portal.Context(gateway);
        using var cancellation = new CancellationTokenSource();

        var cancelled = context.Customers.ToListAsync(cancellation.Token);
        var other = context.Customers.ToListAsync();
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled.WaitAsync(TimeSpan.FromSeconds(60)));
        opened.SetResult();

        Assert.Equal("Contoso", Assert.Single(await other).Title);
        Assert.Single(gateway.Connections, c => !c.Disposed);
    }

    [Fact]
    public async Task A_query_cancelled_before_it_starts_opens_no_Site()
    {
        var gateway = await FakeWithKnownSchemas();
        await using var context = Portal.Context(gateway);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.Customers.ToListAsync(new CancellationToken(canceled: true)));

        Assert.DoesNotContain(gateway.Connections, c => !c.Disposed);
    }

    [Fact]
    public async Task Disposing_a_List_Context_whose_only_query_was_cancelled_before_it_started_opens_no_Site()
    {
        var gateway = await FakeWithKnownSchemas();
        var opened = gateway.Connections.Count;

        await using (var context = Portal.Context(gateway))
        {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.Customers.ToListAsync(new CancellationToken(canceled: true)));
        }

        Assert.Equal(opened, gateway.Connections.Count);
    }

    [Fact]
    public async Task Disposing_the_List_Context_while_a_Site_opens_disposes_the_connection_once_it_is_open()
    {
        var gateway = await FakeWithKnownSchemas();
        var opened = new TaskCompletionSource();
        gateway.OpensAfter = opened.Task;
        var context = Portal.Context(gateway);
        using var cancellation = new CancellationTokenSource();
        var cancelled = context.Customers.ToListAsync(cancellation.Token);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled.WaitAsync(TimeSpan.FromSeconds(60)));

        await context.DisposeAsync();
        var opening = Assert.Single(gateway.Connections, c => !c.Disposed);
        opened.SetResult();

        await opening.Disposal.WaitAsync(TimeSpan.FromSeconds(60));
        Assert.Equal(1, opening.DisposeCount);
    }

    /// <summary>The gateway hands on what a connection has opened, so nobody may be using it any more.</summary>
    [Fact]
    public async Task Disposing_the_List_Context_while_a_request_is_under_way_disposes_the_connection_once_that_is_answered()
    {
        var gateway = await FakeWithKnownSchemas();
        var answered = new TaskCompletionSource();
        gateway.AnswersQueriesAfter = answered.Task;
        var context = Portal.Context(gateway);
        var query = context.Customers.ToListAsync();

        await context.DisposeAsync();
        var connection = Assert.Single(gateway.Connections, c => !c.Disposed);
        answered.SetResult();

        Assert.Equal("Contoso", Assert.Single(await query).Title);
        await connection.Disposal.WaitAsync(TimeSpan.FromSeconds(60));
        Assert.Equal(1, connection.DisposeCount);
    }

    [Fact]
    public async Task Disposing_the_List_Context_after_its_query_was_cancelled_disposes_the_connection_once_that_is_answered()
    {
        var gateway = await FakeWithKnownSchemas();
        var answered = new TaskCompletionSource();
        gateway.AnswersQueriesAfter = answered.Task;
        var context = Portal.Context(gateway);
        using var cancellation = new CancellationTokenSource();
        var cancelled = context.Customers.ToListAsync(cancellation.Token);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled.WaitAsync(TimeSpan.FromSeconds(60)));

        await context.DisposeAsync();
        var connection = Assert.Single(gateway.Connections, c => !c.Disposed);
        answered.SetResult();

        await connection.Disposal.WaitAsync(TimeSpan.FromSeconds(60));
        Assert.Equal(1, connection.DisposeCount);
    }

    /// <summary>
    /// A fake whose Lists' schemas an earlier List Context has read, so that a query connects for its own request alone rather than
    /// to read a schema, which every query on the List waits for and none can cancel.
    /// </summary>
    private static async Task<FakeSharePointGateway> FakeWithKnownSchemas()
    {
        var gateway = Portal.Fake(1);
        await using var earlier = Portal.Context(gateway.ForAnotherListContext());
        await earlier.Customers.ToListAsync();
        return gateway;
    }

    [Fact]
    public async Task A_failed_connection_is_retried_by_the_next_query()
    {
        var gateway = Portal.Fake(1);
        gateway.FailNextConnect = true;
        await using var context = Portal.Context(gateway);

        await Assert.ThrowsAsync<HttpRequestException>(() => context.Customers.ToListAsync());
        var customer = Assert.Single(await context.Customers.ToListAsync());

        Assert.Equal("Contoso", customer.Title);
        Assert.Single(gateway.Connections);
    }
}
