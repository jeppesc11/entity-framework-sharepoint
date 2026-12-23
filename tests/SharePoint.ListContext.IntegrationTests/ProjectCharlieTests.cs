using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The library end to end against Project Charlie's benchmark Lists on a real tenant, through the real PnP.Core
/// gateway. Results are checked against the same data fetched another way, since the Lists' contents are not fixed.
/// </summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class ProjectCharlieTests(ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output);

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task The_model_matches_both_benchmark_sets()
    {
        await using var small = _tenant.Charlie<Small>();
        await using var large = _tenant.Charlie<Large>();

        await small.ValidateModelAsync();
        await large.ValidateModelAsync();
    }

    [TenantFact]
    public async Task List_Contexts_opened_concurrently_on_one_Site_each_read_the_whole_List()
    {
        // The PnPContexts of every List Context after the first on a Site are cloned from one template.
        var contexts = Enumerable.Range(0, 4).Select(_ => _tenant.Charlie<Small>()).ToList();
        try
        {
            var results = await Task.WhenAll(contexts.Select(c => c.Customers.ToListAsync()));

            Assert.All(results, customers => Assert.Equal(51, customers.Count));
            Assert.All(results, customers => Assert.Equal(
                results[0].Select(c => (c.Id, c.CustomerName)).OrderBy(c => c.Id),
                customers.Select(c => (c.Id, c.CustomerName)).OrderBy(c => c.Id)));
        }
        finally
        {
            foreach (var context in contexts)
            {
                await context.DisposeAsync();
            }
        }
    }

    [TenantFact]
    public async Task A_List_Context_keeps_working_after_another_on_the_same_Site_is_disposed()
    {
        await using var survivor = _tenant.Charlie<Small>();
        await using (var disposed = _tenant.Charlie<Small>())
        {
            Assert.Equal(51, (await disposed.Customers.ToListAsync()).Count);
        }

        Assert.Equal(51, (await survivor.Customers.ToListAsync()).Count);
        await using var later = _tenant.Charlie<Small>();
        Assert.Equal(51, (await later.Customers.ToListAsync()).Count);
    }

    [TenantFact]
    public async Task A_List_Context_in_a_new_scope_works_after_an_earlier_scope_on_the_Site_is_disposed()
    {
        // The template a later List Context is cloned from may have been opened through an earlier scope's factory.
        await using (var first = _tenant.Scope())
        {
            var charlie = first.ServiceProvider.GetRequiredService<CharlieContext<Small>>();
            Assert.Equal(51, (await charlie.Customers.ToListAsync()).Count);
        }

        await using var second = _tenant.Scope();
        var later = second.ServiceProvider.GetRequiredService<CharlieContext<Small>>();
        Assert.Equal(51, (await later.Customers.ToListAsync()).Count);
    }

    [TenantFact]
    public async Task A_List_is_read_with_its_mapped_columns()
    {
        await using var charlie = _tenant.Charlie<Small>();

        var customers = await charlie.Customers.ToListAsync();

        Assert.Equal(51, customers.Count);
        Assert.Equal(customers.Count, customers.Select(c => c.Id).Distinct().Count());
        Assert.All(customers, c => Assert.False(string.IsNullOrEmpty(c.CustomerName)));
    }

    [TenantFact]
    public async Task Including_a_lookup_fills_the_navigation_with_the_referenced_item()
    {
        await using var charlie = _tenant.Charlie<Small>();
        var customers = (await charlie.Customers.ToListAsync()).ToDictionary(c => c.Id);

        var orders = await charlie.Orders.Include(o => o.Customer).Take(200).ToListAsync();

        Assert.Equal(200, orders.Count);
        Assert.Contains(orders, o => o.Customer is not null);
        Assert.All(orders, o =>
        {
            Assert.Equal(o.CustomerId, o.Customer?.Id);
            if (o.Customer is { } customer)
            {
                Assert.Equal(customers[customer.Id].CustomerName, customer.CustomerName);
                Assert.Equal(customers[customer.Id].CustomerNo, customer.CustomerNo);
                Assert.Equal(customers[customer.Id].Title, customer.Title);
            }
        });
        // Identity resolution: one instance per Customer.
        Assert.All(orders.Where(o => o.Customer is not null).GroupBy(o => o.CustomerId),
            g => Assert.Single(g.Select(o => o.Customer).Distinct()));
    }

    [TenantFact]
    public async Task A_three_hop_chain_runs_as_one_Server_Join()
    {
        await using var charlie = _tenant.Charlie<Small>();
        var query = charlie.Main
            .Include(m => m.OrderTask).ThenInclude(t => t!.Order).ThenInclude(o => o!.Customer)
            .Take(100);

        var plan = await query.ToQueryPlanAsync();
        output.WriteLine(plan.ToString());
        Assert.Equal(3, plan.Steps[0].ServerJoins.Count);

        var main = await query.ToListAsync();

        // It is one request, and one more for each List with items that lead no further, which are asked what their lookup holds.
        var requests = 1 + (main.Exists(m => m.OrderTask is { Order: null }) ? 1 : 0) + (main.Exists(m => m.OrderTask?.Order is { Customer: null }) ? 1 : 0);
        Assert.Matches($@"Requests sent: {requests}\b", ((Xunit.Sdk.TestOutputHelper)output).Output);

        Assert.Equal(100, main.Count);
        var taskIds = main.Where(m => m.OrderTaskId is not null).Select(m => m.OrderTaskId!.Value).Distinct().ToList();
        var tasks = (await charlie.OrderTasks.Where(t => taskIds.Contains(t.Id)).ToListAsync()).ToDictionary(t => t.Id);
        var orderIds = tasks.Values.Where(t => t.OrderId is not null).Select(t => t.OrderId!.Value).Distinct().ToList();
        var orders = (await charlie.Orders.Where(o => orderIds.Contains(o.Id)).ToListAsync()).ToDictionary(o => o.Id);
        var customers = (await charlie.Customers.ToListAsync()).ToDictionary(c => c.Id);

        Assert.Contains(main, m => m.OrderTask?.Order?.Customer is not null);
        Assert.All(main, m =>
        {
            Assert.Equal(m.OrderTaskId, m.OrderTask?.Id);
            if (m.OrderTask is not { } task)
            {
                return;
            }

            Assert.Equal(tasks[task.Id].Title, task.Title);
            Assert.Equal(tasks[task.Id].OrderId, task.Order?.Id);
            if (task.Order is not { } order)
            {
                return;
            }

            Assert.Equal(orders[order.Id].Title, order.Title);
            Assert.Equal(orders[order.Id].CustomerId, order.Customer?.Id);
            if (order.Customer is { } customer)
            {
                Assert.Equal(customers[customer.Id].CustomerName, customer.CustomerName);
            }
        });
    }

    [TenantFact]
    public async Task A_filter_on_a_related_Text_column_runs_inside_the_Server_Join()
    {
        await using var charlie = _tenant.Charlie<Small>();
        var customer = (await charlie.Customers.ToListAsync()).First(c => c.CustomerName is not null);

        var byName = await charlie.Orders.Where(o => o.Customer!.CustomerName == customer.CustomerName).ToListAsync();
        var byId = await charlie.Orders.Where(o => o.CustomerId == customer.Id).ToListAsync();

        Assert.NotEmpty(byId);
        Assert.Equal(byId.Select(o => o.Id).Order(), byName.Select(o => o.Id).Order());
    }

    [TenantFact]
    public async Task A_query_follows_paging_to_the_end_of_the_List()
    {
        await using var charlie = _tenant.Charlie<Small>();

        var main = await charlie.Main.ToListAsync();

        Assert.Equal(1000, main.Count);
        Assert.Equal(1000, main.Select(m => m.Id).Distinct().Count());
    }

    [TenantFact]
    public async Task Streaming_a_List_past_the_threshold_yields_every_item()
    {
        await using var charlie = _tenant.Charlie<Large>();

        var count = 0;
        await foreach (var _ in charlie.Main.AsAsyncEnumerable())
        {
            count++;
        }

        Assert.Equal(10000, count);
    }

    [TenantFact]
    public async Task A_filter_on_an_indexed_lookup_id_works_past_the_threshold()
    {
        await using var charlie = _tenant.Charlie<Large>();
        var customer = (await charlie.Customers.Take(1).ToListAsync()).Single();

        var orders = await charlie.Orders.Where(o => o.CustomerId == customer.Id).ToListAsync();

        Assert.NotEmpty(orders);
        Assert.All(orders, o => Assert.Equal(customer.Id, o.CustomerId));
    }

    [TenantFact]
    public async Task Items_are_found_by_id_past_the_threshold_one_at_a_time_and_many_in_one_query()
    {
        await using var charlie = _tenant.Charlie<Large>();
        var titles = (await charlie.Orders.Select(o => new { o.Id, o.Title }).ToListAsync()).ToDictionary(o => o.Id, o => o.Title);
        var last = titles.Keys.Max();

        Assert.Equal(titles[last], (await charlie.Orders.FindAsync(last))?.Title);
        Assert.Null(await charlie.Orders.FindAsync(last + 1));

        // Every ninth of 10,000: more than the 500 values one In takes, spread over the List. An id no item has is left out.
        var ids = titles.Keys.Where(id => id % 9 == 0).ToList();
        var asked = ids.Append(last + 1).Reverse().ToList();
        Assert.True(ids.Count > 1000);
        var found = await charlie.Orders.Where(o => asked.Contains(o.Id)).ToListAsync();
        Assert.Equal(ids.Order(), found.Select(o => o.Id)); // In the order of one query: by id.
        Assert.All(found, o => Assert.Equal(titles[o.Id], o.Title));

        var some = await charlie.Orders.Where(o => asked.Contains(o.Id)).Take(700).ToListAsync();
        Assert.Equal(ids.Order().Take(700), some.Select(o => o.Id));
        var ordered = await charlie.Orders.Where(o => asked.Contains(o.Id)).OrderByDescending(o => o.Id).ToListAsync();
        Assert.Equal(ids.OrderDescending(), ordered.Select(o => o.Id));
    }

    [TenantFact]
    public async Task Queries_started_at_the_same_time_on_one_List_each_get_their_own_items()
    {
        // They once shared the items PnP.Core keeps on its list, and about one in thirty failed.
        await using var charlie = _tenant.Charlie<Large>();
        var orders = (await charlie.Orders.ToListAsync()).ToDictionary(o => o.Id, o => (o.Title, o.CustomerId));
        var random = new Random(48);

        for (var round = 0; round < 40; round++)
        {
            var asked = Enumerable.Range(0, 4).Select(_ => orders.Keys.OrderBy(_ => random.Next()).Take(100).ToList()).ToList();
            var found = await Task.WhenAll(asked.Select(ids => charlie.Orders.Where(o => ids.Contains(o.Id)).ToListAsync()));

            Assert.All(asked.Zip(found), pair => Assert.Equal(
                pair.First.Order().Select(id => (id, orders[id].Title, orders[id].CustomerId)),
                pair.Second.OrderBy(o => o.Id).Select(o => (o.Id, o.Title, o.CustomerId))));
        }
    }

    [TenantFact]
    public async Task Contains_on_lookup_ids_matches_past_the_threshold()
    {
        // SharePoint answers an In of Value Type="Lookup" with nothing on a List past the threshold; ids go as Integer.
        // C-BROAD is left out: it holds 5,000 orders, and an In matching more than 5,000 items is refused even on an
        // indexed column, with or without incremental results (seen 2026-12-21).
        await using var charlie = _tenant.Charlie<Large>();
        var customers = (await charlie.Customers.Where(c => c.CustomerNo != "C-BROAD").Take(3).ToListAsync()).Select(c => (int?)c.Id).ToList();
        var expected = new List<int>();
        foreach (var id in customers)
        {
            expected.AddRange((await charlie.Orders.Where(o => o.CustomerId == id).ToListAsync()).Select(o => o.Id));
        }

        var orders = await charlie.Orders.Where(o => customers.Contains(o.CustomerId)).ToListAsync();

        Assert.NotEmpty(expected);
        Assert.Equal(expected.Order(), orders.Select(o => o.Id).Order());
    }

    [TenantFact]
    public async Task A_filter_on_an_indexed_column_and_a_projected_column_runs_past_the_threshold()
    {
        // Needs Title indexed on BgOrders (done on 2026-12-21). The indexed column narrows the scan, so SharePoint
        // accepts the projected field beside it in an And.
        await using var charlie = _tenant.Charlie<Large>();
        var order = (await charlie.Orders.Include(o => o.Customer).Where(o => o.Title == "Order 00001").ToListAsync()).Single();
        var customerNo = order.Customer!.CustomerNo;

        var match = await charlie.Orders
            .Include(o => o.Customer)
            .Where(o => o.Title == "Order 00001" && o.Customer!.CustomerNo == customerNo)
            .AllowIncrementalResults()
            .ToListAsync();
        var none = await charlie.Orders
            .Include(o => o.Customer)
            .Where(o => o.Title == "Order 00001" && o.Customer!.CustomerNo == "no such customer")
            .ToListAsync();

        Assert.Equal(order.Id, Assert.Single(match).Id);
        Assert.Empty(none);
    }

    [TenantFact]
    public async Task Filters_on_an_empty_lookup_run_past_the_threshold_and_those_on_no_item_beside_an_indexed_column()
    {
        // Every order has a customer that is there. The lookup and, since 2026-12-21, Title are indexed.
        await using var charlie = _tenant.Charlie<Large>();

        Assert.Empty(await charlie.Orders.Where(o => o.CustomerId == null).ToListAsync());
        Assert.Empty(await charlie.Orders.Where(o => o.Title == "Order 00001" && o.Customer == null).ToListAsync());
        Assert.Single(await charlie.Orders.Where(o => o.Title == "Order 00001" && o.Customer != null).ToListAsync());
        await Assert.ThrowsAsync<ListViewThresholdException>(() => charlie.Orders.Where(o => o.Customer == null).ToListAsync());
    }

    [TenantFact]
    public async Task A_Select_reads_only_the_related_columns_it_names_past_the_threshold()
    {
        // Needs Title indexed on BgOrders, like the test above. Order 00000 belongs to C-BROAD.
        await using var charlie = _tenant.Charlie<Large>();

        var rows = await charlie.Orders
            .Where(o => o.Title == "Order 00000" && o.Customer!.CustomerNo == "C-BROAD")
            .Select(o => new { o.Id, o.Title, o.Customer!.CustomerName })
            .AllowIncrementalResults()
            .ToListAsync();

        var row = Assert.Single(rows);
        Assert.Equal(("Order 00000", "Broad Industries"), (row.Title, row.CustomerName));
    }

    [TenantFact]
    public async Task A_Select_into_the_Entity_types_fills_only_the_members_it_names()
    {
        await using var charlie = _tenant.Charlie<Large>();

        var orders = await charlie.Orders
            .Where(o => o.Title == "Order 00000" && o.Customer!.CustomerNo == "C-BROAD")
            .Select(o => new Order<Large>
            {
                Id = o.Id,
                Title = o.Title,
                Customer = new Customer<Large> { CustomerName = o.Customer!.CustomerName },
            })
            .AllowIncrementalResults()
            .ToListAsync();

        var order = Assert.Single(orders);
        Assert.Equal(("Order 00000", "Broad Industries"), (order.Title, order.Customer!.CustomerName));
        Assert.Null(order.Customer.CustomerNo);
        Assert.Null(order.CustomerId);
    }

    [TenantFact]
    public async Task A_filter_on_a_projected_column_is_refused_past_the_threshold_even_with_incremental_results()
    {
        // Checked on 2026-12-21 with classic CSOM as well (ProjectCharlie, BgOrderTasks over two joins, RowLimit or
        // none): SharePoint refuses a Where on a projected field of a List past the threshold whatever the flag says.
        // If this starts passing, SharePoint has changed, and filters on related columns become usable past 5,000.
        await using var charlie = _tenant.Charlie<Large>();
        var customer = (await charlie.Customers.Take(1).ToListAsync()).Single();

        var without = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => charlie.Orders.Where(o => o.Customer!.CustomerName == customer.CustomerName).ToListAsync());
        var with = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => charlie.Orders
                .Where(o => o.Customer!.CustomerName == customer.CustomerName)
                .AllowIncrementalResults()
                .ToListAsync());

        output.WriteLine(without.Message);
        output.WriteLine(with.Message);
    }

    [TenantFact]
    public async Task A_filter_on_a_column_that_is_not_indexed_fails_past_the_threshold_even_with_incremental_results()
    {
        // The flag lifts the threshold for no query that was tried: ListViewThresholdException says what SharePoint takes.
        await using var charlie = _tenant.Charlie<Large>();

        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => charlie.OrderTasks.Where(t => t.Title == "no such task").AllowIncrementalResults().ToListAsync());

        output.WriteLine(error.Message);
        Assert.Contains("indexed", error.Message);
    }

    [TenantFact]
    public async Task A_projection_through_a_lookup_reads_the_related_column()
    {
        await using var charlie = _tenant.Charlie<Small>();
        var customers = (await charlie.Customers.ToListAsync()).ToDictionary(c => c.Id);

        var rows = await charlie.Orders
            .Select(o => new { o.Id, o.Title, o.CustomerId, Name = o.Customer!.CustomerName })
            .Take(50)
            .ToListAsync();

        Assert.Equal(50, rows.Count);
        Assert.All(rows.Where(r => r.CustomerId is not null),
            r => Assert.Equal(customers[r.CustomerId!.Value].CustomerName, r.Name));
    }
}
