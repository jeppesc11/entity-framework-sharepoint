using System.Collections.Concurrent;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;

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
    public async Task The_next_List_Context_on_a_Site_sends_nothing_but_its_queries()
    {
        var sent = new SentRequests();
        await using var tenant = new Tenant(output, services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new Counting(sent)));

        Assert.Equal((51, 4), await ReadAsync()); // It opens the Site with two requests, and finds and loads its Lists with one.
        Assert.Equal((51, 1), await ReadAsync());
        Assert.Equal((51, 1), await ReadAsync());

        async Task<(int Customers, int Requests)> ReadAsync()
        {
            var before = sent.Count;
            await using var charlie = tenant.Charlie<Small>();
            return ((await charlie.Customers.ToListAsync()).Count, sent.Count - before);
        }
    }

    /// <summary>
    /// Microsoft writes so. If it does tell, PnP.Core waits by itself when little is left, for all tenants together, and the guide to signing in has to say so where it is about several of them.
    /// </summary>
    [TenantFact]
    public async Task No_answer_of_SharePoints_tells_how_much_is_left_of_what_it_allows()
    {
        var told = new ConcurrentBag<string>();
        await using var tenant = new Tenant(output, services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new ReadsHeaders("RateLimit", told)));
        await using var charlie = tenant.Charlie<Small>();

        Assert.Equal(51, (await charlie.Customers.ToListAsync()).Count);

        Assert.Empty(told);
    }

    [TenantFact]
    public async Task List_Contexts_that_follow_each_other_several_at_a_time_each_read_what_they_ask_for()
    {
        // Each takes over the connection of one that is done with it, and PnP.Core keeps what a query read on that.
        await using var charlie = _tenant.Charlie<Large>();
        var orders = (await charlie.Orders.ToListAsync()).ToDictionary(o => o.Id, o => (o.Title, o.CustomerId));

        await Parallel.ForEachAsync(Enumerable.Range(0, 200), new ParallelOptions { MaxDegreeOfParallelism = 8 }, async (seed, _) =>
        {
            var random = new Random(seed);
            var ids = orders.Keys.OrderBy(_ => random.Next()).Take(20).Order().ToList();
            await using var context = _tenant.Charlie<Large>();

            var found = await context.Orders.Where(o => ids.Contains(o.Id)).ToListAsync();

            Assert.Equal(ids.Select(id => (id, orders[id].Title, orders[id].CustomerId)), found.OrderBy(o => o.Id).Select(o => (o.Id, o.Title, o.CustomerId)));
        });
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
    public async Task A_filter_follows_several_lookups_in_one_request_also_past_the_threshold()
    {
        // No condition here is on an index but the last, so past the threshold SharePoint answers in parts.
        await using var small = _tenant.Charlie<Small>();
        await AssertFiltersAsync(small);
        await using var large = _tenant.Charlie<Large>();
        await AssertFiltersAsync(large);

        var one = await large.OrderTasks.Include(t => t.Order).ThenInclude(o => o!.Customer).Where(t => t.Order!.Customer!.CustomerNo != null).Take(1).SingleAsync();
        var number = one.Order!.Customer!.CustomerNo;
        var found = await large.OrderTasks.Where(t => t.OrderId == one.OrderId && t.Order!.Customer!.CustomerNo == number).WithoutIncrementalResults().ToListAsync();
        Assert.Contains(one.Id, found.Select(t => t.Id));
        Assert.Empty(await large.OrderTasks.Where(t => t.OrderId == one.OrderId && t.Order!.Customer!.CustomerNo == "none").WithoutIncrementalResults().ToListAsync());

        static async Task AssertFiltersAsync<TSet>(CharlieContext<TSet> charlie) where TSet : IBenchmarkSet
        {
            var tasks = await charlie.OrderTasks.Include(t => t.Order).ThenInclude(o => o!.Customer).ToListAsync();
            var main = await charlie.Main.Include(m => m.OrderTask).ThenInclude(t => t!.Order).ThenInclude(o => o!.Customer).ToListAsync();
            var number = tasks.First(t => t.Order?.Customer?.CustomerNo is not null).Order!.Customer!.CustomerNo!;
            var part = number[..^1];
            string?[] numbers = [number, "none"];

            await AssertFindsAsync(tasks.Where(t => t.Order?.Customer?.CustomerNo == number), charlie.OrderTasks.Where(t => t.Order!.Customer!.CustomerNo == number), t => t.Id);
            await AssertFindsAsync(tasks.Where(t => t.Order?.Customer?.CustomerNo != number), charlie.OrderTasks.Where(t => t.Order!.Customer!.CustomerNo != number), t => t.Id);
            await AssertFindsAsync(tasks.Where(t => t.Order?.Customer?.CustomerNo is null), charlie.OrderTasks.Where(t => t.Order!.Customer!.CustomerNo == null), t => t.Id);
            await AssertFindsAsync(
                tasks.Where(t => t.Order?.Customer?.CustomerNo?.StartsWith(part, StringComparison.OrdinalIgnoreCase) == true),
                charlie.OrderTasks.Where(t => t.Order!.Customer!.CustomerNo!.StartsWith(part)),
                t => t.Id);
            await AssertFindsAsync(
                tasks.Where(t => numbers.Contains(t.Order?.Customer?.CustomerNo ?? "")), charlie.OrderTasks.Where(t => numbers.Contains(t.Order!.Customer!.CustomerNo)), t => t.Id);
            await AssertFindsAsync(
                main.Where(m => m.OrderTask?.Order?.Customer?.CustomerNo == number || m.Id == 1),
                charlie.Main.Where(m => m.OrderTask!.Order!.Customer!.CustomerNo == number || m.Id == 1),
                m => m.Id);
        }

        static async Task AssertFindsAsync<TEntity>(IEnumerable<TEntity> due, IListQueryable<TEntity> query, Func<TEntity, int> id)
        {
            Assert.Single((await query.ToQueryPlanAsync()).Steps);
            Assert.Equal(due.Select(id).Order(), (await query.ToListAsync()).Select(id).Order());
        }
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

    /// <summary>An ordered query that names more than 500 related items itself, which the error for one that does not sends the developer to.</summary>
    [TenantTheory]
    [InlineData(501)]
    [InlineData(1000)]
    [InlineData(1500)]
    public async Task Many_related_items_named_by_the_filter_give_all_their_items_in_order_below_and_past_the_threshold(int many)
    {
        await AssertInOrderAsync<Small>();
        await AssertInOrderAsync<Large>();

        async Task AssertInOrderAsync<TSet>() where TSet : IBenchmarkSet
        {
            await using var charlie = _tenant.Charlie<TSet>();
            var tasks = await charlie.OrderTasks.ToListAsync();
            var byTitle = await charlie.Orders.OrderBy(o => o.Title).ToListAsync(); // In SharePoint's own order of texts.
            var existing = byTitle.Select(o => o.Id).ToHashSet();

            // By a lookup, with the items that lead to none too. The small Lists have 1,000 items, so some of 1,500 ids are of none there.
            var held = tasks.Select(t => t.OrderId).OfType<int>().Distinct().ToList();
            var ids = held.Concat(Enumerable.Range(1, existing.Max() + many).Except(held)).Take(many).ToList();
            var due = tasks.Where(t => t.OrderId is { } id && ids.Contains(id)).Select(t => t.Id).OrderDescending().ToList();
            var dueOrNone = tasks.Where(t => t.OrderId is not { } id || ids.Contains(id) || !existing.Contains(id)).Select(t => t.Id).OrderDescending().ToList();
            var byLookup = charlie.OrderTasks.Where(t => ids.Contains(t.OrderId!.Value)).OrderByDescending(t => t.Id);
            var orNone = charlie.OrderTasks.Where(t => ids.Contains(t.OrderId!.Value) || t.Order == null).OrderByDescending(t => t.Id);
            Assert.NotEmpty(due);
            Assert.Equal(due, (await byLookup.ToListAsync()).Select(t => t.Id));
            Assert.Equal(due.Take(100), (await byLookup.Take(100).ToListAsync()).Select(t => t.Id));
            Assert.Equal(dueOrNone, (await orNone.ToListAsync()).Select(t => t.Id));
            Assert.Equal(dueOrNone.Take(100), (await orNone.Take(100).ToListAsync()).Select(t => t.Id));

            // By a text, as across a relationship of one's own. Which of two orders with one title comes first is not said.
            var titles = byTitle.Select(o => o.Title).OfType<string>().Distinct().Concat(Enumerable.Range(1, many).Select(n => $"No order {n}")).Take(many).ToList();
            var named = byTitle.Where(o => o.Title is { } title && titles.Contains(title)).ToList();
            var byText = charlie.Orders.Where(o => titles.Contains(o.Title!)).OrderBy(o => o.Title);
            var found = await byText.ToListAsync();
            Assert.Equal(named.Select(o => o.Title), found.Select(o => o.Title));
            Assert.Equal(named.Select(o => o.Id).Order(), found.Select(o => o.Id).Order());
            Assert.Equal(named.Take(100).Select(o => o.Title), (await byText.Take(100).ToListAsync()).Select(o => o.Title));
        }
    }

    /// <summary>Those that the library finds itself, by a condition that no join answers, it asks for in one request too: up to 1,500, or the order would be one for each request.</summary>
    [TenantFact]
    public async Task Up_to_1500_related_items_that_the_library_finds_give_all_their_items_in_order_below_and_past_the_threshold()
    {
        await AssertInOrderAsync<Small>();
        await AssertInOrderAsync<Large>();

        async Task AssertInOrderAsync<TSet>() where TSet : IBenchmarkSet
        {
            await using var charlie = _tenant.Charlie<TSet>();
            var tasks = await charlie.OrderTasks.ToListAsync();
            var ordersOf = (await charlie.Orders.ToListAsync()).Where(o => o.CustomerId is not null).ToLookup(o => o.CustomerId!.Value, o => o.Id);
            var (customers, orders) = (new List<int>(), new HashSet<int>());
            foreach (var customer in ordersOf.OrderByDescending(customer => customer.Count()).Where(customer => orders.Count + customer.Count() <= 1500))
            {
                customers.Add(customer.Key);
                orders.UnionWith(customer);
            }

            var query = charlie.OrderTasks.Where(t => customers.Contains(t.Order!.CustomerId!.Value)).OrderByDescending(t => t.Id);
            var due = tasks.Where(t => t.OrderId is { } id && orders.Contains(id)).Select(t => t.Id).OrderDescending().ToList();

            Assert.InRange(orders.Count, 501, 1500);
            Assert.Equal(due, (await query.ToListAsync()).Select(t => t.Id));
            Assert.Equal(due.Take(100), (await query.Take(100).ToListAsync()).Select(t => t.Id));
        }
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
    public async Task Contains_on_lookup_ids_matches_past_the_threshold_also_more_items_than_that()
    {
        // SharePoint answers an In of Value Type="Lookup" with nothing on a List past the threshold; ids go as Integer.
        // C-BROAD holds 5,000 orders by itself.
        await using var charlie = _tenant.Charlie<Large>();
        var customers = await charlie.Customers.ToListAsync();
        var all = await charlie.Orders.ToListAsync();
        var broad = customers.Single(c => c.CustomerNo == "C-BROAD").Id;
        var three = customers.Where(c => c.Id != broad).Take(3).Select(c => (int?)c.Id).ToList();

        var few = await FindAsync(three);
        var many = await FindAsync([.. three, broad]);

        Assert.InRange(few, 1, 4999);
        Assert.InRange(many, 5001, 9999);

        async Task<int> FindAsync(List<int?> ids)
        {
            var orders = await charlie.Orders.Where(o => ids.Contains(o.CustomerId)).ToListAsync();
            Assert.Equal(all.Where(o => ids.Contains(o.CustomerId)).Select(o => o.Id).Order(), orders.Select(o => o.Id).Order());
            return orders.Count;
        }
    }

    [TenantFact]
    public async Task A_filter_on_an_indexed_column_and_a_projected_column_takes_no_parts_past_the_threshold()
    {
        // Needs Title indexed on BgOrders (done on 2026-12-21). The indexed column narrows the scan, so SharePoint
        // accepts the projected field beside it in an And, also without incremental results.
        await using var charlie = _tenant.Charlie<Large>();
        var order = (await charlie.Orders.Include(o => o.Customer).Where(o => o.Title == "Order 00001").ToListAsync()).Single();
        var customerNo = order.Customer!.CustomerNo;

        var match = await charlie.Orders
            .Include(o => o.Customer)
            .Where(o => o.Title == "Order 00001" && o.Customer!.CustomerNo == customerNo)
            .WithoutIncrementalResults()
            .ToListAsync();
        var none = await charlie.Orders
            .Include(o => o.Customer)
            .Where(o => o.Title == "Order 00001" && o.Customer!.CustomerNo == "no such customer")
            .WithoutIncrementalResults()
            .ToListAsync();

        Assert.Equal(order.Id, Assert.Single(match).Id);
        Assert.Empty(none);
    }

    [TenantFact]
    public async Task Filters_on_an_empty_lookup_run_past_the_threshold_and_those_on_no_item_take_parts_unless_beside_an_indexed_column()
    {
        // Every order has a customer that is there. The lookup and, since 2026-12-21, Title are indexed.
        await using var charlie = _tenant.Charlie<Large>();

        Assert.Empty(await charlie.Orders.Where(o => o.CustomerId == null).WithoutIncrementalResults().ToListAsync());
        Assert.Empty(await charlie.Orders.Where(o => o.Title == "Order 00001" && o.Customer == null).WithoutIncrementalResults().ToListAsync());
        Assert.Single(await charlie.Orders.Where(o => o.Title == "Order 00001" && o.Customer != null).WithoutIncrementalResults().ToListAsync());
        Assert.Empty(await charlie.Orders.Where(o => o.Customer == null).ToListAsync());
        await Assert.ThrowsAsync<ListViewThresholdException>(() => charlie.Orders.Where(o => o.Customer == null).WithoutIncrementalResults().ToListAsync());
    }

    [TenantFact]
    public async Task A_Select_reads_only_the_related_columns_it_names_past_the_threshold()
    {
        // Needs Title indexed on BgOrders, like the test above. Order 00000 belongs to C-BROAD.
        await using var charlie = _tenant.Charlie<Large>();

        var rows = await charlie.Orders
            .Where(o => o.Title == "Order 00000" && o.Customer!.CustomerNo == "C-BROAD")
            .Select(o => new { o.Id, o.Title, o.Customer!.CustomerName })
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
            .ToListAsync();

        var order = Assert.Single(orders);
        Assert.Equal(("Order 00000", "Broad Industries"), (order.Title, order.Customer!.CustomerName));
        Assert.Null(order.Customer.CustomerNo);
        Assert.Null(order.CustomerId);
    }

    [TenantFact]
    public async Task A_filter_that_no_index_helps_is_answered_in_parts_past_the_threshold_and_refused_without_them()
    {
        // Title has no index on BgOrderTasks, and a related column never has one here. Each of the two parts of an answer has what SharePoint finds among
        // 5,000 items, which is nothing for one of them where the filter finds a single task.
        await using var charlie = _tenant.Charlie<Large>();
        var tasks = await charlie.OrderTasks.ToListAsync();
        var orders = await charlie.Orders.Include(o => o.Customer).ToListAsync();
        var last = tasks[^1].Title;

        await AssertFindsAsync(tasks.Where(t => t.Title == last), charlie.OrderTasks.Where(t => t.Title == last), t => t.Id);
        await AssertFindsAsync(tasks.Where(t => t.Title!.Contains("77")), charlie.OrderTasks.Where(t => t.Title!.Contains("77")), t => t.Id);
        await AssertFindsAsync(tasks.Where(t => t.Title != last), charlie.OrderTasks.Where(t => t.Title != last), t => t.Id);
        await AssertFindsAsync(
            orders.Where(o => o.Customer!.CustomerNo == "C-BROAD"), charlie.Orders.Where(o => o.Customer!.CustomerNo == "C-BROAD"), o => o.Id);
        await AssertFindsAsync(
            orders.Where(o => o.Customer!.CustomerNo != "C-BROAD" || o.Title!.Contains("00")),
            charlie.Orders.Where(o => o.Customer!.CustomerNo != "C-BROAD" || o.Title!.Contains("00")),
            o => o.Id);

        async Task AssertFindsAsync<TEntity>(IEnumerable<TEntity> due, IListQueryable<TEntity> query, Func<TEntity, int> id)
        {
            Assert.NotEmpty(due);
            Assert.Equal(due.Select(id).Order(), (await query.ToListAsync()).Select(id).Order());
            var refused = await Assert.ThrowsAsync<ListViewThresholdException>(() => query.WithoutIncrementalResults().ToListAsync());
            Assert.Contains("AllowIncrementalResults()", refused.Message);
        }
    }

    [TenantFact]
    public async Task Past_the_threshold_SharePoint_orders_by_the_id_or_one_indexed_column_and_by_nothing_else()
    {
        // Title is indexed on BgOrders, and not on BgOrderTasks.
        await using var charlie = _tenant.Charlie<Large>();
        var orders = await charlie.Orders.Include(o => o.Customer).ToListAsync();
        var broad = charlie.Orders.Where(o => o.Customer!.CustomerNo == "C-BROAD");

        Assert.Equal(
            orders.OrderByDescending(o => o.Title, StringComparer.Ordinal).Select(o => o.Title),
            (await charlie.Orders.OrderByDescending(o => o.Title).ToListAsync()).Select(o => o.Title));
        Assert.Equal(
            orders.Where(o => o.Customer!.CustomerNo == "C-BROAD").OrderByDescending(o => o.Title, StringComparer.Ordinal).Take(30).Select(o => o.Title),
            (await broad.OrderByDescending(o => o.Title).Take(30).ToListAsync()).Select(o => o.Title));
        Assert.Equal(
            orders.Where(o => o.Customer!.CustomerNo == "C-BROAD").Select(o => o.Id).OrderDescending(),
            (await broad.OrderByDescending(o => o.Id).ToListAsync()).Select(o => o.Id));

        await AssertRefusedAsync(charlie.OrderTasks.OrderBy(t => t.Title));
        await AssertRefusedAsync(charlie.Orders.OrderBy(o => o.Title).ThenBy(o => o.Id));
        await AssertRefusedAsync(broad.OrderBy(o => o.Title).ThenBy(o => o.Id));

        static async Task AssertRefusedAsync<TEntity>(IListQueryable<TEntity> query)
        {
            var refused = await Assert.ThrowsAsync<ListViewThresholdException>(() => query.ToListAsync());
            Assert.Contains("only in the order of their id or of one indexed column", refused.Message);

            // It asks for no order, and all these queries find something.
            Assert.True(await query.AnyAsync());
        }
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

    private sealed class SentRequests
    {
        private int _count;

        public int Count => Volatile.Read(ref _count);

        public void Add() => Interlocked.Increment(ref _count);
    }

    /// <summary>Notes the headers of SharePoint's answers whose names begin with a word.</summary>
    private sealed class ReadsHeaders(string name, ConcurrentBag<string> found) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = await base.SendAsync(request, cancellationToken);
            foreach (var header in response.Headers.Where(header => header.Key.StartsWith(name, StringComparison.OrdinalIgnoreCase)))
            {
                found.Add($"{header.Key}: {string.Join(", ", header.Value)}");
            }

            return response;
        }
    }

    /// <summary>Counts every request that PnP.Core sends to SharePoint.</summary>
    private sealed class Counting(SentRequests sent) : DelegatingHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            sent.Add();
            return base.SendAsync(request, cancellationToken);
        }
    }
}
