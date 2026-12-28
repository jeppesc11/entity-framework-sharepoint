using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Tests;

public sealed class PagingTests
{
    private const string PageOf5000 = """<RowLimit Paged="TRUE">5000</RowLimit></View>""";

    [Fact]
    public async Task A_query_without_Take_asks_for_pages_of_5000_items()
    {
        // Without a row limit SharePoint answers with the whole List, and refuses any List past the list view
        // threshold; a paged row limit makes it hand back a cursor to the next page instead.
        var gateway = PagedProjects(rows: 5, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.ToQueryPlanAsync();
        await context.ProjectRequests.ToListAsync();

        Assert.EndsWith(PageOf5000, Assert.Single(plan.Steps).Caml);
        Assert.All(gateway.CamlRequests, r => Assert.EndsWith(PageOf5000, r.ViewXml));
    }

    [Fact]
    public async Task Take_below_a_page_asks_for_n_items()
    {
        var gateway = PagedProjects(rows: 5, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.Take(3).ToListAsync();

        Assert.All(gateway.CamlRequests, r => Assert.EndsWith("""<RowLimit Paged="TRUE">3</RowLimit></View>""", r.ViewXml));
    }

    [Fact]
    public async Task Take_beyond_a_page_asks_for_pages_of_5000_and_pages_until_it_has_n()
    {
        var gateway = PagedProjects(rows: 7, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Take(12000).ToListAsync();

        Assert.Equal(7, requests.Count);
        Assert.Equal(4, gateway.CamlRequests.Count());
        Assert.All(gateway.CamlRequests, r => Assert.EndsWith(PageOf5000, r.ViewXml));
    }

    [Fact]
    public async Task AsAsyncEnumerable_yields_the_first_page_before_requesting_the_second()
    {
        var gateway = PagedProjects(rows: 5, pageSize: 2);
        await using var context = Projects.Context(gateway);

        await using var entities = context.ProjectRequests.AsAsyncEnumerable().GetAsyncEnumerator();

        Assert.True(await entities.MoveNextAsync());
        Assert.Equal(1, entities.Current.Id);
        Assert.True(await entities.MoveNextAsync());
        Assert.Equal(2, entities.Current.Id);
        Assert.Single(gateway.CamlRequests);

        Assert.True(await entities.MoveNextAsync());
        Assert.Equal(3, entities.Current.Id);
        Assert.Equal([null, "2"], gateway.CamlRequests.Select(r => r.PagingInfo));
    }

    [Fact]
    public async Task AsAsyncEnumerable_streams_every_page_to_the_end()
    {
        var gateway = PagedProjects(rows: 5, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var ids = new List<int>();
        await foreach (var request in context.ProjectRequests.AsAsyncEnumerable())
        {
            ids.Add(request.Id);
        }

        Assert.Equal([1, 2, 3, 4, 5], ids);
        Assert.Equal([null, "2", "4"], gateway.CamlRequests.Select(r => r.PagingInfo));
    }

    /// <summary>As with Entity Framework, though the rest of the page is there already.</summary>
    [Fact]
    public async Task AsAsyncEnumerable_yields_nothing_more_once_it_is_cancelled()
    {
        await using var context = Projects.Context(PagedProjects(rows: 5, pageSize: 5));
        using var cancellation = new CancellationTokenSource();
        var ids = new List<int>();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            await foreach (var request in context.ProjectRequests.AsAsyncEnumerable().WithCancellation(cancellation.Token))
            {
                ids.Add(request.Id);
                if (ids.Count == 2)
                {
                    await cancellation.CancelAsync();
                }
            }
        });

        Assert.Equal([1, 2], ids);
    }

    [Fact]
    public async Task AsAsyncEnumerable_keeps_no_page_once_the_next_is_read()
    {
        var gateway = PagedProjects(rows: 40, pageSize: 10);
        await using var context = Projects.Context(gateway);

        await KeepsNoPageAsync(context.ProjectRequests);
    }

    [Fact]
    public async Task Nor_does_it_when_the_filter_joins_the_List_to_itself()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff.PageSize = 10;
        for (var id = 1; id <= 40; id++)
        {
            lists.Staff.Row(id, ("Title", $"S{id}"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.NoLookup()));
        }

        await using var context = Chains.Context(gateway);

        await KeepsNoPageAsync(context.Staff.Where(s => s.Manager == null));
        await KeepsNoPageAsync(context.Staff.Where(s => s.Manager!.Title != "Ada"));
    }

    [Fact]
    public async Task Nor_does_it_when_a_Select_reads_something_of_a_related_item_and_returns_the_Entity()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff.PageSize = 10;
        for (var id = 1; id <= 40; id++)
        {
            lists.Staff.Row(id, ("Title", $"S{id}"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()), ("Office_Title", new Projected(20, "Aarhus")));
        }

        await using var context = Chains.Context(gateway);

        await KeepsNoPageAsync(context.Staff.Select(s => s.Office!.Title == "Aarhus" ? s : null));
    }

    [Fact]
    public async Task Take_stops_paging_once_n_rows_are_returned_even_when_more_pages_exist()
    {
        var gateway = PagedProjects(rows: 6, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Take(2).ToListAsync();

        Assert.Equal([1, 2], requests.Select(r => r.Id));
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task Take_stops_mid_page_without_requesting_further_pages()
    {
        var gateway = PagedProjects(rows: 6, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Take(3).ToListAsync();

        Assert.Equal([1, 2, 3], requests.Select(r => r.Id));
        Assert.Equal([null, "2"], gateway.CamlRequests.Select(r => r.PagingInfo));
    }

    [Fact]
    public async Task Take_stops_paging_when_streaming_too()
    {
        var gateway = PagedProjects(rows: 6, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var ids = new List<int>();
        await foreach (var request in context.ProjectRequests.Take(3).AsAsyncEnumerable())
        {
            ids.Add(request.Id);
        }

        Assert.Equal([1, 2, 3], ids);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task Take_zero_returns_nothing_without_asking_SharePoint()
    {
        var gateway = PagedProjects(rows: 6, pageSize: 2);
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.Take(0).ToListAsync();

        Assert.Empty(requests);
        Assert.Empty(gateway.Requests);
    }

    /// <summary>A related item is one object in all that a query returns, so it is kept until the query ends, and with it all items if they are related items too.</summary>
    [Fact]
    public async Task AsAsyncEnumerable_keeps_the_pages_before_only_if_an_Include_leads_to_the_same_List()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff.PageSize = 10;
        for (var id = 1; id <= 40; id++)
        {
            lists.Staff.Row(id, ("Title", $"S{id}"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()), ("Office_Title", new Projected(20, "Aarhus")));
        }

        lists.Offices.Row(20, ("Title", "Aarhus"));
        await using var context = Chains.Context(gateway);

        await KeepsNoPageAsync(context.Staff.Include(s => s.Office));
        Assert.All(await FirstPageIsKeptAsync(context.Staff.Include(s => s.Manager)), Assert.True);
    }

    private static async Task KeepsNoPageAsync<T>(IListQueryable<T> query) =>
        Assert.All(await FirstPageIsKeptAsync(query), Assert.False);

    /// <summary>Streams the first 25 items of a query in pages of ten, and tells of each item of the first page whether something still keeps it.</summary>
    private static async Task<IReadOnlyList<bool>> FirstPageIsKeptAsync<T>(IListQueryable<T> query)
    {
        await using var items = query.AsAsyncEnumerable().GetAsyncEnumerator();
        var firstPage = new List<WeakReference>();
        for (var read = 0; read < 10; read++)
        {
            firstPage.Add(await ReadAsync(items));
        }

        for (var read = 10; read < 25; read++)
        {
            await ReadAsync(items);
        }

        GC.Collect();

        return firstPage.Select(item => item.IsAlive).ToList();
    }

    /// <summary>The next item, without keeping it: a method of its own, since a caller's locals live until it returns.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static async Task<WeakReference> ReadAsync<T>(IAsyncEnumerator<T> items)
    {
        Assert.True(await items.MoveNextAsync());
        return new WeakReference(items.Current);
    }

    private static FakeSharePointGateway PagedProjects(int rows, int pageSize)
    {
        var (gateway, list) = Projects.Fake();
        list.PageSize = pageSize;
        for (var id = 1; id <= rows; id++)
        {
            list.Row(id, ("Title", $"R{id}"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        }

        return gateway;
    }
}
