using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// What the Query Plan says that SharePoint refuses past 5,000 items, held against what it does refuse, on a List of 10,000. Their title and their customer have an index, and nothing else has.
/// </summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class OrderPastThresholdTests(ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<LargeOrdersContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task SharePoint_refuses_the_orders_that_the_Query_Plan_says_it_will_and_answers_the_others()
    {
        await using var charlie = _tenant.Charlie<Large>();
        await using var context = _tenant.Context<LargeOrdersContext>(options => options.BindSiteRole("Project", charlie.SiteFor("Project")));
        var orders = context.Orders;
        var customer = (await orders.FirstAsync(o => o.Title == "Order 00077")).Customer!.LookupId;

        await AssertAnsweredAsync(orders.OrderByDescending(o => o.Id));
        await AssertAnsweredAsync(orders.OrderBy(o => o.Title));
        await AssertAnsweredAsync(orders.Where(o => o.Modified > DateTime.UnixEpoch).OrderBy(o => o.Title));
        await AssertAnsweredAsync(orders.Where(o => o.Title == "Order 00077").OrderBy(o => o.Modified));
        await AssertAnsweredAsync(orders.Where(o => o.Title == "Order 00077").OrderBy(o => o.Customer).ThenBy(o => o.Id));
        await AssertAnsweredAsync(orders.Where(o => o.Title == "Order 00077" || o.Title == "Order 00078").OrderBy(o => o.Modified));
        await AssertAnsweredAsync(charlie.Orders.Where(o => o.CustomerId == customer).OrderBy(o => o.Title).ThenBy(o => o.Id));

        await AssertRefusedAsync(orders.OrderBy(o => o.Modified));
        await AssertRefusedAsync(orders.OrderBy(o => o.Title).ThenBy(o => o.Id));
        await AssertRefusedAsync(orders.OrderBy(o => o.Customer));
        await AssertRefusedAsync(orders.OrderBy(o => o.Author));
        await AssertRefusedAsync(orders.Where(o => o.Title == "Order 00077" || o.Id == 1).OrderBy(o => o.Modified));
        await AssertRefusedAsync(charlie.Orders.Where(o => o.Customer!.CustomerNo == "C-BROAD").OrderBy(o => o.Title).ThenBy(o => o.Id));
    }

    private static async Task AssertAnsweredAsync<TEntity>(IListQueryable<TEntity> query)
    {
        Assert.Null((await query.ToQueryPlanAsync()).Query!.RefusedOrder);
        Assert.NotEmpty(await query.Take(10).ToListAsync());
    }

    private static async Task AssertRefusedAsync<TEntity>(IListQueryable<TEntity> query)
    {
        Assert.InRange((await query.ToQueryPlanAsync()).Query!.RefusedOrder!.ItemCount, 5_001, int.MaxValue);
        await Assert.ThrowsAsync<ListViewThresholdException>(() => query.Take(10).ToListAsync());
    }

    /// <summary>An order whose customer is held as a value, and who made it.</summary>
    public sealed class LargeOrder
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateTime? Modified { get; set; }
        public LookupItemValue? Customer { get; set; }
        public IFieldUserValue? Author { get; set; }
    }

    public sealed class LargeOrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<LargeOrder> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<LargeOrder>().ToList($"Lists/{Large.Prefix}Orders").InSiteRole("Project").HasColumnName(o => o.Customer, "CustomerLookUp");
    }
}
