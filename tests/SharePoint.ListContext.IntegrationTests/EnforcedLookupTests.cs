using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A customer that the orders of two Lists point at.</summary>
public sealed class ItCustomer
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>An order whose lookup has SharePoint look after the relationship.</summary>
public abstract class ItEnforcedOrder
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? CustomerId { get; set; }
    public ItCustomer? Customer { get; set; }
}

/// <summary>By Restrict delete: it keeps its customer from being removed.</summary>
public sealed class ItRestrictingOrder : ItEnforcedOrder;

/// <summary>By Cascade delete: it is removed with its customer.</summary>
public sealed class ItCascadingOrder : ItEnforcedOrder;

public sealed class ItEnforcedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItCustomer> Customers { get; set; } = null!;
    public ListSet<ItRestrictingOrder> Restricting { get; set; } = null!;
    public ListSet<ItCascadingOrder> Cascading { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItCustomer>().ToList("Lists/ItCustomers").InSiteRole("CustomerSite");
        model.Entity<ItRestrictingOrder>().ToList("Lists/ItRestrictingOrders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
        model.Entity<ItCascadingOrder>().ToList("Lists/ItCascadingOrders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
    }
}

/// <summary>
/// Enforced Relationships: what docs/saving.md says of a customer that is removed, for a lookup with Restrict delete and one with Cascade delete. What it says of a lookup with
/// neither is in <see cref="GoneItemTests"/> and <see cref="StatementTests"/>.
/// </summary>
/// <remarks>
/// Not verified on a tenant yet. That SharePoint refuses a removal or an id, or removes the orders too, is what Microsoft writes. It does not write with which status a removal is
/// refused, nor what is in the recycle bin after one, so what the tests expect of those is a guess. Until they have run, the guide says that all this has not been tried.
/// </remarks>
[Collection(CrossSitesCollection.Name)]
public sealed class EnforcedLookupTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const int NoItem = 999_999;

    private static Task? _lists;

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItEnforcedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    /// <summary>Makes the Lists for the first of the tests. If it cannot, every one of them says why.</summary>
    public Task InitializeAsync() => _lists ??= AddListsAsync();

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task With_Restrict_delete_a_customer_that_has_orders_is_not_removed_and_nothing_is_lost()
    {
        await using var context = _tenant.Context<ItEnforcedContext>();
        var (customers, orders) = await AddAsync<ItRestrictingOrder>(context, "restrict");

        Remove(context, customers);
        var refused = await RefusedAsync(context);

        Assert.Equal(customers.Take(2), refused.Select(change => change.Entity));
        Assert.Equal(customers.Take(2).Select(c => c.Id), (await context.Customers.Where(c => c.Title!.StartsWith("restrict")).ToListAsync()).Select(c => c.Id).Order());
        Assert.Equal(
            orders.Select(o => (o.Id, o.CustomerId)),
            (await context.Restricting.Where(o => o.Title!.StartsWith("restrict")).OrderBy(o => o.Id).ToListAsync()).Select(o => (o.Id, o.CustomerId)));

        // For an item that is gone the status is 400, so it tells a web API which of the two it is.
        Assert.All(refused, change => Assert.Equal((500, "-2130575166, Microsoft.SharePoint.SPException"), (change.Error!.StatusCode, change.Error.Code)));
    }

    [TenantFact]
    public async Task With_Cascade_delete_a_customers_orders_are_removed_with_it_and_restored_with_it()
    {
        await using var context = _tenant.Context<ItEnforcedContext>();
        var (customers, orders) = await AddAsync<ItCascadingOrder>(context, "cascade");
        var ours = context.Cascading.Where(o => o.Title!.StartsWith("cascade")).OrderBy(o => o.Id);

        // The save counts the customers only.
        Remove(context, customers);
        Assert.Equal(customers.Length, await context.SaveChangesAsync());
        Assert.Empty(await ours.ToListAsync());

        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var recycled = (await site.Web.GetAsync(w => w.RecycleBin)).RecycleBin.AsRequested()
            .Where(item => item.Title?.StartsWith("cascade", StringComparison.Ordinal) == true)
            .OrderBy(item => item.Title, StringComparer.Ordinal)
            .ToList();
        var inBin = recycled.Select(item => $"{item.Title}: {item.ItemType}").ToList();
        output.WriteLine($"In the recycle bin: {string.Join(", ", inBin)}");
        await recycled.Single(item => item.Title == customers[0].Title).RestoreAsync();

        var restored = await ours.Include(o => o.Customer).ToListAsync();
        Assert.Equal(
            orders.Take(2).Select(o => (o.Id, o.Title, customers[0].Title)),
            restored.Select(o => (o.Id, o.Title, o.Customer?.Title)));

        // The orders have no entry of their own, and what was deleted for good has none at all.
        Assert.Equal(["cascade 1: CascadeParent", "cascade 3: ListItem"], inBin);
    }

    [TenantFact]
    public async Task With_either_an_order_is_refused_for_a_customer_that_is_not_there_and_saved_for_none()
    {
        await using var context = _tenant.Context<ItEnforcedContext>();
        var (there, recycled) = (new ItCustomer { Title = "there" }, new ItCustomer { Title = "recycled" });
        context.Customers.AddRange([there, recycled]);
        await context.SaveChangesAsync();
        context.Customers.Remove(recycled);
        await context.SaveChangesAsync();

        await TryAsync(context.Restricting);
        await TryAsync(context.Cascading);

        async Task TryAsync<TOrder>(ListSet<TOrder> orders) where TOrder : ItEnforcedOrder, new()
        {
            var order = new TOrder { Title = "of one that is there", CustomerId = there.Id };
            TOrder[] ofNobody = [new() { Title = "of one that never was", CustomerId = NoItem }, new() { Title = "of one in the recycle bin", CustomerId = recycled.Id }];
            orders.AddRange([order, new TOrder { Title = "of none" }, .. ofNobody]);
            AssertInvalidLookup(ofNobody, await RefusedAsync(context));

            order.CustomerId = NoItem;
            orders.Update(order);
            AssertInvalidLookup([order], await RefusedAsync(context));

            order.CustomerId = null;
            orders.Update(order);
            Assert.Equal(1, await context.SaveChangesAsync());
            Assert.Equal([(order.Title, null), ("of none", null)], (await orders.ToListAsync()).Where(o => o.Title!.StartsWith("of ", StringComparison.Ordinal)).Select(o => (o.Title, o.CustomerId)));
        }

        static void AssertInvalidLookup(IEnumerable<ItEnforcedOrder> orders, IReadOnlyList<ChangeResult> refused)
        {
            Assert.Equal(orders, refused.Select(change => change.Entity));
            Assert.All(refused, change => Assert.Contains("SPInvalidLookupValuesException", change.Error!.Code));
        }
    }

    /// <summary>Adds four customers, of whom the first two have two orders each.</summary>
    /// <param name="context">The context to add them with.</param>
    /// <param name="word">What their titles start with, and those of the orders.</param>
    private static async Task<(ItCustomer[] Customers, TOrder[] Orders)> AddAsync<TOrder>(ItEnforcedContext context, string word) where TOrder : ItEnforcedOrder, new()
    {
        ItCustomer[] customers = [.. Enumerable.Range(1, 4).Select(number => new ItCustomer { Title = $"{word} {number}" })];
        context.Customers.AddRange(customers);
        await context.SaveChangesAsync();
        TOrder[] orders = [.. customers.Take(2).SelectMany(c => new[] { "a", "b" }.Select(letter => new TOrder { Title = $"{c.Title}{letter}", CustomerId = c.Id }))];
        context.Set<TOrder>().AddRange(orders);
        await context.SaveChangesAsync();
        return (customers, orders);
    }

    /// <summary>Has a customer with orders and one without removed to the recycle bin, and one of each for good.</summary>
    private static void Remove(ItEnforcedContext context, ItCustomer[] customers)
    {
        for (var i = 0; i < customers.Length; i++)
        {
            context.Customers.Remove(customers[i], permanently: i % 2 == 1);
        }
    }

    /// <summary>Saves, and gives the changes that SharePoint refuses, which are registered no more. It carries out the others.</summary>
    private async Task<IReadOnlyList<ChangeResult>> RefusedAsync(ItEnforcedContext context)
    {
        var failure = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        output.WriteLine(failure.Message);
        var refused = failure.Changes.Where(change => change.Outcome != ChangeOutcome.Succeeded).ToList();
        Assert.All(refused, change => Assert.Equal((ChangeOutcome.Failed, false), (change.Outcome, change.IsVersionConflict)));
        refused.ForEach(change => context.DiscardPendingChange(change.Entity));
        return refused;
    }

    private async Task AddListsAsync()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var customers = await site.Web.Lists.AddAsync("ItCustomers", ListTemplateType.GenericList);
        foreach (var (title, setting) in new[] { ("ItRestrictingOrders", RelationshipDeleteBehaviorType.Restrict), ("ItCascadingOrders", RelationshipDeleteBehaviorType.Cascade) })
        {
            // SharePoint takes the setting only for a lookup that is indexed.
            var orders = await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
            var lookup = await orders.Fields.AddLookupAsync("Customer", new FieldLookupOptions { LookupListId = customers.Id, LookupFieldName = "Title", Indexed = true });

            // By a request of our own: PnP.Core's says that the column is an SP.Field, which has no such setting.
            var field = $"_api/web/lists(guid'{orders.Id}')/fields(guid'{lookup.Id}')";
            await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Patch, ApiRequestType.SPORest, field,
                $$"""{"__metadata":{"type":"SP.FieldLookup"},"IsRelationship":true,"RelationshipDeleteBehavior":{{(int)setting}}}"""));
            var made = await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, field, ""));
            Assert.Contains($"\"RelationshipDeleteBehavior\":{(int)setting}", made.Response);
        }
    }
}
