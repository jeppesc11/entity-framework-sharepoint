# Testing code that uses a List Context

A class that you inject `SalesContext` into, and that queries it, cannot be tested without SharePoint. There is no in-memory provider, as Entity Framework Core has one, and no
package for testing: a `ListSet` takes no items of your own, and `AsListQueryable()` refuses a list in memory. So test the two parts apart:
[your own logic](#put-an-interface-in-between) without SharePoint, and [the queries](#try-the-queries-on-a-test-site) on a Site for testing.

## Put an interface in between

Let your class take an interface of your own, with a method for each thing that it needs. `SalesContext` can implement it, since it is `partial`:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public interface IOrderStore
{
    /// <summary>The order, or null if there is none with this id.</summary>
    Task<Order?> FindOrderAsync(int id);

    /// <summary>Saves the stage of an order. Throws a SaveChangesException if somebody else changed the order.</summary>
    Task SaveStageAsync(Order order);
}

public partial class SalesContext : IOrderStore
{
    public Task<Order?> FindOrderAsync(int id) => Orders.FindAsync(id);

    public async Task SaveStageAsync(Order order)
    {
        Orders.Update(order, o => o.Stage);
        try
        {
            await SaveChangesAsync();
        }
        catch
        {
            DiscardPendingChange(order); // It is still registered, and the next save would send it again.
            throw;
        }
    }
}
```

**Return orders, never an `IListQueryable<Order>`.** A test cannot make one that has items, and a class that adds its own `Where` to it has a query in it
again, which only SharePoint can answer.

This is the class to test:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public enum CloseResult { Closed, NotFound, ChangedBySomebodyElse }

public sealed class OrderService(IOrderStore orders)
{
    public async Task<CloseResult> CloseAsync(int id)
    {
        if (await orders.FindOrderAsync(id) is not { } order)
        {
            return CloseResult.NotFound;
        }

        order.Stage = "Closed";
        try
        {
            await orders.SaveStageAsync(order);
            return CloseResult.Closed;
        }
        catch (SaveChangesException failure) when (failure.Changes.Any(c => c.IsVersionConflict))
        {
            return CloseResult.ChangedBySomebodyElse;
        }
    }
}
```

Register both, after `AddListContext<SalesContext>()`:

```csharp
builder.Services.AddScoped<IOrderStore>(services => services.GetRequiredService<SalesContext>());
builder.Services.AddScoped<OrderService>();
```

It costs a layer: each new query is one more method, in the interface, in the context and in what your tests have instead. Microsoft gives
[the same advice for Entity Framework Core](https://learn.microsoft.com/en-us/ef/core/testing/testing-without-the-database#repository-pattern), for tests without the database.

## Test without SharePoint

In a test, the orders come from a class that you write yourself. These tests are for xUnit, in a project that refers to that of your application:

```csharp
using SharePoint.Lists;
using Xunit;

namespace Contoso.Sales.Tests;

public sealed class OrderServiceTests
{
    [Fact]
    public async Task An_order_is_closed()
    {
        var orders = new OneOrder();

        Assert.Equal(CloseResult.Closed, await new OrderService(orders).CloseAsync(5));
        Assert.Equal("Closed", orders.SavedStage);
    }

    [Fact]
    public async Task An_order_that_is_not_there_is_not_found()
    {
        var orders = new OneOrder();

        Assert.Equal(CloseResult.NotFound, await new OrderService(orders).CloseAsync(6));
        Assert.Null(orders.SavedStage);
    }

    [Fact]
    public async Task An_order_that_somebody_else_changed_is_not_closed()
    {
        var orders = new OneOrder { IsChangedBySomebodyElse = true };

        Assert.Equal(CloseResult.ChangedBySomebodyElse, await new OrderService(orders).CloseAsync(5));
        Assert.Null(orders.SavedStage);
    }

    private sealed class OneOrder : IOrderStore
    {
        public bool IsChangedBySomebodyElse { get; init; }

        public string? SavedStage { get; private set; }

        public Task<Order?> FindOrderAsync(int id) =>
            Task.FromResult(id == 5 ? new Order { Id = 5, Title = "Desks", Stage = "Planned" } : null);

        public Task SaveStageAsync(Order order)
        {
            if (IsChangedBySomebodyElse)
            {
                throw new SaveChangesException(
                [
                    new ChangeResult(
                        order, ChangeKind.Update, "Lists/Orders", new Uri("https://contoso.sharepoint.com/sites/sales-denmark"),
                        ChangeOutcome.Failed, new SharePointError(412, null, "Somebody else changed the order.")),
                ]);
            }

            SavedStage = order.Stage;
            return Task.CompletedTask;
        }
    }
}
```

The last test makes the version conflict itself: a change that `Failed` with the status 412 is one. With another status, such as 404 for an order that was deleted,
`IsVersionConflict` is false. [What can happen to a change](saving.md#what-sharepoint-refuses) has the other outcomes that are worth a test.

## Try the queries on a test Site

Whether a query finds the right items, only SharePoint can tell. Make a Site with the same Lists and some items that you know, and run the methods of `SalesContext` on it,
such as `FindOrderAsync`. Register the context in the tests as your application does, sign in [with a certificate](sign-in.md#with-a-certificate), and
[bind each Site Role](sites.md) to the test Site. **If you forget to, the Site you scaffolded from is read, and written to**, unless you left
[the Sites out of the code](sites.md#without-sites-in-the-code).

- **Do not imitate SharePoint's HTTP.** Your test then gets the items that you put in the answer, whatever the filter is, and passes with a wrong one too.
- **Do not try a filter on a list in memory.** C# compares text in another way than SharePoint, which [ignores case](querying.md#filters), so the test can pass for a filter
  that finds other items.

## What a query sends, without a connection

A test can see the CAML of many queries without SharePoint. Create the context yourself, and ask for [the plan](querying.md#seeing-what-is-sent):

```csharp
using SharePoint.Lists;
using Xunit;

namespace Contoso.Sales.Tests;

public sealed class OrderQueryTests
{
    [Fact]
    public async Task SharePoint_filters_the_orders_of_a_customer()
    {
        await using var context = new SalesContext(new ListContextOptions());

        var plan = await context.Orders.Where(o => o.CustomerId == 7).OrderBy(o => o.DueDate).Take(10).ToQueryPlanAsync();

        Assert.Contains(
            """<Where><Eq><FieldRef Name="Customer" LookupId="TRUE" /><Value Type="Lookup">7</Value></Eq></Where>""",
            Assert.Single(plan.Steps).Caml);
    }
}
```

This tells that the query can be translated, and into what, but not what it finds, nor whether SharePoint will [refuse its order](querying.md#large-lists) on a large List. A
filter by a text is shown as for a line of text: only with a connection does the plan know [a calculated column](scaffolding.md#column-types), which may hold numbers.
Not every query has a plan without a connection. These are the most common:

| Query | Without a connection |
|---|---|
| On one List: filters, order, `Take`, `Select`, and the id that a lookup holds, as in `o.CustomerId == 7` | Its CAML |
| With `Include(o => o.Customer)`, `o.Customer!.City` or `o.Customer == null`, which SharePoint joins | An `InvalidOperationException`: it has to read the other List's columns, and says that no SharePoint gateway is configured |
| With a filter on an enum, on a `DateOnly`, on an `int` that is neither the item's id nor a lookup's, such as a person's, or on a lookup that your class holds as a value, as in `p.Supplier == null` | The same: it has to read the column's type |
| With a filter on [a column that only some Sites have](sites.md#sites-that-are-not-quite-alike), or an order by it | The same: it has to read whether the Site has the column. A query that only reads the column has its CAML |
| That cannot be translated, as with `Trim()` or a method of your own in a filter, also in a join | A `NotSupportedException` |

If you scaffolded with `--no-onconfiguring`, the context names no Site, and creating it fails until each Site Role has an address. Any will do, since nothing is sent there:

```csharp
var nowhere = new Uri("https://contoso.sharepoint.com");
await using var unconnected = new SalesContext(new ListContextOptions().BindSiteRole("Hub", nowhere).BindSiteRole("Sales", nowhere));
```
