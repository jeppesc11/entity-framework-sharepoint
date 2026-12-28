using PnP.Core.Services;
using static SharePoint.Lists.Benchmarks.Caml;

namespace SharePoint.Lists.Benchmarks;

/// <summary>
/// The queries on Project Charlie's Lists, each written twice: by hand against PnP.Core (CAML, paging and mapping written out), and as LINQ on the
/// List Context. The results of both are turned into the same text lines and must be equal, row for row.
/// </summary>
public static class Benchmark
{
    internal sealed record Scenario(
        string Name,
        Func<ByHand, Task<List<string>>> Raw,
        Func<BenchmarkContext, Task<List<string>>> ListContext);

    private const string Customers = $"Lists/{BenchmarkContext.Prefix}Customers";
    private const string Orders = $"Lists/{BenchmarkContext.Prefix}Orders";
    private const string OrderTasks = $"Lists/{BenchmarkContext.Prefix}OrderTasks";
    private const string Main = $"Lists/{BenchmarkContext.Prefix}Main";

    /// <summary>Project Charlie's Lists, as each side reads them.</summary>
    internal static Sides<BenchmarkContext> SidesOf(IPnPContextFactory pnp, ByHand kept, IListContextFactory<BenchmarkContext> lists) =>
        new(pnp, kept, [Customers, Orders, OrderTasks, Main], () => lists.Create(), async context =>
        {
            await context.Customers.Take(1).ToListAsync();
            await context.Orders.Take(1).ToListAsync();
            await context.OrderTasks.Take(1).ToListAsync();
            await context.Main.Take(1).ToListAsync();
        });

    /// <summary>The one that a new process begins with, since it needs nothing of <see cref="Data"/>.</summary>
    internal static Scenario EveryCustomer { get; } = new(
        "Every customer",
        async site => (await site.QueryAsync(Customers, View(Fields("ID", "Title", "customerNo", "customerName"), paged: ByHand.PageSize)))
            .Select(r => Line(r.Id, r.Text("Title"), r.Text("customerNo"), r.Text("customerName")))
            .ToList(),
        async context => (await context.Customers.ToListAsync())
            .Select(c => Line(c.Id, c.Title, c.CustomerNo, c.CustomerName))
            .ToList());

    internal static IEnumerable<Scenario> Scenarios(Data data)
    {
        yield return EveryCustomer;

        yield return new Scenario(
            "500 orders with their customer (Include)",
            async site => (await site.QueryAsync(Orders,
                    View(Fields("ID", "Title", "CustomerLookUp", "Customer_customerNo", "Customer_customerName") +
                         Joins(("Customer", null, "CustomerLookUp")) +
                         Projected(("Customer_customerNo", "Customer", "customerNo"), ("Customer_customerName", "Customer", "customerName")),
                        rowLimit: 500)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("CustomerLookUp"), r.Text("Customer_customerNo"), r.Text("Customer_customerName")))
                .ToList(),
            async context => (await context.Orders.Include(o => o.Customer).Take(500).ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerId, o.Customer?.CustomerNo, o.Customer?.CustomerName))
                .ToList());

        yield return new Scenario(
            "200 main items, three lookups deep",
            async site => (await site.QueryAsync(Main,
                    View(Fields("ID", "Title", "OrderTaskLookUp", "Task_Title", "Order_Title", "Customer_customerName") +
                         Joins(("Task", null, "OrderTaskLookUp"), ("Order", "Task", "OrderDetailLookUp"), ("Customer", "Order", "CustomerLookUp")) +
                         Projected(("Task_Title", "Task", "Title"), ("Order_Title", "Order", "Title"), ("Customer_customerName", "Customer", "customerName")),
                        rowLimit: 200)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("OrderTaskLookUp"), r.Text("Task_Title"), r.Text("Order_Title"), r.Text("Customer_customerName")))
                .ToList(),
            async context => (await context.Main
                    .Include(m => m.OrderTask).ThenInclude(t => t!.Order).ThenInclude(o => o!.Customer)
                    .Take(200)
                    .ToListAsync())
                .Select(m => Line(m.Id, m.Title, m.OrderTaskId, m.OrderTask?.Title, m.OrderTask?.Order?.Title, m.OrderTask?.Order?.Customer?.CustomerName))
                .ToList());

        yield return new Scenario(
            "Filter on Title and the customer's number",
            async site => (await site.QueryAsync(Orders,
                    View(Fields("ID", "Title", "CustomerLookUp", "Customer_customerName", "Customer_customerNo") +
                         Joins(("Customer", null, "CustomerLookUp")) +
                         Projected(("Customer_customerName", "Customer", "customerName"), ("Customer_customerNo", "Customer", "customerNo")),
                        where: $"<And><Eq><FieldRef Name=\"Title\" /><Value Type=\"Text\">{data.OrderTitle}</Value></Eq>" +
                               $"<Eq><FieldRef Name=\"Customer_customerNo\" /><Value Type=\"Text\">{data.CustomerNo}</Value></Eq></And>",
                        paged: ByHand.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.Text("Customer_customerName")))
                .ToList(),
            async context => (await context.Orders
                    .Where(o => o.Title == data.OrderTitle && o.Customer!.CustomerNo == data.CustomerNo)
                    .Select(o => new { o.Id, o.Title, o.Customer!.CustomerName })
                    .ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerName))
                .ToList());

        yield return new Scenario(
            "Orders of three customers (Contains)",
            async site => (await site.QueryAsync(Orders,
                    View(Fields("ID", "Title", "CustomerLookUp"),
                        where: "<In><FieldRef Name=\"CustomerLookUp\" LookupId=\"TRUE\" /><Values>" +
                               string.Concat(data.CustomerIds.Select(id => $"<Value Type=\"Integer\">{id}</Value>")) +
                               "</Values></In>",
                        paged: ByHand.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("CustomerLookUp")))
                .ToList(),
            async context => (await context.Orders.Where(o => data.CustomerIds.Contains(o.CustomerId)).ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerId))
                .ToList());

        yield return new Scenario(
            "1,000 orders projected through the lookup",
            async site => (await site.QueryAsync(Orders,
                    View(Fields("ID", "Title", "CustomerLookUp", "Customer_customerName") +
                         Joins(("Customer", null, "CustomerLookUp")) +
                         Projected(("Customer_customerName", "Customer", "customerName")),
                        rowLimit: 1000)))
                .Select(r => Line(r.Id, r.Text("Title"), r.Text("Customer_customerName")))
                .ToList(),
            async context => (await context.Orders.Select(o => new { o.Id, o.Title, o.Customer!.CustomerName }).Take(1000).ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerName))
                .ToList());

        yield return new Scenario(
            "Every main item (paging)",
            async site => (await site.QueryAsync(Main,
                    View(Fields("ID", "Title", "OrderTaskLookUp"), paged: ByHand.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("OrderTaskLookUp")))
                .ToList(),
            async context => (await context.Main.ToListAsync())
                .Select(m => Line(m.Id, m.Title, m.OrderTaskId))
                .ToList());
    }

    /// <summary>One result row as text; an empty value and a missing one read the same.</summary>
    internal static string Line(params object?[] values) =>
        string.Join(" | ", values.Select(v => v is null || v as string == "" ? "-" : v.ToString()));

    /// <summary>The filter values the scenarios use, read from the Lists so they match whichever set is configured.</summary>
    internal sealed record Data(string OrderTitle, string CustomerNo, List<int?> CustomerIds)
    {
        public static async Task<Data> LoadAsync(IListContextFactory<BenchmarkContext> lists)
        {
            await using var context = lists.Create();
            const string title = "Order 00000";
            var order = (await context.Orders.Include(o => o.Customer).Where(o => o.Title == title).ToListAsync()).Single();

            // Not C-BROAD, which has half the orders: the query is to find a few.
            var customerIds = (await context.Customers.Where(c => c.CustomerNo != "C-BROAD").Take(3).ToListAsync())
                .Select(c => (int?)c.Id)
                .ToList();
            return new Data(title, order.Customer!.CustomerNo!, customerIds);
        }
    }
}
