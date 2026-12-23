using System.Diagnostics;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>
/// The same queries written twice: by hand against PnP.Core (CAML, paging and mapping written out), and as LINQ on the
/// List Context. Each side runs as one unit of work per iteration: a new PnPContext or a new List Context, as an
/// application would. Both sides' results are turned into the same text lines and must be equal, row for row.
/// </summary>
public static class Benchmark
{
    internal sealed record Scenario(
        string Name,
        Func<PnPContext, Task<List<string>>> Raw,
        Func<BenchmarkContext, Task<List<string>>> ListContext);

    private sealed record Measurement(TimeSpan Median, int Requests, long Allocated, List<string> Rows);

    public static async Task RunAsync(IPnPContextFactory pnp, IListContextFactory<BenchmarkContext> lists, Uri site, int iterations)
    {
        var data = await Data.LoadAsync(lists);
        Console.WriteLine($"Benchmark set \"{BenchmarkContext.Prefix}\", {iterations} iterations per side after one warm-up.");
        Console.WriteLine($"Filter values: \"{data.OrderTitle}\" belongs to {data.CustomerNo}; Contains uses customers {string.Join(", ", data.CustomerIds)}.");
        Console.WriteLine();
        Console.WriteLine($"{"Scenario",-44} {"Rows",6} {"Same",5}  {"Raw ms",8} {"Ours ms",8}  {"Raw req",7} {"Ours req",8}  {"Raw MB",7} {"Ours MB",7}");
        Console.WriteLine(new string('-', 112));

        foreach (var scenario in Scenarios(site, data))
        {
            var raw = await MeasureAsync(iterations, async () =>
            {
                using var context = await pnp.CreateAsync(site);
                return await scenario.Raw(context);
            });
            var ours = await MeasureAsync(iterations, async () =>
            {
                await using var context = lists.Create();
                return await scenario.ListContext(context);
            });

            var same = raw.Rows.SequenceEqual(ours.Rows);
            Console.WriteLine(
                $"{scenario.Name,-44} {raw.Rows.Count,6} {(same ? "yes" : "NO"),5}  " +
                $"{raw.Median.TotalMilliseconds,8:0} {ours.Median.TotalMilliseconds,8:0}  " +
                $"{raw.Requests,7} {ours.Requests,8}  " +
                $"{raw.Allocated / 1024d / 1024d,7:0.0} {ours.Allocated / 1024d / 1024d,7:0.0}");

            if (!same)
            {
                PrintDifference(raw.Rows, ours.Rows);
            }
        }

        Console.WriteLine();
        Console.WriteLine("ms: median of the iterations. req: HTTP requests to SharePoint in one iteration, opening the context included.");
        Console.WriteLine("MB: bytes allocated by the process in one iteration (median run).");
    }

    internal static IEnumerable<Scenario> Scenarios(Uri site, Data data)
    {
        var p = BenchmarkContext.Prefix;
        var customers = $"Lists/{p}Customers";
        var orders = $"Lists/{p}Orders";
        var main = $"Lists/{p}Main";

        yield return new Scenario(
            "Every customer",
            async ctx => (await Raw.QueryAsync(ctx, site, customers,
                    View(Fields("ID", "Title", "customerNo", "customerName"), paged: Raw.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.Text("customerNo"), r.Text("customerName")))
                .ToList(),
            async context => (await context.Customers.ToListAsync())
                .Select(c => Line(c.Id, c.Title, c.CustomerNo, c.CustomerName))
                .ToList());

        yield return new Scenario(
            "500 orders with their customer (Include)",
            async ctx => (await Raw.QueryAsync(ctx, site, orders,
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
            async ctx => (await Raw.QueryAsync(ctx, site, main,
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
            async ctx => (await Raw.QueryAsync(ctx, site, orders,
                    View(Fields("ID", "Title", "CustomerLookUp", "Customer_customerName", "Customer_customerNo") +
                         Joins(("Customer", null, "CustomerLookUp")) +
                         Projected(("Customer_customerName", "Customer", "customerName"), ("Customer_customerNo", "Customer", "customerNo")),
                        where: $"<And><Eq><FieldRef Name=\"Title\" /><Value Type=\"Text\">{data.OrderTitle}</Value></Eq>" +
                               $"<Eq><FieldRef Name=\"Customer_customerNo\" /><Value Type=\"Text\">{data.CustomerNo}</Value></Eq></And>",
                        paged: Raw.PageSize),
                    allowIncrementalResults: true))
                .Select(r => Line(r.Id, r.Text("Title"), r.Text("Customer_customerName")))
                .ToList(),
            async context => (await context.Orders
                    .Where(o => o.Title == data.OrderTitle && o.Customer!.CustomerNo == data.CustomerNo)
                    .Select(o => new { o.Id, o.Title, o.Customer!.CustomerName })
                    .AllowIncrementalResults()
                    .ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerName))
                .ToList());

        yield return new Scenario(
            "Orders of three customers (Contains)",
            async ctx => (await Raw.QueryAsync(ctx, site, orders,
                    View(Fields("ID", "Title", "CustomerLookUp"),
                        where: "<In><FieldRef Name=\"CustomerLookUp\" LookupId=\"TRUE\" /><Values>" +
                               string.Concat(data.CustomerIds.Select(id => $"<Value Type=\"Integer\">{id}</Value>")) +
                               "</Values></In>",
                        paged: Raw.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("CustomerLookUp")))
                .ToList(),
            async context => (await context.Orders.Where(o => data.CustomerIds.Contains(o.CustomerId)).ToListAsync())
                .Select(o => Line(o.Id, o.Title, o.CustomerId))
                .ToList());

        yield return new Scenario(
            "1,000 orders projected through the lookup",
            async ctx => (await Raw.QueryAsync(ctx, site, orders,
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
            async ctx => (await Raw.QueryAsync(ctx, site, main,
                    View(Fields("ID", "Title", "OrderTaskLookUp"), paged: Raw.PageSize)))
                .Select(r => Line(r.Id, r.Text("Title"), r.LookupId("OrderTaskLookUp")))
                .ToList(),
            async context => (await context.Main.ToListAsync())
                .Select(m => Line(m.Id, m.Title, m.OrderTaskId))
                .ToList());
    }

    private static async Task<Measurement> MeasureAsync(int iterations, Func<Task<List<string>>> run)
    {
        await run(); // Warm-up: JIT, the token, and the List Context's process-wide List metadata.

        var runs = new List<(TimeSpan Time, int Requests, long Allocated, List<string> Rows)>();
        for (var i = 0; i < iterations; i++)
        {
            var requests = RequestCounter.Count;
            var allocated = GC.GetTotalAllocatedBytes(precise: true);
            var watch = Stopwatch.StartNew();
            var rows = await run();
            watch.Stop();
            runs.Add((watch.Elapsed, RequestCounter.Count - requests, GC.GetTotalAllocatedBytes(precise: true) - allocated, rows));
        }

        var median = runs.OrderBy(r => r.Time).ElementAt(runs.Count / 2);
        return new Measurement(median.Time, median.Requests, median.Allocated, median.Rows.Order(StringComparer.Ordinal).ToList());
    }

    private static void PrintDifference(List<string> raw, List<string> ours)
    {
        foreach (var line in raw.Except(ours).Take(3))
        {
            Console.WriteLine($"    only raw:  {line}");
        }

        foreach (var line in ours.Except(raw).Take(3))
        {
            Console.WriteLine($"    only ours: {line}");
        }
    }

    /// <summary>One result row as text; an empty value and a missing one read the same.</summary>
    internal static string Line(params object?[] values) =>
        string.Join(" | ", values.Select(v => v is null || v as string == "" ? "-" : v.ToString()));

    private static string Fields(params string[] names) =>
        "<ViewFields>" + string.Concat(names.Select(n => $"<FieldRef Name=\"{n}\" />")) + "</ViewFields>";

    private static string Joins(params (string Alias, string? From, string Lookup)[] joins) =>
        "<Joins>" + string.Concat(joins.Select(j =>
            $"<Join Type=\"LEFT\" ListAlias=\"{j.Alias}\"><Eq><FieldRef {(j.From is null ? "" : $"List=\"{j.From}\" ")}Name=\"{j.Lookup}\" RefType=\"Id\" />" +
            $"<FieldRef List=\"{j.Alias}\" Name=\"ID\" /></Eq></Join>")) + "</Joins>";

    private static string Projected(params (string Name, string List, string Show)[] fields) =>
        "<ProjectedFields>" + string.Concat(fields.Select(f => $"<Field Name=\"{f.Name}\" Type=\"Lookup\" List=\"{f.List}\" ShowField=\"{f.Show}\" />")) +
        "</ProjectedFields>";

    /// <summary>
    /// A view: <paramref name="rowLimit"/> asks for at most that many items in one response; <paramref name="paged"/>
    /// asks for pages of that size, which the caller follows to the end.
    /// </summary>
    private static string View(string body, string? where = null, int? rowLimit = null, int? paged = null) =>
        "<View>" + body +
        (where is null ? "" : $"<Query><Where>{where}</Where></Query>") +
        (paged is { } size ? $"<RowLimit Paged=\"TRUE\">{size}</RowLimit>" : rowLimit is { } n ? $"<RowLimit>{n}</RowLimit>" : "") +
        "</View>";

    /// <summary>Hand-written PnP.Core: load the List, send the CAML, follow the paging cursor, copy out the values.</summary>
    private static class Raw
    {
        public const int PageSize = 5000;

        public sealed record Row(int Id, Dictionary<string, object?> Values)
        {
            public string? Text(string field) =>
                Values.GetValueOrDefault(field) switch
                {
                    IFieldLookupValue lookup => lookup.LookupValue,
                    var value => value?.ToString(),
                };

            public int? LookupId(string field) =>
                Values.GetValueOrDefault(field) is IFieldLookupValue { LookupId: > 0 } lookup ? lookup.LookupId : null;
        }

        public static async Task<List<Row>> QueryAsync(PnPContext context, Uri site, string listUrl, string viewXml, bool allowIncrementalResults = false)
        {
            var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath.TrimEnd('/')}/{listUrl}", l => l.Id);
            var rows = new List<Row>();
            string? paging = null;
            do
            {
                list.Items.Clear();
                var page = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
                {
                    ViewXml = viewXml,
                    PagingInfo = paging,
                    AllowIncrementalResults = allowIncrementalResults ? true : null,
                    DatesInUtc = true,
                });
                rows.AddRange(page.Items.Select(item => new Row(item.Id, new Dictionary<string, object?>(item.Values))));
                paging = viewXml.Contains("Paged=\"TRUE\"") ? page.PagingInfo : null;
            }
            while (paging is not null);

            list.Items.Clear();
            return rows;
        }
    }

    /// <summary>The filter values the scenarios use, read from the Lists so they match whichever set is configured.</summary>
    internal sealed record Data(string OrderTitle, string CustomerNo, List<int?> CustomerIds)
    {
        public static async Task<Data> LoadAsync(IListContextFactory<BenchmarkContext> lists)
        {
            await using var context = lists.Create();
            const string title = "Order 00000";
            var order = (await context.Orders.Include(o => o.Customer).Where(o => o.Title == title).ToListAsync()).Single();

            // C-BROAD holds half the orders: an In matching more than 5,000 items is refused past the threshold.
            var customerIds = (await context.Customers.Where(c => c.CustomerNo != "C-BROAD").Take(3).ToListAsync())
                .Select(c => (int?)c.Id)
                .ToList();
            return new Data(title, order.Customer!.CustomerNo!, customerIds);
        }
    }
}
