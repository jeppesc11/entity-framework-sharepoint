using System.Xml.Linq;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The sample in the guide to querying that finds orders with CAML of its own, sent by the real PnP.Core over a stubbed connection, and has the library read them,
/// from a fake SharePoint. Neither orders them: <c>GuideTests</c> runs the sample on a tenant.
/// </summary>
public sealed class OwnCamlTests
{
    private const string Update = """
        using Contoso.Sales;

        internal static class Program
        {
            public static async Task StartAsync(SalesContext context, Order order)
            {
                order.Stage = "In progress";
                context.Orders.Update(order, o => o.Stage);
                await context.SaveChangesAsync();
            }
        }
        """;

    private static readonly GeneratedAssembly Assembly =
        OrdersWithPnPCore.Compile([Guides.Samples(Guides.Querying, "csharp").Single(sample => sample.Contains("class OrdersByTitle", StringComparison.Ordinal))], Update);

    private readonly FakeSharePointGateway _gateway = new();

    public OwnCamlTests()
    {
        var lists = OrdersWithPnPCore.Lists.ToDictionary(list => list.Schema.Url, list => _gateway.AddList($"{HttpSharePoint.Site}", list.Schema));
        lists["Lists/Customers"].Rows.Add(new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Fabrikam" }));
        lists["Lists/Orders"].Rows.AddRange(Enumerable.Range(1, 100).Select(id => new SharePointRow(id, new Dictionary<string, object?>
        {
            ["Title"] = $"Order {id}",
            ["Stage"] = "Planned",
            ["Customer"] = new FieldLookupValue(7),
            ["Customer_Title"] = new Projected(7, "Fabrikam"),
            ["owshiddenversion"] = id + 100,
        })));
    }

    [Fact]
    public async Task What_the_CAML_finds_comes_as_orders_with_their_customers_and_one_of_them_can_be_updated()
    {
        await using var sharePoint = await OrdersWithPnPCore.SharePointWithAsync([3, 1], [], [4]);
        await using var context = CreateContext();

        var orders = await AfterAsync(sharePoint, context, "Chairs & <tables>", 17);

        Assert.Equal([1, 3, 4], orders.Select(order => (int)((dynamic)order).Id).Order());
        Assert.All(orders, order => Assert.Equal("Fabrikam", ((dynamic)order).Customer.Title));
        var read = XElement.Parse(Assert.Single(_gateway.CamlRequests).ViewXml);
        Assert.Equal(["Title", "ID"], read.Elements("Query").Elements("OrderBy").Elements("FieldRef").Select(field => (string)field.Attribute("Name")!));

        await (Task)Assembly.Type("Program").GetMethod("StartAsync")!.Invoke(null, [context, orders.Single(order => ((dynamic)order).Id == 3)])!;

        var update = Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(_gateway.WriteBatches).Requests));
        Assert.Equal((3, new ItemVersion(103)), (update.ItemId, update.Version));
    }

    /// <summary>After the fields, SharePoint does not heed <c>AllowIncrementalResults</c>. What a title holds may be anything.</summary>
    [Fact]
    public async Task Every_page_is_asked_for_with_the_query_before_the_fields_and_the_title_as_it_is()
    {
        await using var sharePoint = await OrdersWithPnPCore.SharePointWithAsync([1], [2]);
        await using var context = CreateContext();

        await AfterAsync(sharePoint, context, "Chairs & <tables>", 17);

        var queries = OrdersWithPnPCore.QueriesTo(sharePoint);
        Assert.Equal(2, queries.Count);
        Assert.All(queries, query =>
        {
            Assert.Equal("true", query["AllowIncrementalResults"]);
            var view = XElement.Parse(query["ViewXml"]);
            Assert.Equal(["Query", "ViewFields", "RowLimit"], view.Elements().Select(part => part.Name.LocalName));
            Assert.Equal(["Chairs & <tables>", "Chairs & <tables>", "17"], view.Descendants("Value").Select(value => value.Value));
        });
    }

    [Fact]
    public async Task A_page_has_fifty_orders_also_if_SharePoint_has_more()
    {
        await using var sharePoint = await OrdersWithPnPCore.SharePointWithAsync([.. Enumerable.Range(1, 30)], [.. Enumerable.Range(31, 30)], [99]);
        await using var context = CreateContext();

        var orders = await AfterAsync(sharePoint, context, "Chairs", 17);

        Assert.Equal(Enumerable.Range(1, 50), orders.Select(order => (int)((dynamic)order).Id).Order());
        Assert.Equal(2, OrdersWithPnPCore.QueriesTo(sharePoint).Count);
    }

    /// <summary>What no item has is no id, so SharePoint finds nothing. This fake does not look at that condition.</summary>
    [Fact]
    public async Task Where_the_CAML_finds_nothing_the_library_asks_for_what_no_order_is()
    {
        await using var sharePoint = await OrdersWithPnPCore.SharePointWithAsync([]);
        await using var context = CreateContext();

        await AfterAsync(sharePoint, context, "Chairs", 17);

        Assert.Contains("""<Where><IsNull><FieldRef Name="ID" /></IsNull></Where>""", Assert.Single(_gateway.CamlRequests).ViewXml);
    }

    /// <summary>The context binds the Site itself: the sample is told of none.</summary>
    private ListContext CreateContext() =>
        Assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().BindSiteRole("Sales", HttpSharePoint.Site).UseGateway(_gateway));

    private static async Task<IReadOnlyList<object>> AfterAsync(HttpSharePoint sharePoint, ListContext context, string title, int id)
    {
        dynamic orders = Activator.CreateInstance(Assembly.Type("Contoso.Sales.OrdersByTitle"), sharePoint.Services.GetRequiredService<IPnPContextFactory>(), context)!;
        return await (Task<IReadOnlyList<object>>)AsObjects(orders.AfterAsync(title, id));

        static async Task<IReadOnlyList<object>> AsObjects(dynamic found) => (IReadOnlyList<object>)await found;
    }
}
