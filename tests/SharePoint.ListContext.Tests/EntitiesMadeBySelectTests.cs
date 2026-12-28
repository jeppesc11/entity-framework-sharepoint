using System.Collections;
using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// An Entity that a <c>Select</c> makes holds what the selector gave it, and nothing where the item has more. The version may be among it, so a whole Update would empty
/// the item's other columns, and nothing would tell.
/// </summary>
public sealed class EntitiesMadeBySelectTests
{
    /// <summary>The ways in which a selector makes an order of an item, with its id, its version and its title.</summary>
    private static readonly Dictionary<string, Expression<Func<Order, Order>>> OfAnOrder = new()
    {
        ["with a constructor"] = o => new Order(o.Id, o.Version, o.Title),
        ["with an initializer"] = o => new Order { Id = o.Id, Version = o.Version, Title = o.Title },
        ["with a constructor and an initializer"] = o => new Order(o.Id, o.Version, null) { Title = o.Title },
        ["with a constructor that takes the id alone, and an initializer"] = o => new Order(o.Id) { Version = o.Version, Title = o.Title },
        ["with a constructor, of a class derived from it"] = o => new RushOrder(o.Id, o.Version, o.Title),
        ["with a constructor and items added"] = o => new OrderOfLines(o.Id, o.Version, o.Title) { "A line", o.Stage! },
    };

    /// <summary>The ways in which a selector makes orders of those in a shipment.</summary>
    private static readonly Dictionary<string, Expression<Func<Shipment, List<Order>>>> OfAShipment = new()
    {
        ["with a constructor"] = s => s.Orders!.Select(o => new Order(o.Id, o.Version, o.Title)).ToList(),
        ["with an initializer"] = s => s.Orders!.Select(o => new Order { Id = o.Id, Version = o.Version, Title = o.Title }).ToList(),
        ["with a constructor and an initializer"] = s => s.Orders!.Select(o => new Order(o.Id, o.Version, null) { Title = o.Title }).ToList(),
    };

    public static TheoryData<string> MadeOfAnOrder => [.. OfAnOrder.Keys];

    public static TheoryData<string> MadeOfAShipment => [.. OfAShipment.Keys];

    [Theory]
    [MemberData(nameof(MadeOfAnOrder))]
    public async Task An_order_that_a_Select_makes_is_not_saved_whole_but_by_the_columns_named(string made)
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);

        var order = await context.Orders.Select(OfAnOrder[made]).SingleAsync();

        await IsSavedByNamedColumnsOnlyAsync(context, gateway, orders, order);
    }

    [Theory]
    [MemberData(nameof(MadeOfAShipment))]
    public async Task An_order_that_a_Select_makes_inside_a_collection_is_not_saved_whole_but_by_the_columns_named(string made)
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);

        var order = Assert.Single(await context.Shipments.Select(OfAShipment[made]).SingleAsync());

        await IsSavedByNamedColumnsOnlyAsync(context, gateway, orders, order);
    }

    [Fact]
    public async Task An_order_that_the_application_makes_is_saved_whole()
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);

        context.Orders.Update(new Order(1, 4, "Chairs") { Stage = "Closed" });
        await context.SaveChangesAsync();

        Assert.Equal(("Chairs", "Closed"), (orders.Rows.Single().Values["Title"], orders.Rows.Single().Values["Stage"]));
    }

    [Fact]
    public async Task An_order_that_a_Select_returns_as_it_was_read_is_saved_whole_also_beside_one_that_it_makes()
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);
        var found = await context.Orders.Select(o => new { Read = o, Made = new Order(o.Id, o.Version, o.Title) }).SingleAsync();

        found.Read.Title = "Chairs";
        context.Orders.Update(found.Read);
        await context.SaveChangesAsync();

        Assert.Equal(("Chairs", "Open"), (orders.Rows.Single().Values["Title"], orders.Rows.Single().Values["Stage"]));
    }

    /// <summary>The method may have had the order already, such as from a cache, so nothing tells that it holds only some of the columns. The documentation of Update says so.</summary>
    [Fact]
    public async Task An_order_that_a_method_makes_in_a_Select_is_saved_whole_and_empties_what_the_method_was_not_given()
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);

        context.Orders.Update(await context.Orders.Select(o => Order.Make(o.Id, o.Version, o.Title)).SingleAsync());
        await context.SaveChangesAsync();

        Assert.Equal(("Desks", null), (orders.Rows.Single().Values["Title"], orders.Rows.Single().Values["Stage"]));
    }

    /// <summary>The Add wrote every column, so there is none left that the copy does not know, also if it was added in part before.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_copy_that_was_added_whole_is_known_whole_and_can_be_updated_so(bool isAddedInPartBefore)
    {
        var (gateway, orders) = Fake();
        await using var context = Context(gateway);
        var copy = await context.Orders.Select(o => new Order { Title = o.Title }).SingleAsync();
        if (isAddedInPartBefore)
        {
            context.Orders.Add(copy, o => o.Title);
            await context.SaveChangesAsync();
            copy.Id = 0;
        }

        context.Orders.Add(copy);
        await context.SaveChangesAsync();
        copy.Stage = "Planned";
        context.Orders.Update(copy);
        await context.SaveChangesAsync();

        Assert.Equal(("Desks", "Planned"), (orders.Rows.Last().Values["Title"], orders.Rows.Last().Values["Stage"]));
    }

    /// <summary>The class it is derived from has fewer columns, so an Add as that leaves the others with their defaults.</summary>
    [Fact]
    public async Task A_copy_that_was_added_as_an_Entity_with_fewer_columns_is_still_known_only_in_part()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var copy = await context.OrdersWithRemarks.Select(o => new OrderWithRemarks { Title = o.Title }).SingleAsync();

        context.Orders.Add(copy);
        await context.SaveChangesAsync();
        context.OrdersWithRemarks.Update(copy);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains("knows it only partly", error.Message);
    }

    private static async Task IsSavedByNamedColumnsOnlyAsync(SalesContext context, FakeSharePointGateway gateway, FakeSharePointGateway.FakeList orders, Order order)
    {
        Assert.Equal((1, 4, "Desks"), (order.Id, order.Version, order.Title));
        order.Title = "Chairs";
        context.Orders.Update(order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("knows it only partly, from a Select", error.Message);
        Assert.Empty(gateway.WriteBatches);

        context.DiscardPendingChange(order);
        context.Orders.Update(order, o => o.Title);
        await context.SaveChangesAsync();

        var sent = Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
        Assert.Equal((new ItemVersion(4), """{"Title":"Chairs"}"""), (sent.Version, sent.Body));
        Assert.Equal(("Chairs", "Open"), (orders.Rows.Single().Values["Title"], orders.Rows.Single().Values["Stage"]));
    }

    /// <summary>The order Desks, which is open, at version 4, and a shipment of it.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var orders = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Orders").Column("Title", FieldType.Text).Column("Stage", FieldType.Text).Column("Remarks", FieldType.Text)
            .Row(1, ("Title", "Desks"), ("Stage", "Open"), ("owshiddenversion", 4));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Shipments").Column("Orders", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("Orders", Catalog.Lookups(1)));
        return (gateway, orders);
    }

    private static SalesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("Sales", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));

    public class Order
    {
        public Order()
        {
        }

        public Order(int id) => Id = id;

        public Order(int id, int? version, string? title)
        {
            (Id, Version, Title) = (id, version, title);
        }

        public int Id { get; set; }
        public int? Version { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }

        public static Order Make(int id, int? version, string? title) => new(id, version, title);
    }

    public sealed class RushOrder(int id, int? version, string? title) : Order(id, version, title);

    /// <summary>An order that a collection initializer adds lines to.</summary>
    public sealed class OrderOfLines(int id, int? version, string? title) : Order(id, version, title), IEnumerable
    {
        private readonly List<string> _lines = [];

        public void Add(string line) => _lines.Add(line);

        public IEnumerator GetEnumerator() => _lines.GetEnumerator();
    }

    /// <summary>An order with one more of the columns of the same List.</summary>
    public sealed class OrderWithRemarks : Order
    {
        public string? Remarks { get; set; }
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public List<int>? OrdersIds { get; set; }
        public List<Order>? Orders { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<OrderWithRemarks> OrdersWithRemarks { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales").HasVersion(o => o.Version);
            model.Entity<OrderWithRemarks>().ToList("Lists/Orders").InSiteRole("Sales").HasVersion(o => o.Version);
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("Sales").HasMany(s => s.Orders).ViaLookup("Orders");
        }
    }
}
