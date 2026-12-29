using System.Collections;
using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Which navigations are filled of an Entity that a <c>Select</c> returns: those that were included, and those whose items the selector returns as well. What it
/// only reads of a related item leaves no trace on the Entity.
/// </summary>
public sealed class ReturnedNavigationTests
{
    private const string Hub = "https://contoso.sharepoint.com/sites/hub";

    private static readonly Customer Nobody = new() { Title = "Nobody" };

    private static readonly Func<Customer?, Customer?> Check = Checked;

    /// <summary>What a selector reads of a customer or a product beside the order that it returns, and what that comes to for the three orders.</summary>
    private static readonly Dictionary<string, (Expression<Func<Order, Row<Order>>> Selector, object?[] Read)> BesideAnOrder = new()
    {
        ["a line of text"] = (o => new Row<Order>(o, o.Customer!.City), ["Aarhus", "Odense", null]),
        ["a choice, which is fetched separately"] = (o => new Row<Order>(o, o.Customer!.Status), ["Active", "Closed", null]),
        ["whether there is one"] = (o => new Row<Order>(o, o.Customer != null), [true, true, false]),
        ["every column by name"] = (
            o => new Row<Order>(o, $"{o.Customer!.Title}, {o.Customer.City}, {o.Customer.Status}, {o.Customer.Mark}, {o.Customer.ParentId}"),
            ["Contoso, Aarhus, Active, VIP, 2", "Fabrikam, Odense, Closed, , ", ", , , , "]),
        ["something of what it is part of"] = (o => new Row<Order>(o, o.Customer!.Parent!.Title), ["Fabrikam", null, null]),
        ["what a method makes of it"] = (o => new Row<Order>(o, NameOf(o.Customer)), ["Contoso", "Fabrikam", "nobody"]),
        ["what a conversion makes of it"] = (o => new Row<Order>(o, (string?)o.Customer), ["Contoso", "Fabrikam", "nobody"]),
        ["whether it is what it is part of"] = (o => new Row<Order>(o, o.Customer == o.Customer!.Parent), [false, false, true]),
        ["something across a key"] = (o => new Row<Order>(o, o.Product!.Title), ["Desk", "Chair", null]),
        ["a column that could hold anything"] = (o => new Row<Order>(o, o.Customer!.Mark), ["VIP", null, null]),
    };

    /// <summary>What a selector names of the customer or the product beside a method that takes the whole order, and tells whether that has either.</summary>
    private static readonly Dictionary<string, Expression<Func<Order, Row<bool>>>> BesideAMethod = new()
    {
        ["a line of text"] = o => new Row<bool>(HasAny(o), o.Customer!.City),
        ["a choice, which is fetched separately"] = o => new Row<bool>(HasAny(o), o.Customer!.Status),
        ["whether there is one"] = o => new Row<bool>(HasAny(o), o.Customer != null),
        ["what another method makes of it"] = o => new Row<bool>(HasAny(o), NameOf(o.Customer)),
        ["the whole of it"] = o => new Row<bool>(HasAny(o), o.Customer),
        ["something across a key"] = o => new Row<bool>(HasAny(o), o.Product!.Title),
    };

    /// <summary>The ways in which a selector returns the customer beside the order.</summary>
    private static readonly Dictionary<string, Expression<Func<Order, Row<Order>>>> WithTheCustomer = new()
    {
        ["as it is"] = o => new Row<Order>(o, o.Customer),
        ["in an anonymous type"] = o => new Row<Order>(o, new { o.Customer, o.Customer!.City }),
        ["in an object of the application's"] = o => new Row<Order>(o, new Card { Customer = o.Customer }),
        ["in a list"] = o => new Row<Order>(o, new List<object?> { o.Title, o.Customer }),
        ["in an array"] = o => new Row<Order>(o, new[] { o.Customer }),
        ["if a condition holds"] = o => new Row<Order>(o, o.Amount > 5 ? o.Customer : null),
        ["or another, if there is none"] = o => new Row<Order>(o, o.Customer ?? Nobody),
        ["by a method that may hand it on"] = o => new Row<Order>(o, Checked(o.Customer)),
        ["by a delegate that may hand it on"] = o => new Row<Order>(o, Check(o.Customer)),
    };

    /// <summary>The ways in which a selector returns orders beside the shipment.</summary>
    private static readonly Dictionary<string, Expression<Func<Shipment, Row<Shipment>>>> WithTheOrders = new()
    {
        ["all of them"] = s => new Row<Shipment>(s, s.Orders),
        ["as a sequence of anything"] = s => new Row<Shipment>(s, new { Orders = (IEnumerable)s.Orders! }),
        ["some of them"] = s => new Row<Shipment>(s, s.Orders!.Where(o => o.Amount > 10).ToList()),
        ["the first"] = s => new Row<Shipment>(s, s.Orders!.FirstOrDefault()),
        ["by their id"] = s => new Row<Shipment>(s, s.Orders!.ToDictionary(o => o.Id)),
        ["each in an object of the application's"] = s => new Row<Shipment>(s, s.Orders!.Select(o => new Row<int>(o.Id, o)).ToList()),
        ["in groups"] = s => new Row<Shipment>(s, s.Orders!.GroupBy(o => o.Amount > 10).ToList()),
    };

    /// <summary>What a selector reads of the orders beside the shipment that it returns, and what that comes to for the three shipments.</summary>
    private static readonly Dictionary<string, (Expression<Func<Shipment, Row<Shipment>>> Selector, object?[] Read)> BesideAShipment = new()
    {
        ["how many"] = (s => new Row<Shipment>(s, s.Orders!.Count), [2, 2, 0]),
        ["a sum"] = (s => new Row<Shipment>(s, s.Orders!.Sum(o => o.Amount)), [30d, 50d, 0d]),
        ["a sum of what a method makes of each"] = (s => new Row<Shipment>(s, s.Orders!.Sum(o => AmountOf(o))), [30d, 50d, 0d]),
        ["a text for each"] = (s => new Row<Shipment>(s, string.Join('+', s.Orders!.Select(o => o.Customer!.City))), ["Aarhus+Odense", "Odense+", ""]),
        ["the first that a method chooses"] = (s => new Row<Shipment>(s, s.Orders!.Where(o => AmountOf(o) > 10).Select(o => o.Title).FirstOrDefault()), ["Chairs", "Chairs", null]),
    };

    public static TheoryData<string> ReadBesideAnOrder => [.. BesideAnOrder.Keys];

    public static TheoryData<string> ReadBesideAShipment => [.. BesideAShipment.Keys];

    public static TheoryData<string> ReadBesideAMethod => [.. BesideAMethod.Keys];

    public static TheoryData<string> ReturnedWithTheCustomer => [.. WithTheCustomer.Keys];

    public static TheoryData<string> ReturnedWithTheOrders => [.. WithTheOrders.Keys];

    [Theory]
    [MemberData(nameof(ReadBesideAnOrder))]
    public async Task What_a_Select_reads_of_a_customer_or_a_product_is_not_on_the_order_that_it_returns(string read)
    {
        await using var context = Context(Fake());
        var (selector, expected) = BesideAnOrder[read];

        var rows = await context.Orders.Select(selector).ToListAsync();

        Assert.Equal(expected, rows.Select(r => r.Read));
        Assert.Equal([("Desks", 1), ("Chairs", 2), ("Lamps", null)], rows.Select(r => (r.Entity.Title!, r.Entity.CustomerId)));
        Assert.All(rows, r => Assert.Null(r.Entity.Customer));
        Assert.All(rows, r => Assert.Null(r.Entity.Product));
    }

    [Theory]
    [MemberData(nameof(ReadBesideAShipment))]
    public async Task What_a_Select_reads_of_the_orders_is_not_on_the_shipment_that_it_returns(string read)
    {
        await using var context = Context(Fake());
        var (selector, expected) = BesideAShipment[read];

        var rows = await context.Shipments.Select(selector).ToListAsync();

        Assert.Equal(expected, rows.Select(r => r.Read));
        Assert.Equal([[1, 2], [2, 3], []], rows.Select(r => r.Entity.OrdersIds!));
        Assert.All(rows, r => Assert.Null(r.Entity.Orders));
    }

    [Theory]
    [MemberData(nameof(ReturnedWithTheCustomer))]
    public async Task An_order_has_its_customer_whole_if_the_Select_returns_that_as_well(string returned)
    {
        await using var context = Context(Fake());

        var rows = await context.Orders.Select(WithTheCustomer[returned]).ToListAsync();

        Assert.Equal(["Contoso, Aarhus, Active, 2", "Fabrikam, Odense, Closed, ", null], rows.Select(r => Described(r.Entity.Customer)));
        Assert.All(rows, r => Assert.Null(r.Entity.Product));
        Assert.All(rows, r => Assert.Null(r.Entity.Customer?.Parent));
    }

    [Theory]
    [MemberData(nameof(ReturnedWithTheOrders))]
    public async Task A_shipment_has_all_its_orders_whole_if_the_Select_returns_any_of_them_as_well(string returned)
    {
        await using var context = Context(Fake());

        var rows = await context.Shipments.Select(WithTheOrders[returned]).ToListAsync();

        Assert.Equal([["Desks, 10, 1, P-1", "Chairs, 20, 2, P-2"], ["Chairs, 20, 2, P-2", "Lamps, 30, , "], []], rows.Select(r => r.Entity.Orders!.Select(Described)));
        Assert.All(rows.SelectMany(r => r.Entity.Orders!), o => Assert.Null(o.Customer));
    }

    [Fact]
    public async Task The_related_item_that_the_Select_returns_is_the_one_on_the_Entity()
    {
        await using var context = Context(Fake());

        var orders = await context.Orders.Select(o => new { Order = o, o.Customer }).ToListAsync();
        var shipments = await context.Shipments.Select(s => new { Shipment = s, Orders = s.Orders!.ToList(), Customers = s.Orders!.Select(o => o.Customer).ToList() }).ToListAsync();

        Assert.All(orders, r => Assert.Same(r.Customer, r.Order.Customer));
        Assert.All(shipments, r => Assert.Equal(r.Orders, r.Shipment.Orders));
        Assert.All(shipments, r => Assert.Equal(r.Customers, r.Shipment.Orders!.Select(o => o.Customer)));
        Assert.Equal(["Contoso, Aarhus, Active, 2", "Fabrikam, Odense, Closed, "], shipments[0].Customers.Select(Described));
    }

    /// <summary>However many steps they take through the selector, the orders and the customers come out of it together.</summary>
    [Theory]
    [InlineData("at once")]
    [InlineData("by way of an object of its own")]
    [InlineData("by way of an object of the application's")]
    [InlineData("with let")]
    [InlineData("each order with those of its customer")]
    [InlineData("in groups that go by the customer")]
    [InlineData("matched with others")]
    [InlineData("by a dictionary")]
    public async Task An_order_and_its_customer_that_a_Select_returns_side_by_side_go_together(string returned)
    {
        await using var context = Context(Fake());
        var shipments = context.Shipments.Where(s => s.Id == 1).Take(1);

        var rows = returned switch
        {
            "at once" => await shipments.Select(s => s.Orders!.Select(o => new Pair { Order = o, Customer = o.Customer }).ToList()).SingleAsync(),
            "by way of an object of its own" => await shipments
                .Select(s => s.Orders!.Select(o => new { o, c = o.Customer }).Where(x => x.c!.City != "").Select(x => new Pair { Order = x.o, Customer = x.c }).ToList()).SingleAsync(),
            "by way of an object of the application's" => await shipments
                .Select(s => s.Orders!.Select(o => new Pair { Order = o, Customer = o.Customer }).Select(p => new Pair { Order = p.Order, Customer = p.Customer }).ToList()).SingleAsync(),
            "with let" => await shipments.Select(s => (from o in s.Orders! let c = o.Customer where c != null select new Pair { Order = o, Customer = c }).ToList()).SingleAsync(),
            "each order with those of its customer" => await shipments
                .Select(s => s.Orders!.SelectMany(o => new[] { o.Customer }, (o, c) => new Pair { Order = o, Customer = c }).ToList()).SingleAsync(),
            "in groups that go by the customer" => await shipments
                .Select(s => s.Orders!.GroupBy(o => o.Customer).Select(g => new Pair { Order = g.First(), Customer = g.Key }).ToList()).SingleAsync(),
            "matched with others" => await shipments
                .Select(s => s.Orders!.Join(s.Orders!.Select(o => o.Customer), o => o.CustomerId, c => c!.Id, (o, c) => new Pair { Order = o, Customer = c }).ToList()).SingleAsync(),
            _ => await shipments.Select(s => s.Orders!.ToDictionary(o => o, o => o.Customer).Select(p => new Pair { Order = p.Key, Customer = p.Value }).ToList()).SingleAsync(),
        };

        Assert.Equal(["Contoso", "Fabrikam"], rows.Select(r => r.Customer!.Title));
        Assert.All(rows, r => Assert.Same(r.Customer, r.Order!.Customer));
    }

    /// <summary>The steps go through whole orders and customers, but only texts come out.</summary>
    [Fact]
    public async Task What_a_Select_only_goes_through_is_not_on_the_Entity_that_it_returns()
    {
        await using var context = Context(Fake());

        var rows = await context.Shipments.Select(s => new
        {
            Shipment = s,
            Cities = (from o in s.Orders! let c = o.Customer where AmountOf(o) > 10 && c != null select c.City).ToList(),
            Parents = s.Orders!.Where(o => AmountOf(o) < 30).Select(o => o.Customer).Where(c => c != null && NameOf(c) != "").Select(c => c!.Parent!.Title).ToList(),
        }).ToListAsync();

        Assert.Equal([["Odense"], ["Odense"], []], rows.Select(r => r.Cities));
        Assert.Equal([["Fabrikam", null], [null], []], rows.Select(r => r.Parents));
        Assert.All(rows, r => Assert.Null(r.Shipment.Orders));
    }

    [Fact]
    public async Task What_is_included_is_on_the_Entity_whatever_the_Select_reads_beside_it()
    {
        await using var context = Context(Fake());

        var orders = await context.Orders.Include(o => o.Customer).Select(o => new { Order = o, o.Customer!.City, Parent = o.Customer!.Parent!.City }).ToListAsync();
        var shipments = await context.Shipments.Include(s => s.Orders).ThenInclude(o => o.Customer)
            .Select(s => new { Shipment = s, Cities = s.Orders!.Select(o => o.Customer!.City).ToList() }).ToListAsync();

        Assert.Equal([("Aarhus", "Odense"), ("Odense", null), (null, null)], orders.Select(r => (r.City, r.Parent)));
        Assert.All(orders, r => Assert.Null(r.Order.Customer?.Parent));
        Assert.Equal(["Contoso, Aarhus, Active, 2", "Fabrikam, Odense, Closed, ", null], orders.Select(r => Described(r.Order.Customer)));
        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], shipments.Select(r => r.Cities));
        Assert.Equal(
            [["Contoso, Aarhus, Active, 2", "Fabrikam, Odense, Closed, "], ["Fabrikam, Odense, Closed, ", null], []],
            shipments.Select(r => r.Shipment.Orders!.Select(o => Described(o.Customer))));
    }

    [Fact]
    public async Task Orders_that_are_included_are_whole_and_without_the_customers_whose_cities_the_Select_reads()
    {
        await using var context = Context(Fake());

        var rows = await context.Shipments.Include(s => s.Orders)
            .Select(s => new { Shipment = s, Cities = s.Orders!.Select(o => o.Customer!.City).ToList(), Products = s.Orders!.Select(o => o.Product!.Title).ToList() })
            .ToListAsync();

        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], rows.Select(r => r.Cities));
        Assert.Equal([["Desk", "Chair"], ["Chair", null], []], rows.Select(r => r.Products));
        Assert.Equal([["Desks, 10, 1, P-1", "Chairs, 20, 2, P-2"], ["Chairs, 20, 2, P-2", "Lamps, 30, , "], []], rows.Select(r => r.Shipment.Orders!.Select(Described)));
        Assert.All(rows.SelectMany(r => r.Shipment.Orders!), o => Assert.Null(o.Customer));
        Assert.All(rows.SelectMany(r => r.Shipment.Orders!), o => Assert.Null(o.Product));
    }

    /// <summary>The query reads all of the orders, and of the customers what the selector names.</summary>
    [Fact]
    public async Task What_a_Select_reads_beside_the_order_that_it_returns_takes_only_the_columns_and_requests_for_that()
    {
        var gateway = Fake();
        await using var context = Context(gateway);

        await context.Orders.Select(o => new { Order = o, o.Customer!.City }).ToListAsync();
        await context.Orders.Select(o => new { Order = o, o.Customer!.Status }).ToListAsync();
        await context.Shipments.Select(s => new { Shipment = s, s.Orders!.Count }).ToListAsync();

        Assert.Equal(
            [
                "Lists/Orders: ID, owshiddenversion, Title, Amount, ProductNumber, Customer_owshiddenversion, Customer_City, Customer",
                "Lists/Orders: ID, owshiddenversion, Title, Amount, ProductNumber, Customer_owshiddenversion, Customer",
                "Lists/Customers: ID, owshiddenversion, Status",
                "Lists/Shipments: ID, owshiddenversion, Title, Orders",
                "Lists/Orders: ID, owshiddenversion",
            ],
            gateway.CamlRequests.Select(r => $"{gateway.ListWith(r.ListId).WebRelativeUrl}: {string.Join(", ", FieldsOf(r.ViewXml))}"));
    }

    /// <summary>A sequence without a <c>ToList</c> runs when the caller reads it. By then the query may have ended, and the List Context be gone.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData(1)]
    public async Task A_sequence_that_the_caller_reads_once_the_query_has_ended_gives_what_it_reads_of_the_customers(int? pageSize)
    {
        var (beside, included) = (new List<IEnumerable<string?>>(), new List<(Shipment Shipment, IEnumerable<string?> Cities)>());
        await using (var context = Context(Fake(pageSize)))
        {
            await foreach (var row in context.Shipments.Select(s => new { Shipment = s, Cities = s.Orders!.Select(o => o.Customer!.City) }).AsAsyncEnumerable())
            {
                Assert.Null(row.Shipment.Orders);
                beside.Add(row.Cities);
            }

            var query = context.Shipments.Include(s => s.Orders).Select(s => new { Shipment = s, Cities = s.Orders!.Select(o => $"{o.Customer!.City} {o.Customer.Status} {o.Product!.Title}") });
            await foreach (var row in query.AsAsyncEnumerable())
            {
                included.Add((row.Shipment, row.Cities));
            }
        }

        GC.Collect();
        GC.WaitForPendingFinalizers();

        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], beside);
        Assert.Equal([["Aarhus Active Desk", "Odense Closed Chair"], ["Odense Closed Chair", "  "], []], included.Select(r => r.Cities));
        Assert.All(included.SelectMany(r => r.Shipment.Orders!), o => Assert.Null(o.Customer));
    }

    /// <summary>Order 2 is on both shipments, each of which comes on a page of its own. What the Select reads of its customer is not on the order, where the caller could change it.</summary>
    [Fact]
    public async Task What_the_caller_puts_on_an_order_does_not_change_what_the_Select_reads()
    {
        await using var context = Context(Fake(pageSize: 1));
        var (atOnce, late) = (new List<List<string?>>(), new List<IEnumerable<string?>>());

        var query = context.Shipments.Include(s => s.Orders)
            .Select(s => new { Shipment = s, Cities = s.Orders!.Select(o => o.Customer!.City).ToList(), Late = s.Orders!.Select(o => o.Customer!.City) });
        await foreach (var row in query.AsAsyncEnumerable())
        {
            atOnce.Add(row.Cities);
            late.Add(row.Late);
            row.Shipment.Orders!.ForEach(o => (o.CustomerId, o.Customer) = (7, new Customer { Id = 7, City = "Nowhere" }));
        }

        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], atOnce);
        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], late);
    }

    [Theory]
    [MemberData(nameof(ReadBesideAMethod))]
    public async Task A_method_that_takes_the_whole_order_sees_no_customer_or_product_whatever_the_Select_names(string named)
    {
        await using var context = Context(Fake());

        var rows = await context.Orders.Select(BesideAMethod[named]).ToListAsync();

        Assert.Equal(3, rows.Count);
        Assert.All(rows, r => Assert.False(r.Entity));
    }

    [Fact]
    public async Task A_method_that_takes_whole_orders_of_a_shipment_sees_a_customer_only_if_it_is_included()
    {
        await using var context = Context(Fake());
        var shipments = context.Shipments;

        var beside = await shipments.Select(s => new { Seen = s.Orders!.Count(o => HasAny(o)), Cities = s.Orders!.Select(o => o.Customer!.City).ToList() }).ToListAsync();
        var included = await shipments.Include(s => s.Orders).ThenInclude(o => o.Customer).Select(s => s.Orders!.Count(o => HasAny(o))).ToListAsync();

        Assert.Equal([0, 0, 0], beside.Select(r => r.Seen));
        Assert.Equal([["Aarhus", "Odense"], ["Odense", null], []], beside.Select(r => r.Cities));
        Assert.Equal([2, 1, 0], included);
    }

    [Fact]
    public async Task An_order_and_a_shipment_that_a_Select_returns_can_be_pointed_elsewhere_and_saved()
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        var order = (await context.Orders.Select(o => new { Order = o, o.Customer!.City }).FirstAsync()).Order;
        var shipment = (await context.Shipments.Select(s => new { Shipment = s, s.Orders!.Count }).FirstAsync()).Shipment;

        order.CustomerId = 2;
        shipment.OrdersIds = [3];
        context.Orders.Update(order, o => o.CustomerId);
        context.Shipments.Update(shipment);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"CustomerId":2}""", """{"Title":"North","OrdersId":[3]}"""], gateway.WriteBatches.SelectMany(b => b.Requests).Select(r => r.Body));
    }

    /// <summary>A query without a Select leaves the collection that the class makes itself, where it is not included. Where a Site lacks the lookup, that is all there is to read.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task An_empty_collection_that_the_class_makes_itself_stays_on_the_Entity(bool isLacking)
    {
        var gateway = Fake();
        if (isLacking)
        {
            gateway.ListAt("Lists/Shipments").Columns.RemoveAll(c => c.InternalName == "Orders");
        }

        await using var context = new CratesContext(new ListContextOptions().BindSiteRole("Sales", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));

        var rows = await context.Crates.Select(c => new { Crate = c, c.Items.Count, Titles = c.Items.Select(i => i.Title).ToList() }).ToListAsync();

        Assert.Equal(isLacking ? [0, 0, 0] : [2, 2, 0], rows.Select(r => r.Count));
        Assert.Equal(isLacking ? [[], [], []] : [["Desks", "Chairs"], ["Chairs", "Lamps"], []], rows.Select(r => r.Titles));
        Assert.All(rows, r => Assert.Empty(r.Crate.Items));
    }

    /// <summary>The names of the fields a view reads.</summary>
    private static IEnumerable<string> FieldsOf(string caml) => XElement.Parse(caml).Element("ViewFields")!.Elements("FieldRef").Select(field => field.Attribute("Name")!.Value);

    /// <summary>Whether an order has its customer or its product.</summary>
    private static bool HasAny(Order order) => order.Customer is not null || order.Product is not null;

    private static string NameOf(Customer? customer) => customer?.Title ?? "nobody";

    private static Customer? Checked(Customer? customer) => customer;

    /// <summary>All that a customer holds itself; <c>null</c> for none.</summary>
    private static string? Described(Customer? customer) => customer is null ? null : $"{customer.Title}, {customer.City}, {customer.Status}, {customer.ParentId}";

    /// <summary>All that an order holds itself.</summary>
    private static string Described(Order order) => $"{order.Title}, {order.Amount}, {order.CustomerId}, {order.ProductNumber}";

    private static double AmountOf(Order order) => order.Amount!.Value;

    /// <summary>
    /// Shipment 1 of the orders 1 and 2, 2 of 2 and 3, and 3 of none. Order 1 is for Contoso in Aarhus, which is part of Fabrikam, 2 for Fabrikam in Odense, which is part of
    /// none, and 3 for nobody. The first two are of a product each, on another Site.
    /// </summary>
    private static FakeSharePointGateway Fake(int? pageSize = null)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Hub, "Lists/Products").Column("Title", FieldType.Text).Column("Number", FieldType.Text)
            .Row(8, ("Title", "Desk"), ("Number", "P-1"))
            .Row(9, ("Title", "Chair"), ("Number", "P-2"));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Customers")
            .Column("Title", FieldType.Text).Column("City", FieldType.Text).Column("Status", FieldType.Choice).Column("Mark", FieldType.Note).Column("Parent", FieldType.Lookup)
            .Row(1, ("Title", "Contoso"), ("City", "Aarhus"), ("Status", "Active"), ("Mark", "VIP"), ("Parent", Relations.Lookup(2)))
            .Row(2, ("Title", "Fabrikam"), ("City", "Odense"), ("Status", "Closed"), ("Parent", Relations.NoLookup()));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text).Column("Amount", FieldType.Number).Column("ProductNumber", FieldType.Text).Column("Customer", FieldType.Lookup)
            .Row(1,
                ("Title", "Desks"), ("Amount", 10d), ("ProductNumber", "P-1"), ("Customer", Relations.Lookup(1)), ("owshiddenversion", 1),
                ("Customer_Title", new Projected(1, "Contoso")), ("Customer_City", new Projected(1, "Aarhus")),
                ("Customer_Parent_ID", new Projected(2, "2")), ("Customer_Parent_Title", new Projected(2, "Fabrikam")), ("Customer_Parent_City", new Projected(2, "Odense")))
            .Row(2,
                ("Title", "Chairs"), ("Amount", 20d), ("ProductNumber", "P-2"), ("Customer", Relations.Lookup(2)),
                ("Customer_Title", new Projected(2, "Fabrikam")), ("Customer_City", new Projected(2, "Odense")))
            .Row(3, ("Title", "Lamps"), ("Amount", 30d), ("Customer", Relations.NoLookup()));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Shipments").Column("Title", FieldType.Text).Column("Orders", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("Title", "North"), ("Orders", Catalog.Lookups(1, 2)), ("owshiddenversion", 1))
            .Row(2, ("Title", "South"), ("Orders", Catalog.Lookups(2, 3)))
            .Row(3, ("Title", "Empty"), ("Orders", Catalog.Lookups()))
            .PageSize = pageSize;
        return gateway;
    }

    private static SalesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("Sales", new Uri(Projects.CustomerSiteUrl)).BindSiteRole("Hub", new Uri(Hub)).UseGateway(gateway));

    public sealed class Product
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Number { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? City { get; set; }
        public string? Status { get; set; }
        public object? Mark { get; set; }
        public int? ParentId { get; set; }
        public Customer? Parent { get; set; }

        public static explicit operator string?(Customer? customer) => NameOf(customer);
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? Amount { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public string? ProductNumber { get; set; }
        public Product? Product { get; set; }
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public List<int>? OrdersIds { get; set; }
        public List<Order>? Orders { get; set; }
    }

    /// <summary>What a selector makes: the Entity itself, and what it reads beside it.</summary>
    public sealed record Row<T>(T Entity, object? Read);

    public sealed class Card
    {
        public Customer? Customer { get; set; }
    }

    public sealed class Pair
    {
        public Order? Order { get; init; }
        public Customer? Customer { get; init; }
    }

    /// <summary>A shipment as another application has it, which makes its collection itself.</summary>
    public sealed class Crate
    {
        public int Id { get; set; }
        public List<Item> Items { get; set; } = [];
    }

    public sealed class Item
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    private sealed class CratesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Crate> Crates { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Item>().ToList("Lists/Orders").InSiteRole("Sales");
            model.Entity<Crate>().ToList("Lists/Shipments").InSiteRole("Sales").HasOptionalColumn(c => c.Items).HasMany(c => c.Items).ViaLookup("Orders");
        }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Product>().ToList("Lists/Products").InSiteRole("Hub");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales").HasColumnName(c => c.Mark, "Mark").HasOne(c => c.Parent).ViaLookup("Parent");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales")
                .HasOne(o => o.Customer).ViaLookup("Customer")
                .HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.Number);
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("Sales").HasMany(s => s.Orders).ViaLookup("Orders");
        }
    }
}
