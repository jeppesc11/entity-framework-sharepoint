using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Catalog;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

/// <summary>Classes whose setters keep an id and its navigation in step get both from a query, as it takes away nothing that it has read.</summary>
public sealed class SettersInStepTests
{
    [Fact]
    public async Task A_navigation_that_writes_the_id_leaves_the_id_of_a_customer_that_is_gone()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")))
            .Row(2, ("owshiddenversion", 3), ("OrderCustomer", Lookup(6)), ("Customer_owshiddenversion", null))
            .Row(3, ("OrderCustomer", NoLookup()));
        lists.Customers.Row(5, ("City", "Odense"));
        await using var context = new WritingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Customer).ToListAsync();

        Assert.Equal([(5, "Odense"), (6, null), (null, null)], orders.Select(o => (o.CustomerId, o.Customer?.City)));

        context.Orders.Update(orders[1]);
        await context.SaveChangesAsync();
        Assert.Contains("\"OrderCustomerId\":6", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task So_it_does_where_the_next_page_finds_that_none_is_there_again()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.PageSize = 1;
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Customer_Parent_ID", null))
            .Row(2, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Customer_Parent_ID", null));
        lists.Customers.Row(5, ("City", "Odense"), ("CustomerParent", Lookup(6)));
        await using var context = new WritingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Customer).ThenInclude(c => c!.Parent).ToListAsync();

        Assert.Same(orders[0].Customer, orders[1].Customer);
        Assert.Equal((6, null), (orders[0].Customer!.ParentId, orders[0].Customer!.Parent));
    }

    [Fact]
    public async Task A_navigation_that_writes_the_key_leaves_a_number_that_no_item_has()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.Row(1, ("ItemNumber", 100d)).Row(2, ("owshiddenversion", 3), ("ItemNumber", 200d)).Row(3, ("ItemNumber", null));
        lists.Stock.Row(7, ("Name", "Chair"), ("Number", 100d));
        await using var context = new WritingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Item).ToListAsync();

        Assert.Equal([(100, "Chair"), (200, null), (null, null)], orders.Select(o => (o.ItemNumber, o.Item?.Name)));

        context.Orders.Update(orders[1]);
        await context.SaveChangesAsync();
        Assert.Contains("\"ItemNumber\":200", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    /// <summary>SharePoint takes texts that differ in case, or by a space at the end, for one key, but a save would write the product's into the order.</summary>
    [Fact]
    public async Task A_navigation_that_writes_the_key_leaves_it_as_the_order_has_it_where_the_product_spells_it_in_another_way()
    {
        var (gateway, _) = Setters.Fake();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Products").Column("Number", FieldType.Text).Row(1, ("Number", "C-100"));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProductOrders").Column("Title", FieldType.Text).Column("ProductNumber", FieldType.Text)
            .Row(5, ("Title", "Chairs"), ("ProductNumber", "c-100 "), ("owshiddenversion", 2));
        await using var context = new ProductOrderContext(Setters.Options(gateway));

        var order = await context.Orders.Include(o => o.Product).FirstAsync();
        var strict = await context.StrictOrders.Include(o => o.Product).FirstAsync();

        Assert.Equal(("c-100 ", "C-100"), (order.ProductNumber, order.Product?.Number));
        Assert.Equal("C-100", strict.Product?.Number);

        order.Title = "Two chairs";
        context.Orders.Update(order);
        await context.SaveChangesAsync();
        Assert.Contains("\"ProductNumber\":\"c-100 \"", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task A_Select_reads_the_id_and_the_key_beside_the_related_items_that_are_not_there()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("ItemNumber", 100d))
            .Row(2, ("OrderCustomer", Lookup(6)), ("Customer_owshiddenversion", null), ("ItemNumber", 200d))
            .Row(3, ("OrderCustomer", NoLookup()), ("ItemNumber", null));
        lists.Stock.Row(7, ("Name", "Chair"), ("Number", 100d));
        await using var context = new WritingContext(Setters.Options(gateway));

        var orders = await context.Orders.Select(o => new { o.CustomerId, o.Customer!.City, o.ItemNumber, o.Item!.Name }).ToListAsync();

        Assert.Equal(
            [(5, "Odense", 100, "Chair"), (6, null, 200, null), (null, null, null, null)],
            orders.Select(o => (o.CustomerId, o.City, o.ItemNumber, o.Name)));
    }

    [Theory]
    [InlineData(FieldType.Choice)]
    [InlineData(FieldType.Text)]
    public async Task An_id_that_empties_the_navigation_leaves_the_item_of_the_second_level(FieldType level)
    {
        var (gateway, lists) = Setters.Fake(level);
        lists.Orders.Row(
            1,
            ("OrderCustomer", new Projected(5, "Contoso")),
            ("Customer_City", new Projected(5, "Odense")),
            ("Customer_Level", new Projected(5, "Gold")),
            ("Customer_Parent_ID", new Projected(6, "6")),
            ("Customer_Parent_City", new Projected(6, "Aarhus")),
            ("Customer_Parent_Level", new Projected(6, "Gold")));
        lists.Customers
            .Row(5, ("City", "Odense"), ("Level", "Gold"), ("CustomerParent", Lookup(6)))
            .Row(6, ("City", "Aarhus"), ("Level", "Gold"), ("CustomerParent", NoLookup()));
        await using var context = new EmptyingContext(Setters.Options(gateway));

        var order = Assert.Single(await context.Orders.Include(o => o.Customer).ThenInclude(c => c!.Parent).ToListAsync());

        Assert.Equal((5, 6), (order.CustomerId, order.Customer!.ParentId));
        Assert.Equal(("Gold", "Aarhus", "Gold"), (order.Customer.Level, order.Customer.Parent?.City, order.Customer.Parent?.Level));
    }

    [Fact]
    public async Task A_lookup_with_several_values_is_read_with_its_items_whichever_setter_writes_the_other()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderExtras", Lookups(8, 7)))
            .Row(2, ("OrderExtras", Lookups()));
        lists.Stock.Row(7, ("Name", "Chair")).Row(8, ("Name", "Table"));
        await using var writing = new WritingContext(Setters.Options(gateway));
        await using var emptying = new EmptyingContext(Setters.Options(gateway));

        var written = await writing.Orders.Include(o => o.Extras).ToListAsync();
        var emptied = await emptying.Orders.Include(o => o.Extras).ToListAsync();
        var selected = await writing.Orders.Select(o => new { o.ExtraIds, Names = o.Extras!.Select(e => e.Name).ToList() }).ToListAsync();

        Assert.Equal([[8, 7], []], written.Select(o => o.ExtraIds!));
        Assert.Equal([["Table", "Chair"], []], written.Select(o => o.Extras!.Select(e => e.Name)));
        Assert.Equal([[8, 7], []], emptied.Select(o => o.ExtraIds!));
        Assert.Equal([["Table", "Chair"], []], emptied.Select(o => o.Extras!.Select(e => e.Name)));
        Assert.Equal([[8, 7], []], selected.Select(o => o.ExtraIds!));
        Assert.Equal([["Table", "Chair"], []], selected.Select(o => o.Names));
    }

    [Fact]
    public async Task An_order_that_the_query_reads_again_for_another_keeps_what_was_included_on_it()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", new Projected(5, "Contoso")), ("Customer_City", new Projected(5, "Odense")), ("ItemNumber", 100d), ("OrderExtras", Lookups(8, 7)))
            .Row(2, ("OrderCustomer", NoLookup()), ("ReplacedId", 1d));
        lists.Customers.Row(5, ("City", "Odense"));
        lists.Stock.Row(7, ("Name", "Chair"), ("Number", 100d)).Row(8, ("Name", "Table"), ("Number", 200d));
        await using var context = new EmptyingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Customer).Include(o => o.Item).Include(o => o.Extras).Include(o => o.Replaced).ToListAsync();

        var order = orders[0];
        Assert.Same(order, orders[1].Replaced);
        Assert.Equal((5, "Contoso", "Odense"), (order.CustomerId, order.CustomerShown?.LookupValue, order.Customer?.City));
        Assert.Equal((100, "Chair"), (order.ItemNumber, order.Item?.Name));
        Assert.Equal([8, 7], order.ExtraIds);
        Assert.Equal(["Table", "Chair"], order.Extras?.Select(e => e.Name));
    }

    [Fact]
    public async Task A_navigation_whose_getter_throws_while_it_is_empty_is_filled()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Due", ThrowingOrder.FirstDue))
            .Row(2, ("OrderCustomer", NoLookup()), ("Due", ThrowingOrder.FirstDue));
        lists.Customers.Row(5, ("City", "Odense"));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Customer).ToListAsync();

        Assert.Equal("Odense", orders[0].Customer.City);
        Assert.Throws<InvalidOperationException>(() => orders[1].Customer);
    }

    [Fact]
    public async Task A_navigation_whose_getter_throws_while_it_is_empty_leaves_the_id_and_the_key_that_lead_nowhere()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.Row(1, ("owshiddenversion", 3), ("OrderCustomer", Lookup(6)), ("Customer_owshiddenversion", null), ("ItemNumber", 200d));
        lists.Stock.Row(7, ("Name", "Chair"), ("Number", 100d));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        var order = await context.Keeping.Include(o => o.Customer).Include(o => o.Item).SingleAsync(o => o.Id == 1);
        var beside = await context.Keeping.Select(o => new { Order = o, o.Customer, o.Item }).FirstAsync();

        Assert.Equal((6, 200), (order.CustomerId, order.ItemNumber));
        Assert.Equal((6, 200), (beside.Order.CustomerId, beside.Order.ItemNumber));
        Assert.Throws<InvalidOperationException>(() => order.Customer);

        context.Keeping.Update(order);
        await context.SaveChangesAsync();
        var body = Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body;
        Assert.Contains("\"OrderCustomerId\":6", body);
        Assert.Contains("\"ItemNumber\":200", body);
    }

    [Fact]
    public async Task A_navigation_that_takes_no_null_is_included_where_an_order_has_no_customer()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")))
            .Row(2, ("OrderCustomer", NoLookup()));
        lists.Customers.Row(5, ("City", "Odense"));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        var orders = await context.Demanding.Include(o => o.Customer).ToListAsync();

        Assert.Equal("Odense", orders[0].Customer.City);
        Assert.Throws<InvalidOperationException>(() => orders[1].Customer);
    }

    [Fact]
    public async Task A_Select_reads_through_a_navigation_whose_getter_throws_while_it_is_empty()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Due", ThrowingOrder.FirstDue))
            .Row(2, ("OrderCustomer", NoLookup()), ("Due", ThrowingOrder.FirstDue));
        lists.Customers.Row(5, ("City", "Odense"), ("CustomerParent", NoLookup()));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        Assert.Equal(["Odense", null], await context.Orders.Select(o => o.Customer.City).ToListAsync());
        Assert.Equal(["Odense", null], (await context.Orders.Select(o => o.Customer).ToListAsync()).Select(customer => customer?.City));
        Assert.Equal([true, false], await context.Orders.Select(o => o.Customer != null).ToListAsync());
        Assert.Equal(["Odense", null], await context.Orders.Include(o => o.Customer).Select(o => o.Customer.City).ToListAsync());

        var beside = await context.Orders.Select(o => new { Order = o, o.Customer.City }).ToListAsync();
        Assert.Equal(["Odense", null], beside.Select(one => one.City));
        Assert.Throws<InvalidOperationException>(() => beside[0].Order.Customer);

        var included = await context.Orders.Include(o => o.Customer).Select(o => new { Order = o, o.Customer.City }).ToListAsync();
        Assert.Equal(["Odense", null], included.Select(one => one.City));
        Assert.Equal("Odense", included[0].Order.Customer.City);
    }

    [Fact]
    public async Task A_Select_leaves_nothing_on_an_order_whose_getter_makes_an_item_where_there_is_none()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.Row(1, ("ItemNumber", 100d)).Row(2, ("ItemNumber", 200d));
        lists.Stock.Row(7, ("Name", "Chair"), ("Number", 100d));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        var orders = await context.Made.Select(o => new { Order = o, o.Item.Name }).ToListAsync();

        Assert.Equal([("Chair", false), (null, false)], orders.Select(one => (one.Name, one.Order.HasItem())));
    }

    [Fact]
    public async Task A_customer_whose_navigation_throws_while_it_is_empty_may_come_on_a_later_page_again()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.PageSize = 1;
        lists.Orders
            .Row(1, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Customer_Parent_ID", null), ("Due", ThrowingOrder.FirstDue))
            .Row(2, ("OrderCustomer", Lookup(5)), ("Customer_City", new Projected(5, "Odense")), ("Customer_Parent_ID", null), ("Due", ThrowingOrder.FirstDue));
        lists.Customers.Row(5, ("City", "Odense"), ("CustomerParent", NoLookup()));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        var orders = await context.Orders.Include(o => o.Customer).ThenInclude(c => c.Parent).ToListAsync();

        Assert.Same(orders[0].Customer, orders[1].Customer);
        Assert.Throws<InvalidOperationException>(() => orders[1].Customer.Parent);
    }

    [Fact]
    public async Task An_order_whose_navigation_throws_while_it_is_empty_is_saved()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.Row(1, ("owshiddenversion", 3), ("OrderCustomer", Lookup(5)), ("Due", DateTime.SpecifyKind(ThrowingOrder.FirstDue, DateTimeKind.Utc)));
        await using var context = new ThrowingContext(Setters.Options(gateway));
        var order = await context.Orders.FirstAsync();
        order.CustomerId = 6;

        context.Orders.Update(order);
        context.Orders.Add(new ThrowingOrder { CustomerId = 7, Due = order.Due });
        await context.SaveChangesAsync();

        var bodies = Assert.Single(gateway.WriteBatches).Requests.Select(request => request.Body).ToList();
        Assert.Contains("\"OrderCustomerId\":6", bodies[0]);
        Assert.Contains("\"OrderCustomerId\":7", bodies[1]);
    }

    [Fact]
    public async Task A_date_is_read_as_the_moment_in_UTC_that_it_is_also_over_one_that_only_looks_the_same()
    {
        var (gateway, lists) = Setters.Fake();
        lists.Orders.Row(1, ("OrderCustomer", NoLookup()), ("Due", DateTime.SpecifyKind(ThrowingOrder.FirstDue, DateTimeKind.Utc)));
        await using var context = new ThrowingContext(Setters.Options(gateway));

        Assert.Equal(DateTimeKind.Utc, Assert.Single(await context.Orders.ToListAsync()).Due.Kind);
    }
}
