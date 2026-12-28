using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The ids that a change writes to a lookup or a Person column. No item and no person has one of 0 or less, so such an id is refused
/// before anything is written: it is that of an item not saved yet, or of a property that was never set.
/// </summary>
public sealed class WrittenIdTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>The columns that are written by id: one id or several, of items or of people.</summary>
    private static readonly string[] Columns = ["Customer", "Products", "Seller", "Helpers"];

    [Fact]
    public async Task The_id_of_an_item_not_saved_yet_fails_the_save_before_any_write_and_is_sent_once_that_item_has_one()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var customer = new Customer { Title = "Tailspin Toys" };
        var order = new Order { Title = "Lamps", CustomerId = customer.Id };
        context.Customers.Add(customer);
        context.Orders.Add(order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Cannot add a new Order in List Lists/Orders", error.Message);
        Assert.Contains("'Order.CustomerId', written to lookup column 'Customer', holds the id 0, which no item has", error.Message);
        Assert.Contains("A new Customer has no id until it is saved, so save it first", error.Message);
        Assert.Empty(gateway.WriteBatches);

        Assert.True(context.DiscardPendingChange(order));
        await context.SaveChangesAsync();
        order.CustomerId = customer.Id;
        context.Orders.Add(order);
        await context.SaveChangesAsync();
        Assert.Equal(
            """{"Title":"Lamps","SellerId":null,"HelpersId":[],"CustomerId":1,"ProductsId":[]}""",
            Assert.Single(gateway.WriteBatches.Last().Requests).Body);
    }

    public static TheoryData<string, int, bool> IdsOfNothing
    {
        get
        {
            var data = new TheoryData<string, int, bool>();
            foreach (var column in Columns)
            {
                data.Add(column, 0, false);
                data.Add(column, 0, true);
                data.Add(column, -1, false);
                data.Add(column, -1, true);
            }

            return data;
        }
    }

    [Theory]
    [MemberData(nameof(IdsOfNothing))]
    public async Task An_id_of_0_or_less_alone_or_beside_good_ones_fails_the_save_before_any_write_whether_or_not_the_column_is_required(string column, int id, bool required)
    {
        var (gateway, orders) = Fake();
        Change(orders, column, c => c with { Required = required });
        await using var context = Context(gateway);
        var order = Valid();
        var property = Give(order, column, id);
        context.Orders.Add(Valid());
        context.Orders.Add(order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        var (kind, holder) = column is "Customer" or "Products" ? ("lookup", "item") : ("Person", "person");
        Assert.Contains("Cannot add a new Order in List Lists/Orders", error.Message);
        Assert.Contains($"'Order.{property}', written to {kind} column '{column}', holds the id {id}, which no {holder} has", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    public static TheoryData<string, string> ChangesOfAColumn
    {
        get
        {
            var data = new TheoryData<string, string>();
            foreach (var column in Columns)
            {
                data.Add(column, "Add of some columns");
                data.Add(column, "Update of some columns");
                data.Add(column, "whole Update");
                data.Add(column, "Overwrite");
            }

            return data;
        }
    }

    [Theory]
    [MemberData(nameof(ChangesOfAColumn))]
    public async Task An_id_of_0_fails_every_kind_of_change_that_writes_the_column(string column, string change)
    {
        var (gateway, orders) = Fake();
        orders.Row(5, ("Title", "Read"), ("Customer", Relations.Lookup(1)), ("Products", Catalog.Lookups(1, 2)), ("Seller", People.Person(3)), ("Helpers", People.Persons(4)), ("owshiddenversion", 1));
        await using var context = Context(gateway);
        var order = change == "Add of some columns" ? Valid() : Assert.Single(await context.Orders.ToListAsync());
        var property = Give(order, column, 0);
        switch (change)
        {
            case "Add of some columns": context.Orders.Add(order, o => new { o.CustomerId, o.ProductIds, o.Seller, o.Helpers }); break;
            case "Update of some columns": context.Orders.Update(order, o => new { o.CustomerId, o.ProductIds, o.Seller, o.Helpers }); break;
            case "whole Update": context.Orders.Update(order); break;
            default: context.Orders.Update(order, o => new { o.CustomerId, o.ProductIds, o.Seller, o.Helpers }, overwrite: true); break;
        }

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains($"'Order.{property}'", error.Message);
        Assert.Contains("holds the id 0", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>A required column takes no empty value either, so there the error does not advise one.</summary>
    [Theory]
    [InlineData("Customer", false, "A new Customer has no id until it is saved, so save it first and use its id then, or set null for none. Nothing was sent.")]
    [InlineData("Products", false, "A new Product has no id until it is saved, so save it first and use its id then, or leave it out. Nothing was sent.")]
    [InlineData("Seller", false, "Get the id with EnsureUsersAsync, or set null for none. Nothing was sent.")]
    [InlineData("Helpers", false, "Get the id with EnsureUsersAsync, or leave it out. Nothing was sent.")]
    [InlineData("Customer", true, "A new Customer has no id until it is saved, so save it first and use its id then. Nothing was sent.")]
    [InlineData("Helpers", true, "Get the id with EnsureUsersAsync. Nothing was sent.")]
    public async Task The_error_says_what_to_do_instead(string column, bool required, string whatToDo)
    {
        var (gateway, orders) = Fake();
        Change(orders, column, c => c with { Required = required });
        await using var context = Context(gateway);
        var order = Valid();
        Give(order, column, 0);
        context.Orders.Add(order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains($"{whatToDo} The Add stays registered. ", error.Message);
    }

    [Theory]
    [InlineData(nameof(PlainOrder.CustomerId))]
    [InlineData(nameof(PlainOrder.Seller))]
    public async Task An_int_that_was_never_set_is_refused_too_and_the_error_says_to_make_it_one_that_can_be_null(string neverSet)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        context.PlainOrders.Add(neverSet == nameof(PlainOrder.Seller) ? new PlainOrder { CustomerId = 1 } : new PlainOrder { Seller = 3 });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains($"'PlainOrder.{neverSet}'", error.Message);
        Assert.Contains(", or set null for none. Make the property an int?: an int cannot be null, and is 0 until it is set. Nothing was sent. The Add stays registered. ", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>It is that of a user or a group that PnP.Core has not loaded. PnP.Core makes no value with an id below -1, the one of an empty column.</summary>
    [Fact]
    public async Task A_person_value_with_the_id_0_is_refused_too_alone_and_beside_good_ones()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        foreach (var order in new PersonValueOrder[] { new() { Seller = People.Person(0) }, new() { Helpers = People.Persons(4, 0) } })
        {
            context.PersonValueOrders.Add(order);

            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains($"'PersonValueOrder.{(order.Seller is null ? "Helpers" : "Seller")}'", error.Message);
            Assert.Contains("holds a person without a user id", error.Message);
            context.DiscardPendingChange(order);
        }

        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>The value of an empty column stands for nobody by itself, but beside others for somebody who has no id, and leaving them out would lose them without a word.</summary>
    [Theory]
    [InlineData(4, -1)]
    [InlineData(-1, 4)]
    [InlineData(-1, -1)]
    public async Task A_person_value_with_the_id_of_an_empty_column_is_refused_beside_others(int first, int second)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        context.PersonValueOrders.Add(new PersonValueOrder { Helpers = People.Persons(first, second) });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Equal("Helpers", error.PropertyName);
        Assert.Contains("'PersonValueOrder.Helpers', written to column 'Helpers', holds a person without a user id", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task Something_else_than_a_person_beside_good_ones_is_refused_rather_than_left_out()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        context.PersonValueOrders.Add(new PersonValueOrder { Helpers = new FieldValueCollection([People.Person(4), new FieldLookupValue(5)]) });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("PersonValueOrder.Helpers", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>SharePoint gives an empty Person column as a person value with the id -1.</summary>
    [Fact]
    public async Task Null_an_empty_list_and_an_empty_person_value_are_saved_as_none()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        context.Orders.Add(new Order());
        context.Orders.Add(new Order { ProductIds = [], Helpers = [] });
        context.PersonValueOrders.Add(new PersonValueOrder { Seller = People.Nobody(), Helpers = People.Persons(-1) });
        await context.SaveChangesAsync();

        Assert.Equal(
            [
                """{"Title":null,"SellerId":null,"HelpersId":[],"CustomerId":null,"ProductsId":[]}""",
                """{"Title":null,"SellerId":null,"HelpersId":[],"CustomerId":null,"ProductsId":[]}""",
                """{"SellerId":null,"HelpersId":[]}""",
            ],
            Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_number_may_be_0_also_in_a_required_column(bool required)
    {
        var (gateway, orders) = Fake();
        Change(orders, "Discount", c => c with { Required = required });
        await using var context = Context(gateway);

        context.PlainOrders.Add(new PlainOrder { CustomerId = 1, Seller = 3 });
        await context.SaveChangesAsync();

        Assert.Equal("""{"SellerId":3,"Discount":0,"CustomerId":1}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task An_id_of_0_does_not_stop_an_Update_that_names_other_columns()
    {
        var (gateway, orders) = Fake();
        orders.Row(5, ("Title", "Read"), ("owshiddenversion", 1));
        await using var context = Context(gateway);
        var order = Assert.Single(await context.Orders.ToListAsync());

        (order.Title, order.CustomerId, order.ProductIds, order.Seller, order.Helpers) = ("Renamed", 0, [0], 0, [0]);
        context.Orders.Update(order, o => o.Title);
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"Renamed"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    /// <summary>Only the List's schema tells that such a column is not written, so the ids are looked at once that is read.</summary>
    [Fact]
    public async Task An_id_of_0_does_not_stop_a_whole_change_that_leaves_the_column_out_since_SharePoint_marks_it_read_only()
    {
        var (gateway, orders) = Fake();
        Change(orders, "Customer", c => c with { ReadOnlyField = true });
        Change(orders, "Seller", c => c with { ReadOnlyField = true });
        await using var context = Context(gateway);

        context.PlainOrders.Add(new PlainOrder { Discount = 10 });
        await context.SaveChangesAsync();

        Assert.Equal("""{"Discount":10}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    /// <summary>An order with an id in every column that holds one.</summary>
    private static Order Valid() => new() { Title = "Lamps", CustomerId = 1, ProductIds = [1, 2], Seller = 3, Helpers = [4] };

    /// <summary>Gives an order an id for one of its columns, among good ones where that holds several, and returns the property that has it.</summary>
    private static string Give(Order order, string column, int id)
    {
        switch (column)
        {
            case "Customer": order.CustomerId = id; return nameof(Order.CustomerId);
            case "Products": order.ProductIds = [1, id, 2]; return nameof(Order.ProductIds);
            case "Seller": order.Seller = id; return nameof(Order.Seller);
            default: order.Helpers = [4, id]; return nameof(Order.Helpers);
        }
    }

    private static void Change(FakeSharePointGateway.FakeList list, string column, Func<ColumnSchema, ColumnSchema> change)
    {
        var index = list.Columns.FindIndex(c => c.InternalName == column);
        list.Columns[index] = change(list.Columns[index]);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Customers").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Products").Column("Title", FieldType.Text);
        var orders = gateway.AddList(SiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Customer", FieldType.Lookup)
            .Column("Products", FieldType.Lookup, allowsMultipleValues: true)
            .Column("Seller", FieldType.User)
            .Column("Helpers", FieldType.User, allowsMultipleValues: true)
            .Column("Discount", FieldType.Number);
        return (gateway, orders);
    }

    private static OrdersContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Product
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    /// <summary>An order whose ids can be null, as the scaffold tool writes one.</summary>
    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public IReadOnlyList<int>? ProductIds { get; set; }
        public IReadOnlyList<Product>? Products { get; set; }
        public int? Seller { get; set; }
        public IReadOnlyList<int>? Helpers { get; set; }
    }

    /// <summary>An order in a class of somebody's own, whose ids and number cannot be null.</summary>
    public sealed class PlainOrder
    {
        public int Id { get; set; }
        public int CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public int Seller { get; set; }
        public int Discount { get; set; }
    }

    /// <summary>An order with its people as PnP.Core's person values.</summary>
    public sealed class PersonValueOrder
    {
        public int Id { get; set; }
        public IFieldUserValue? Seller { get; set; }
        public IFieldValueCollection? Helpers { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Customer> Customers { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<PlainOrder> PlainOrders { get; set; } = null!;
        public ListSet<PersonValueOrder> PersonValueOrders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Product>().ToList("Lists/Products").InSiteRole("CustomerSite");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(o => o.Customer).ViaLookup("Customer")
                .HasMany(o => o.Products).ViaLookup("Products");
            model.Entity<PlainOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
            model.Entity<PersonValueOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite");
        }
    }
}
