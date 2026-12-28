using PnP.Core.Model.SharePoint;
using FakeList = SharePoint.Lists.Tests.FakeSharePointGateway.FakeList;

namespace SharePoint.Lists.Tests;

/// <summary>How the Sites differ from the model, as objects: what an application shows of many Sites, or corrects them by.</summary>
public sealed class ModelDeviationTests
{
    private static readonly Uri Hub = new("https://contoso.sharepoint.com/sites/hub");
    private static readonly Uri Sweden = new("https://contoso.sharepoint.com/sites/sales-sweden");

    private readonly FakeSharePointGateway _gateway = new();

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? Total { get; set; }
        public string? Number { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public Customer? Payer { get; set; }
    }

    /// <summary>The orders again, as another part of the application needs them.</summary>
    public sealed class OrderNote
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Approver { get; set; }
    }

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

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales")
                .HasReadOnlyColumn(o => o.Number)
                .HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId)
                .HasOne(o => o.Payer).ViaLookup("Payer");
            model.Entity<OrderNote>().ToList("Lists/Orders").InSiteRole("Sales");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            model.Entity<Product>().ToListWithTitle("All products").InSiteRole("Hub");
        }
    }

    [Fact]
    public async Task There_are_none_where_the_Sites_fit_the_model()
    {
        AddLists();
        await using var context = Context();

        Assert.Empty(await context.GetModelDeviationsAsync());
        Assert.Empty(_gateway.CamlRequests);
    }

    [Fact]
    public async Task Each_names_its_Site_List_and_column_and_says_what_the_error_of_ValidateModelAsync_does()
    {
        _gateway.AddList(Sweden.AbsoluteUri, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Total", FieldType.Text)
            .Column("Number", FieldType.Text)
            .Column("Customer", FieldType.Lookup, allowsMultipleValues: true)
            .Column("Payer", FieldType.Lookup)
            .Column("Region", FieldType.Text, required: true);
        await using var context = Context();

        var found = await context.GetModelDeviationsAsync();

        var stopsAll = found.Where(deviation => !deviation.StopsOnlyAdds).ToList();
        Assert.Equal(
            [
                (Sweden, "Lists/Orders", "Total"),
                (Sweden, "Lists/Orders", "Customer"),
                (Sweden, "Lists/Orders", "Approver"),
                (Sweden, "Lists/Customers", null),
                (Hub, "title 'All products'", null),
            ],
            stopsAll.Select(deviation => (deviation.Site, deviation.List, deviation.Column)));
        string[] sentences =
        [
            $"Column 'Total' of List Lists/Orders on Site {Sweden} is of type Text, which is not compatible with property 'Order.Total' of type Double?.",
            $"Column 'Customer' of List Lists/Orders on Site {Sweden} is a multi-value lookup column, which cannot back the single navigation of Lookup Relationship 'Order.Customer'.",
            $"List Lists/Orders on Site {Sweden} has no column 'Approver' for property 'OrderNote.Approver'.",
            $"List Lists/Customers of Entity 'Customer' (Site Role Sales) does not exist on Site {Sweden}, or whoever is signed in may have no access to it.",
            $"List title 'All products' of Entity 'Product' (Site Role Hub) does not exist on Site {Hub}, or whoever is signed in may have no access to it.",
        ];
        Assert.Equal(sentences, stopsAll.Select(deviation => deviation.ToString()));

        // The error has these, and nothing of the column that stops only an Add.
        Assert.Equal(["Region", "Region"], found.Except(stopsAll).Select(deviation => deviation.Column));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());
        Assert.Equal(
            $"The Sites bound to List Context 'SalesContext' deviate from its model (5 deviations):{string.Concat(sentences.Select(sentence => $"{Environment.NewLine}- {sentence}"))}",
            error.Message);
    }

    private static readonly Dictionary<string, Action<FakeList>> Required = new()
    {
        ["no property maps it"] = orders => orders.Column("Region", FieldType.Text, required: true),
        ["it is only read"] = orders => Require(orders, "Number"),
        ["its lookup has no property for the id"] = orders => Require(orders, "Payer"),
        ["it has a default value"] = orders => orders.Column("Region", FieldType.Text, required: true, defaultValue: "North"),
        ["it is hidden"] = orders => orders.Column("Region", FieldType.Text, required: true, hidden: true),
        ["SharePoint marks it read-only"] = orders => orders.Column("Region", FieldType.Text, required: true, readOnlyField: true),
        ["SharePoint calculates it"] = orders => orders.Column("Region", FieldType.Calculated, required: true),
        ["a property is written to it"] = orders => Require(orders, "Total"),
        ["the id of its lookup is written to it"] = orders => Require(orders, "Customer"),
    };

    /// <summary>That an Add is refused for the same columns shows that the two go by one rule.</summary>
    [Theory]
    [InlineData("no property maps it", "Region", "Order maps no property to it")]
    [InlineData("it is only read", "Number", "the model marks it read-only with HasReadOnlyColumn")]
    [InlineData("its lookup has no property for the id", "Payer", "Order maps no property to it")]
    [InlineData("it has a default value", null, null)]
    [InlineData("it is hidden", null, null)]
    [InlineData("SharePoint marks it read-only", null, null)]
    [InlineData("SharePoint calculates it", null, null)]
    [InlineData("a property is written to it", null, null)]
    [InlineData("the id of its lookup is written to it", null, null)]
    public async Task A_required_column_that_every_Add_leaves_empty_stops_only_those(string which, string? column, string? why)
    {
        Required[which](AddLists());
        await using var context = Context();

        var ofOrder = (await context.GetModelDeviationsAsync()).Where(deviation => deviation.ToString().Contains("'Order'", StringComparison.Ordinal)).ToList();

        await context.ValidateModelAsync();
        context.Set<Order>().Add(new Order { Title = "Chairs", Total = 100, CustomerId = 7 });
        var refused = await Record.ExceptionAsync(() => context.SaveChangesAsync());
        if (column is null)
        {
            Assert.Empty(ofOrder);
            Assert.Null(refused);
            return;
        }

        var deviation = Assert.Single(ofOrder);
        Assert.Equal((Sweden, "Lists/Orders", column, true), (deviation.Site, deviation.List, deviation.Column, deviation.StopsOnlyAdds));
        Assert.Equal(
            $"Column '{column}' of List Lists/Orders on Site {Sweden} is required and has no default value, but {why}, so every Add of 'Order' is refused. " +
            "Map a property to it that can be written, and give it a value, or give the column a default value in SharePoint.",
            deviation.ToString());
        Assert.Contains($"required column '{column}' is left empty, since {why}", Assert.IsType<InvalidOperationException>(refused).Message);
    }

    [Fact]
    public async Task What_stops_only_Adds_stops_no_query_and_no_Update()
    {
        AddLists().Column("Region", FieldType.Text, required: true).Row(1, ("Title", "Chairs"), ("owshiddenversion", 1));
        await using var context = Context();
        Assert.All(await context.GetModelDeviationsAsync(), deviation => Assert.True(deviation.StopsOnlyAdds));

        var order = await context.Set<Order>().SingleAsync();
        order.Title = "Tables";
        context.Set<Order>().Update(order);

        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task Two_Entities_on_one_List_each_have_their_own()
    {
        var orders = AddLists();
        orders.Columns.RemoveAll(column => column.InternalName == "Total");
        Require(orders, "Approver");
        await using var context = Context();

        var found = await context.GetModelDeviationsAsync();

        // Only Order has a total, and only it leaves the approver out. A List is read once, however many Entities it has.
        Assert.Equal([("Total", false), ("Approver", true)], found.Select(deviation => (deviation.Column, deviation.StopsOnlyAdds)));
        Assert.All(found, deviation => Assert.Contains("'Order", deviation.ToString()));
        Assert.Equal(3, _gateway.SchemaRequests.Count());
    }

    /// <summary>No Add to a library is ever saved, on any Site: a file needs content. So its name says nothing of how this Site differs.</summary>
    [Fact]
    public async Task The_name_of_a_file_is_none()
    {
        AddLists().Column("FileLeafRef", FieldType.File, required: true);
        await using var context = Context();

        Assert.Empty(await context.GetModelDeviationsAsync());
    }

    [Fact]
    public async Task What_was_corrected_in_the_meantime_is_seen()
    {
        var orders = AddLists().Column("Region", FieldType.Text, required: true);
        await using var context = Context();
        Assert.Equal(2, (await context.GetModelDeviationsAsync()).Count);

        orders.Columns.RemoveAll(column => column.InternalName == "Region");

        Assert.Empty(await context.GetModelDeviationsAsync());
    }

    /// <summary>Gives the Sites the Lists of the model, and returns that of the orders.</summary>
    private FakeList AddLists()
    {
        _gateway.AddList(Hub.AbsoluteUri, "Lists/Products", "All products").Column("Title", FieldType.Text);
        _gateway.AddList(Sweden.AbsoluteUri, "Lists/Customers").Column("Title", FieldType.Text);
        return _gateway.AddList(Sweden.AbsoluteUri, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Total", FieldType.Number)
            .Column("Number", FieldType.Text)
            .Column("Customer", FieldType.Lookup)
            .Column("Payer", FieldType.Lookup)
            .Column("Approver", FieldType.Text);
    }

    /// <summary>Makes a column of the List a required one.</summary>
    private static void Require(FakeList list, string column)
    {
        var index = list.Columns.FindIndex(c => c.InternalName == column);
        list.Columns[index] = list.Columns[index] with { Required = true };
    }

    private SalesContext Context() =>
        new(new ListContextOptions().BindSiteRole("Hub", Hub).BindSiteRole("Sales", Sweden).UseGateway(_gateway));
}
