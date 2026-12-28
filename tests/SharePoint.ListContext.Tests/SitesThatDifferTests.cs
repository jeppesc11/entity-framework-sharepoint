using System.Text.Json.Nodes;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using FakeList = SharePoint.Lists.Tests.FakeSharePointGateway.FakeList;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Two Sites of one Site Role whose Lists are not quite alike. Each goes by the columns of its own, whether the other was read before it or not.
/// </summary>
public sealed class SitesThatDifferTests
{
    private const string Here = "https://contoso.sharepoint.com/sites/sales-sweden";
    private const string There = "https://contoso.sharepoint.com/sites/sales-denmark";
    private const string Item = "0x01000BA83F2F53375E4093EF91345230A0DD";
    private const string Rush = "0x0100A1B2C3D4E5F60718293A4B5C6D7E8F900000026D7C423A7439FFCC2EDED7729E12";

    private readonly FakeSharePointGateway _gateway = new();

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public string? Number { get; set; }
        public double? Total { get; set; }
        public string? ContentTypeId { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? City { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales").HasOne(o => o.Customer).ViaLookup("Customer");
        }
    }

    /// <summary>What only this Site's List is like, an order that cannot be saved there for it, why not, and the property that another value would correct, if one does.</summary>
    private static readonly Dictionary<string, (Action<FakeList> Make, Func<Order> Order, string Why, string? Property)> Refused = new()
    {
        ["a choice is not there"] = (
            orders => Replace(orders, new("Stage", FieldType.Choice) { Choices = ["Planned", "Closed"] }),
            () => new Order { Title = "Chairs", Stage = "In progress" },
            "holds 'In progress', which is not among the choices of Choice column 'Stage': Planned, Closed",
            nameof(Order.Stage)),
        ["a content type is not there"] = (
            orders => orders.ContentTypes.RemoveAll(type => type.Id == Rush),
            () => new Order { Title = "Chairs", ContentTypeId = Rush },
            $"holds '{Rush}', which is no content type of the List",
            nameof(Order.ContentTypeId)),
        ["a column of the class is required"] = (
            orders => Replace(orders, new("Total", FieldType.Number) { Required = true }),
            () => new Order { Title = "Chairs" },
            "leaves required column 'Total' empty",
            nameof(Order.Total)),
        ["a column that the class does not have is required"] = (
            orders => orders.Column("Approver", FieldType.Text, required: true),
            () => new Order { Title = "Chairs" },
            "required column 'Approver' is left empty, since Order maps no property to it",
            null),
        ["a column has the name that the id of a lookup is written by"] = (
            orders => orders.Column("CustomerId", FieldType.Number),
            () => new Order { Title = "Chairs", CustomerId = 1 },
            "writes column 'Customer' by id, which SharePoint's REST API calls 'CustomerId'",
            null),
    };

    public static TheoryData<string, bool> RefusedInBothOrders()
    {
        var cases = new TheoryData<string, bool>();
        foreach (var here in Refused.Keys)
        {
            cases.Add(here, false);
            cases.Add(here, true);
        }

        return cases;
    }

    [Theory]
    [MemberData(nameof(RefusedInBothOrders))]
    public async Task A_save_is_refused_for_what_only_this_Site_lacks_or_requires(string here, bool otherSiteIsReadFirst)
    {
        var (make, order, why, property) = Refused[here];
        AddLists(There);
        make(AddLists(Here));
        if (otherSiteIsReadFirst)
        {
            await using var first = On(There);
            await first.Orders.ToListAsync();
        }

        await using var context = On(Here);
        context.Orders.Add(order());
        var error = await Assert.ThrowsAnyAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Equal(property is null ? typeof(InvalidOperationException) : typeof(InvalidChangeException), error.GetType());
        Assert.Equal(property, (error as InvalidChangeException)?.PropertyName);
        Assert.Contains(why, error.Message);
        Assert.Contains(Here, error.Message);
        Assert.Empty(_gateway.WriteBatches);

        // Nothing is wrong with the same order on the other Site.
        await using var other = On(There);
        other.Orders.Add(order());
        Assert.Equal(1, await other.SaveChangesAsync());
    }

    [Fact]
    public async Task Validating_the_model_says_nothing_of_choices_and_content_types_nor_of_columns_that_are_required_or_read_only()
    {
        var orders = AddLists(Here);
        Replace(orders, new("Stage", FieldType.Choice) { Choices = [] });
        Replace(orders, new("Number", FieldType.Text) { ReadOnlyField = true });
        Replace(orders, new("Total", FieldType.Number) { Required = true });
        orders.Column("Approver", FieldType.Text, required: true);
        orders.ContentTypes.Clear();
        await using var context = On(Here);

        await context.ValidateModelAsync();
    }

    [Theory]
    [InlineData(Here, false)]
    [InlineData(Here, true)]
    [InlineData(There, false)]
    [InlineData(There, true)]
    public async Task A_whole_Add_or_Update_leaves_out_what_SharePoint_sets_on_this_Site_but_not_what_it_sets_on_another(string setsIt, bool otherSiteIsReadFirst)
    {
        var orders = new[] { Here, There }.ToDictionary(site => site, site => AddLists(site))[setsIt];
        Replace(orders, new("Number", FieldType.Text) { ReadOnlyField = true });
        Replace(orders, new("Total", FieldType.Calculated));
        if (otherSiteIsReadFirst)
        {
            await using var first = On(There);
            await first.Orders.ToListAsync();
        }

        await using var context = On(Here);
        var order = new Order { Title = "Chairs", Number = "A-1", Total = 100 };
        context.Orders.Add(order);
        await context.SaveChangesAsync();
        context.Orders.Update(order);
        await context.SaveChangesAsync();

        string[] written = setsIt == Here ? ["Title", "Stage", "CustomerId"] : ["Title", "Stage", "Number", "Total", "CustomerId"];
        Assert.Equal(2, _gateway.WriteBatches.Count());
        Assert.All(
            _gateway.WriteBatches.Select(batch => batch.Requests.Single()),
            request => Assert.Equal(written, JsonNode.Parse(request.Body!)!.AsObject().Select(value => value.Key)));
    }

    /// <summary>A join brings a line of text along, but not a choice, which takes a request of its own.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_query_is_planned_by_the_types_of_the_columns_on_this_Site(bool otherSiteIsReadFirst)
    {
        AddLists(There);
        AddLists(Here, city: FieldType.Choice);
        if (otherSiteIsReadFirst)
        {
            Assert.Equal([QueryPlanStepKind.Query], await StepsAsync(There));
        }

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch], await StepsAsync(Here));
        Assert.Equal([QueryPlanStepKind.Query], await StepsAsync(There));

        async Task<IEnumerable<QueryPlanStepKind>> StepsAsync(string site)
        {
            await using var context = On(site);
            return (await context.Orders.Include(o => o.Customer).ToQueryPlanAsync()).Steps.Select(step => step.Kind);
        }
    }

    /// <summary>Gives a Site the Lists of the model, and returns that of the orders.</summary>
    private FakeList AddLists(string site, FieldType city = FieldType.Text)
    {
        _gateway.AddList(site, "Lists/Customers").Column("Title", FieldType.Text).Column("City", city);
        return _gateway.AddList(site, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Stage", FieldType.Choice, choices: ["Planned", "In progress", "Closed"])
            .Column("Number", FieldType.Text)
            .Column("Total", FieldType.Number)
            .Column("Customer", FieldType.Lookup)
            .WithContentTypes((Item, "Item"), (Rush, "Rush order"));
    }

    private static void Replace(FakeList list, ColumnSchema column) =>
        list.Columns[list.Columns.FindIndex(c => c.InternalName == column.InternalName)] = column;

    private SalesContext On(string site) =>
        new(new ListContextOptions().BindSiteRole("Sales", new Uri(site)).UseGateway(_gateway.ForAnotherListContext()));
}
