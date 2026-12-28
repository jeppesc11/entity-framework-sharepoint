using System.Text.RegularExpressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A change that the application can correct is refused with an exception of its own, which has the object and the property. What no value can correct is not, so that a web API can tell
/// what its client sent wrong from what is wrong on the server.
/// </summary>
public sealed class InvalidChangeTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string Item = "0x01000BA83F2F53375E4093EF91345230A0DD";

    /// <summary>
    /// What the application can correct, on order 5 as it was read or on another object: it registers the change, and gives the object that the change is of. With each goes the property
    /// that is wrong.
    /// </summary>
    private static readonly Dictionary<string, (Func<OrdersContext, Order, object> Register, string? Property)> Correctable = new()
    {
        ["a required column left empty"] = (Update(o => o.Number = null), "Number"),
        ["a required column left empty in a new item"] = (Add(o => o.Number = ""), "Number"),
        ["a required column that an Add does not name"] = ((c, _) => Of(New(), o => c.Orders.Add(o, x => x.Stage)), "Number"),
        ["a choice that the column does not have"] = (Update(o => o.Stage = "planned"), "Stage"),
        ["one of several choices that the column does not have"] = (Update(o => o.Tags = ["Red", "Pink"]), "Tags"),
        ["a DateTime that does not say its time zone"] = (Update(o => o.DueDate = new DateTime(2026, 5, 1)), "DueDate"),
        ["a number that is not finite"] = (Update(o => o.Amount = double.NaN), "Amount"),
        ["a hyperlink without an address"] = (Update(o => o.Link = new HyperlinkValue("", "Contoso")), "Link"),
        ["an unknown version"] = (Update(o => o.Version = null), "Version"),
        ["an unknown version of an item deleted for good"] = ((c, _) => Of(new Order { Id = 5 }, o => c.Orders.Remove(o, permanently: true)), "Version"),
        ["another Id than the object was read with"] = (Update(o => o.Id = 8), "Id"),
        ["a Customer that CustomerId does not name"] = (Update(o => o.Customer = new Customer { Id = 2 }), "Customer"),
        ["Customers that CustomerIds does not name"] = (Update(o => o.Others = [new Customer { Id = 2 }]), "Others"),
        ["a Region that RegionCode does not name"] = (Update(o => o.Region = new Customer { Id = 2, Title = "North" }), "Region"),
        ["a customer's id of 0"] = (Update(o => o.CustomerId = 0), "CustomerId"),
        ["a person's id below 0"] = (Update(o => o.Seller = -1), "Seller"),
        ["one of several people whose id is 0"] = (Update(o => o.Helpers = [3, 0]), "Helpers"),
        ["a person value without a user"] = (Update(o => o.Approver = new FieldUserValue(0)), "Approver"),
        ["something else than people among several"] = (Update(o => o.Reviewers = Catalog.Lookups(3)), "Reviewers"),
        ["a content type that the List does not have"] = (Update(o => o.ContentTypeId = "0x0101"), "ContentTypeId"),
        ["a value for an Optional Column that the Site lacks"] = (Update(o => o.Segment = "Retail"), "Segment"),
        ["an Update that names an Optional Column that the Site lacks"] = ((c, o) => Of(o, x => c.Orders.Update(x, y => y.Segment)), "Segment"),
        ["an Update that names a column SharePoint calculates"] = ((c, o) => Of(o, x => c.Orders.Update(x, y => y.Total)), "Total"),
        ["an Update that names a system column"] = ((c, o) => Of(o, x => c.Orders.Update(x, y => y.Created)), "Created"),
        ["a folder deleted for good"] = ((c, _) => Of(new Order { Id = 7, Version = 1 }, o => c.Orders.Remove(o, permanently: true)), null),
        ["an update and a remove of one object"] = ((c, o) => Of(o, c.Orders.Update, x => c.Orders.Remove(x)), null),
        ["an update and a remove of two objects with one Id"] = ((c, o) => Of(new Order { Id = o.Id }, _ => c.Orders.Update(o), x => c.Orders.Remove(x)), null),
        ["two updates of which one overwrites"] = ((c, o) => Of(o, x => c.Orders.Update(x, y => y.Stage), x => c.Orders.Update(x, y => y.Amount, overwrite: true)), null),
        ["an Add with an Id"] = (Add(o => o.Id = 9), "Id"),
        ["an Update without an Id"] = ((c, _) => Of(New(), c.Orders.Update), "Id"),
        ["a Remove without an Id"] = ((c, _) => Of(New(), o => c.Orders.Remove(o)), "Id"),
        ["an Add with a customer and no property for its id"] = ((c, _) => Of(new Visit { Customer = new Customer { Id = 1 } }, c.Visits.Add), "Customer"),
        ["an unknown version without a property for it"] = ((c, _) => Of(new Visit { Id = 1 }, c.Visits.Update), null),
    };

    public static TheoryData<string> WhatIsCorrectable => [.. Correctable.Keys];

    [Theory]
    [MemberData(nameof(WhatIsCorrectable))]
    public async Task What_the_application_can_correct_names_the_object_and_the_property_and_nothing_is_sent(string wrong)
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync()).Single(o => o.Id == 5);
        context.Customers.Add(new Customer { Title = "Fine" });
        var (register, property) = Correctable[wrong];
        var registered = register(context, order);

        // As an application caught it before there was an exception for this.
        InvalidOperationException? caught = null;
        try
        {
            await context.SaveChangesAsync();
        }
        catch (InvalidOperationException refused)
        {
            caught = refused;
        }

        var invalid = Assert.IsType<InvalidChangeException>(caught);
        Assert.Same(registered, invalid.Entity);
        Assert.Equal(property, invalid.PropertyName);
        Assert.EndsWith("Nothing was sent.", Regex.Split(invalid.Message, " The (?:Add|Update|Recycle|permanent Delete) stays registered")[0]);
        Assert.Empty(gateway.WriteBatches);

        Assert.True(context.DiscardPendingChange(registered));
    }

    [Fact]
    public async Task An_Update_of_an_object_that_was_read_only_partly_names_it_and_no_property()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.Select(o => new Order { Id = o.Id, Number = o.Number, Version = o.Version }).ToListAsync())[0];
        context.Orders.Update(order);

        var invalid = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Same(order, invalid.Entity);
        Assert.Null(invalid.PropertyName);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>What the List is like for which a change cannot be saved, whatever the order holds.</summary>
    private static readonly Dictionary<string, Action<FakeSharePointGateway.FakeList>> Uncorrectable = new()
    {
        ["a column that is not there"] = orders => orders.Columns.RemoveAll(c => c.InternalName == "Stage"),
        ["a column that a property of its type cannot be written to"] = orders => Replace(orders, new("Stage", FieldType.Number)),
        ["a column that the library does not write"] = orders => Replace(orders, new("Stage", FieldType.Invalid)),
        ["a column with several people, for one person"] = orders => Replace(orders, new("Seller", FieldType.User, AllowsMultipleValues: true)),
        ["a lookup that is not one"] = orders => Replace(orders, new("Customer", FieldType.Text)),
        ["a column with the name that a lookup is written by"] = orders => orders.Column("CustomerId", FieldType.Number),
        ["a required column that no property maps"] = orders => orders.Column("Department", FieldType.Text, required: true),
    };

    public static TheoryData<string, bool> WhatIsNotCorrectable()
    {
        var cases = new TheoryData<string, bool>();
        foreach (var wrong in Uncorrectable.Keys)
        {
            cases.Add(wrong, false);
            cases.Add(wrong, true);
        }

        return cases;
    }

    [Theory]
    [MemberData(nameof(WhatIsNotCorrectable))]
    public async Task What_no_value_can_correct_is_no_invalid_change_also_if_the_Add_names_its_columns(string wrong, bool named)
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        Uncorrectable[wrong](gateway.ListAt("Lists/Orders"));
        if (named)
        {
            context.Orders.Add(New(), o => new { o.Number, o.Stage, o.CustomerId, o.Seller });
        }
        else
        {
            context.Orders.Add(New());
        }

        await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task An_Add_is_not_told_to_name_a_required_column_that_no_property_maps()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        gateway.ListAt("Lists/Orders").Column("Department", FieldType.Text, required: true);
        context.Orders.Add(New(), o => o.Number);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("required column 'Department' is left empty, since Order maps no property to it", error.Message);
        Assert.DoesNotContain("Name it", error.Message);
    }

    private static void Replace(FakeSharePointGateway.FakeList list, ColumnSchema column) =>
        list.Columns[list.Columns.FindIndex(c => c.InternalName == column.InternalName)] = column;

    private static Func<OrdersContext, Order, object> Update(Action<Order> change) => (context, order) => Of(order, change, context.Orders.Update);

    private static Func<OrdersContext, Order, object> Add(Action<Order> change) => (context, _) => Of(New(), change, context.Orders.Add);

    private static T Of<T>(T entity, params Action<T>[] steps)
    {
        Array.ForEach(steps, step => step(entity));
        return entity;
    }

    private static Order New() => new() { Number = "O-1", Stage = "Planned", CustomerId = 1 };

    private static (FakeSharePointGateway Gateway, OrdersContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Customers").Column("Title", FieldType.Text).Row(1, ("Title", "South"), ("owshiddenversion", 1));
        gateway.AddList(SiteUrl, "Lists/Visits").Column("Customer", FieldType.Lookup);
        gateway.AddList(SiteUrl, "Lists/Orders")
            .Column("Number", FieldType.Text, required: true)
            .Column("Stage", FieldType.Choice, choices: ["Planned", "Closed"])
            .Column("Tags", FieldType.MultiChoice, choices: ["Red", "Blue"])
            .Column("DueDate", FieldType.DateTime)
            .Column("Amount", FieldType.Number)
            .Column("Link", FieldType.URL)
            .Column("Customer", FieldType.Lookup)
            .Column("Others", FieldType.Lookup, allowsMultipleValues: true)
            .Column("RegionCode", FieldType.Text)
            .Column("Seller", FieldType.User)
            .Column("Helpers", FieldType.User, allowsMultipleValues: true)
            .Column("Approver", FieldType.User)
            .Column("Reviewers", FieldType.User, allowsMultipleValues: true)
            .Column("Total", FieldType.Calculated, readOnlyField: true)
            .Column("Created", FieldType.DateTime)
            .WithContentTypes((Item, "Item"))
            .Row(5, ("Number", "O-5"), ("Customer", new FieldLookupValue(1)), ("RegionCode", "South"), ("ContentTypeId", Item), ("owshiddenversion", 1))
            .Folder(7, ("Number", "O-7"), ("owshiddenversion", 1));
        return (gateway, new OrdersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Number { get; set; }
        public string? Stage { get; set; }
        public IReadOnlyList<string>? Tags { get; set; }
        public DateTime? DueDate { get; set; }
        public double? Amount { get; set; }
        public HyperlinkValue? Link { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public IReadOnlyList<int>? OthersIds { get; set; }
        public IReadOnlyList<Customer>? Others { get; set; }
        public string? RegionCode { get; set; }
        public Customer? Region { get; set; }
        public int? Seller { get; set; }
        public IReadOnlyList<int>? Helpers { get; set; }
        public IFieldUserValue? Approver { get; set; }
        public IFieldValueCollection? Reviewers { get; set; }
        public string? ContentTypeId { get; set; }
        public string? Segment { get; set; }
        public double? Total { get; set; }
        public DateTime? Created { get; set; }
        public int? Version { get; set; }
    }

    /// <summary>An Entity that has neither a property for its version nor one for the id of its customer.</summary>
    public sealed class Visit
    {
        public int Id { get; set; }
        public Customer? Customer { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Customer> Customers { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Visit> Visits { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Visit>().ToList("Lists/Visits").InSiteRole("CustomerSite").HasOne(v => v.Customer).ViaLookup("Customer");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasVersion(o => o.Version)
                .HasOptionalColumn(o => o.Segment)
                .HasOne(o => o.Customer).ViaLookup("Customer")
                .HasMany(o => o.Others).ViaLookup("Others", o => o.OthersIds)
                .HasOne(o => o.Region).ViaKey(o => o.RegionCode, c => c.Title);
        }
    }
}
