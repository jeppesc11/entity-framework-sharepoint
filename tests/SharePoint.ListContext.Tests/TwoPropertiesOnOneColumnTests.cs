using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Two properties mapped to one column, such as a person's id and a value with their name: a query fills both, and no change is
/// sent that would write the column from each of them.
/// </summary>
public sealed class TwoPropertiesOnOneColumnTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        public int? Seller { get; set; }
        public IFieldUserValue? SellerUser { get; set; }
    }

    /// <summary>With columns that are never written: one that the model knows, and one that the List's schema tells.</summary>
    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        public DateTime? Created { get; set; }
        public DateTime? CreatedAt { get; set; }

        public double? Total { get; set; }
        public double? TotalShown { get; set; }
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        public IReadOnlyList<int>? OrdersIds { get; set; }
        public IReadOnlyList<Order>? Orders { get; set; }
        public IFieldValueCollection? OrdersShown { get; set; }
    }

    /// <summary>With columns that the library writes from no property: several terms, and a lookup without a navigation.</summary>
    public sealed class Page
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        public IReadOnlyList<TermValue>? Topics { get; set; }
        public IFieldValueCollection? TopicsShown { get; set; }

        public LookupItemValue? Project { get; set; }
        public IFieldLookupValue? ProjectShown { get; set; }
    }

    public sealed class Document
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? ContentTypeId { get; set; }
        public string? Kind { get; set; }
    }

    public sealed class DocumentsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Document> Documents { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Document>().ToList("Lists/Documents").InSiteRole("CustomerSite").HasColumnName(d => d.Kind, "ContentTypeId");
    }

    public sealed class Ticket
    {
        public int Id { get; set; }
        public int? Boss { get; set; }
        public int? BossId { get; set; }
    }

    public sealed class TicketsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Ticket>().ToList("Lists/Tickets").InSiteRole("CustomerSite").HasColumnName(t => t.BossId, "Boss");
    }

    /// <summary>With two navigations over each lookup column, such as one that a query fills with the whole order, and one with some of its columns. They share the property with the id.</summary>
    public sealed class Invoice
    {
        public int Id { get; set; }
        public int? OrderId { get; set; }
        public Order? Order { get; set; }
        public OrderTitle? OrderTitle { get; set; }
        public IReadOnlyList<int>? CreditedIds { get; set; }
        public IReadOnlyList<Order>? Credited { get; set; }
        public IReadOnlyList<OrderTitle>? CreditedTitles { get; set; }
    }

    public sealed class OrderTitle
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class InvoicesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Invoice> Invoices { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasColumnName(o => o.SellerUser, "Seller");
            model.Entity<OrderTitle>().ToList("Lists/Orders").InSiteRole("CustomerSite");
            var invoice = model.Entity<Invoice>().ToList("Lists/Invoices").InSiteRole("CustomerSite");
            invoice.HasOne(i => i.Order).ViaLookup("Order", i => i.OrderId);
            invoice.HasOne(i => i.OrderTitle).ViaLookup("Order", i => i.OrderId);
            invoice.HasMany(i => i.Credited).ViaLookup("Credited", i => i.CreditedIds);
            invoice.HasMany(i => i.CreditedTitles).ViaLookup("Credited", i => i.CreditedIds);
        }
    }

    public sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;
        public ListSet<Page> Pages { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasColumnName(o => o.SellerUser, "Seller");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite")
                .HasColumnName(c => c.CreatedAt, "Created")
                .HasColumnName(c => c.TotalShown, "Total");
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("CustomerSite")
                .HasColumnName(s => s.OrdersShown, "Orders")
                .HasMany(s => s.Orders).ViaLookup("Orders", s => s.OrdersIds);
            model.Entity<Page>().ToList("Lists/Pages").InSiteRole("CustomerSite")
                .HasColumnName(p => p.TopicsShown, "Topics")
                .HasColumnName(p => p.ProjectShown, "Project");
        }
    }

    private readonly FakeSharePointGateway _gateway = new();

    public TwoPropertiesOnOneColumnTests()
    {
        _gateway.AddList(SiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Seller", FieldType.User)
            .Row(1, ("Title", "Chairs"), ("Seller", new FieldUserValue(7)), ("owshiddenversion", 1));
        _gateway.AddList(SiteUrl, "Lists/Customers")
            .Column("Title", FieldType.Text)
            .Column("Created", FieldType.DateTime)
            .Column("Total", FieldType.Calculated, readOnlyField: true)
            .Row(1, ("Title", "Fabrikam"), ("Created", new DateTime(2026, 1, 2, 0, 0, 0, DateTimeKind.Utc)), ("Total", 5.0), ("owshiddenversion", 1));
        _gateway.AddList(SiteUrl, "Lists/Shipments")
            .Column("Title", FieldType.Text)
            .Column("Orders", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("Title", "Aarhus"), ("Orders", new FieldValueCollection([new Projected(1, "Chairs"), new Projected(3, "Lamps")])), ("owshiddenversion", 1));
        _gateway.AddList(SiteUrl, "Lists/Pages")
            .Column("Title", FieldType.Text)
            .Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti")
            .Column("Project", FieldType.Lookup);
        _gateway.AddList(SiteUrl, "Lists/Invoices")
            .Column("Order", FieldType.Lookup)
            .Column("Credited", FieldType.Lookup, allowsMultipleValues: true);
    }

    private ListContextOptions Options => new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(_gateway);

    private SalesContext Context() => new(Options);

    private IEnumerable<string?> Sent => _gateway.WriteBatches.SelectMany(batch => batch.Requests).Select(request => request.Body);

    [Theory]
    [InlineData(12)]
    [InlineData(7)]
    public async Task A_change_that_would_write_it_from_both_is_refused_whether_or_not_they_agree(int seller)
    {
        await using var context = Context();
        var order = await context.Orders.SingleAsync();
        order.Seller = seller;

        await RefusedAsync("update Order item 1", () => context.Orders.Update(order));
        await RefusedAsync("update Order item 1", () => context.Orders.Update(order, o => new { o.Seller, o.SellerUser }));
        await RefusedAsync("update Order item 1", () =>
        {
            context.Orders.Update(order, o => o.Seller);
            context.Orders.Update(order, o => o.SellerUser);
        });
        await RefusedAsync("add a new Order", () => context.Orders.Add(new Order { Title = "Lamps", Seller = seller }));
        await RefusedAsync("add a new Order", () => context.Orders.Add(new Order { Title = "Lamps" }));

        async Task RefusedAsync(string change, Action register)
        {
            register();
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
            context.DiscardPendingChange(error.Entity);

            Assert.StartsWith(
                $"Cannot {change} in List Lists/Orders on Site {SiteUrl}: properties 'Order.Seller' and 'Order.SellerUser' are both mapped to column 'Seller', " +
                "and it would be written from each of them. Name the columns to save, with only one of these, or leave one of them out of the model, " +
                "e.g. with Ignore(e => e.Seller). Nothing was sent.",
                error.Message);
            Assert.Null(error.PropertyName);
            Assert.Empty(_gateway.WriteBatches);
        }
    }

    [Fact]
    public async Task A_change_that_names_one_of_them_sends_that_one()
    {
        await using var context = Context();
        var order = await context.Orders.SingleAsync();
        (order.Seller, order.SellerUser) = (12, new FieldUserValue(9));

        context.Orders.Update(order, o => o.Seller);
        await context.SaveChangesAsync();
        context.Orders.Update(order, o => new { o.Title, o.SellerUser });
        await context.SaveChangesAsync();
        context.Orders.Add(new Order { Title = "Lamps", Seller = 12 }, o => new { o.Title, o.Seller });
        context.Orders.Add(new Order { Title = "Desks", SellerUser = new FieldUserValue(9) }, o => new { o.Title, o.SellerUser });
        await context.SaveChangesAsync();

        Assert.Equal(
            ["""{"SellerId":12}""", """{"Title":"Chairs","SellerId":9}""", """{"Title":"Lamps","SellerId":12}""", """{"Title":"Desks","SellerId":9}"""],
            Sent);
    }

    /// <summary>It is one property on one column, however many navigations there are over that.</summary>
    [Fact]
    public async Task The_id_that_two_navigations_over_one_lookup_share_is_sent_once()
    {
        await using var context = new InvoicesContext(Options);
        var invoice = new Invoice { OrderId = 1, CreditedIds = [1, 3] };

        context.Invoices.Add(invoice);
        await context.SaveChangesAsync();
        invoice.OrderId = 3;
        context.Invoices.Update(invoice);
        await context.SaveChangesAsync();
        context.Invoices.Update(invoice, i => i.OrderId);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"OrderId":1,"CreditedId":[1,3]}""", """{"OrderId":3,"CreditedId":[1,3]}""", """{"OrderId":3}"""], Sent);
    }

    [Fact]
    public async Task A_query_fills_both_and_validation_finds_nothing_wrong()
    {
        await using var context = Context();

        await context.ValidateModelAsync();
        var order = await context.Orders.SingleAsync();
        var shipment = await context.Shipments.SingleAsync();

        Assert.Equal((7, 7), (order.Seller, order.SellerUser!.LookupId));
        Assert.Equal([1, 3], shipment.OrdersIds!);
        Assert.Equal(["Chairs", "Lamps"], shipment.OrdersShown!.Values.Cast<IFieldLookupValue>().Select(o => o.LookupValue));
        Assert.Equal(2, _gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task Two_on_a_column_that_is_never_written_stop_no_save()
    {
        await using var context = Context();
        var customer = await context.Customers.SingleAsync();
        Assert.Equal((customer.Created, 5.0), (customer.CreatedAt, customer.TotalShown));

        context.Customers.Update(customer);
        context.Customers.Add(new Customer { Title = "Northwind", Created = DateTime.UtcNow });
        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"Fabrikam"}""", """{"Title":"Northwind"}"""], Sent);
    }

    [Fact]
    public async Task Of_a_lookup_the_error_says_to_name_the_property_with_the_ids_and_that_saves_them()
    {
        await using var context = Context();
        var shipment = await context.Shipments.SingleAsync();

        // Refused just the same while the ids are as they were read, which leaves them out of an Update otherwise.
        context.Shipments.Update(shipment);
        await RefusedAsync("with 'OrdersIds' for this one, or leave 'OrdersShown' out of the model with Ignore(e => e.OrdersShown)");

        shipment.OrdersIds = [1, 3, 8];
        context.Shipments.Update(shipment);
        await RefusedAsync("with 'OrdersIds' for this one, or leave 'OrdersShown' out of the model with Ignore(e => e.OrdersShown)");

        context.Shipments.Update(shipment, s => s.OrdersShown);
        await RefusedAsync("Name 'OrdersIds' instead");

        context.Shipments.Update(shipment, s => s.OrdersIds);
        await context.SaveChangesAsync();
        Assert.Equal(["""{"OrdersId":[1,3,8]}"""], Sent);

        async Task RefusedAsync(string advice)
        {
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
            Assert.Contains(advice, error.Message);
            Assert.DoesNotContain("HasReadOnlyColumn", error.Message);
            Assert.Empty(_gateway.WriteBatches);
            context.DiscardPendingChange(shipment);
        }
    }

    /// <summary>An item always has a content type, so none is no value for the column. That says nothing of which property the library writes it from.</summary>
    [Fact]
    public async Task Of_the_content_type_the_error_says_to_name_one_of_them_and_that_saves_it()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Documents").Column("Title", FieldType.Text).WithContentTypes(("0x0101", "Document"));
        await using var context = new DocumentsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
        var document = new Document { Title = "A", Kind = "0x0101" };
        context.Documents.Add(document);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Name the columns to save, with only one of these, or leave one of them out of the model", error.Message);
        context.DiscardPendingChange(document);
        context.Documents.Add(document, d => new { d.Title, d.Kind });
        await context.SaveChangesAsync();
        Assert.Equal("""{"Title":"A","ContentTypeId":"0x0101"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task Of_a_column_that_neither_can_write_no_error_advises_to_close_it()
    {
        await using var context = Context();

        await RefusedAsync(p => new { p.Title, p.Topics, p.TopicsShown }, "Name the columns to save, without this one, which the library writes from none of these.");
        await RefusedAsync(p => new { p.Title, p.Topics }, "To save the other columns, name them.");
        await RefusedAsync(p => new { p.Title, p.Project }, "Map it that way, or name the other columns to save those.");

        context.Pages.Add(new Page { Title = "News" }, p => p.Title);
        await context.SaveChangesAsync();
        Assert.Equal(["""{"Title":"News"}"""], Sent);

        async Task RefusedAsync(Expression<Func<Page, object?>> columns, string advice)
        {
            var page = new Page { Title = "News" };
            context.Pages.Add(page, columns);
            var error = await Assert.ThrowsAnyAsync<InvalidOperationException>(() => context.SaveChangesAsync());
            Assert.Contains(advice, error.Message);
            Assert.DoesNotContain("HasReadOnlyColumn", error.Message);
            Assert.Empty(_gateway.WriteBatches);
            context.DiscardPendingChange(page);
        }
    }

    [Fact]
    public async Task Validation_does_not_advise_it_either_where_the_List_has_another_column_with_the_name_it_is_written_by()
    {
        _gateway.ListAt("Lists/Orders").Column("SellerId", FieldType.Number);
        await using var context = Context();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("cannot be written from property 'Order.Seller'", error.Message);
        Assert.Contains("To only read it, leave this property out of the model with Ignore(e => e.Seller): 'Order.SellerUser' reads it still.", error.Message);
        Assert.DoesNotContain("HasReadOnlyColumn", error.Message);

        _gateway.AddList(SiteUrl, "Lists/Tickets").Column("Boss", FieldType.User).Column("BossId", FieldType.Number);
        await using var tickets = new TicketsContext(Options);
        error = await Assert.ThrowsAsync<InvalidOperationException>(() => tickets.ValidateModelAsync());

        Assert.Contains("To only read it, leave all but one of the properties that are mapped to it out of the model with Ignore, and validate again.", error.Message);
        Assert.DoesNotContain("HasReadOnlyColumn", error.Message);
    }
}
