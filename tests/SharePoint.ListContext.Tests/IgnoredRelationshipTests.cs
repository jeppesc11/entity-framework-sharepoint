using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// <c>Ignore</c> takes back an earlier <c>HasOne</c> or <c>HasMany</c>, as it does an earlier <c>HasColumnName</c>, so that what
/// <c>OnModelCreatingPartial</c> says of a scaffolded Entity wins.
/// </summary>
public sealed class IgnoredRelationshipTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    [Fact]
    public async Task Ignoring_a_navigation_and_its_id_property_leaves_the_lookup_out_of_queries_and_saves()
    {
        var gateway = Fake();
        await using var context = new WithoutCustomerContext(Options(gateway));

        var order = Assert.Single(await context.Orders.ToListAsync());
        order.CustomerId = 9;
        context.Orders.Update(order);
        await context.SaveChangesAsync();

        Assert.DoesNotContain("Customer", Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal("""{"Title":"Desk"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Include(o => o.Customer).ToListAsync());
    }

    [Fact]
    public async Task Ignoring_only_the_id_property_leaves_the_navigation()
    {
        await using var context = new WithoutCustomerIdContext(Options(Fake()));

        var order = Assert.Single(await context.Orders.Include(o => o.Customer).ToListAsync());

        Assert.Null(order.CustomerId);
        Assert.Equal(7, order.Customer?.Id);
    }

    [Fact]
    public async Task A_navigation_declared_again_after_Ignore_is_back()
    {
        await using var context = new CustomerAgainContext(Options(Fake()));

        Assert.Equal(7, Assert.Single(await context.Orders.ToListAsync()).CustomerId);
    }

    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Customers").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Orders").Column("Title", FieldType.Text).Column("Customer", FieldType.Lookup)
            .Row(1, ("Title", "Desk"), ("Customer", new FieldLookupValue(7)), ("owshiddenversion", 1));
        return gateway;
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    /// <summary>What the scaffolding generates, and then what the developer says of the Orders.</summary>
    private abstract class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;

        protected sealed override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId);
            OnOrders(model.Entity<Order>());
        }

        protected abstract void OnOrders(EntityTypeBuilder<Order> orders);
    }

    private sealed class WithoutCustomerContext(ListContextOptions options) : OrdersContext(options)
    {
        protected override void OnOrders(EntityTypeBuilder<Order> orders) => orders.Ignore(o => o.Customer).Ignore(o => o.CustomerId);
    }

    private sealed class WithoutCustomerIdContext(ListContextOptions options) : OrdersContext(options)
    {
        protected override void OnOrders(EntityTypeBuilder<Order> orders) => orders.Ignore(o => o.CustomerId);
    }

    private sealed class CustomerAgainContext(ListContextOptions options) : OrdersContext(options)
    {
        protected override void OnOrders(EntityTypeBuilder<Order> orders) =>
            orders.Ignore(o => o.Customer).Ignore(o => o.CustomerId).HasOne(o => o.Customer).ViaLookup("Customer", o => o.CustomerId);
    }
}
