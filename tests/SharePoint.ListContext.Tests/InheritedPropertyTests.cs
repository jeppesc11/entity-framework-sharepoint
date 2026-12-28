using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Properties an Entity inherits from a base class, overrides or hides one of, or shows as an interface has them.</summary>
public sealed class InheritedPropertyTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string EmptyCustomer = """<IsNull><FieldRef Name="Customer" LookupId="TRUE" /></IsNull>""";

    [Fact]
    public async Task A_lookup_an_interface_shows_as_never_empty_may_be_empty_all_the_same()
    {
        await using var context = Context<BilledContext>();
        IListQueryable<IHasCustomer> orders = context.Orders;

        var others = await orders.Where(o => !(o.CustomerId > 5)).ToQueryPlanAsync();

        // In C# null is not greater than 5, so the orders of no customer are asked for too.
        Assert.Contains(EmptyCustomer, Assert.Single(others.Steps).Caml);
    }

    /// <summary>Whoever reads it as the interface has it sees that an order is not paid where nobody has said so.</summary>
    [Fact]
    public async Task So_may_a_yes_or_no()
    {
        await using var context = Context<BilledContext>();
        IListQueryable<IHasCustomer> orders = context.Orders;

        var unpaid = await orders.Where(o => !o.IsPaid).ToQueryPlanAsync();

        Assert.Contains(
            """<Where><Or><Eq><FieldRef Name="IsPaid" /><Value Type="Boolean">0</Value></Eq><IsNull><FieldRef Name="IsPaid" /></IsNull></Or></Where>""",
            Assert.Single(unpaid.Steps).Caml);
    }

    [Fact]
    public async Task A_navigation_its_id_property_and_a_key_can_be_inherited()
    {
        var gateway = Fake();
        await using var context = Context<BilledContext>(gateway);

        await context.Invoices.Include(i => i.Customer).Include(i => i.Region).ToListAsync();
        context.Invoices.Add(new Invoice { Title = "New", CustomerRef = 7, RegionNumber = "DK" });
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"New","RegionNumber":"DK","CustomerId":7}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task A_property_that_hides_one_of_another_type_is_the_Entitys()
    {
        await using var context = Context<HidingContext>();
        IListQueryable<Hidden> asTheBase = context.Hidings;

        var plan = await asTheBase.Where(h => !(h.CustomerId > 5) && h.Amount > 2).ToQueryPlanAsync();

        var caml = Assert.Single(plan.Steps).Caml;
        Assert.Contains(EmptyCustomer, caml);
        Assert.Contains(
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Amount" /><FieldRef Name="Customer" LookupId="TRUE" /></ViewFields>""", caml);
    }

    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Customers").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Regions").Column("Number", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Orders").Column("Title", FieldType.Text).Column("RegionNumber", FieldType.Text).Column("Customer", FieldType.Lookup)
            .Column("IsPaid", FieldType.Boolean);
        gateway.AddList(SiteUrl, "Lists/Hidings").Column("Amount", FieldType.Number).Column("Customer", FieldType.Lookup);
        return gateway;
    }

    private static TContext Context<TContext>(FakeSharePointGateway? gateway = null) =>
        (TContext)Activator.CreateInstance(
            typeof(TContext), new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway ?? Fake()))!;

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Region
    {
        public int Id { get; set; }
        public string? Number { get; set; }
    }

    public interface IHasCustomer
    {
        int CustomerId { get; }
        bool IsPaid { get; }
    }

    public sealed class Order : IHasCustomer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public bool? IsPaid { get; set; }
        int IHasCustomer.CustomerId => CustomerId ?? 0;
        bool IHasCustomer.IsPaid => IsPaid == true;
    }

    public abstract class Billed
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? CustomerRef { get; set; }
        public Customer? Customer { get; set; }
        public string? RegionNumber { get; set; }
        public virtual Region? Region { get; set; }
    }

    public sealed class Invoice : Billed
    {
        public override Region? Region { get; set; }
    }

    public sealed class BilledContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Invoice> Invoices { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Region>().ToList("Lists/Regions").InSiteRole("CustomerSite");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
            model.Entity<Invoice>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(i => i.Customer).ViaLookup("Customer", i => i.CustomerRef)
                .HasOne(i => i.Region).ViaKey(i => i.RegionNumber, r => r.Number);
        }
    }

    public class Hidden
    {
        public int Id { get; set; }
        public int CustomerId { get; set; }
        public int Amount { get; set; }
    }

    public sealed class Hiding : Hidden
    {
        public new int? CustomerId { get; set; }
        public new double? Amount { get; set; }
        public Customer? Customer { get; set; }
    }

    public sealed class HidingContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Hiding> Hidings { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Hiding>().ToList("Lists/Hidings").InSiteRole("CustomerSite").HasOne(h => h.Customer).ViaLookup("Customer");
        }
    }
}
