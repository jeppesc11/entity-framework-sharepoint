using System.Linq.Expressions;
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

    /// <summary>Without <c>class</c> in the constraint, C# casts the item to the interface at every use of it.</summary>
    [Fact]
    public async Task A_method_that_takes_any_item_with_an_interface_can_filter_order_and_include()
    {
        await using var context = Context<BilledContext>();

        await AssertSameAsync(context.Invoices.Where(i => i.Id == 5), context.Invoices.Where(Generic.HasId<Invoice>(5)));
        await AssertSameAsync(context.Invoices.Where(i => new[] { 5, 6 }.Contains(i.Id)), context.Invoices.Where(Generic.HasOneOf<Invoice>([5, 6])));
        await AssertSameAsync(context.Invoices.Where(i => i.CustomerRef != null), context.Invoices.Where(Generic.HasCustomerRef<Invoice>()));
        await AssertSameAsync(context.Invoices.Where(i => i.Customer != null), context.Invoices.Where(Generic.HasCustomer<Invoice, Customer>()));
        await AssertSameAsync(context.Invoices.Where(i => i.Customer!.Id == 7), context.Invoices.Where(Generic.IsOfCustomer<Invoice, Customer>(7)));
        await AssertSameAsync(context.Invoices.Where(i => i.Customer!.Title == "A"), context.Invoices.Where(Generic.IsOfCustomer<Invoice, Customer>("A")));
        await AssertSameAsync(
            context.Invoices.OrderBy(i => i.Id).ThenByDescending(i => i.Title),
            context.Invoices.OrderBy(Generic.Id<Invoice>()).ThenByDescending(Generic.Title<Invoice>()));
        await AssertSameAsync(context.Invoices.OrderBy(i => i.Id), context.Invoices.OrderBy(Generic.BoxedId<Invoice>()));
        await AssertSameAsync(context.Invoices.Include(i => i.Customer), context.Invoices.Include(Generic.Customer<Invoice, Customer>()));
        await AssertSameAsync(context.Invoices.Select(i => i.Customer!.Title), context.Invoices.Select(Generic.TitleOfCustomer<Invoice, Customer>()));
    }

    [Fact]
    public async Task What_such_a_method_reads_is_the_Entitys_property_of_that_name()
    {
        await using var context = Context<BilledContext>();
        IListQueryable<IHasCustomer> asTheInterface = context.Orders;

        await AssertSameAsync(asTheInterface.Where(o => !(o.CustomerId > 5) && !o.IsPaid), context.Orders.Where(Generic.IsUnpaid<Order>()));
    }

    /// <summary>A cast that not every item can make may throw in C#, or find other items.</summary>
    [Fact]
    public async Task A_cast_to_what_the_item_may_not_be_is_refused()
    {
        await using var context = Context<BilledContext>();
        IListQueryable<Billed> billed = context.Invoices;

        await Assert.ThrowsAsync<NotSupportedException>(() => billed.Where(b => ((Invoice)b).Id == 5).ToListAsync());
    }

    private static async Task AssertSameAsync<T, TOther>(IListQueryable<T> expected, IListQueryable<TOther> query)
    {
        var (asked, meant) = (await query.ToQueryPlanAsync(), await expected.ToQueryPlanAsync());

        Assert.Equal(meant.Steps.Select(step => step.Caml), asked.Steps.Select(step => step.Caml));
    }

    /// <summary>What an application may have, for all of its Entities that have the same properties.</summary>
    private static class Generic
    {
        public static Expression<Func<T, bool>> HasId<T>(int id) where T : IHasId => x => x.Id == id;

        public static Expression<Func<T, bool>> HasOneOf<T>(List<int> ids) where T : IHasId => x => ids.Contains(x.Id);

        public static Expression<Func<T, bool>> HasCustomerRef<T>() where T : IHasId => x => x.CustomerRef.HasValue;

        public static Expression<Func<T, bool>> HasCustomer<T, TCustomer>() where T : IHas<TCustomer> => x => x.Customer != null;

        public static Expression<Func<T, bool>> IsOfCustomer<T, TCustomer>(int id) where T : IHas<TCustomer> where TCustomer : ICustomer => x => x.Customer!.Id == id;

        public static Expression<Func<T, bool>> IsOfCustomer<T, TCustomer>(string title) where T : IHas<TCustomer> where TCustomer : ICustomer =>
            x => x.Customer!.Title == title;

        public static Expression<Func<T, bool>> IsUnpaid<T>() where T : IHasCustomer => x => !(x.CustomerId > 5) && !x.IsPaid;

        public static Expression<Func<T, int>> Id<T>() where T : IHasId => x => x.Id;

        public static Expression<Func<T, object?>> BoxedId<T>() where T : IHasId => x => x.Id;

        public static Expression<Func<T, string?>> Title<T>() where T : IHasId => x => x.Title;

        public static Expression<Func<T, TCustomer?>> Customer<T, TCustomer>() where T : IHas<TCustomer> => x => x.Customer;

        public static Expression<Func<T, string?>> TitleOfCustomer<T, TCustomer>() where T : IHas<TCustomer> where TCustomer : ICustomer => x => x.Customer!.Title;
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

    public interface IHasId
    {
        int Id { get; }
        string? Title { get; }
        int? CustomerRef { get; }
    }

    public interface IHas<out TCustomer>
    {
        TCustomer? Customer { get; }
    }

    public interface ICustomer
    {
        int Id { get; }
        string? Title { get; }
    }

    public sealed class Customer : ICustomer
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

    public abstract class Billed : IHasId, IHas<Customer>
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
