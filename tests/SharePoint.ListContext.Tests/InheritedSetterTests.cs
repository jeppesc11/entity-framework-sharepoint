using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A property of an Entity or of a List Context counts the same whether the class itself or a base class declares it, also when only that class can set it. Reflection
/// hides such a setter from whoever reads the property through the class that inherits it, or that overrides its getter.
/// </summary>
public sealed class InheritedSetterTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    [Fact]
    public async Task The_id_is_read_filtered_on_and_given_to_an_item_that_is_added()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Subject", "Desks")).Row(4, ("Subject", "Chairs"));
        await using var context = Context<NumberedContext>(gateway);

        Assert.Equal([3, 4], (await context.Tickets.ToListAsync()).Select(t => t.Id));
        Assert.Equal([3, 4], await context.Tickets.Select(t => t.Id).ToListAsync());
        var filtered = Assert.Single((await context.Tickets.Where(t => t.Id == 4).ToQueryPlanAsync()).Steps).Caml;
        Assert.Contains("""<Where><Eq><FieldRef Name="ID" /><Value Type="Counter">4</Value></Eq></Where>""", filtered);

        var added = new Ticket { Subject = "Lamps" };
        context.Tickets.Add(added);
        await context.SaveChangesAsync();

        Assert.Equal(5, added.Id);
    }

    [Fact]
    public async Task A_column_is_read_filtered_on_and_selected()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Subject", "Desks"), ("Stage", "Open")).Row(4, ("Subject", "Chairs"), ("Stage", "Open"));
        await using var context = Context<OrdersContext>(gateway);

        Assert.Equal(["Desks", "Chairs"], (await context.Orders.ToListAsync()).Select(o => o.Title));
        Assert.Equal(["Desks", "Chairs"], await context.Orders.Select(o => o.Title).ToListAsync());
        var filtered = Assert.Single((await context.Orders.Where(o => o.Title == "Chairs").ToQueryPlanAsync()).Steps).Caml;
        Assert.Contains("""<Where><Eq><FieldRef Name="Subject" /><Value Type="Text">Chairs</Value></Eq></Where>""", filtered);
    }

    [Fact]
    public async Task A_column_is_written_by_an_Add_a_whole_Update_and_one_that_names_it()
    {
        var (gateway, list) = Fake();
        await using var context = Context<OrdersContext>(gateway);
        var order = new Order("Desks") { Stage = "Open" };

        context.Orders.Add(order);
        await context.SaveChangesAsync();
        order.Rename("Tables");
        context.Orders.Update(order);
        await context.SaveChangesAsync();
        order.Rename("Chairs");
        context.Orders.Update(order, o => o.Title);
        await context.SaveChangesAsync();

        Assert.Equal(
            [
                new WriteRequest.Add(list.Id, """{"Stage":"Open","Subject":"Desks"}"""),
                new WriteRequest.Update(list.Id, 1, new ItemVersion(1), """{"Stage":"Open","Subject":"Tables"}"""),
                new WriteRequest.Update(list.Id, 1, new ItemVersion(2), """{"Subject":"Chairs"}"""),
            ],
            gateway.WriteBatches.SelectMany(b => b.Requests));
    }

    [Fact]
    public async Task One_that_is_no_column_is_refused_until_it_is_ignored()
    {
        var (gateway, _) = Fake();
        await using var context = Context<UnignoredContext>(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.ToListAsync());

        Assert.Contains("'Order.IsDirty'", error.Message);
        Assert.Contains("Ignore(", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task The_version_property_holds_the_Item_Version()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Subject", "Desks"), ("owshiddenversion", 4));
        await using var context = Context<VersionedContext>(gateway);

        var memo = Assert.Single(await context.Memos.ToListAsync());
        Assert.Equal(4, memo.Version);
        context.Memos.Update(memo);
        await context.SaveChangesAsync();

        Assert.Equal(5, memo.Version);
        Assert.Equal(new WriteRequest.Update(list.Id, 3, new ItemVersion(4), """{"Subject":"Desks"}"""), Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
    }

    [Fact]
    public async Task Navigations_and_their_ids_are_filled_filtered_on_and_written()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Customer", Relations.Lookup(9)), ("Customer_Title", new Projected(9, "Ada")), ("Tags", Catalog.Lookups(1, 2)), ("owshiddenversion", 1));
        await using var context = Context<ShipmentsContext>(gateway);

        var shipment = Assert.Single(await context.Shipments.Include(s => s.Customer).Include(s => s.Tags).ToListAsync());

        Assert.Equal((9, "Ada"), (shipment.CustomerId, shipment.Customer?.Title));
        Assert.Equal([1, 2], shipment.TagIds!);
        Assert.Equal(["New", "Large"], shipment.Tags!.Select(t => t.Title));

        var filtered = Assert.Single((await context.Shipments.Where(s => s.CustomerId == 9).ToQueryPlanAsync()).Steps).Caml;
        Assert.Contains("""<Eq><FieldRef Name="Customer" LookupId="TRUE" />""", filtered);

        shipment.SendTo(7);
        context.Shipments.Update(shipment, s => s.CustomerId);
        await context.SaveChangesAsync();

        Assert.Equal("""{"CustomerId":7}""", Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(gateway.WriteBatches).Requests)).Body);
    }

    /// <summary>What the base class can set is not what the item has: its own class says something else of that name.</summary>
    [Fact]
    public async Task A_property_without_a_setter_is_no_column_nor_is_one_that_the_class_hides()
    {
        var (gateway, _) = Fake();
        await using var context = Context<HidingContext>(gateway);

        var step = Assert.Single((await context.Hidings.ToQueryPlanAsync()).Steps);

        Assert.Contains("""<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Stage" /></ViewFields>""", step.Caml);
    }

    [Fact]
    public void Without_an_id_the_message_asks_for_no_public_setter()
    {
        var error = Assert.Throws<InvalidOperationException>(() => Context<KeylessContext>(new FakeSharePointGateway()));

        Assert.Contains("'Keyless' (List Lists/Orders) needs a public 'int Id' property with a setter, which may be private, for the SharePoint item id", error.Message);
    }

    [Fact]
    public async Task A_List_Context_fills_the_ListSets_that_a_base_class_declares_with_a_private_setter()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Subject", "Desks"));
        await using var context = Context<DerivedContext>(gateway);

        Assert.Equal("Desks", Assert.Single(await context.Orders.ToListAsync()).Title);
        Assert.Same(context.Set<Order>(), context.Orders);
        Assert.Same(context.Set<Customer>(), context.Customers);
    }

    /// <summary>A class between them may override the setter alone, so that no class but the first has both.</summary>
    [Fact]
    public async Task A_property_that_overrides_the_getter_alone_is_a_column_with_the_setter_of_the_base_class()
    {
        var (gateway, list) = Fake();
        list.Row(3, ("Subject", " Desks "), ("Stage", "Open"), ("Customer", Relations.Lookup(9)), ("owshiddenversion", 1));
        await using var context = Context<TidyContext>(gateway);

        var order = Assert.Single(await context.Orders.Where(o => o.Subject == " Desks ").ToListAsync());
        Assert.Equal((3, "Desks", "OPEN", 9), (order.Id, order.Subject, order.Stage, order.CustomerId));
        var filtered = Assert.Single(gateway.CamlRequests).ViewXml;
        Assert.Contains("""<Where><Eq><FieldRef Name="Subject" /><Value Type="Text"> Desks </Value></Eq></Where>""", filtered);
        Assert.Equal(["Desks"], await context.Orders.Select(o => o.Subject).ToListAsync());

        order.Subject = " Tables";
        context.Orders.Update(order);
        await context.SaveChangesAsync();
        context.Orders.Update(order, o => o.Subject);
        await context.SaveChangesAsync();

        Assert.Equal(
            ["""{"Subject":"Tables","Stage":"OPEN","CustomerId":9}""", """{"Subject":"Tables"}"""],
            gateway.WriteBatches.SelectMany(b => b.Requests).Cast<WriteRequest.Update>().Select(update => update.Body));
    }

    [Fact]
    public async Task A_property_that_overrides_one_without_a_setter_is_no_column()
    {
        var (gateway, _) = Fake();
        await using var context = Context<LabelledContext>(gateway);

        var step = Assert.Single((await context.Orders.ToQueryPlanAsync()).Steps);

        Assert.Contains("""<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Stage" /></ViewFields>""", step.Caml);
    }

    /// <summary>The Orders, whose title is in the column Subject, with Customers and Tags for their lookups.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Orders) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Customers").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Tags").Column("Title", FieldType.Text).Row(1, ("Title", "New")).Row(2, ("Title", "Large"));
        var orders = gateway.AddList(SiteUrl, "Lists/Orders").Column("Subject", FieldType.Text).Column("Stage", FieldType.Text)
            .Column("Customer", FieldType.Lookup).Column("Tags", FieldType.Lookup, allowsMultipleValues: true);
        return (gateway, orders);
    }

    private static TContext Context<TContext>(FakeSharePointGateway gateway)
        where TContext : ListContext
    {
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);
        try
        {
            return (TContext)Activator.CreateInstance(typeof(TContext), options)!;
        }
        catch (System.Reflection.TargetInvocationException thrown) when (thrown.InnerException is InvalidOperationException refusal)
        {
            throw refusal;
        }
    }

    public abstract class Numbered
    {
        public int Id { get; private set; }
    }

    public sealed class Ticket : Numbered
    {
        public string? Subject { get; set; }
    }

    public abstract class Item
    {
        public int Id { get; set; }
        public string? Title { get; private set; }
        public bool IsDirty { get; private set; }

        public void Rename(string title) => (Title, IsDirty) = (title, true);
    }

    public sealed class Order : Item
    {
        public Order()
        {
        }

        public Order(string title) => Rename(title);

        public string? Stage { get; set; }
    }

    public abstract class Versioned
    {
        public int Id { get; set; }
        public int? Version { get; private set; }
    }

    public sealed class Memo : Versioned
    {
        public string? Subject { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Tag
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public abstract class Sent
    {
        public int Id { get; set; }
        public int? CustomerId { get; private set; }
        public Customer? Customer { get; private set; }
        public IReadOnlyList<int>? TagIds { get; private set; }
        public IReadOnlyList<Tag>? Tags { get; private set; }

        public void SendTo(int customer) => (CustomerId, Customer) = (customer, null);
    }

    public sealed class Shipment : Sent;

    public abstract class Hidden
    {
        public int Id { get; set; }
        public string Label => $"No. {Id}";
        public string? Shown { get; private set; }
        public int Stage { get; private set; }

        public void Show() => (Shown, Stage) = (Label, 1);
    }

    public sealed class Hiding : Hidden
    {
        public new string Shown => "Always";
        public new string? Stage { get; private set; }

        public void Open() => Stage = "Open";
    }

    public abstract class Plain<TCustomerId>
    {
        public virtual int Id { get; private set; }
        public virtual string? Subject { get; set; }
        public virtual string? Stage { get; set; }
        public virtual TCustomerId? CustomerId { get; set; }
        public virtual Customer? Customer { get; set; }
    }

    public abstract class Upper : Plain<int?>
    {
        public override string? Stage { set => base.Stage = value?.ToUpperInvariant(); }
    }

    public sealed class Tidy : Upper
    {
        public override int Id => base.Id;
        public override string? Subject => base.Subject?.Trim();
        public override string? Stage => base.Stage;
        public override int? CustomerId => base.CustomerId;
        public override Customer? Customer => base.Customer;
    }

    public abstract class Unlabelled
    {
        public string? Shown { get; private set; }
        public virtual string? Label => Shown;

        public void Show() => Shown = "Shown";
    }

    /// <summary>Its property <c>Shown</c> is another than the one that it hides, so that one's setter is not its own.</summary>
    public abstract class Relabelled : Unlabelled
    {
        public int Id { get; set; }
        public string? Stage { get; set; }
        public new virtual string? Shown => "Always";
    }

    public sealed class Labelled : Relabelled
    {
        public override string? Label => "Label";
        public override string? Shown => "Never";
    }

    public sealed class Keyless
    {
        public string? Title { get; set; }
    }

    public sealed class NumberedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Ticket>().ToList("Lists/Orders").InSiteRole("CustomerSite");
    }

    public sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasColumnName(o => o.Title, "Subject").Ignore(o => o.IsDirty);
    }

    public abstract class BaseContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; private set; } = null!;
        public virtual ListSet<Customer> Customers { get; private set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasColumnName(o => o.Title, "Subject").Ignore(o => o.IsDirty);
        }
    }

    public sealed class DerivedContext(ListContextOptions options) : BaseContext(options)
    {
        public override ListSet<Customer> Customers => base.Customers;
    }

    public sealed class UnignoredContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasColumnName(o => o.Title, "Subject");
    }

    public sealed class VersionedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Memo> Memos { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Memo>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasVersion(m => m.Version);
    }

    public sealed class ShipmentsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Tag>().ToList("Lists/Tags").InSiteRole("CustomerSite");
            model.Entity<Shipment>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(s => s.Customer).ViaLookup("Customer")
                .HasMany(s => s.Tags).ViaLookup("Tags");
        }
    }

    public sealed class HidingContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Hiding> Hidings { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Hiding>().ToList("Lists/Orders").InSiteRole("CustomerSite");
    }

    public sealed class TidyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Tidy> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Tidy>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
        }
    }

    public sealed class LabelledContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Labelled> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Labelled>().ToList("Lists/Orders").InSiteRole("CustomerSite");
    }

    public sealed class KeylessContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Keyless> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Keyless>().ToList("Lists/Orders").InSiteRole("CustomerSite");
    }
}
