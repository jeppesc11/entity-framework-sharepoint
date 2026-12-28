using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A lookup to an item that is gone: deleted, or in the recycle bin. The lookup keeps its id, and a Server Join finds no item there
/// (verified on a tenant).
/// </summary>
public sealed class GoneItemTests
{
    [Theory]
    [InlineData(FieldType.Choice)] // Not projected through a join, so a follow-up fetch reads it.
    [InlineData(FieldType.Text)]
    public async Task Its_navigation_is_null_and_the_lookup_keeps_its_id(FieldType kind)
    {
        var (gateway, lists) = Fake(kind: kind);
        lists.Orders
            .Row(1, ("Title", "O1"), ("OrderPart", Lookup(5)), ("Part_Title", new Projected(5, "Wheel")), ("Part_Kind", new Projected(5, "Round")), ("Part_Size", new Projected(5, "7")))
            .Row(2, ("Title", "O2"), ("OrderPart", Lookup(6)), ("Part_owshiddenversion", null));
        lists.Parts.Row(5, ("Kind", "Round"));
        await using var context = Context(gateway);

        var result = await context.Orders.Include(o => o.Part).ToListAsync();

        Assert.Equal([5, 6], result.Select(o => o.PartId));
        Assert.Equal(("Wheel", "Round", 7), (result[0].Part!.Title, result[0].Part!.Kind, result[0].Part!.Size));
        Assert.Null(result[1].Part);
        Assert.Equal(kind == FieldType.Choice ? [5] : [], IdsFetched(gateway, lists.Parts));
    }

    [Theory]
    [InlineData(FieldType.Choice)] // Every order is fetched by id for it, and those lookups with it.
    [InlineData(FieldType.Text)] // An order is fetched only where the join finds no part.
    public async Task So_does_a_lookup_that_ThenInclude_goes_on_by(FieldType stage)
    {
        var (gateway, lists) = Fake(stage: stage);
        lists.Crates
            .Row(1, ("CrateOrder", Lookup(1)), ("Order_Part_ID", new Projected(5, "5")), ("Order_Part_Title", new Projected(5, "Wheel")), ("Order_Part_Size", new Projected(5, "7")))
            .Row(2, ("CrateOrder", Lookup(2)), ("Order_Part_ID", null))
            .Row(3, ("CrateOrder", Lookup(3)), ("Order_Part_ID", null))
            .Row(4, ("CrateOrder", Lookup(2)), ("Order_Part_ID", null));
        lists.Orders
            .Row(1, ("Stage", "New"), ("OrderPart", Lookup(5)))
            .Row(2, ("Stage", "New"), ("OrderPart", Lookup(6)))
            .Row(3, ("Stage", "New"), ("OrderPart", NoLookup()));
        await using var context = Context(gateway);
        var query = context.Crates.Include(c => c.Order).ThenInclude(o => o!.Part);

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([5, 6, null, 6], result.Select(c => c.Order!.PartId));
        Assert.Equal(["Wheel", null, null, null], result.Select(c => c.Order!.Part?.Title));
        Assert.Equal(stage == FieldType.Choice ? [1, 2, 3] : [2, 3], IdsFetched(gateway, lists.Orders));
        Assert.Equal(stage == FieldType.Text, plan.ToString().Contains("by ID, only of those whose Part the Server Join does not find, in chunks"));

        context.Orders.Update(result[1].Order!);
        await context.SaveChangesAsync();
        Assert.EndsWith("\"OrderPartId\":6}", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task An_id_that_cannot_be_null_is_there_too()
    {
        var (gateway, lists) = Fake();
        lists.Pallets.Row(1, ("PalletCrate", Lookup(4)), ("Crate_Order_ID", null));
        lists.Crates.Row(4, ("CrateOrder", Lookup(7)));
        await using var context = Context(gateway);

        var pallet = Assert.Single(await context.Pallets.Include(p => p.Crate).ThenInclude(c => c!.Order).ToListAsync());

        Assert.Equal((7, null), (pallet.Crate!.OrderId, pallet.Crate.Order));
    }

    [Fact]
    public async Task Nothing_is_fetched_for_it_where_every_join_finds_an_item_or_the_id_is_not_read()
    {
        var (gateway, lists) = Fake();
        lists.Crates.Row(1, ("CrateOrder", Lookup(1)), ("Order_Part_ID", new Projected(5, "5")), ("Order_Part_Size", new Projected(5, "7")));
        await using var context = Context(gateway);

        var crate = Assert.Single(await context.Crates.Include(c => c.Order).ThenInclude(o => o!.Part).ToListAsync());
        lists.Crates.Row(2, ("CrateOrder", Lookup(2)), ("Order_Part_ID", null));
        var titles = await context.Crates.Select(c => c.Order!.Part!.Title).ToListAsync();

        Assert.Equal((5, 7), (crate.Order!.PartId, crate.Order.Part!.Size));
        Assert.Equal([null, null], titles);
        Assert.Empty(IdsFetched(gateway, lists.Orders));
    }

    [Fact]
    public async Task A_Select_takes_it_for_none_and_reads_the_id_that_the_lookup_keeps()
    {
        var (gateway, lists) = Fake(kind: FieldType.Choice);
        lists.Orders.Row(2, ("OrderPart", Lookup(6)), ("Part_owshiddenversion", null));
        await using var context = Context(gateway);

        var result = await context.Orders.Select(o => new
        {
            o.Part!.Id,
            LongId = (long?)o.Part.Id,
            o.Part.Title,
            o.Part.Kind,
            Size = (int?)o.Part.Size,
            LongSize = (long?)o.Part.Size,
            DecimalSize = (decimal?)o.Part.Size,
            DoubleSize = (double?)o.Part.Size,
            SizeOrNone = o.Part == null ? 0 : o.Part.Size,
            IsThere = o.Part != null,
            o.Part,
        }).ToListAsync();

        Assert.Equal(
            new
            {
                Id = 6,
                LongId = (long?)6,
                Title = (string?)null,
                Kind = (string?)null,
                Size = (int?)null,
                LongSize = (long?)null,
                DecimalSize = (decimal?)null,
                DoubleSize = (double?)null,
                SizeOrNone = 0,
                IsThere = false,
                Part = (Part?)null,
            },
            Assert.Single(result));
    }

    [Fact]
    public async Task An_Update_of_the_Entity_that_points_at_it_writes_its_id_back()
    {
        var (gateway, lists) = Fake(kind: FieldType.Choice);
        lists.Orders.Row(2, ("Title", "O2"), ("Stage", "New"), ("OrderPart", Lookup(6)), ("Part_owshiddenversion", null), ("owshiddenversion", 1));
        await using var context = Context(gateway);
        var order = Assert.Single(await context.Orders.Include(o => o.Part).ToListAsync());

        order.Title = "Edited";
        context.Orders.Update(order);
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"Edited","Stage":"New","OrderPartId":6}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    /// <summary>The Lists of a chain of lookups: pallets, their crates, the crates' orders and the orders' parts.</summary>
    /// <param name="stage">The type of the orders' column Stage.</param>
    /// <param name="kind">The type of the parts' column Kind.</param>
    private static (FakeSharePointGateway Gateway, OrderLists Lists) Fake(FieldType stage = FieldType.Text, FieldType kind = FieldType.Text)
    {
        var gateway = new FakeSharePointGateway();
        return (gateway, new OrderLists(
            gateway.AddList(CustomerSiteUrl, "Lists/Pallets").Column("PalletCrate", FieldType.Lookup),
            gateway.AddList(CustomerSiteUrl, "Lists/Crates").Column("CrateOrder", FieldType.Lookup),
            gateway.AddList(CustomerSiteUrl, "Lists/Orders").Column("Title", FieldType.Text).Column("Stage", stage).Column("OrderPart", FieldType.Lookup),
            gateway.AddList(CustomerSiteUrl, "Lists/Parts").Column("Title", FieldType.Text).Column("Kind", kind).Column("Size", FieldType.Number)));
    }

    private static OrdersContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

    /// <summary>The ids that items of a List were fetched by.</summary>
    private static IEnumerable<int> IdsFetched(FakeSharePointGateway gateway, FakeSharePointGateway.FakeList list) =>
        gateway.CamlRequests.Where(r => r.ListId == list.Id).SelectMany(r => XElement.Parse(r.ViewXml).Descendants("Value")).Select(v => (int)v);

    private sealed record OrderLists(
        FakeSharePointGateway.FakeList Pallets, FakeSharePointGateway.FakeList Crates, FakeSharePointGateway.FakeList Orders, FakeSharePointGateway.FakeList Parts);

    public sealed class Pallet
    {
        public int Id { get; set; }
        public Crate? Crate { get; set; }
    }

    public sealed class Crate
    {
        public int Id { get; set; }
        public int OrderId { get; set; }
        public Order? Order { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public int? PartId { get; set; }
        public Part? Part { get; set; }
    }

    public sealed class Part
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Kind { get; set; }
        public int Size { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Pallet> Pallets { get; set; } = null!;
        public ListSet<Crate> Crates { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Pallet>().ToList("Lists/Pallets").InSiteRole("CustomerSite").HasOne(p => p.Crate).ViaLookup("PalletCrate");
            model.Entity<Crate>().ToList("Lists/Crates").InSiteRole("CustomerSite").HasOne(c => c.Order).ViaLookup("CrateOrder");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Part).ViaLookup("OrderPart");
            model.Entity<Part>().ToList("Lists/Parts").InSiteRole("CustomerSite");
        }
    }
}
