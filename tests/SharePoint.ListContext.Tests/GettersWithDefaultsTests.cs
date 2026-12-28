using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using static SharePoint.Lists.Tests.Catalog;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

/// <summary>A class may give a value for a property that holds none. A query sets every property that it reads all the same, so that each holds what its own column does.</summary>
public sealed class GettersWithDefaultsTests
{
    [Fact]
    public async Task A_property_that_falls_back_on_another_does_not_follow_that_once_it_is_read()
    {
        var gateway = Fake();
        await using var context = Context(gateway);

        var address = (await context.Addresses.ToListAsync())[1];

        address.BillTo = "New Street 5";
        context.Addresses.Update(address);
        await context.SaveChangesAsync();
        Assert.Contains("""
            {"BillTo":"New Street 5","ShipTo":"Main Street 1"
            """, Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(gateway.WriteBatches).Requests)).Body);
    }

    /// <summary>A Server Join brings a line of text along, while a choice takes a query of its own. With no limit, the address that the first one leads to is itself in the result.</summary>
    [Theory]
    [InlineData(FieldType.Text, 1)]
    [InlineData(FieldType.Choice, 1)]
    [InlineData(FieldType.Text, 2)]
    [InlineData(FieldType.Choice, 2)]
    public async Task Nor_does_it_on_an_address_that_an_Include_leads_to(FieldType shipTo, int most)
    {
        await using var context = Context(Fake(shipTo));

        var earlier = (await context.Addresses.Include(a => a.Earlier).Take(most).ToListAsync())[0].Earlier!;

        Assert.Equal(("Main Street 1", "Main Street 1"), (earlier.BillTo, earlier.ShipTo));
        earlier.BillTo = "New Street 5";
        Assert.Equal("Main Street 1", earlier.ShipTo);
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public async Task An_item_without_any_ids_has_a_list_of_its_own_and_not_the_one_that_its_class_begins_with(bool isIncluded, int most)
    {
        await using var context = Context(Fake());
        IListQueryable<Address> query = isIncluded ? context.Addresses.Include(a => a.Earlier) : context.Addresses;
        var first = (await query.Take(most).ToListAsync())[0];
        var address = isIncluded ? first.Earlier! : first;

        address.LinesIds.Add(5);
        address.OthersIds.Add(6);

        Assert.Equal([5], address.LinesIds);
        Assert.Equal([6], address.OthersIds);
        Assert.Empty(new Address().LinesIds);
        Assert.Empty(new Address().OthersIds);
    }

    private static FakeSharePointGateway Fake(FieldType shipTo = FieldType.Text)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Addresses")
            .Column("BillTo", FieldType.Text)
            .Column("ShipTo", shipTo)
            .Column("Earlier", FieldType.Lookup)
            .Column("Lines", FieldType.Lookup, allowsMultipleValues: true)
            .Column("Others", FieldType.Lookup, allowsMultipleValues: true)
            .Row(1, ("BillTo", "Harbour 2"), ("ShipTo", "Harbour 2"), ("Earlier", Lookup(2)), ("Lines", Lookups()), ("Others", Lookups()), ("owshiddenversion", 4),
                ("Earlier_BillTo", new Projected(2, "Main Street 1")), ("Earlier_ShipTo", new Projected(2, "Main Street 1")))
            .Row(2, ("BillTo", "Main Street 1"), ("ShipTo", "Main Street 1"), ("Earlier", NoLookup()), ("Lines", Lookups()), ("Others", Lookups()), ("owshiddenversion", 4));
        return gateway;
    }

    private static AddressContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));

    public sealed class Address
    {
        private static readonly List<int> None = [];

        private string? _shipTo;

        public int Id { get; set; }
        public string? BillTo { get; set; }

        public string? ShipTo
        {
            get => _shipTo ?? BillTo;
            set => _shipTo = value;
        }

        public int? EarlierId { get; set; }
        public Address? Earlier { get; set; }
        public IList<int> LinesIds { get; set; } = Array.Empty<int>();
        public IReadOnlyList<AddressLine>? Lines { get; set; }
        public List<int> OthersIds { get; set; } = None;
        public IReadOnlyList<AddressLine>? Others { get; set; }
    }

    public sealed class AddressLine
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    private sealed class AddressContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Address> Addresses { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<AddressLine>().ToList("Lists/Lines").InSiteRole("CustomerSite");
            model.Entity<Address>()
                .ToList("Lists/Addresses")
                .InSiteRole("CustomerSite")
                .HasOne(a => a.Earlier).ViaLookup("Earlier")
                .HasMany(a => a.Lines).ViaLookup("Lines")
                .HasMany(a => a.Others).ViaLookup("Others");
        }
    }
}
