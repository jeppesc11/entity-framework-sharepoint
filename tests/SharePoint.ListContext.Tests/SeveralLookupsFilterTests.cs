using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters that follow more than one Relationship: SharePoint joins one lookup of one item after another, to a column that it filters through a join.
/// Anything else is refused, with what to do instead.
/// </summary>
public sealed class SeveralLookupsFilterTests
{
    public sealed class Continent
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Country
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? Area { get; set; }

        /// <summary>A choice.</summary>
        public string? Kind { get; set; }

        /// <summary>A calculated column that gives text.</summary>
        public string? Label { get; set; }
        public Continent? Continent { get; set; }
        public Customer? Consul { get; set; }
        public IReadOnlyList<int>? LanguagesIds { get; set; }
        public IReadOnlyList<Continent>? Languages { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? City { get; set; }
        public int? Number { get; set; }
        public int? CountryId { get; set; }
        public Country? Country { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public int? PayerNumber { get; set; }

        /// <summary>A customer too, by its number.</summary>
        public Customer? Payer { get; set; }
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public IReadOnlyList<Order>? Orders { get; set; }
    }

    public sealed class TradeContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Shipment> Shipments { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Continent>().ToList("Lists/Continents").InSiteRole("Sales");
            model.Entity<Country>().ToList("Lists/Countries").InSiteRole("Sales")
                .HasOne(c => c.Continent).ViaLookup("CountryContinent")
                .HasOne(c => c.Consul).ViaLookup("CountryConsul")
                .HasMany(c => c.Languages).ViaLookup("CountryLanguages");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales")
                .HasOne(c => c.Country).ViaLookup("CustomerCountry")
                .HasOptionalColumn(c => c.Country);
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales")
                .HasOne(o => o.Customer).ViaLookup("OrderCustomer")
                .HasOne(o => o.Payer).ViaKey(o => o.PayerNumber, c => c.Number);
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("Sales").HasMany(s => s.Orders).ViaLookup("ShipmentOrders");
        }
    }

    /// <summary>
    /// The orders 1 and 2 have a customer in a country on a continent. Those from 3 on lead to no country with a name: the third has no customer, the customer of the
    /// fourth no country, those of the fifth and the sixth lead to an item that is gone, and the country of the last has no name and is on no continent.
    /// </summary>
    private static readonly Dictionary<Type, IReadOnlyList<SimulatedItem>> Items = new()
    {
        [typeof(Continent)] = [Item(1, ("Title", "Europe"))],
        [typeof(Country)] =
        [
            Item(1, ("Title", "Denmark"), ("Area", 43d), ("Label", "Denmark!"), ("CountryContinent", 1), ("CountryConsul", 2)),
            Item(2, ("Title", "Sweden"), ("Area", 450d), ("Label", "Sweden!"), ("CountryContinent", 1)),
            Item(3, ("Label", "!")),
        ],
        [typeof(Customer)] =
        [
            Item(1, ("Title", "Contoso"), ("City", "Aarhus"), ("Number", 11d), ("CustomerCountry", 1)),
            Item(2, ("Title", "Fabrikam"), ("City", "Lund"), ("Number", 12d), ("CustomerCountry", 2)),
            Item(3, ("Title", "Adatum")),
            Item(4, ("Title", "Litware"), ("CustomerCountry", 98)),
            Item(5, ("Title", "Tailspin"), ("City", "Lund"), ("CustomerCountry", 3)),
        ],
        [typeof(Order)] =
        [
            Item(1, ("Title", "O1"), ("OrderCustomer", 1), ("PayerNumber", 12d)),
            Item(2, ("Title", "O2"), ("OrderCustomer", 2), ("PayerNumber", 11d)),
            Item(3, ("Title", "O3")),
            Item(4, ("Title", "O4"), ("OrderCustomer", 3)),
            Item(5, ("Title", "O5"), ("OrderCustomer", 99)),
            Item(6, ("Title", "O6"), ("OrderCustomer", 4)),
            Item(7, ("Title", "O7"), ("OrderCustomer", 5)),
        ],
        [typeof(Shipment)] = [Item(1, ("ShipmentOrders", new[] { 1, 3 })), Item(2, ("ShipmentOrders", new[] { 2 }))],
    };

    private static SimulatedItem Item(int id, params (string Column, object? Value)[] values) =>
        new(id, 1, values.ToDictionary(value => value.Column, value => value.Value));

    private static (TradeContext Context, SimulatedSharePoint SharePoint) Trade()
    {
        var sharePoint = new SimulatedSharePoint();
        var context = new TradeContext(new ListContextOptions().BindSiteRole("Sales", new Uri("https://contoso.sharepoint.com/sites/sales")).UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, entity => Items[entity.ClrType]);
        return (context, sharePoint);
    }

    private static readonly string?[] Nordic = ["Denmark", "Sweden"];

    private static readonly string?[] DenmarkOrNone = ["Denmark", null];

    /// <summary>Filters that SharePoint evaluates through its joins, and the orders that each finds.</summary>
    public static TheoryData<Expression<Func<Order, bool>>, int[]> Joined() => new()
    {
        { o => o.Customer!.Country!.Title == "Denmark", [1] },
        { o => o.Customer!.Country!.Title != "Denmark", [2, 3, 4, 5, 6, 7] },
        { o => o.Customer!.Country!.Title == null, [3, 4, 5, 6, 7] },
        { o => o.Customer!.Country!.Title != null, [1, 2] },
        { o => o.Customer!.Country!.Title!.Contains("mark"), [1] },
        { o => o.Customer!.Country!.Title!.StartsWith("Swe"), [2] },
        { o => Nordic.Contains(o.Customer!.Country!.Title), [1, 2] },
        { o => DenmarkOrNone.Contains(o.Customer!.Country!.Title), [1, 3, 4, 5, 6, 7] },
        { o => o.Customer!.Country!.Label == "Sweden!", [2] },
        { o => o.Customer!.Country!.Label != "Sweden!", [1, 3, 4, 5, 6, 7] },

        // Three lookups away, one of them back to a List that is joined already.
        { o => o.Customer!.Country!.Continent!.Title == "Europe", [1, 2] },
        { o => o.Customer!.Country!.Continent!.Title != "Europe", [3, 4, 5, 6, 7] },
        { o => o.Customer!.Country!.Continent!.Title == null, [3, 4, 5, 6, 7] },
        { o => o.Customer!.Country!.Consul!.City == "Lund" && o.Customer.City == "Aarhus", [1] },

        // With other conditions, on the order, and on what is on the way.
        { o => o.Customer!.Country!.Title == "Denmark" || o.Title == "O5" || o.Customer!.Title == "Adatum", [1, 4, 5] },
        { o => o.Customer!.Country!.Title != "Denmark" && o.Customer.City == "Lund" && o.Id > 2, [7] },
        { o => !(o.Customer!.Country!.Title == "Denmark" || o.Customer.Country.Title == null), [2] },
        { o => o.Customer != null && o.Customer.Country!.Title == null, [4, 6, 7] },
        { o => o.Customer == null || o.Customer.Country!.Title == "Sweden", [2, 3, 5] },
    };

    [Theory]
    [MemberData(nameof(Joined))]
    public async Task A_filter_follows_lookups_in_one_request_and_a_column_is_empty_where_one_of_them_leads_nowhere(Expression<Func<Order, bool>> filter, int[] found)
    {
        var (context, sharePoint) = Trade();
        await using var _ = context;

        Assert.Equal(found, (await context.Orders.Where(filter).ToListAsync()).Select(o => o.Id));
        Assert.Equal(1, sharePoint.Requests);
    }

    [Fact]
    public async Task A_filter_on_a_text_two_lookups_away_is_one_request_in_which_SharePoint_joins_both_Lists()
    {
        var (gateway, orders, _) = Accounts.Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(3)), ("Account_Region_ID", new Projected(5, "5")), ("Account_Region_Title", new Projected(5, "North")));
        await using var context = Accounts.Context(gateway);

        var order = Assert.Single(await context.Orders.Where(o => o.Account!.Region!.Title == "North").ToListAsync());

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="Account_Region_Title" /><Value Type="Lookup">North</Value></Eq></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="Account_Region_ID" /><FieldRef Name="Account_Region_Title" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Account_Region"><Eq><FieldRef List="Account" Name="AccountRegion" RefType="Id" /><FieldRef List="Account_Region" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Account_Region_ID" Type="Lookup" List="Account_Region" ShowField="ID" />""" +
            """<Field Name="Account_Region_Title" Type="Lookup" List="Account_Region" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);

        // As with one lookup, a filter does not load what it follows.
        Assert.Equal(3, order.AccountId);
        Assert.Null(order.Account);
    }

    [Fact]
    public async Task Beside_a_condition_that_takes_a_Reverse_Walk_a_filter_is_still_joined()
    {
        var (context, sharePoint) = Trade();
        await using var _ = context;

        var query = context.Orders.Where(o => o.Customer!.Country!.Title != "Denmark" && o.Customer.Number > 11);

        Assert.Equal([2], (await query.ToListAsync()).Select(o => o.Id));
        Assert.Equal(2, sharePoint.Requests);
        Assert.Equal(["Customer", "Customer.Country"], (await query.ToQueryPlanAsync()).Steps[^1].ServerJoins);
    }

    [Fact]
    public async Task An_Include_or_a_Select_along_the_same_path_shares_its_joins_with_the_filter()
    {
        var (context, _) = Trade();
        await using var __ = context;
        var filtered = context.Orders.Where(o => o.Customer!.Country!.Title == "Denmark");

        var included = (await filtered.Include(o => o.Customer).ThenInclude(c => c!.Country).ThenInclude(c => c!.Continent).ToQueryPlanAsync()).Steps[0];
        var part = (await filtered.Include(o => o.Customer).ToQueryPlanAsync()).Steps[0];
        var selected = Assert.Single((await filtered.Select(o => new { o.Id, o.Customer!.Country!.Title }).ToQueryPlanAsync()).Steps);

        Assert.Equal(["Customer", "Customer.Country", "Customer.Country.Continent"], included.ServerJoins);
        Assert.Equal(["Customer", "Customer.Country"], part.ServerJoins);
        Assert.Equal(["Customer", "Customer.Country"], selected.ServerJoins);
        var order = Assert.Single(await filtered.Include(o => o.Customer).ToListAsync());
        Assert.Equal("Contoso", order.Customer!.Title);
        Assert.Null(order.Customer.Country);
    }

    [Fact]
    public async Task A_filter_across_an_Optional_Column_on_the_way_that_the_Site_lacks_fails_before_it_is_sent()
    {
        var (gateway, site) = (new FakeSharePointGateway(), "https://contoso.sharepoint.com/sites/sales");
        gateway.AddList(site, "Lists/Orders").Column("Title", FieldType.Text).Column("PayerNumber", FieldType.Number).Column("OrderCustomer", FieldType.Lookup);
        gateway.AddList(site, "Lists/Customers").Column("Title", FieldType.Text).Column("City", FieldType.Text).Column("Number", FieldType.Number);
        await using var context = new TradeContext(new ListContextOptions().BindSiteRole("Sales", new Uri(site)).UseGateway(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Where(o => o.Customer!.Country!.Title == null).ToListAsync());

        Assert.Contains("column 'CustomerCountry', an Optional Column that List Lists/Customers", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    private const string ByCustomer =
        "query Customer with that condition first, select the Id of what it finds, and use ids.Contains(i.CustomerId!.Value), with || i.Customer == null where the condition is also met without one";

    private const string ByPayer = "query Customer with that condition first, select the Number of what it finds, without any null, and use keys.Contains(i.PayerNumber)";

    private const string ByOrder = "query Order with that condition first, select the Id of what it finds, and use i.Orders!.Any(one => ids.Contains(one.Id))";

    private static readonly int[] Ids = [1, 2];

    /// <summary>Filters that follow more than one Relationship further than the library does, and what the error says to do.</summary>
    public static TheoryData<Expression<Func<Order, bool>>, string> TooFar() => new()
    {
        // Whether there is a country, and which it is.
        { o => o.Customer!.Country == null, ByCustomer },
        { o => null != o.Customer!.Country, ByCustomer },
        { o => o.Customer!.Country!.Id == 1, ByCustomer },
        { o => Ids.Contains(o.Customer!.Country!.Id), ByCustomer },
        { o => o.Customer!.Country!.Consul!.CountryId == null, ByCustomer },

        // Columns that a join does not filter by, as the property tells, or only the List's schema.
        { o => o.Customer!.Country!.Area > 40, ByCustomer },
        { o => o.Customer!.Country!.Area!.Value > 40, ByCustomer },
        { o => o.Customer!.Country!.Area == null, ByCustomer },
        { o => o.Customer!.Country!.Kind == "Kingdom", ByCustomer },
        { o => o.Customer!.Country!.Label!.Contains("mark"), ByCustomer },
        { o => o.Title == "O2" || o.Customer!.Country!.Label!.StartsWith("Den"), ByCustomer },

        // A Relationship of one's own, or lookups with several values, on the way.
        { o => o.Payer!.Country!.Title == "Denmark", ByPayer },
        { o => o.Payer!.Country == null, ByPayer },
        { o => o.Customer!.Country!.LanguagesIds!.Any(), ByCustomer },
        { o => o.Customer!.Country!.Languages!.Any(l => l.Title == "Danish"), ByCustomer },

        // Only the country can be joined, not the number.
        { o => o.Customer!.Country!.Title == "Denmark" || o.Customer.Number > 11, ByCustomer },
    };

    [Theory]
    [MemberData(nameof(TooFar))]
    public async Task A_filter_that_goes_further_is_refused_with_the_way_to_find_the_same(Expression<Func<Order, bool>> filter, string way)
    {
        var (context, sharePoint) = Trade();
        await using var _ = context;

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(filter).ToListAsync());

        Assert.Contains(way, error.Message);
        Assert.Contains("Entity 'Order'", error.Message);
        Assert.Equal(0, sharePoint.Requests);
    }

    [Fact]
    public async Task A_filter_that_goes_on_from_the_items_of_a_lookup_with_several_values_is_refused_with_the_way_to_find_the_same()
    {
        var (context, _) = Trade();
        await using var __ = context;

        foreach (var filter in new Expression<Func<Shipment, bool>>[]
        {
            s => s.Orders!.Any(o => o.Customer!.City == "Aarhus"),
            s => s.Orders!.Any(o => o.Customer == null),
            s => s.Orders!.Any(o => o.Title == "O1" && o.Customer!.Country!.Title == "Denmark"),
        })
        {
            Assert.Contains(ByOrder, (await Assert.ThrowsAsync<NotSupportedException>(() => context.Shipments.Where(filter).ToListAsync())).Message);
        }
    }

    [Fact]
    public async Task The_ways_that_the_errors_show_find_what_was_asked_for()
    {
        var (context, _) = Trade();
        await using var __ = context;

        // o.Customer!.Country == null, which is met without a customer too.
        var ids = await context.Customers.Where(c => c.Country == null).Select(c => c.Id).ToListAsync();
        Assert.Equal([3, 4, 5, 6], (await context.Orders.Where(i => ids.Contains(i.CustomerId!.Value) || i.Customer == null).ToListAsync()).Select(o => o.Id));

        // o.Customer!.Country!.Area > 400, which is not.
        ids = await context.Customers.Where(c => c.Country!.Area > 400).Select(c => c.Id).ToListAsync();
        Assert.Equal([2], (await context.Orders.Where(i => ids.Contains(i.CustomerId!.Value)).ToListAsync()).Select(o => o.Id));

        // o.Payer!.Country!.Title == "Denmark"
        var keys = await context.Customers.Where(c => c.Country!.Title == "Denmark").Select(c => c.Number).ToListAsync();
        Assert.Equal([2], (await context.Orders.Where(i => keys.Contains(i.PayerNumber)).ToListAsync()).Select(o => o.Id));

        // s.Orders!.Any(o => o.Customer!.City == "Aarhus")
        ids = await context.Orders.Where(o => o.Customer!.City == "Aarhus").Select(o => o.Id).ToListAsync();
        Assert.Equal([1], (await context.Shipments.Where(i => i.Orders!.Any(one => ids.Contains(one.Id))).ToListAsync()).Select(s => s.Id));
    }
}
