using System.Linq.Expressions;
using System.Reflection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Selects that take items as a base class or an interface of theirs, or as a query.</summary>
public sealed class CastInSelectTests
{
    [Theory]
    [InlineData("Cast to a base class")]
    [InlineData("OfType to an interface")]
    [InlineData("Cast to the class")]
    [InlineData("OfType to the class")]
    [InlineData("OfType to an interface and back")]
    [InlineData("a cast of the whole collection")]
    [InlineData("AsQueryable")]
    [InlineData("AsQueryable after a cast")]
    [InlineData("AsQueryable before a cast")]
    public async Task Items_taken_as_something_else_lead_on_as_they_do_without(string taken)
    {
        Expression<Func<Shipment, List<Customer?>>> customers = taken switch
        {
            "Cast to a base class" => s => s.Orders!.Cast<Billed>().Select(o => o.Customer).ToList(),
            "OfType to an interface" => s => s.Orders!.OfType<IHasCustomer>().Select(o => o.Customer).ToList(),
            "Cast to the class" => s => s.Orders!.Cast<Order>().Select(o => o.Customer).ToList(),
            "OfType to the class" => s => s.Orders!.OfType<Order>().Select(o => o.Customer).ToList(),
            "OfType to an interface and back" => s => s.Orders!.OfType<IHasCustomer>().Cast<Order>().Select(o => o.Customer).ToList(),
            "AsQueryable" => s => s.Orders!.AsQueryable().Select(o => o.Customer).ToList(),
            "AsQueryable after a cast" => s => s.Orders!.Cast<Billed>().AsQueryable().Select(o => o.Customer).ToList(),
            "AsQueryable before a cast" => s => s.Orders!.AsQueryable().OfType<IHasCustomer>().Select(o => o.Customer).ToList(),
            _ => s => ((IEnumerable<IHasCustomer>)s.Orders!).Select(o => o.Customer).ToList(),
        };
        Expression<Func<Shipment, List<string?>>> cities = taken switch
        {
            "Cast to a base class" => s => s.Orders!.Cast<Billed>().Select(o => o.Customer!.City).ToList(),
            "OfType to an interface" => s => s.Orders!.OfType<IHasCustomer>().Select(o => o.Customer!.City).ToList(),
            "Cast to the class" => s => s.Orders!.Cast<Order>().Select(o => o.Customer!.City).ToList(),
            "OfType to the class" => s => s.Orders!.OfType<Order>().Select(o => o.Customer!.City).ToList(),
            "OfType to an interface and back" => s => s.Orders!.OfType<IHasCustomer>().Cast<Order>().Select(o => o.Customer!.City).ToList(),
            "AsQueryable" => s => s.Orders!.AsQueryable().Select(o => o.Customer!.City).ToList(),
            "AsQueryable after a cast" => s => s.Orders!.Cast<Billed>().AsQueryable().Select(o => o.Customer!.City).ToList(),
            "AsQueryable before a cast" => s => s.Orders!.AsQueryable().OfType<IHasCustomer>().Select(o => o.Customer!.City).ToList(),
            _ => s => ((IEnumerable<IHasCustomer>)s.Orders!).Select(o => o.Customer!.City).ToList(),
        };

        var (found, asked) = await RunAsync(customers);
        var (foundCities, askedForCities) = await RunAsync(cities);

        Assert.Equal([["Ada"], [null, "Ada"], []], found.Select(one => one.Select(c => c?.Title)));
        Assert.Equal([["Aarhus"], [null, "Aarhus"], []], foundCities);
        Assert.Equal((await RunAsync(s => s.Orders!.Select(o => o.Customer).ToList())).Asked, asked);
        Assert.Equal((await RunAsync(s => s.Orders!.Select(o => o.Customer!.City).ToList())).Asked, askedForCities);
    }

    /// <summary>What the lambdas after it name is all that is read, so an interface does not take every column of the items.</summary>
    [Fact]
    public async Task Any_operator_can_follow_a_cast()
    {
        var (found, asked) = await RunAsync(s => new
        {
            First = s.Orders!.Cast<IHasCustomer>().OrderByDescending(o => o.Title).FirstOrDefault()!.Customer!.City,
            Without = s.Orders!.OfType<IHasCustomer>().Count(o => o.Customer == null),
            Cities = s.Orders!.Select(o => o.Customer).OfType<ICustomer>().Select(c => c.City).ToList(),
        });
        var (_, without) = await RunAsync(s => new
        {
            First = s.Orders!.OrderByDescending(o => o.Title).FirstOrDefault()!.Customer!.City,
            Without = s.Orders!.Count(o => o.Customer == null),
            Cities = s.Orders!.Select(o => o.Customer).Select(c => c!.City).ToList(),
        });

        Assert.Equal(["Aarhus", null, null], found.Select(one => one.First));
        Assert.Equal([0, 1, 0], found.Select(one => one.Without));
        Assert.Equal([["Aarhus"], ["Aarhus"], []], found.Select(one => one.Cities));
        Assert.Equal(without, asked);
    }

    /// <summary>.NET runs them on the items in memory too, and gets their lambdas quoted.</summary>
    [Fact]
    public async Task Any_operator_can_follow_an_AsQueryable()
    {
        var (found, asked) = await RunAsync(s => new
        {
            First = s.Orders!.AsQueryable().OrderByDescending(o => o.Title).ThenBy(o => o.Id).FirstOrDefault()!.Customer!.City,
            Without = s.Orders!.AsQueryable().Count(o => o.Customer == null),
            InAarhus = s.Orders!.AsQueryable().Any(o => o.Customer!.City!.StartsWith("Aar")),
            Regions = s.Orders!.AsQueryable().Where(o => o.Customer != null).Select(o => o.Customer).Select(c => c!.Region!.Title).ToList(),
            Several = s.Orders!.AsQueryable().SelectMany(o => new[] { o.Customer!.City, s.Title }).ToList(),
            ByTitle = s.Orders!.AsQueryable().GroupBy(o => o.Title).Select(g => g.First().Customer!.City).ToList(),
        });
        var (without, askedWithout) = await RunAsync(s => new
        {
            First = s.Orders!.OrderByDescending(o => o.Title).ThenBy(o => o.Id).FirstOrDefault()!.Customer!.City,
            Without = s.Orders!.Count(o => o.Customer == null),
            InAarhus = s.Orders!.Any(o => o.Customer!.City!.StartsWith("Aar")),
            Regions = s.Orders!.Where(o => o.Customer != null).Select(o => o.Customer).Select(c => c!.Region!.Title).ToList(),
            Several = s.Orders!.SelectMany(o => new[] { o.Customer!.City, s.Title }).ToList(),
            ByTitle = s.Orders!.GroupBy(o => o.Title).Select(g => g.First().Customer!.City).ToList(),
        });

        Assert.Equal(["Aarhus", null, null], found.Select(one => one.First));
        Assert.Equal([0, 1, 0], found.Select(one => one.Without));
        Assert.Equal([true, true, false], found.Select(one => one.InAarhus));
        Assert.Equal([["Aarhus", "Spring"], [null, "Summer", "Aarhus", "Summer"], []], found.Select(one => one.Several));
        Assert.Equal(without.Select(one => one.Regions), found.Select(one => one.Regions));
        Assert.Equal(without.Select(one => one.ByTitle), found.Select(one => one.ByTitle));
        Assert.Equal(askedWithout, asked);
    }

    /// <summary>What it is for: an operator on a query takes a condition that the application keeps as an expression.</summary>
    [Fact]
    public async Task A_condition_that_a_variable_holds_is_read_as_one_that_is_written_there()
    {
        Expression<Func<Order, bool>> isInAarhus = o => o.Customer!.City == "Aarhus";
        Expression<Func<Shipment, List<string?>>> written = s => s.Orders!.Where(o => o.Customer!.City == "Aarhus").Select(o => o.Title).ToList();

        var (ofVariable, asked) = await RunAsync(s => s.Orders!.AsQueryable().Where(isInAarhus).Select(o => o.Title).ToList());
        var (ofProperty, askedByProperty) = await RunAsync(s => s.Orders!.AsQueryable().Where(IsInAarhus).Select(o => o.Title).ToList());

        Assert.Equal([["Chairs"], ["Chairs"], []], ofVariable);
        Assert.Equal(ofVariable, ofProperty);
        var expected = (await RunAsync(written)).Asked;
        Assert.Equal(expected, asked);
        Assert.Equal(expected, askedByProperty);
    }

    /// <summary>One that runs what it is given gets it with the customers, and one that reads a name from it finds that.</summary>
    [Fact]
    public async Task An_operator_of_the_applications_own_on_a_query_can_go_by_a_navigation()
    {
        Expression<Func<Order, bool>> isInAarhus = o => o.Customer!.City == "Aarhus";

        var (found, asked) = await RunAsync(s => s.Orders!.AsQueryable().WhereIf(true, o => o.Customer!.City == "Aarhus").Select(o => o.Title).ToList());
        var (ofVariable, askedByVariable) = await RunAsync(s => s.Orders!.AsQueryable().WhereIf(true, isInAarhus).Select(o => o.Title).ToList());
        var (sorted, _) = await RunAsync(s => s.Orders!.AsQueryable().SortedBy(o => o.Title).Select(o => o.Title).ToList());

        Assert.Equal([["Chairs"], ["Chairs"], []], found);
        Assert.Equal(found, ofVariable);
        Assert.Equal(asked, askedByVariable);
        Assert.Equal([["Chairs"], ["Chairs", "Tables"], []], sorted);
    }

    /// <summary>
    /// What a method makes of the item is not there before the query runs, so nobody can tell what it reads. It read null through a navigation. Entity Framework
    /// refuses it too.
    /// </summary>
    [Fact]
    public async Task An_expression_that_is_made_from_the_item_is_refused_before_anything_is_sent()
    {
        var gateway = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Shipments.Select(s => s.Orders!.AsQueryable().Where(IsIn(s.Title)).Select(o => o.Title).ToList()).ToListAsync());
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Shipments.Select(s => s.Orders!.AsQueryable().WhereIf(true, IsIn(s.Title)).Count()).ToListAsync());

        Assert.Contains("CastInSelectTests.IsIn(s.Title)", error.Message);
        Assert.Contains("reads of 'Order'", error.Message);
        Assert.Contains("Write the lambda itself there", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task An_OfType_that_no_item_fits_gives_nothing()
    {
        var (found, _) = await RunAsync(s => new
        {
            Orders = s.Orders!.OfType<RushOrder>().ToList(),
            Customers = s.Orders!.OfType<RushOrder>().Select(o => o.Customer).ToList(),
            Cities = s.Orders!.OfType<RushOrder>().Select(o => o.Customer!.City).ToList(),
            RegionsOfTheirs = s.Orders!.OfType<RushOrder>().Select(o => o.Customer).Select(c => c!.Region!.Title).ToList(),
            First = s.Orders!.OfType<RushOrder>().FirstOrDefault()!.Customer!.City,
            Regions = s.Orders!.Cast<object>().OfType<Customer>().Select(c => c.Region!.Title).ToList(),
            Again = s.Orders!.Cast<object>().OfType<Customer>().Cast<object>().OfType<IHasCustomer>().Select(c => c.Customer!.City).ToList(),
        });

        Assert.Equal(3, found.Count);
        Assert.All(found, one =>
        {
            Assert.Empty(one.Orders);
            Assert.Empty(one.Customers);
            Assert.Empty(one.Cities);
            Assert.Empty(one.RegionsOfTheirs);
            Assert.Null(one.First);
            Assert.Empty(one.Regions);
            Assert.Empty(one.Again);
        });
    }

    /// <summary>It would read as null what was not fetched, and say that an order has no customer.</summary>
    [Theory]
    [InlineData("an interface")]
    [InlineData("a base class")]
    [InlineData("the class")]
    [InlineData("a cast of each")]
    [InlineData("items of two collections")]
    [InlineData("items of two collections as a query")]
    [InlineData("a customer")]
    public async Task A_navigation_of_what_comes_by_no_one_navigation_throws_before_any_item_is_read(string read)
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        Func<Task> run = read switch
        {
            "an interface" => () => context.Shipments.Select(s => ((IHasCustomer)(s.Title == "Summer" ? s.MainOrder! : s.Orders![0])).Customer).ToListAsync(),
            "a base class" => () => context.Shipments.Select(s => ((Billed)(s.Title == "Summer" ? s.MainOrder! : s.Orders![0])).Customer!.City).ToListAsync(),
            "the class" => () => context.Shipments.Select(s => (s.Title == "Summer" ? s.MainOrder! : s.Orders![0]).Customer).ToListAsync(),
            "a cast of each" => () => context.Shipments.Select(s => (s.Title == "Summer" ? (IHasCustomer)s.MainOrder! : (IHasCustomer)s.Orders![0]).Customer).ToListAsync(),
            "items of two collections" => () => context.Shipments
                .Select(s => s.Orders!.Cast<IHasCustomer>().Append(s.MainOrder!).Select(o => o.Customer!.City).ToList()).ToListAsync(),
            "items of two collections as a query" => () => context.Shipments
                .Select(s => s.Orders!.AsQueryable().Append(s.MainOrder!).Select(o => o.Customer!.City).ToList()).ToListAsync(),
            _ => () => context.Shipments
                .Select(s => ((ICustomer)(s.Title == "Summer" ? s.MainOrder!.Customer! : s.Orders![0].Customer!)).Region!.Title).ToListAsync(),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Contains(read == "a customer" ? "'Customer.Region'" : "'Order.Customer'", error.Message);
        Assert.Contains("cannot tell by which navigation", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_cast_of_each_item_leads_on_as_the_item_does()
    {
        var (found, asked) = await RunAsync(s => new
        {
            Cast = s.Orders!.Select(o => ((IHasCustomer)o).Customer!.City).ToList(),
            As = s.Orders!.Select(o => (o as IHasCustomer)!.Customer!.City).ToList(),
            FromCast = s.Orders!.Select(o => (IHasCustomer)o).Select(o => o.Customer!.City).ToList(),
        });

        Assert.Equal([["Aarhus"], [null, "Aarhus"], []], found.Select(one => one.Cast));
        Assert.Equal(found.Select(one => one.Cast), found.Select(one => one.As));
        Assert.Equal(found.Select(one => one.Cast), found.Select(one => one.FromCast));
        Assert.Equal((await RunAsync(s => s.Orders!.Select(o => o.Customer!.City).ToList())).Asked, asked);
    }

    [Fact]
    public async Task A_query_held_as_one_of_an_interface_leads_on_as_the_items_do()
    {
        await using var context = Context(Fake());
        IListQueryable<IHasCustomer> orders = context.Orders;

        Assert.Equal(["Aarhus", null], await orders.Select(o => o.Customer!.City).ToListAsync());
    }

    /// <summary>An application's own objects hold what they hold, whatever class they are taken as.</summary>
    [Fact]
    public async Task Items_from_elsewhere_are_read_as_they_are()
    {
        IHasCustomer[] known = [new Order { Title = "Spring", Customer = new Customer { City = "Odense" } }];

        var (found, _) = await RunAsync(s => known.Where(k => k.Title == s.Title).Select(k => k.Customer!.City).ToList());

        Assert.Equal([["Odense"], [], []], found);
    }

    private static Expression<Func<Order, bool>> IsInAarhus => o => o.Customer!.City == "Aarhus";

    private static Expression<Func<Order, bool>> IsIn(string? city) => o => o.Customer!.City == city;

    private static async Task<(List<T> Found, List<string> Asked)> RunAsync<T>(Expression<Func<Shipment, T>> selector)
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        var found = await context.Shipments.Select(selector).ToListAsync();
        return (found, gateway.CamlRequests.Select(request => request.ViewXml).ToList());
    }

    /// <summary>
    /// Shipments 1 and 2, of orders 5 (Chairs, for customer 9) and 6 (Tables, for none), the second of which has both and order 5 as its main one, and
    /// shipment 3 of nothing.
    /// </summary>
    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Regions").Column("Title", FieldType.Text);
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Customers").Column("Title", FieldType.Text).Column("City", FieldType.Text).Column("Region", FieldType.Lookup);
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Orders").Column("Title", FieldType.Text).Column("Stage", FieldType.Text).Column("Customer", FieldType.Lookup)
            .Row(5, ("Title", "Chairs"), ("Customer", Relations.Lookup(9)), ("Customer_Title", new Projected(9, "Ada")), ("Customer_City", new Projected(9, "Aarhus")))
            .Row(6, ("Title", "Tables"), ("Customer", Relations.NoLookup()));
        gateway.AddList(Catalog.CustomerSiteUrl, "Lists/Shipments")
            .Column("Title", FieldType.Text).Column("Orders", FieldType.Lookup, allowsMultipleValues: true).Column("MainOrder", FieldType.Lookup)
            .Row(1, ("Title", "Spring"), ("Orders", Catalog.Lookups(5)), ("MainOrder", Relations.NoLookup()))
            .Row(2, ("Title", "Summer"), ("Orders", Catalog.Lookups(6, 5)), ("MainOrder", Relations.Lookup(5)))
            .Row(3, ("Title", "Autumn"), ("Orders", Catalog.Lookups()), ("MainOrder", Relations.NoLookup()));
        return gateway;
    }

    private static ShipmentsContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Catalog.CustomerSiteUrl)).UseGateway(gateway));

    public interface IHasCustomer
    {
        string? Title { get; }
        Customer? Customer { get; }
    }

    public interface ICustomer
    {
        string? City { get; }
        Region? Region { get; }
    }

    public sealed class Region
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Customer : ICustomer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? City { get; set; }
        public Region? Region { get; set; }
    }

    public abstract class Billed
    {
        public Customer? Customer { get; set; }
    }

    public class Order : Billed, IHasCustomer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
    }

    /// <summary>No Entity of the List Context, so no item is one.</summary>
    public sealed class RushOrder : Order;

    public sealed class Shipment
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public List<Order>? Orders { get; set; }
        public Order? MainOrder { get; set; }
    }

    public sealed class ShipmentsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Region>().ToList("Lists/Regions").InSiteRole("CustomerSite");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite").HasOne(c => c.Region).ViaLookup("Region");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOne(o => o.Customer).ViaLookup("Customer");
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("CustomerSite")
                .HasMany(s => s.Orders).ViaLookup("Orders")
                .HasOne(s => s.MainOrder).ViaLookup("MainOrder");
        }
    }
}

file static class OwnOperators
{
    public static IQueryable<T> WhereIf<T>(this IQueryable<T> items, bool isAsked, Expression<Func<T, bool>> condition) => isAsked ? items.Where(condition) : items;

    public static IEnumerable<T> SortedBy<T>(this IQueryable<T> items, Expression<Func<T, string?>> property)
    {
        var sorted = (PropertyInfo)((MemberExpression)property.Body).Member;
        return items.AsEnumerable().OrderBy(item => (string?)sorted.GetValue(item), StringComparer.Ordinal);
    }
}
