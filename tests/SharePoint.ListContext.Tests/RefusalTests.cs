using System.Linq.Expressions;
using System.Text.RegularExpressions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What is ordinary in Entity Framework, and that SharePoint cannot be asked: each is refused before anything is sent, with a reason that is true and what to write
/// instead, which is then not refused.
/// </summary>
public sealed class RefusalTests
{
    private const string InMemory = "read the items, and filter in memory, e.g. (await query.ToListAsync()).Where(...)";

    /// <summary>A filter, words that its message has, and what to write instead; <c>null</c> where that is to filter in memory.</summary>
    public static TheoryData<Expression<Func<Order, bool>>, string, Expression<Func<Order, bool>>?> Filters()
    {
        int[] ids = [1, 2];
        int[]? noIds = null;
        List<int>? noList = null;
        IEnumerable<int>? noItems = null;
        string[] stages = ["Planned"];
        Customer[] customers = [new() { Id = 1 }];
        Product[] products = [];
        var customer = customers[0];
        var text = "a";
        string? noText = null;
        var kind = Kind.Rush;
        var day = new DateOnly(2026, 1, 1);
        var (from, to) = (new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc), new DateTime(2027, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        DateTime[] days = [from];
        double? noLimit = null;
        double?[] limits = [5, null];
        var form = new { From = (DateTime?)null };

        const string Case = "SharePoint ignores case: leave";
        const string Dates = "work out the dates first, as in o.DueDate >= from && o.DueDate < to";
        const string AndOr = "write it with && and ||, as in text == null || o.Title == text";
        return new()
        {
            // A list that is null.
            { o => noIds!.Contains(o.Id), "the list noIds is null", o => noIds == null || noIds.Contains(o.Id) },
            { o => noList!.Contains(o.CustomerId!.Value), "the list noList is null", o => noList == null || noList.Contains(o.CustomerId!.Value) },
            { o => noItems!.Contains(o.Id), "the list noItems is null", o => noItems == null || noItems.Contains(o.Id) },

            // Items for their ids.
            { o => customers.Contains(o.Customer), "write ids.Contains(o.CustomerId!.Value)", o => ids.Contains(o.CustomerId!.Value) },
            { o => products.Contains(o.Product), "write ids.Contains(o.Product!.Id)", null },
            { o => o.Customer!.Equals(customer), "write o.CustomerId!.Value == id", o => o.CustomerId!.Value == 1 },

            // Upper and lower case.
            { o => o.Title!.Contains("a", StringComparison.OrdinalIgnoreCase), $"{Case} the StringComparison out, and write o.Title!.Contains(\"a\")", o => o.Title!.Contains("a") },
            { o => o.Title!.StartsWith(text, StringComparison.Ordinal), $"{Case} the StringComparison out, and write o.Title!.StartsWith(text)", o => o.Title!.StartsWith(text) },
            { o => o.Stage!.Equals("Planned", StringComparison.OrdinalIgnoreCase), $"{Case} the StringComparison out, and write o.Stage == \"Planned\"", o => o.Stage == "Planned" },
            { o => string.Equals(o.Stage, "Planned", StringComparison.OrdinalIgnoreCase), $"{Case} the StringComparison out, and write o.Stage == \"Planned\"", o => o.Stage == "Planned" },
            { o => stages.Contains(o.Stage, StringComparer.OrdinalIgnoreCase), $"{Case} the comparer out, and write stages.Contains(o.Stage)", o => stages.Contains(o.Stage) },
            { o => o.Title!.ToLower() == "a", $"{Case} ToLower out, and ask of o.Title", o => o.Title == "a" },
            { o => "A" == o.Title!.ToUpperInvariant(), $"{Case} ToUpperInvariant out, and ask of o.Title", o => "A" == o.Title },
            { o => o.Customer!.City!.ToLower().Contains(text), $"{Case} ToLower out, and ask of o.Customer!.City", o => o.Customer!.City!.Contains(text) },
            { o => stages.Contains(o.Stage!.ToLower()), $"{Case} ToLower out, and ask of o.Stage", o => stages.Contains(o.Stage) },

            // Equals.
            { o => o.Stage!.Equals("Planned"), "write o.Stage == \"Planned\"", o => o.Stage == "Planned" },
            { o => !text.Equals(o.Title), "write text == o.Title", o => !(text == o.Title) },
            { o => Equals(o.Stage, text), "write o.Stage == text", o => o.Stage == text },
            { o => o.Id.Equals(5), "write o.Id == 5", o => o.Id == 5 },
            { o => Equals(o.Kind, kind), "write o.Kind == kind", o => o.Kind == kind },
            { o => o.Kind!.Equals(Kind.Rush), "write o.Kind == Kind.Rush", o => o.Kind == Kind.Rush },
            { o => Equals(o.Paid, true), "write o.Paid == true", o => o.Paid == true },
            { o => Equals(o.Customer, customer), "write o.CustomerId!.Value == id", o => o.CustomerId!.Value == 1 },

            // A condition compared with true or false.
            { o => o.DueDate.HasValue == false, "write !o.DueDate.HasValue", o => !o.DueDate.HasValue },
            { o => o.DueDate.HasValue != false, "write o.DueDate.HasValue", o => o.DueDate.HasValue },
            { o => o.Title!.Contains("a") == true, "write o.Title!.Contains(\"a\")", o => o.Title!.Contains("a") },
            { o => !(o.Title!.Contains("a") == false), "write !o.Title!.Contains(\"a\")", o => o.Title!.Contains("a") },
            { o => o.Title!.Contains("a") == false, $"CAML cannot negate Contains or BeginsWith; {InMemory}", null },

            { o => !o.Title!.StartsWith("a"), $"CAML cannot negate Contains or BeginsWith; {InMemory}", null },
            { o => string.Compare(o.Title, "m") > 0, "Compare(o.Title, ", null },

            { o => !o.Paid == true, "write o.Paid == false", o => o.Paid == false },
            { o => !o.Paid != true, "write o.Paid != false", o => o.Paid != false },
            { o => false == !o.Paid, "write o.Paid == true", o => o.Paid == true },

            // A cast that changes the value.
            { o => (int)o.Total! == 5, "a cast to int may change which items match; ask of o.Total itself", o => o.Total == 5 },
            { o => (int?)o.Total > 5.5, "a cast to int may change which items match; ask of o.Total itself", o => o.Total > 5.5 },
            { o => ids.Contains((int)o.Total!), "a cast to int may change which items match; ask of o.Total itself", o => o.Total == 1 || o.Total == 2 },
            { o => ((int)o.Total!).Equals(5), "a cast to int may change which items match; ask of o.Total itself", o => o.Total == 5 },

            // Whether there is any text.
            { o => string.IsNullOrWhiteSpace(o.Title), "write string.IsNullOrEmpty(o.Title)", o => string.IsNullOrEmpty(o.Title) },
            { o => !string.IsNullOrWhiteSpace(o.Customer!.City), "write !string.IsNullOrEmpty(o.Customer!.City)", o => !string.IsNullOrEmpty(o.Customer!.City) },
            { o => string.IsNullOrWhiteSpace(o.Title) == false, "write !string.IsNullOrEmpty(o.Title)", o => !string.IsNullOrEmpty(o.Title) },
            { o => string.IsNullOrEmpty(o.Title) == false, "write !string.IsNullOrEmpty(o.Title)", o => !string.IsNullOrEmpty(o.Title) },
            { o => string.IsNullOrEmpty(o.Title!.ToLower()), $"{Case} ToLower out, and ask of o.Title", o => string.IsNullOrEmpty(o.Title) },
            { o => string.IsNullOrEmpty(o.Title!.Trim()), $"CAML has no equivalent; {InMemory}", null },

            // A value for an empty column.
            { o => o.Paid ?? false, "write o.Paid == true", o => o.Paid == true },
            { o => !(o.Paid ?? true), "write o.Paid != false", o => !(o.Paid != false) },
            { o => o.Paid.GetValueOrDefault(), "write o.Paid == true", o => o.Paid == true },
            { o => o.Paid.GetValueOrDefault(true), "write o.Paid != false", o => o.Paid != false },
            { o => (o.Paid ?? false) == true, "write o.Paid == true", o => o.Paid == true },
            { o => (o.Total ?? 0) < 5, "ask of o.Total itself, and add || o.Total == null if an empty one is to be found too", o => o.Total < 5 || o.Total == null },
            { o => ids.Contains(o.CustomerId ?? 0), "ask of o.CustomerId itself", o => ids.Contains(o.CustomerId!.Value) },

            // A conditional.
            { o => text == null ? true : o.Title == text, AndOr, o => text == null || o.Title == text },
            { o => (o.Paid == true ? o.Title : o.Stage) == text, AndOr, o => (o.Paid == true && o.Title == text) || (o.Paid != true && o.Stage == text) },

            // Parts of a date, and one reckoned from it.
            { o => o.DueDate!.Value.Year == 2026, Dates, o => o.DueDate >= from && o.DueDate < to },
            { o => o.DueDate!.Value.Date == from, Dates, o => o.DueDate >= from && o.DueDate < to },
            { o => o.DueDate!.Value.AddDays(3) > from, Dates, o => o.DueDate > from.AddDays(-3) },
            { o => o.DueDate!.Value.Date.AddDays(3) > from, Dates, null },
            { o => (from - o.DueDate!.Value).TotalDays > 3, Dates, o => o.DueDate < from.AddDays(-3) },
            { o => days.Contains(o.DueDate!.Value.Date), Dates, null },
            { o => DateOnly.FromDateTime(o.DueDate!.Value) == day, Dates, o => o.DueDate >= from && o.DueDate < to },
            { o => DateOnly.FromDateTime(o.DueDate!.Value).Year == 2026, Dates, o => o.DueDate >= from && o.DueDate < to },

            // A limit that was left empty.
            { o => o.Total < noLimit, "is null; leave the condition out, as in noLimit == null || o.Total < noLimit", o => noLimit == null || o.Total < noLimit },
            { o => form.From <= o.DueDate, "is null; leave the condition out, as in form.From == null || form.From <= o.DueDate", o => form.From == null || form.From <= o.DueDate },
            { o => !(o.Total >= noLimit), "is null; leave the condition out, as in noLimit == null || !(o.Total >= noLimit)", o => noLimit == null || !(o.Total >= noLimit) },
            { o => limits.All(limit => o.Total > limit), "one of the values that it is compared with is null; leave it out of the list", null },

            // What nothing in CAML comes to.
            { o => o.Title!.EndsWith("a"), $"CAML has no equivalent; {InMemory}", null },
            { o => !o.Title!.Contains("a"), $"CAML cannot negate Contains or BeginsWith; {InMemory}", null },
            { o => !o.Title!.Contains("a", StringComparison.OrdinalIgnoreCase), $"CAML cannot negate Contains or BeginsWith; {InMemory}", null },
            { o => !o.Title!.ToLower().Contains("a"), $"CAML cannot negate Contains or BeginsWith; {InMemory}", null },
            { o => o.Title!.Contains(o.Stage!), InMemory, null },
            { o => o.Title!.Contains(noText!), "the text to look for is null; leave the condition out, as in text == null || o.Title!.Contains(text)", o => noText == null || o.Title!.Contains(noText) },
            { o => DateOnly.FromDateTime(from) == DateOnly.Parse(o.Title!), $"with a value; {InMemory}", null },
            { o => o.Title == o.Stage, $"with a value; {InMemory}", null },
            { o => o.Title!.ToLower() == o.Stage!.ToLower(), $"with a value; {InMemory}", null },
            { o => o.Title!.Equals(o.Stage), InMemory, null },
            { o => o.Total * 2 > 5, $"with a value; {InMemory}", null },
            { o => o.Title!.Length > 3, $"with a value; {InMemory}", null },
            { o => o.Title!.Trim() == "a", $"with a value; {InMemory}", null },
            { o => Regex.IsMatch(o.Title!, "a+"), $"CAML has no equivalent; {InMemory}", null },
        };
    }

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task A_filter_that_SharePoint_cannot_run_is_refused_with_what_to_write_instead(
        Expression<Func<Order, bool>> filter, string words, Expression<Func<Order, bool>>? instead)
    {
        var (gateway, context) = Sales();
        await using var _ = context;

        await AssertRefusedAsync(gateway, context.Orders.Where(filter), words);

        if (instead is not null)
        {
            await context.Orders.Where(instead).ToQueryPlanAsync();
        }
    }

    [Fact]
    public async Task How_many_items_a_lookup_references_is_refused_with_what_to_write_instead()
    {
        var (gateway, context) = Sales();
        await using var _ = context;

        await AssertRefusedAsync(gateway, context.Shipments.Where(s => s.OrdersIds!.Count > 0), "with s.OrdersIds!.Any()");
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => s.OrdersIds!.Count() == 0), "with s.OrdersIds!.Any()");
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => s.Orders!.Count > 0), "with Orders.Any()");

        await context.Shipments.Where(s => s.OrdersIds!.Any()).ToQueryPlanAsync();
    }

    [Fact]
    public async Task Of_a_list_of_ids_that_is_null_it_is_said_what_an_empty_one_finds()
    {
        const string FindsAll = "the list noIds is null; give an empty list to find every item";
        const string FindsNone = "the list noIds is null; write noIds == null || ... where that is to find every item, or give an empty list to find none";
        var (gateway, context) = Sales();
        await using var _ = context;
        List<int>? noIds = null;

        await AssertRefusedAsync(gateway, context.Shipments.Where(s => s.OrdersIds!.Any(id => noIds!.Contains(id))), FindsNone);
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => noIds!.Any(id => s.OrdersIds!.Contains(id))), FindsNone);
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => !s.OrdersIds!.Any(id => noIds!.Contains(id))), FindsAll);
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => !noIds!.Any(id => s.OrdersIds!.Contains(id))), FindsAll);
    }

    [Fact]
    public async Task A_query_inside_a_filter_is_refused_with_what_to_write_instead()
    {
        const string Instead = "a query cannot run inside another: filter by the relationship, as in o.Customer!.City == \"Aarhus\", or run it first with ToListAsync, " +
            "and write ids.Contains(...) with the ids that it finds";
        var (gateway, context) = Sales();
        await using var _ = context;

        // On an IListQueryable, the compiler says so already.
        IQueryable<int> inAarhus = context.Customers.Where(c => c.City == "Aarhus").Select(c => c.Id);
        List<int> ids = [1];

        await AssertRefusedAsync(gateway, context.Orders.Where(o => inAarhus.Contains(o.CustomerId!.Value)), Instead);
        await AssertRefusedAsync(gateway, context.Orders.Where(o => !inAarhus.Contains(o.CustomerId!.Value)), Instead);
        await AssertRefusedAsync(gateway, context.Orders.Where(o => context.Customers.Any(c => c.Id == o.CustomerId && c.City == "Aarhus")), Instead);
        await AssertRefusedAsync(gateway, context.Orders.Where(o => context.Customers.First(c => c.Id == o.CustomerId).City == "Aarhus"), Instead);

        // A collection of the item itself is no query of its own.
        await AssertRefusedAsync(gateway, context.Shipments.Where(s => s.Orders!.AsQueryable().Any(o => o.Stage == "Planned")), "with Orders.Any()");

        await context.Orders.Where(o => o.Customer!.City == "Aarhus").ToQueryPlanAsync();
        await context.Orders.Where(o => ids.Contains(o.CustomerId!.Value)).ToQueryPlanAsync();
    }

    /// <summary>Only the List tells that a column is a choice, which no Server Join filters on, so the Lists are read first, but no items.</summary>
    [Fact]
    public async Task A_choice_of_a_related_item_in_an_Or_is_refused_with_what_to_write_instead()
    {
        var (gateway, context) = Sales();
        await using var _ = context;
        int[] ids = [1];

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Orders.Where(o => o.Customer!.Status == "Active" || o.Stage == "Planned").ToListAsync());

        Assert.Contains("query Customer with that condition first, select the Id of what it finds, and use ids.Contains(i.CustomerId!.Value)", error.Message);
        Assert.Empty(gateway.CamlRequests);
        await context.Orders.Where(i => ids.Contains(i.CustomerId!.Value) || i.Stage == "Planned").ToQueryPlanAsync();
    }

    [Fact]
    public async Task An_order_that_SharePoint_does_not_have_is_refused_with_how_to_order_in_memory()
    {
        var (gateway, context) = Sales();
        await using var _ = context;
        const string Instead = "Order the items in memory once the query has run, e.g. (await query.ToListAsync()).OrderBy(...)";

        await AssertRefusedAsync(gateway, context.Orders.OrderBy(o => o.Customer!.City), Instead);
        await AssertRefusedAsync(gateway, context.Orders.OrderBy(o => o.Title).ThenByDescending(o => o.CustomerId), Instead);
        await AssertRefusedAsync(gateway, context.Orders.OrderBy(o => o.Title!.Length), Instead);
        await AssertRefusedAsync(gateway, context.Orders.OrderBy(o => o.DueDate!.Value.Year), Instead);
        await AssertRefusedAsync(gateway, context.Orders.OrderBy(o => o.CustomerId!.Value), Instead);
    }

    /// <summary>As in a filter, and in Entity Framework.</summary>
    [Fact]
    public async Task The_Value_of_a_column_that_may_be_empty_is_the_column_itself_in_an_order_too()
    {
        var (_, context) = Sales();
        await using var _ = context;

        Assert.Equal(
            (await context.Orders.OrderBy(o => o.DueDate).ThenBy(o => o.Total).ToQueryPlanAsync()).Steps[0].Caml,
            (await context.Orders.OrderBy(o => o.DueDate!.Value).ThenBy(o => o.Total!.Value).ToQueryPlanAsync()).Steps[0].Caml);
        Assert.Equal(
            (await context.Orders.OrderByDescending(o => o.DueDate).ThenByDescending(o => o.ProductNumber).ToQueryPlanAsync()).Steps[0].Caml,
            (await context.Orders.OrderByDescending(o => (object)o.DueDate!.Value).ThenByDescending(o => (decimal)o.ProductNumber!.Value).ToQueryPlanAsync()).Steps[0].Caml);
    }

    [Fact]
    public async Task An_Include_of_two_navigations_at_once_is_refused_with_the_ThenInclude_to_write()
    {
        var (gateway, context) = Sales();
        await using var _ = context;

        await AssertRefusedAsync(gateway, context.Orders.Include(o => o.Customer!.Country), "Include(o => o.Customer).ThenInclude(c => c!.Country)");
        await AssertRefusedAsync(gateway, context.Shipments.Include(s => s.Orders).ThenInclude(o => o.Customer!.Country),
            "ThenInclude(o => o.Customer).ThenInclude(c => c!.Country)");
        await AssertRefusedAsync(gateway, context.Orders.Include(o => o.Customer!.City), "is not a navigation property of 'Order'");

        await context.Orders.Include(o => o.Customer).ThenInclude(c => c!.Country).ToQueryPlanAsync();
    }

    [Fact]
    public async Task An_Include_of_some_of_the_items_is_refused_with_the_Select_to_write()
    {
        var (gateway, context) = Sales();
        await using var _ = context;
        const string Instead = "Include them all, with Include(s => s.Orders), or filter them in a Select, as in Select(s => new { Orders = s.Orders!.Where(...).ToList() })";

        await AssertRefusedAsync(gateway, context.Shipments.Include(s => s.Orders!.Where(o => o.Stage == "Planned")), Instead);
        await AssertRefusedAsync(gateway, context.Shipments.Include(s => s.Orders!.OrderBy(o => o.Title).Take(3)), Instead);

        await context.Shipments.Select(s => new { Orders = s.Orders!.Where(o => o.Stage == "Planned").ToList() }).ToQueryPlanAsync();
    }

    private static async Task AssertRefusedAsync<T>(FakeSharePointGateway gateway, IListQueryable<T> query, string words)
    {
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Contains(words, error.Message);
        Assert.Empty(gateway.Requests);
    }

    private static (FakeSharePointGateway Gateway, SalesContext Context) Sales()
    {
        const string Site = "https://contoso.sharepoint.com/sites/sales";
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, "Lists/Countries").Column("Title", FieldType.Text);
        gateway.AddList(Site, "Lists/Products").Column("Title", FieldType.Text).Column("Number", FieldType.Number);
        gateway.AddList(Site, "Lists/Customers")
            .Column("City", FieldType.Text).Column("Status", FieldType.Choice).Column("CustomerCountry", FieldType.Lookup);
        gateway.AddList(Site, "Lists/Orders")
            .Column("Title", FieldType.Text).Column("Stage", FieldType.Text).Column("Total", FieldType.Number).Column("Paid", FieldType.Boolean).Column("Kind", FieldType.Choice)
            .Column("DueDate", FieldType.DateTime).Column("ProductNumber", FieldType.Number).Column("OrderCustomer", FieldType.Lookup);
        gateway.AddList(Site, "Lists/Shipments").Column("ShipmentOrders", FieldType.Lookup, allowsMultipleValues: true);
        return (gateway, new SalesContext(new ListContextOptions().BindSiteRole("Sales", new Uri(Site)).UseGateway(gateway)));
    }

    public enum Kind
    {
        Normal,
        Rush,
    }

    public sealed class Country
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? City { get; set; }

        /// <summary>A choice.</summary>
        public string? Status { get; set; }
        public Country? Country { get; set; }
    }

    public sealed class Product
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Number { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public double? Total { get; set; }
        public bool? Paid { get; set; }
        public Kind? Kind { get; set; }
        public DateTime? DueDate { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public int? ProductNumber { get; set; }

        /// <summary>The product with that number.</summary>
        public Product? Product { get; set; }
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public List<int>? OrdersIds { get; set; }
        public List<Order>? Orders { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Country>().ToList("Lists/Countries").InSiteRole("Sales");
            model.Entity<Product>().ToList("Lists/Products").InSiteRole("Sales");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales").HasOne(c => c.Country).ViaLookup("CustomerCountry");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales")
                .HasOne(o => o.Customer).ViaLookup("OrderCustomer")
                .HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.Number);
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("Sales").HasMany(s => s.Orders).ViaLookup("ShipmentOrders");
        }
    }
}
