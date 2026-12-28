using System.Linq.Expressions;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters on a property that cannot be <c>null</c>, where the column is empty all the same, as one is that was added to the List after the item. What a
/// filter finds is told by the ids, since to read the column of such an item throws.
/// </summary>
public sealed class EmptyColumnTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly DateTime Early = new(2027, 3, 1, 12, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime Late = Early.AddDays(7);

    public enum Stage
    {
        Planned,
        Closed,
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public bool Done { get; set; }
        public double Amount { get; set; }
        public DateTime Due { get; set; }
        public DateOnly Day { get; set; }
        public Stage Stage { get; set; }

        /// <summary>A person.</summary>
        public int OwnerId { get; set; }

        /// <summary>A lookup.</summary>
        public int AgentId { get; set; }
        public Customer? Agent { get; set; }
        public bool? Paid { get; set; }
        public int? CustomerId { get; set; }
        public Customer? Customer { get; set; }
        public string? PayerNumber { get; set; }
        public Customer? Payer { get; set; }
        public List<Customer>? Partners { get; set; }
    }

    /// <summary>What an order leads to by a lookup, by a number, and by a lookup with several values.</summary>
    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Number { get; set; }
        public bool Active { get; set; }
    }

    public static TheoryData<string, Expression<Func<Order, bool>>, int[]> ConditionsThatSayNot()
    {
        var (no, early) = (false, DateOnly.FromDateTime(Early));
        bool[] noes = [false], yes = [true], both = [true, false];
        double[] fives = [0, 5];
        DateTime[] instants = [Early];
        DateOnly[] days = [early];
        Stage[] planned = [Stage.Planned];
        int[] ones = [1];
        return new()
        {
            { "Done", o => !o.Done, [1, 3] },
            { "Done", o => o.Done == false, [1, 3] },
            { "Done", o => no == o.Done, [1, 3] },
            { "Done", o => !(o.Done != false), [1, 3] },
            { "Done", o => o.Done != true, [1, 3] },
            { "Done", o => !(o.Done == true), [1, 3] },
            { "Done", o => o.Done != false, [2, 3] },
            { "Done", o => noes.Contains(o.Done), [1, 3] },
            { "Done", o => both.Contains(o.Done), [1, 2, 3] },
            { "Amount", o => o.Amount != 5, [2, 3] },
            { "Amount", o => !(o.Amount == 5), [2, 3] },
            { "Amount", o => !(o.Amount < 10), [2, 3] },
            { "Amount", o => !(o.Amount > 5), [1, 3] },
            { "Amount", o => !(10 <= o.Amount), [1, 3] },
            { "Due", o => o.Due != Early, [2, 3] },
            { "Due", o => !(o.Due < Late), [2, 3] },
            { "Due", o => !(o.Due > Early), [1, 3] },
            { "Day", o => o.Day != early, [2, 3] },
            { "Day", o => !(o.Day <= early), [2, 3] },
            { "Day", o => !(o.Day > early), [1, 3] },
            { "Stage", o => o.Stage != Stage.Planned, [2, 3] },
            { "Stage", o => !(o.Stage == Stage.Closed), [1, 3] },
            { "OwnerId", o => o.OwnerId != 1, [2, 3] },
            { "OwnerId", o => !(o.OwnerId == 2), [1, 3] },
            { "AgentId", o => o.AgentId != 1, [2, 3] },
            { "AgentId", o => !(o.AgentId > 1), [1, 3] },
            { "Done", o => !yes.Contains(o.Done), [1, 3] },
            { "Amount", o => !fives.Contains(o.Amount), [2, 3] },
            { "Due", o => !instants.Contains(o.Due), [2, 3] },
            { "Day", o => !days.Contains(o.Day), [2, 3] },
            { "Stage", o => !planned.Contains(o.Stage), [2, 3] },
            { "OwnerId", o => !ones.Contains(o.OwnerId), [2, 3] },
            { "AgentId", o => !ones.Contains(o.AgentId), [2, 3] },
        };
    }

    /// <summary>As of a property that is <c>null</c> there: in C#, <c>null</c> equals no value, and is neither less nor more than one.</summary>
    public static TheoryData<string, Expression<Func<Order, bool>>, int[]> OtherConditions()
    {
        var early = DateOnly.FromDateTime(Early);
        bool[] yes = [true];
        double[] amounts = [0, 5];
        return new()
        {
            { "Done", o => o.Done, [2] },
            { "Done", o => o.Done == true, [2] },
            { "Done", o => !(o.Done != true), [2] },
            { "Done", o => yes.Contains(o.Done), [2] },
            { "Amount", o => o.Amount == 5, [1] },
            { "Amount", o => !(o.Amount != 5), [1] },
            { "Amount", o => o.Amount < 10, [1] },
            { "Amount", o => o.Amount <= 10, [1, 2] },
            { "Amount", o => o.Amount > 5, [2] },
            { "Amount", o => amounts.Contains(o.Amount), [1] },
            { "Due", o => o.Due == Early, [1] },
            { "Due", o => o.Due < Late, [1] },
            { "Due", o => o.Due >= Early, [1, 2] },
            { "Day", o => o.Day == early, [1] },
            { "Day", o => o.Day <= early, [1] },
            { "Day", o => o.Day > early, [2] },
            { "Stage", o => o.Stage == Stage.Planned, [1] },
            { "Stage", o => !(o.Stage != Stage.Planned), [1] },
            { "OwnerId", o => o.OwnerId == 1, [1] },
            { "AgentId", o => o.AgentId == 1, [1] },
            { "AgentId", o => o.AgentId > 1, [2] },
        };
    }

    [Theory]
    [MemberData(nameof(ConditionsThatSayNot))]
    public async Task A_condition_that_says_not_finds_the_item_where_the_column_is_empty_too_and_to_read_it_throws(
        string property, Expression<Func<Order, bool>> condition, int[] found)
    {
        await using var context = Context(empty: property);
        var orders = context.Orders.Where(condition);

        Assert.Equal(found, await orders.Select(o => o.Id).ToListAsync());

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => orders.ToListAsync());
        Assert.Contains($"'Order.{property}'", error.Message);
        Assert.Contains("Make the property nullable.", error.Message);
    }

    [Theory]
    [MemberData(nameof(OtherConditions))]
    public async Task Any_other_condition_leaves_it_out(string property, Expression<Func<Order, bool>> condition, int[] found)
    {
        await using var context = Context(empty: property);

        Assert.Equal(found, (await context.Orders.Where(condition).ToListAsync()).Select(o => o.Id));
    }

    /// <summary>What to write for <c>!o.Done</c> of a <c>bool?</c>: the first also finds the orders of which nobody has said anything, and the others do not.</summary>
    [Fact]
    public async Task A_property_that_can_be_null_tells_an_empty_column_from_a_no()
    {
        await using var context = Context(empty: "Paid");

        Assert.Equal([false, null], (await context.Orders.Where(o => o.Paid != true).ToListAsync()).Select(o => o.Paid));
        Assert.Equal([false], (await context.Orders.Where(o => o.Paid == false).ToListAsync()).Select(o => o.Paid));
        Assert.Equal([false], (await context.Orders.Where(o => !o.Paid!.Value).ToListAsync()).Select(o => o.Paid));
    }

    public static TheoryData<Expression<Func<Order, bool>>, int[]> ConditionsOnARelatedItem()
    {
        bool[] noes = [false], yes = [true];
        int[] ids = [1, 2], none = [];
        int?[] customers = [1, 9], customersOrNone = [1, 9, null];
        string?[] numbers = ["C-1"], numbersOrNone = ["C-1", null];
        return new()
        {
            { o => !o.Customer!.Active, [2, 3] },
            { o => o.Customer!.Active == false, [2, 3] },
            { o => noes.Contains(o.Customer!.Active), [2, 3] },
            { o => o.Customer != null && !o.Customer.Active, [2, 3] },
            { o => o.Customer == null || !o.Customer.Active, [2, 3, 4, 5] },
            { o => !o.Customer!.Active || o.CustomerId == 9, [2, 3, 5] },
            { o => o.Customer!.Active != true, [2, 3, 4, 5] },
            { o => o.Customer!.Active, [1] },
            { o => !o.Payer!.Active, [2, 3] },
            { o => o.Payer!.Active, [1] },
            { o => o.Partners!.Any(p => !p.Active), [2, 3] },
            { o => o.Partners!.Any(p => p.Active), [1] },
            { o => !yes.Contains(o.Customer!.Active), [2, 3, 4, 5] },
            { o => !numbers.Contains(o.Customer!.Number), [2, 3, 4, 5] },
            { o => !numbersOrNone.Contains(o.Customer!.Number), [2, 3] },
            { o => !customers.Contains(o.CustomerId), [2, 3, 4] },
            { o => !customersOrNone.Contains(o.CustomerId), [2, 3] },
            { o => !numbers.Contains(o.PayerNumber), [2, 3, 4, 5] },
            { o => !numbersOrNone.Contains(o.PayerNumber), [2, 3, 5] },
            { o => !ids.Contains(o.Id), [3, 4, 5] },
            { o => !none.Contains(o.Id), [1, 2, 3, 4, 5] },
        };
    }

    /// <summary>
    /// Order 1 has a customer that is active, 2 one that is not, and 3 one where that column is empty. Order 4 has none, and that of order 5 is gone. As in Entity
    /// Framework, <c>!=</c> finds these two as well, and so does <c>!</c> before a list, but <c>!</c> before a yes or no does not.
    /// </summary>
    [Theory]
    [MemberData(nameof(ConditionsOnARelatedItem))]
    public async Task So_it_is_of_a_related_item_if_there_is_one(Expression<Func<Order, bool>> condition, int[] found)
    {
        await using var context = Context(
            orders:
            [
                .. Enumerable.Range(1, 3).Select(id => Item(id, ("Customer", id), ("PayerNumber", $"C-{id}"), ("Partners", (int[])[id]))),
                Item(4),
                Item(5, ("Customer", 9), ("PayerNumber", "C-9")),
            ],
            customers: [Item(1, ("Number", "C-1"), ("Active", true)), Item(2, ("Number", "C-2"), ("Active", false)), Item(3, ("Number", "C-3"))]);

        Assert.Equal(found, (await context.Orders.Where(condition).Select(o => o.Id).ToListAsync()).Order());
    }

    [Fact]
    public async Task Whether_there_is_an_item_is_told_without_reading_it()
    {
        await using var context = Context(orders: [Item(1, Closed), Item(2, Closed.Where(value => value.Column != "Done"))]);

        Assert.True(await context.Orders.AnyAsync(o => !o.Done));
        Assert.False(await context.Orders.AnyAsync(o => !o.Done && o.Id == 1));
    }

    private static readonly (string Column, object Value)[] Planned =
        [("Done", false), ("Amount", 5d), ("Due", Early), ("Day", Early), ("Stage", "Planned"), ("OwnerId", 1), ("AgentId", 1), ("Paid", false)];

    private static readonly (string Column, object Value)[] Closed =
        [("Done", true), ("Amount", 10d), ("Due", Late), ("Day", Late), ("Stage", "Closed"), ("OwnerId", 2), ("AgentId", 2), ("Paid", true)];

    /// <summary>A planned order and a closed one, and a planned one where this column is empty.</summary>
    private static OrdersContext Context(string empty) =>
        Context(orders: [Item(1, Planned), Item(2, Closed), Item(3, Planned.Where(value => value.Column != empty))]);

    private static OrdersContext Context(SimulatedItem[] orders, params SimulatedItem[] customers)
    {
        var sharePoint = new SimulatedSharePoint();
        var context = new OrdersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, entity => entity.ClrType == typeof(Order) ? orders : customers);
        return context;
    }

    private static SimulatedItem Item(int id, params IEnumerable<(string Column, object Value)> values) =>
        new(id, Version: 1, values.ToDictionary(value => value.Column, object? (value) => value.Value));

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(o => o.Agent).ViaLookup("AgentId")
                .HasOne(o => o.Customer).ViaLookup("Customer")
                .HasOne(o => o.Payer).ViaKey(o => o.PayerNumber, c => c.Number)
                .HasMany(o => o.Partners).ViaLookup("Partners");
        }
    }
}
