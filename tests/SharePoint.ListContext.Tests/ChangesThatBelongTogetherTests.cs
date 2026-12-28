using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What the guide to saving says of changes that belong together, on orders whose lines point at them: SharePoint has no transactions, so the application saves
/// in an order in which a half-saved one shows, and does no harm.
/// </summary>
public sealed class ChangesThatBelongTogetherTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly SharePointError Refused = new(400, null, "SharePoint does not take it.");

    private readonly FakeSharePointGateway _gateway = new();
    private readonly FakeSharePointGateway.FakeList _orders;
    private readonly FakeSharePointGateway.FakeList _lines;

    public ChangesThatBelongTogetherTests()
    {
        _orders = _gateway.AddList(Site, "Lists/Orders").Column("Title", FieldType.Text).Column("IsComplete", FieldType.Boolean);
        _lines = _gateway.AddList(Site, "Lists/OrderLines").Column("Title", FieldType.Text).Column("Order", FieldType.Lookup).Column("Key", FieldType.Text);
        _lines.RefusesAdd = values =>
            (string?)values["Title"] == "Refused" || (values["Key"] is { } key && _lines.Rows.Any(row => (string?)row.Values["Key"] == (string?)key)) ? Refused : null;
    }

    [Fact]
    public async Task An_order_that_is_set_to_complete_in_one_save_with_its_lines_says_so_although_a_line_is_refused()
    {
        await using var context = Context();
        var order = await SavedOrderAsync(context);
        context.Lines.AddRange([new() { Title = "Desks", OrderId = order.Id }, new() { Title = "Refused", OrderId = order.Id }]);
        order.IsComplete = true;
        context.Orders.Update(order, o => o.IsComplete);

        var failure = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded], failure.Changes.Select(c => c.Outcome));
        Assert.Equal(true, Assert.Single(_orders.Rows).Values["IsComplete"]);
        Assert.Equal(["Desks"], Lines);
    }

    [Fact]
    public async Task An_order_that_is_set_to_complete_in_a_save_of_its_own_says_so_only_once_it_has_all_its_lines()
    {
        await using var context = Context();
        var order = await SavedOrderAsync(context);
        Line refused = new() { Title = "Refused", OrderId = order.Id };
        context.Lines.AddRange([new() { Title = "Desks", OrderId = order.Id }, refused]);

        var failure = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Same(refused, Assert.Single(failure.Changes, c => c.Outcome == ChangeOutcome.Failed).Entity);
        Assert.Equal(false, Assert.Single(_orders.Rows).Values["IsComplete"]);

        refused.Title = "Lamps";
        await context.SaveChangesAsync();
        order.IsComplete = true;
        context.Orders.Update(order, o => o.IsComplete);
        await context.SaveChangesAsync();

        Assert.Equal(true, Assert.Single(_orders.Rows).Values["IsComplete"]);
        Assert.Equal(["Desks", "Lamps"], Lines);
    }

    [Fact]
    public async Task What_was_saved_can_be_removed_once_what_was_refused_is_dropped()
    {
        await using var context = Context();
        var order = await SavedOrderAsync(context);
        context.Lines.AddRange([new() { Title = "Desks", OrderId = order.Id }, new() { Title = "Refused", OrderId = order.Id }]);
        var failure = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        foreach (var change in failure.Changes)
        {
            if (change.Outcome == ChangeOutcome.Succeeded)
            {
                context.Lines.Remove((Line)change.Entity);
            }
            else
            {
                context.DiscardPendingChange(change.Entity);
            }
        }

        context.Orders.Remove(order);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Empty(_orders.Rows);
        Assert.Empty(Lines);
    }

    [Fact]
    public async Task An_item_whose_answer_never_arrived_is_found_by_its_key_and_a_second_one_with_that_key_is_refused()
    {
        var key = Guid.NewGuid().ToString();
        await using (var context = Context())
        {
            _gateway.AnswerWith = _ => throw new HttpRequestException("The connection broke.");
            context.Lines.Add(new Line { Title = "Desks", Key = key });
            var lost = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
            Assert.Equal(ChangeOutcome.Unknown, Assert.Single(lost.Changes).Outcome);
            _gateway.AnswerWith = null;
        }

        await using var again = Context();
        Assert.Equal("Desks", (await again.Lines.SingleAsync(l => l.Key == key)).Title);

        again.Lines.Add(new Line { Title = "Desks", Key = key });
        var second = await Assert.ThrowsAsync<SaveChangesException>(() => again.SaveChangesAsync());
        Assert.Equal(ChangeOutcome.Failed, Assert.Single(second.Changes).Outcome);
        Assert.Equal(["Desks"], Lines);
    }

    private IEnumerable<object?> Lines => _lines.Rows.Select(row => row.Values["Title"]);

    private static async Task<Order> SavedOrderAsync(OrdersContext context)
    {
        var order = new Order { Title = "For the canteen", IsComplete = false };
        context.Orders.Add(order);
        await context.SaveChangesAsync();
        return order;
    }

    private OrdersContext Context() => new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(_gateway));

    private sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public bool? IsComplete { get; set; }
    }

    private sealed class Line
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? OrderId { get; set; }
        public Order? Order { get; set; }
        public string? Key { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Line> Lines { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite");
            model.Entity<Line>().ToList("Lists/OrderLines").InSiteRole("CustomerSite").HasOne(l => l.Order).ViaLookup("Order", l => l.OrderId);
        }
    }
}
