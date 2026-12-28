using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// An application logs the exceptions that nobody caught. So a message tells where a fault is, down to the item's id, but not what the item holds, nor what SharePoint said of it,
/// which may quote it. All that a log gets of an exception is searched here, with its inner exceptions.
/// </summary>
public sealed class MessagesWithoutValuesTests
{
    private const string Secret = "ann@contoso.com";
    private const string Site = "https://contoso.sharepoint.com/sites/sales";

    private readonly FakeSharePointGateway _gateway = new();
    private readonly FakeSharePointGateway.FakeList _orders;
    private readonly FakeSharePointGateway.FakeList _customers;

    public MessagesWithoutValuesTests()
    {
        _orders = _gateway.AddList(Site, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Pieces", FieldType.Number)
            .Column("Due", FieldType.DateTime)
            .Column("CustomerEmail", FieldType.Text);
        _orders.Columns.Add(new ColumnSchema("Stage", FieldType.Choice) { Choices = ["Planned", "Closed"] });
        _orders.Columns.Add(new ColumnSchema("Tags", FieldType.MultiChoice) { Choices = ["New", "Old"], AllowsMultipleValues = true });
        _orders.Columns.Add(new ColumnSchema("Size", FieldType.Choice) { Choices = ["Small", "Large"] });
        _customers = _gateway.AddList(Site, "Lists/Customers").Column("Title", FieldType.Text).Column("Email", FieldType.Text);
    }

    public enum Size
    {
        Small,
        Large,
    }

    [Theory]
    [InlineData("Pieces", Secret, "'Order.Pieces' of type Int32?")]
    [InlineData("Pieces", 7654.5, "'Order.Pieces' of type Int32?. It has a fraction, which would be lost.")]
    [InlineData("Pieces", 7654e30, "'Order.Pieces' of type Int32?. It is too large or too small for that type.")]
    [InlineData("Size", Secret, "matches no member of enum Size of property 'Order.Size'")]
    public async Task A_value_that_does_not_fit_its_property_is_found_by_its_item_and_column(string column, object value, string why)
    {
        _orders.Row(5, (column, value));
        await using var context = Context();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.ToListAsync());

        Assert.StartsWith($"Column '{column}' of item 5 in List Lists/Orders on Site {Site} holds a ", error.Message);
        Assert.Contains(why, error.Message);
        AssertTellsNoneOf(error, Secret, "7654", "7.654");
    }

    [Fact]
    public async Task A_key_that_two_items_share_is_found_by_the_two_items()
    {
        _orders.Row(5, ("CustomerEmail", Secret));
        _customers.Row(1, ("Email", Secret));
        _customers.Row(2, ("Email", Secret.ToUpperInvariant()));
        await using var context = Context();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Include(o => o.Customer).ToListAsync());

        Assert.Contains("'Order.Customer'", error.Message);
        Assert.Contains("items 1 and 2 both hold it in column 'Email'", error.Message);
        AssertTellsNoneOf(error, Secret);
    }

    /// <summary>.NET's own error has the key in it.</summary>
    [Fact]
    public async Task A_key_of_a_dictionary_that_two_items_share_or_that_one_lacks_is_found_by_the_items()
    {
        _orders.Row(5, ("CustomerEmail", Secret));
        _orders.Row(7, ("CustomerEmail", Secret));
        await using var context = Context();

        var shared = await Assert.ThrowsAsync<ArgumentException>(() => context.Orders.ToDictionaryAsync(o => o.CustomerEmail!));
        _orders.Row(8, ("CustomerEmail", null));
        var missing = await Assert.ThrowsAsync<ArgumentNullException>(() => context.Orders.ToDictionaryAsync(o => o.Id == 7 ? "" : o.CustomerEmail!));

        Assert.StartsWith($"Items 5 and 7 of Entity 'Order' (List Lists/Orders on Site {Site}) have the same key.", shared.Message);
        Assert.StartsWith($"Item 8 of Entity 'Order' (List Lists/Orders on Site {Site}) has no key", missing.Message);
        AssertTellsNoneOf(shared, Secret);
        AssertTellsNoneOf(missing, Secret);
    }

    /// <summary>An Update can write the item without the column, whose choice may have been taken off it since the item got it. An Add cannot leave out what is wanted of a new item.</summary>
    [Theory]
    [InlineData("Stage", "Choice column 'Stage': Planned, Closed", ChangeKind.Add)]
    [InlineData("Stage", "Choice column 'Stage': Planned, Closed", ChangeKind.Update)]
    [InlineData("Tags", "MultiChoice column 'Tags': New, Old", ChangeKind.Add)]
    [InlineData("Tags", "MultiChoice column 'Tags': New, Old", ChangeKind.Update)]
    public async Task A_choice_that_the_column_does_not_have_is_found_by_its_column_and_an_Update_can_leave_it_out(string property, string column, ChangeKind kind)
    {
        _orders.Row(5, ("Title", "Chairs"), ("Stage", "Planned"), ("owshiddenversion", 1));
        await using var context = Context();
        var order = kind == ChangeKind.Add ? new Order() : await context.Orders.SingleAsync();
        order.Stage = property == "Stage" ? Secret : null;
        order.Tags = property == "Tags" ? ["New", Secret] : [];
        if (kind == ChangeKind.Add)
        {
            context.Orders.Add(order);
        }
        else
        {
            context.Orders.Update(order);
        }

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.StartsWith($"Cannot {(kind == ChangeKind.Add ? "add a new Order" : "update Order item 5")} ", error.Message);
        Assert.Contains($"'Order.{property}' holds a value that is not among the choices of {column}.", error.Message);
        Assert.Equal(kind == ChangeKind.Update, error.Message.Contains("or name the columns that the Update writes, without this one", StringComparison.Ordinal));
        AssertTellsNoneOf(error, Secret);

        if (kind == ChangeKind.Update)
        {
            context.DiscardPendingChange(order);
            order.Title = "Tables";
            context.Orders.Update(order, o => o.Title);
            Assert.Equal(1, await context.SaveChangesAsync());
        }
    }

    [Fact]
    public async Task A_number_that_is_no_member_of_an_enum_is_found_by_its_property()
    {
        await using var context = Context();
        context.Orders.Add(new Order { Size = (Size)7654 });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("'Order.Size', written to column 'Size', it is a number that names no member of Size, so it is no choice.", error.Message);
        AssertTellsNoneOf(error, "7654");
    }

    [Theory]
    [InlineData(Secret, "bob@contoso.com", "points at Customer item 3, but 'Order.CustomerEmail', which the change writes, names another key than its 'Customer.Email'")]
    [InlineData(Secret, null, "points at Customer item 3, whose 'Customer.Email' is null, but 'Order.CustomerEmail', which the change writes, names a key")]
    [InlineData(null, "bob@contoso.com", "points at Customer item 3, but 'Order.CustomerEmail', which the change writes, names no key (null)")]
    public async Task A_key_that_disagrees_with_its_navigation_is_found_by_the_item_that_the_navigation_points_at(string? key, string? referenced, string where)
    {
        await using var context = Context();
        context.Orders.Update(new Order { Id = 5, CustomerEmail = key, Customer = new Customer { Id = 3, Email = referenced } }, o => o.CustomerEmail, overwrite: true);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.StartsWith("Cannot update Order item 5 ", error.Message);
        Assert.Contains($"navigation 'Order.Customer' {where}. ", error.Message);
        AssertTellsNoneOf(error, Secret, "bob@contoso.com");
    }

    [Fact]
    public async Task What_a_filter_compares_with_is_found_by_its_column()
    {
        await using var context = Context();
        var (due, size) = (new DateTime(1987, 6, 5, 0, 0, 0, DateTimeKind.Unspecified), 7654);

        var date = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(o => o.Due == due).ToListAsync());
        var choice = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(o => (int?)o.Size == size).ToListAsync());

        Assert.Contains("column 'Due' is compared with a date whose Kind is DateTimeKind.Unspecified", date.Message);
        Assert.Contains("column 'Size' is compared with a value that is not a member of enum Size", choice.Message);
        AssertTellsNoneOf(date, "1987");
        AssertTellsNoneOf(choice, "7654");
    }

    /// <summary>
    /// A record prints all that it holds. .NET has it do so in the text of an expression: a filter in one of its methods holds <c>this</c>, and one that a program puts together may
    /// hold any object. What the developer has written in the filter is code, and stays.
    /// </summary>
    [Fact]
    public async Task An_object_of_the_applications_in_a_filter_is_shown_by_its_type_and_what_is_written_there_as_it_is()
    {
        await using var context = Context();
        var search = new Search(Secret);

        string[] messages =
        [
            await RefusalOfAsync(search.ByMethod(context.Orders)),
            await RefusalOfAsync(search.ByItself(context.Orders)),
            await RefusalOfAsync(search.InOrder(context.Orders)),
            await RefusalOfAsync(search.WithIncluded(context.Orders)),
            await RefusalOfAsync(search.Followed(context.Orders)),
        ];

        Assert.Contains($"value({typeof(Search)}).Matches(o.Title)", messages[0]);
        Assert.Contains("(o.Stage == \"Planned\")", messages[0]);
        Assert.Contains("Convert(Large, ", messages[0]);
        Assert.Contains($"(o.Due == value({typeof(DateTime)}))", messages[1]);
        Assert.Contains($"(o.CustomerEmail == value({typeof(Search)}).Email)", messages[1]);
        Assert.Contains($"'Order.Customer' of 'value({typeof(Search)}).Chosen(o)'", messages[4]);
        Assert.All(messages, message => Assert.DoesNotContain(Secret, message, StringComparison.OrdinalIgnoreCase));
        Assert.All(messages, message => Assert.DoesNotContain("1987", message, StringComparison.OrdinalIgnoreCase));

        static async Task<string> RefusalOfAsync<T>(IListQueryable<T> query) =>
            (await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync())).ToString();
    }

    [Fact]
    public async Task So_it_is_in_a_projection_that_has_no_value_for_an_item()
    {
        _orders.Row(5, ("Title", "Chairs"));
        await using var context = Context();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => new Search(Secret).Projected(context.Orders).ToListAsync());

        Assert.Contains($"value({typeof(Search)}).Next(", error.Message);
        Assert.Contains($"(int)value({typeof(Search)}).Length()", error.Message);
        AssertTellsNoneOf(error, Secret);
    }

    /// <summary>What a page searches for, which prints as it holds.</summary>
    private sealed record Search(string Email)
    {
        public IListQueryable<Order> ByMethod(IListQueryable<Order> orders) => orders.Where(o => Matches(o.Title) && o.Stage == "Planned" && o.Size == MessagesWithoutValuesTests.Size.Large);

        public IListQueryable<Order> ByItself(IListQueryable<Order> orders)
        {
            var order = Expression.Parameter(typeof(Order), "o");
            var due = Expression.Equal(Expression.Property(order, nameof(Order.Due)), Expression.Constant(new DateTime(1987, 6, 5, 0, 0, 0, DateTimeKind.Utc), typeof(DateTime?)));
            var email = Expression.Equal(Expression.Property(order, nameof(Order.CustomerEmail)), Expression.Property(Expression.Constant(this), nameof(Email)));
            var title = Expression.Call(Expression.Constant(this), nameof(Matches), [], Expression.Property(order, nameof(Order.Title)));
            return orders.Where(Expression.Lambda<Func<Order, bool>>(Expression.AndAlso(Expression.AndAlso(due, email), title), order));
        }

        public IListQueryable<Order> InOrder(IListQueryable<Order> orders) => orders.OrderBy(o => Matches(o.Title));

        public IListQueryable<Order> WithIncluded(IListQueryable<Order> orders) => orders.Include(o => CustomerOf(o));

        public IListQueryable<string?> Followed(IListQueryable<Order> orders) => orders.Select(o => Chosen(o)!.Customer!.Title);

        public IListQueryable<int> Projected(IListQueryable<Order> orders) => orders.Select(o => Next(o.Customer!.Id, (int)Length()));

        private bool Matches(string? title) => title == Email;

        private Order? Chosen(Order order) => order.CustomerEmail == Email ? order : null;

        private Customer? CustomerOf(Order order) => order.CustomerEmail == Email ? order.Customer : null;

        private int Next(int id, int by) => id + by;

        private long Length() => Email.Length;
    }

    /// <summary>SharePoint's words quote what was sent, as in "Invalid URL: …".</summary>
    [Fact]
    public async Task What_SharePoint_says_of_a_change_is_in_its_Error_alone_and_the_message_has_its_item_status_and_code()
    {
        const string words = $"Invalid URL: {Secret}.";
        _orders.Row(5, ("Title", "Chairs"), ("owshiddenversion", 1));
        _orders.RefusesChange = _ => new SharePointError(400, "-1, Some.Code", words) { RequestId = "1" };
        _orders.RefusesAdd = values => (string?)values["Title"] == "Bad" ? new SharePointError(403, null, words) : null;
        await using var context = Context();
        context.Orders.Add(new Order { Title = "Good" });
        context.Orders.Add(new Order { Title = "Bad" });
        context.Orders.Update(await context.Orders.SingleAsync());

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([null, words, words], error.Changes.Select(change => change.Error?.Message));
        Assert.Equal(
            [
                $"Add of Order item 6 to List Lists/Orders on Site {Site}: Succeeded",
                $"Add of Order to List Lists/Orders on Site {Site}: Failed (403)",
                $"Update of Order item 5 to List Lists/Orders on Site {Site}: Failed (400 -1, Some.Code, request id 1)",
            ],
            error.Changes.Select(change => change.ToString()));
        Assert.EndsWith(string.Concat(error.Changes.Select(change => $"{Environment.NewLine}- {change}")), error.Message);
        Assert.Contains("What SharePoint said is in the Error.Message of each that failed, and not here, since it may quote values.", error.Message);
        AssertTellsNoneOf(error, Secret, "Invalid URL");
    }

    private static void AssertTellsNoneOf(Exception error, params string[] values) =>
        Assert.All(values, value => Assert.DoesNotContain(value, error.ToString(), StringComparison.OrdinalIgnoreCase));

    private OrdersContext Context() => new(new ListContextOptions().BindSiteRole("Sales", new Uri(Site)).UseGateway(_gateway));

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Pieces { get; set; }
        public DateTime? Due { get; set; }
        public string? Stage { get; set; }
        public IReadOnlyList<string> Tags { get; set; } = [];
        public Size? Size { get; set; }
        public string? CustomerEmail { get; set; }
        public Customer? Customer { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Email { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Customer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales").HasOne(o => o.Customer).ViaKey(o => o.CustomerEmail, c => c.Email);
        }
    }
}
