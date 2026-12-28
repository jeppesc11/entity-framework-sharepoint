using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Chains;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Changes made to the Entities of a page while the query still streams. An item is one instance on every page, so a later page
/// that reaches it again must not write over what the caller changed in the meantime, only fill what no page before it did.
/// </summary>
public sealed class StreamedChangeTests
{
    [Fact]
    public async Task A_related_item_changed_before_its_own_row_comes_on_a_later_page_is_saved_as_changed()
    {
        var (gateway, lists) = Fake();
        lists.Staff.PageSize = 1;
        lists.Staff
            .Row(1,
                ("Title", "Ada"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(2)), ("owshiddenversion", 1),
                ("Manager_Title", new Projected(2, "Bo")), ("Manager_owshiddenversion", new Projected(2, "1")))
            .Row(2, ("Title", "Bo"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.NoLookup()), ("owshiddenversion", 1));
        await using var context = Context(gateway);

        await foreach (var member in context.Staff.Include(s => s.Manager).AsAsyncEnumerable())
        {
            if (member.Manager is { } manager)
            {
                manager.Title = "Bo the manager";
                context.Staff.Update(manager, m => m.Title);
            }
        }

        await context.SaveChangesAsync();

        Assert.Equal("Bo the manager", lists.Staff.Rows.Single(r => r.Id == 2).Values["Title"]);
    }

    [Fact]
    public async Task The_lookup_of_a_related_item_changed_before_a_later_page_reaches_the_item_again_is_saved_as_changed()
    {
        var (gateway, lists) = Fake();
        ExpensesOfOneEmployee(lists, offices: [20, 20]);
        await using var context = Context(gateway);

        await foreach (var expense in context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).AsAsyncEnumerable())
        {
            if (expense.Id == 1)
            {
                (expense.Employee!.OfficeId, expense.Employee.Office) = (21, null);
                context.Staff.Update(expense.Employee, s => s.OfficeId);
            }
        }

        await context.SaveChangesAsync();

        Assert.Equal("""{"StaffOfficeId":21}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task A_lookup_the_caller_empties_stays_empty()
    {
        var (gateway, lists) = Fake();
        ExpensesOfOneEmployee(lists, offices: [20, 20]);
        await using var context = Context(gateway);
        var employees = new List<StaffMember>();

        await foreach (var expense in context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).AsAsyncEnumerable())
        {
            employees.Add(expense.Employee!);
            if (expense.Id == 1)
            {
                Assert.Equal("Aarhus", expense.Employee!.Office!.Title);
                (expense.Employee.OfficeId, expense.Employee.Office) = (null, null);
            }
        }

        Assert.Same(employees[0], employees[1]);
        Assert.Null(employees[0].OfficeId);
        Assert.Null(employees[0].Office);
    }

    [Fact]
    public async Task An_Entity_the_caller_puts_in_a_navigation_is_not_taken_for_an_item_of_the_query()
    {
        var (gateway, lists) = Fake();
        ExpensesOfOneEmployee(lists, offices: [20, 20]);
        await using var context = Context(gateway);
        var office = new Office { Title = "Not yet added" };
        var expenses = new List<Expense>();

        await foreach (var expense in context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).AsAsyncEnumerable())
        {
            expenses.Add(expense);
            if (expense.Id == 1)
            {
                expense.Employee!.Office = office;
            }
        }

        // An office is fetched by its id for what no Server Join projects. The caller's own has none to look up, and stays as it is.
        Assert.Same(office, expenses[1].Employee!.Office);
        Assert.Equal((0, "Not yet added", null), (office.Id, office.Title, office.CountryId));
    }

    [Fact]
    public async Task An_item_first_met_where_the_caller_has_pointed_elsewhere_is_whole_for_the_next_that_references_it()
    {
        var (gateway, lists) = Fake();

        // Between the first two pages, item 5 is moved from office 20 to 22; item 6 is in 22 as well.
        ExpensesOfOneEmployee(lists, offices: [20, 22]);
        lists.Expenses.Row(3,
            ("Title", "E3"), ("ExpenseEmployee", Relations.Lookup(6)), ("Employee_Title", new Projected(6, "Bo")),
            ("Employee_Office_ID", new Projected(22, "22")), ("Employee_Office_Title", new Projected(22, "Odense")));
        await using var context = Context(gateway);
        var expenses = new List<Expense>();

        await foreach (var expense in context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).AsAsyncEnumerable())
        {
            expenses.Add(expense);
            if (expense.Id == 1)
            {
                (expense.Employee!.OfficeId, expense.Employee.Office) = (21, null);
            }
        }

        Assert.Null(expenses[1].Employee!.Office);
        Assert.Equal(("Odense", 31), (expenses[2].Employee!.Office!.Title, expenses[2].Employee!.Office!.CountryId));
    }

    /// <summary>Between the pages, item 5 is moved from office 20 to 22. It is one instance, as the first page read it, and leads where it did then.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Where_an_item_led_when_a_Select_first_met_it_no_later_page_changes(bool isReturned)
    {
        var (gateway, lists) = Fake();
        ExpensesOfOneEmployee(lists, offices: [20, 22]);
        await using var context = Context(gateway);

        var offices = isReturned
            ? (await context.Expenses.Select(e => new { e.Employee, Office = e.Employee!.Office!.Title }).ToListAsync()).Select(r => (r.Employee!.OfficeId, r.Office))
            : (await context.Expenses.Select(e => new { e.Employee!.OfficeId, Office = e.Employee.Office!.Title }).ToListAsync()).Select(r => (r.OfficeId, r.Office));

        Assert.Equal([(20, "Aarhus"), (20, "Aarhus")], offices);
    }

    [Fact]
    public async Task A_navigation_no_earlier_page_went_on_by_is_filled_when_a_later_one_does()
    {
        var (gateway, lists) = Fake();
        lists.Staff.PageSize = 1;

        // Bo is first met as Ada's manager, whose own manager the query does not follow, and then on his own row, whose manager it does.
        lists.Staff
            .Row(1, ("Title", "Ada"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(2)), ("Manager_Title", new Projected(2, "Bo")))
            .Row(2, ("Title", "Bo"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(3)), ("Manager_Title", new Projected(3, "Cy")))
            .Row(3, ("Title", "Cy"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.NoLookup()), ("Manager_Title", null));
        await using var context = Context(gateway);

        var staff = await context.Staff.Include(s => s.Manager).ToListAsync();

        Assert.Same(staff[1], staff[0].Manager);
        Assert.Same(staff[2], staff[1].Manager);
        Assert.Null(staff[2].Manager);
    }

    [Fact]
    public async Task An_item_of_another_Site_that_two_pages_reference_stays_as_the_caller_changed_it()
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements.PageSize = 1;
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-1"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-1"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("Revenue", null));
        await using var context = Engagements.Context(gateway);
        var titles = new List<string?>();

        await foreach (var engagement in context.Engagements.Include(e => e.Client).AsAsyncEnumerable())
        {
            titles.Add(engagement.Client!.Title);
            engagement.Client.Title = "Contoso, renamed";
        }

        Assert.Equal(["Contoso", "Contoso, renamed"], titles);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task The_collection_of_an_item_met_on_an_earlier_page_is_filled_unless_the_caller_has_changed_what_it_holds(bool changes)
    {
        var gateway = new FakeSharePointGateway();
        var topics = gateway.AddList(CustomerSiteUrl, "Lists/Topics")
            .Column("Title", FieldType.Text).Column("Parent", FieldType.Lookup).Column("Tags", FieldType.Lookup, allowsMultipleValues: true);
        topics.PageSize = 1;
        topics
            .Row(1, ("Title", "Child"), ("Parent", Relations.Lookup(2)), ("Parent_Title", new Projected(2, "Root")), ("Tags", Catalog.Lookups()))
            .Row(2, ("Title", "Root"), ("Parent", Relations.NoLookup()), ("Tags", Catalog.Lookups(8, 7)));
        gateway.AddList(CustomerSiteUrl, "Lists/Tags").Column("Title", FieldType.Text).Row(7, ("Title", "Seven")).Row(8, ("Title", "Eight"));
        await using var context = new TopicsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));
        Topic? root = null;

        await foreach (var topic in context.Topics.Include(t => t.Parent).Include(t => t.Tags).AsAsyncEnumerable())
        {
            if (topic.Parent is { } parent && changes)
            {
                parent.TagIds = [7];
            }

            root = topic.Parent ?? root;
        }

        Assert.Equal(changes ? [] : ["Eight", "Seven"], root!.Tags.Select(t => t.Title));
        Assert.Equal(changes ? [7] : [8, 7], root.TagIds);
    }

    /// <summary>Expenses of staff member 5, a page each, with the office the item is in when the page is read.</summary>
    private static void ExpensesOfOneEmployee(ChainLists lists, int[] offices)
    {
        lists.Expenses.PageSize = 1;
        for (var id = 1; id <= offices.Length; id++)
        {
            var office = offices[id - 1];
            lists.Expenses.Row(id,
                ("Title", $"E{id}"), ("ExpenseEmployee", Relations.Lookup(5)), ("Employee_Title", new Projected(5, "Ada")),
                ("Employee_owshiddenversion", new Projected(5, "1")), ("Employee_Office_ID", new Projected(office, $"{office}")),
                ("Employee_Office_Title", new Projected(office, office == 22 ? "Odense" : "Aarhus")));
        }

        lists.Staff.Row(5, ("Title", "Ada"), ("StaffOffice", Relations.Lookup(20)), ("owshiddenversion", 1));
        lists.Offices
            .Row(20, ("Title", "Aarhus"), ("OfficeCountry", Relations.Lookup(30)))
            .Row(22, ("Title", "Odense"), ("OfficeCountry", Relations.Lookup(31)));
    }

    public sealed class Tag
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Topic
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Topic? Parent { get; set; }
        public IReadOnlyList<int> TagIds { get; set; } = [];
        public List<Tag> Tags { get; set; } = [];
    }

    private sealed class TopicsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Topic> Topics { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Tag>().ToList("Lists/Tags").InSiteRole("CustomerSite");
            model.Entity<Topic>().ToList("Lists/Topics").InSiteRole("CustomerSite")
                .HasOne(t => t.Parent).ViaLookup("Parent")
                .HasMany(t => t.Tags).ViaLookup("Tags");
        }
    }
}
