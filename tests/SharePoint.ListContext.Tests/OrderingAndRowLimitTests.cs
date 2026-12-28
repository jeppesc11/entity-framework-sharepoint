namespace SharePoint.Lists.Tests;

public sealed class OrderingAndRowLimitTests
{
    /// <summary>SharePoint leaves the items as they are, whichever way they are asked for, and says nothing (verified on a tenant).</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Ordering_by_a_column_with_multiple_lines_of_text_throws_before_any_item_is_read(bool descending)
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var query = descending ? context.Categories.OrderByDescending(c => c.Notes) : context.Categories.OrderBy(c => c.Rank).ThenBy(c => c.Notes);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Contains("'ProductCategory.Notes'", error.Message);
        Assert.Contains("multiple lines", error.Message);
        Assert.Contains("in memory", error.Message);
        Assert.Empty(gateway.CamlRequests);

        await context.Categories.OrderBy(c => c.Title).ToListAsync();
        Assert.Single(gateway.CamlRequests);
    }

    /// <summary>Otherwise AnyAsync passes a query that fails with ToListAsync, and the Query Plan says that an index would help.</summary>
    [Fact]
    public async Task Ordering_by_a_column_with_multiple_lines_of_text_is_refused_wherever_it_is_asked()
    {
        var (gateway, _, categories) = Catalog.Fake();
        categories.Row(1, ("Title", "Chairs"), ("Notes", "a"), ("Rank", 2d));
        await using var context = Catalog.Context(gateway);
        var query = context.Categories.Where(c => c.Rank > 1).OrderBy(c => c.Rank).ThenBy(c => c.Notes);

        await AssertRefusedAsync(() => query.ToListAsync());
        await AssertRefusedAsync(() => query.AnyAsync());
        await AssertRefusedAsync(() => query.ToQueryPlanAsync());

        Assert.Empty(gateway.CamlRequests);

        static async Task AssertRefusedAsync(Func<Task> askAsync) =>
            Assert.Contains("does not sort by column 'Notes', which holds multiple lines of text", (await Assert.ThrowsAsync<NotSupportedException>(askAsync)).Message);
    }

    private const string ViewFields =
        """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Budget" /><FieldRef Name="Cost" /><FieldRef Name="Deadline" /><FieldRef Name="Approved" /></ViewFields>""";

    [Fact]
    public async Task OrderBy_becomes_CAML_ordering_on_the_mapped_column()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.OrderBy(r => r.Title).ToQueryPlanAsync();

        Assert.Equal(
            $"""<View Scope="Recursive"><Query><OrderBy><FieldRef Name="Title" /></OrderBy></Query>{ViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task Ordering_keys_keep_their_sequence_and_direction()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests
            .OrderByDescending(r => r.Deadline)
            .ThenBy(r => r.Title)
            .ThenByDescending(r => r.Id)
            .ToQueryPlanAsync();

        Assert.Equal(
            $"""<View Scope="Recursive"><Query><OrderBy><FieldRef Name="Deadline" Ascending="FALSE" /><FieldRef Name="Title" /><FieldRef Name="ID" Ascending="FALSE" /></OrderBy></Query>{ViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task The_ordering_is_sent_to_SharePoint()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.OrderBy(r => r.Budget).ThenByDescending(r => r.Approved).ToListAsync();

        Assert.Contains(
            """<OrderBy><FieldRef Name="Budget" /><FieldRef Name="Approved" Ascending="FALSE" /></OrderBy>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_later_OrderBy_replaces_the_earlier_ordering()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.OrderBy(r => r.Title).OrderByDescending(r => r.Budget).ToQueryPlanAsync();

        Assert.Contains(
            """<OrderBy><FieldRef Name="Budget" Ascending="FALSE" /></OrderBy>""",
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task Ordering_by_something_other_than_a_mapped_property_throws_naming_the_operator_and_Entity()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.ProjectRequests.OrderBy(r => r.Title!.Length).ToListAsync());

        Assert.Contains("OrderBy", error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Ordering_by_a_cast_that_changes_values_throws_as_filtering_on_it_does()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await Assert.ThrowsAsync<NotSupportedException>(() => context.ProjectRequests.Where(r => (int)r.Cost! == 1).ToListAsync());
        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.ProjectRequests.OrderBy(r => (int)r.Cost!).ThenBy(r => r.Title).ToListAsync());

        Assert.Contains("OrderBy", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Ordering_by_a_cast_that_keeps_every_value_orders_by_the_column()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.OrderBy(r => (double)r.Budget).ThenBy(r => (object)r.Deadline).ToQueryPlanAsync();

        Assert.Contains("""<OrderBy><FieldRef Name="Budget" /><FieldRef Name="Deadline" /></OrderBy>""", Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task Take_becomes_a_row_limit_that_is_sent_to_SharePoint()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.OrderBy(r => r.Title).Take(10);

        var plan = await query.ToQueryPlanAsync();
        await query.ToListAsync();

        var expected =
            $"""<View Scope="Recursive"><Query><OrderBy><FieldRef Name="Title" /></OrderBy></Query>{ViewFields}<RowLimit Paged="TRUE">10</RowLimit></View>""";
        Assert.Equal(expected, Assert.Single(plan.Steps).Caml);
        Assert.Equal(expected, Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task The_smallest_of_several_Takes_wins()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var limit = 3;

        var plan = await context.ProjectRequests.Take(limit).Take(5).ToQueryPlanAsync();

        Assert.Contains("<RowLimit Paged=\"TRUE\">3</RowLimit>", Assert.Single(plan.Steps).Caml);
    }

    // Stopping paging at n rows is covered in PagingTests.

    [Fact]
    public async Task Take_zero_plans_no_step()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Empty((await context.ProjectRequests.Take(0).ToQueryPlanAsync()).Steps);
    }

    [Fact]
    public async Task Ordering_after_Take_throws_because_SharePoint_applies_the_row_limit_last()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.ProjectRequests.Take(5).OrderBy(r => r.Title).ToListAsync());

        Assert.Contains("OrderBy", error.Message);
        Assert.Contains("Take", error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Ordering_uses_the_internal_name_of_a_renamed_column()
    {
        await using var context = new ChecklistContext(ChecklistOptions());

        var plan = await context.Items.OrderByDescending(i => i.Done).ToQueryPlanAsync();

        Assert.Contains(
            """<OrderBy><FieldRef Name="Checklist_Done" Ascending="FALSE" /></OrderBy>""",
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task Ordering_by_an_ignored_property_throws_naming_the_operator_and_Entity()
    {
        await using var context = new ChecklistContext(ChecklistOptions());

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Items.OrderBy(i => i.Scratch).ToQueryPlanAsync());

        Assert.Contains("OrderBy", error.Message);
        Assert.Contains(nameof(ChecklistItem), error.Message);
    }

    internal static void AddRows(FakeSharePointGateway.FakeList list, int count)
    {
        for (var id = 1; id <= count; id++)
        {
            list.Row(id, ("Title", $"P{id}"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        }
    }

    private static ListContextOptions ChecklistOptions() =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway());

    public sealed class ChecklistItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public bool Done { get; set; }
        public string? Scratch { get; set; }
    }

    private sealed class ChecklistContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<ChecklistItem> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<ChecklistItem>()
                .ToList("Lists/Checklist")
                .InSiteRole("CustomerSite")
                .HasColumnName(i => i.Done, "Checklist_Done")
                .Ignore(i => i.Scratch);
    }
}
