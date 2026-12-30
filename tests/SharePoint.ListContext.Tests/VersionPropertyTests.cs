using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class VersionedTask
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? Version { get; set; }
}

public sealed class VersionedTasksContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<VersionedTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<VersionedTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite").HasVersion(t => t.Version);
}

public sealed class NumberedTask
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int Version { get; set; }
}

public sealed class NumberedTasksContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<NumberedTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<NumberedTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite").HasVersion(t => t.Version);
}

public sealed class IgnoredVersionContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<VersionedTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<VersionedTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite").HasVersion(t => t.Version).Ignore(t => t.Version);
}

public sealed class TextVersionedTask
{
    public int Id { get; set; }
    public string? Version { get; set; }
}

public sealed class TextVersionContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<TextVersionedTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<TextVersionedTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite").HasVersion(t => t.Version);
}

/// <summary>
/// A mapped version property: <c>HasVersion</c> carries an item's Item Version on the Entity, so an item read
/// with one List Context can be saved with another.
/// </summary>
public sealed class VersionPropertyTests
{
    [Fact]
    public async Task A_mapped_version_property_is_filled_on_read_and_maps_to_no_column_of_its_own()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4)).Row(2, ("Title", "B"), ("owshiddenversion", 1));
        await using var context = Context(gateway);

        var tasks = await context.Tasks.ToListAsync();

        Assert.Equal([4, 1], tasks.Select(t => t.Version));
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_version_property_ignored_afterwards_is_left_alone()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4));
        await using var context = new IgnoredVersionContext(new ListContextOptions().BindSiteRole("CustomerSite", list.Site).UseGateway(gateway));

        var task = Assert.Single(await context.Tasks.ToListAsync());

        Assert.Null(task.Version);
        Assert.True(context.TryGetVersion(task, out var version));
        Assert.Equal(4, version);
    }

    [Fact]
    public async Task Another_List_Context_knows_the_version_an_instance_carries_in_its_version_property()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var task = new VersionedTask { Id = 1, Title = "Read elsewhere", Version = 6 };

        Assert.True(context.TryGetVersion(task, out var version));
        Assert.Equal(6, version);
        Assert.False(context.TryGetVersion(new VersionedTask { Id = 1 }, out _));
    }

    /// <summary>Nothing tells that an object from a form was an item of the List that was there before, as the guide to saving warns.</summary>
    [Fact]
    public async Task An_object_that_the_List_Context_has_not_read_is_saved_to_the_item_of_the_List_that_is_there_now()
    {
        var (gateway, before) = Fake();
        gateway.DeleteList(before);
        var now = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text).Row(1, ("Title", "Another"), ("owshiddenversion", 7));
        await using var context = Context(gateway);

        context.Tasks.Update(new VersionedTask { Id = 1, Version = 7, Title = "From a form" });
        await context.SaveChangesAsync();

        Assert.Equal("From a form", Assert.Single(now.Rows).Values["Title"]);
    }

    [Fact]
    public async Task Recording_a_version_sets_the_mapped_version_property()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var task = new VersionedTask { Id = 1, Version = 6 };

        context.ItemVersions.Record(context.Model.GetEntity(typeof(VersionedTask)), task, new Uri("https://contoso.sharepoint.com"), Guid.Empty, itemId: 1, new ItemVersion(7), unread: []);

        Assert.Equal(7, task.Version);
        Assert.True(context.TryGetVersion(task, out var version));
        Assert.Equal(7, version);
    }

    /// <summary>
    /// What comes back from a form that lost its hidden field, set on an object that was just read. With the version of a moment ago, the save would overwrite
    /// what somebody else saved while the form was open.
    /// </summary>
    [Theory]
    [InlineData(null)]
    [InlineData(0)]
    [InlineData(-1)]
    public async Task An_item_that_was_read_and_has_lost_its_version_since_is_refused_before_anything_is_sent(int? version)
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4));
        await using var context = Context(gateway);
        var task = await context.Tasks.SingleAsync();
        task.Version = version;

        foreach (var change in new Action[]
                 {
                     () => context.Tasks.Update(task),
                     () => context.Tasks.Update(task, t => t.Title),
                     () => context.Tasks.Remove(task, permanently: true),
                 })
        {
            change();
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains("VersionedTask item 1 in List Lists/Tasks", error.Message);
            Assert.Contains($"its Item Version is unknown, as 'VersionedTask.Version' is {(version is null ? "null" : $"{version}")}", error.Message); // A number as the caller writes it.
            Assert.DoesNotContain("HasVersion", error.Message);
            context.DiscardPendingChange(task);
        }

        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_version_property_that_cannot_be_null_holds_0_while_the_version_is_unknown()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4));
        await using var context = new NumberedTasksContext(Options(gateway));
        var task = await context.Tasks.SingleAsync();
        Assert.Equal(4, task.Version);

        context.Tasks.Update(task, t => t.Title, overwrite: true);
        await context.SaveChangesAsync();
        Assert.Equal(0, task.Version);

        context.Tasks.Update(task, t => t.Title);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains("its Item Version is unknown, as 'NumberedTask.Version' is 0", error.Message);
    }

    /// <summary>The property is the application's word for the version, also on an object that this List Context has read at another.</summary>
    [Fact]
    public async Task An_item_that_was_read_is_saved_by_the_version_in_its_property()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "Theirs"), ("owshiddenversion", 4));
        await using var context = Context(gateway);
        var task = await context.Tasks.SingleAsync();

        (task.Title, task.Version) = ("Mine", 3);
        context.Tasks.Update(task);
        var refused = Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes);
        Assert.True(refused.IsVersionConflict);
        Assert.Equal("Theirs", list.Rows.Single().Values["Title"]);

        list.ChangeElsewhere(1, ("Title", "Theirs again"));
        task.Version = 5;
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(("Mine", 6), (list.Rows.Single().Values["Title"], task.Version));
    }

    [Fact]
    public async Task A_projection_may_read_the_version_property()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4));
        await using var context = Context(gateway);

        var result = Assert.Single(await context.Tasks.Select(t => new { t.Title, t.Version }).ToListAsync());

        Assert.Equal(("A", (int?)4), (result.Title, result.Version));
    }

    /// <summary>
    /// A selector that makes an Entity fills in what it names. With the version among it, a whole Update would empty the item's other
    /// columns, and nothing would tell.
    /// </summary>
    [Theory]
    [InlineData("itself")]
    [InlineData("in an anonymous type")]
    [InlineData("if a condition holds")]
    public async Task A_whole_Update_of_an_Entity_that_a_Select_made_fails_before_anything_is_sent_but_naming_columns_works(string made)
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 4));
        await using var context = Context(gateway);
        var tasks = context.Tasks;
        var task = made switch
        {
            "itself" => (await tasks.Select(t => new VersionedTask { Id = t.Id, Version = t.Version }).ToListAsync())[0],
            "in an anonymous type" => (await tasks.Select(t => new { Task = new VersionedTask { Id = t.Id, Version = t.Version }, t.Title }).ToListAsync())[0].Task,
            _ => (await tasks.Select(t => t.Title == "A" ? new VersionedTask { Id = t.Id, Version = t.Version } : t).ToListAsync())[0],
        };

        tasks.Update(task);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("knows it only partly, from a Select", error.Message);
        Assert.Empty(gateway.WriteBatches);

        context.DiscardPendingChange(task);
        task.Title = "B";
        tasks.Update(task, t => t.Title);
        await context.SaveChangesAsync();
        Assert.Equal("""{"Title":"B"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task Filtering_on_the_version_property_fails_naming_it()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAnyAsync<Exception>(() => context.Tasks.Where(t => t.Version == 2).ToListAsync());

        Assert.Contains("Version", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public void Mapping_the_version_to_a_property_that_is_not_an_int_fails_when_the_model_is_built()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new TextVersionContext(Options(new FakeSharePointGateway())));

        Assert.Contains("TextVersionedTask.Version", error.Message);
        Assert.Contains("int", error.Message);
        Assert.Contains("Lists/Tasks", error.Message);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        return (gateway, gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text));
    }

    private static VersionedTasksContext Context(FakeSharePointGateway gateway) => new(Options(gateway));

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway);
}
