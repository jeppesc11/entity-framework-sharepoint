namespace SharePoint.Lists.Tests;

public sealed class ModelBuildingTests
{
    [Fact]
    public void An_Entity_without_a_List_fails_naming_the_Entity()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new NoListContext(Options()));

        Assert.Contains("'Note'", error.Message);
        Assert.Contains("ToList", error.Message);
    }

    [Fact]
    public void An_Entity_without_a_Site_Role_fails_naming_the_Entity_and_List()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new NoSiteRoleContext(Options()));

        Assert.Contains("'Note'", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("InSiteRole", error.Message);
    }

    [Fact]
    public void An_Entity_without_an_int_Id_fails_naming_the_Entity()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new NoKeyContext(Options()));

        Assert.Contains("'Keyless'", error.Message);
        Assert.Contains("int Id", error.Message);
    }

    [Fact]
    public void An_Entity_that_cannot_be_created_without_arguments_fails_naming_the_Entity_and_List()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new PositionalContext(Options()));

        Assert.Contains("'Positional' (List Lists/Positional) needs a public parameterless constructor", error.Message);
    }

    [Fact]
    public void A_navigation_that_cannot_be_set_fails_naming_it()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new GetOnlyNavigationContext(Options()));

        Assert.Contains("Navigation 'Memo.About' (List Lists/Memos, Site Role CustomerSite) needs a setter", error.Message);
    }

    [Fact]
    public void A_selector_of_anything_but_a_property_of_the_Entity_fails_quoting_it()
    {
        var error = Assert.Throws<ArgumentException>(() => new NestedSelectorContext(Options()));

        Assert.Contains("'m => m.Note.Title' must select a property of Entity 'Memo', e.g. e => e.Title", error.Message);
    }

    [Fact]
    public void A_Logical_Relationship_keyed_on_a_content_type_fails_since_many_items_have_the_same()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new ContentTypeKeyContext(Options()));

        Assert.Contains("'Memo.Note' (List Lists/Memos, Site Role CustomerSite) is keyed on 'Note.Title', a content type, which is no key", error.Message);
    }

    [Fact]
    public void A_Logical_Relationship_keyed_on_an_Optional_Column_fails_since_a_Site_may_lack_it()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new OptionalKeyContext(Options()));

        Assert.Contains("is keyed on 'Note.Title', Optional Column 'Title', but the referenced key must exist on every Site.", error.Message);
    }

    [Fact]
    public void A_column_can_be_marked_on_an_Entity_with_a_Logical_Relationship()
    {
        using var context = new OptionalReferencingKeyContext(Options());

        Assert.Equal(["NoteTitle"], context.Model.GetEntity(typeof(Memo)).OptionalColumns);
    }

    [Fact]
    public void A_ListSet_whose_Entity_is_not_configured_fails_naming_the_Entity()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new UnconfiguredContext(Options()));

        Assert.Contains("'Note'", error.Message);
    }

    [Fact]
    public void Creating_a_List_Context_without_a_bound_Site_fails_naming_the_Site_Role()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new ProjectsContext(new ListContextOptions().UseGateway(new FakeSharePointGateway())));

        Assert.Contains("'CustomerSite'", error.Message);
    }

    /// <summary>So what the constructor is given must not decide the model: the second context has that of the first, without an error.</summary>
    [Fact]
    public async Task The_model_is_built_once_for_each_class_and_a_derived_class_has_its_own()
    {
        static async Task<string> ReadsAsync(NamedListContext context) => Assert.Single((await context.Notes.ToQueryPlanAsync()).Steps).List;

        Assert.Equal("Lists/Notes", await ReadsAsync(new NamedListContext(Options(), "Lists/Notes")));
        Assert.Equal("Lists/Notes", await ReadsAsync(new NamedListContext(Options(), "Lists/Noter")));
        Assert.Equal("Lists/Notater", await ReadsAsync(new DerivedNamedListContext(Options())));
        Assert.Equal("Lists/Notes", await ReadsAsync(new NamedListContext(Options(), "Lists/Noter")));
    }

    [Fact]
    public async Task A_ListSet_exposed_through_Set_queries_like_a_ListSet_property()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(3, ("Title", "A"), ("Budget", 1d), ("Cost", 2d), ("Deadline", DateTime.UtcNow), ("Approved", true));
        await using var context = Projects.Context(gateway);

        var request = Assert.Single(await context.Set<ProjectRequest>().ToListAsync());

        Assert.Equal(3, request.Id);
        Assert.Same(context.ProjectRequests, context.Set<ProjectRequest>());
    }

    private static ListContextOptions Options() =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway());

    public sealed class Note
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Keyless
    {
        public string? Title { get; set; }
    }

    public sealed class Positional(string title)
    {
        public int Id { get; set; }
        public string Title { get; set; } = title;
    }

    public sealed class Memo
    {
        public int Id { get; set; }
        public string? NoteTitle { get; set; }
        public Note? Note { get; set; }
        public Note? About { get; }
    }

    private sealed class PositionalContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Positional>().ToList("Lists/Positional").InSiteRole("CustomerSite");
    }

    private sealed class GetOnlyNavigationContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").Ignore(m => m.Note)
                .HasOne(m => m.About).ViaLookup("About");
        }
    }

    private sealed class NestedSelectorContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasColumnName(m => m.Note!.Title, "NoteTitle");
    }

    private sealed class ContentTypeKeyContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite").HasColumnName(n => n.Title, "ContentTypeId");
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasOne(m => m.Note).ViaKey(m => m.NoteTitle, n => n.Title);
        }
    }

    private sealed class OptionalKeyContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite").HasOptionalColumn(n => n.Title);
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasOne(m => m.Note).ViaKey(m => m.NoteTitle, n => n.Title);
        }
    }

    private sealed class OptionalReferencingKeyContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasOptionalColumn(m => m.NoteTitle)
                .HasOne(m => m.Note).ViaKey(m => m.NoteTitle, n => n.Title);
        }
    }

    private class NamedListContext(ListContextOptions options, string list) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Note>().ToList(list).InSiteRole("CustomerSite");
    }

    private sealed class DerivedNamedListContext(ListContextOptions options) : NamedListContext(options, "Lists/Noter")
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            base.OnModelCreating(model);
            model.Entity<Note>().ToList("Lists/Notater");
        }
    }

    private sealed class NoListContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Note>().InSiteRole("CustomerSite");
    }

    private sealed class NoSiteRoleContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Note>().ToList("Lists/Notes");
    }

    private sealed class NoKeyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Keyless> Keyless { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Keyless>().ToList("Lists/Keyless").InSiteRole("CustomerSite");
    }

    private sealed class UnconfiguredContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
        }
    }
}
