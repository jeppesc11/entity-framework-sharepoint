using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Items in folders: every view names the folders it reads, since SharePoint reads only a List's root for one that
/// does not. The fake returns the same rows whatever a view asks for, so these tests look at what it asks; the tenant tests
/// check what comes back.
/// </summary>
public sealed class FolderTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Note
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? ParentId { get; set; }
        public Note? Parent { get; set; }
        public string? Code { get; set; }
        public string? Body { get; set; }
        public string? RelatedCode { get; set; }
        public Note? Related { get; set; }
    }

    public class NotesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Note>()
                .ToList("Lists/Notes")
                .InSiteRole("CustomerSite")
                .HasOne(n => n.Parent).ViaLookup("Parent")
                .HasOne(n => n.Related).ViaKey(n => n.RelatedCode, n => n.Code);
    }

    private sealed class UnknownScopeContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Note>().Scope((ListScope)7);
    }

    public sealed class NotesWithFoldersContext(ListContextOptions options) : NotesContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            base.OnModelCreating(model);
            model.Entity<Note>().Scope(ListScope.ItemsAndFolders);
        }
    }

    private static ListContextOptions Options()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Notes")
            .Column("Title", FieldType.Text)
            .Column("Parent", FieldType.Lookup)
            .Column("Code", FieldType.Text)
            .Column("Body", FieldType.Note)
            .Column("RelatedCode", FieldType.Text);
        return new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);
    }

    private static string ScopeOf(QueryPlanStep step) => (string)System.Xml.Linq.XElement.Parse(step.Caml).Attribute("Scope")!;

    [Fact]
    public async Task A_query_reads_the_items_at_every_level_without_the_folders()
    {
        await using var context = new NotesContext(Options());

        var plan = await context.Notes.Where(n => n.Title == "a").OrderBy(n => n.Title).Take(3).ToQueryPlanAsync();

        Assert.Equal("Recursive", ScopeOf(Assert.Single(plan.Steps)));
    }

    [Fact]
    public async Task An_Entity_whose_scope_is_items_and_folders_reads_the_folders_too()
    {
        await using var context = new NotesWithFoldersContext(Options());

        var plan = await context.Notes.ToQueryPlanAsync();

        Assert.Equal("RecursiveAll", ScopeOf(Assert.Single(plan.Steps)));
    }

    [Fact]
    public void A_scope_that_is_none_is_refused()
    {
        var error = Assert.Throws<ArgumentOutOfRangeException>(() => new UnknownScopeContext(Options()));

        Assert.Equal("scope", error.ParamName);
    }

    [Fact]
    public async Task What_a_lookup_points_at_is_fetched_even_if_it_is_a_folder_but_a_key_is_only_looked_for_among_items()
    {
        await using var context = new NotesContext(Options());

        var plan = await context.Notes.Include(n => n.Parent).Include(n => n.Related).ToQueryPlanAsync();

        Assert.Equal(
            [(QueryPlanStepKind.Query, "Recursive"), (QueryPlanStepKind.FollowUpFetch, "RecursiveAll"), (QueryPlanStepKind.InMemoryJoin, "Recursive")],
            plan.Steps.Select(s => (s.Kind, ScopeOf(s))));
    }

    [Fact]
    public async Task A_Reverse_Walk_over_a_lookup_finds_folders_too_and_one_over_a_key_only_items()
    {
        await using var context = new NotesContext(Options());

        var byLookup = await context.Notes.Where(n => n.Parent!.Body == "a").ToQueryPlanAsync();
        var byKey = await context.Notes.Where(n => n.Related!.Title == "a").ToQueryPlanAsync();

        Assert.Equal(["RecursiveAll", "Recursive"], byLookup.Steps.Select(ScopeOf));
        Assert.Equal(["Recursive", "Recursive"], byKey.Steps.Select(ScopeOf));
    }
}
