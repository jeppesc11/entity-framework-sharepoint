using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Logical Relationships keyed on a Person column, whose key is the user id: SharePoint compares it as one only when asked with
/// <c>LookupId="TRUE"</c>, as a filter on the property asks.
/// </summary>
public sealed class PersonKeyTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    [Fact]
    public async Task An_In_Memory_Join_onto_a_Person_column_compares_it_by_user_id()
    {
        var (gateway, tickets, staff) = Fake();
        tickets.Row(5, ("Title", "Broken door"), ("Assignee", new FieldUserValue(12)));
        staff.Row(1, ("Title", "Ann"), ("Account", new FieldUserValue(12)));
        await using var context = Context(gateway);

        var ticket = Assert.Single(await context.Tickets.Include(t => t.Staffer).ToListAsync());

        Assert.Equal("Ann", ticket.Staffer?.Title);
        Assert.Contains(
            """<In><FieldRef Name="Account" LookupId="TRUE" /><Values><Value Type="Integer">12</Value></Values></In>""",
            gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task A_Reverse_Walk_over_a_Person_column_passes_the_user_ids_on_and_leaves_out_nobody()
    {
        var (gateway, tickets, staff) = Fake();
        staff.Row(1, ("Title", "Ann"), ("Account", new FieldUserValue(12)))
            .Row(2, ("Title", "Ann"), ("Account", new FieldUserValue(-1)));
        tickets.Row(5, ("Title", "Broken door"), ("Assignee", new FieldUserValue(12)));
        await using var context = Context(gateway);

        var found = await context.Tickets.Where(t => t.Staffer!.Title == "Ann").ToListAsync();

        Assert.Equal(12, Assert.Single(found).AssigneeId);
        Assert.Contains(
            """<In><FieldRef Name="Assignee" LookupId="TRUE" /><Values><Value Type="Integer">12</Value></Values></In>""",
            gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task The_Query_Plan_shows_the_comparison_by_user_id()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);

        var join = await context.Tickets.Include(t => t.Staffer).ToQueryPlanAsync();
        var walk = await context.Tickets.Where(t => t.Staffer!.Title == "Ann").ToQueryPlanAsync();

        Assert.Contains("""<FieldRef Name="Account" LookupId="TRUE" /><Values><!--""", join.Steps[1].Caml);
        Assert.Contains("""<FieldRef Name="Assignee" LookupId="TRUE" /><Values><!--""", walk.Steps[1].Caml);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task An_int_key_on_a_Number_column_is_still_compared_as_a_number()
    {
        var (gateway, tickets, staff) = Fake(FieldType.Number);
        tickets.Row(5, ("Title", "Broken door"), ("Assignee", 12d));
        staff.Row(1, ("Title", "Ann"), ("Account", 12d));
        await using var context = Context(gateway);

        var ticket = Assert.Single(await context.Tickets.Include(t => t.Staffer).ToListAsync());

        Assert.Equal("Ann", ticket.Staffer?.Title);
        Assert.Contains("""<In><FieldRef Name="Account" /><Values><Value Type="Number">12</Value></Values></In>""", gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task A_Reverse_Walk_into_a_content_type_asks_for_each_with_Eq_since_SharePoint_finds_nothing_for_In()
    {
        const string contract = "0x0100AA";
        const string invoice = "0x0100BB";
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Kinds").Column("Title", FieldType.Text).Column("TypeId", FieldType.Text)
            .Row(1, ("Title", "Paper"), ("TypeId", contract))
            .Row(2, ("Title", "Paper"), ("TypeId", invoice));
        gateway.AddList(SiteUrl, "Lists/Documents").Column("Title", FieldType.Text).WithContentTypes((contract, "Contract"), (invoice, "Invoice"))
            .Row(3, ("Title", "Lease"), ("ContentTypeId", contract));
        await using var context = new DocumentsContext(Options(gateway));

        var papers = context.Documents.Where(d => d.Kind!.Title == "Paper");

        Assert.Contains("""<Eq><FieldRef Name="ContentTypeId" /><!--at most 500 ContentTypeId values per chunk--></Eq>""", (await papers.ToQueryPlanAsync()).Steps[1].Caml);
        Assert.Single(await papers.ToListAsync());
        Assert.Contains(
            $"""<Or><Eq><FieldRef Name="ContentTypeId" /><Value Type="Text">{contract}</Value></Eq><Eq><FieldRef Name="ContentTypeId" /><Value Type="Text">{invoice}</Value></Eq></Or>""",
            gateway.CamlRequests.Last().ViewXml);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Tickets, FakeSharePointGateway.FakeList Staff) Fake(
        FieldType keys = FieldType.User)
    {
        var gateway = new FakeSharePointGateway();
        return (
            gateway,
            gateway.AddList(SiteUrl, "Lists/Tickets").Column("Title", FieldType.Text).Column("Assignee", keys),
            gateway.AddList(SiteUrl, "Lists/Staff").Column("Title", FieldType.Text).Column("Account", keys));
    }

    private static TicketsContext Context(FakeSharePointGateway gateway) => new(Options(gateway));

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);

    public sealed class Ticket
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? AssigneeId { get; set; }
        public Staffer? Staffer { get; set; }
    }

    public sealed class Staffer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? AccountId { get; set; }
    }

    private sealed class TicketsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;
        public ListSet<Staffer> Staff { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Staffer>().ToList("Lists/Staff").InSiteRole("CustomerSite").HasColumnName(s => s.AccountId, "Account");
            model.Entity<Ticket>().ToList("Lists/Tickets").InSiteRole("CustomerSite").HasColumnName(t => t.AssigneeId, "Assignee")
                .HasOne(t => t.Staffer).ViaKey(t => t.AssigneeId, s => s.AccountId);
        }
    }

    public sealed class Document
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? ContentTypeId { get; set; }
        public Kind? Kind { get; set; }
    }

    public sealed class Kind
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? TypeId { get; set; }
    }

    private sealed class DocumentsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Document> Documents { get; set; } = null!;
        public ListSet<Kind> Kinds { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Kind>().ToList("Lists/Kinds").InSiteRole("CustomerSite");
            model.Entity<Document>().ToList("Lists/Documents").InSiteRole("CustomerSite")
                .HasOne(d => d.Kind).ViaKey(d => d.ContentTypeId, k => k.TypeId);
        }
    }
}
