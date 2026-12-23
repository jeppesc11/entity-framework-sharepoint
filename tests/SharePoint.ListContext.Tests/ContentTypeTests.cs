using System.Text.Json.Nodes;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An item's content type, by its id, on a fake that treats one as a tenant was seen to.</summary>
public sealed class ContentTypeTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string SiteIncident = "0x0100A1B2C3D4E5F60718293A4B5C6D7E8F90";
    private const string Incident = SiteIncident + "0000026D7C423A7439FFCC2EDED7729E12";
    private const string Item = "0x01000BA83F2F53375E4093EF91345230A0DD";

    public sealed class Case
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? ContentTypeId { get; set; }
    }

    public sealed class CasesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Case> Cases { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Case>().ToList("Lists/Cases").InSiteRole("CustomerSite");
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, CasesContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Cases")
            .Column("Title", FieldType.Text)
            .WithContentTypes((Item, "Item"), (Incident, "Incident"));
        return (gateway, list, new CasesContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    private static JsonObject BodyOf(FakeSharePointGateway gateway) =>
        JsonNode.Parse(gateway.WriteBatches.Last().Requests.Single().Body!)!.AsObject();

    [Theory]
    [InlineData(Incident)]
    [InlineData(SiteIncident)]
    public async Task An_Add_gives_the_item_the_content_type_by_its_id_on_the_List_or_on_the_Site(string id)
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        await context.ValidateModelAsync();

        context.Cases.Add(new Case { Title = "a", ContentTypeId = id });
        await context.SaveChangesAsync();

        Assert.Equal(Incident, list.Rows.Single().Values["ContentTypeId"]);
        Assert.Equal(Incident, (await context.Cases.SingleAsync()).ContentTypeId);
    }

    [Fact]
    public async Task An_Add_without_one_leaves_it_to_the_List()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;

        context.Cases.Add(new Case { Title = "a" });
        await context.SaveChangesAsync();

        Assert.False(BodyOf(gateway).ContainsKey("ContentTypeId"));
        Assert.Equal(Item, list.Rows.Single().Values["ContentTypeId"]);
    }

    [Fact]
    public async Task An_Update_changes_it_named_or_whole()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        list.Row(1, ("Title", "a"), ("ContentTypeId", Item), ("owshiddenversion", 1));
        var read = await context.Cases.SingleAsync();

        read.ContentTypeId = Incident;
        context.Cases.Update(read, c => c.ContentTypeId!);
        await context.SaveChangesAsync();
        Assert.Equal(["ContentTypeId"], BodyOf(gateway).Select(p => p.Key));
        Assert.Equal(Incident, list.Rows.Single().Values["ContentTypeId"]);

        read.ContentTypeId = Item;
        context.Cases.Update(read);
        await context.SaveChangesAsync();
        Assert.Equal(Item, list.Rows.Single().Values["ContentTypeId"]);
    }

    [Theory]
    [InlineData("0x0100FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF")]
    [InlineData("0x0104")]
    [InlineData("Incident")]
    public async Task One_the_List_does_not_have_is_refused_since_SharePoint_would_give_the_item_the_default(string id)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;

        context.Cases.Add(new Case { Title = "a", ContentTypeId = id });
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains($"holds '{id}', which is no content type of the List", error.Message);
        Assert.Contains($"Incident ({Incident})", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task One_added_to_the_List_after_its_schema_was_read_is_not_refused()
    {
        const string added = "0x0100B1B2C3D4E5F60718293A4B5C6D7E8F90";
        var (_, list, context) = Fake();
        await using var _1 = context;
        await context.Cases.ToListAsync();
        list.ContentTypes.Add(new(added, "Added"));

        context.Cases.Add(new Case { Title = "a", ContentTypeId = added });
        await context.SaveChangesAsync();

        Assert.Equal(added, list.Rows.Single().Values["ContentTypeId"]);
    }

    [Fact]
    public async Task An_Update_naming_it_cannot_leave_it_empty()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        list.Row(1, ("Title", "a"), ("ContentTypeId", Item), ("owshiddenversion", 1));
        var read = await context.Cases.SingleAsync();

        read.ContentTypeId = null;
        context.Cases.Update(read, c => c.ContentTypeId!);

        Assert.Contains("an item always has one", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
    }

    [Fact]
    public async Task A_filter_compares_it_as_text_and_several_with_Or_since_SharePoint_finds_nothing_for_In()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        string[] ids = [Item, Incident];

        var starts = await context.Cases.Where(c => c.ContentTypeId!.StartsWith(SiteIncident)).ToQueryPlanAsync();
        var any = await context.Cases.Where(c => ids.Contains(c.ContentTypeId)).ToQueryPlanAsync();

        Assert.Contains($"""<BeginsWith><FieldRef Name="ContentTypeId" /><Value Type="Text">{SiteIncident}</Value></BeginsWith>""", starts.Steps[0].Caml);
        Assert.Contains(
            $"""<Or><Eq><FieldRef Name="ContentTypeId" /><Value Type="Text">{Item}</Value></Eq><Eq><FieldRef Name="ContentTypeId" /><Value Type="Text">{Incident}</Value></Eq></Or>""",
            any.Steps[0].Caml);
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Cases.Where(c => c.ContentTypeId!.Contains("A1B2")).ToListAsync());
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Cases.OrderBy(c => c.ContentTypeId).ToListAsync());
    }

    public sealed class NumberedCase
    {
        public int Id { get; set; }
        public int? ContentTypeId { get; set; }
    }

    public sealed class NumberedCasesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<NumberedCase> Cases { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<NumberedCase>().ToList("Lists/Cases").InSiteRole("CustomerSite");
    }

    [Fact]
    public async Task Validating_the_model_reports_a_property_that_cannot_hold_it()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        await using var numbered = new NumberedCasesContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => numbered.ValidateModelAsync());

        Assert.Contains("not compatible with property 'NumberedCase.ContentTypeId'", error.Message);
    }
}
