using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Person columns mapped to user ids take a query past SharePoint's lookup column threshold like any other, unless it reads
/// them by id. The fake refuses a request for which SharePoint would look up more than twelve columns.
/// </summary>
public sealed class PeopleInLookupThresholdTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Matter
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldLookupValue? L1 { get; set; }
        public IFieldLookupValue? L2 { get; set; }
        public IFieldLookupValue? L3 { get; set; }
        public IFieldLookupValue? L4 { get; set; }
        public IFieldLookupValue? L5 { get; set; }
        public IFieldLookupValue? L6 { get; set; }
        public IFieldLookupValue? L7 { get; set; }
        public IFieldLookupValue? L8 { get; set; }
        public IFieldLookupValue? L9 { get; set; }
        public IFieldLookupValue? L10 { get; set; }
        public int? P1 { get; set; }
        public int? P2 { get; set; }

        /// <summary>The same person, with the name.</summary>
        public IFieldUserValue? P2Named { get; set; }
        public IReadOnlyList<int>? Crew { get; set; }
        public int? Author { get; set; }
        public int? Editor { get; set; }
    }

    public sealed class MattersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Matter> Matters { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Matter>().ToList("Lists/Matters").InSiteRole("CustomerSite").HasColumnName(m => m.P2Named, "P2");
    }

    internal static (FakeSharePointGateway Gateway, MattersContext Context) Fake(FieldType people)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Matters").Column("Title", FieldType.Text);
        list.ServesLikeSharePoint = true;
        for (var i = 1; i <= 10; i++)
        {
            list.Column($"L{i}", FieldType.Lookup);
        }

        list.Column("P1", people).Column("P2", people).Column("Crew", FieldType.User, allowsMultipleValues: true).Column("Author", people).Column("Editor", people);
        object Person(int id) => people is FieldType.User ? new StubPersonValue(id, $"Person {id}") : (double)id;
        list.Row(1, [("Title", "a"), .. Enumerable.Range(1, 10).Select(i => ($"L{i}", (object?)new FieldLookupValue(i))),
            ("P1", Person(21)), ("P2", Person(22)), ("Crew", new FieldValueCollection([new FieldUserValue(23)])), ("Author", Person(24)), ("Editor", Person(25))]);
        return (gateway, new MattersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    [Fact]
    public async Task Ten_lookups_and_five_Person_columns_are_read_in_one_request_which_reads_the_user_ids_by_id()
    {
        var (gateway, context) = Fake(FieldType.User);
        await using var _1 = context;

        var plan = await context.Matters.ToQueryPlanAsync();
        var matter = await context.Matters.SingleAsync();

        Assert.EndsWith(
            "Lookup column threshold: SharePoint would look up as many as 15 columns for the step, more than its limit of 12, so P1, Author, Editor are read by id",
            plan.ToString().Split(Environment.NewLine)[1]);
        Assert.Equal(1, plan.ExpectedRequests);
        Assert.Equal([21, 22, 24, 25], [matter.P1, matter.P2, matter.Author, matter.Editor]);
        Assert.Equal("Person 22", matter.P2Named!.LookupValue);
        Assert.Equal([23], matter.Crew);
        Assert.Equal(10, matter.L10!.LookupId);
        Assert.Contains(
            """<FieldRef Name="P2" /><FieldRef Name="Crew" /><FieldRef Name="P1" LookupId="TRUE" /><FieldRef Name="Author" LookupId="TRUE" /><FieldRef Name="Editor" LookupId="TRUE" /></ViewFields>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task Numbers_in_int_properties_do_not_count_and_are_read_as_they_are()
    {
        var (gateway, context) = Fake(FieldType.Number);
        await using var _1 = context;

        var matter = await context.Matters.Select(m => new { m.L1, m.L2, m.L3, m.L4, m.L5, m.L6, m.L7, m.L8, m.L9, m.L10, m.P1, m.P2, m.Author, m.Editor }).SingleAsync();

        Assert.Equal([21, 22, 24, 25], [matter.P1, matter.P2, matter.Author, matter.Editor]);
        Assert.DoesNotContain("LookupId", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_user_id_compared_with_null_counts_unless_the_query_reads_it_by_id_and_a_name_counts_in_any_case()
    {
        var (gateway, context) = Fake(FieldType.User);
        await using var _1 = context;
        var byId = context.Matters.Where(m => m.P1 == null || m.Author != null)
            .Select(m => new { m.L1, m.L2, m.L3, m.L4, m.L5, m.L6, m.L7, m.L8, m.L9, m.L10, m.Crew });
        var byName = context.Matters.Where(m => m.P2Named == null || m.Author != null)
            .Select(m => new { m.L1, m.L2, m.L3, m.L4, m.L5, m.L6, m.L7, m.L8, m.L9, m.L10, m.Crew, m.Author, m.Title });

        var (byIdPlan, byNamePlan) = (await byId.ToQueryPlanAsync(), await byName.ToQueryPlanAsync());
        await byId.ToListAsync();
        await byName.ToListAsync();

        Assert.Contains("13 columns for the step, more than its limit of 12, so P1, Author are read by id", byIdPlan.ToString());
        Assert.Equal(1, byIdPlan.ExpectedRequests);
        Assert.Contains("13 columns for the step, more than its limit of 12, so Author is read by id", byNamePlan.ToString());
        Assert.Equal(1, byNamePlan.ExpectedRequests);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task A_query_within_the_threshold_is_planned_without_the_schema()
    {
        var (gateway, context) = Fake(FieldType.User);
        await using var _1 = context;

        await context.Matters.Select(m => new { m.P1, m.P2 }).ToQueryPlanAsync();

        Assert.Empty(gateway.Requests);
    }
}
